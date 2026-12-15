import sqlite3
import os
from contextlib import closing
from datetime import datetime
from werkzeug.security import generate_password_hash
from typing import List, Dict

DATA_DIR = (
    os.getenv("SITRAVEL_DATA_DIR")
    or os.path.join(os.path.dirname(__file__), "data")
).strip()
DB_PATH = os.path.join(DATA_DIR, "sitravel.db")
NOMBRE_CUENTA_EQUIPO = "EquipoST"


def get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


get_connection = get_db_connection


def query_dropbox_carpetas_local(termino: str = "", limite: int = 30) -> List[Dict]:
    """Busca carpetas en dropbox_cache priorizando las de /work."""
    termino = (termino or "").strip()
    if not termino:
        return []
    with get_db_connection() as conn:
        cursor = conn.cursor()
        like_term = f"%{termino}%"
        cursor.execute(
            """
            SELECT dropbox_id, name, path_lower, path_display, size, server_modified, is_folder
            FROM dropbox_cache
            WHERE is_folder = 1 AND (name LIKE ? OR path_display LIKE ?)
            ORDER BY
                CASE WHEN path_lower LIKE '/work/%' THEN 0 ELSE 1 END,
                name ASC
            LIMIT ?
            """,
            (like_term, like_term, limite),
        )
        return [dict(row) for row in cursor.fetchall()]


def init_dropbox_cache_table() -> None:
    """Crea la tabla de índice local de Dropbox y sus índices de rendimiento."""
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS dropbox_cache (
                dropbox_id TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                path_lower TEXT NOT NULL,
                path_display TEXT NOT NULL,
                size INTEGER DEFAULT 0,
                server_modified TEXT NOT NULL,
                is_folder INTEGER DEFAULT 0
            )
            """
        )
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_dbx_name ON dropbox_cache(name)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_dbx_path ON dropbox_cache(path_lower)")
        cursor.execute(
            "CREATE INDEX IF NOT EXISTS idx_dbx_modified ON dropbox_cache(server_modified DESC)"
        )
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS dropbox_sync_state (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                last_attempt TEXT NOT NULL,
                last_success TEXT,
                last_status TEXT NOT NULL,
                last_synced_count INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        conn.commit()


def init_dropbox_feature_tables() -> None:
    """Crea tablas de funciones auxiliares del repositorio Dropbox."""
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    with closing(get_db_connection()) as conn:
        with conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS dropbox_favorite_folders (
                    path TEXT PRIMARY KEY COLLATE NOCASE,
                    name TEXT NOT NULL,
                    added_by INTEGER,
                    added_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS dropbox_recent_folders (
                    path TEXT PRIMARY KEY COLLATE NOCASE,
                    name TEXT NOT NULL,
                    accessed_by INTEGER,
                    accessed_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS dropbox_sync_history (
                    job_id TEXT PRIMARY KEY,
                    started_at TEXT NOT NULL,
                    completed_at TEXT,
                    status TEXT NOT NULL,
                    synced_count INTEGER NOT NULL DEFAULT 0,
                    message TEXT,
                    started_by INTEGER
                )
                """
            )
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_dropbox_sync_history_started
                ON dropbox_sync_history(started_at DESC)
                """
            )


def toggle_dropbox_favorite(path: str, name: str, user_id: int) -> bool:
    path = (path or "").strip().rstrip("/")
    name = (name or "").strip() or path.rsplit("/", 1)[-1]
    timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
    with closing(get_db_connection()) as conn:
        conn.execute("BEGIN IMMEDIATE")
        favorite = conn.execute(
            "SELECT 1 FROM dropbox_favorite_folders WHERE path = ?",
            (path,),
        ).fetchone()
        if favorite:
            conn.execute("DELETE FROM dropbox_favorite_folders WHERE path = ?", (path,))
            conn.commit()
            return False

        conn.execute(
            """
            INSERT INTO dropbox_favorite_folders (path, name, added_by, added_at)
            VALUES (?, ?, ?, ?)
            """,
            (path, name, user_id, timestamp),
        )
        conn.commit()
        return True


def get_dropbox_favorites(limite: int = 50) -> List[Dict]:
    limite = min(max(int(limite), 1), 100)
    with closing(get_db_connection()) as conn:
        rows = conn.execute(
            """
            SELECT path, name, added_at
            FROM dropbox_favorite_folders
            ORDER BY name COLLATE NOCASE, path COLLATE NOCASE
            LIMIT ?
            """,
            (limite,),
        ).fetchall()
    return [dict(row) for row in rows]


def get_dropbox_favorite_paths() -> set:
    with closing(get_db_connection()) as conn:
        rows = conn.execute(
            "SELECT path FROM dropbox_favorite_folders"
        ).fetchall()
    return {row["path"].casefold() for row in rows}


def save_dropbox_recent_folder(path: str, name: str, user_id: int) -> None:
    path = (path or "").strip().rstrip("/")
    name = (name or "").strip() or path.rsplit("/", 1)[-1]
    timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
    with closing(get_db_connection()) as conn:
        with conn:
            conn.execute(
                """
                INSERT INTO dropbox_recent_folders (
                    path, name, accessed_by, accessed_at
                ) VALUES (?, ?, ?, ?)
                ON CONFLICT(path) DO UPDATE SET
                    name = excluded.name,
                    accessed_by = excluded.accessed_by,
                    accessed_at = excluded.accessed_at
                """,
                (path, name, user_id, timestamp),
            )
            conn.execute(
                """
                DELETE FROM dropbox_recent_folders
                WHERE path NOT IN (
                    SELECT path FROM dropbox_recent_folders
                    ORDER BY accessed_at DESC LIMIT 50
                )
                """
            )


def get_dropbox_recent_folders(limite: int = 10) -> List[Dict]:
    limite = min(max(int(limite), 1), 50)
    with closing(get_db_connection()) as conn:
        rows = conn.execute(
            """
            SELECT path, name, accessed_at
            FROM dropbox_recent_folders
            ORDER BY accessed_at DESC
            LIMIT ?
            """,
            (limite,),
        ).fetchall()
    return [dict(row) for row in rows]


def start_dropbox_sync_history(job_id: str, user_id: int) -> None:
    timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
    with closing(get_db_connection()) as conn:
        with conn:
            conn.execute(
                "DELETE FROM dropbox_sync_history WHERE datetime(started_at) < datetime('now', '-90 days')"
            )
            conn.execute(
                """
                INSERT INTO dropbox_sync_history (
                    job_id, started_at, status, started_by
                ) VALUES (?, ?, 'running', ?)
                """,
                (job_id, timestamp, user_id),
            )


def finish_dropbox_sync_history(
    job_id: str,
    status: str,
    synced_count: int = 0,
    message: str = "",
) -> None:
    if status not in {"ok", "error"}:
        raise ValueError("El estado de sincronización debe ser 'ok' o 'error'.")
    timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
    with closing(get_db_connection()) as conn:
        with conn:
            cursor = conn.execute(
                """
                UPDATE dropbox_sync_history
                SET completed_at = ?, status = ?, synced_count = ?, message = ?
                WHERE job_id = ?
                """,
                (
                    timestamp,
                    status,
                    max(0, int(synced_count)),
                    (message or "")[:1000],
                    job_id,
                ),
            )
            if cursor.rowcount != 1:
                raise LookupError("No se encontró el inicio de la sincronización de Dropbox.")


def get_dropbox_sync_history(limite: int = 10) -> List[Dict]:
    limite = min(max(int(limite), 1), 50)
    with closing(get_db_connection()) as conn:
        rows = conn.execute(
            """
            SELECT started_at, completed_at, status, synced_count, message
            FROM dropbox_sync_history
            WHERE datetime(started_at) >= datetime('now', '-90 days')
            ORDER BY started_at DESC
            LIMIT ?
            """,
            (limite,),
        ).fetchall()
    return [dict(row) for row in rows]


def save_dropbox_sync_state(status: str, synced_count: int = 0) -> None:
    if status not in {"ok", "error"}:
        raise ValueError("El estado de sincronización debe ser 'ok' o 'error'.")

    timestamp = datetime.now().astimezone().isoformat(timespec="seconds")
    synced_count = max(0, int(synced_count))
    with closing(get_db_connection()) as conn:
        with conn:
            conn.execute(
                """
                INSERT INTO dropbox_sync_state (
                    id, last_attempt, last_success, last_status, last_synced_count
                ) VALUES (
                    1, ?, CASE WHEN ? = 'ok' THEN ? ELSE NULL END, ?, ?
                )
                ON CONFLICT(id) DO UPDATE SET
                    last_attempt = excluded.last_attempt,
                    last_success = COALESCE(excluded.last_success, dropbox_sync_state.last_success),
                    last_status = excluded.last_status,
                    last_synced_count = CASE
                        WHEN excluded.last_status = 'ok' THEN excluded.last_synced_count
                        ELSE dropbox_sync_state.last_synced_count
                    END
                """,
                (timestamp, status, timestamp, status, synced_count),
            )


def get_dropbox_sync_state() -> Dict:
    with closing(get_db_connection()) as conn:
        row = conn.execute(
            """
            SELECT last_attempt, last_success, last_status, last_synced_count
            FROM dropbox_sync_state
            WHERE id = 1
            """
        ).fetchone()
        return dict(row) if row else {}


def upsert_dropbox_entries(entries: List[Dict]) -> None:
    """Inserta o actualiza en lote los metadatos sincronizados desde Dropbox."""
    if not entries:
        return
    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.executemany(
            """
            INSERT INTO dropbox_cache (
                dropbox_id, name, path_lower, path_display, size, server_modified, is_folder
            ) VALUES (
                :dropbox_id, :name, :path_lower, :path_display, :size, :server_modified, :is_folder
            )
            ON CONFLICT(dropbox_id) DO UPDATE SET
                name = excluded.name,
                path_lower = excluded.path_lower,
                path_display = excluded.path_display,
                size = excluded.size,
                server_modified = excluded.server_modified,
                is_folder = excluded.is_folder
            """,
            entries,
        )
        conn.commit()


def eliminar_entradas_dropbox_obsoletas(ruta_raiz: str, ids_vistos: List[str]) -> None:
    """Elimina del índice las entradas que ya no existen bajo una raíz sincronizada."""
    raiz = (ruta_raiz or "").strip().rstrip("/").lower()
    if not raiz:
        return

    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute(
            "CREATE TEMP TABLE IF NOT EXISTS dropbox_sync_seen (dropbox_id TEXT PRIMARY KEY)"
        )
        cursor.execute("DELETE FROM dropbox_sync_seen")
        cursor.executemany(
            "INSERT OR IGNORE INTO dropbox_sync_seen (dropbox_id) VALUES (?)",
            ((dropbox_id,) for dropbox_id in ids_vistos),
        )
        cursor.execute(
            """
            DELETE FROM dropbox_cache
            WHERE (
                lower(path_lower) = ?
                OR substr(lower(path_lower), 1, length(?) + 1) = ? || '/'
            )
            AND dropbox_id NOT IN (SELECT dropbox_id FROM dropbox_sync_seen)
            """,
            (raiz, raiz, raiz),
        )
        conn.commit()


def eliminar_rutas_dropbox_cache(rutas: List[str]) -> None:
    """Elimina del índice las rutas Dropbox asociadas a registros eliminados."""
    rutas_limpias = [
        (ruta or "").strip().rstrip("/").lower()
        for ruta in rutas
        if (ruta or "").strip()
    ]
    if not rutas_limpias:
        return

    with get_db_connection() as conn:
        cursor = conn.cursor()
        for ruta in rutas_limpias:
            cursor.execute(
                """
                DELETE FROM dropbox_cache
                WHERE lower(path_lower) = ?
                   OR substr(lower(path_lower), 1, length(?) + 1) = ? || '/'
                """,
                (ruta, ruta, ruta),
            )
        conn.commit()


def query_dropbox_local(termino: str = "", limite: int = 100, prefijo: str = "") -> List[Dict]:
    """
    Busca archivos o carpetas en SQLite de forma local
    ordenados del más nuevo al más viejo.
    Si se indica `prefijo` (por ejemplo "/work/cliente/"), solo busca dentro de esa carpeta.
    """
    with get_db_connection() as conn:
        cursor = conn.cursor()
        if termino and prefijo:
            like_term = f"%{termino}%"
            cursor.execute(
                """
                SELECT dropbox_id, name, path_lower, path_display, size, server_modified, is_folder
                FROM dropbox_cache
                WHERE path_lower LIKE ?
                  AND (name LIKE ? OR path_display LIKE ?)
                ORDER BY server_modified DESC
                LIMIT ?
                """,
                (prefijo.casefold() + "%", like_term, like_term, limite),
            )
        elif termino:
            like_term = f"%{termino}%"
            cursor.execute(
                """
                SELECT dropbox_id, name, path_lower, path_display, size, server_modified, is_folder
                FROM dropbox_cache
                WHERE name LIKE ? OR path_display LIKE ?
                ORDER BY server_modified DESC
                LIMIT ?
                """,
                (like_term, like_term, limite),
            )
        else:
            cursor.execute(
                """
                SELECT dropbox_id, name, path_lower, path_display, size, server_modified, is_folder
                FROM dropbox_cache
                ORDER BY server_modified DESC
                LIMIT ?
                """,
                (limite,),
            )
        return [dict(row) for row in cursor.fetchall()]


def query_dropbox_children_local(ruta: str, limite: int = 1000) -> List[Dict]:
    """Obtiene únicamente los elementos inmediatos de una carpeta desde el caché."""
    ruta_limpia = (ruta or "").strip().rstrip("/").casefold()
    if not ruta_limpia:
        return []

    with get_db_connection() as conn:
        cursor = conn.cursor()
        cursor.execute(
            """
            SELECT dropbox_id, name, path_lower, path_display, size, server_modified, is_folder
            FROM dropbox_cache
            WHERE substr(path_lower, 1, length(path_lower) - length(name) - 1) = ?
            ORDER BY server_modified DESC
            LIMIT ?
            """,
            (ruta_limpia, limite),
        )
        return [dict(row) for row in cursor.fetchall()]


def query_clientes_dropbox(limite: int = 50) -> Dict:
    """
    Obtiene las carpetas de clientes y los documentos Word (.doc / .docx)
    ordenados del más nuevo al más viejo para mostrarlos en el Dashboard.
    """
    with get_db_connection() as conn:
        cursor = conn.cursor()

        cursor.execute(
            """
            SELECT dropbox_id, name, path_lower, path_display, server_modified, is_folder
            FROM dropbox_cache
            WHERE is_folder = 1
            ORDER BY name ASC
            """
        )
        carpetas_clientes = [dict(row) for row in cursor.fetchall()]

        cursor.execute(
            """
            SELECT dropbox_id, name, path_lower, path_display, size, server_modified
            FROM dropbox_cache
            WHERE is_folder = 0 AND (name LIKE '%.docx' OR name LIKE '%.doc')
            ORDER BY server_modified DESC
            LIMIT ?
            """,
            (limite,),
        )
        documentos_word = [dict(row) for row in cursor.fetchall()]

        return {
            "total_clientes": len(carpetas_clientes),
            "carpetas_clientes": carpetas_clientes,
            "documentos_word": documentos_word,
        }


def init_db(initial_admin_email: str = "admin@sitravel.com", initial_admin_password: str = ""):
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = get_connection()
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            correo TEXT UNIQUE NOT NULL,
            contrasena_hash TEXT NOT NULL,
            fecha_creacion TEXT DEFAULT (date('now'))
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS viajeros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombres TEXT NOT NULL,
            apellidos TEXT NOT NULL,
            nacionalidad TEXT,
            telefono TEXT,
            email TEXT,
            observaciones TEXT,
            creado_por INTEGER,
            fecha_registro TEXT DEFAULT (date('now')),
            FOREIGN KEY (creado_por) REFERENCES usuarios(id)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS documentos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            viajero_id INTEGER NOT NULL,
            nombre_archivo TEXT NOT NULL,
            tipo TEXT DEFAULT 'general',
            ruta_dropbox TEXT,
            fecha_subida TEXT DEFAULT (datetime('now')),
            subido_por INTEGER,
            FOREIGN KEY (viajero_id) REFERENCES viajeros(id),
            FOREIGN KEY (subido_por) REFERENCES usuarios(id)
        )
        """
    )
    # Nombre visible de la cuenta compartida del equipo (antes "Administrador").
    conn.execute(
        "UPDATE usuarios SET nombre = ? WHERE nombre = ?",
        (NOMBRE_CUENTA_EQUIPO, "Administrador"),
    )
    existe = conn.execute("SELECT COUNT(*) FROM usuarios").fetchone()[0]
    if existe == 0:
        correo_admin = (initial_admin_email or "admin@sitravel.com").strip().lower()
        contrasena_admin = (initial_admin_password or "").strip()
        if len(contrasena_admin) < 12:
            contrasena_admin = os.environ.get("SITRAVEL_BOOTSTRAP_PASSWORD", "").strip()
        if len(contrasena_admin) < 12:
            raise RuntimeError(
                "Configura INITIAL_ADMIN_PASSWORD con al menos 12 caracteres "
                "para crear el usuario administrador inicial."
            )
        conn.execute(
            "INSERT INTO usuarios (nombre, correo, contrasena_hash) VALUES (?, ?, ?)",
            (NOMBRE_CUENTA_EQUIPO, correo_admin, generate_password_hash(contrasena_admin)),
        )
    conn.commit()
    conn.close()
    return DB_PATH