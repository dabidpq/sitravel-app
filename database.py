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


def query_dropbox_local(termino: str = "", limite: int = 100) -> List[Dict]:
    """
    Busca archivos o carpetas en SQLite de forma local
    ordenados del más nuevo al más viejo.
    """
    with get_db_connection() as conn:
        cursor = conn.cursor()
        if termino:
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
            ("Administrador", correo_admin, generate_password_hash(contrasena_admin)),
        )
    conn.commit()
    conn.close()
    return DB_PATH