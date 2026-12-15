from flask import (
    Flask,
    abort,
    flash,
    render_template,
    request,
    redirect,
    url_for,
    session,
    jsonify,
    send_file,
)
from functools import lru_cache, wraps
from flask_wtf.csrf import CSRFProtect
from markupsafe import Markup, escape
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo
from werkzeug.security import check_password_hash, generate_password_hash
from config import Config
from database import (
    NOMBRE_CUENTA_EQUIPO,
    init_db,
    get_connection,
    init_dropbox_cache_table,
    init_dropbox_feature_tables,
    upsert_dropbox_entries,
    query_dropbox_local,
    query_dropbox_carpetas_local,
    query_clientes_dropbox,
    get_dropbox_sync_state,
    get_dropbox_sync_history,
    get_dropbox_favorites,
    get_dropbox_favorite_paths,
    get_dropbox_recent_folders,
    save_dropbox_recent_folder,
    start_dropbox_sync_history,
    finish_dropbox_sync_history,
    toggle_dropbox_favorite,
    save_dropbox_sync_state,
)
from dropbox_service import dropbox_service, DropboxSyncService, _limpiar_nombre_dropbox
from datetime import date, datetime
import csv
import io
import os
import re
import tempfile
import threading
import time
import unicodedata
import uuid
import zipfile

DROPBOX_UPLOAD_MAX_BYTES = 25 * 1024 * 1024

app = Flask(__name__)
app.config.update(
    SECRET_KEY=Config.SECRET_KEY,
    DEBUG=Config.DEBUG,
    SESSION_COOKIE_HTTPONLY=Config.SESSION_COOKIE_HTTPONLY,
    SESSION_COOKIE_SAMESITE=Config.SESSION_COOKIE_SAMESITE,
    SESSION_COOKIE_SECURE=Config.SESSION_COOKIE_SECURE,
    MAX_CONTENT_LENGTH=DROPBOX_UPLOAD_MAX_BYTES,
    PERMANENT_SESSION_LIFETIME=Config.PERMANENT_SESSION_LIFETIME,
)
CSRFProtect(app)

init_db(Config.INITIAL_ADMIN_EMAIL, Config.INITIAL_ADMIN_PASSWORD)
init_dropbox_cache_table()
init_dropbox_feature_tables()


@app.errorhandler(413)
def archivo_demasiado_grande(_error):
    return "El archivo supera el límite permitido de 25 MB.", 413

dropbox_sync_jobs = {}
dropbox_sync_jobs_lock = threading.Lock()
DROPBOX_UPLOAD_EXTENSIONS = {
    ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp",
    ".doc", ".docx", ".xls", ".xlsx", ".txt", ".csv",
}
DROPBOX_ZIP_MAX_FILES = 50
DROPBOX_ZIP_MAX_BYTES = 100 * 1024 * 1024

_MESES_FECHA_NOMBRE = {
    "ene": 1, "enero": 1,
    "feb": 2, "febrero": 2,
    "mar": 3, "marzo": 3,
    "abr": 4, "abril": 4,
    "may": 5, "mayo": 5,
    "jun": 6, "junio": 6,
    "jul": 7, "julio": 7,
    "ago": 8, "agosto": 8,
    "sep": 9, "sept": 9, "set": 9, "septiembre": 9, "setiembre": 9,
    "oct": 10, "octubre": 10,
    "nov": 11, "noviembre": 11,
    "dic": 12, "diciembre": 12,
    "jan": 1, "january": 1,
    "february": 2, "march": 3,
    "apr": 4, "april": 4,
    "may": 5, "june": 6,
    "jun": 6, "july": 7,
    "aug": 8, "august": 8,
    "sept": 9, "september": 9,
    "october": 10, "november": 11,
    "dec": 12, "december": 12,
}
_TOKENS_FECHA_NOMBRE = re.compile(r"\d+|[^\W\d_]+", re.UNICODE)


def _ejecutar_sincronizacion_dropbox(job_id):
    try:
        token = (getattr(Config, "DROPBOX_ACCESS_TOKEN", "") or "").strip()
        service = DropboxSyncService(token)
        stats = service.sincronizar_todo_a_sqlite()
        sincronizados = stats.get("sincronizados", 0) if isinstance(stats, dict) else stats
        save_dropbox_sync_state("ok", sincronizados)
        try:
            finish_dropbox_sync_history(
                job_id,
                "ok",
                sincronizados,
                f"Sincronizados: {sincronizados}",
            )
        except Exception:
            app.logger.exception("No se pudo guardar el historial de sincronización de Dropbox.")
        with dropbox_sync_jobs_lock:
            dropbox_sync_jobs[job_id] = {
                "status": "ok",
                "mensaje": f"Sincronizados: {sincronizados}",
                "actualizado": time.time(),
            }
    except Exception as e:
        try:
            save_dropbox_sync_state("error")
        except Exception:
            app.logger.exception("No se pudo guardar el estado de sincronización de Dropbox.")
        try:
            finish_dropbox_sync_history(job_id, "error", message=str(e))
        except Exception:
            app.logger.exception("No se pudo guardar el error en el historial de Dropbox.")
        with dropbox_sync_jobs_lock:
            dropbox_sync_jobs[job_id] = {
                "status": "error",
                "mensaje": str(e),
                "actualizado": time.time(),
            }


def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if "usuario_id" not in session:
            return redirect(url_for("login"))
        if session.get("usuario_nombre") == "Administrador":
            session["usuario_nombre"] = NOMBRE_CUENTA_EQUIPO
        return f(*args, **kwargs)
    return decorated_function


# ── PRESENTACIÓN: MODO DEMOSTRACIÓN, RESALTADO Y TIPOS DE ARCHIVO ───────────────
DEMO_MODE = Config.DEMO_MODE
DEMO_ETIQUETA = "[DEMO]"

# Palabras que se dejan visibles al enmascarar (no identifican a una persona).
_DEMO_PALABRAS_VISIBLES = {
    "work", "fda", "fdas", "agencia", "viajes", "sitravel", "cliente", "clientes",
    "pago", "pagos", "banco", "al", "de", "del", "la", "las", "los", "el", "en", "y",
    "con", "para", "por", "años", "anos", "pasados", "pasado", "prior", "notice",
    "notices", "factura", "facturas", "iva", "recibo", "carpeta", "documentos",
    "documento", "lista", "listas", "productos", "codigos", "códigos", "copia",
    "pasaporte", "visa", "boleto", "reserva", "itinerario", "nuevo", "nueva",
    "activos", "inactivos", "borrador", "borradores", "usados", "cuentas",
    "declaracion", "declaración", "agricola", "agrícola", "general",
    "ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "sept", "oct",
    "nov", "dic", "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
    "agosto", "septiembre", "octubre", "noviembre", "diciembre",
    "pdf", "xlsx", "xls", "xlsm", "csv", "docx", "doc", "txt", "jpg", "jpeg",
    "png", "gif", "webp", "zip", "msg", "eml",
}
_RE_PALABRA = re.compile(r"[^\W\d_]+", re.UNICODE)

_TIPOS_ARCHIVO = {
    ".pdf": "PDF",
    ".xlsx": "Excel", ".xls": "Excel", ".xlsm": "Excel", ".csv": "CSV",
    ".docx": "Word", ".doc": "Word",
    ".jpg": "Imagen", ".jpeg": "Imagen", ".png": "Imagen", ".gif": "Imagen",
    ".webp": "Imagen", ".bmp": "Imagen", ".heic": "Imagen",
    ".txt": "Texto", ".zip": "ZIP", ".msg": "Correo", ".eml": "Correo",
}


def enmascarar_demo(texto):
    """En modo demostración oculta nombres propios: 'Ana Pérez.pdf' -> 'A••• P•••.pdf'."""
    if not DEMO_MODE or not texto:
        return texto

    def _reemplazo(m):
        palabra = m.group(0)
        if len(palabra) <= 2 or palabra.casefold() in _DEMO_PALABRAS_VISIBLES:
            return palabra
        return palabra[0] + "•••"

    return _RE_PALABRA.sub(_reemplazo, str(texto))


def _es_registro_demo(viajero):
    try:
        observaciones = viajero["observaciones"]
    except (KeyError, IndexError, TypeError):
        observaciones = getattr(viajero, "observaciones", "")
    return DEMO_ETIQUETA in (observaciones or "")


@app.template_filter("demo")
def _filtro_demo(texto):
    return enmascarar_demo(texto)


@app.template_filter("demo_viajero")
def _filtro_demo_viajero(texto, viajero):
    """Enmascara datos de un viajero real; los registros ficticios [DEMO] se muestran."""
    if not DEMO_MODE or _es_registro_demo(viajero):
        return texto
    return enmascarar_demo(texto)


@app.template_filter("demo_contacto")
def _filtro_demo_contacto(valor, viajero):
    """Oculta teléfono o correo de un viajero real en modo demostración."""
    if not DEMO_MODE or _es_registro_demo(viajero) or not valor or valor == "—":
        return valor
    return "••••••"


@app.template_filter("resaltar")
def _filtro_resaltar(texto, termino):
    """Resalta (con <mark>) las coincidencias del término buscado, escapando el resto."""
    texto = "" if texto is None else str(texto)
    termino = (termino or "").strip()
    if not termino or not texto:
        return escape(texto)
    partes = re.split(f"({re.escape(termino)})", texto, flags=re.IGNORECASE)
    salida = Markup("")
    for i, parte in enumerate(partes):
        salida += Markup("<mark>{}</mark>").format(parte) if i % 2 else escape(parte)
    return salida


def tipo_archivo(nombre):
    extension = os.path.splitext(nombre or "")[1].casefold()
    if not extension:
        return "Archivo"
    return _TIPOS_ARCHIVO.get(extension, extension.lstrip(".").upper())


def area_y_carpeta(ruta):
    """Devuelve ('Work' | 'FDAs', nombre de la carpeta que contiene el archivo)."""
    partes = [p for p in (ruta or "").split("/") if p]
    work_clean, fda_clean = _rutas_permitidas_dropbox()
    area = "FDAs" if (ruta or "").casefold().startswith(fda_clean + "/") else "Work"
    carpeta = partes[-2] if len(partes) >= 3 else ""
    return area, carpeta


# Carpetas del primer nivel de /work que no corresponden a viajeros.
CARPETAS_WORK_NO_VIAJEROS = {
    "agencia de viajes sitravel",
    "borradores",
    "cuentas",
    "fda clientes irregulares",
    "inactivos",
}


def viajeros_desde_work(conn):
    """Lista de viajeros: carpetas del primer nivel de /work + fichas registradas.

    Cada carpeta de cliente en /work cuenta como un viajero. Una ficha registrada
    en el sistema se une con su carpeta (mismo nombre); si la carpeta aún no existe
    en el índice, la ficha aparece igualmente. Orden: actividad más reciente primero.
    """
    work_clean, _ = _rutas_permitidas_dropbox()
    prefijo = work_clean + "/"
    inicio = len(prefijo) + 1

    carpetas = conn.execute(
        """SELECT name, path_display FROM dropbox_cache
           WHERE is_folder = 1
             AND path_lower LIKE ?
             AND instr(substr(path_lower, ?), '/') = 0""",
        (prefijo + "%", inicio),
    ).fetchall()

    # Última modificación de cualquier archivo dentro de cada carpeta de cliente.
    actividad = {
        fila[0]: fila[1]
        for fila in conn.execute(
            """SELECT substr(path_lower, ?, instr(substr(path_lower, ?), '/') - 1) AS carpeta,
                      MAX(server_modified)
               FROM dropbox_cache
               WHERE is_folder = 0
                 AND path_lower LIKE ?
                 AND instr(substr(path_lower, ?), '/') > 0
               GROUP BY carpeta""",
            (inicio, inicio, prefijo + "%", inicio),
        ).fetchall()
    }

    viajeros = {}
    for c in carpetas:
        nombre = c["name"]
        if nombre.startswith(".") or nombre.casefold() in CARPETAS_WORK_NO_VIAJEROS:
            continue
        fecha = (actividad.get(nombre.casefold()) or "")[:10]
        viajeros[nombre.casefold()] = {
            "nombre": nombre,
            "ruta": c["path_display"],
            "fecha": "" if fecha.startswith("1970") else fecha,
            "registro": None,
        }

    for v in conn.execute("SELECT * FROM viajeros ORDER BY id DESC").fetchall():
        v = dict(v)
        clave = _limpiar_nombre_dropbox(f"{v['nombres']} {v['apellidos']}".upper()).casefold()
        existente = viajeros.get(clave)
        if existente:
            existente["registro"] = v
            existente["fecha"] = max(existente["fecha"], v.get("fecha_registro") or "")
        else:
            viajeros[clave] = {
                "nombre": f"{v['nombres']} {v['apellidos']}",
                "ruta": None,
                "fecha": v.get("fecha_registro") or "",
                "registro": v,
            }

    return sorted(viajeros.values(), key=lambda x: x["fecha"] or "", reverse=True)


@app.context_processor
def _contexto_demo():
    return {"demo_mode": DEMO_MODE}


def _rutas_permitidas_dropbox():
    work_dir = (getattr(Config, "DROPBOX_FOLDER_WORK", None) or "/work").strip()
    fda_dir = (getattr(Config, "DROPBOX_FOLDER_FDA", None) or "/FDAs").strip()

    if not work_dir.startswith("/"):
        work_dir = "/" + work_dir
    if not fda_dir.startswith("/"):
        fda_dir = "/" + fda_dir

    work_clean = work_dir.rstrip("/").lower()
    fda_clean = fda_dir.rstrip("/").lower()
    return work_clean, fda_clean


def _validar_filtros_reporte(args):
    area = (args.get("area") or "all").strip().lower()
    if area not in {"all", "work", "fda"}:
        raise ValueError("El área seleccionada no es válida.")

    fechas = {}
    for key in ("desde", "hasta"):
        valor = (args.get(key) or "").strip()
        if not valor:
            fechas[key] = ""
            continue
        try:
            fechas[key] = datetime.strptime(valor, "%Y-%m-%d").date().isoformat()
        except ValueError as exc:
            raise ValueError("Las fechas deben tener un formato válido (AAAA-MM-DD).") from exc

    if fechas["desde"] and fechas["hasta"] and fechas["desde"] > fechas["hasta"]:
        raise ValueError("La fecha inicial no puede ser posterior a la fecha final.")

    return area, fechas["desde"], fechas["hasta"]


def _validar_orden_modificacion(args):
    orden = (args.get("orden_modificacion") or "desc").strip().casefold()
    if orden not in {"asc", "desc"}:
        raise ValueError("El orden de modificación seleccionado no es válido.")
    return orden


def _condiciones_archivos_reporte(area, desde, hasta):
    work_clean, fda_clean = _rutas_permitidas_dropbox()
    roots = []
    if area in {"all", "work"}:
        roots.append(work_clean)
    if area in {"all", "fda"}:
        roots.append(fda_clean)

    clauses = [
        "is_folder = 0",
        "name NOT LIKE '.tmp%'",
        "name NOT LIKE '.%'",
        "(" + " OR ".join(
            "(lower(path_display) = ? OR lower(path_display) LIKE ?)"
            for _ in roots
        ) + ")",
    ]
    params = []
    for root in roots:
        params.extend((root, f"{root}/%"))

    fecha_reporte_sql = """CASE
        WHEN ruta_anos_pasados(path_display) = 1 THEN fecha_nombre_archivo(name)
        WHEN lower(name) LIKE '%.pdf' THEN fecha_nombre_archivo(name)
        ELSE date(server_modified, 'localtime')
    END"""
    if desde:
        clauses.append(f"({fecha_reporte_sql}) >= ?")
        params.append(desde)
    if hasta:
        clauses.append(f"({fecha_reporte_sql}) <= ?")
        params.append(hasta)

    return " AND ".join(clauses), params


def _normalizar_texto(texto):
    return "".join(
        caracter
        for caracter in unicodedata.normalize("NFKD", (texto or "").casefold())
        if not unicodedata.combining(caracter)
    )


def _es_ruta_anos_pasados(ruta):
    return any(
        _normalizar_texto(segmento.strip()) == "anos pasados"
        for segmento in (ruta or "").replace("\\", "/").split("/")
    )


@lru_cache(maxsize=65536)
def _fecha_nombre_archivo(nombre):
    if not nombre:
        return None

    tokens = _TOKENS_FECHA_NOMBRE.findall(os.path.splitext(nombre)[0])
    fechas = set()

    def agregar_fecha(anio, mes, dia):
        try:
            anio, mes, dia = int(anio), int(mes), int(dia)
            if 1900 <= anio <= 2100:
                fechas.add(date(anio, mes, dia))
        except (TypeError, ValueError):
            return

    for indice, token in enumerate(tokens):
        mes = _MESES_FECHA_NOMBRE.get(_normalizar_texto(token).rstrip("."))
        if not mes:
            continue

        dias_antes = [indice - 1]
        if indice >= 2 and tokens[indice - 1].lower() == "de":
            dias_antes.append(indice - 2)
        anios_despues = [indice + 1]
        if indice + 2 < len(tokens) and tokens[indice + 1].lower() == "de":
            anios_despues.append(indice + 2)
        for indice_dia in dias_antes:
            for indice_anio in anios_despues:
                if (
                    indice_dia >= 0
                    and indice_anio < len(tokens)
                    and tokens[indice_dia].isdigit()
                    and tokens[indice_anio].isdigit()
                ):
                    agregar_fecha(tokens[indice_anio], mes, tokens[indice_dia])

        dias_despues = [indice + 1]
        if indice + 3 < len(tokens) and tokens[indice + 2].lower() == "de":
            dias_despues = [indice + 1]
            anios_mdy = [indice + 3]
        else:
            anios_mdy = [indice + 2]
        for indice_dia in dias_despues:
            for indice_anio in anios_mdy:
                if (
                    indice_dia < len(tokens)
                    and indice_anio < len(tokens)
                    and tokens[indice_dia].isdigit()
                    and tokens[indice_anio].isdigit()
                ):
                    agregar_fecha(tokens[indice_anio], mes, tokens[indice_dia])

        anios_antes = [indice - 1]
        if indice >= 2 and tokens[indice - 1].lower() == "de":
            anios_antes.append(indice - 2)
        for indice_anio in anios_antes:
            for indice_dia in dias_despues:
                if (
                    indice_anio >= 0
                    and indice_dia < len(tokens)
                    and tokens[indice_anio].isdigit()
                    and tokens[indice_dia].isdigit()
                ):
                    agregar_fecha(tokens[indice_anio], mes, tokens[indice_dia])

    for indice in range(len(tokens) - 2):
        primero, segundo, tercero = tokens[indice:indice + 3]
        if not all(token.isdigit() for token in (primero, segundo, tercero)):
            continue
        if len(primero) == 4:
            agregar_fecha(primero, segundo, tercero)
        if len(tercero) == 4:
            agregar_fecha(tercero, segundo, primero)

    for token in tokens:
        if len(token) != 8 or not token.isdigit():
            continue
        if token[:2] in {"19", "20"}:
            agregar_fecha(token[:4], token[4:6], token[6:8])
        if token[-4:-2] in {"19", "20"}:
            agregar_fecha(token[-4:], token[2:4], token[:2])

    return next(iter(fechas)).isoformat() if len(fechas) == 1 else None


def _area_archivo(ruta, fda_clean):
    ruta_lower = (ruta or "").lower()
    if ruta_lower == fda_clean or ruta_lower.startswith(fda_clean + "/"):
        return "FDAs"
    return "Work"


def _es_ruta_permitida(path_str: str) -> bool:
    p = (path_str or "").strip().lower()
    if not p:
        return False
    work_clean, fda_clean = _rutas_permitidas_dropbox()
    return (
        p == work_clean
        or p.startswith(work_clean + "/")
        or p == fda_clean
        or p.startswith(fda_clean + "/")
    )


def _ruta_dropbox_bajo_raiz(path_str: str, raiz: str) -> bool:
    ruta = (path_str or "").strip().rstrip("/")
    raiz_normalizada = (raiz or "").strip().rstrip("/").casefold()
    ruta_normalizada = ruta.casefold()
    return (
        ruta.startswith("/")
        and not any(segmento in {".", ".."} for segmento in ruta.split("/"))
        and (
            ruta_normalizada == raiz_normalizada
            or ruta_normalizada.startswith(raiz_normalizada + "/")
        )
    )


def _validar_datos_viajero(datos):
    errores = {}
    if not datos.get("nombres"):
        errores["nombres"] = "Ingresá los nombres."
    if not datos.get("apellidos"):
        errores["apellidos"] = "Ingresá los apellidos."

    email = datos.get("email", "")
    if email and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email):
        errores["email"] = "Ingresá un correo válido."

    return errores


# ── LOGIN ──────────────────────────────────────────────────────────────────────
@app.route("/", methods=["GET", "POST"])
def login():
    if "usuario_id" in session:
        return redirect(url_for("dashboard"))
    error = None
    if request.method == "POST":
        identificador = request.form.get("correo", "").strip()
        contrasena = request.form.get("contrasena", "")
        conn = get_connection()
        usuario = conn.execute(
            "SELECT * FROM usuarios WHERE correo = ? OR nombre = ?",
            (identificador, identificador),
        ).fetchone()
        conn.close()
        if usuario and check_password_hash(usuario["contrasena_hash"], contrasena):
            session.clear()
            session.permanent = True
            session["usuario_id"] = usuario["id"]
            session["usuario_nombre"] = usuario["nombre"]
            return redirect(url_for("dashboard"))
        error = "Correo o contraseña incorrectos."
    return render_template("login.html", error=error, dropbox_ok=dropbox_service.disponible)


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/usuario/cambiar-contrasena", methods=["GET", "POST"])
@login_required
def cambiar_contrasena():
    error = None
    mensaje = None
    if request.method == "POST":
        actual = request.form.get("contrasena_actual", "")
        nueva = request.form.get("contrasena_nueva", "")
        confirmacion = request.form.get("contrasena_confirmacion", "")

        conn = get_connection()
        usuario = conn.execute(
            "SELECT * FROM usuarios WHERE id = ?",
            (session["usuario_id"],),
        ).fetchone()
        if not usuario or not check_password_hash(usuario["contrasena_hash"], actual):
            error = "La contraseña actual no es correcta."
        elif len(nueva) < 12:
            error = "La contraseña nueva debe tener al menos 12 caracteres."
        elif nueva != confirmacion:
            error = "La confirmación no coincide con la contraseña nueva."
        else:
            conn.execute(
                "UPDATE usuarios SET contrasena_hash = ? WHERE id = ?",
                (generate_password_hash(nueva), session["usuario_id"]),
            )
            conn.commit()
            mensaje = "Contraseña cambiada correctamente."
        conn.close()

    return render_template(
        "cambiar_contrasena.html",
        error=error,
        mensaje=mensaje,
        dropbox_ok=dropbox_service.disponible,
    )


# ── DASHBOARD ──────────────────────────────────────────────────────────────────
@app.route("/dashboard")
@login_required
def dashboard():
    conn = get_connection()
    work_clean, fda_clean = _rutas_permitidas_dropbox()

    like_work = f"{work_clean}/%"
    like_fda = f"{fda_clean}/%"

    lista_viajeros = viajeros_desde_work(conn)
    total_viajeros = len(lista_viajeros)
    recientes = lista_viajeros[:8]

    total_carpetas = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 1
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND (
               lower(path_display) LIKE ? OR lower(path_display) = ?
               OR lower(path_display) LIKE ? OR lower(path_display) = ?
             )""",
        (like_work, work_clean, like_fda, fda_clean),
    ).fetchone()[0]

    total_archivos = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 0
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND (
               lower(path_display) LIKE ? OR lower(path_display) = ?
               OR lower(path_display) LIKE ? OR lower(path_display) = ?
             )""",
        (like_work, work_clean, like_fda, fda_clean),
    ).fetchone()[0]

    archivos_modificados_semana = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 0
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND datetime(server_modified) >= datetime('now', '-7 days')
             AND (
               lower(path_display) LIKE ? OR lower(path_display) = ?
               OR lower(path_display) LIKE ? OR lower(path_display) = ?
             )""",
        (like_work, work_clean, like_fda, fda_clean),
    ).fetchone()[0]

    carpetas_recientes = [
        dict(r)
        for r in conn.execute(
            """SELECT name, path_display, server_modified
               FROM dropbox_cache
               WHERE is_folder = 1
                 AND name NOT LIKE '.tmp%'
                 AND name NOT LIKE '.%'
                 AND lower(path_display) NOT LIKE '%/borradores/%'
                 AND lower(path_display) NOT LIKE '%/inactivos/%'
                 AND lower(path_display) NOT LIKE '%/usados/%'
                 AND lower(path_display) NOT LIKE '%/pasados/%'
                 AND lower(path_display) NOT LIKE '%/años pasados/%'
                 AND lower(path_display) NOT LIKE '%/anos pasados/%'
                 AND lower(path_display) NOT LIKE '%/cuentas/%'
                 AND lower(path_display) NOT LIKE '%/declaracion%'
                 AND lower(name) NOT LIKE '%borrador%'
                 AND lower(name) NOT LIKE '%iva%'
                 AND lower(name) NOT LIKE '%facturas%'
                 AND name NOT GLOB '[0-9]*'
                 AND upper(name) NOT LIKE 'ENE %'
                 AND upper(name) NOT LIKE 'FEB %'
                 AND upper(name) NOT LIKE 'MAR %'
                 AND upper(name) NOT LIKE 'ABR %'
                 AND upper(name) NOT LIKE 'ABRIL %'
                 AND upper(name) NOT LIKE 'MAY %'
                 AND upper(name) NOT LIKE 'JUN %'
                 AND upper(name) NOT LIKE 'JUL %'
                 AND upper(name) NOT LIKE 'AGO %'
                 AND upper(name) NOT LIKE 'SEP %'
                 AND upper(name) NOT LIKE 'OCT %'
                 AND upper(name) NOT LIKE 'NOV %'
                 AND upper(name) NOT LIKE 'DIC %'
                 AND (
                   lower(path_display) LIKE ? OR lower(path_display) = ?
                   OR lower(path_display) LIKE ? OR lower(path_display) = ?
                 )
               ORDER BY
                 CASE WHEN server_modified IS NOT NULL AND substr(server_modified, 1, 4) != '1970' THEN 0 ELSE 1 END,
                 server_modified DESC,
                 name ASC
               LIMIT 8""",
            (like_work, work_clean, like_fda, fda_clean),
        ).fetchall()
    ]

    documentos_word = [
        dict(r)
        for r in conn.execute(
            """SELECT name, path_display, server_modified
               FROM dropbox_cache
               WHERE is_folder = 0
                 AND name NOT LIKE '.tmp%'
                 AND name NOT LIKE '.%'
                 AND (
                   lower(path_display) LIKE ?
                   OR lower(path_display) LIKE ?
                 )
               ORDER BY server_modified DESC
               LIMIT 10""",
            (like_work, like_fda),
        ).fetchall()
    ]
    conn.close()

    return render_template(
        "dashboard.html",
        total_viajeros=total_viajeros,
        archivos_modificados_semana=archivos_modificados_semana,
        total_carpetas=total_carpetas,
        total_archivos=total_archivos,
        recientes=recientes,
        carpetas_recientes=carpetas_recientes,
        documentos_word=documentos_word,
        dropbox_ok=dropbox_service.disponible,
        sync_state=get_dropbox_sync_state(),
    )


# ── REGISTRAR VIAJERO ──────────────────────────────────────────────────────────
@app.route("/registrar", methods=["GET", "POST"])
@login_required
def viajero_nuevo():
    if request.method == "POST":
        datos = {
            "nombres": request.form.get("nombres", "").strip(),
            "apellidos": request.form.get("apellidos", "").strip(),
            "nacionalidad": request.form.get("nacionalidad", "").strip(),
            "telefono": request.form.get("telefono", "").strip(),
            "email": request.form.get("email", "").strip(),
            "observaciones": request.form.get("observaciones", "").strip(),
        }
        errores = _validar_datos_viajero(datos)
        if errores:
            return render_template(
                "registrar.html",
                datos=datos,
                errores=errores,
                hay_archivo=bool(request.files.get("documento") and request.files["documento"].filename),
                dropbox_ok=dropbox_service.disponible,
            ), 400

        conn = get_connection()
        cursor = conn.execute(
            """INSERT INTO viajeros (nombres, apellidos, nacionalidad, telefono, email, observaciones, creado_por)
               VALUES (?, ?, ?, ?, ?, ?, ?)""",
            (
                datos["nombres"],
                datos["apellidos"],
                datos["nacionalidad"],
                datos["telefono"],
                datos["email"],
                datos["observaciones"],
                session["usuario_id"],
            ),
        )
        viajero_id = cursor.lastrowid
        ahora_iso = datetime.now().isoformat(timespec="seconds")
        entradas_cache = []

        carpeta_res = dropbox_service.crear_carpeta_cliente(
            datos["nombres"], datos["apellidos"]
        )
        ruta_carpeta_dbx = carpeta_res.get("ruta_carpeta", "")
        nombre_carpeta_dbx = carpeta_res.get("nombre_carpeta", "")

        if carpeta_res.get("ok") and ruta_carpeta_dbx:
            entradas_cache.append({
                "dropbox_id": ruta_carpeta_dbx.lower(),
                "name": nombre_carpeta_dbx,
                "path_lower": ruta_carpeta_dbx.lower(),
                "path_display": ruta_carpeta_dbx,
                "size": 0,
                "server_modified": "1970-01-01T00:00:00",
                "is_folder": 1,
            })

            nombre_ficha = _limpiar_nombre_dropbox(
                f"ficha_{datos['nombres']}_{datos['apellidos']}"
            ) + ".txt"
            contenido_ficha = (
                f"FICHA DE VIAJERO - SITRAVEL\n"
                f"Fecha de registro: {ahora_iso}\n"
                f"Nombres: {datos['nombres'] or '—'}\n"
                f"Apellidos: {datos['apellidos'] or '—'}\n"
                f"Nacionalidad: {datos['nacionalidad'] or '—'}\n"
                f"Teléfono: {datos['telefono'] or '—'}\n"
                f"Correo: {datos['email'] or '—'}\n"
                f"Observaciones: {datos['observaciones'] or '—'}\n"
            ).encode("utf-8")

            ficha_res = dropbox_service.subir_en_carpeta(
                ruta_carpeta_dbx, nombre_ficha, contenido_ficha
            )
            if ficha_res.get("ok"):
                ruta_ficha = ficha_res["ruta_dropbox"]
                nombre_ficha_final = ficha_res.get("nombre_archivo", nombre_ficha)
                conn.execute(
                    """INSERT INTO documentos (viajero_id, nombre_archivo, tipo, ruta_dropbox, subido_por)
                       VALUES (?, ?, ?, ?, ?)""",
                    (viajero_id, nombre_ficha_final, "ficha", ruta_ficha, session["usuario_id"]),
                )
                entradas_cache.append({
                    "dropbox_id": ruta_ficha.lower(),
                    "name": nombre_ficha_final,
                    "path_lower": ruta_ficha.lower(),
                    "path_display": ruta_ficha,
                    "size": len(contenido_ficha),
                    "server_modified": ficha_res.get("server_modified", ahora_iso),
                    "is_folder": 0,
                })
            else:
                print("[DROPBOX FICHA ERROR]", ficha_res.get("mensaje"))
        else:
            print("[DROPBOX CARPETA ERROR]", carpeta_res.get("mensaje"))

        archivo = request.files.get("documento")
        if archivo and archivo.filename:
            contenido = archivo.read()
            nombre_limpio = _limpiar_nombre_dropbox(archivo.filename)
            es_fda = nombre_limpio.lower().endswith(".pdf") or "fda" in nombre_limpio.lower()

            if es_fda:
                adj_res = dropbox_service.subir_archivo(
                    nombre_limpio, contenido, carpeta="fda"
                )
                tipo_doc = "fda"
            elif carpeta_res.get("ok") and ruta_carpeta_dbx:
                adj_res = dropbox_service.subir_en_carpeta(
                    ruta_carpeta_dbx, nombre_limpio, contenido
                )
                tipo_doc = "adjunto"
            else:
                adj_res = dropbox_service.subir_archivo(
                    nombre_limpio, contenido, carpeta="work"
                )
                tipo_doc = "adjunto"

            if adj_res.get("ok"):
                ruta_adj = adj_res["ruta_dropbox"]
                nombre_adj_final = adj_res.get("nombre_archivo", nombre_limpio)
                conn.execute(
                    """INSERT INTO documentos (viajero_id, nombre_archivo, tipo, ruta_dropbox, subido_por)
                       VALUES (?, ?, ?, ?, ?)""",
                    (viajero_id, nombre_adj_final, tipo_doc, ruta_adj, session["usuario_id"]),
                )
                entradas_cache.append({
                    "dropbox_id": ruta_adj.lower(),
                    "name": nombre_adj_final,
                    "path_lower": ruta_adj.lower(),
                    "path_display": ruta_adj,
                    "size": len(contenido),
                    "server_modified": adj_res.get("server_modified", ahora_iso),
                    "is_folder": 0,
                })
            else:
                print("[DROPBOX ADJUNTO ERROR]", adj_res.get("mensaje"))

        conn.commit()
        conn.close()

        if entradas_cache:
            try:
                upsert_dropbox_entries(entradas_cache)
            except Exception as e:
                print("[SQLITE CACHE ERROR]", e)

        return redirect(url_for("viajeros_buscar"))
    return render_template("registrar.html", dropbox_ok=dropbox_service.disponible)

def _resultados_busqueda_viajeros(q):
    resultados = []
    if not q:
        return resultados

    conn = get_connection()
    try:
        like = f"%{q}%"
        filas_viajeros = conn.execute(
            """SELECT * FROM viajeros
               WHERE nombres LIKE ? OR apellidos LIKE ? OR telefono LIKE ? OR email LIKE ?
               ORDER BY apellidos""",
            (like, like, like, like),
        ).fetchall()
    finally:
        conn.close()

    resultados = [dict(row) for row in filas_viajeros]

    carpetas_dbx = query_dropbox_carpetas_local(termino=q, limite=50)
    for carpeta in carpetas_dbx:
        nombre = carpeta.get("name", "")
        ruta = carpeta.get("path_display") or carpeta.get("path_lower") or ""
        if not _es_ruta_permitida(ruta):
            continue
        if nombre.startswith(".") or nombre.startswith(".tmp"):
            continue

        fecha_raw = (carpeta.get("server_modified") or "")[:10]
        fecha_limpia = "—" if (not fecha_raw or fecha_raw == "1970-01-01") else fecha_raw
        origen_lbl = "Dropbox / FDAs" if "/fda" in ruta.casefold() else "Dropbox / work"

        resultados.append({
            "id": f"dbx:{ruta}",
            "nombres": nombre,
            "apellidos": "(Carpeta Dropbox)",
            "nacionalidad": origen_lbl,
            "telefono": "—",
            "email": None,
            "fecha_registro": fecha_limpia,
            "es_carpeta_dropbox": True,
            "ruta_dropbox": ruta,
        })

    return resultados


def _nuevo_csv_writer():
    output = io.StringIO(newline="")
    return output, csv.writer(output, delimiter=";", lineterminator="\r\n")


@app.route("/buscar/exportar-csv")
@login_required
def exportar_viajeros_csv():
    q = request.args.get("q", "").strip()
    if not q:
        abort(400, description="Se requiere un término de búsqueda para exportar.")

    resultados = _resultados_busqueda_viajeros(q)
    output, writer = _nuevo_csv_writer()
    writer.writerow([
        "Nombre completo",
        "Nacionalidad / origen",
        "Teléfono",
        "Ubicación",
        "Registrado",
    ])
    for viajero in resultados:
        nombre_completo = " ".join(
            parte for parte in (
                viajero.get("nombres", ""),
                viajero.get("apellidos", ""),
            )
            if parte
        )
        writer.writerow([
            nombre_completo,
            viajero.get("nacionalidad") or "",
            viajero.get("telefono") or "",
            viajero.get("ruta_dropbox") or "",
            viajero.get("fecha_registro") or "",
        ])

    return send_file(
        io.BytesIO(output.getvalue().encode("utf-8-sig")),
        mimetype="text/csv; charset=utf-8",
        as_attachment=True,
        download_name="viajeros_sitravel.csv",
    )


@app.route("/buscar/exportar-excel")
@login_required
def exportar_viajeros_excel():
    q = request.args.get("q", "").strip()
    if not q:
        abort(400, description="Se requiere un término de búsqueda para exportar.")

    resultados = _resultados_busqueda_viajeros(q)
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Viajeros"
    hoja.sheet_view.showGridLines = False
    hoja.freeze_panes = "A4"
    hoja.sheet_properties.pageSetUpPr.fitToPage = True
    hoja.page_setup.orientation = "landscape"
    hoja.page_setup.fitToWidth = 1
    hoja.page_setup.fitToHeight = 0
    hoja.print_title_rows = "1:3"

    encabezados = [
        "Nombre completo",
        "Nacionalidad / origen",
        "Teléfono",
        "Ubicación",
        "Registrado",
    ]
    ultima_columna = len(encabezados)
    hoja.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ultima_columna)
    titulo = hoja.cell(row=1, column=1, value="Resultados de búsqueda — SITRAVEL")
    titulo.font = Font(name="Aptos Display", size=16, bold=True, color="FFFFFF")
    titulo.fill = PatternFill("solid", fgColor="17365D")
    titulo.alignment = Alignment(vertical="center")
    hoja.row_dimensions[1].height = 30

    hoja.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ultima_columna)
    subtitulo = hoja.cell(
        row=2,
        column=1,
        value=f"Búsqueda: {q}  |  Resultados: {len(resultados)}",
    )
    subtitulo.font = Font(name="Aptos", size=10, color="44546A")
    subtitulo.fill = PatternFill("solid", fgColor="D9EAF7")
    subtitulo.alignment = Alignment(vertical="center")
    hoja.row_dimensions[2].height = 22
    hoja.row_dimensions[3].height = 8

    encabezado_fill = PatternFill("solid", fgColor="1F4E78")
    for columna, encabezado in enumerate(encabezados, start=1):
        celda = hoja.cell(row=4, column=columna, value=encabezado)
        celda.font = Font(name="Aptos", bold=True, color="FFFFFF")
        celda.fill = encabezado_fill
        celda.alignment = Alignment(vertical="center", wrap_text=True)
    hoja.row_dimensions[4].height = 28

    def texto_seguro_excel(valor):
        texto = str(valor or "")
        if texto.startswith(("=", "+", "-", "@")):
            return "'" + texto
        return texto

    anchos_columnas = (34, 26, 20, 72, 18)
    for fila_excel, viajero in enumerate(resultados, start=5):
        nombre_completo = " ".join(
            parte for parte in (
                viajero.get("nombres", ""),
                viajero.get("apellidos", ""),
            )
            if parte
        )
        valores = [
            nombre_completo,
            viajero.get("nacionalidad") or "",
            viajero.get("telefono") or "",
            viajero.get("ruta_dropbox") or "",
            viajero.get("fecha_registro") or "",
        ]
        lineas_estimadas = max(
            max(1, (len(str(valor or "")) + ancho - 1) // ancho)
            for valor, ancho in zip(valores, anchos_columnas)
        )
        for columna, valor in enumerate(valores, start=1):
            celda = hoja.cell(
                row=fila_excel,
                column=columna,
                value=texto_seguro_excel(valor),
            )
            celda.alignment = Alignment(
                vertical="top",
                wrap_text=columna in {1, 2, 4},
            )
        hoja.row_dimensions[fila_excel].height = min(90, max(30, 15 * lineas_estimadas))

    for columna, ancho in enumerate(anchos_columnas, start=1):
        hoja.column_dimensions[chr(64 + columna)].width = ancho

    ultima_fila = max(4, hoja.max_row)
    if resultados:
        tabla = Table(
            displayName="ResultadosViajeros",
            ref=f"A4:E{ultima_fila}",
        )
        tabla.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        hoja.add_table(tabla)
    else:
        hoja.auto_filter.ref = f"A4:E{ultima_fila}"

    salida = io.BytesIO()
    libro.save(salida)
    salida.seek(0)
    return send_file(
        salida,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="viajeros_sitravel.xlsx",
    )


# ── BUSCAR ─────────────────────────────────────────────────────────────────────
@app.route("/buscar")
@login_required
def viajeros_buscar():
    q = request.args.get("q", "").strip()
    resultados = _resultados_busqueda_viajeros(q)
    archivos_formateados = []
    recientes_viajeros = []
    recientes_archivos = []
    limite_archivos = 80

    if q:
        filas_dbx = query_dropbox_local(termino=q, limite=limite_archivos)
        for fila in filas_dbx:
            if fila.get("is_folder"):
                continue
            nombre = fila.get("name", "")
            ruta = fila.get("path_display") or fila.get("path_lower") or ""
            if not _es_ruta_permitida(ruta):
                continue
            if nombre.startswith(".") or nombre.startswith(".tmp"):
                continue
            area, carpeta = area_y_carpeta(ruta)
            archivos_formateados.append({
                "nombre": nombre,
                "ruta": ruta,
                "modificado": fila.get("server_modified", ""),
                "tamanio": fila.get("size", 0),
                "tipo": tipo_archivo(nombre),
                "area": area,
                "carpeta": carpeta,
            })
    else:
        # Pantalla vacía: últimos viajeros registrados y últimos archivos modificados.
        work_clean, fda_clean = _rutas_permitidas_dropbox()
        conn = get_connection()
        try:
            recientes_viajeros = [
                dict(r) for r in conn.execute(
                    "SELECT * FROM viajeros ORDER BY id DESC LIMIT 8"
                ).fetchall()
            ]
            filas_archivos = conn.execute(
                """SELECT name, path_display, server_modified
                   FROM dropbox_cache
                   WHERE is_folder = 0
                     AND name NOT LIKE '.tmp%'
                     AND name NOT LIKE '.%'
                     AND (lower(path_display) LIKE ? OR lower(path_display) LIKE ?)
                   ORDER BY server_modified DESC
                   LIMIT 10""",
                (f"{work_clean}/%", f"{fda_clean}/%"),
            ).fetchall()
        finally:
            conn.close()
        for fila in filas_archivos:
            ruta = fila["path_display"]
            area, carpeta = area_y_carpeta(ruta)
            recientes_archivos.append({
                "nombre": fila["name"],
                "ruta": ruta,
                "modificado": fila["server_modified"] or "",
                "tipo": tipo_archivo(fila["name"]),
                "area": area,
                "carpeta": carpeta,
            })

    total_registrados = sum(1 for r in resultados if not r.get("es_carpeta_dropbox"))
    total_carpetas = len(resultados) - total_registrados

    resultados_dropbox = {
        "ok": True,
        "archivos": archivos_formateados,
        "mensaje": None,
        "limitado": len(archivos_formateados) >= limite_archivos,
    }

    if request.headers.get("Accept") == "application/json" or request.args.get("format") == "json":
        return jsonify({
            "status": "ok",
            "viajeros": resultados,
            "resultados_dropbox": resultados_dropbox,
        })

    return render_template(
        "buscar.html",
        resultados=resultados,
        resultados_dropbox=resultados_dropbox,
        total_registrados=total_registrados,
        total_carpetas=total_carpetas,
        recientes_viajeros=recientes_viajeros,
        recientes_archivos=recientes_archivos,
        query=q,
        dropbox_ok=dropbox_service.disponible,
    )


# ── DETALLE ────────────────────────────────────────────────────────────────────
@app.route("/viajero/<int:vid>")
@login_required
def viajero_detalle(vid):
    conn = get_connection()
    viajero = conn.execute("SELECT * FROM viajeros WHERE id = ?", (vid,)).fetchone()
    documentos = conn.execute(
        "SELECT * FROM documentos WHERE viajero_id = ? ORDER BY fecha_subida DESC", (vid,)
    ).fetchall()
    conn.close()
    if not viajero:
        return redirect(url_for("viajeros_buscar"))
    return render_template(
        "detalle.html",
        viajero=viajero,
        documentos=documentos,
        dropbox_ok=dropbox_service.disponible,
    )


# ── EDITAR VIAJERO ─────────────────────────────────────────────────────────────
@app.route("/viajero/<int:vid>/editar", methods=["GET", "POST"])
@login_required
def viajero_editar(vid):
    conn = get_connection()
    viajero = conn.execute("SELECT * FROM viajeros WHERE id = ?", (vid,)).fetchone()
    if not viajero:
        conn.close()
        return redirect(url_for("viajeros_buscar"))

    if request.method == "POST":
        datos = {
            "nombres": request.form.get("nombres", "").strip(),
            "apellidos": request.form.get("apellidos", "").strip(),
            "nacionalidad": request.form.get("nacionalidad", "").strip(),
            "telefono": request.form.get("telefono", "").strip(),
            "email": request.form.get("email", "").strip(),
            "observaciones": request.form.get("observaciones", "").strip(),
            "id": vid,
        }
        errores = _validar_datos_viajero(datos)
        if errores:
            conn.close()
            return render_template(
                "editar.html",
                viajero=viajero,
                datos=datos,
                errores=errores,
                dropbox_ok=dropbox_service.disponible,
            ), 400

        conn.execute(
            """UPDATE viajeros
               SET nombres=:nombres, apellidos=:apellidos, nacionalidad=:nacionalidad,
                   telefono=:telefono, email=:email, observaciones=:observaciones
               WHERE id=:id""",
            datos,
        )
        conn.commit()
        conn.close()
        return redirect(url_for("viajero_detalle", vid=vid))

    conn.close()
    return render_template("editar.html", viajero=viajero, dropbox_ok=dropbox_service.disponible)


# ── ELIMINAR VIAJERO ───────────────────────────────────────────────────────────
@app.route("/viajero/<int:vid>/eliminar", methods=["POST"])
@login_required
def viajero_eliminar(vid):
    # Elimina solo el registro del sistema. Los archivos y carpetas de Dropbox
    # no se tocan: la carpeta del cliente puede contener histórico previo al
    # sistema y nunca debe borrarse desde la aplicación.
    conn = get_connection()
    conn.execute("DELETE FROM documentos WHERE viajero_id = ?", (vid,))
    conn.execute("DELETE FROM viajeros WHERE id = ?", (vid,))
    conn.commit()
    conn.close()
    flash("Registro eliminado del sistema. Los archivos en Dropbox se conservaron.", "success")
    return redirect(url_for("viajeros_buscar"))


# ── DROPBOX ────────────────────────────────────────────────────────────────────
@app.route("/dropbox")
@login_required
def dropbox_ver():
    ruta_work_raiz = (
        (dropbox_service.folder_work or "/work").strip().rstrip("/") or "/"
    )
    ruta_work = (request.args.get("ruta") or ruta_work_raiz).strip().rstrip("/") or "/"
    ruta_work_normalizada = ruta_work.casefold()
    raiz_work_normalizada = ruta_work_raiz.casefold()
    ruta_raiz_normalizada = raiz_work_normalizada.rstrip("/")
    if (
        not ruta_work.startswith("/")
        or any(segmento in {".", ".."} for segmento in ruta_work.split("/"))
        or not (
            ruta_work_normalizada == raiz_work_normalizada
            or ruta_work_normalizada.startswith(ruta_raiz_normalizada + "/")
        )
    ):
        abort(404)

    ruta_work_relativa = ""
    if ruta_work_normalizada != raiz_work_normalizada:
        ruta_work_relativa = ruta_work[len(ruta_work_raiz):].strip("/")

    result_work = dropbox_service.listar_carpeta(ruta_work)
    if ruta_work_relativa:
        result_fda = {
            "ok": True,
            "modo": "oculto",
            "ruta": dropbox_service.folder_fda,
            "archivos": [],
            "mensaje": None,
        }
    else:
        result_fda = dropbox_service.listar_carpeta(dropbox_service.folder_fda)
    ruta_fda_raiz = (
        result_fda.get("ruta")
        or dropbox_service.folder_fda
        or "/FDAs"
    )
    modo_cache = (
        result_work.get("modo") == "cache" or result_fda.get("modo") == "cache"
    )

    filtro_tipo = request.args.get("tipo", "").strip().casefold()
    if filtro_tipo not in {"", "archivo", "carpeta"}:
        abort(400, description="El tipo de archivo seleccionado no es válido.")

    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()
    try:
        desde_date = date.fromisoformat(fecha_desde) if fecha_desde else None
        hasta_date = date.fromisoformat(fecha_hasta) if fecha_hasta else None
    except ValueError:
        abort(400, description="Las fechas del filtro no son válidas.")
    if desde_date and hasta_date and desde_date > hasta_date:
        abort(400, description="La fecha inicial no puede ser posterior a la fecha final.")
    fecha_desde = desde_date.isoformat() if desde_date else ""
    fecha_hasta = hasta_date.isoformat() if hasta_date else ""

    def filtrar_archivos(archivos):
        filtrados = []
        for archivo in archivos:
            es_carpeta = archivo.get("tipo") == "Carpeta"
            if filtro_tipo == "carpeta" and not es_carpeta:
                continue
            if filtro_tipo == "archivo" and es_carpeta:
                continue

            fecha_modificacion = (archivo.get("modificado") or "")[:10]
            if fecha_desde and (
                not fecha_modificacion or fecha_modificacion < fecha_desde
            ):
                continue
            if fecha_hasta and (
                not fecha_modificacion or fecha_modificacion > fecha_hasta
            ):
                continue
            filtrados.append(archivo)
        return filtrados

    archivos_work_filtrados = filtrar_archivos(
        result_work.get("archivos", [])
    )
    archivos_fda_filtrados = filtrar_archivos(
        result_fda.get("archivos", [])
    )

    limite_pagina = 20

    def paginar_archivos(archivos, parametro):
        total = len(archivos)
        total_paginas = max(1, (total + limite_pagina - 1) // limite_pagina)
        pagina = request.args.get(parametro, type=int) or 1
        pagina = min(max(pagina, 1), total_paginas)
        inicio = (pagina - 1) * limite_pagina
        return (
            archivos[inicio:inicio + limite_pagina],
            pagina,
            total_paginas,
            total,
        )

    def url_pagina(parametro, pagina):
        parametros = request.args.to_dict()
        parametros[parametro] = pagina
        return url_for("dropbox_ver", **parametros)

    def enlaces_paginacion(parametro, pagina, total_paginas):
        primera = max(1, pagina - 1)
        ultima = min(total_paginas, pagina + 1)
        return [
            (numero, url_pagina(parametro, numero))
            for numero in range(primera, ultima + 1)
        ]

    (
        archivos_work,
        pagina_work,
        total_paginas_work,
        total_archivos_work,
    ) = paginar_archivos(archivos_work_filtrados, "work_page")
    (
        archivos_fda,
        pagina_fda,
        total_paginas_fda,
        total_archivos_fda,
    ) = paginar_archivos(archivos_fda_filtrados, "fda_page")

    q = "" if ruta_work_relativa else request.args.get("q", "").strip()
    if q:
        locales = [
            {
                "nombre": f.get("name", ""),
                "ruta": f.get("path_display") or f.get("path_lower") or "",
                "tipo": "Carpeta" if f.get("is_folder") else "Archivo",
                "tamanio": f.get("size", 0),
                "modificado": f.get("server_modified", ""),
            }
            for f in query_dropbox_local(termino=q, limite=100)
            if _es_ruta_permitida(
                f.get("path_display") or f.get("path_lower") or ""
            )
        ]
        locales = filtrar_archivos(locales)
        busqueda = {"ok": True, "archivos": locales, "mensaje": None}
    else:
        busqueda = {"ok": True, "archivos": [], "mensaje": None}

    if ruta_work_relativa and result_work.get("ok"):
        save_dropbox_recent_folder(
            ruta_work,
            ruta_work_relativa.rsplit("/", 1)[-1],
            session["usuario_id"],
        )

    ruta_work_normalizada_raiz = ruta_work_raiz.rstrip("/").casefold()
    carpetas_favoritas = [
        carpeta
        for carpeta in get_dropbox_favorites()
        if (
            carpeta["path"].casefold() == ruta_work_normalizada_raiz
            or carpeta["path"].casefold().startswith(ruta_work_normalizada_raiz + "/")
        )
    ]
    recientes_work = [
        carpeta
        for carpeta in get_dropbox_recent_folders()
        if (
            carpeta["path"].casefold() == ruta_work_normalizada_raiz
            or carpeta["path"].casefold().startswith(ruta_work_normalizada_raiz + "/")
        )
    ]
    ruta_work_breadcrumbs = []
    ruta_acumulada = ruta_work_raiz.rstrip("/")
    for segmento in ruta_work_relativa.split("/") if ruta_work_relativa else []:
        ruta_acumulada = f"{ruta_acumulada}/{segmento}" if ruta_acumulada else f"/{segmento}"
        ruta_work_breadcrumbs.append({"name": segmento, "path": ruta_acumulada})

    return render_template(
        "dropbox.html",
        archivos_work=archivos_work,
        archivos_fda=archivos_fda,
        result_work=result_work,
        result_fda=result_fda,
        modo_cache=modo_cache,
        ruta_work=ruta_work,
        ruta_work_raiz=ruta_work_raiz,
        ruta_work_relativa=ruta_work_relativa,
        ruta_work_breadcrumbs=ruta_work_breadcrumbs,
        ruta_fda_raiz=ruta_fda_raiz,
        filtro_tipo=filtro_tipo,
        filtro_desde=fecha_desde,
        filtro_hasta=fecha_hasta,
        limite_pagina=limite_pagina,
        pagina_work=pagina_work,
        total_paginas_work=total_paginas_work,
        total_archivos_work=total_archivos_work,
        enlaces_paginacion_work=enlaces_paginacion(
            "work_page", pagina_work, total_paginas_work
        ),
        url_anterior_work=(
            url_pagina("work_page", pagina_work - 1) if pagina_work > 1 else None
        ),
        url_siguiente_work=(
            url_pagina("work_page", pagina_work + 1)
            if pagina_work < total_paginas_work
            else None
        ),
        pagina_fda=pagina_fda,
        total_paginas_fda=total_paginas_fda,
        total_archivos_fda=total_archivos_fda,
        enlaces_paginacion_fda=enlaces_paginacion(
            "fda_page", pagina_fda, total_paginas_fda
        ),
        url_anterior_fda=(
            url_pagina("fda_page", pagina_fda - 1) if pagina_fda > 1 else None
        ),
        url_siguiente_fda=(
            url_pagina("fda_page", pagina_fda + 1)
            if pagina_fda < total_paginas_fda
            else None
        ),
        dropbox_ok=dropbox_service.disponible,
        query=q,
        busqueda=busqueda,
        carpetas_favoritas=carpetas_favoritas,
        rutas_favoritas=get_dropbox_favorite_paths(),
        carpetas_recientes=recientes_work,
        historial_sincronizacion=get_dropbox_sync_history(),
    )


@app.route("/api/dropbox/sincronizar", methods=["POST"])
@login_required
def sincronizar_dropbox_api():
    """Inicia la actualización del índice local desde Dropbox en segundo plano."""
    if not dropbox_service.disponible:
        return jsonify({
            "status": "error",
            "mensaje": "Faltan credenciales de Dropbox en .env (DROPBOX_REFRESH_TOKEN/APP_KEY o DROPBOX_ACCESS_TOKEN).",
        }), 400

    with dropbox_sync_jobs_lock:
        for existing_job_id, job in dropbox_sync_jobs.items():
            if job["status"] == "running":
                return jsonify({
                    "status": "running",
                    "job_id": existing_job_id,
                    "mensaje": "Ya hay una sincronización en progreso.",
                }), 409

        job_id = uuid.uuid4().hex
        start_dropbox_sync_history(job_id, session["usuario_id"])
        dropbox_sync_jobs[job_id] = {
            "status": "running",
            "mensaje": "Sincronizando con Dropbox...",
            "actualizado": time.time(),
        }

    thread = threading.Thread(
        target=_ejecutar_sincronizacion_dropbox,
        args=(job_id,),
        daemon=True,
        name=f"dropbox-sync-{job_id}",
    )
    thread.start()
    return jsonify({
        "status": "running",
        "job_id": job_id,
        "mensaje": "Sincronización iniciada.",
    }), 202


@app.route("/api/dropbox/sincronizar/<job_id>", methods=["GET"])
@login_required
def sincronizar_dropbox_estado_api(job_id):
    with dropbox_sync_jobs_lock:
        job = dropbox_sync_jobs.get(job_id)
        if job is None:
            return jsonify({
                "status": "error",
                "mensaje": "La sincronización no existe o ya expiró.",
            }), 404
        snapshot = dict(job)
        snapshot.pop("actualizado", None)

    if snapshot["status"] != "running":
        with dropbox_sync_jobs_lock:
            snapshot_jobs = [
                (key, value)
                for key, value in dropbox_sync_jobs.items()
                if key != job_id or value["actualizado"] > time.time() - 3600
            ]
            dropbox_sync_jobs.clear()
            dropbox_sync_jobs.update(dict(snapshot_jobs))

    return jsonify(snapshot)


@app.route("/dropbox/vista-previa")
@login_required
def dropbox_vista_previa():
    ruta = request.args.get("ruta", "").strip()
    try:
        nombre, contenido = dropbox_service.descargar_archivo(ruta)
        ext = os.path.splitext(nombre.lower())[1]
        mime_map = {
            ".pdf": "application/pdf",
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".webp": "image/webp",
            ".bmp": "image/bmp",
            ".txt": "text/plain; charset=utf-8",
            ".csv": "text/csv; charset=utf-8",
        }
        mimetype = mime_map.get(ext)
        if not mimetype:
            return "Este tipo de archivo no soporta vista previa en el navegador.", 400

        return send_file(
            io.BytesIO(contenido),
            mimetype=mimetype,
            as_attachment=False,
            download_name=nombre,
        )
    except Exception as e:
        return f"No se pudo cargar la vista previa de Dropbox: {str(e)}", 400


@app.route("/dropbox/descargar")
@login_required
def dropbox_descargar():
    ruta = request.args.get("ruta", "").strip()
    try:
        nombre, contenido = dropbox_service.descargar_archivo(ruta)
        return send_file(
            io.BytesIO(contenido),
            mimetype="application/octet-stream",
            as_attachment=True,
            download_name=nombre,
        )
    except Exception as e:
        return f"No se pudo descargar el archivo de Dropbox: {str(e)}", 400


def _redirect_dropbox_after_action(reset_area=None):
    work_root = (dropbox_service.folder_work or "/work").strip().rstrip("/") or "/"
    ruta_retorno = request.args.get("return_ruta", work_root).strip().rstrip("/") or "/"
    if not _ruta_dropbox_bajo_raiz(ruta_retorno, work_root):
        ruta_retorno = work_root

    parametros = {}
    if ruta_retorno.casefold() != work_root.casefold():
        parametros["ruta"] = ruta_retorno
    for key in ("q", "tipo", "desde", "hasta"):
        value = request.args.get(key, "").strip()
        if value:
            parametros[key] = value
    for key in ("work_page", "fda_page"):
        page = request.args.get(key, type=int)
        if page and page > 1:
            parametros[key] = page

    if reset_area == "work":
        parametros["work_page"] = 1
    elif reset_area == "fda":
        parametros["fda_page"] = 1
    return redirect(url_for("dropbox_ver", **parametros))


@app.route("/dropbox/favorito/toggle", methods=["POST"])
@login_required
def dropbox_toggle_favorito():
    ruta = request.args.get("path", "").strip().rstrip("/")
    work_root = (dropbox_service.folder_work or "/work").strip().rstrip("/") or "/"
    if not _ruta_dropbox_bajo_raiz(ruta, work_root):
        abort(400, description="La carpeta seleccionada no pertenece a Work.")

    nombre = request.args.get("name", "").strip() or ruta.rsplit("/", 1)[-1]
    agregada = toggle_dropbox_favorite(ruta, nombre, session["usuario_id"])
    flash(
        "Carpeta agregada a Favoritos compartidos."
        if agregada
        else "Carpeta quitada de Favoritos compartidos.",
        "success",
    )
    return _redirect_dropbox_after_action()


@app.route("/dropbox/subir", methods=["POST"])
@login_required
def dropbox_subir():
    area = request.args.get("area", "").strip().casefold()
    ruta = request.args.get("ruta", "").strip().rstrip("/")
    work_root = (dropbox_service.folder_work or "/work").strip().rstrip("/") or "/"
    fda_root = (dropbox_service.folder_fda or "/FDAs").strip().rstrip("/") or "/"

    if area == "work":
        if not _ruta_dropbox_bajo_raiz(ruta, work_root):
            abort(400, description="La carpeta de destino no pertenece a Work.")
    elif area == "fda":
        if ruta.casefold() != fda_root.casefold():
            abort(400, description="La carpeta de destino de FDAs no es válida.")
        ruta = fda_root
    else:
        abort(400, description="El área de Dropbox seleccionada no es válida.")

    if not dropbox_service.disponible:
        flash("Dropbox no está conectado; no se subieron archivos.", "error")
        return _redirect_dropbox_after_action()

    archivos_subida = [
        archivo for archivo in request.files.getlist("archivos")
        if archivo and archivo.filename
    ]
    if not archivos_subida:
        flash("Selecciona al menos un archivo para subir.", "error")
        return _redirect_dropbox_after_action()

    preparados = []
    total_bytes = 0
    for archivo in archivos_subida:
        nombre = _limpiar_nombre_dropbox(archivo.filename)
        extension = os.path.splitext(nombre)[1].casefold()
        if extension not in DROPBOX_UPLOAD_EXTENSIONS:
            flash(
                f"Formato no permitido para «{nombre}». No se subió ningún archivo.",
                "error",
            )
            return _redirect_dropbox_after_action()
        contenido = archivo.read()
        if not contenido:
            flash(f"El archivo «{nombre}» está vacío.", "error")
            return _redirect_dropbox_after_action()
        total_bytes += len(contenido)
        if total_bytes > DROPBOX_UPLOAD_MAX_BYTES:
            flash("El total de archivos seleccionados supera 25 MB.", "error")
            return _redirect_dropbox_after_action()
        preparados.append((nombre, contenido))

    carpeta_resultado = dropbox_service.listar_carpeta(ruta)
    if (
        not carpeta_resultado.get("ok")
        or carpeta_resultado.get("modo") != "real"
    ):
        flash("No se pudo validar la carpeta de destino en Dropbox.", "error")
        return _redirect_dropbox_after_action()

    subidos = 0
    entradas_cache = []
    for nombre, contenido in preparados:
        resultado = dropbox_service.subir_en_carpeta(ruta, nombre, contenido)
        if not resultado.get("ok"):
            app.logger.error(
                "No se pudo subir %s a Dropbox: %s",
                nombre,
                resultado.get("mensaje", "error desconocido"),
            )
            flash(
                f"Se subieron {subidos} de {len(preparados)} archivos. "
                f"No se pudo subir «{nombre}»: {resultado.get('mensaje', 'error desconocido')}",
                "error",
            )
            break

        ruta_final = resultado["ruta_dropbox"]
        entradas_cache.append({
            "dropbox_id": resultado["dropbox_id"],
            "name": resultado["nombre_archivo"],
            "path_lower": ruta_final.casefold(),
            "path_display": ruta_final,
            "size": resultado["size"],
            "server_modified": resultado["server_modified"],
            "is_folder": 0,
        })
        subidos += 1

    if entradas_cache:
        try:
            upsert_dropbox_entries(entradas_cache)
        except Exception:
            app.logger.exception("No se pudo actualizar la caché tras subir archivos a Dropbox.")
            flash(
                "Los archivos se subieron, pero el índice local no pudo actualizarse. "
                "Ejecuta una sincronización.",
                "warning",
            )

    if subidos == len(preparados):
        flash(f"Se subieron {subidos} archivos a Dropbox.", "success")
    return _redirect_dropbox_after_action(reset_area=area)


@app.route("/dropbox/descargar-zip", methods=["POST"])
@login_required
def dropbox_descargar_lote():
    area = request.args.get("area", "").strip().casefold()
    ruta = request.args.get("ruta", "").strip().rstrip("/")
    work_root = (dropbox_service.folder_work or "/work").strip().rstrip("/") or "/"
    fda_root = (dropbox_service.folder_fda or "/FDAs").strip().rstrip("/") or "/"

    if area == "work" and _ruta_dropbox_bajo_raiz(ruta, work_root):
        carpeta = ruta
    elif area == "fda" and ruta.casefold() == fda_root.casefold():
        carpeta = fda_root
    else:
        abort(400, description="La carpeta seleccionada para descargar no es válida.")

    rutas = list(dict.fromkeys(
        ruta.strip().rstrip("/")
        for ruta in request.form.getlist("rutas")
        if ruta and ruta.strip()
    ))
    if not rutas:
        flash("Selecciona al menos un archivo para descargar.", "error")
        return _redirect_dropbox_after_action()
    if len(rutas) > DROPBOX_ZIP_MAX_FILES:
        flash(
            f"El límite por ZIP es de {DROPBOX_ZIP_MAX_FILES} archivos seleccionados.",
            "error",
        )
        return _redirect_dropbox_after_action()

    for ruta_archivo in rutas:
        ruta_archivo = (ruta_archivo or "").strip().rstrip("/")
        if (
            not _es_ruta_permitida(ruta_archivo)
            or any(segmento in {".", ".."} for segmento in ruta_archivo.split("/"))
            or (ruta_archivo.rsplit("/", 1)[0] or "/").casefold() != carpeta.casefold()
        ):
            abort(400, description="La selección contiene una ruta no permitida.")

    if not dropbox_service.disponible:
        flash("Dropbox no está conectado; no se creó el ZIP.", "error")
        return _redirect_dropbox_after_action()

    archivo_zip = tempfile.SpooledTemporaryFile(max_size=8 * 1024 * 1024, mode="w+b")
    total_bytes = 0
    supera_limite = False
    try:
        with zipfile.ZipFile(
            archivo_zip,
            mode="w",
            compression=zipfile.ZIP_DEFLATED,
        ) as paquete:
            for ruta_archivo in rutas:
                nombre, contenido = dropbox_service.descargar_archivo(
                    ruta_archivo,
                    limite_bytes=DROPBOX_ZIP_MAX_BYTES - total_bytes,
                )
                total_bytes += len(contenido)
                if total_bytes > DROPBOX_ZIP_MAX_BYTES:
                    supera_limite = True
                    break
                nombre_zip = "/".join(
                    _limpiar_nombre_dropbox(segmento)
                    for segmento in ruta_archivo.strip("/").split("/")
                )
                paquete.writestr(nombre_zip, contenido)
    except ValueError as exc:
        archivo_zip.close()
        flash(str(exc), "error")
        return _redirect_dropbox_after_action()
    except Exception as exc:
        archivo_zip.close()
        app.logger.exception("No se pudo crear el ZIP de Dropbox.")
        flash(
            f"No se creó el ZIP porque falló la descarga de un archivo: {exc}",
            "error",
        )
        return _redirect_dropbox_after_action()

    if supera_limite:
        archivo_zip.close()
        flash("El ZIP superaría el límite de 100 MB.", "error")
        return _redirect_dropbox_after_action()

    archivo_zip.seek(0)
    respuesta = send_file(
        archivo_zip,
        mimetype="application/zip",
        as_attachment=True,
        download_name=f"SITRAVEL_{area}_{datetime.now():%Y%m%d_%H%M%S}.zip",
    )
    respuesta.call_on_close(archivo_zip.close)
    return respuesta


# ── REPORTES ───────────────────────────────────────────────────────────────────
def _filas_exportacion_reporte(area, desde, hasta, orden_modificacion="desc"):
    conn = get_connection()
    try:
        conn.create_function("fecha_nombre_archivo", 1, _fecha_nombre_archivo)
        conn.create_function("ruta_anos_pasados", 1, _es_ruta_anos_pasados)
        where_sql, params = _condiciones_archivos_reporte(area, desde, hasta)
        orden_sql = "ASC" if orden_modificacion == "asc" else "DESC"
        filas = conn.execute(
            f"""SELECT name, path_display, server_modified,
                      CASE
                        WHEN ruta_anos_pasados(path_display) = 1 OR lower(name) LIKE '%.pdf'
                          THEN fecha_nombre_archivo(name)
                        ELSE date(server_modified, 'localtime')
                      END AS report_date,
                      date(server_modified, 'localtime') AS modified_date, size
                FROM dropbox_cache
                WHERE {where_sql}
                ORDER BY
                  CASE WHEN server_modified IS NOT NULL AND substr(server_modified, 1, 4) != '1970' THEN 0 ELSE 1 END,
                  server_modified {orden_sql},
                  name ASC""",
            params,
        ).fetchall()
    finally:
        conn.close()
    return filas, _rutas_permitidas_dropbox()[1]


def _iter_filas_exportacion_reporte(area, desde, hasta, orden_modificacion="desc"):
    conn = get_connection()
    try:
        conn.create_function("fecha_nombre_archivo", 1, _fecha_nombre_archivo)
        conn.create_function("ruta_anos_pasados", 1, _es_ruta_anos_pasados)
        where_sql, params = _condiciones_archivos_reporte(area, desde, hasta)
        orden_sql = "ASC" if orden_modificacion == "asc" else "DESC"
        cursor = conn.execute(
            f"""SELECT name, path_display, server_modified,
                      CASE
                        WHEN ruta_anos_pasados(path_display) = 1 OR lower(name) LIKE '%.pdf'
                          THEN fecha_nombre_archivo(name)
                        ELSE date(server_modified, 'localtime')
                      END AS report_date,
                      date(server_modified, 'localtime') AS modified_date, size
                FROM dropbox_cache
                WHERE {where_sql}
                ORDER BY
                  CASE WHEN server_modified IS NOT NULL AND substr(server_modified, 1, 4) != '1970' THEN 0 ELSE 1 END,
                  server_modified {orden_sql},
                  name ASC""",
            params,
        )
        for fila in cursor:
            yield fila
    finally:
        conn.close()


@app.route("/reportes/exportar-csv")
@login_required
def exportar_csv():
    try:
        area, desde, hasta = _validar_filtros_reporte(request.args)
        orden_modificacion = _validar_orden_modificacion(request.args)
    except ValueError as exc:
        abort(400, description=str(exc))

    filas, fda_clean = _filas_exportacion_reporte(
        area, desde, hasta, orden_modificacion
    )
    output, writer = _nuevo_csv_writer()
    writer.writerow([
        "Archivo",
        "Área",
        "Ubicación",
        "Fecha usada para reportar",
        "Modificación Dropbox",
        "Tamaño (bytes)",
    ])
    for r in filas:
        ruta = r["path_display"] or ""
        writer.writerow([
            r["name"],
            _area_archivo(ruta, fda_clean),
            ruta,
            r["report_date"] or "",
            r["modified_date"] or "",
            r["size"] or 0,
        ])

    return send_file(
        io.BytesIO(output.getvalue().encode("utf-8-sig")),
        mimetype="text/csv; charset=utf-8",
        as_attachment=True,
        download_name="reporte_documentos_sitravel.csv",
    )


@app.route("/reportes/exportar-excel")
@login_required
def exportar_excel():
    try:
        area, desde, hasta = _validar_filtros_reporte(request.args)
        orden_modificacion = _validar_orden_modificacion(request.args)
    except ValueError as exc:
        abort(400, description=str(exc))

    fda_clean = _rutas_permitidas_dropbox()[1]
    encabezados = [
        "Archivo",
        "Área",
        "Ubicación",
        "Fecha usada para reportar",
        "Modificación Dropbox",
        "Tamaño (bytes)",
    ]

    def texto_seguro_excel(valor):
        texto = str(valor or "")
        if texto.startswith(("=", "+", "-", "@")):
            return "'" + texto
        return texto

    libro = Workbook(write_only=True)
    hoja = libro.create_sheet(title="Documentos")
    hoja.freeze_panes = "A2"
    hoja.append(encabezados)

    for registro in _iter_filas_exportacion_reporte(
        area, desde, hasta, orden_modificacion
    ):
        ruta = registro["path_display"] or ""
        valores = [
            texto_seguro_excel(registro["name"]),
            _area_archivo(ruta, fda_clean),
            texto_seguro_excel(ruta),
            datetime.strptime(registro["report_date"], "%Y-%m-%d").date()
            if registro["report_date"] else None,
            datetime.strptime(registro["modified_date"], "%Y-%m-%d").date()
            if registro["modified_date"] else None,
            registro["size"] or 0,
        ]
        hoja.append(valores)

    archivo_temporal = tempfile.NamedTemporaryFile(
        mode="w+b",
        suffix=".xlsx",
        delete=False,
    )
    ruta_temporal = archivo_temporal.name
    archivo_temporal.close()
    libro.save(ruta_temporal)

    respuesta = send_file(
        ruta_temporal,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="reporte_documentos_sitravel.xlsx",
        conditional=False,
    )
    respuesta.call_on_close(
        lambda: os.unlink(ruta_temporal) if os.path.exists(ruta_temporal) else None
    )
    return respuesta


@app.route("/reportes")
@login_required
def reportes():
    try:
        area, desde, hasta = _validar_filtros_reporte(request.args)
        pagina = int(request.args.get("pagina", "1"))
        orden_modificacion = _validar_orden_modificacion(request.args)
        if pagina < 1:
            raise ValueError("El número de página debe ser mayor que cero.")
    except ValueError as exc:
        abort(400, description=str(exc))

    conn = get_connection()
    conn.create_function("fecha_nombre_archivo", 1, _fecha_nombre_archivo)
    conn.create_function("ruta_anos_pasados", 1, _es_ruta_anos_pasados)
    work_clean, fda_clean = _rutas_permitidas_dropbox()
    like_work = f"{work_clean}/%"
    like_fda = f"{fda_clean}/%"
    where_sql, params = _condiciones_archivos_reporte(area, desde, hasta)

    total_work_carpetas = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 1
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND lower(path_display) LIKE ?""",
        (like_work,),
    ).fetchone()[0]

    work_carpetas_primer_nivel = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 1
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND lower(path_lower) LIKE ?
             AND instr(substr(lower(path_lower), length(?) + 2), '/') = 0""",
        (like_work, work_clean),
    ).fetchone()[0]

    total_work_archivos = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 0
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND lower(path_display) LIKE ?""",
        (like_work,),
    ).fetchone()[0]

    total_fda_archivos = conn.execute(
        """SELECT COUNT(*) FROM dropbox_cache
           WHERE is_folder = 0
             AND name NOT LIKE '.tmp%'
             AND name NOT LIKE '.%'
             AND (lower(path_display) LIKE ? OR lower(path_display) = ?)""",
        (like_fda, fda_clean),
    ).fetchone()[0]

    total_archivos_filtrados = conn.execute(
        f"SELECT COUNT(*) FROM dropbox_cache WHERE {where_sql}",
        params,
    ).fetchone()[0]
    archivos_sin_fecha_nombre = 0
    if desde or hasta:
        where_sin_filtro_fecha, params_sin_filtro_fecha = _condiciones_archivos_reporte(
            area, "", ""
        )
        archivos_sin_fecha_nombre = conn.execute(
            f"""SELECT COUNT(*) FROM dropbox_cache
                WHERE {where_sin_filtro_fecha}
                  AND (
                    ruta_anos_pasados(path_display) = 1
                    OR lower(name) LIKE '%.pdf'
                  )
                  AND fecha_nombre_archivo(name) IS NULL""",
            params_sin_filtro_fecha,
        ).fetchone()[0]

    por_area = {"work": 0, "fda": 0}
    clasificacion_area = """CASE
        WHEN lower(path_display) = ? OR lower(path_display) LIKE ? THEN 'fda'
        ELSE 'work'
    END"""
    for fila in conn.execute(
        f"""SELECT {clasificacion_area} AS area, COUNT(*) AS cantidad
            FROM dropbox_cache
            WHERE {where_sql}
            GROUP BY area""",
        [fda_clean, f"{fda_clean}/%"] + params,
    ).fetchall():
        por_area[fila["area"]] = fila["cantidad"]

    max_area = max(por_area.values(), default=0)
    documentos_por_area = [
        {
            "nombre": "Work",
            "cantidad": por_area["work"],
            "porcentaje": round(por_area["work"] * 100 / max_area) if max_area else 0,
        },
        {
            "nombre": "FDAs",
            "cantidad": por_area["fda"],
            "porcentaje": round(por_area["fda"] * 100 / max_area) if max_area else 0,
        },
    ]

    page_size = 50
    total_paginas = max(1, (total_archivos_filtrados + page_size - 1) // page_size)
    pagina = min(pagina, total_paginas)
    orden_sql = "ASC" if orden_modificacion == "asc" else "DESC"
    recientes_archivos = []
    for fila in conn.execute(
        f"""SELECT name, path_display, server_modified,
                   CASE
                     WHEN ruta_anos_pasados(path_display) = 1 OR lower(name) LIKE '%.pdf'
                       THEN fecha_nombre_archivo(name)
                     ELSE date(server_modified, 'localtime')
                   END AS report_date,
                   date(server_modified, 'localtime') AS modified_date
            FROM dropbox_cache
            WHERE {where_sql}
            ORDER BY
              CASE WHEN server_modified IS NOT NULL AND substr(server_modified, 1, 4) != '1970' THEN 0 ELSE 1 END,
              server_modified {orden_sql},
              name ASC
            LIMIT ? OFFSET ?""",
        params + [page_size, (pagina - 1) * page_size],
    ).fetchall():
        documento = dict(fila)
        documento["area"] = _area_archivo(documento["path_display"], fda_clean)
        documento["fecha_fuente"] = (
            "Fecha en el nombre del archivo"
            if (
                documento["name"].lower().endswith(".pdf")
                or _es_ruta_anos_pasados(documento["path_display"])
            )
            else "Fecha de modificación en Dropbox"
        )
        recientes_archivos.append(documento)
    conn.close()

    export_url = url_for(
        "exportar_excel",
        area=area,
        desde=desde or None,
        hasta=hasta or None,
        orden_modificacion=orden_modificacion,
    )

    return render_template(
        "reportes.html",
        total_work_carpetas=total_work_carpetas,
        work_carpetas_primer_nivel=work_carpetas_primer_nivel,
        work_root=work_clean,
        total_work_archivos=total_work_archivos,
        total_fda_archivos=total_fda_archivos,
        recientes_archivos=recientes_archivos,
        total_archivos_filtrados=total_archivos_filtrados,
        archivos_sin_fecha_nombre=archivos_sin_fecha_nombre,
        documentos_por_area=documentos_por_area,
        filtros={"area": area, "desde": desde, "hasta": hasta},
        orden_modificacion=orden_modificacion,
        pagina=pagina,
        total_paginas=total_paginas,
        export_url=export_url,
        dropbox_ok=dropbox_service.disponible,
        sync_state=get_dropbox_sync_state(),
    )


if __name__ == "__main__":
    init_db(Config.INITIAL_ADMIN_EMAIL, Config.INITIAL_ADMIN_PASSWORD)
    app.run(
        host="127.0.0.1",
        port=5000,
        debug=Config.DEBUG,
    )