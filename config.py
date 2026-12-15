import os
from datetime import timedelta
from dotenv import load_dotenv

load_dotenv()


class Config:
    SECRET_KEY = (os.getenv("FLASK_SECRET_KEY") or "").strip()
    if not SECRET_KEY or SECRET_KEY in {
        "cambia-esta-clave-secreta",
        "sitravel-dev-key-2026",
    }:
        raise RuntimeError("Configura una clave aleatoria propia en FLASK_SECRET_KEY dentro de .env.")
    DROPBOX_ACCESS_TOKEN = os.getenv("DROPBOX_ACCESS_TOKEN", "")
    DROPBOX_REFRESH_TOKEN = os.getenv("DROPBOX_REFRESH_TOKEN", "")
    DROPBOX_APP_KEY = os.getenv("DROPBOX_APP_KEY", "")
    DROPBOX_APP_SECRET = os.getenv("DROPBOX_APP_SECRET", "")
    DROPBOX_FOLDER_WORK = os.getenv("DROPBOX_FOLDER_WORK", "/work")
    DROPBOX_FOLDER_FDA = os.getenv("DROPBOX_FOLDER_FDA", "/FDAs")
    INITIAL_ADMIN_EMAIL = (
        os.getenv("INITIAL_ADMIN_EMAIL", "admin@sitravel.com").strip().lower()
    )
    INITIAL_ADMIN_PASSWORD = (os.getenv("INITIAL_ADMIN_PASSWORD", "") or "").strip()
    ENVIRONMENT = (os.getenv("FLASK_ENV", "production") or "production").strip().casefold()
    DEBUG = (
        ENVIRONMENT == "development"
        and (os.getenv("FLASK_DEBUG", "0") or "0").strip() == "1"
    )
    SESSION_COOKIE_HTTPONLY = True
    SESSION_COOKIE_SAMESITE = "Lax"
    SESSION_COOKIE_SECURE = (os.getenv("SESSION_COOKIE_SECURE", "0") or "0").strip() == "1"
    # La sesión expira tras este número de horas sin actividad (se renueva en cada petición).
    try:
        SESSION_HORAS = max(1, int((os.getenv("SESSION_HORAS", "8") or "8").strip()))
    except ValueError:
        SESSION_HORAS = 8
    PERMANENT_SESSION_LIFETIME = timedelta(hours=SESSION_HORAS)
    # Respaldo automático de la base en Dropbox (solo en producción).
    RESPALDO_ACTIVO = (os.getenv("SITRAVEL_RESPALDO", "1") or "1").strip() == "1"
    RESPALDO_CARPETA = (os.getenv("SITRAVEL_RESPALDO_CARPETA", "/SITRAVEL respaldos") or "/SITRAVEL respaldos").strip()
    try:
        RESPALDO_HORAS = max(1, int((os.getenv("SITRAVEL_RESPALDO_HORAS", "24") or "24").strip()))
    except ValueError:
        RESPALDO_HORAS = 24
    # Modo demostración: enmascara nombres de clientes reales en pantalla.
    DEMO_MODE = (os.getenv("SITRAVEL_DEMO_MODE", "0") or "0").strip() == "1"
