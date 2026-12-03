import os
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
