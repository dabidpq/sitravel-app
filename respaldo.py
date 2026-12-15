"""Respaldo automático de la base SQLite en una carpeta propia de Dropbox.

- Copia la base con la API de respaldo de SQLite (segura aunque la app esté en uso).
- Excluye el índice de Dropbox (dropbox_cache): se reconstruye con "Sincronizar".
- Guarda un archivo por día de la semana (sitravel_lunes.db, ...) y lo sobrescribe:
  quedan siempre los últimos 7 respaldos sin borrar nada.
- Solo se ejecuta en producción, para que una copia local nunca reemplace a la de Render.
"""
import os
import sqlite3
import tempfile
import threading
import time
from datetime import datetime

import dropbox

from database import DB_PATH

DIAS_SEMANA = ["lunes", "martes", "miercoles", "jueves", "viernes", "sabado", "domingo"]

estado_respaldo = {"ultimo_ok": None, "ultimo_error": None, "ruta": None, "bytes": 0}
_bloqueo = threading.Lock()


def _copia_sin_indice() -> bytes:
    descriptor, ruta_temporal = tempfile.mkstemp(suffix=".db")
    os.close(descriptor)
    try:
        origen = sqlite3.connect(DB_PATH)
        destino = sqlite3.connect(ruta_temporal)
        try:
            origen.backup(destino)
        finally:
            origen.close()
        try:
            destino.execute("DELETE FROM dropbox_cache")
            destino.commit()
        except sqlite3.OperationalError:
            pass  # la tabla no existe todavía
        destino.execute("VACUUM")
        destino.close()
        with open(ruta_temporal, "rb") as archivo:
            return archivo.read()
    finally:
        if os.path.exists(ruta_temporal):
            os.unlink(ruta_temporal)


def realizar_respaldo(servicio_dropbox, carpeta: str) -> dict:
    """Sube una copia de la base a `carpeta` en Dropbox. Devuelve el resultado."""
    with _bloqueo:
        try:
            datos = _copia_sin_indice()
            nombre = f"sitravel_{DIAS_SEMANA[datetime.now().weekday()]}.db"
            ruta = f"{carpeta.rstrip('/')}/{nombre}"
            cliente = servicio_dropbox._get_client()
            cliente.files_upload(datos, ruta, mode=dropbox.files.WriteMode("overwrite"))
            estado_respaldo.update({
                "ultimo_ok": datetime.now().isoformat(timespec="seconds"),
                "ultimo_error": None,
                "ruta": ruta,
                "bytes": len(datos),
            })
            return {"ok": True, "ruta": ruta, "bytes": len(datos)}
        except Exception as exc:  # se informa sin detener la aplicación
            estado_respaldo["ultimo_error"] = f"{datetime.now().isoformat(timespec='seconds')}: {type(exc).__name__}"
            return {"ok": False, "mensaje": type(exc).__name__}


def iniciar_respaldo_programado(servicio_dropbox, carpeta: str, horas: int, logger) -> None:
    """Hilo en segundo plano: primer respaldo a los 10 minutos y luego cada `horas`."""

    def _ciclo():
        time.sleep(600)
        while True:
            resultado = realizar_respaldo(servicio_dropbox, carpeta)
            if resultado["ok"]:
                logger.warning("Respaldo de la base guardado en Dropbox (%s bytes).", resultado["bytes"])
            else:
                logger.warning("No se pudo guardar el respaldo de la base: %s", resultado["mensaje"])
            time.sleep(max(1, horas) * 3600)

    threading.Thread(target=_ciclo, name="respaldo-sqlite", daemon=True).start()
