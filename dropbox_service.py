from config import Config
from datetime import datetime
import re
import time
import dropbox
from dropbox.files import FileMetadata, FolderMetadata
from dropbox.exceptions import ApiError, AuthError, RateLimitError
from typing import List, Dict
from database import (
    eliminar_entradas_dropbox_obsoletas,
    upsert_dropbox_entries,
    init_dropbox_cache_table,
    query_dropbox_children_local,
    query_dropbox_local,
)


def _limpiar_nombre_dropbox(texto: str) -> str:
    limpio = re.sub(r'[\\/:*?"<>|]+', " ", (texto or "").strip())
    limpio = re.sub(r"\s+", " ", limpio).strip(" .")
    return limpio or "VIAJERO_SIN_NOMBRE"


def _construir_cliente_dropbox(access_token: str = ""):
    """Crea un cliente de Dropbox usando refresh token si está disponible, o access token directo."""
    refresh_token = (getattr(Config, "DROPBOX_REFRESH_TOKEN", "") or "").strip()
    app_key = (getattr(Config, "DROPBOX_APP_KEY", "") or "").strip()
    app_secret = (getattr(Config, "DROPBOX_APP_SECRET", "") or "").strip()
    token = (access_token or getattr(Config, "DROPBOX_ACCESS_TOKEN", "") or "").strip()

    if refresh_token and app_key:
        kwargs = {
            "oauth2_refresh_token": refresh_token,
            "app_key": app_key,
        }
        if app_secret:
            kwargs["app_secret"] = app_secret
        return dropbox.Dropbox(**kwargs)

    if token:
        return dropbox.Dropbox(token)

    return None


class DropboxSyncService:
    def __init__(self, access_token: str = ""):
        self.dbx = _construir_cliente_dropbox(access_token)
        init_dropbox_cache_table()

    def sincronizar_todo_a_sqlite(self, rutas_raiz: list = None) -> Dict[str, int]:
        """Sincroniza recursivamente solo las carpetas autorizadas de Dropbox a SQLite."""
        if not self.dbx:
            raise RuntimeError("No hay credenciales de Dropbox configuradas (ni refresh_token ni access_token).")

        if rutas_raiz is None:
            rutas_raiz = [Config.DROPBOX_FOLDER_WORK, Config.DROPBOX_FOLDER_FDA]

        total_procesados = 0

        for ruta_raiz in rutas_raiz:
            if not ruta_raiz:
                continue

            has_more = True
            cursor = None
            ids_vistos = set()

            while has_more:
                try:
                    if cursor is None:
                        result = self.dbx.files_list_folder(
                            path=ruta_raiz,
                            recursive=True,
                            include_deleted=False,
                            limit=2000,
                        )
                    else:
                        result = self.dbx.files_list_folder_continue(cursor)

                    lote_upsert: List[Dict] = []
                    for entry in result.entries:
                        if isinstance(entry, FileMetadata):
                            ids_vistos.add(entry.id)
                            lote_upsert.append({
                                "dropbox_id": entry.id,
                                "name": entry.name,
                                "path_lower": entry.path_lower,
                                "path_display": entry.path_display,
                                "size": entry.size,
                                "server_modified": entry.server_modified.isoformat(),
                                "is_folder": 0,
                            })
                        elif isinstance(entry, FolderMetadata):
                            ids_vistos.add(entry.id)
                            lote_upsert.append({
                                "dropbox_id": entry.id,
                                "name": entry.name,
                                "path_lower": entry.path_lower,
                                "path_display": entry.path_display,
                                "size": 0,
                                "server_modified": "1970-01-01T00:00:00",
                                "is_folder": 1,
                            })

                    if lote_upsert:
                        upsert_dropbox_entries(lote_upsert)
                        total_procesados += len(lote_upsert)

                    has_more = result.has_more
                    cursor = result.cursor

                except RateLimitError as e:
                    time.sleep(e.backoff if e.backoff else 5)
                except ApiError as e:
                    raise RuntimeError(f"Error de Dropbox: {e}")

            eliminar_entradas_dropbox_obsoletas(ruta_raiz, list(ids_vistos))

        return {"sincronizados": total_procesados}


class DropboxService:
    def __init__(self):
        self.token = (getattr(Config, "DROPBOX_ACCESS_TOKEN", "") or "").strip()
        self.refresh_token = (getattr(Config, "DROPBOX_REFRESH_TOKEN", "") or "").strip()
        self.app_key = (getattr(Config, "DROPBOX_APP_KEY", "") or "").strip()
        self.folder_work = (getattr(Config, "DROPBOX_FOLDER_WORK", "") or "/work").strip()
        self.folder_fda = (getattr(Config, "DROPBOX_FOLDER_FDA", "") or "/FDAs").strip()
        self._client = None

    @property
    def disponible(self):
        return bool(self.token or (self.refresh_token and self.app_key))

    def _get_client(self, forzar_nuevo: bool = False):
        if forzar_nuevo:
            self._client = None
        if self._client is None:
            self._client = _construir_cliente_dropbox(self.token)
        return self._client

    def ruta_completa(self, nombre_archivo, carpeta="work"):
        base = self.folder_fda if carpeta == "fda" else self.folder_work
        limpio = _limpiar_nombre_dropbox(str(nombre_archivo))
        return f"{base.rstrip('/')}/{limpio}"

    def crear_carpeta_cliente(self, nombres: str, apellidos: str):
        nombre_carpeta = _limpiar_nombre_dropbox(f"{nombres} {apellidos}".upper())
        base = self.folder_work.rstrip("/")
        ruta_carpeta = f"{base}/{nombre_carpeta}"

        if not self.disponible:
            return {
                "ok": False,
                "ruta_carpeta": ruta_carpeta,
                "nombre_carpeta": nombre_carpeta,
                "mensaje": "Faltan credenciales de Dropbox en .env",
            }
        try:
            client = self._get_client()
            try:
                client.files_create_folder_v2(ruta_carpeta, autorename=False)
            except dropbox.exceptions.ApiError as e:
                if not (e.error.is_path() and e.error.get_path().is_conflict()):
                    raise
            return {
                "ok": True,
                "ruta_carpeta": ruta_carpeta,
                "nombre_carpeta": nombre_carpeta,
                "mensaje": None,
            }
        except Exception as e:
            return {
                "ok": False,
                "ruta_carpeta": ruta_carpeta,
                "nombre_carpeta": nombre_carpeta,
                "mensaje": f"{type(e).__name__}: {str(e)}",
            }

    def subir_en_carpeta(self, ruta_carpeta: str, nombre_archivo: str, contenido_bytes: bytes):
        limpio_archivo = _limpiar_nombre_dropbox(nombre_archivo)
        ruta_archivo = f"{ruta_carpeta.rstrip('/')}/{limpio_archivo}"

        if not self.disponible:
            return {
                "ok": False,
                "ruta_dropbox": ruta_archivo,
                "mensaje": "Faltan credenciales de Dropbox en .env",
            }
        try:
            client = self._get_client()
            meta = client.files_upload(
                contenido_bytes,
                ruta_archivo,
                mode=dropbox.files.WriteMode("add"),
                autorename=True,
            )
            ruta_final = meta.path_display or ruta_archivo
            nombre_final = meta.name or limpio_archivo
            return {
                "ok": True,
                "ruta_dropbox": ruta_final,
                "nombre_archivo": nombre_final,
                "dropbox_id": meta.id,
                "size": getattr(meta, "size", len(contenido_bytes)),
                "server_modified": (
                    meta.server_modified.isoformat()
                    if getattr(meta, "server_modified", None)
                    else datetime.now().isoformat(timespec="seconds")
                ),
            }
        except Exception as e:
            return {
                "ok": False,
                "ruta_dropbox": ruta_archivo,
                "mensaje": f"{type(e).__name__}: {str(e)}",
            }

    @staticmethod
    def _metadata(entry, dropbox_module):
        es_carpeta = isinstance(entry, dropbox_module.files.FolderMetadata)
        return {
            "nombre": entry.name,
            "ruta": entry.path_display or entry.path_lower or "",
            "tipo": "Carpeta" if es_carpeta else "Archivo",
            "tamanio": 0 if es_carpeta else entry.size,
            "modificado": "" if es_carpeta else entry.server_modified.isoformat(),
        }

    def _listar_desde_cache(self, ruta, mensaje_aviso):
        ruta_limpia = (ruta or "").strip().rstrip("/").casefold()
        filas = query_dropbox_children_local(ruta_limpia, limite=1000)
        archivos = []

        for f in filas:
            ruta_item = (f.get("path_display") or f.get("path_lower") or "").strip()
            if not ruta_item:
                continue
            es_carpeta = bool(f.get("is_folder"))
            archivos.append({
                "nombre": f.get("name", ""),
                "ruta": ruta_item,
                "tipo": "Carpeta" if es_carpeta else "Archivo",
                "tamanio": 0 if es_carpeta else (f.get("size") or 0),
                "modificado": "" if es_carpeta else (f.get("server_modified") or ""),
            })

        archivos_docs = sorted(
            (a for a in archivos if a["tipo"] == "Archivo"),
            key=lambda a: a["modificado"],
            reverse=True,
        )
        carpetas = sorted(
            (a for a in archivos if a["tipo"] == "Carpeta"),
            key=lambda a: a["nombre"].casefold(),
        )

        return {
            "ok": True,
            "modo": "cache",
            "archivos": archivos_docs + carpetas,
            "mensaje": mensaje_aviso,
            "ruta": ruta,
        }

    def listar_carpeta(self, ruta=None):
        ruta = (ruta if ruta is not None else self.folder_work).strip()
        if not self.disponible:
            return self._listar_desde_cache(
                ruta,
                "Sin credenciales de Dropbox en .env: mostrando respaldo local desde SQLite.",
            )
        try:
            client = self._get_client()
            ruta_api = "" if ruta in ("", "/") else ruta
            result = client.files_list_folder(ruta_api, recursive=False)
            archivos = [self._metadata(e, dropbox) for e in result.entries]
            while result.has_more:
                result = client.files_list_folder_continue(result.cursor)
                archivos.extend(self._metadata(e, dropbox) for e in result.entries)

            archivos_docs = sorted(
                (a for a in archivos if a["tipo"] == "Archivo"),
                key=lambda a: a["modificado"],
                reverse=True,
            )
            carpetas = sorted(
                (a for a in archivos if a["tipo"] == "Carpeta"),
                key=lambda a: a["nombre"].casefold(),
            )
            return {
                "ok": True,
                "modo": "real",
                "archivos": archivos_docs + carpetas,
                "mensaje": None,
                "ruta": ruta_api,
            }
        except AuthError:
            return self._listar_desde_cache(
                ruta,
                "El token de Dropbox venció o no pudo renovarse: mostrando respaldo local desde SQLite.",
            )
        except Exception as e:
            return self._listar_desde_cache(
                ruta,
                f"Sin conexión en vivo con Dropbox ({type(e).__name__}): mostrando respaldo local desde SQLite.",
            )

    def buscar_archivos(self, termino, carpetas=None):
        """Busca coincidencias parciales en nombres de archivos dentro de Work y FDAs."""
        termino = (termino or "").strip().casefold()
        if not termino:
            return {"ok": True, "archivos": [], "mensaje": None}
        if not self.disponible:
            return {"ok": False, "archivos": [], "mensaje": "Faltan credenciales de Dropbox en .env."}
        try:
            client = self._get_client()
            rutas = carpetas or [self.folder_work, self.folder_fda]
            encontrados = []
            for ruta in rutas:
                ruta_api = "" if ruta in ("", "/") else ruta
                resultado = client.files_list_folder(ruta_api, recursive=True)
                while True:
                    for entry in resultado.entries:
                        if isinstance(entry, dropbox.files.FileMetadata) and termino in entry.name.casefold():
                            encontrados.append(self._metadata(entry, dropbox))
                    if not resultado.has_more:
                        break
                    resultado = client.files_list_folder_continue(resultado.cursor)
            unicos = {a["ruta"].casefold(): a for a in encontrados}
            archivos = sorted(unicos.values(), key=lambda a: a["modificado"], reverse=True)
            return {"ok": True, "archivos": archivos, "mensaje": None}
        except Exception as e:
            return {"ok": False, "archivos": [], "mensaje": f"{type(e).__name__}: {str(e)}"}

    def descargar_archivo(self, ruta_archivo, limite_bytes=None):
        """Descarga un archivo únicamente si pertenece a Work o FDAs configurados."""
        if not self.disponible:
            raise RuntimeError("Faltan credenciales de Dropbox en .env.")
        ruta = (ruta_archivo or "").strip()
        if (
            not ruta.startswith("/")
            or any(segmento in {".", ".."} for segmento in ruta.split("/"))
        ):
            raise ValueError("La ruta del archivo no es válida.")

        permitidas = [self.folder_work, self.folder_fda]
        permitidas = [r.rstrip("/").casefold() for r in permitidas if r]
        ruta_norm = ruta.rstrip("/").casefold()
        if not any(ruta_norm.startswith(base + "/") for base in permitidas):
            raise ValueError("El archivo no pertenece a las carpetas Work o FDAs configuradas.")

        client = self._get_client()
        if limite_bytes is not None:
            metadata = client.files_get_metadata(ruta)
            if getattr(metadata, "size", 0) > limite_bytes:
                raise ValueError("El archivo supera el límite de tamaño del ZIP.")
        metadata, response = client.files_download(ruta)
        return metadata.name, response.content

    def subir_archivo(self, nombre_archivo, contenido_bytes, carpeta="work"):
        ruta = self.ruta_completa(nombre_archivo, carpeta)
        if not self.disponible:
            return {
                "ok": False,
                "modo": "simulacion",
                "ruta_dropbox": ruta,
                "mensaje": "Faltan credenciales de Dropbox en .env",
            }
        try:
            client = self._get_client()
            meta = client.files_upload(
                contenido_bytes,
                ruta,
                mode=dropbox.files.WriteMode("add"),
                autorename=True,
            )
            return {
                "ok": True,
                "modo": "real",
                "ruta_dropbox": meta.path_display or ruta,
                "nombre_archivo": meta.name or _limpiar_nombre_dropbox(nombre_archivo),
                "server_modified": (
                    meta.server_modified.isoformat()
                    if getattr(meta, "server_modified", None)
                    else datetime.now().isoformat(timespec="seconds")
                ),
            }
        except Exception as e:
            return {
                "ok": False,
                "modo": "error",
                "ruta_dropbox": ruta,
                "mensaje": f"{type(e).__name__}: {str(e)}",
            }

    def eliminar_ruta(self, ruta_archivo: str):
        """Elimina una ruta autorizada de Dropbox."""
        ruta = (ruta_archivo or "").strip()
        if not ruta.startswith("/"):
            raise ValueError("La ruta de Dropbox no es válida.")

        permitidas = [
            (r or "").rstrip("/").casefold()
            for r in (self.folder_work, self.folder_fda)
            if r
        ]
        ruta_norm = ruta.rstrip("/").casefold()
        if not any(
            ruta_norm == base or ruta_norm.startswith(base + "/")
            for base in permitidas
        ):
            raise ValueError("La ruta no pertenece a las carpetas autorizadas.")

        if not self.disponible:
            raise RuntimeError("Faltan credenciales de Dropbox.")

        client = self._get_client()
        client.files_delete_v2(ruta)


dropbox_service = DropboxService()