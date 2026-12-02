"""Sincronización incremental entre carpetas locales de Colchiqui y Google Drive."""

from __future__ import annotations

import json
import os
import re
import socket
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable

from google.auth.transport.requests import AuthorizedSession
from google.oauth2 import service_account

SCOPES = ["https://www.googleapis.com/auth/drive"]
DRIVE_API = "https://www.googleapis.com/drive/v3"
UPLOAD_API = "https://www.googleapis.com/upload/drive/v3"
FOLDER_MIME = "application/vnd.google-apps.folder"
GDOC_MIME = "application/vnd.google-apps.document"
GSHEET_MIME = "application/vnd.google-apps.spreadsheet"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

LOCK_FILENAME = ".colchiqui.lock"
LOCK_TTL_SECONDS = 20 * 60  # 20 minutos de expiración automática


def extraer_folder_id(url_o_id: str) -> str:
    texto = (url_o_id or "").strip()
    if not texto:
        return ""
    m = re.search(r"/folders/([a-zA-Z0-9_-]+)", texto)
    if m:
        return m.group(1)
    m = re.search(r"[?&]id=([a-zA-Z0-9_-]+)", texto)
    if m:
        return m.group(1)
    if re.fullmatch(r"[a-zA-Z0-9_-]{15,}", texto):
        return texto
    raise ValueError(f"No se pudo extraer un ID de carpeta válido desde: {texto}")


class DriveClient:
    def __init__(self, credenciales_path: Path):
        if not credenciales_path.exists():
            raise FileNotFoundError(
                f"No se encontró {credenciales_path.name}. Guardá la clave JSON de Service Account ahí."
            )
        creds = service_account.Credentials.from_service_account_file(
            str(credenciales_path), scopes=SCOPES
        )
        self.session = AuthorizedSession(creds)

    def _get_json(self, url: str, params: dict | None = None) -> dict:
        resp = self.session.get(url, params=params, timeout=30)
        if resp.status_code >= 400:
            raise RuntimeError(f"Drive API error ({resp.status_code}): {resp.text[:300]}")
        return resp.json()

    def verificar_acceso_carpeta(self, folder_id: str) -> dict:
        return self._get_json(
            f"{DRIVE_API}/files/{folder_id}",
            params={"fields": "id,name,mimeType", "supportsAllDrives": "true"},
        )

    def listar_hijos(self, folder_id: str, solo_carpetas: bool | None = None) -> list[dict]:
        q_parts = [f"'{folder_id}' in parents", "trashed = false"]
        if solo_carpetas is True:
            q_parts.append(f"mimeType = '{FOLDER_MIME}'")
        elif solo_carpetas is False:
            q_parts.append(f"mimeType != '{FOLDER_MIME}'")

        items: list[dict] = []
        page_token = None
        while True:
            params = {
                "q": " and ".join(q_parts),
                "fields": "nextPageToken,files(id,name,mimeType,modifiedTime,md5Checksum,size)",
                "pageSize": 200,
                "supportsAllDrives": "true",
                "includeItemsFromAllDrives": "true",
            }
            if page_token:
                params["pageToken"] = page_token
            data = self._get_json(f"{DRIVE_API}/files", params=params)
            items.extend(data.get("files", []))
            page_token = data.get("nextPageToken")
            if not page_token:
                break
        return items

    def listar_articulos_drive(self, root_folder_id: str) -> list[dict]:
        carpetas = self.listar_hijos(root_folder_id, solo_carpetas=True)
        resultado = []
        for c in sorted(carpetas, key=lambda x: x["name"].lower()):
            if c["name"].startswith((".", "_")):
                continue
            lock_info = self.leer_lock(c["id"])
            resultado.append({
                "id": c["id"],
                "name": c["name"],
                "modifiedTime": c.get("modifiedTime", ""),
                "lock": lock_info,
            })
        return resultado

    def leer_lock(self, folder_id: str) -> dict | None:
        hijos = self.listar_hijos(folder_id, solo_carpetas=False)
        locks = [f for f in hijos if f["name"] == LOCK_FILENAME]
        if not locks:
            return None
        resp = self.session.get(
            f"{DRIVE_API}/files/{locks[0]['id']}",
            params={"alt": "media", "supportsAllDrives": "true"},
            timeout=20,
        )
        if resp.status_code != 200:
            return None
        try:
            info = resp.json()
            ts = float(info.get("timestamp", 0))
            if time.time() - ts > LOCK_TTL_SECONDS:
                return None  # Expirado
            info["file_id"] = locks[0]["id"]
            return info
        except Exception:
            return None

    def adquirir_lock(self, folder_id: str, forzar: bool = False) -> tuple[bool, dict | None]:
        existente = self.leer_lock(folder_id)
        equipo_actual = socket.gethostname()
        if existente and existente.get("host") != equipo_actual and not forzar:
            return False, existente
        if existente and "file_id" in existente:
            self.borrar_archivo(existente["file_id"])

        payload = {
            "host": equipo_actual,
            "user": os.environ.get("USER") or os.environ.get("USERNAME") or "editor",
            "timestamp": time.time(),
            "fecha_iso": datetime.now(timezone.utc).isoformat(),
        }
        self.subir_bytes(
            folder_id,
            LOCK_FILENAME,
            json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            "application/json",
        )
        return True, payload

    def liberar_lock(self, folder_id: str) -> None:
        hijos = self.listar_hijos(folder_id, solo_carpetas=False)
        for f in hijos:
            if f["name"] == LOCK_FILENAME:
                self.borrar_archivo(f["id"])

    def borrar_archivo(self, file_id: str) -> None:
        self.session.delete(
            f"{DRIVE_API}/files/{file_id}",
            params={"supportsAllDrives": "true"},
            timeout=20,
        )

    def obtener_o_crear_subcarpeta(self, parent_id: str, nombre: str) -> str:
        for c in self.listar_hijos(parent_id, solo_carpetas=True):
            if c["name"] == nombre:
                return c["id"]
        meta = {"name": nombre, "mimeType": FOLDER_MIME, "parents": [parent_id]}
        resp = self.session.post(
            f"{DRIVE_API}/files",
            params={"supportsAllDrives": "true", "fields": "id"},
            json=meta,
            timeout=25,
        )
        if resp.status_code >= 400:
            raise RuntimeError(f"No se pudo crear carpeta '{nombre}' en Drive: {resp.text[:250]}")
        return resp.json()["id"]

    def descargar_archivo(self, file_meta: dict, destino: Path) -> None:
        mime = file_meta.get("mimeType", "")
        file_id = file_meta["id"]
        if mime == GDOC_MIME:
            url = f"{DRIVE_API}/files/{file_id}/export"
            params = {"mimeType": DOCX_MIME}
        elif mime == GSHEET_MIME:
            url = f"{DRIVE_API}/files/{file_id}/export"
            params = {"mimeType": XLSX_MIME}
        else:
            url = f"{DRIVE_API}/files/{file_id}"
            params = {"alt": "media", "supportsAllDrives": "true"}

        resp = self.session.get(url, params=params, timeout=60)
        if resp.status_code >= 400:
            raise RuntimeError(f"Error descargando '{file_meta['name']}': {resp.status_code}")
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(resp.content)

    def subir_bytes(
        self, parent_id: str, nombre: str, contenido: bytes, mime_type: str = "application/octet-stream"
    ) -> str:
        existentes = [
            f for f in self.listar_hijos(parent_id, solo_carpetas=False) if f["name"] == nombre
        ]
        boundary = "colchiqui_multipart_boundary_98765"
        if existentes:
            file_id = existentes[0]["id"]
            meta = {"name": nombre}
            url = f"{UPLOAD_API}/files/{file_id}"
            method = self.session.patch
        else:
            meta = {"name": nombre, "parents": [parent_id]}
            url = f"{UPLOAD_API}/files"
            method = self.session.post

        body = (
            f"--{boundary}\r\n"
            f"Content-Type: application/json; charset=UTF-8\r\n\r\n"
            f"{json.dumps(meta, ensure_ascii=False)}\r\n"
            f"--{boundary}\r\n"
            f"Content-Type: {mime_type}\r\n\r\n"
        ).encode("utf-8") + contenido + f"\r\n--{boundary}--\r\n".encode("utf-8")

        resp = method(
            url,
            params={"uploadType": "multipart", "supportsAllDrives": "true", "fields": "id,name"},
            headers={"Content-Type": f"multipart/related; boundary={boundary}"},
            data=body,
            timeout=90,
        )
        if resp.status_code >= 400:
            raise RuntimeError(f"Error subiendo '{nombre}': {resp.status_code} {resp.text[:250]}")
        return resp.json()["id"]

    def sincronizar_articulo_bajada(
        self,
        article_folder_id: str,
        carpeta_local: Path,
        log: Callable[[str], None] | None = None,
    ) -> dict:
        carpeta_local.mkdir(parents=True, exist_ok=True)
        estado_path = carpeta_local / ".sync_state.json"
        estado_prev = {}
        if estado_path.exists():
            try:
                estado_prev = json.loads(estado_path.read_text(encoding="utf-8"))
            except Exception:
                estado_prev = {}

        archivos_drive = self.listar_hijos(article_folder_id, solo_carpetas=False)
        estado_nuevo: dict[str, str] = {}
        descargados = 0
        omitidos = 0

        for f in archivos_drive:
            nombre = f["name"]
            if nombre.startswith(("~$", ".")) or nombre == LOCK_FILENAME:
                continue
            mime = f.get("mimeType", "")
            nombre_local = nombre
            if mime == GDOC_MIME and not nombre.lower().endswith(".docx"):
                nombre_local = f"{nombre}.docx"
            elif mime == GSHEET_MIME and not nombre.lower().endswith(".xlsx"):
                nombre_local = f"{nombre}.xlsx"

            mod_time = f.get("modifiedTime", "")
            destino = carpeta_local / nombre_local
            estado_nuevo[nombre_local] = mod_time

            if destino.exists() and estado_prev.get(nombre_local) == mod_time:
                omitidos += 1
                continue

            if log:
                log(f"  ↓ Descargando {nombre_local}...")
            self.descargar_archivo(f, destino)
            descargados += 1

        estado_path.write_text(json.dumps(estado_nuevo, indent=2), encoding="utf-8")
        return {"descargados": descargados, "sin_cambios": omitidos}

    def subir_salida_articulo(
        self,
        article_folder_id: str,
        carpeta_local: Path,
        log: Callable[[str], None] | None = None,
    ) -> int:
        subidos = 0
        # 1. Subir YAML actualizados en la raíz del artículo
        for yaml_file in sorted(carpeta_local.glob("*.yaml")):
            if log:
                log(f"  ↑ Subiendo {yaml_file.name}...")
            self.subir_bytes(
                article_folder_id, yaml_file.name, yaml_file.read_bytes(), "text/yaml"
            )
            subidos += 1

        # 2. Subir carpeta salida/ completa (incluyendo subcarpetas como html_assets o xml)
        carpeta_salida = carpeta_local / "salida"
        if carpeta_salida.exists() and carpeta_salida.is_dir():
            salida_drive_id = self.obtener_o_crear_subcarpeta(article_folder_id, "salida")
            subidos += self._subir_directorio_recursivo(carpeta_salida, salida_drive_id, log)

        return subidos

    def _subir_directorio_recursivo(
        self, dir_local: Path, dir_drive_id: str, log: Callable[[str], None] | None = None
    ) -> int:
        total = 0
        for item in sorted(dir_local.iterdir()):
            if item.name.startswith(("~$", ".")):
                continue
            if item.is_dir():
                sub_id = self.obtener_o_crear_subcarpeta(dir_drive_id, item.name)
                total += self._subir_directorio_recursivo(item, sub_id, log)
            elif item.is_file():
                if log:
                    log(f"  ↑ Subiendo salida/{item.name}...")
                self.subir_bytes(dir_drive_id, item.name, item.read_bytes())
                total += 1
        return total
