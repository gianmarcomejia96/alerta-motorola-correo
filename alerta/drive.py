"""Descarga la carpeta 'entrada' de Google Drive (solo lectura) con una cuenta de servicio.

La carpeta es de la operacion (su Drive); solo se comparte con el correo de la cuenta de servicio
como Lector. Nada se guarda en Drive: el historico vive en el repositorio (data/silver).
"""
import io
import json
import os
from pathlib import Path

from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload

CARPETA = "application/vnd.google-apps.folder"
SHEET = "application/vnd.google-apps.spreadsheet"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _servicio():
    info = json.loads(os.environ["GDRIVE_SA_JSON"])
    cred = service_account.Credentials.from_service_account_info(
        info, scopes=["https://www.googleapis.com/auth/drive.readonly"])
    return build("drive", "v3", credentials=cred, cache_discovery=False)


def descargar(folder_id: str, destino: Path, solo=None):
    """Replica la carpeta de Drive en 'destino'. 'solo' = subcarpetas a bajar (p. ej. el mes en curso)."""
    svc = _servicio()

    def hijos(fid):
        token, items = None, []
        while True:
            r = svc.files().list(q=f"'{fid}' in parents and trashed=false", pageToken=token,
                                 fields="nextPageToken, files(id,name,mimeType)",
                                 supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
            items += r["files"]
            token = r.get("nextPageToken")
            if not token:
                return items

    def bajar(fid, ruta: Path, rel=""):
        for f in hijos(fid):
            rel_f = f"{rel}/{f['name']}".strip("/")
            if f["mimeType"] == CARPETA:
                if solo and not any(rel_f.startswith(s) or s.startswith(rel_f) for s in solo):
                    continue
                bajar(f["id"], ruta / f["name"], rel_f)
                continue
            nombre = f["name"]
            if f["mimeType"] == SHEET:
                req = svc.files().export_media(fileId=f["id"], mimeType=XLSX)
                nombre += ".xlsx"
            elif nombre.lower().endswith((".xlsx", ".csv")):
                req = svc.files().get_media(fileId=f["id"], supportsAllDrives=True)
            else:
                continue
            ruta.mkdir(parents=True, exist_ok=True)
            buf = io.BytesIO()
            dl = MediaIoBaseDownload(buf, req)
            done = False
            while not done:
                _, done = dl.next_chunk()
            (ruta / nombre).write_bytes(buf.getvalue())

    bajar(folder_id, destino)
