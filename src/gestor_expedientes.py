import io
import json
import os
import re
import zipfile
from datetime import datetime
from pathlib import Path

import streamlit as st

try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

    GOOGLE_DRIVE_DISPONIBLE = True
except ImportError:
    GOOGLE_DRIVE_DISPONIBLE = False

SCOPES_DRIVE = [
    "https://www.googleapis.com/auth/drive.file",
    "https://www.googleapis.com/auth/drive",
]


def _slug_expediente(nombre: str) -> str:
    limpio = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÑáéíóúñ _-]+", "", (nombre or "EXPEDIENTE").strip())
    limpio = re.sub(r"\s+", "_", limpio).strip("_")
    return limpio[:45] or "EXPEDIENTE"


def empaquetar_expediente_completo(base_dir: Path, nombre_cliente: str = "") -> tuple[bytes, str, dict]:
    """
    Comprime todo el expediente activo (entrada, soportes, salida, planillas, reportes,
    declaraciones y MP3 etiquetados) en un único archivo .zip portable.
    """
    subcarpetas_incluir = ("entrada", "entrada_soportes", "salida", "audios_origen")
    conteo = {"word": 0, "excel": 0, "mp3": 0, "soportes": 0, "otros": 0}
    buffer = io.BytesIO()

    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for sub in subcarpetas_incluir:
            carpeta = base_dir / sub
            if not carpeta.exists():
                continue
            for item in sorted(carpeta.rglob("*")):
                if not item.is_file():
                    continue
                if "preview_cache" in item.parts or item.name.startswith("_temp_"):
                    continue
                rel = item.relative_to(base_dir).as_posix()
                zf.write(item, arcname=rel)

                ext = item.suffix.lower()
                if ext == ".docx":
                    conteo["word"] += 1
                elif ext == ".xlsx":
                    conteo["excel"] += 1
                elif ext == ".mp3":
                    conteo["mp3"] += 1
                elif sub == "entrada_soportes":
                    conteo["soportes"] += 1
                else:
                    conteo["otros"] += 1

        cfg_file = base_dir / "config_app.json"
        if cfg_file.exists():
            zf.write(cfg_file, arcname="config_app.json")

        manifiesto = {
            "version_expediente": "3.4",
            "fecha_exportacion": datetime.now().isoformat(timespec="seconds"),
            "cliente": nombre_cliente or "Sin cliente",
            "resumen": conteo,
        }
        zf.writestr(
            "manifiesto_expediente.json",
            json.dumps(manifiesto, ensure_ascii=False, indent=2),
        )

    marca = datetime.now().strftime("%Y%m%d_%H%M")
    slug = _slug_expediente(nombre_cliente)
    nombre_zip = f"EXPEDIENTE_ACINPRO_{slug}_{marca}.zip"
    return buffer.getvalue(), nombre_zip, conteo


def restaurar_expediente_desde_zip(
    zip_bytes: bytes, base_dir: Path, marcar_recuperado: bool = True
) -> dict:
    """
    Extrae un expediente .zip previo dentro del espacio de sesión activo.
    Si marcar_recuperado=True, genera también copias con sufijo ' (Recuperado)'
    en entrada/ y salida/ para identificarlas como recuperación temporal estilo Office.
    """
    permitidos = (
        "entrada",
        "entrada_soportes",
        "plantillas",
        "salida",
        "audios_origen",
        "config_app.json",
    )
    restaurados = 0
    recuperados_creados = []
    manifiesto = {}

    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            partes = [p for p in Path(info.filename).parts if p not in ("", ".", "..")]
            if not partes:
                continue
            if partes[0] == "manifiesto_expediente.json":
                try:
                    manifiesto = json.loads(zf.read(info).decode("utf-8"))
                except Exception:
                    pass
                continue
            if partes[0] not in permitidos:
                continue

            contenido = zf.read(info)
            destino = base_dir.joinpath(*partes)
            destino.parent.mkdir(parents=True, exist_ok=True)
            destino.write_bytes(contenido)
            restaurados += 1

            if (
                marcar_recuperado
                and partes[0] in ("entrada", "salida")
                and destino.suffix.lower() in (".docx", ".xlsx", ".csv")
            ):
                nombre_rec = f"{destino.stem} (Recuperado){destino.suffix}"
                ruta_rec = destino.parent / nombre_rec
                ruta_rec.write_bytes(contenido)
                recuperados_creados.append(nombre_rec)

    nombre_base_exp = str(manifiesto.get("cliente") or "Expediente").strip()
    etiqueta_sesion = (
        f"{nombre_base_exp} (Recuperado)" if marcar_recuperado else nombre_base_exp
    )

    return {
        "archivos_restaurados": restaurados,
        "recuperados_creados": recuperados_creados,
        "manifiesto": manifiesto,
        "es_recuperacion": marcar_recuperado,
        "etiqueta_sesion": etiqueta_sesion,
    }


def obtener_cliente_drive():
    """Inicializa el cliente de Google Drive si existen credenciales en st.secrets o entorno."""
    if not GOOGLE_DRIVE_DISPONIBLE:
        return None, "", "Faltan librerías google-api-python-client / google-auth."

    folder_id = ""
    sa_info = None

    try:
        folder_id = str(st.secrets.get("GOOGLE_DRIVE_FOLDER_ID", "")).strip()
        if "gcp_service_account" in st.secrets:
            sa_info = dict(st.secrets["gcp_service_account"])
    except Exception:
        pass

    if not folder_id:
        folder_id = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "").strip()
    if not sa_info and os.environ.get("GCP_SERVICE_ACCOUNT_JSON"):
        try:
            sa_info = json.loads(os.environ["GCP_SERVICE_ACCOUNT_JSON"])
        except Exception:
            pass

    if not sa_info or not folder_id:
        return (
            None,
            "",
            "Google Drive no configurado aún en Secrets (GOOGLE_DRIVE_FOLDER_ID + gcp_service_account).",
        )

    try:
        creds = service_account.Credentials.from_service_account_info(
            sa_info, scopes=SCOPES_DRIVE
        )
        servicio = build("drive", "v3", credentials=creds, cache_discovery=False)
        return servicio, folder_id, ""
    except Exception as exc:
        return None, "", f"Error autenticando Google Drive: {exc}"


def subir_expediente_a_drive(zip_bytes: bytes, nombre_archivo: str) -> tuple[bool, str]:
    """Sube el expediente .zip a la carpeta compartida de Google Drive (actualiza si ya existe el nombre)."""
    servicio, folder_id, err = obtener_cliente_drive()
    if not servicio:
        return False, err

    try:
        nombre_esc = nombre_archivo.replace("'", "\\'")
        q = f"name = '{nombre_esc}' and '{folder_id}' in parents and trashed = false"
        existentes = (
            servicio.files()
            .list(
                q=q,
                fields="files(id, name)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
            .get("files", [])
        )
        media = MediaIoBaseUpload(
            io.BytesIO(zip_bytes), mimetype="application/zip", resumable=True
        )

        if existentes:
            file_id = existentes[0]["id"]
            actualizado = (
                servicio.files()
                .update(
                    fileId=file_id,
                    media_body=media,
                    fields="id, name",
                    supportsAllDrives=True,
                )
                .execute()
            )
            return True, f"Actualizado en Google Drive: {actualizado.get('name')}"
        else:
            meta = {"name": nombre_archivo, "parents": [folder_id]}
            creado = (
                servicio.files()
                .create(
                    body=meta,
                    media_body=media,
                    fields="id, name",
                    supportsAllDrives=True,
                )
                .execute()
            )
            return True, f"Guardado en Google Drive: {creado.get('name')}"
    except Exception as exc:
        return False, f"No se pudo subir a Drive: {exc}"


def listar_expedientes_drive() -> tuple[list[dict], str]:
    """Lista los archivos .zip de expedientes guardados en la carpeta de Google Drive."""
    servicio, folder_id, err = obtener_cliente_drive()
    if not servicio:
        return [], err

    try:
        q = f"'{folder_id}' in parents and mimeType = 'application/zip' and trashed = false"
        res = (
            servicio.files()
            .list(
                q=q,
                orderBy="modifiedTime desc",
                pageSize=30,
                fields="files(id, name, modifiedTime, size)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            .execute()
        )
        return res.get("files", []), ""
    except Exception as exc:
        return [], f"Error listando Drive: {exc}"


def descargar_expediente_drive(file_id: str) -> bytes:
    """Descarga los bytes de un expediente .zip guardado en Google Drive."""
    servicio, _, err = obtener_cliente_drive()
    if not servicio:
        raise RuntimeError(err)

    request = servicio.files().get_media(fileId=file_id, supportsAllDrives=True)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return fh.getvalue()