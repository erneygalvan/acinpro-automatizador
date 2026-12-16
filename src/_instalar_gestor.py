from pathlib import Path
import re

# 1. Crear src/gestor_expedientes.py
gestor_code = '''import io
import json
import os
from datetime import datetime
from pathlib import Path
import re
import zipfile

import streamlit as st

try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

    GOOGLE_DRIVE_DISPONIBLE = True
except ImportError:
    GOOGLE_DRIVE_DISPONIBLE = False

SCOPES_DRIVE = ["https://www.googleapis.com/auth/drive.file", "https://www.googleapis.com/auth/drive"]


def _slug_expediente(nombre: str) -> str:
    limpio = re.sub(r"[^A-Za-z0-9ÁÉÍÓÚÑáéíóúñ _-]+", "", (nombre or "EXPEDIENTE").strip())
    limpio = re.sub(r"\\s+", "_", limpio).strip("_")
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
        zf.writestr("manifiesto_expediente.json", json.dumps(manifiesto, ensure_ascii=False, indent=2))

    marca = datetime.now().strftime("%Y%m%d_%H%M")
    slug = _slug_expediente(nombre_cliente)
    nombre_zip = f"EXPEDIENTE_ACINPRO_{slug}_{marca}.zip"
    return buffer.getvalue(), nombre_zip, conteo


def restaurar_expediente_desde_zip(zip_bytes: bytes, base_dir: Path) -> dict:
    """Extrae un expediente .zip previo dentro del espacio de sesión activo."""
    permitidos = ("entrada", "entrada_soportes", "plantillas", "salida", "audios_origen", "config_app.json")
    restaurados = 0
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

            destino = base_dir.joinpath(*partes)
            destino.parent.mkdir(parents=True, exist_ok=True)
            destino.write_bytes(zf.read(info))
            restaurados += 1

    return {"archivos_restaurados": restaurados, "manifiesto": manifiesto}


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
        return None, "", "Google Drive no configurado en Secrets (GOOGLE_DRIVE_FOLDER_ID + gcp_service_account)."

    try:
        creds = service_account.Credentials.from_service_account_info(sa_info, scopes=SCOPES_DRIVE)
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
        existentes = servicio.files().list(
            q=q, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True
        ).execute().get("files", [])
        media = MediaIoBaseUpload(io.BytesIO(zip_bytes), mimetype="application/zip", resumable=True)

        if existentes:
            file_id = existentes[0]["id"]
            actualizado = servicio.files().update(
                fileId=file_id, media_body=media, fields="id, name", supportsAllDrives=True
            ).execute()
            return True, f"Actualizado en Google Drive: {actualizado.get('name')}"
        else:
            meta = {"name": nombre_archivo, "parents": [folder_id]}
            creado = servicio.files().create(
                body=meta, media_body=media, fields="id, name", supportsAllDrives=True
            ).execute()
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
        res = servicio.files().list(
            q=q,
            orderBy="modifiedTime desc",
            pageSize=30,
            fields="files(id, name, modifiedTime, size)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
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
'''
Path("src/gestor_expedientes.py").write_text(gestor_code, encoding="utf-8")

# 2. Actualizar requirements.txt
req_path = Path("requirements.txt")
req_txt = req_path.read_text(encoding="utf-8") if req_path.exists() else ""
for pkg in ("google-api-python-client>=2.140.0", "google-auth>=2.34.0"):
    base_pkg = pkg.split(">=")[0]
    if base_pkg not in req_txt:
        req_txt = req_txt.rstrip() + f"\n{pkg}\n"
req_path.write_text(req_txt, encoding="utf-8")

# 3. Conectar el panel en src/app_streamlit.py
app_path = Path("src/app_streamlit.py")
app_txt = app_path.read_text(encoding="utf-8")

import_block = """from gestor_expedientes import (
    descargar_expediente_drive,
    empaquetar_expediente_completo,
    listar_expedientes_drive,
    obtener_cliente_drive,
    restaurar_expediente_desde_zip,
    subir_expediente_a_drive,
)
"""

if "from gestor_expedientes import" not in app_txt:
    app_txt = import_block + "\n" + app_txt

panel_sidebar = '''
    # --- PANEL GESTION DE EXPEDIENTE COMPLETO (.ZIP Y GOOGLE DRIVE) ---
    st.markdown("---")
    st.markdown("### 💼 Proyecto / Expediente")
    _nombre_cli_exp = st.session_state.get("cfg_titular", "") or st.session_state.get("cfg_artista", "") or "ACINPRO"

    if st.button("📦 Preparar Expediente Completo (.zip)", use_container_width=True, key="btn_prep_exp_zip"):
        _zbytes, _zname, _zcnt = empaquetar_expediente_completo(BASE_DIR, _nombre_cli_exp)
        st.session_state["_exp_zip_bytes"] = _zbytes
        st.session_state["_exp_zip_name"] = _zname
        st.session_state["_exp_zip_cnt"] = _zcnt

    if st.session_state.get("_exp_zip_bytes"):
        _c = st.session_state.get("_exp_zip_cnt", {})
        st.caption(
            f"Listo: {_c.get('word', 0)} Word · {_c.get('excel', 0)} Excel · "
            f"{_c.get('mp3', 0)} MP3 · {_c.get('soportes', 0)} soportes"
        )
        st.download_button(
            label="⬇️ Descargar TODO el expediente (.zip)",
            data=st.session_state["_exp_zip_bytes"],
            file_name=st.session_state["_exp_zip_name"],
            mime="application/zip",
            use_container_width=True,
            key="dl_exp_completo_zip",
        )

    with st.expander("📂 Retomar proyecto previo (.zip)", expanded=False):
        _up_exp = st.file_uploader(
            "Sube un EXPEDIENTE_ACINPRO_*.zip guardado antes",
            type=["zip"],
            key="up_restaurar_exp_zip",
        )
        if _up_exp is not None and st.button("🔄 Restaurar expediente en sesión", use_container_width=True, key="btn_restaurar_zip"):
            _res_rest = restaurar_expediente_desde_zip(_up_exp.getvalue(), BASE_DIR)
            st.success(f"Restaurados {_res_rest['archivos_restaurados']} archivos del expediente.")
            st.rerun()

    _srv_drv, _, _err_drv = obtener_cliente_drive()
    with st.expander("☁️ Google Drive (Respaldo en nube)", expanded=False):
        if not _srv_drv:
            st.caption("Conecta tu carpeta de Drive agregando `GOOGLE_DRIVE_FOLDER_ID` y `gcp_service_account` en Secrets.")
        else:
            if st.button("☁️ Guardar expediente actual en Drive", use_container_width=True, key="btn_subir_exp_drive"):
                with st.spinner("Subiendo expediente a Google Drive..."):
                    _zb, _zn, _ = empaquetar_expediente_completo(BASE_DIR, _nombre_cli_exp)
                    _ok_d, _msg_d = subir_expediente_a_drive(_zb, _zn)
                if _ok_d:
                    st.success(_msg_d)
                else:
                    st.error(_msg_d)

            _files_drv, _err_list = listar_expedientes_drive()
            if _files_drv:
                _opciones_drv = {f"{f['name']} ({f.get('modifiedTime', '')[:10]})": f["id"] for f in _files_drv}
                _sel_drv = st.selectbox("Expedientes en Drive", list(_opciones_drv.keys()), key="sel_exp_drive")
                if st.button("📥 Cargar desde Drive", use_container_width=True, key="btn_cargar_exp_drive"):
                    with st.spinner("Descargando y restaurando desde Drive..."):
                        _bytes_d = descargar_expediente_drive(_opciones_drv[_sel_drv])
                        _res_d = restaurar_expediente_desde_zip(_bytes_d, BASE_DIR)
                    st.success(f"Expediente cargado ({_res_d['archivos_restaurados']} archivos).")
                    st.rerun()
            else:
                st.caption("Aún no hay expedientes .zip guardados en la carpeta de Drive.")
'''

if "PANEL GESTION DE EXPEDIENTE COMPLETO" not in app_txt:
    # Insertar antes del bloque de reiniciar o al final de with st.sidebar:
    patron_sidebar = re.search(r"with st\.sidebar:\s*\n", app_txt)
    if patron_sidebar:
        # Buscar el cierre del bloque sidebar (primera línea sin indentación tras with st.sidebar:)
        inicio = patron_sidebar.end()
        resto = app_txt[inicio:]
        m_fin = re.search(r"\n(?=[A-Za-z_#@])", resto)
        pos_insercion = inicio + (m_fin.start() if m_fin else len(resto))
        app_txt = app_txt[:pos_insercion] + "\n" + panel_sidebar + "\n" + app_txt[pos_insercion:]
    else:
        app_txt += "\nwith st.sidebar:\n" + panel_sidebar

app_path.write_text(app_txt, encoding="utf-8")
print("OK: gestor_expedientes.py creado, requirements.txt actualizado y panel conectado en app_streamlit.py")
