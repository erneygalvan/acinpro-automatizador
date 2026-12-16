import getpass
import importlib.util
import io
import json
import os
import platform
import shutil
import socket
import sys
import time
from datetime import datetime
from pathlib import Path
import zipfile

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from auth_privado import preparar_espacio_sesion, verificar_acceso_privado
from gestor_expedientes import (
    empaquetar_expediente_completo,
    restaurar_expediente_desde_zip,
)

# ==============================================================================
# CONFIGURACIÓN INICIAL DE PÁGINA Y CONTROL DE ACCESO PRIVADO
# ==============================================================================
st.set_page_config(
    page_title="Automatizador ACINPRO v3.5",
    page_icon="🎵",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Advertencia preventiva en el navegador antes de cerrar o recargar la pestaña
components.html(
    """
    <script>
    (function() {
        const parentWin = window.parent || window;
        parentWin.addEventListener("beforeunload", function (e) {
            const msg = "Antes de cerrar o salir, genera y descarga tu archivo .zip portable para no perder el avance ni poder retomarlo en Windows o Mac High Sierra.";
            e.preventDefault();
            e.returnValue = msg;
            return msg;
        });
    })();
    </script>
    """,
    height=0,
)

if not verificar_acceso_privado():
    st.stop()

# ==============================================================================
# RUTAS DEL PROYECTO (COMPATIBLE CON WEB PRIVADA, VS CODE, WINDOWS Y MACOS)
# ==============================================================================
if os.environ.get("ACINPRO_SRC_DIR"):
    SRC_DIR = Path(os.environ["ACINPRO_SRC_DIR"])
elif getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
    _meipass = Path(sys._MEIPASS)
    SRC_DIR = _meipass / "src" if (_meipass / "src").exists() else _meipass
else:
    SRC_DIR = Path(__file__).resolve().parent

BASE_DIR = preparar_espacio_sesion(SRC_DIR.parent)

SOPORTES_DIR = BASE_DIR / "entrada_soportes"
ENTRADA_DIR = BASE_DIR / "entrada"
RESPALDO_DIR = ENTRADA_DIR / "respaldo"
PLANTILLAS_DIR = BASE_DIR / "plantillas"
SALIDA_DIR = BASE_DIR / "salida"
AUDIOS_ORIGEN_DIR = BASE_DIR / "audios_origen"
AUDIOS_SALIDA_DIR = SALIDA_DIR / "audios_etiquetados"
CONFIG_FILE = BASE_DIR / "config_app.json"

# ==============================================================================
# PALETAS DE COLOR PREDEFINIDAS Y CONFIGURACIÓN PERSISTENTE
# ==============================================================================
TEMAS_PREDEFINIDOS = {
    "Azul Institucional ACINPRO": {
        "primario": "#1B365D",
        "boton": "#0F62FE",
        "pestana": "#1B365D",
        "acento": "#0EA5E9",
        "fondo_suave": "#F0F5FA",
    },
    "Verde Esmeralda": {
        "primario": "#0F5132",
        "boton": "#198754",
        "pestana": "#146C43",
        "acento": "#20C997",
        "fondo_suave": "#EEF7F2",
    },
    "Vinotinto y Dorado": {
        "primario": "#6B1D2F",
        "boton": "#9B2226",
        "pestana": "#7F1D1D",
        "acento": "#D97706",
        "fondo_suave": "#FDF4F5",
    },
    "Morado Estudio Musical": {
        "primario": "#3B1E54",
        "boton": "#6D28D9",
        "pestana": "#5B21B6",
        "acento": "#A855F7",
        "fondo_suave": "#F5F3FF",
    },
    "Grafito Moderno": {
        "primario": "#1F2937",
        "boton": "#2563EB",
        "pestana": "#111827",
        "acento": "#10B981",
        "fondo_suave": "#F3F4F6",
    },
}


def obtener_info_maquina() -> tuple[str, str]:
    try:
        host = socket.gethostname()
    except Exception:
        host = platform.node() or "SERVIDOR-WEB"
    try:
        usuario = getpass.getuser()
    except Exception:
        usuario = "Usuario"
    return host, usuario


def cargar_configuracion() -> dict:
    host, usuario = obtener_info_maquina()
    tema_base = TEMAS_PREDEFINIDOS["Azul Institucional ACINPRO"]
    default_cfg = {
        "titulo_app": "Automatizador de Acreditaciones ACINPRO",
        "nombre_cliente": "Sin cliente asignado",
        "nombre_maquina": f"{host} ({usuario})",
        "tema_nombre": "Azul Institucional ACINPRO",
        "color_primario": tema_base["primario"],
        "color_boton": tema_base["boton"],
        "color_pestana": tema_base["pestana"],
        "color_acento": tema_base["acento"],
        "color_fondo_suave": tema_base["fondo_suave"],
    }
    if CONFIG_FILE.exists():
        try:
            guardada = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            default_cfg.update(guardada)
        except Exception:
            pass
    return default_cfg


def guardar_configuracion(cfg: dict) -> None:
    CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


# ==============================================================================
# CARGA DE MÓDULOS Y UTILIDADES
# ==============================================================================
def cargar_modulo(nombre: str, ruta: Path):
    if not ruta.exists():
        raise FileNotFoundError(f"Falta el archivo requerido: {ruta}")
    spec = importlib.util.spec_from_file_location(nombre, str(ruta))
    modulo = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(modulo)
    return modulo


def formatear_tiempo(segundos: float) -> str:
    seg = max(0, int(round(segundos)))
    m, s = divmod(seg, 60)
    return f"{m}m {s:02d}s" if m > 0 else f"{s}s"


def empaquetar_mp3_zip(
    carpeta_raiz: Path = AUDIOS_SALIDA_DIR,
    carpetas_filtradas: list[str] | None = None,
) -> tuple[bytes, int]:
    """Empaqueta MP3 en un .zip conservando la estructura de carpetas 'ÁLBUM - PARTICIPACIÓN'."""
    if not carpeta_raiz.exists():
        return b"", 0

    buffer = io.BytesIO()
    total = 0
    filtro = set(carpetas_filtradas) if carpetas_filtradas else None

    with zipfile.ZipFile(buffer, "w", compression=zipfile.ZIP_STORED) as zf:
        for mp3_path in sorted(carpeta_raiz.rglob("*.mp3")):
            rel = mp3_path.relative_to(carpeta_raiz)
            carpeta_top = rel.parts[0] if len(rel.parts) > 1 else ""
            if filtro is not None and carpeta_top not in filtro:
                continue
            zf.write(mp3_path, arcname=rel.as_posix())
            total += 1

    return buffer.getvalue(), total


def asegurar_columnas_yt(df: pd.DataFrame, mod_yt) -> pd.DataFrame:
    """Garantiza que un DataFrame cargado de sesiones previas tenga las columnas de aprobación y confianza."""
    df = df.copy()
    defaults = {
        "aprobar": False,
        "confianza_busqueda": "🟡 MEDIA",
        "score_titulo": 0.0,
        "score_artista": 0.0,
        "fuente_audio": "",
        "motivo_descarte": "",
        "youtube_url": "",
        "youtube_titulo": "",
        "youtube_canal": "",
        "youtube_duracion": "",
        "diferencia_seg": "",
        "puntaje_yt": 0.0,
    }
    for col, val in defaults.items():
        if col not in df.columns:
            df[col] = val

    df["aprobar"] = df["aprobar"].apply(
        lambda v: True if str(v).strip().lower() in ("true", "1", "si", "sí") else False
    )
    return df


def listar_archivos_sesion(base_dir: Path) -> list[Path]:
    """Lista todos los archivos activos en la sesión actual (incluyendo copias (Recuperado))."""
    archivos = []
    for sub in ("entrada", "entrada_soportes", "salida", "audios_origen"):
        carp = base_dir / sub
        if not carp.exists():
            continue
        for item in sorted(carp.rglob("*")):
            if item.is_file() and "preview_cache" not in item.parts and not item.name.startswith("_temp_"):
                archivos.append(item)
    return archivos


def inyectar_estilos_personalizados(cfg: dict) -> None:
    p = cfg["color_primario"]
    b = cfg["color_boton"]
    t = cfg["color_pestana"]
    a = cfg["color_acento"]
    f = cfg["color_fondo_suave"]

    st.markdown(
        f"""
        <style>
        .banner-principal {{
            background: linear-gradient(135deg, {p} 0%, {t} 60%, {b} 100%);
            padding: 1.25rem 1.5rem;
            border-radius: 14px;
            color: #FFFFFF;
            margin-bottom: 0.9rem;
            box-shadow: 0 6px 18px rgba(0,0,0,0.12);
        }}
        .banner-principal h1 {{
            margin: 0;
            font-size: 1.65rem;
            font-weight: 800;
            color: #FFFFFF !important;
            letter-spacing: -0.3px;
        }}
        .banner-sub {{
            margin-top: 0.35rem;
            font-size: 0.92rem;
            color: #E2E8F0;
        }}
        .barra-identidad {{
            display: flex;
            flex-wrap: wrap;
            gap: 0.6rem;
            margin-top: 0.85rem;
        }}
        .badge-id {{
            background: rgba(255, 255, 255, 0.16);
            border: 1px solid rgba(255, 255, 255, 0.28);
            padding: 0.28rem 0.72rem;
            border-radius: 999px;
            font-size: 0.82rem;
            font-weight: 600;
            color: #FFFFFF;
        }}
        .stepper-grid {{
            display: grid;
            grid-template-columns: repeat(5, 1fr);
            gap: 0.55rem;
            margin-bottom: 1rem;
        }}
        .step-card {{
            border-radius: 10px;
            padding: 0.65rem 0.8rem;
            border: 1.5px solid #93C5FD !important;
            background: #EFF6FF !important;
            color: #0F172A !important;
            font-size: 0.82rem;
            box-shadow: 0 2px 6px rgba(15, 98, 254, 0.08);
        }}
        .step-card div {{
            color: #1E3A8A !important;
        }}
        .step-done {{
            border: 1.5px solid #86EFAC !important;
            border-left: 6px solid #16A34A !important;
            background: #ECFDF5 !important;
        }}
        .step-done div {{
            color: #14532D !important;
        }}
        .step-ready {{
            border: 1.5px solid #60A5FA !important;
            border-left: 6px solid {b} !important;
            background: #DBEAFE !important;
        }}
        .step-ready div {{
            color: #1E3A8A !important;
        }}
        .step-locked {{
            border: 1.5px solid #CBD5E1 !important;
            border-left: 6px solid #64748B !important;
            background: #E2E8F0 !important;
        }}
        .step-locked div {{
            color: #334155 !important;
        }}
        .step-title {{
            font-weight: 800 !important;
            font-size: 0.86rem !important;
            margin-bottom: 0.18rem;
            color: #0F172A !important;
        }}
        .tab-header-card {{
            background: {f} !important;
            border-left: 6px solid {p};
            border-radius: 10px;
            padding: 0.9rem 1.15rem;
            margin-bottom: 1rem;
        }}
        .tab-header-card h3 {{
            margin: 0 0 0.3rem 0;
            color: {p};
            font-size: 1.12rem;
        }}
        .tab-header-card p {{
            margin: 0;
            font-size: 0.9rem;
            color: #334155;
        }}
        .bloque-seccion {{
            border-radius: 12px;
            padding: 0.85rem 1.15rem;
            margin: 1.1rem 0 0.75rem 0;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
        }}
        .bloque-seccion h4 {{
            margin: 0 0 0.2rem 0;
            font-size: 1.05rem;
            font-weight: 800;
        }}
        .bloque-seccion p {{
            margin: 0;
            font-size: 0.86rem;
            color: #334155;
        }}
        .ficha-comparativa {{
            background: #EFF6FF !important;
            border: 1.5px solid #93C5FD !important;
            border-left: 5px solid #D97706;
            border-radius: 10px;
            padding: 0.85rem 1rem;
            font-size: 0.88rem;
            line-height: 1.55;
        }}
        .lock-box {{
            background: #FEF2F2;
            border: 1px solid #FECACA;
            border-left: 6px solid #DC2626;
            border-radius: 10px;
            padding: 1rem 1.2rem;
            margin: 0.8rem 0;
            color: #7F1D1D;
        }}
        .guide-card {{
            background: #EFF6FF !important;
            border: 1.5px solid #93C5FD !important;
            border-top: 4px solid {a};
            border-radius: 12px;
            padding: 0.95rem 1.05rem;
            height: 100%;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
        }}
        .guide-card h4 {{
            margin: 0 0 0.4rem 0;
            color: {p};
            font-size: 0.95rem;
        }}
        .guide-card p {{
            margin: 0;
            font-size: 0.84rem;
            color: #475569;
            line-height: 1.45;
        }}
        /* Barra de pestañas persistentes (st.radio horizontal estilizado) */
        div[role="radiogroup"][aria-label="Navegación Principal"] {{
            display: flex;
            flex-wrap: wrap;
            gap: 0.42rem;
            background-color: #F1F5F9;
            padding: 0.48rem;
            border-radius: 12px;
            margin-bottom: 0.8rem;
        }}
        div[role="radiogroup"][aria-label="Navegación Principal"] > label {{
            background-color: #FFFFFF !important;
            border: 1.5px solid #93C5FD !important;
            border-radius: 9px !important;
            padding: 0.48rem 0.88rem !important;
            font-weight: 600 !important;
            color: #334155 !important;
            cursor: pointer !important;
            margin: 0 !important;
            transition: all 0.18s ease !important;
        }}
        div[role="radiogroup"][aria-label="Navegación Principal"] > label:hover {{
            border-color: {t} !important;
            color: {t} !important;
            transform: translateY(-1px);
        }}
        div[role="radiogroup"][aria-label="Navegación Principal"] > label:has(input:checked) {{
            background-color: {t} !important;
            color: #FFFFFF !important;
            border-color: {t} !important;
            box-shadow: 0 4px 10px rgba(0, 0, 0, 0.14) !important;
        }}
        div[role="radiogroup"][aria-label="Navegación Principal"] > label:has(input:checked) p,
        div[role="radiogroup"][aria-label="Navegación Principal"] > label:has(input:checked) span {{
            color: #FFFFFF !important;
        }}
        div[role="radiogroup"][aria-label="Navegación Principal"] > label > div:first-child {{
            display: none !important;
        }}
        div.stButton > button[kind="primary"] {{
            background-color: {b} !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 9px !important;
            font-weight: 700 !important;
            padding: 0.55rem 1.1rem !important;
            box-shadow: 0 3px 8px rgba(0, 0, 0, 0.12) !important;
            transition: all 0.18s ease !important;
        }}
        div.stButton > button[kind="primary"]:hover:not(:disabled) {{
            filter: brightness(1.09);
            transform: translateY(-1px);
        }}
        div.stButton > button[kind="secondary"] {{
            background-color: #FFFFFF !important;
            color: {p} !important;
            border: 1.5px solid {p} !important;
            border-radius: 9px !important;
            font-weight: 600 !important;
        }}
        div.stButton > button:disabled {{
            background-color: #E2E8F0 !important;
            color: #94A3B8 !important;
            border: 1.5px solid #93C5FD !important;
            box-shadow: none !important;
            cursor: not-allowed !important;
            opacity: 0.78 !important;
        }}
        div.stDownloadButton > button {{
            background-color: #15803D !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 9px !important;
            font-weight: 700 !important;
            padding: 0.55rem 1.1rem !important;
        }}
        div.stDownloadButton > button:hover {{
            background-color: #166534 !important;
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def tarjeta_pestana(titulo: str, descripcion: str, requisito: str, resultado: str) -> None:
    st.markdown(
        f"""
        <div class="tab-header-card">
            <h3>{titulo}</h3>
            <p><strong>Qué hace:</strong> {descripcion}<br>
            <strong>Prerrequisito:</strong> {requisito} &nbsp;|&nbsp;
            <strong>Resultado:</strong> {resultado}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def bloque_visual(titulo: str, subtitulo: str, color_borde: str, color_fondo: str) -> None:
    st.markdown(
        f"""
        <div class="bloque-seccion" style="background:{color_fondo}; border:1px solid {color_borde}44; border-left:7px solid {color_borde};">
            <h4 style="color:{color_borde};">{titulo}</h4>
            <p>{subtitulo}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def mostrar_aviso_bloqueo(motivo: str, accion_sugerida: str) -> None:
    st.markdown(
        f"""
        <div class="lock-box">
            <strong>🔒 Paso bloqueado por prerrequisito pendiente</strong><br>
            {motivo}<br>
            <em>👉 Cómo desbloquearlo: {accion_sugerida}</em>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# CARGA DE MÓDULOS DE NEGOCIO Y ESTADO DE SESIÓN
# ==============================================================================
mod_dig = cargar_modulo("mod_dig", SRC_DIR / "00_digitalizar_soportes.py")
mod_parse = cargar_modulo("mod_parse", SRC_DIR / "01_parse_docx.py")
mod_meta = cargar_modulo("mod_meta", SRC_DIR / "02_buscar_metadatos.py")
mod_excel = cargar_modulo("mod_excel", SRC_DIR / "03_generar_planillas.py")
mod_mp3 = cargar_modulo("mod_mp3", SRC_DIR / "04_etiquetar_mp3.py")
mod_decl = cargar_modulo("mod_decl", SRC_DIR / "05_generar_declaracion_docx.py")
mod_yt = cargar_modulo("mod_yt", SRC_DIR / "06_youtube_a_mp3.py")

if "cfg" not in st.session_state:
    st.session_state["cfg"] = cargar_configuracion()

cfg = st.session_state["cfg"]

ruta_docx_local = ENTRADA_DIR / "declaracion.docx"
ruta_docx_rec = ENTRADA_DIR / "declaracion (Recuperado).docx"
ruta_plantilla_local = PLANTILLAS_DIR / "FO-A-05_base.xlsx"
ruta_qa_local = SALIDA_DIR / "reporte_qa.xlsx"
ruta_qa_rec = SALIDA_DIR / "reporte_qa (Recuperado).xlsx"
ruta_json_extraido = SALIDA_DIR / "01_catalogo_extraido.json"
ruta_yt_local = SALIDA_DIR / "reporte_youtube_links.xlsx"
ruta_yt_aprob_local = SALIDA_DIR / "reporte_youtube_aprobadas.xlsx"

if "datos_extraidos" not in st.session_state:
    if ruta_json_extraido.exists():
        try:
            st.session_state["datos_extraidos"] = json.loads(ruta_json_extraido.read_text(encoding="utf-8"))
        except Exception:
            pass
    elif ruta_docx_local.exists() or ruta_docx_rec.exists():
        try:
            _doc_obj = ruta_docx_rec if ruta_docx_rec.exists() else ruta_docx_local
            st.session_state["datos_extraidos"] = mod_parse.extraer_declaracion(_doc_obj)
        except Exception:
            pass

if "df_qa" not in st.session_state and (ruta_qa_local.exists() or ruta_qa_rec.exists()):
    try:
        _qa_obj = ruta_qa_rec if ruta_qa_rec.exists() else ruta_qa_local
        socio_cargado, df_cargado = mod_excel.cargar_datos_para_planillas(_qa_obj)
        st.session_state["df_qa"] = df_cargado
        st.session_state["socio"] = socio_cargado
    except Exception:
        pass

if "df_yt_links" not in st.session_state and ruta_yt_local.exists():
    try:
        df_yt_prev = pd.read_excel(ruta_yt_local)
        st.session_state["df_yt_links"] = asegurar_columnas_yt(df_yt_prev, mod_yt)
    except Exception:
        pass

if "editor_yt_ver" not in st.session_state:
    st.session_state["editor_yt_ver"] = 0

if "preview_pos" not in st.session_state:
    st.session_state["preview_pos"] = 0

if "tab_activa_idx" not in st.session_state:
    st.session_state["tab_activa_idx"] = 1

# ==============================================================================
# BARRA LATERAL: PERSONALIZACIÓN, PROYECTO PORTABLE (.ZIP), RECUPERACIÓN Y CIERRE
# ==============================================================================
with st.sidebar:
    if st.session_state.get("_estado_recuperacion_activa"):
        _etq_rec = st.session_state.get("_etiqueta_sesion_recuperada", "Expediente (Recuperado)")
        _arch_rec = st.session_state.get("_archivos_recuperados_lista", [])
        _lista_rec_md = "\n".join(f"- `{x}`" for x in _arch_rec) if _arch_rec else "- *(Sin documentos Office nuevos)*"
        st.info(
            f"🗂️ **Sesión en recuperación temporal:** `{_etq_rec}`\n\n"
            "⚠️ Este expediente es **temporal de recuperación** (estilo Office). "
            "Si cierras o recargas en la nube sin exportar, se perderá; descarga un nuevo **.zip** al terminar.\n\n"
            f"**Archivos (Recuperado) generados:**\n{_lista_rec_md}"
        )

    st.markdown("## 🎨 Personalización y Marca")
    cfg["titulo_app"] = st.text_input(
        "Nombre del aplicativo / estudio",
        value=cfg["titulo_app"],
        help="Título que aparece en el encabezado superior de la aplicación.",
    )

    socio_detectado = ""
    if "datos_extraidos" in st.session_state:
        socio_detectado = st.session_state["datos_extraidos"].get("socio", {}).get("nombre", "")

    cfg["nombre_cliente"] = st.text_input(
        "Nombre del cliente / artista activo",
        value=socio_detectado or cfg["nombre_cliente"],
        help="Identifica el expediente en curso en la barra superior.",
    )

    host_auto, user_auto = obtener_info_maquina()
    cfg["nombre_maquina"] = st.text_input(
        "Nombre del equipo / entorno",
        value=cfg["nombre_maquina"],
        help=f"Detectado automáticamente: {host_auto} ({user_auto}). Puedes poner un alias amigable.",
    )

    st.divider()
    st.markdown("## 🖌️ Colores de Pestañas y Botones")
    opciones_tema = list(TEMAS_PREDEFINIDOS.keys()) + ["Personalizado"]
    idx_tema = opciones_tema.index(cfg["tema_nombre"]) if cfg["tema_nombre"] in opciones_tema else 0
    tema_sel = st.selectbox("Paleta de color", opciones_tema, index=idx_tema)
    cfg["tema_nombre"] = tema_sel

    if tema_sel != "Personalizado":
        pal = TEMAS_PREDEFINIDOS[tema_sel]
        cfg["color_primario"] = pal["primario"]
        cfg["color_boton"] = pal["boton"]
        cfg["color_pestana"] = pal["pestana"]
        cfg["color_acento"] = pal["acento"]
        cfg["color_fondo_suave"] = pal["fondo_suave"]
    else:
        cp1, cp2 = st.columns(2)
        cfg["color_primario"] = cp1.color_picker("Encabezado", cfg["color_primario"])
        cfg["color_boton"] = cp2.color_picker("Botones", cfg["color_boton"])
        cp3, cp4 = st.columns(2)
        cfg["color_pestana"] = cp3.color_picker("Pestaña activa", cfg["color_pestana"])
        cfg["color_acento"] = cp4.color_picker("Acento", cfg["color_acento"])

    if st.button(
        "💾 Guardar personalización",
        use_container_width=True,
        help="Guarda nombre, cliente, entorno y colores en la sesión activa.",
    ):
        guardar_configuracion(cfg)
        st.toast("✅ Personalización guardada")
        st.success("Configuración guardada.")

    st.divider()
    st.markdown("## 💼 Proyecto / Expediente Portable (.zip)")
    _nombre_cli_exp = cfg.get("nombre_cliente", "").strip() or "ACINPRO"

    if st.button(
        "📦 Preparar Expediente Completo (.zip)",
        use_container_width=True,
        key="btn_prep_exp_zip",
        help="Empaqueta planillas, declaración, reportes QA/YouTube, soportes y MP3 en un único .zip portable.",
    ):
        _zb, _zn, _zc = empaquetar_expediente_completo(BASE_DIR, _nombre_cli_exp)
        st.session_state["_exp_zip_bytes"] = _zb
        st.session_state["_exp_zip_name"] = _zn
        st.session_state["_exp_zip_cnt"] = _zc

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
        if _up_exp is not None and st.button(
            "🔄 Restaurar expediente en sesión",
            use_container_width=True,
            key="btn_restaurar_zip",
        ):
            _res_rest = restaurar_expediente_desde_zip(_up_exp.getvalue(), BASE_DIR, marcar_recuperado=True)
            st.session_state["_estado_recuperacion_activa"] = True
            st.session_state["_etiqueta_sesion_recuperada"] = _res_rest.get(
                "etiqueta_sesion", "Expediente (Recuperado)"
            )
            st.session_state["_archivos_recuperados_lista"] = _res_rest.get("recuperados_creados", [])
            st.session_state.pop("datos_extraidos", None)
            st.session_state.pop("df_qa", None)
            st.session_state.pop("df_yt_links", None)
            st.success(f"Restaurados {_res_rest['archivos_restaurados']} archivos en modo recuperación temporal.")
            st.rerun()

    _archivos_sesion_act = listar_archivos_sesion(BASE_DIR)
    with st.expander(f"📁 Archivos en esta sesión ({len(_archivos_sesion_act)})", expanded=bool(st.session_state.get("_estado_recuperacion_activa"))):
        if not _archivos_sesion_act:
            st.caption("Aún no hay archivos cargados en esta sesión.")
        else:
            for _item_s in _archivos_sesion_act:
                _rel_s = _item_s.relative_to(BASE_DIR).as_posix()
                st.write(f"- `{_rel_s}`")
            _archivos_rec_paths = [p for p in _archivos_sesion_act if "(Recuperado)" in p.name]
            if _archivos_rec_paths:
                _sel_rec_dl = st.selectbox(
                    "Descargar copia (Recuperado)",
                    options=_archivos_rec_paths,
                    format_func=lambda p: p.name,
                    key="sel_dl_recuperado",
                )
                st.download_button(
                    label=f"⬇️ Descargar {_sel_rec_dl.name}",
                    data=_sel_rec_dl.read_bytes(),
                    file_name=_sel_rec_dl.name,
                    use_container_width=True,
                    key="btn_dl_recuperado_ind",
                )

    st.divider()
    st.markdown("## 🔐 Control de Flujo y Sesión")
    modo_experto = st.toggle(
        "Desbloquear todos los pasos (Modo Experto)",
        value=False,
        help="Desactivado por defecto para evitar errores de secuencia. Actívalo solo si necesitas saltar pasos.",
    )

    if not st.session_state.get("_confirmar_cierre_sesion", False):
        if st.button("🚪 Cerrar / Salir de la sesión", use_container_width=True, key="btn_solicitar_cierre"):
            st.session_state["_confirmar_cierre_sesion"] = True
            st.rerun()
    else:
        st.warning(
            "⚠️ **Vas a cerrar o salir de la sesión.** En la nube los archivos temporales se pierden al cerrar. "
            "Crea y descarga tu **archivo .zip portable** antes de salir para retomarlo en **Windows** o **Mac High Sierra**."
        )
        _zcb, _zcn, _ = empaquetar_expediente_completo(BASE_DIR, _nombre_cli_exp)
        st.download_button(
            label="📦 Generar y descargar .zip portable ahora",
            data=_zcb,
            file_name=_zcn,
            mime="application/zip",
            use_container_width=True,
            key="dl_zip_antes_de_cerrar",
        )
        _col_c1, _col_c2 = st.columns(2)
        with _col_c1:
            if st.button("✅ Cerrar ahora", use_container_width=True, key="btn_confirmar_salir"):
                st.session_state["autenticado_acinpro"] = False
                st.session_state["_confirmar_cierre_sesion"] = False
                st.rerun()
        with _col_c2:
            if st.button("↩️ Cancelar", use_container_width=True, key="btn_cancelar_cierre"):
                st.session_state["_confirmar_cierre_sesion"] = False
                st.rerun()

    st.caption(f"📁 Espacio de sesión: `{BASE_DIR.name}`")
    st.caption(f"🖥️ Sistema: `{platform.system()}`")

inyectar_estilos_personalizados(cfg)

# ==============================================================================
# EVALUACIÓN DE PRERREQUISITOS EN TIEMPO REAL
# ==============================================================================
motores_ocr = mod_dig.estado_motores_offline()
paso0_ok = "df_borrador_dig" in st.session_state and not st.session_state["df_borrador_dig"].empty
paso1_ok = "datos_extraidos" in st.session_state and len(st.session_state["datos_extraidos"].get("pistas", [])) > 0
plantilla_ok = ruta_plantilla_local.exists()
paso2_ok = "df_qa" in st.session_state and not st.session_state["df_qa"].empty
planillas_generadas = list((SALIDA_DIR / "planillas").glob("*.xlsx")) if (SALIDA_DIR / "planillas").exists() else []
paso3_ok = len(planillas_generadas) > 0
mp3_existentes = sorted(AUDIOS_SALIDA_DIR.rglob("*.mp3")) if AUDIOS_SALIDA_DIR.exists() else []
paso4_ok = len(mp3_existentes) > 0
ffmpeg_ok = mod_yt.obtener_ruta_ffmpeg()

desbloq_p2 = paso1_ok or modo_experto
desbloq_p3 = paso2_ok or modo_experto
desbloq_p4 = paso2_ok or modo_experto

# ==============================================================================
# ENCABEZADO VISUAL Y BARRA DE PROGRESO (STEPPER)
# ==============================================================================
cliente_visible = cfg["nombre_cliente"].strip() or "Sin cliente asignado"
if st.session_state.get("_estado_recuperacion_activa") and "(Recuperado)" not in cliente_visible:
    cliente_visible = f"{cliente_visible} (Recuperado)"

maquina_visible = cfg["nombre_maquina"].strip() or host_auto
fecha_hoy = datetime.now().strftime("%d/%m/%Y")

st.markdown(
    f"""
    <div class="banner-principal">
        <h1>🎵 {cfg['titulo_app']}</h1>
        <div class="banner-sub">
            Digitalización Offline • Planillas FO-A-05 (máx. 14 filas) • Búsqueda Anti-Coladas + Pre-escucha • MP3 con Portada APIC
        </div>
        <div class="barra-identidad">
            <span class="badge-id">👤 Cliente: {cliente_visible}</span>
            <span class="badge-id">💻 Entorno: {maquina_visible}</span>
            <span class="badge-id">📅 Fecha: {fecha_hoy}</span>
            <span class="badge-id">📄 Plantilla FO-A-05: {'Lista' if plantilla_ok else 'Pendiente'}</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


def _clase_step(completado: bool, desbloqueado: bool, opcional: bool = False) -> tuple[str, str]:
    if completado:
        return "step-done", "✅ Completado"
    if desbloqueado:
        return "step-ready", "🔓 Opcional / Listo" if opcional else "🔓 Listo para ejecutar"
    return "step-locked", "🔒 Bloqueado"


s0_cls, s0_txt = _clase_step(paso0_ok, True, opcional=True)
s1_cls, s1_txt = _clase_step(paso1_ok, True)
s2_cls, s2_txt = _clase_step(paso2_ok, desbloq_p2)
s3_cls, s3_txt = _clase_step(paso3_ok, desbloq_p3)
s4_cls, s4_txt = _clase_step(paso4_ok, desbloq_p4)

st.markdown(
    f"""
    <div class="stepper-grid">
        <div class="step-card {s0_cls}">
            <div class="step-title">Paso 0: Fotos / PDF</div>
            <div>{s0_txt} {'(' + str(len(st.session_state['df_borrador_dig'])) + ' pistas)' if paso0_ok else ''}</div>
        </div>
        <div class="step-card {s1_cls}">
            <div class="step-title">Paso 1: Expediente Word</div>
            <div>{s1_txt} {'(' + str(len(st.session_state['datos_extraidos']['pistas'])) + ' pistas)' if paso1_ok else ''}</div>
        </div>
        <div class="step-card {s2_cls}">
            <div class="step-title">Paso 2: Metadatos e ISRC</div>
            <div>{s2_txt} {'(' + str(len(st.session_state['df_qa'])) + ' filas QA)' if paso2_ok else ''}</div>
        </div>
        <div class="step-card {s3_cls}">
            <div class="step-title">Paso 3: Planillas FO-A-05</div>
            <div>{s3_txt} {'(' + str(len(planillas_generadas)) + ' Excel)' if paso3_ok else ''}</div>
        </div>
        <div class="step-card {s4_cls}">
            <div class="step-title">Paso 4: Audios MP3 + ZIP</div>
            <div>{s4_txt} {'(' + str(len(mp3_existentes)) + ' MP3)' if paso4_ok else ''}</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# NAVEGACIÓN PERSISTENTE POR PESTAÑAS (NO REINICIA A PESTAÑA 0 AL HACER RERUN)
# ==============================================================================
etiquetas_tabs = [
    "✅ 0. Digitalizar Fotos/PDF" if paso0_ok else "📸 0. Digitalizar Fotos/PDF",
    "✅ 1. Cargar Expediente" if paso1_ok else "🔓 1. Cargar Expediente",
    ("✅" if paso2_ok else ("🔓" if desbloq_p2 else "🔒")) + " 2. Buscar ISRC",
    ("✅" if paso3_ok else ("🔓" if desbloq_p3 else "🔒")) + " 3. Planillas y Declaración",
    ("✅" if paso4_ok else ("🔓" if desbloq_p4 else "🔒")) + " 4. Música → MP3 y ZIP",
    "🔎 5. Auditar Planilla Excel",
    "📘 6. Guía Visual y Ayuda",
]

idx_tab_sel = st.radio(
    "Navegación Principal",
    options=list(range(len(etiquetas_tabs))),
    index=int(st.session_state.get("tab_activa_idx", 1)),
    format_func=lambda i: etiquetas_tabs[i],
    horizontal=True,
    label_visibility="collapsed",
)
st.session_state["tab_activa_idx"] = idx_tab_sel

# ==============================================================================
# PESTAÑA 0: DIGITALIZADOR (FOTOS Y PDFs → BORRADOR declaracion.docx)
# ==============================================================================
if idx_tab_sel == 0:
    tarjeta_pestana(
        "Paso 0 (Opcional): Digitalizar Fotos de Carátulas y PDFs → Borrador declaracion.docx",
        "Lee PDFs digitales, PDFs escaneados y fotografías (carátulas, capturas, listas) para generar un borrador editable en formato DJ-ACINPRO-01.",
        "Ninguno (si ya tienes declaracion.docx listo, puedes ir directo al Paso 1).",
        "Borrador Word descargable y/o envío directo al flujo activo (desbloqueando el Paso 2).",
    )

    mc1, mc2, mc3 = st.columns(3)
    mc1.metric("📄 PDF Digital (pypdf)", "✅ Listo" if motores_ocr["pypdf"] else "❌ Falta instalar")
    mc2.metric("📸 OCR Fotos (RapidOCR)", "✅ Listo" if motores_ocr["rapidocr"] else "❌ Falta instalar")
    mc3.metric("📑 PDF Escaneado (pypdfium2)", "✅ Listo" if motores_ocr["listo_pdf_escaneado"] else "⚠️ Pendiente")

    if not (motores_ocr["pypdf"] and motores_ocr["rapidocr"] and motores_ocr["pypdfium2"]):
        st.warning(
            "Para activar la lectura completa de fotos y PDFs escaneados, instala:\n"
            "`pip install pypdf pypdfium2 rapidocr-onnxruntime`"
        )

    st.subheader("A. Fuente de archivos (subida desde navegador y/o carpeta de sesión)")
    SOPORTES_DIR.mkdir(parents=True, exist_ok=True)

    col_in1, col_in2 = st.columns(2)
    with col_in1:
        st.markdown("**Opción 1 — Subir fotos, PDFs o archivo .zip** (se guardan en tu sesión):")
        subcarpeta_destino = st.text_input(
            "Nombre de subcarpeta opcional para archivos sueltos (ej: FARID ORTIZ - PONTE LAS PILAS)",
            value="",
            help="Si subes varias fotos de un mismo disco, ponle nombre de subcarpeta para que el sistema las lea agrupadas.",
        )
        archivos_subidos = st.file_uploader(
            "Subir fotos (.jpg, .png, .webp), PDFs (.pdf) o un archivo .zip con subcarpetas",
            type=["jpg", "jpeg", "png", "webp", "pdf", "zip"],
            accept_multiple_files=True,
            key="uploader_soportes",
        )
        if st.button(
            "💾 Guardar archivos subidos en la sesión",
            disabled=(not archivos_subidos),
            use_container_width=True,
        ):
            guardados = 0
            carpeta_dest = SOPORTES_DIR / subcarpeta_destino.strip() if subcarpeta_destino.strip() else SOPORTES_DIR
            carpeta_dest.mkdir(parents=True, exist_ok=True)
            for f in archivos_subidos:
                if f.name.lower().endswith(".zip"):
                    guardados += mod_dig.extraer_zip_a_carpeta(f.getvalue(), SOPORTES_DIR)
                else:
                    (carpeta_dest / f.name).write_bytes(f.getvalue())
                    guardados += 1
            st.toast(f"✅ {guardados} archivo(s) guardados en la sesión")
            st.success(f"✅ {guardados} archivo(s) listos para escanear.")

    with col_in2:
        st.markdown(f"**Opción 2 — Carpeta de soportes de la sesión:** `{SOPORTES_DIR.name}`")
        soportes_detectados = sorted(
            p for p in SOPORTES_DIR.rglob("*")
            if p.is_file() and p.suffix.lower() in mod_dig.EXTENSIONES_SOPORTADAS
        )
        subcarpetas_sop = sorted(
            {
                p.relative_to(SOPORTES_DIR).parts[0]
                for p in soportes_detectados
                if len(p.relative_to(SOPORTES_DIR).parts) > 1
            }
        )
        st.info(
            f"📂 Detectados **{len(soportes_detectados)} archivo(s)** "
            f"(en **{len(subcarpetas_sop)} subcarpeta(s)** de álbumes + archivos en raíz)."
        )
        with st.expander("Ver archivos listos para escanear"):
            if soportes_detectados:
                for sp in soportes_detectados:
                    st.write(f"- `{sp.relative_to(SOPORTES_DIR)}`")
            else:
                st.caption("Sube arriba tus fotos, PDFs o un archivo .zip comprimido por álbumes.")

    st.divider()
    st.subheader("B. Opciones de lectura y escaneo")
    op1, op2, op3 = st.columns([1.4, 1.3, 1.3])
    inst_defecto = op1.text_input(
        "Instrumento por defecto (si no figura en la foto)",
        value="",
        placeholder="Ej: CONGAS o CAJA",
    )
    excluir_id = op2.checkbox(
        "Omitir archivos de Cédula / RUT del escaneo de repertorio",
        value=True,
    )
    mejorar_img = op3.checkbox(
        "Mejorar contraste y nitidez en fotos (carátulas brillantes)",
        value=True,
    )

    puede_escanear = len(soportes_detectados) > 0 and (motores_ocr["pypdf"] or motores_ocr["rapidocr"])
    if st.button(
        "🔎 Escanear soportes cargados",
        type="primary",
        disabled=(not puede_escanear),
    ):
        t_ini = time.time()
        with st.status("⏳ Escaneando fotos y PDFs... Por favor espera y no recargues la ventana.", expanded=True) as status_dig:
            barra_d = st.progress(0.0)
            txt_d = st.empty()

            def _cb_dig(i, t, f):
                trans = time.time() - t_ini
                eta = (trans / max(i, 1)) * max(t - i, 0)
                barra_d.progress(i / max(t, 1))
                txt_d.markdown(
                    f"**[{i}/{t}]** Leyendo `{f}` | ⏱️ Transcurrido: `{formatear_tiempo(trans)}` | Restante aprox.: `{formatear_tiempo(eta)}`"
                )

            res_dig = mod_dig.escanear_carpeta_soportes(
                carpeta_raiz=SOPORTES_DIR,
                instrumento_defecto=inst_defecto,
                excluir_documentos_id=excluir_id,
                mejorar_contraste=mejorar_img,
                callback_progreso=_cb_dig,
            )
            status_dig.update(
                label=f"✅ Escaneo completado en {formatear_tiempo(time.time() - t_ini)}: {len(res_dig['df_pistas'])} pista(s) detectadas.",
                state="complete",
            )
        st.session_state["df_borrador_dig"] = res_dig["df_pistas"]
        st.session_state["socio_borrador_dig"] = res_dig["socio_detectado"]
        st.session_state["detalle_archivos_dig"] = res_dig["detalle_archivos"]
        st.session_state["omitidos_id_dig"] = res_dig["omitidos_id"]
        st.toast(f"✅ Digitalización lista: {len(res_dig['df_pistas'])} pistas extraídas")
        st.rerun()

    if "detalle_archivos_dig" in st.session_state:
        if st.session_state.get("omitidos_id_dig"):
            st.info("🛡️ Archivos de identidad excluidos: " + ", ".join(st.session_state["omitidos_id_dig"]))

        st.divider()
        st.subheader("C. Datos del socio (formulario + autocompletado desde cartas PDF)")
        s_dig = st.session_state.get(
            "socio_borrador_dig",
            {"nombre": "", "cedula": "", "telefono": "", "celular": "", "correo": "", "genero_default": "VALLENATO"},
        )
        sc1, sc2, sc3 = st.columns([2.2, 1.3, 1.3])
        s_dig["nombre"] = sc1.text_input("Nombre completo del socio", value=s_dig.get("nombre", ""), key="dig_nom")
        s_dig["cedula"] = sc2.text_input("Cédula de ciudadanía", value=s_dig.get("cedula", ""), key="dig_cc")
        s_dig["celular"] = sc3.text_input("Celular / WhatsApp", value=s_dig.get("celular", ""), key="dig_cel")

        sc4, sc5, sc6 = st.columns([1.3, 2.2, 1.3])
        s_dig["telefono"] = sc4.text_input("Teléfono fijo (opcional)", value=s_dig.get("telefono", ""), key="dig_tel")
        s_dig["correo"] = sc5.text_input("Correo electrónico", value=s_dig.get("correo", ""), key="dig_mail")
        s_dig["genero_default"] = sc6.text_input("Género principal", value=s_dig.get("genero_default", "VALLENATO"), key="dig_gen")
        st.session_state["socio_borrador_dig"] = s_dig

        st.subheader("D. Mesa de revisión y edición del borrador (antes de crear el Word)")
        df_bor = st.session_state["df_borrador_dig"]

        if not df_bor.empty:
            albs_bor = sorted(df_bor["album"].dropna().unique().tolist())
            ha1, ha2, ha3 = st.columns([1.8, 1.4, 1.2])
            alb_aplicar = ha1.selectbox("Aplicar instrumento masivo al álbum:", ["(Todos los álbumes)"] + albs_bor)
            inst_masivo = ha2.text_input("Instrumento(s) (ej: CONGAS o CONGAS; CAJA)", value=inst_defecto or "CONGAS", key="inst_masivo_dig")
            if ha3.button("⚡ Aplicar a filas", use_container_width=True):
                if alb_aplicar == "(Todos los álbumes)":
                    df_bor["instrumento"] = inst_masivo.strip().upper()
                else:
                    df_bor.loc[df_bor["album"] == alb_aplicar, "instrumento"] = inst_masivo.strip().upper()
                st.session_state["df_borrador_dig"] = df_bor
                st.rerun()

        df_bor_edit = st.data_editor(
            df_bor,
            use_container_width=True,
            num_rows="dynamic",
            key="editor_borrador_dig",
        )
        st.session_state["df_borrador_dig"] = df_bor_edit

        with st.expander("📝 Ver texto crudo extraído de cada foto/PDF"):
            df_det = pd.DataFrame(st.session_state["detalle_archivos_dig"])
            st.dataframe(
                df_det[["grupo", "archivo", "metodo", "confianza", "caracteres", "alerta"]],
                use_container_width=True,
                hide_index=True,
            )
            for item in st.session_state["detalle_archivos_dig"]:
                st.markdown(f"**`{item['archivo']}`** ({item['metodo']} — confianza {item['confianza']} %)")
                st.code(item["texto_crudo"] or "(Sin texto detectado)", language="text")

        st.divider()
        st.subheader("E. Guardar Borrador Word (DJ-ACINPRO-01) y/o pasar directo al Paso 2")
        pendientes_txt = st.text_area(
            "Producciones pendientes por anotar en la Sección 5 (una por línea, opcional)",
            placeholder="Ej: PENDIENTE BAILA EN LA CALLE DVD – FARID ORTIZ, JADER DURAN",
            height=70,
        )

        filas_incluidas = (
            df_bor_edit[df_bor_edit["incluir"] == True].copy()  # noqa: E712
            if (not df_bor_edit.empty and "incluir" in df_bor_edit.columns)
            else df_bor_edit.copy()
        )
        puede_exportar_bor = not filas_incluidas.empty

        def _armar_datos_borrador() -> dict:
            pistas_out = []
            for _, row in filas_incluidas.iterrows():
                tit = str(row.get("titulo_declarado", "")).strip()
                if not tit:
                    continue
                pistas_out.append(
                    {
                        "album": str(row.get("album", "")).strip().upper(),
                        "artista": str(row.get("artista", "")).strip().upper(),
                        "anio_declarado": str(row.get("anio", "")).replace(".0", "").strip(),
                        "tipo": str(row.get("tipo", "Estudio")).strip() or "Estudio",
                        "num_declarado": int(float(row["num_declarado"])) if str(row.get("num_declarado", "")).replace(".", "", 1).isdigit() else len(pistas_out) + 1,
                        "titulo_declarado": tit.upper(),
                        "instrumento": str(row.get("instrumento", "POR DEFINIR")).strip().upper(),
                        "duracion": str(row.get("duracion_detectada", "")).strip(),
                        "soporte": str(row.get("soporte", "")).strip(),
                    }
                )
            pends = [x.strip() for x in pendientes_txt.splitlines() if x.strip()]
            return {"socio": dict(s_dig), "pistas": pistas_out, "pendientes": pends}

        g_col1, g_col2 = st.columns(2)
        with g_col1:
            if st.button(
                "📄 1. Generar Borrador Word para descargar",
                type="secondary",
                disabled=(not puede_exportar_bor),
                use_container_width=True,
            ):
                datos_b = _armar_datos_borrador()
                slug = mod_decl._limpiar_nombre_archivo(datos_b["socio"].get("nombre") or "BORRADOR")
                ruta_bor_out = SALIDA_DIR / f"BORRADOR_DECLARACION_{slug}.docx"
                mod_decl.generar_declaracion_optimizada(datos_b, ruta_bor_out)
                st.session_state["ruta_borrador_docx"] = str(ruta_bor_out)
                st.toast("✅ Borrador Word generado")
                st.success(f"✅ Borrador Word creado con {len(datos_b['pistas'])} pistas: `{ruta_bor_out.name}`")

        with g_col2:
            if st.button(
                "🚀 2. Activar como Declaración Principal (desbloquea Paso 2)",
                type="primary",
                disabled=(not puede_exportar_bor),
                use_container_width=True,
            ):
                datos_b = _armar_datos_borrador()
                slug = mod_decl._limpiar_nombre_archivo(datos_b["socio"].get("nombre") or "BORRADOR")
                ruta_bor_out = SALIDA_DIR / f"BORRADOR_DECLARACION_{slug}.docx"
                mod_decl.generar_declaracion_optimizada(datos_b, ruta_bor_out)

                ENTRADA_DIR.mkdir(parents=True, exist_ok=True)
                msg_bkp = ""
                if ruta_docx_local.exists():
                    RESPALDO_DIR.mkdir(parents=True, exist_ok=True)
                    marca = datetime.now().strftime("%Y%m%d_%H%M%S")
                    bkp_path = RESPALDO_DIR / f"declaracion_respaldo_{marca}.docx"
                    shutil.copy2(ruta_docx_local, bkp_path)
                    msg_bkp = f" (Respaldo guardado: `{bkp_path.name}`)"

                shutil.copy2(ruta_bor_out, ruta_docx_local)
                datos_recargados = mod_parse.extraer_declaracion(ruta_docx_local)
                mod_parse.guardar_extraccion(datos_recargados, SALIDA_DIR)
                st.session_state["datos_extraidos"] = datos_recargados
                st.session_state["ruta_borrador_docx"] = str(ruta_bor_out)
                if datos_recargados["socio"].get("nombre"):
                    st.session_state["cfg"]["nombre_cliente"] = datos_recargados["socio"]["nombre"]

                st.toast("🚀 Declaración activada — Paso 2 desbloqueado")
                st.success(f"✅ Declaración activada correctamente{msg_bkp}.")
                st.rerun()

        if "ruta_borrador_docx" in st.session_state and Path(st.session_state["ruta_borrador_docx"]).exists():
            rb_path = Path(st.session_state["ruta_borrador_docx"])
            st.download_button(
                label=f"⬇️ Descargar Borrador Word ({rb_path.name})",
                data=rb_path.read_bytes(),
                file_name=rb_path.name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )

# ==============================================================================
# PESTAÑA 1: CARGAR Y OPTIMIZAR DECLARACIÓN
# ==============================================================================
elif idx_tab_sel == 1:
    tarjeta_pestana(
        "Paso 1: Carga de archivos base y optimización de la declaración",
        "Lee la declaración juramentada (.docx), extrae los álbumes, canciones e instrumentos, y verifica la plantilla oficial FO-A-05.",
        "Ninguno (punto de inicio si ya tienes el Word; si partes de fotos/PDF usa primero el Paso 0).",
        "Catálogo estructurado listo para consultar códigos ISRC en el Paso 2.",
    )

    col1, col2 = st.columns(2)
    with col1:
        docx_file = st.file_uploader("📄 Subir Declaración Juramentada (.docx)", type=["docx"])
    with col2:
        plantilla_file = st.file_uploader(
            "📊 Subir Plantilla Oficial ACINPRO FO-A-05 (.xlsx) — opcional si ya está cargada",
            type=["xlsx"],
        )

    if plantilla_file:
        PLANTILLAS_DIR.mkdir(parents=True, exist_ok=True)
        ruta_plantilla_local.write_bytes(plantilla_file.getvalue())
        st.success("✅ Plantilla oficial `FO-A-05_base.xlsx` actualizada en esta sesión.")

    b1, b2 = st.columns(2)
    with b1:
        if st.button("📥 Extraer canciones del Word subido", type="primary", disabled=(docx_file is None), use_container_width=True):
            ENTRADA_DIR.mkdir(parents=True, exist_ok=True)
            ruta_docx_local.write_bytes(docx_file.getvalue())
            datos = mod_parse.extraer_declaracion(ruta_docx_local)
            mod_parse.guardar_extraccion(datos, SALIDA_DIR)
            st.session_state["datos_extraidos"] = datos
            if datos["socio"].get("nombre"):
                st.session_state["cfg"]["nombre_cliente"] = datos["socio"]["nombre"]
            st.toast(f"✅ Extraídas {len(datos['pistas'])} pistas")
            st.rerun()

    with b2:
        _tiene_doc_sesion = ruta_docx_local.exists() or ruta_docx_rec.exists()
        if st.button("📂 Recargar declaracion.docx de la sesión", disabled=(not _tiene_doc_sesion), use_container_width=True):
            _doc_cargar = ruta_docx_rec if ruta_docx_rec.exists() else ruta_docx_local
            datos = mod_parse.extraer_declaracion(_doc_cargar)
            mod_parse.guardar_extraccion(datos, SALIDA_DIR)
            st.session_state["datos_extraidos"] = datos
            if datos["socio"].get("nombre"):
                st.session_state["cfg"]["nombre_cliente"] = datos["socio"]["nombre"]
            st.toast(f"✅ Cargadas {len(datos['pistas'])} pistas desde {_doc_cargar.name}")
            st.rerun()

    if paso1_ok:
        d = st.session_state["datos_extraidos"]
        st.subheader("Datos del socio solicitante (encabezado de Planilla FO-A-05)")
        c1, c2, c3, c4, c5 = st.columns([2.2, 1.3, 1.2, 1.3, 2.0])
        d["socio"]["nombre"] = c1.text_input("Nombre completo", value=d["socio"].get("nombre", ""))
        d["socio"]["cedula"] = c2.text_input("Cédula", value=d["socio"].get("cedula", ""))
        d["socio"]["telefono"] = c3.text_input("Teléfono fijo", value=d["socio"].get("telefono", ""))
        d["socio"]["celular"] = c4.text_input("Celular", value=d["socio"].get("celular", ""))
        d["socio"]["correo"] = c5.text_input("Correo electrónico", value=d["socio"].get("correo", ""))

        st.divider()
        st.subheader("Convertir el Word actual al formato optimizado DJ-ACINPRO-01")
        col_opt1, col_opt2 = st.columns([1.4, 1.0])
        with col_opt1:
            if st.button("✨ Optimizar declaracion.docx (crea respaldo automático)", type="primary", disabled=(not ruta_docx_local.exists())):
                with st.status("⏳ Optimizando declaración Word...", expanded=False) as st_opt:
                    ruta_opt, ruta_bkp = mod_decl.optimizar_declaracion_en_carpeta(
                        ruta_entrada=ruta_docx_local,
                        reemplazar_entrada=True,
                        datos_contacto=d["socio"],
                    )
                    datos_act = mod_parse.extraer_declaracion(ruta_docx_local)
                    datos_act["socio"].update({k: v for k, v in d["socio"].items() if v})
                    mod_parse.guardar_extraccion(datos_act, SALIDA_DIR)
                    st.session_state["datos_extraidos"] = datos_act
                    st.session_state["ruta_decl_opt"] = str(ruta_opt)
                    st_opt.update(label="✅ Declaración optimizada con respaldo.", state="complete")
                st.toast("✅ Declaración optimizada correctamente")
                st.success(f"Optimizado. Respaldo: `{ruta_bkp.name}`")

        with col_opt2:
            if "ruta_decl_opt" in st.session_state and Path(st.session_state["ruta_decl_opt"]).exists():
                ruta_opt_path = Path(st.session_state["ruta_decl_opt"])
                st.download_button(
                    label="⬇️ Descargar Declaración Optimizada (.docx)",
                    data=ruta_opt_path.read_bytes(),
                    file_name=ruta_opt_path.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )

        if d.get("pendientes"):
            st.warning("⚠️ Pendientes detectados:\n- " + "\n- ".join(d["pendientes"]))

        st.dataframe(pd.DataFrame(d["pistas"]), use_container_width=True)
    else:
        st.info("👆 Sube tu archivo `declaracion.docx` arriba (o retoma un `.zip` en la barra lateral) para desbloquear el Paso 2.")

# ==============================================================================
# PESTAÑA 2: BUSCAR ISRC Y METADATOS
# ==============================================================================
elif idx_tab_sel == 2:
    tarjeta_pestana(
        "Paso 2: Búsqueda automática de códigos ISRC, duración y año",
        "Consulta cada canción en la API gratuita de Deezer y usa MusicBrainz como respaldo para llenar el semáforo de calidad QA.",
        "Haber extraído las canciones en el Paso 1 (o haber activado el borrador desde el Paso 0).",
        "Archivo reporte_qa.xlsx con semáforo Verde / Amarillo / Rojo.",
    )

    if not desbloq_p2:
        mostrar_aviso_bloqueo(
            "Todavía no se ha cargado ni extraído una declaración juramentada.",
            "Ve a la Pestaña 0 (desde fotos/PDF) o Pestaña 1 (desde Word) para cargar el expediente.",
        )

    usar_mb = st.checkbox(
        "Usar MusicBrainz API como respaldo cuando falte ISRC en Deezer",
        value=True,
        disabled=(not desbloq_p2),
    )

    if st.button("🔍 Consultar ISRC, duración y año ahora", type="primary", disabled=(not desbloq_p2)):
        t_ini = time.time()
        with st.status("⏳ Consultando Deezer y MusicBrainz... Por favor espera y no cierres ni recargues esta ventana.", expanded=True) as st_meta:
            barra = st.progress(0.0)
            estado_txt = st.empty()

            def actualizar_ui(actual: int, total: int, etiqueta: str):
                trans = time.time() - t_ini
                eta = (trans / max(actual, 1)) * max(total - actual, 0)
                barra.progress(actual / max(total, 1))
                estado_txt.markdown(
                    f"**[{actual}/{total}]** Consultando: `{etiqueta}` | ⏱️ Transcurrido: `{formatear_tiempo(trans)}` | Restante aprox.: `{formatear_tiempo(eta)}`"
                )

            enriquecido = mod_meta.enriquecer_catalogo(
                st.session_state["datos_extraidos"],
                usar_musicbrainz_respaldo=usar_mb,
                callback_progreso=actualizar_ui,
            )
            _, ruta_qa = mod_meta.exportar_reporte_qa(enriquecido, SALIDA_DIR)
            st_meta.update(
                label=f"✅ Consulta ISRC completada en {formatear_tiempo(time.time() - t_ini)}.",
                state="complete",
            )
        st.session_state["df_qa"] = pd.DataFrame(enriquecido["pistas"])
        st.session_state["socio"] = enriquecido["socio"]
        st.toast(f"✅ Reporte QA guardado ({len(enriquecido['pistas'])} pistas)")
        st.rerun()

    if paso2_ok:
        df_resumen = st.session_state["df_qa"]
        if "estado_qa" in df_resumen.columns:
            conteo = df_resumen["estado_qa"].value_counts()
            m1, m2, m3 = st.columns(3)
            m1.metric("🟢 Coincidencia Alta (VERDE)", int(conteo.get("VERDE", 0)))
            m2.metric("🟡 Verificar (AMARILLO)", int(conteo.get("AMARILLO_VERIFICAR", 0)))
            m3.metric("🔴 Revisar Manualmente (ROJO)", int(conteo.get("ROJO_REVISAR", 0)))

# ==============================================================================
# PESTAÑA 3: REVISIÓN QA, PLANILLAS FO-A-05 (14 MÁX.) Y DECLARACIÓN FINAL
# ==============================================================================
elif idx_tab_sel == 3:
    tarjeta_pestana(
        "Paso 3: Revisión QA, generación de Planillas FO-A-05 y Declaración Final",
        "Permite corregir filas amarillas/rojas, divide automáticamente cualquier álbum que supere 14 renglones en Parte 1 / Parte 2 y separa planillas por Participación.",
        "Haber completado el Paso 2 (reporte QA) y tener cargada la plantilla FO-A-05.",
        "Archivo .zip con todas las planillas Excel oficiales y Declaración Juramentada Final con ISRC (.docx).",
    )

    if not desbloq_p3:
        mostrar_aviso_bloqueo(
            "Aún no existe una tabla de metadatos QA para construir las planillas.",
            "Completa el Paso 2 ('Consultar ISRC, duración y año') para habilitar esta sección.",
        )
    else:
        if not plantilla_ok:
            st.warning("⚠️ Falta la plantilla base `FO-A-05_base.xlsx`. Súbela en la Pestaña 1.")

        df_editado = st.data_editor(st.session_state["df_qa"], use_container_width=True, num_rows="dynamic")
        st.session_state["df_qa"] = df_editado

        opt1, opt2 = st.columns(2)
        with opt1:
            excluir = st.multiselect(
                "Álbumes a excluir de las planillas Excel",
                options=sorted(df_editado["album"].dropna().unique().tolist()),
            )
        with opt2:
            separar_multi = st.checkbox(
                "Separar planillas independientes por Participación en el fonograma (ej. CONGAS; CAJA)",
                value=True,
            )
            st.caption("📌 Tope oficial fijo: máximo 14 renglones por planilla.")

        puede_generar_planillas = (plantilla_ok and not df_editado.empty) or modo_experto
        if st.button("🚀 Guardar QA, generar Planillas FO-A-05 y Declaración Final (.docx)", type="primary", disabled=(not puede_generar_planillas)):
            with st.status("⏳ Generando planillas FO-A-05 y Declaración Final... Por favor espera.", expanded=True) as st_pl:
                socio_actual = st.session_state.get("socio", mod_excel.SOCIO_DEFAULTS)
                mod_meta.exportar_reporte_qa(
                    {"socio": socio_actual, "pistas": df_editado.to_dict(orient="records")},
                    SALIDA_DIR,
                )
                rutas = mod_excel.generar_todas_las_planillas(
                    plantilla_path=ruta_plantilla_local,
                    carpeta_salida=SALIDA_DIR / "planillas",
                    socio=socio_actual,
                    df_pistas=df_editado,
                    excluir_albumes=set(excluir),
                    max_renglones=14,
                    separar_participaciones_compuestas=separar_multi,
                )
                buffer_zip = io.BytesIO()
                with zipfile.ZipFile(buffer_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                    for r in rutas:
                        zf.write(r, arcname=r.name)
                st.session_state["zip_planillas"] = buffer_zip.getvalue()

                ruta_decl_final = mod_decl.generar_declaracion_desde_qa(
                    ruta_qa=ruta_qa_local,
                    ruta_json_base=ruta_json_extraido,
                )
                st.session_state["ruta_decl_final"] = str(ruta_decl_final)
                st_pl.update(label=f"✅ Listo: {len(rutas)} planillas FO-A-05 y Declaración Final generadas.", state="complete")

            st.toast(f"✅ {len(rutas)} planillas FO-A-05 generadas")
            with st.expander("Ver listado completo de planillas generadas"):
                for r in rutas:
                    st.write(f"- {r.name}")

        dl1, dl2 = st.columns(2)
        with dl1:
            if "zip_planillas" in st.session_state:
                st.download_button(
                    label="⬇️ Descargar Planillas FO-A-05 (.zip)",
                    data=st.session_state["zip_planillas"],
                    file_name="planillas_acinpro_FO-A-05.zip",
                    mime="application/zip",
                    use_container_width=True,
                )
        with dl2:
            if "ruta_decl_final" in st.session_state and Path(st.session_state["ruta_decl_final"]).exists():
                ruta_df_path = Path(st.session_state["ruta_decl_final"])
                st.download_button(
                    label="⬇️ Descargar Declaración Final con ISRC (.docx)",
                    data=ruta_df_path.read_bytes(),
                    file_name=ruta_df_path.name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )

# ==============================================================================
# PESTAÑA 4: BÚSQUEDA ANTI-COLADAS, APROBACIÓN, PRE-ESCUCHA, MP3 + APIC Y ZIP
# ==============================================================================
elif idx_tab_sel == 4:
    tarjeta_pestana(
        "Paso 4: Búsqueda Anti-Coladas, Mesa de Aprobación con Pre-escucha, MP3 con Portada APIC y ZIP",
        "Busca con doble candado (Artista ≥ 85 % y Título ≥ 85 % para auto-aprobar), permite filtrar/marcar/escuchar audios antes de vaciar el Excel aprobado y convierte a MP3 etiquetado.",
        "Haber completado el Paso 2 (para lotes) y contar con FFmpeg instalado.",
        "Excel limpio de canciones aprobadas, carpetas 'ÁLBUM - PARTICIPACIÓN' con MP3 + portada APIC y archivo .zip.",
    )

    if ffmpeg_ok:
        st.success(f"✅ Motor de audio FFmpeg operativo: `{ffmpeg_ok}`")
    else:
        st.error("❌ Falta FFmpeg. Ejecuta: `pip install imageio-ffmpeg`")

    bloque_visual(
        "🔵 BLOQUE 1 — Búsqueda Multiplataforma Inteligente (Anti-Coladas)",
        "Bloquea ISRC de filas rojas, descarta previews de 30s/videos largos y exige doble candado Artista + Título. Auto-aprueba únicamente coincidencia estricta ≥ 85 %.",
        color_borde="#1D4ED8",
        color_fondo="#EFF6FF",
    )

    if not desbloq_p4:
        mostrar_aviso_bloqueo(
            "La búsqueda por lote necesita la lista de canciones del Paso 2.",
            "Completa el Paso 2 para desbloquear esta sección.",
        )
    else:
        albumes_disp = sorted(st.session_state["df_qa"]["album"].dropna().unique().tolist())
        b1_c1, b1_c2, b1_c3 = st.columns([2.2, 0.9, 1.0])
        sel_albumes = b1_c1.multiselect(
            "Filtrar álbumes a buscar (vacío = todo el catálogo QA)",
            options=albumes_disp,
            key="sel_alb_busq",
        )
        num_hilos = b1_c2.selectbox(
            "Velocidad (hilos)",
            options=[1, 2, 3, 4],
            index=3,
            help="4 consultas en paralelo aceleran la búsqueda hasta 3x-4x.",
        )
        inc_sc = b1_c3.checkbox("Incluir SoundCloud como respaldo", value=True)

        if st.button(
            "🔎 1. Ejecutar Búsqueda Multiplataforma Anti-Coladas",
            type="primary",
            help="Busca en paralelo por ISRC verificado, YouTube Music, YouTube (con y sin álbum) y SoundCloud.",
        ):
            df_base = st.session_state["df_qa"].copy()
            if sel_albumes:
                df_base = df_base[df_base["album"].isin(sel_albumes)]

            t_ini = time.time()
            with st.status(
                "⏳ Buscando canciones en plataformas... Por favor espera y no cierres ni recargues esta ventana.",
                expanded=True,
            ) as status_busq:
                barra_yt = st.progress(0.0)
                txt_yt = st.empty()
                txt_stats = st.empty()

                def _cb_busq(actual: int, total: int, etiqueta: str, stats: dict):
                    trans = time.time() - t_ini
                    eta = (trans / max(actual, 1)) * max(total - actual, 0)
                    barra_yt.progress(actual / max(total, 1))
                    txt_yt.markdown(
                        f"**[{actual}/{total}]** Procesado: `{etiqueta}` | "
                        f"⏱️ Transcurrido: `{formatear_tiempo(trans)}` | Restante aprox.: `{formatear_tiempo(eta)}`"
                    )
                    txt_stats.markdown(
                        f"🟢 Auto-aprobadas: **{stats['aprobadas']}** &nbsp;|&nbsp; "
                        f"🟡 Para pre-escucha/revisar: **{stats['revisar']}** &nbsp;|&nbsp; "
                        f"⚫ No halladas / descartadas: **{stats['no_halladas']}**"
                    )

                df_yt, rep_yt = mod_yt.buscar_links_youtube_lote(
                    df_base,
                    callback_progreso=_cb_busq,
                    max_workers=int(num_hilos),
                    incluir_soundcloud=inc_sc,
                )
                df_yt = asegurar_columnas_yt(df_yt, mod_yt)
                st.session_state["df_yt_links"] = df_yt
                st.session_state["editor_yt_ver"] += 1
                st.session_state["preview_pos"] = 0
                aprob_auto = int(df_yt["aprobar"].sum())
                status_busq.update(
                    label=f"✅ Búsqueda completada en {formatear_tiempo(time.time() - t_ini)} — {aprob_auto} auto-aprobadas de {len(df_yt)} pistas.",
                    state="complete",
                )
            st.toast(f"✅ Búsqueda lista: {aprob_auto}/{len(df_yt)} auto-aprobadas (≥85%)")
            st.rerun()

    bloque_visual(
        "🟠 BLOQUE 2 — Mesa de Aprobación, Pre-escucha de Audio y Exportación de Excel Limpio",
        "Aprueba o quita canciones individualmente o por grupos/filtros, escucha los audios dudosos con el reproductor integrado y exporta el Excel solo con aprobadas antes de descargar MP3.",
        color_borde="#D97706",
        color_fondo="#FFFBEB",
    )

    tiene_links_yt = "df_yt_links" in st.session_state and not st.session_state["df_yt_links"].empty
    if not tiene_links_yt:
        st.info("Ejecuta el **Bloque 1** para cargar canciones en la Mesa de Aprobación.")
    else:
        df_yt_full = asegurar_columnas_yt(st.session_state["df_yt_links"], mod_yt)
        st.session_state["df_yt_links"] = df_yt_full

        tot_rows = len(df_yt_full)
        tot_aprob = int((df_yt_full["aprobar"] & df_yt_full["youtube_url"].astype(str).str.startswith("http")).sum())
        tot_revisar = int(((~df_yt_full["aprobar"]) & df_yt_full["youtube_url"].astype(str).str.startswith("http")).sum())
        tot_sin_url = int((~df_yt_full["youtube_url"].astype(str).str.startswith("http")).sum())

        km1, km2, km3, km4 = st.columns(4)
        km1.metric("📋 Total canciones", tot_rows)
        km2.metric("✅ Aprobadas (listas)", tot_aprob)
        km3.metric("🟡 Con enlace por revisar", tot_revisar)
        km4.metric("⚫ Sin enlace / Descartadas", tot_sin_url)

        st.markdown("**Filtros de revisión (las acciones masivas se aplican sobre lo filtrado):**")
        fl1, fl2, fl3, fl4 = st.columns([1.4, 1.2, 1.1, 1.0])
        albs_yt = sorted(df_yt_full["album"].astype(str).unique().tolist())
        f_album = fl1.multiselect("Álbum", options=albs_yt, key="flt_yt_alb")
        confs_yt = sorted(df_yt_full["confianza_busqueda"].astype(str).unique().tolist())
        f_conf = fl2.multiselect("Confianza", options=confs_yt, key="flt_yt_conf")
        fuentes_yt = sorted(df_yt_full["fuente_audio"].astype(str).unique().tolist())
        f_fuente = fl3.multiselect("Plataforma", options=fuentes_yt, key="flt_yt_fuente")
        f_estado_ap = fl4.selectbox("Estado chequeo", ["Todas", "Solo aprobadas (✅)", "Solo desmarcadas (⬜)"], key="flt_yt_est")

        mask_flt = pd.Series([True] * len(df_yt_full), index=df_yt_full.index)
        if f_album:
            mask_flt &= df_yt_full["album"].astype(str).isin(f_album)
        if f_conf:
            mask_flt &= df_yt_full["confianza_busqueda"].astype(str).isin(f_conf)
        if f_fuente:
            mask_flt &= df_yt_full["fuente_audio"].astype(str).isin(f_fuente)
        if f_estado_ap == "Solo aprobadas (✅)":
            mask_flt &= df_yt_full["aprobar"] == True  # noqa: E712
        elif f_estado_ap == "Solo desmarcadas (⬜)":
            mask_flt &= df_yt_full["aprobar"] == False  # noqa: E712

        indices_filtrados = df_yt_full[mask_flt].index.tolist()
        st.caption(f"Mostrando **{len(indices_filtrados)}** de **{tot_rows}** canciones según filtros actuales.")

        ba1, ba2, ba3, ba4, ba5 = st.columns(5)
        if ba1.button("✅ Aprobar filtradas", use_container_width=True, disabled=(not indices_filtrados)):
            url_ok = df_yt_full.loc[indices_filtrados, "youtube_url"].astype(str).str.startswith("http")
            idx_con_url = [i for i, ok in zip(indices_filtrados, url_ok) if ok]
            st.session_state["df_yt_links"].loc[idx_con_url, "aprobar"] = True
            st.session_state["editor_yt_ver"] += 1
            st.toast(f"✅ Aprobadas {len(idx_con_url)} canciones filtradas con enlace válido")
            st.rerun()

        if ba2.button("❌ Quitar filtradas", use_container_width=True, disabled=(not indices_filtrados)):
            st.session_state["df_yt_links"].loc[indices_filtrados, "aprobar"] = False
            st.session_state["editor_yt_ver"] += 1
            st.toast(f"❌ Desmarcadas {len(indices_filtrados)} canciones filtradas")
            st.rerun()

        if ba3.button("🎯 Solo 🟢 ALTA (≥85%)", use_container_width=True):
            df_tmp = st.session_state["df_yt_links"].copy()
            es_alta = (df_tmp["confianza_busqueda"].astype(str) == "🟢 ALTA") & df_tmp["youtube_url"].astype(str).str.startswith("http")
            df_tmp["aprobar"] = es_alta
            st.session_state["df_yt_links"] = df_tmp
            st.session_state["editor_yt_ver"] += 1
            st.toast(f"🎯 Marcadas únicamente {int(es_alta.sum())} canciones de confianza ALTA")
            st.rerun()

        if ba4.button("🧹 Quitar duplicados/sin URL", use_container_width=True):
            df_tmp = mod_yt.deduplicar_urls_por_album(st.session_state["df_yt_links"])
            sin_url = ~df_tmp["youtube_url"].astype(str).str.startswith("http")
            df_tmp.loc[sin_url, "aprobar"] = False
            st.session_state["df_yt_links"] = df_tmp
            st.session_state["editor_yt_ver"] += 1
            st.toast("🧹 Limpieza de duplicados y filas sin URL aplicada")
            st.rerun()

        if ba5.button("♻️ Re-buscar desmarcadas", use_container_width=True, help="Vuelve a buscar únicamente las filas que siguen sin aprobar."):
            t_ini = time.time()
            with st.status("⏳ Re-buscando canciones desmarcadas... Por favor espera.", expanded=True) as st_reb:
                barra_rb = st.progress(0.0)
                txt_rb = st.empty()

                def _cb_rb(a, t, et, st_d):
                    barra_rb.progress(a / max(t, 1))
                    txt_rb.markdown(f"**[{a}/{t}]** `{et}` | 🟢 {st_d['aprobadas']} | 🟡 {st_d['revisar']} | ⚫ {st_d['no_halladas']}")

                df_reb, _ = mod_yt.buscar_links_youtube_lote(
                    st.session_state["df_yt_links"],
                    callback_progreso=_cb_rb,
                    max_workers=4,
                    solo_pendientes=True,
                )
                st.session_state["df_yt_links"] = asegurar_columnas_yt(df_reb, mod_yt)
                st.session_state["editor_yt_ver"] += 1
                st_reb.update(label=f"✅ Re-búsqueda completada en {formatear_tiempo(time.time() - t_ini)}.", state="complete")
            st.toast("♻️ Re-búsqueda de pendientes finalizada")
            st.rerun()

        cols_tabla = [
            c
            for c in (
                "aprobar",
                "confianza_busqueda",
                "album",
                "num_declarado",
                "artista",
                "titulo_final",
                "score_artista",
                "score_titulo",
                "duracion",
                "youtube_duracion",
                "diferencia_seg",
                "fuente_audio",
                "youtube_titulo",
                "youtube_canal",
                "youtube_url",
                "motivo_descarte",
            )
            if c in df_yt_full.columns
        ]

        df_vista = df_yt_full.loc[indices_filtrados, cols_tabla].copy()
        cols_solo_lectura = [c for c in cols_tabla if c not in ("aprobar", "youtube_url")]

        df_edit_vista = st.data_editor(
            df_vista,
            use_container_width=True,
            disabled=cols_solo_lectura,
            column_config={
                "aprobar": st.column_config.CheckboxColumn("Aprobar", help="Marca para incluir en el Excel final y en la descarga MP3"),
                "confianza_busqueda": st.column_config.TextColumn("Confianza"),
                "score_artista": st.column_config.NumberColumn("Artista %", format="%.0f%%"),
                "score_titulo": st.column_config.NumberColumn("Título %", format="%.0f%%"),
                "youtube_url": st.column_config.LinkColumn("Enlace Audio (editable)"),
            },
            key=f"editor_yt_{st.session_state['editor_yt_ver']}",
        )

        if not df_edit_vista.empty:
            st.session_state["df_yt_links"].loc[df_edit_vista.index, "aprobar"] = df_edit_vista["aprobar"].values
            st.session_state["df_yt_links"].loc[df_edit_vista.index, "youtube_url"] = df_edit_vista["youtube_url"].values
            df_yt_full = st.session_state["df_yt_links"]

        st.markdown("### 🎧 Pre-escucha rápida antes de vaciar al Excel")
        solo_pend_prev = st.checkbox(
            "Navegar solo por canciones pendientes de aprobar (desmarcadas)",
            value=False,
            key="chk_solo_pend_prev",
        )
        if solo_pend_prev:
            lista_prev_idx = [i for i in indices_filtrados if not bool(df_yt_full.at[i, "aprobar"])]
        else:
            lista_prev_idx = list(indices_filtrados)

        if not lista_prev_idx:
            st.success("🎉 No hay canciones pendientes en la vista actual para pre-escuchar.")
        else:
            if st.session_state["preview_pos"] >= len(lista_prev_idx):
                st.session_state["preview_pos"] = 0
            if st.session_state["preview_pos"] < 0:
                st.session_state["preview_pos"] = len(lista_prev_idx) - 1

            nav1, nav2, nav3 = st.columns([0.9, 2.8, 0.9])
            if nav1.button("◀ Anterior", use_container_width=True, key="btn_prev_ant"):
                st.session_state["preview_pos"] = (st.session_state["preview_pos"] - 1) % len(lista_prev_idx)
                st.rerun()

            etiquetas_prev = [
                f"{pos + 1}/{len(lista_prev_idx)} | {'✅' if df_yt_full.at[i, 'aprobar'] else '⬜'} "
                f"{df_yt_full.at[i, 'album']} — {df_yt_full.at[i, 'titulo_final'] or df_yt_full.at[i, 'titulo_declarado']} "
                f"({df_yt_full.at[i, 'confianza_busqueda']})"
                for pos, i in enumerate(lista_prev_idx)
            ]
            pos_sel = nav2.selectbox(
                "Seleccionar canción para escuchar",
                options=list(range(len(lista_prev_idx))),
                index=st.session_state["preview_pos"],
                format_func=lambda k: etiquetas_prev[k],
                label_visibility="collapsed",
            )
            st.session_state["preview_pos"] = pos_sel

            if nav3.button("Siguiente ▶", use_container_width=True, key="btn_prev_sig"):
                st.session_state["preview_pos"] = (st.session_state["preview_pos"] + 1) % len(lista_prev_idx)
                st.rerun()

            idx_actual = lista_prev_idx[st.session_state["preview_pos"]]
            fila_act = df_yt_full.loc[idx_actual]
            url_act = str(fila_act.get("youtube_url") or "").strip()
            tit_decl = str(fila_act.get("titulo_final") or fila_act.get("titulo_declarado") or "")
            est_aprob_txt = "✅ APROBADA" if bool(fila_act.get("aprobar")) else "⬜ PENDIENTE / DESMARCADA"

            pv_left, pv_right = st.columns([1.35, 1.15])
            with pv_left:
                yt_id = mod_yt.extraer_youtube_id(url_act)
                if yt_id:
                    components.iframe(f"https://www.youtube.com/embed/{yt_id}", height=255)
                    st.caption(f"▶️ Reproductor embebido directo | [Abrir enlace externo]({url_act})")
                elif url_act.startswith("http"):
                    st.info(f"Enlace externo detectado ({fila_act.get('fuente_audio', 'Audio')}): `{url_act}`")
                    if st.button("🎧 Cargar audio temporal para escuchar aquí (SoundCloud / Otros)", key=f"btn_load_sc_{idx_actual}"):
                        with st.status("⏳ Extrayendo audio temporal para pre-escucha...", expanded=False) as st_prev:
                            res_prev = mod_yt.obtener_audio_preescucha(url_act, str(fila_act.get("isrc") or ""))
                            st.session_state[f"audio_prev_{idx_actual}"] = res_prev
                            st_prev.update(label=res_prev.get("mensaje", "Listo"), state="complete")
                    res_prev_cache = st.session_state.get(f"audio_prev_{idx_actual}")
                    if res_prev_cache:
                        if res_prev_cache.get("modo") == "audio_archivo":
                            st.audio(Path(res_prev_cache["ruta_archivo"]).read_bytes())
                        elif res_prev_cache.get("modo") == "audio_url":
                            st.audio(res_prev_cache["audio_url"])
                        else:
                            st.warning(res_prev_cache.get("mensaje", "No disponible"))
                else:
                    st.warning("⚫ Esta canción no tiene enlace asignado todavía. Puedes pegar uno manualmente a la derecha.")

            with pv_right:
                st.markdown(
                    f"""
                    <div class="ficha-comparativa">
                        <strong>Estado actual:</strong> {est_aprob_txt} ({fila_act.get('confianza_busqueda', '')})<br>
                        <hr style="margin:0.4rem 0;">
                        <strong>📄 Declarado en expediente:</strong><br>
- <b>Álbum:</b> {fila_act.get('album', '')} ({fila_act.get('instrumento', '')})<br>
- <b>Artista:</b> {fila_act.get('artista', '')}<br>
- <b>Canción:</b> {tit_decl} | <b>Duración QA:</b> {fila_act.get('duracion', 'N/A')}<br>
                        <hr style="margin:0.4rem 0;">
                        <strong>🔎 Encontrado en {fila_act.get('fuente_audio', 'N/A')}:</strong><br>
- <b>Título:</b> {fila_act.get('youtube_titulo', '')}<br>
- <b>Canal:</b> {fila_act.get('youtube_canal', '')}<br>
- <b>Duración:</b> {fila_act.get('youtube_duracion', 'N/A')} (Δ {fila_act.get('diferencia_seg', 'N/A')}s)<br>
- <b>Coincidencia:</b> Artista {fila_act.get('score_artista', 0)}% | Título {fila_act.get('score_titulo', 0)}%
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

                dc1, dc2 = st.columns(2)
                if dc1.button("✅ Aprobar y Siguiente", type="primary", use_container_width=True, disabled=(not url_act.startswith("http")), key=f"btn_ap_{idx_actual}"):
                    st.session_state["df_yt_links"].at[idx_actual, "aprobar"] = True
                    st.session_state["editor_yt_ver"] += 1
                    if st.session_state["preview_pos"] + 1 < len(lista_prev_idx):
                        st.session_state["preview_pos"] += 1
                    st.toast(f"✅ Aprobada: {tit_decl}")
                    st.rerun()

                if dc2.button("❌ Quitar y Siguiente", use_container_width=True, key=f"btn_rej_{idx_actual}"):
                    st.session_state["df_yt_links"].at[idx_actual, "aprobar"] = False
                    st.session_state["editor_yt_ver"] += 1
                    if st.session_state["preview_pos"] + 1 < len(lista_prev_idx):
                        st.session_state["preview_pos"] += 1
                    st.toast(f"❌ Desmarcada: {tit_decl}")
                    st.rerun()

                url_manual_fix = st.text_input(
                    "Pegar enlace manual correcto (YouTube / YT Music / SoundCloud / Spotify / Deezer)",
                    value=url_act,
                    key=f"inp_url_man_{idx_actual}",
                )
                if st.button("💾 Guardar enlace manual y Aprobar", use_container_width=True, disabled=(not url_manual_fix.strip().startswith("http")), key=f"btn_fix_{idx_actual}"):
                    st.session_state["df_yt_links"].at[idx_actual, "youtube_url"] = url_manual_fix.strip()
                    st.session_state["df_yt_links"].at[idx_actual, "fuente_audio"] = "Enlace manual verificado"
                    st.session_state["df_yt_links"].at[idx_actual, "confianza_busqueda"] = "🟢 ALTA"
                    st.session_state["df_yt_links"].at[idx_actual, "aprobar"] = True
                    st.session_state["df_yt_links"].at[idx_actual, "motivo_descarte"] = ""
                    st.session_state["editor_yt_ver"] += 1
                    st.toast("💾 Enlace manual guardado y aprobado")
                    st.rerun()

        st.markdown("---")
        ex1, ex2, ex3 = st.columns([1.6, 1.1, 1.1])
        with ex1:
            if st.button(
                "💾 Guardar / Exportar Excel solo con canciones aprobadas",
                type="primary",
                use_container_width=True,
                help="Crea reporte_youtube_aprobadas.xlsx (limpio) y actualiza reporte_youtube_links.xlsx (auditoría completa).",
            ):
                df_aprob_exp, r_aprob, r_aud = mod_yt.exportar_excel_aprobadas(st.session_state["df_yt_links"])
                st.session_state["excel_aprobadas_listo"] = str(r_aprob)
                st.session_state["excel_auditoria_listo"] = str(r_aud)
                st.toast(f"💾 Excel limpio guardado con {len(df_aprob_exp)} canciones aprobadas")
                st.success(
                    f"✅ Exportados:\n- **Solo aprobadas ({len(df_aprob_exp)} pistas):** `{r_aprob.name}`\n"
                    f"- **Auditoría completa ({len(st.session_state['df_yt_links'])} pistas):** `{r_aud.name}`"
                )
        with ex2:
            if ruta_yt_aprob_local.exists():
                st.download_button(
                    label="⬇️ Excel Solo Aprobadas (.xlsx)",
                    data=ruta_yt_aprob_local.read_bytes(),
                    file_name=ruta_yt_aprob_local.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        with ex3:
            if ruta_yt_local.exists():
                st.download_button(
                    label="⬇️ Reporte Auditoría Completo (.xlsx)",
                    data=ruta_yt_local.read_bytes(),
                    file_name=ruta_yt_local.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

    bloque_visual(
        "🟢 BLOQUE 3 — Conversión por Lote a MP3 + Etiquetas ID3 + Carátula APIC (Solo Aprobadas)",
        "Descarga y etiqueta únicamente las canciones marcadas con ✅ Aprobar en el Bloque 2, guardándolas en carpetas 'ÁLBUM - PARTICIPACIÓN'.",
        color_borde="#059669",
        color_fondo="#ECFDF5",
    )

    if tiene_links_yt:
        df_aprob_actual = st.session_state["df_yt_links"]
        cant_aprob = int((df_aprob_actual["aprobar"] & df_aprob_actual["youtube_url"].astype(str).str.startswith("http")).sum())
        c_mp1, c_mp2 = st.columns([1.2, 2.0])
        calidad = c_mp1.selectbox("Calidad MP3 (kbps)", ["192", "320", "128"], index=0, key="cal_lote_mp3")
        c_mp2.info(f"Listas para descargar y etiquetar: **{cant_aprob} canción(es) aprobadas** (las desmarcadas se omiten automáticamente).")

        if st.button(
            f"🎧 Convertir {cant_aprob} canción(es) aprobadas a MP3 + ID3 + Portada APIC",
            type="primary",
            disabled=(cant_aprob == 0 or not ffmpeg_ok),
        ):
            t_ini = time.time()
            with st.status(
                f"⏳ Convirtiendo {cant_aprob} canciones a MP3 e incrustando carátula APIC... Por favor espera y no cierres esta ventana.",
                expanded=True,
            ) as st_conv:
                barra_conv = st.progress(0.0)
                txt_conv = st.empty()

                def _cb_conv(i, t, msg):
                    trans = time.time() - t_ini
                    eta = (trans / max(i, 1)) * max(t - i, 0)
                    barra_conv.progress(i / max(t, 1))
                    txt_conv.markdown(
                        f"**[{i}/{t}]** Descargando y etiquetando: `{msg}` | ⏱️ Transcurrido: `{formatear_tiempo(trans)}` | Restante aprox.: `{formatear_tiempo(eta)}`"
                    )

                df_conv, rep_conv = mod_yt.convertir_lote_youtube_a_mp3(
                    st.session_state["df_yt_links"],
                    carpeta_salida=AUDIOS_SALIDA_DIR,
                    calidad_kbps=calidad,
                    callback_progreso=_cb_conv,
                    solo_aprobadas=True,
                )
                st.session_state.pop("zip_mp3_bytes", None)
                st_conv.update(
                    label=f"✅ Conversión completada en {formatear_tiempo(time.time() - t_ini)} ({len(df_conv)} procesadas).",
                    state="complete",
                )
            st.toast(f"✅ Conversión MP3 finalizada ({len(df_conv)} pistas)")
            st.success(f"Reporte de descarga guardado en `{rep_conv.name}`.")
            st.dataframe(df_conv, use_container_width=True)
    else:
        st.caption("Se habilitará cuando existan canciones aprobadas en el Bloque 2.")

    bloque_visual(
        "🟣 BLOQUE 4 — Conversión Individual (1 enlace directo)",
        "Pega un enlace puntual de YouTube, YouTube Music, SoundCloud, Spotify o Deezer para convertirlo a MP3 etiquetado con portada APIC.",
        color_borde="#7C3AED",
        color_fondo="#F5F3FF",
    )

    u1, u2 = st.columns([2.2, 1.0])
    url_ind = u1.text_input("URL de canción o video", placeholder="https://open.spotify.com/track/... o https://www.youtube.com/watch?v=...")
    cal_ind = u2.selectbox("Bitrate (kbps)", ["192", "320", "128"], index=0, key="cal_ind")
    f1, f2, f3, f4, f5 = st.columns([0.6, 1.8, 1.8, 1.3, 1.0])
    num_ind = f1.text_input("N.º", value="2")
    art_ind = f2.text_input("Intérpretes", value="FARID ORTIZ, JADER DURAN")
    tit_ind = f3.text_input("Canción", value="ESTE AMOR ME MOTIVA")
    alb_ind = f4.text_input("Álbum", value="BAILA EN LA CALLE")
    ins_ind = f5.text_input("Participación", value="CONGAS")

    _, _, vista_previa = mod_mp3.construir_etiqueta_cancion(num_ind, art_ind, tit_ind)
    st.caption(f"🏷️ Vista previa del nombre final: **`{vista_previa}.mp3`**")

    if st.button(
        "🎧 Convertir enlace individual a MP3 + Portada APIC",
        disabled=(not url_ind.strip().startswith("http") or not ffmpeg_ok),
    ):
        with st.status("⏳ Descargando audio, convirtiendo a MP3 e incrustando portada APIC...", expanded=True) as st_ind:
            res_ind = mod_yt.descargar_y_etiquetar_mp3(
                youtube_url=url_ind.strip(),
                pista={
                    "num_declarado": num_ind,
                    "artista": art_ind,
                    "titulo_final": tit_ind,
                    "album": alb_ind,
                    "instrumento": ins_ind,
                },
                carpeta_salida=AUDIOS_SALIDA_DIR,
                calidad_kbps=cal_ind,
            )
            st.session_state.pop("zip_mp3_bytes", None)
            st_ind.update(label="✅ MP3 individual generado correctamente.", state="complete")
        st.toast(f"✅ MP3 listo: {vista_previa}.mp3")
        st.success(f"✅ Archivo creado: `{Path(res_ind['archivo_mp3']).name}` ({res_ind['duracion_mp3']} | Portada APIC: {res_ind.get('caratula_apic', 'SI')})")

    bloque_visual(
        "🩵 BLOQUE 5 — Etiquetar e Incrustar Portada en MP3 Existentes",
        "Sube archivos MP3 (o un .zip con carpetas por álbum) para emparejarlos contra el reporte QA, renombrarlos e incrustarles carátula APIC.",
        color_borde="#0891B2",
        color_fondo="#ECFEFF",
    )

    mp3_subidos = st.file_uploader(
        "Subir archivos MP3 o un .zip con carpetas por álbum (opcional)",
        type=["mp3", "zip"],
        accept_multiple_files=True,
        key="uploader_mp3_locales",
    )
    if mp3_subidos:
        AUDIOS_ORIGEN_DIR.mkdir(parents=True, exist_ok=True)
        for mf in mp3_subidos:
            if mf.name.lower().endswith(".zip"):
                with zipfile.ZipFile(io.BytesIO(mf.getvalue()), "r") as zf:
                    for m_info in zf.infolist():
                        if not m_info.is_dir() and m_info.filename.lower().endswith(".mp3"):
                            partes = [p for p in Path(m_info.filename).parts if p not in ("", ".", "..", "__MACOSX")]
                            if partes:
                                dest_mp3 = AUDIOS_ORIGEN_DIR.joinpath(*partes)
                                dest_mp3.parent.mkdir(parents=True, exist_ok=True)
                                dest_mp3.write_bytes(zf.read(m_info))
            else:
                (AUDIOS_ORIGEN_DIR / mf.name).write_bytes(mf.getvalue())
        st.success("✅ Archivos MP3 guardados en `audios_origen/` de la sesión.")

    tolerancia = st.number_input("Tolerancia máxima de duración (segundos)", min_value=1, max_value=30, value=5)
    if st.button(
        "🏷️ Etiquetar, renombrar e incrustar portada en MP3",
        disabled=(not ruta_qa_local.exists()),
    ):
        with st.status("⏳ Procesando y etiquetando archivos MP3... Por favor espera.", expanded=True) as st_loc:
            AUDIOS_ORIGEN_DIR.mkdir(parents=True, exist_ok=True)
            df_aud, ruta_rep = mod_mp3.procesar_audios_mp3(
                carpeta_origen=AUDIOS_ORIGEN_DIR,
                carpeta_salida=AUDIOS_SALIDA_DIR,
                ruta_qa=ruta_qa_local,
                tolerancia_seg=int(tolerancia),
            )
            st.session_state.pop("zip_mp3_bytes", None)
            st_loc.update(label=f"✅ Auditoría de MP3 terminada ({len(df_aud)} filas).", state="complete")
        st.toast("✅ Etiquetado de MP3 finalizado")
        st.success(f"Informe generado: `{ruta_rep.name}`.")
        st.dataframe(df_aud, use_container_width=True)

    bloque_visual(
        "⚫ BLOQUE 6 — Empaquetar y Descargar MP3 en .zip (por Álbum y Participación)",
        "Reúne las carpetas 'ÁLBUM - PARTICIPACIÓN' generadas en un único archivo .zip listo para descargar en tu Mac o PC.",
        color_borde="#334155",
        color_fondo="#F1F5F9",
    )

    mp3_actuales = sorted(AUDIOS_SALIDA_DIR.rglob("*.mp3")) if AUDIOS_SALIDA_DIR.exists() else []
    carpetas_disp = sorted(
        {
            p.relative_to(AUDIOS_SALIDA_DIR).parts[0]
            for p in mp3_actuales
            if len(p.relative_to(AUDIOS_SALIDA_DIR).parts) > 1
        }
    )

    if mp3_actuales:
        st.info(
            f"📦 Disponibles **{len(mp3_actuales)} archivos MP3** en **{len(carpetas_disp)} carpeta(s)**."
        )
        carpetas_sel = st.multiselect(
            "Seleccionar carpetas 'Álbum - Participación' (vacío = incluir todas)",
            options=carpetas_disp,
            key="zip_carpetas_mp3",
        )
        z1, z2 = st.columns([1.2, 1.4])
        with z1:
            if st.button("🗜️ Preparar archivo .zip de MP3", type="primary", use_container_width=True):
                with st.status("⏳ Empaquetando carpetas de MP3 en archivo .zip... Por favor espera.", expanded=False) as st_zip:
                    zip_bytes, total_emp = empaquetar_mp3_zip(
                        carpeta_raiz=AUDIOS_SALIDA_DIR,
                        carpetas_filtradas=carpetas_sel or None,
                    )
                    nombre_zip = (
                        f"MP3_{carpetas_sel[0].replace(' ', '_')}.zip"
                        if len(carpetas_sel) == 1
                        else "MP3_ACINPRO_por_album_y_participacion.zip"
                    )
                    st.session_state["zip_mp3_bytes"] = zip_bytes
                    st.session_state["zip_mp3_name"] = nombre_zip
                    st.session_state["zip_mp3_count"] = total_emp
                    st_zip.update(label=f"✅ ZIP listo: {total_emp} MP3 ({len(zip_bytes)/(1024*1024):.1f} MB).", state="complete")
                st.toast(f"📦 ZIP listo ({total_emp} MP3)")
        with z2:
            if st.session_state.get("zip_mp3_bytes"):
                st.download_button(
                    label=f"⬇️ Descargar {st.session_state['zip_mp3_name']} ({st.session_state['zip_mp3_count']} MP3)",
                    data=st.session_state["zip_mp3_bytes"],
                    file_name=st.session_state["zip_mp3_name"],
                    mime="application/zip",
                    use_container_width=True,
                )
    else:
        st.button("🗜️ Preparar archivo .zip de MP3", disabled=True)
        st.caption("Se habilitará automáticamente cuando existan MP3 convertidos o etiquetados.")

# ==============================================================================
# PESTAÑA 5: AUDITORÍA INDEPENDIENTE DE PLANILLA FO-A-05
# ==============================================================================
elif idx_tab_sel == 5:
    tarjeta_pestana(
        "Herramienta independiente: Auditoría de códigos ISRC en una Planilla FO-A-05 ya diligenciada",
        "Cruza cada código ISRC de un Excel existente contra Deezer y MusicBrainz para detectar códigos invertidos, duplicados o diferencias de duración.",
        "Ninguno (funciona de forma independiente).",
        "Diagnóstico inmediato en pantalla y reporte Excel coloreado.",
    )

    planilla_auditar = st.file_uploader("Subir Planilla FO-A-05 diligenciada (.xlsx)", type=["xlsx"], key="auditar_xlsx")

    if st.button("🔎 Validar códigos ISRC ahora", type="primary", disabled=(planilla_auditar is None)):
        SALIDA_DIR.mkdir(parents=True, exist_ok=True)
        temp_xlsx = SALIDA_DIR / f"_temp_{planilla_auditar.name}"
        temp_xlsx.write_bytes(planilla_auditar.getvalue())
        with st.status("⏳ Auditando códigos ISRC contra Deezer y MusicBrainz...", expanded=False) as st_aud:
            df_val, ruta_rep_val = mod_meta.validar_planilla_fo_a_05(temp_xlsx)
            st_aud.update(label="✅ Auditoría ISRC finalizada.", state="complete")
        temp_xlsx.unlink(missing_ok=True)
        st.session_state["df_val_isrc"] = df_val
        st.session_state["ruta_rep_val"] = str(ruta_rep_val)
        st.toast("✅ Auditoría ISRC completada")

    if "df_val_isrc" in st.session_state:
        df_v = st.session_state["df_val_isrc"]
        alertas = df_v[df_v["estado_validacion"] != "OK_COINCIDE"]
        if alertas.empty:
            st.success("✅ Todos los códigos ISRC coinciden correctamente con las canciones declaradas.")
        else:
            st.error(f"🚨 Se detectaron {len(alertas)} alerta(s) para corregir antes de radicar:")
            for _, row in alertas.iterrows():
                st.warning(f"Fila {row['fila_excel']} ({row['titulo_planilla']}): {row['observacion']}")
        st.dataframe(df_v, use_container_width=True)

        if "ruta_rep_val" in st.session_state and Path(st.session_state["ruta_rep_val"]).exists():
            rep_path = Path(st.session_state["ruta_rep_val"])
            st.download_button(
                label="⬇️ Descargar Reporte de Auditoría ISRC (.xlsx)",
                data=rep_path.read_bytes(),
                file_name=rep_path.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ==============================================================================
# PESTAÑA 6: GUÍA VISUAL, REGLAS ANTI-COLADAS Y CENTRO DE AYUDA
# ==============================================================================
elif idx_tab_sel == 6:
    tarjeta_pestana(
        "Guía Visual de Uso, Reglas Anti-Coladas y Centro de Ayuda",
        "Manual interactivo completo para operar el aplicativo de principio a fin, resolver dudas frecuentes y verificar el estado técnico del entorno.",
        "Ninguno (siempre disponible).",
        "Operación sin errores en Windows y macOS, diagnóstico del entorno y limpieza de caché.",
    )

    st.subheader("🗺️ 1. Mapa del flujo de trabajo (Paso 0 opcional + 4 pasos)")
    g0, g1, g2, g3, g4 = st.columns(5)
    with g0:
        st.markdown(
            '<div class="guide-card"><h4>0️⃣ Fotos / PDF</h4>'
            '<p>Si no tienes Word, sube fotos de carátulas, PDFs o un <b>.zip</b> (1 subcarpeta = 1 álbum). '
            'Lee carátulas y certificaciones para crear el borrador <b>declaracion.docx</b>.</p></div>',
            unsafe_allow_html=True,
        )
    with g1:
        st.markdown(
            '<div class="guide-card"><h4>1️⃣ Expediente Word</h4>'
            '<p>Sube <b>declaracion.docx</b> y verifica la plantilla oficial <b>FO-A-05</b>. '
            'Usa <b>Optimizar</b> para pasar a tablas limpias (DJ-ACINPRO-01) con respaldo automático.</p></div>',
            unsafe_allow_html=True,
        )
    with g2:
        st.markdown(
            '<div class="guide-card"><h4>2️⃣ Metadatos e ISRC</h4>'
            '<p>Consulta Deezer y MusicBrainz para traer ISRC, año y duración. '
            'Genera el semáforo 🟢 Verde, 🟡 Amarillo y 🔴 Rojo en <b>reporte_qa.xlsx</b>.</p></div>',
            unsafe_allow_html=True,
        )
    with g3:
        st.markdown(
            '<div class="guide-card"><h4>3️⃣ Planillas FO-A-05</h4>'
            '<p>Corrige filas amarillas o rojas y genera en un clic los Excel oficiales '
            '(tope estricto de 14 filas, divididos en Parte 1/2 y por instrumento) + Declaración Final.</p></div>',
            unsafe_allow_html=True,
        )
    with g4:
        st.markdown(
            '<div class="guide-card"><h4>4️⃣ Audios MP3 + ZIP</h4>'
            '<p>Busca con filtro anti-coladas, aprueba y pre-escucha antes de exportar el Excel limpio, '
            'descarga MP3 con portada <b>APIC</b> y empaca el <b>.zip</b> final.</p></div>',
            unsafe_allow_html=True,
        )

    st.divider()
    st.subheader("🎨 2. Guía de colores de la Pestaña 4 y filtro Anti-Coladas")
    col_b1, col_b2 = st.columns(2)
    with col_b1:
        st.markdown(
            """
            **Qué hace cada bloque por color en la Pestaña 4:**
- 🔵 **Azul (Bloque 1):** búsqueda multiplataforma en paralelo (ISRC verificado → YouTube Music → YouTube → SoundCloud).
- 🟠 **Ámbar (Bloque 2):** mesa de aprobación con filtros, botones masivos, **pre-escucha integrada** (`◀ Anterior / Siguiente ▶`) y exportación separada del Excel limpio (`reporte_youtube_aprobadas.xlsx`).
- 🟢 **Verde (Bloque 3):** descarga y etiquetado MP3 + portada APIC **únicamente de las canciones con `✅ Aprobar`**.
- 🟣 **Violeta (Bloque 4):** conversión rápida de **1 enlace puntual** (YouTube, YT Music, SoundCloud, Spotify o Deezer).
- 🩵 **Cian (Bloque 5):** etiquetado y portada para MP3 existentes subidos o en `audios_origen/`.
- ⚫ **Pizarra (Bloque 6):** empaquetado final en `.zip` por carpetas `ÁLBUM - PARTICIPACIÓN`.
            """
        )
    with col_b2:
        st.markdown(
            """
            **Cómo evita canciones coladas el motor v3.0:**
- **Doble candado obligatorio:** exige coincidencia separada de **Artista (`≥ 65 %`)** y **Título (`≥ 70 %`)**; rechaza coincidencias de un solo apellido (ej. *Irma Serrano* por *Jairo Serrano*).
- **Auto-aprobación estricta (`🟢 ALTA`):** solo marca `✅` automáticamente cuando hay ISRC verificado o **Artista `≥ 85 %` y Título `≥ 85 %`**. Las `🟡 MEDIA` arrancan desmarcadas para que las escuches primero.
- **Protección de filas rojas:** ignora ISRC heredados de filas `ROJO_REVISAR` para no traer artistas equivocados.
- **Filtro de duración:** descarta previews de `0:30` de SoundCloud, *Shorts* (`< 1:30`) y mezclas largas (`> 9:30`), salvo mosaicos/DVD.
- **Sin duplicados por álbum:** impide asignar el mismo video a dos canciones distintas del mismo disco.
            """
        )

    st.divider()
    st.subheader("🚦 3. Leyenda de íconos y semáforos")
    l1, l2, l3 = st.columns(3)
    with l1:
        st.markdown(
            """
            **Candados de flujo**
- 🔒 **Bloqueado:** falta completar el paso anterior.
- 🔓 **Listo:** prerrequisito cumplido.
- ✅ **Completado:** archivo generado en sesión.
            """
        )
    with l2:
        st.markdown(
            """
            **Semáforo QA (Paso 2)**
- 🟢 **VERDE:** ISRC y duración confirmados.
- 🟡 **AMARILLO:** revisar año o versión.
- 🔴 **ROJO:** no hallado en API; completar manual.
            """
        )
    with l3:
        st.markdown(
            """
            **Confianza de audio (Paso 4)**
- 🟢 **ALTA:** auto-aprobada (`≥ 85 %` o ISRC válido).
- 🟡 **MEDIA:** pre-escuchar antes de marcar `✅`.
- ⚫ **NO ENCONTRADO:** pegar enlace manual o re-buscar.
            """
        )

    st.divider()
    st.subheader("🩺 4. Diagnóstico técnico del entorno y mantenimiento")
    preview_cache_dir = SALIDA_DIR / "preview_cache"
    archivos_prev = list(preview_cache_dir.glob("*")) if preview_cache_dir.exists() else []
    tam_prev_mb = sum(p.stat().st_size for p in archivos_prev if p.is_file()) / (1024 * 1024)

    diag_data = [
        {"Elemento": "Sistema / Servidor", "Estado": f"💻 {platform.system()} — {maquina_visible}", "Detalle": f"Host: {host_auto} | Usuario: {user_auto}"},
        {"Elemento": "Espacio de sesión", "Estado": "🔒 Aislado", "Detalle": str(BASE_DIR)},
        {"Elemento": "Cliente activo", "Estado": f"👤 {cliente_visible}", "Detalle": "Configurable en la barra lateral izquierda"},
        {"Elemento": "OCR Fotos (RapidOCR)", "Estado": "✅ Operativo" if motores_ocr["rapidocr"] else "❌ No instalado", "Detalle": "rapidocr-onnxruntime"},
        {"Elemento": "PDF Digital / Escaneado", "Estado": "✅ Operativo" if (motores_ocr["pypdf"] and motores_ocr["pypdfium2"]) else "⚠️ Parcial", "Detalle": "pypdf + pypdfium2"},
        {"Elemento": "Declaración Word", "Estado": "✅ Lista" if (ruta_docx_local.exists() or ruta_docx_rec.exists()) else "⏳ Pendiente", "Detalle": ruta_docx_rec.name if ruta_docx_rec.exists() else ruta_docx_local.name},
        {"Elemento": "Plantilla FO-A-05", "Estado": "✅ Lista" if plantilla_ok else "⏳ Pendiente", "Detalle": ruta_plantilla_local.name},
        {"Elemento": "Reporte QA (ISRC)", "Estado": "✅ Generado" if (ruta_qa_local.exists() or ruta_qa_rec.exists()) else "⏳ Pendiente", "Detalle": ruta_qa_rec.name if ruta_qa_rec.exists() else ruta_qa_local.name},
        {"Elemento": "Excel Aprobadas (Paso 4)", "Estado": "✅ Generado" if ruta_yt_aprob_local.exists() else "⏳ Pendiente", "Detalle": ruta_yt_aprob_local.name},
        {"Elemento": "Planillas generadas", "Estado": f"📊 {len(planillas_generadas)} archivo(s)", "Detalle": "salida/planillas/"},
        {"Elemento": "Audios MP3 etiquetados", "Estado": f"🎵 {len(mp3_existentes)} archivo(s)", "Detalle": "salida/audios_etiquetados/"},
        {"Elemento": "Caché de pre-escucha", "Estado": f"🎧 {len(archivos_prev)} archivo(s) ({tam_prev_mb:.1f} MB)", "Detalle": "salida/preview_cache/"},
        {"Elemento": "Motor FFmpeg (MP3)", "Estado": "✅ Operativo" if ffmpeg_ok else "❌ No detectado", "Detalle": ffmpeg_ok or "ffmpeg / imageio-ffmpeg"},
    ]
    st.dataframe(pd.DataFrame(diag_data), use_container_width=True, hide_index=True)

    m_col1, m_col2, m_col3 = st.columns(3)
    with m_col1:
        if st.button("🧹 Limpiar caché de pre-escucha", use_container_width=True, disabled=(len(archivos_prev) == 0)):
            shutil.rmtree(preview_cache_dir, ignore_errors=True)
            st.toast("🧹 Caché temporal de pre-escucha eliminada")
            st.rerun()
    with m_col2:
        if st.button("📂 Verificar carpetas de sesión", use_container_width=True):
            for sub in (SOPORTES_DIR, ENTRADA_DIR, PLANTILLAS_DIR, SALIDA_DIR, AUDIOS_ORIGEN_DIR):
                sub.mkdir(parents=True, exist_ok=True)
            st.toast("✅ Carpetas verificadas")
            st.success("Estructura verificada correctamente.")
    with m_col3:
        guia_txt = (
            "GUIA RAPIDA - AUTOMATIZADOR ACINPRO\n"
            "=====================================\n"
            "Paso 0 (Opcional): Fotos/PDF o ZIP -> borrador declaracion.docx\n"
            "Paso 1: Cargar declaracion.docx y plantilla FO-A-05_base.xlsx\n"
            "Paso 2: Consultar ISRC, duracion y anio (Deezer + MusicBrainz)\n"
            "Paso 3: Revisar QA y generar Planillas FO-A-05 (max. 14 filas) + Declaracion Final\n"
            "Paso 4: Buscar anti-coladas -> Pre-escuchar y aprobar -> Exportar Excel aprobadas -> Descargar MP3 + APIC -> ZIP\n"
            "Paso 5: Auditoria independiente de ISRC sobre cualquier planilla FO-A-05 existente.\n"
        )
        st.download_button(
            "⬇️ Descargar Guía Rápida (.txt)",
            data=guia_txt.encode("utf-8"),
            file_name="GUIA_RAPIDA_ACINPRO.txt",
            mime="text/plain",
            use_container_width=True,
        )