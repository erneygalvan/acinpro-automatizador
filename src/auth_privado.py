import hmac
import os
from pathlib import Path
import shutil
import uuid

import streamlit as st


def _obtener_clave_maestra() -> str:
    """Lee la contraseña desde Streamlit Secrets o variable de entorno APP_PASSWORD."""
    try:
        if "APP_PASSWORD" in st.secrets:
            return str(st.secrets["APP_PASSWORD"]).strip()
    except Exception:
        pass
    env_pass = os.environ.get("APP_PASSWORD", "").strip()
    return env_pass or "ACINPRO2026"


def verificar_acceso_privado() -> bool:
    """Muestra pantalla de inicio de sesión antes de cargar el aplicativo."""
    if st.session_state.get("autenticado_acinpro", False):
        return True

    st.markdown(
        """
        <div style="max-width:460px; margin:3.5rem auto 1rem auto; padding:1.8rem;
                    border-radius:14px; background:#F8FAFC; border:1px solid #CBD5E1;
                    border-top:6px solid #1B365D; box-shadow:0 8px 24px rgba(15,23,42,0.08);">
            <h2 style="margin:0 0 0.4rem 0; color:#1B365D; font-size:1.4rem;">
                🔐 Acceso Privado — Automatizador ACINPRO
            </h2>
            <p style="margin:0; color:#475569; font-size:0.9rem;">
                Ingresa la clave de acceso autorizada para iniciar tu sesión de trabajo.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, col_centro, _ = st.columns([1, 1.4, 1])
    with col_centro:
        with st.form("form_login_acinpro", clear_on_submit=False):
            clave_ingresada = st.text_input("Contraseña de acceso", type="password", placeholder="••••••••••")
            entrar = st.form_submit_button("🔓 Ingresar al sistema", type="primary", use_container_width=True)

        if entrar:
            clave_real = _obtener_clave_maestra()
            if hmac.compare_digest(clave_ingresada.strip(), clave_real):
                st.session_state["autenticado_acinpro"] = True
                st.rerun()
            else:
                st.error("❌ Contraseña incorrecta. Verifica con el administrador.")

    return False


def preparar_espacio_sesion(raiz_proyecto: Path) -> Path:
    """
    En modo Web multiusuario crea una carpeta aislada por sesión (workspaces/<id>/)
    y copia automáticamente la plantilla oficial FO-A-05_base.xlsx, evitando que
    dos usuarios mezclen archivos si entran al mismo tiempo.
    """
    if "work_dir_sesion" not in st.session_state:
        sid = uuid.uuid4().hex[:10]
        work_dir = raiz_proyecto / "workspaces" / f"sesion_{sid}"
        for sub in ("entrada", "entrada_soportes", "plantillas", "salida", "audios_origen"):
            (work_dir / sub).mkdir(parents=True, exist_ok=True)

        pl_origen = raiz_proyecto / "plantillas" / "FO-A-05_base.xlsx"
        pl_dest = work_dir / "plantillas" / "FO-A-05_base.xlsx"
        if pl_origen.exists() and not pl_dest.exists():
            shutil.copy2(pl_origen, pl_dest)

        st.session_state["work_dir_sesion"] = str(work_dir)

    work_path = Path(st.session_state["work_dir_sesion"])
    os.environ["ACINPRO_WORK_DIR"] = str(work_path)
    return work_path