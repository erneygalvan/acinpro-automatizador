@'
from pathlib import Path

p = Path("src/app_streamlit.py")
txt = p.read_text(encoding="utf-8")

if "beforeunload" not in txt:
    js = (
        '\nst.components.v1.html("""<script>'
        '(function(){const w=window.parent||window;'
        'w.addEventListener("beforeunload",function(e){'
        'const m="Antes de cerrar o salir, genera y descarga tu archivo .zip portable para no perder el avance.";'
        'e.preventDefault();e.returnValue=m;return m;});})();'
        '</script>""", height=0)\n'
    )
    txt = js + txt

if "btn_solicitar_cierre" not in txt:
    cierre = (
        '\n    if st.session_state.get("_estado_recuperacion_activa"):\n'
        '        _etq = st.session_state.get("_etiqueta_sesion_recuperada", "Expediente (Recuperado)")\n'
        '        st.info(f"\\U0001f5c2\\ufe0f Sesion en recuperacion temporal: **{_etq}**. Archivo temporal; exporta un nuevo .zip al terminar.")\n'
        '    st.markdown("---")\n'
        '    if not st.session_state.get("_confirmar_cierre_sesion", False):\n'
        '        if st.button("\\U0001f6aa Cerrar / Salir de la sesion", use_container_width=True, key="btn_solicitar_cierre"):\n'
        '            st.session_state["_confirmar_cierre_sesion"] = True\n'
        '            st.rerun()\n'
        '    else:\n'
        '        st.warning("\\u26a0\\ufe0f Vas a cerrar o salir. Crea y descarga tu .zip portable antes de salir para retomarlo en Windows o Mac High Sierra.")\n'
        '        _zb, _zn, _ = empaquetar_expediente_completo(BASE_DIR, _nombre_cli_exp)\n'
        '        st.download_button("\\U0001f4e6 Descargar .zip portable antes de salir", data=_zb, file_name=_zn, mime="application/zip", use_container_width=True, key="dl_zip_antes_de_cerrar")\n'
        '        if st.button("\\u2705 Confirmar salida", use_container_width=True, key="btn_confirmar_salir"):\n'
        '            for _k in list(st.session_state.keys()):\n'
        '                if _k.startswith("auth_") or _k == "_confirmar_cierre_sesion":\n'
        '                    st.session_state[_k] = False\n'
        '            st.rerun()\n'
        '        if st.button("\\u21a9\\ufe0f Cancelar", use_container_width=True, key="btn_cancelar_cierre"):\n'
        '            st.session_state["_confirmar_cierre_sesion"] = False\n'
        '            st.rerun()\n'
    )
    marc = "# --- PANEL GESTION DE EXPEDIENTE COMPLETO (.ZIP Y GOOGLE DRIVE) ---"
    if marc in txt:
        txt = txt.replace(marc, cierre + "\n    " + marc, 1)
    else:
        txt += "\nwith st.sidebar:\n" + cierre

txt = txt.replace(
    "_res_rest = restaurar_expediente_desde_zip(_up_exp.getvalue(), BASE_DIR)",
    '_res_rest = restaurar_expediente_desde_zip(_up_exp.getvalue(), BASE_DIR, True)\n'
    '                    st.session_state["_estado_recuperacion_activa"] = True\n'
    '                    st.session_state["_etiqueta_sesion_recuperada"] = _res_rest.get("etiqueta_sesion", "Expediente (Recuperado)")',
)

p.write_text(txt, encoding="utf-8")
print("OK app_streamlit.py")
'@ > src\_p2.py
python src\_p2.py
Remove-Item src\_p2.py -Force