import os
import platform
import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path


def _buscar_puerto_libre(puerto_inicial: int = 8501, intentos: int = 20) -> int:
    for puerto in range(puerto_inicial, puerto_inicial + intentos):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", puerto)) != 0:
                return puerto
    return puerto_inicial


def _abrir_navegador_cuando_liste(url: str, puerto: int) -> None:
    for _ in range(60):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", puerto)) == 0:
                webbrowser.open(url)
                return
        time.sleep(0.5)
    webbrowser.open(url)


def main() -> None:
    if getattr(sys, "frozen", False):
        bundle_dir = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent))
        src_dir = bundle_dir / "src" if (bundle_dir / "src").exists() else bundle_dir
        exe_path = Path(sys.executable).resolve()
        if platform.system() == "Darwin" and ".app" in exe_path.parts:
            work_dir = Path.home() / "Documents" / "ACINPRO_Automatizador"
        else:
            work_dir = exe_path.parent
    else:
        work_dir = Path(__file__).resolve().parent
        src_dir = work_dir / "src"

    os.environ["ACINPRO_WORK_DIR"] = str(work_dir)
    os.environ["ACINPRO_SRC_DIR"] = str(src_dir)

    for sub in ("entrada", "entrada_soportes", "plantillas", "salida", "audios_origen"):
        (work_dir / sub).mkdir(parents=True, exist_ok=True)

    pl_dest = work_dir / "plantillas" / "FO-A-05_base.xlsx"
    if not pl_dest.exists():
        for cand in (
            Path(getattr(sys, "_MEIPASS", work_dir)) / "plantillas" / "FO-A-05_base.xlsx",
            src_dir.parent / "plantillas" / "FO-A-05_base.xlsx",
        ):
            if cand.exists():
                pl_dest.write_bytes(cand.read_bytes())
                break

    app_script = src_dir / "app_streamlit.py"
    if not app_script.exists():
        raise FileNotFoundError(f"No se encontro el aplicativo principal en: {app_script}")

    puerto = _buscar_puerto_libre(8501)
    url = f"http://localhost:{puerto}"

    print("=" * 64)
    print("  AUTOMATIZADOR ACINPRO - SERVIDOR LOCAL ACTIVO")
    print(f"  Carpeta de trabajo : {work_dir}")
    print(f"  Direccion web      : {url}")
    print("  (Deja esta ventana abierta mientras usas el programa)")
    print("=" * 64)

    threading.Thread(target=_abrir_navegador_cuando_liste, args=(url, puerto), daemon=True).start()

    from streamlit.web import cli as stcli

    sys.argv = [
        "streamlit",
        "run",
        str(app_script),
        f"--server.port={puerto}",
        "--server.address=127.0.0.1",
        "--server.headless=true",
        "--global.developmentMode=false",
        "--browser.gatherUsageStats=false",
    ]
    sys.exit(stcli.main())


if __name__ == "__main__":
    main()
