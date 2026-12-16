import argparse
import platform
import shutil
import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
APP_NAME = "ACINPRO_Automatizador"


def verificar_pyinstaller() -> None:
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        print("Instalando PyInstaller en el entorno actual...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])


def compilar(limpiar: bool = True, sin_consola_mac: bool = True) -> None:
    verificar_pyinstaller()

    so = platform.system()
    sep = ";" if so == "Windows" else ":"

    if limpiar:
        for carpeta in ("build", "dist"):
            ruta = BASE_DIR / carpeta
            if ruta.exists():
                shutil.rmtree(ruta, ignore_errors=True)

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        f"--name={APP_NAME}",
        f"--add-data={BASE_DIR / 'src'}{sep}src",
        "--collect-all=streamlit",
        "--collect-all=altair",
        "--collect-all=pydeck",
        "--collect-all=rapidocr_onnxruntime",
        "--collect-all=pypdfium2",
        "--collect-all=imageio_ffmpeg",
        "--collect-all=ytmusicapi",
        "--collect-all=yt_dlp",
        "--copy-metadata=streamlit",
        "--copy-metadata=imageio-ffmpeg",
        "--copy-metadata=yt-dlp",
        "--hidden-import=docx",
        "--hidden-import=openpyxl",
        "--hidden-import=mutagen.id3",
        "--hidden-import=mutagen.mp3",
        "--hidden-import=rapidfuzz",
        "--hidden-import=pypdf",
        "--hidden-import=PIL",
        "--hidden-import=requests",
        "--hidden-import=yt_dlp",
    ]

    plantilla_dir = BASE_DIR / "plantillas"
    if plantilla_dir.exists():
        cmd.append(f"--add-data={plantilla_dir}{sep}plantillas")

    if so == "Windows":
        ico = BASE_DIR / "assets" / "icono.ico"
        if ico.exists():
            cmd.append(f"--icon={ico}")
        cmd.append("--console")
    elif so == "Darwin":
        icns = BASE_DIR / "assets" / "icono.icns"
        if icns.exists():
            cmd.append(f"--icon={icns}")
        if sin_consola_mac:
            cmd.append("--windowed")
            cmd.append("--osx-bundle-identifier=com.acinpro.automatizador")

    cmd.append(str(BASE_DIR / "launcher.py"))

    print(f"Compilando {APP_NAME} para {so}...")
    subprocess.check_call(cmd, cwd=str(BASE_DIR))

    if so == "Windows":
        out_dir = BASE_DIR / "dist" / APP_NAME
        for sub in ("entrada", "entrada_soportes", "plantillas", "salida", "audios_origen"):
            (out_dir / sub).mkdir(parents=True, exist_ok=True)
        pl_src = BASE_DIR / "plantillas" / "FO-A-05_base.xlsx"
        if pl_src.exists():
            shutil.copy2(pl_src, out_dir / "plantillas" / "FO-A-05_base.xlsx")
        print("\n✅ EJECUTABLE WINDOWS LISTO:")
        print(f"   {out_dir / (APP_NAME + '.exe')}")
        print("   Comprime la carpeta dist/ACINPRO_Automatizador en .zip para distribuirlo.")
    elif so == "Darwin":
        app_bundle = BASE_DIR / "dist" / f"{APP_NAME}.app"
        print("\n✅ APLICACIÓN MACOS LISTA:")
        print(f"   {app_bundle}")
        print("   Al abrirla, creará su carpeta editable en ~/Documents/ACINPRO_Automatizador")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Compilador Windows (.exe) y macOS (.app) para ACINPRO.")
    parser.add_argument("--no-clean", action="store_true", help="No borrar build/ y dist/ antes de compilar")
    args = parser.parse_args()
    compilar(limpiar=not args.no_clean)