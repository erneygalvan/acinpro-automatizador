@'
from pathlib import Path
import re

p = Path("src/gestor_expedientes.py")
txt = p.read_text(encoding="utf-8")

nueva_fn = '''def restaurar_expediente_desde_zip(zip_bytes: bytes, base_dir: Path, marcar_recuperado: bool = True) -> dict:
    permitidos = ("entrada", "entrada_soportes", "plantillas", "salida", "audios_origen", "config_app.json")
    restaurados = 0
    recuperados = []
    manifiesto = {}

    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            partes = [x for x in Path(info.filename).parts if x not in ("", ".", "..")]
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

            data = zf.read(info)
            dest = base_dir.joinpath(*partes)
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(data)
            restaurados += 1

            if marcar_recuperado and partes[0] in ("entrada", "salida") and dest.suffix.lower() in (".docx", ".xlsx", ".csv"):
                nom_rec = f"{dest.stem} (Recuperado){dest.suffix}"
                (dest.parent / nom_rec).write_bytes(data)
                recuperados.append(nom_rec)

    base_cli = str(manifiesto.get("cliente") or "Expediente").strip()
    etiqueta = f"{base_cli} (Recuperado)" if marcar_recuperado else base_cli
    return {
        "archivos_restaurados": restaurados,
        "recuperados_creados": recuperados,
        "manifiesto": manifiesto,
        "es_recuperacion": marcar_recuperado,
        "etiqueta_sesion": etiqueta,
    }
'''

txt = re.sub(r"def restaurar_expediente_desde_zip\(.*?(?=\ndef |\Z)", nueva_fn + "\n", txt, flags=re.S)
p.write_text(txt, encoding="utf-8")
print("OK gestor_expedientes.py")
'@ > src\_p1.py
python src\_p1.py
Remove-Item src\_p1.py -Force