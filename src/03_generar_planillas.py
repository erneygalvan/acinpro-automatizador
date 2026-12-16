import json
import math
import re
from pathlib import Path

import openpyxl
import pandas as pd

import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
PLANTILLA_BASE = BASE_DIR / "plantillas" / "FO-A-05_base.xlsx"
SALIDA_DIR = BASE_DIR / "salida"
REPORTE_QA = SALIDA_DIR / "reporte_qa.xlsx"
JSON_ENRIQUECIDO = SALIDA_DIR / "02_metadatos_enriquecidos.json"
CARPETA_PLANILLAS = SALIDA_DIR / "planillas"

MAX_RENGLONES_FO_A_05 = 14

SOCIO_DEFAULTS = {
    "nombre": "ALEXANDER SANTANA MARTINEZ",
    "cedula": "77146970",
    "telefono": "",
    "celular": "3005866324",
    "correo": "CONGAALEZ82@GMAIL.COM",
}


def limpiar_nombre_archivo(texto: str) -> str:
    limpio = re.sub(r'[\\/*?:"<>|]', "", str(texto or ""))
    return re.sub(r"\s+", " ", limpio).strip()


def generar_planilla_fo_a_05(
    plantilla_path: str | Path,
    salida_path: str | Path,
    socio: dict,
    album_info: dict,
    pistas: list[dict],
) -> Path:
    """
    Genera una planilla oficial FO-A-05 v09 con tope estricto de 14 renglones.
    No inserta ni desplaza filas, preservando el diseño de 1 página y las cláusulas legales.
    """
    if len(pistas) > MAX_RENGLONES_FO_A_05:
        raise ValueError(
            f"Máximo {MAX_RENGLONES_FO_A_05} pistas por planilla FO-A-05 (recibidas: {len(pistas)})."
        )

    wb = openpyxl.load_workbook(str(plantilla_path))
    ws = wb.active

    # Limpieza real de las 14 filas base (filas 10 a 23) usando .value = None
    fila_inicio = 10
    for r in range(fila_inicio, fila_inicio + MAX_RENGLONES_FO_A_05):
        for col in (1, 6, 7, 8, 9, 10):
            ws.cell(row=r, column=col).value = None

    # Encabezado verificado de FO-A-05 v09
    ws["D5"].value = str(socio.get("nombre", "")).strip().upper()
    cedula = re.sub(r"\D", "", str(socio.get("cedula", "")))
    ws["L5"].value = int(cedula) if cedula.isdigit() else cedula
    ws["B6"].value = str(socio.get("telefono", "")).strip()
    celular = re.sub(r"\D", "", str(socio.get("celular", "")))
    ws["E6"].value = int(celular) if celular.isdigit() else celular
    ws["I6"].value = str(socio.get("correo", "")).strip().upper()

    titulo_prod = str(album_info["titulo"]).strip().upper()
    total_partes = int(album_info.get("total_partes", 1))
    parte = int(album_info.get("parte", 1))
    if total_partes > 1:
        titulo_prod = f"{titulo_prod} (PARTE {parte} DE {total_partes})"
    ws["E7"].value = titulo_prod

    anio_prod = str(album_info.get("anio", "")).replace(".0", "").strip()
    ws["L7"].value = int(anio_prod) if anio_prod.isdigit() else anio_prod
    ws["F8"].value = str(album_info["artista"]).strip().upper()

    # Escribir pistas (máximo 14 filas: 10..23)
    for idx, p in enumerate(pistas):
        r = fila_inicio + idx
        num = str(p.get("num_declarado", idx + 1)).replace(".0", "").strip()
        titulo = str(p.get("titulo_final") or p.get("titulo_declarado", "")).strip().upper()
        duracion = str(p.get("duracion") or "").strip()
        isrc = str(p.get("isrc") or "").strip().upper()
        genero = str(p.get("genero") or "VALLENATO").strip().upper()
        anio = str(p.get("anio") or anio_prod).replace(".0", "").strip()
        instrumento = str(p.get("instrumento") or "").strip().upper()

        ws.cell(row=r, column=1).value = f"{num}. {titulo}"
        ws.cell(row=r, column=6).value = duracion
        ws.cell(row=r, column=7).value = isrc
        ws.cell(row=r, column=8).value = genero
        ws.cell(row=r, column=9).value = anio
        ws.cell(row=r, column=10).value = instrumento

    salida_path = Path(salida_path)
    salida_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(salida_path))
    return salida_path


def cargar_datos_para_planillas(
    ruta_qa: Path = REPORTE_QA,
    ruta_json: Path = JSON_ENRIQUECIDO,
) -> tuple[dict, pd.DataFrame]:
    socio = dict(SOCIO_DEFAULTS)

    if ruta_qa.exists():
        df = pd.read_excel(ruta_qa, sheet_name="QA_Pistas", dtype=str).fillna("")
        xls = pd.ExcelFile(ruta_qa)
        if "Datos_Socio" in xls.sheet_names:
            df_s = pd.read_excel(ruta_qa, sheet_name="Datos_Socio", dtype=str).fillna("")
            for _, row in df_s.iterrows():
                k = str(row["Campo"]).strip()
                v = str(row["Valor"]).strip()
                if k in socio and v:
                    socio[k] = v
        return socio, df

    if ruta_json.exists():
        datos = json.loads(ruta_json.read_text(encoding="utf-8"))
        for k, v in datos.get("socio", {}).items():
            if v:
                socio[k] = str(v)
        return socio, pd.DataFrame(datos["pistas"]).fillna("")

    raise FileNotFoundError("No existe reporte_qa.xlsx ni 02_metadatos_enriquecidos.json.")


def _expandir_por_participacion(df_pistas: pd.DataFrame, separar_multiples: bool = True) -> pd.DataFrame:
    """
    Si una fila tiene múltiples participaciones separadas por ';' o '/' (ej: 'CONGAS; CAJA'),
    la desdobla para generar una planilla independiente por cada Participación en el fonograma.
    """
    filas = []
    for _, row in df_pistas.iterrows():
        inst_raw = str(row.get("instrumento", "")).strip().upper()
        if separar_multiples and re.search(r"[;/]", inst_raw):
            partes = [x.strip() for x in re.split(r"[;/]", inst_raw) if x.strip()]
        else:
            partes = [inst_raw or "POR DEFINIR"]

        for inst in partes:
            nueva = row.to_dict()
            nueva["instrumento"] = inst
            filas.append(nueva)
    return pd.DataFrame(filas)


def generar_todas_las_planillas(
    plantilla_path: Path = PLANTILLA_BASE,
    carpeta_salida: Path = CARPETA_PLANILLAS,
    socio: dict | None = None,
    df_pistas: pd.DataFrame | None = None,
    excluir_albumes: set[str] | None = None,
    max_renglones: int = MAX_RENGLONES_FO_A_05,
    separar_participaciones_compuestas: bool = True,
) -> list[Path]:
    """
    Agrupa por (Álbum, Artista, Participación en el fonograma) y pagina automáticamente
    en planillas independientes cuando un bloque supera los 14 renglones.
    """
    if socio is None or df_pistas is None:
        socio, df_pistas = cargar_datos_para_planillas()

    df_exp = _expandir_por_participacion(df_pistas, separar_multiples=separar_participaciones_compuestas)
    excluir = {a.strip().upper() for a in (excluir_albumes or set())}
    generados = []

    nombre_corto_socio = (socio.get("nombre") or "SOCIO").strip().split()[0].upper()

    for (album, artista, participacion), grupo in df_exp.groupby(
        ["album", "artista", "instrumento"], sort=False
    ):
        if str(album).strip().upper() in excluir:
            continue

        pistas = grupo.to_dict(orient="records")
        anios_validos = [
            str(p.get("anio", "")).replace(".0", "").strip()
            for p in pistas
            if str(p.get("anio", "")).strip()
        ]
        anio_album = pd.Series(anios_validos).mode().iloc[0] if anios_validos else ""

        total_partes = math.ceil(len(pistas) / max_renglones)
        for idx_parte in range(total_partes):
            lote = pistas[idx_parte * max_renglones : (idx_parte + 1) * max_renglones]
            parte_num = idx_parte + 1
            sufijo_parte = f" - PARTE {parte_num} DE {total_partes}" if total_partes > 1 else ""

            nombre_archivo = limpiar_nombre_archivo(
                f"PLANILLA {artista} - {album} - {participacion}{sufijo_parte} - {nombre_corto_socio}.xlsx"
            )
            ruta_out = carpeta_salida / nombre_archivo

            generar_planilla_fo_a_05(
                plantilla_path=plantilla_path,
                salida_path=ruta_out,
                socio=socio,
                album_info={
                    "titulo": str(album),
                    "artista": str(artista),
                    "anio": anio_album,
                    "parte": parte_num,
                    "total_partes": total_partes,
                },
                pistas=lote,
            )
            generados.append(ruta_out)

    return generados


if __name__ == "__main__":
    if not PLANTILLA_BASE.exists():
        raise FileNotFoundError(f"Copia la plantilla oficial en: {PLANTILLA_BASE}")

    archivos = generar_todas_las_planillas()
    print(f"Se generaron {len(archivos)} planillas FO-A-05 (tope 14 renglones, separadas por participación):")
    for a in archivos:
        print(f"  - {a.name}")