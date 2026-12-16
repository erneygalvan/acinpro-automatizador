import json
import re
from pathlib import Path
from docx import Document
import pandas as pd

import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
ENTRADA_DOCX = BASE_DIR / "entrada" / "declaracion.docx"
SALIDA_DIR = BASE_DIR / "salida"


def _extraer_isrc_de_texto(texto: str) -> str:
    m = re.search(r"\b([A-Z]{2}[A-Z0-9]{3}\d{7})\b", str(texto or "").upper())
    return m.group(1) if m else ""


def _extraer_desde_tablas(doc: Document) -> dict | None:
    """Lee el formato optimizado DJ-ACINPRO-01 basado en tablas estructuradas."""
    socio = {
        "nombre": "",
        "cedula": "",
        "telefono": "",
        "celular": "",
        "correo": "",
        "genero_default": "VALLENATO",
    }
    pistas = []
    pendientes = []
    tabla_maestra = None

    for tbl in doc.tables:
        if not tbl.rows:
            continue
        enc = [c.text.strip().lower() for c in tbl.rows[0].cells]

        # Sección 1: Datos del socio
        if any("nombre completo" in x for x in enc):
            for row in tbl.rows:
                vals = [c.text.strip() for c in row.cells]
                for i in range(0, len(vals) - 1, 2):
                    k = vals[i].lower()
                    v = vals[i + 1].strip()
                    if v.startswith("[") and v.endswith("]"):
                        continue
                    if "nombre completo" in k:
                        socio["nombre"] = v.upper()
                    elif "cédula" in k or "cedula" in k:
                        socio["cedula"] = re.sub(r"\D", "", v)
                    elif "teléfono" in k or "telefono" in k:
                        socio["telefono"] = v
                    elif "celular" in k:
                        socio["celular"] = re.sub(r"\D", "", v)
                    elif "correo" in k:
                        socio["correo"] = v.upper()
                    elif "género" in k or "genero" in k:
                        if v:
                            socio["genero_default"] = v.upper()

        # Sección 5: Pendientes
        if any("pendientes por completar" in x for x in enc):
            txt_p = tbl.rows[0].cells[1].text.strip()
            for linea in txt_p.splitlines():
                linea = linea.lstrip("•-* ").strip()
                if linea and not linea.startswith("[") and "ninguna producción" not in linea.lower():
                    pendientes.append(linea)

        # Sección 4: Tabla maestra de fonogramas
        if any("fonograma" in x for x in enc) and any("álbum" in x or "album" in x for x in enc):
            tabla_maestra = tbl

    if tabla_maestra is None:
        return None

    for row in tabla_maestra.rows[1:]:
        vals = [c.text.replace("\xa0", " ").strip() for c in row.cells]
        if len(vals) < 7:
            continue

        album, artista, anio, tipo, num_txt, titulo, instrumento = vals[:7]
        soporte_isrc = vals[7] if len(vals) > 7 else ""

        if not album or not titulo or album.upper().startswith("EJEMPLO:"):
            continue

        tipo_limpio = tipo.strip() or "Estudio"
        if tipo_limpio.lower() == "estudio" or tipo_limpio.lower() in album.lower():
            album_final = album
        else:
            album_final = f"{album} ({tipo_limpio.upper()})"

        num_int = int(re.sub(r"\D", "", num_txt)) if re.search(r"\d", num_txt) else len(pistas) + 1
        pistas.append(
            {
                "instrumento": re.sub(r"\s+", " ", instrumento).strip().upper() or "POR DEFINIR",
                "album": re.sub(r"\s+", " ", album_final).strip(),
                "artista": re.sub(r"\s+", " ", artista).strip(),
                "anio_declarado": re.sub(r"\D", "", anio)[:4],
                "tipo": tipo_limpio,
                "num_declarado": num_int,
                "titulo_declarado": re.sub(r"\s+", " ", titulo).strip(),
                "genero": socio["genero_default"],
                "isrc_previo": _extraer_isrc_de_texto(soporte_isrc),
                "soporte": soporte_isrc,
            }
        )

    return {"socio": socio, "pistas": pistas, "pendientes": pendientes}


def _extraer_desde_parrafos(doc: Document) -> dict:
    """Respaldo compatible con declaraciones antiguas escritas en párrafos."""
    socio = {
        "nombre": "",
        "cedula": "",
        "telefono": "",
        "celular": "",
        "correo": "",
        "genero_default": "VALLENATO",
    }
    instrumento = None
    catalogo = []
    pendientes = []

    for parrafo in doc.paragraphs:
        linea = parrafo.text.replace("\xa0", " ").strip()
        if not linea:
            continue

        m_socio = re.search(
            r"YO\s+(.*?),\s+MAYOR DE EDAD.*?C[ÉE]DULA DE CIUDADAN[ÍI]A\s+([\d\.]+)",
            linea,
            re.IGNORECASE,
        )
        if m_socio:
            socio["nombre"] = re.sub(r"\s+", " ", m_socio.group(1)).strip().upper()
            socio["cedula"] = re.sub(r"\D", "", m_socio.group(2))
            continue

        m_inst = re.search(
            r"INTERPRETANDO\s+(?:LAS|LOS|LA|EL)?\s*([A-ZÁÉÍÓÚÑ\s]+?)\s+EN LAS SIGUIENTES",
            linea,
            re.IGNORECASE,
        )
        if m_inst:
            instrumento = re.sub(r"\s+", " ", m_inst.group(1)).strip().upper()
            continue

        if linea.upper().startswith("PENDIENTE"):
            pendientes.append(linea)
            continue

        if re.match(r"^[AÁ]LBUM:", linea, re.IGNORECASE):
            m = re.match(
                r"[AÁ]LBUM:\s*(.*?),\s*INTERPRETADO POR\s*(.*?),\s*EN LAS SIGUIENTES CANCIONES:\s*(.*)",
                linea,
                re.IGNORECASE,
            )
            if not m:
                pendientes.append(f"REVISAR FORMATO DE LÍNEA: {linea}")
                continue

            album, artista, bloque_pistas = m.groups()
            partes = re.split(r"(?:^|,\s*|\.\s+)(?=\d+\.\s*)", bloque_pistas.strip())
            for p in partes:
                p = p.replace("\t", " ").strip(" ,.")
                tm = re.match(r"^(\d+)\.\s*(.+)$", p)
                if tm:
                    num, titulo = tm.groups()
                    catalogo.append(
                        {
                            "instrumento": instrumento or "POR DEFINIR",
                            "album": re.sub(r"\s+", " ", album).strip(),
                            "artista": re.sub(r"\s+", " ", artista).strip(),
                            "anio_declarado": "",
                            "tipo": "Estudio",
                            "num_declarado": int(num),
                            "titulo_declarado": re.sub(r"\s+", " ", titulo).strip(),
                            "genero": "VALLENATO",
                            "isrc_previo": "",
                            "soporte": "",
                        }
                    )

    return {"socio": socio, "pistas": catalogo, "pendientes": pendientes}


def extraer_declaracion(ruta_docx: str | Path) -> dict:
    """Detecta automáticamente si el Word usa el formato optimizado (tablas) o el antiguo (párrafos)."""
    doc = Document(str(ruta_docx))
    resultado_tablas = _extraer_desde_tablas(doc)
    if resultado_tablas is not None:
        return resultado_tablas
    return _extraer_desde_parrafos(doc)


def guardar_extraccion(resultado: dict, salida_dir: Path = SALIDA_DIR) -> tuple[Path, Path]:
    salida_dir.mkdir(parents=True, exist_ok=True)
    ruta_json = salida_dir / "01_catalogo_extraido.json"
    ruta_xlsx = salida_dir / "01_catalogo_extraido.xlsx"

    ruta_json.write_text(
        json.dumps(resultado, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    pd.DataFrame(resultado["pistas"]).to_excel(ruta_xlsx, index=False)
    return ruta_json, ruta_xlsx


if __name__ == "__main__":
    if not ENTRADA_DOCX.exists():
        raise FileNotFoundError(
            f"No se encontró el archivo Word en: {ENTRADA_DOCX}\n"
            "Guarda el nuevo formato como entrada/declaracion.docx y vuelve a ejecutar."
        )

    datos = extraer_declaracion(ENTRADA_DOCX)
    ruta_json, ruta_xlsx = guardar_extraccion(datos)

    print(f"Socio detectado : {datos['socio']['nombre']} (CC {datos['socio']['cedula']})")
    print(f"Celular / Correo: {datos['socio']['celular']} | {datos['socio']['correo']}")
    print(f"Pistas extraídas: {len(datos['pistas'])}")
    print(f"Pendientes      : {len(datos['pendientes'])}")
    print(f"Guardado en     :\n  - {ruta_json}\n  - {ruta_xlsx}")