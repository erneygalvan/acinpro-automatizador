import argparse
import io
import re
import unicodedata
import zipfile
from pathlib import Path
from typing import Callable

import pandas as pd
from PIL import Image, ImageEnhance, ImageOps

try:
    from pypdf import PdfReader
    PYPDF_DISPONIBLE = True
except ImportError:
    PYPDF_DISPONIBLE = False

try:
    import pypdfium2 as pdfium
    PYPDFIUM_DISPONIBLE = True
except ImportError:
    PYPDFIUM_DISPONIBLE = False

try:
    from rapidocr_onnxruntime import RapidOCR
    RAPIDOCR_DISPONIBLE = True
except ImportError:
    RAPIDOCR_DISPONIBLE = False

import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
SOPORTES_DIR = BASE_DIR / "entrada_soportes"
SALIDA_DIR = BASE_DIR / "salida"

EXTENSIONES_IMAGEN = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
EXTENSIONES_PDF = {".pdf"}
EXTENSIONES_SOPORTADAS = EXTENSIONES_IMAGEN | EXTENSIONES_PDF

_OCR_ENGINE = None

# Catálogo de instrumentos / roles frecuentes en música colombiana y ACINPRO
INSTRUMENTOS_CONOCIDOS = [
    ("CONGAS", r"\bCONGAS?\b|\bTUMBADORAS?\b"),
    ("CAJA", r"\bCAJA\s+VALLENATA\b|\bCAJERO\b|\bLA\s+CAJA\b|\bCAJA\b"),
    ("GUACHARACA", r"\bGUACHARACA\b|\bGUACHARAQUERO\b"),
    ("ACORDEON", r"\bACORDE[OÓ]N\b|\bACORDEONERO\b"),
    ("BAJO", r"\bBAJO\s+EL[ÉE]CTRICO\b|\bBAJISTA\b|\bBAJO\b"),
    ("COROS", r"\bCOROS?\b|\bCORISTA\b"),
    ("VOZ", r"\bVOZ\s+PRINCIPAL\b|\bCANTANTE\b|\bVOCALISTA\b"),
    ("GUITARRA", r"\bGUITARRA\b|\bGUITARRISTA\b"),
    ("TIMBAL", r"\bTIMBAL(?:ES)?\b|\bTIMBALERO\b"),
    ("BATERIA", r"\bBATER[IÍ]A\b|\bBATERISTA\b"),
    ("PIANO", r"\bPIANO\b|\bTECLADOS?\b"),
    ("PERCUSION", r"\bPERCUSI[OÓ]N\b|\bPERCUSIONISTA\b"),
    ("BONGOS", r"\bBONG[OÓ]S?\b"),
    ("CAMPANA", r"\bCAMPANA\b|\bCENCERRO\b"),
    ("TROMPETA", r"\bTROMPETA\b"),
    ("TROMBON", r"\bTROMB[OÓ]N\b"),
    ("SAXOFON", r"\bSAXOF[OÓ]N\b"),
    ("PRODUCTOR", r"\bPRODUCTOR\s+MUSICAL\b|\bARREGLISTA\b"),
]

# Líneas de ruido frecuentes en contraportadas de CD, avisos legales o encabezados que NO son canciones
PALABRAS_RUIDO = (
    "TODOS LOS DERECHOS RESERVADOS",
    "RESERVADOS TODOS LOS DERECHOS",
    "ALL RIGHTS RESERVED",
    "PROHIBIDA SU REPRODUCCION",
    "PROHIBIDA LA REPRODUCCION",
    "HECHO EN COLOMBIA",
    "MADE IN COLOMBIA",
    "MANUFACTURADO POR",
    "DISTRIBUIDO POR",
    "DISCO COMPACTO",
    "COMPACT DISC",
    "DIGITAL AUDIO",
    "WWW.",
    "HTTP",
    "@GMAIL",
    "@HOTMAIL",
    "INSTAGRAM",
    "FACEBOOK",
    "YOUTUBE",
    "NIT.",
    "TEL:",
    "CEL:",
    "DIRECCION:",
)

PALABRAS_DOCUMENTO_ID = ("CEDULA", "CÉDULA", "RUT", "CC_", "_CC", "IDENTIDAD", "PASAPORTE")


def estado_motores_offline() -> dict:
    return {
        "pypdf": PYPDF_DISPONIBLE,
        "pypdfium2": PYPDFIUM_DISPONIBLE,
        "rapidocr": RAPIDOCR_DISPONIBLE,
        "listo_pdf_digital": PYPDF_DISPONIBLE,
        "listo_fotos_ocr": RAPIDOCR_DISPONIBLE,
        "listo_pdf_escaneado": PYPDFIUM_DISPONIBLE and RAPIDOCR_DISPONIBLE,
    }


def _obtener_ocr():
    global _OCR_ENGINE
    if not RAPIDOCR_DISPONIBLE:
        return None
    if _OCR_ENGINE is None:
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def _sin_tildes(texto: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFD", str(texto or ""))
        if unicodedata.category(c) != "Mn"
    )


def _limpiar_espacios(texto: str) -> str:
    return re.sub(r"\s+", " ", str(texto or "").replace("\xa0", " ")).strip()


def es_posible_documento_identidad(nombre_archivo: str) -> bool:
    up = _sin_tildes(nombre_archivo).upper()
    return any(p in up for p in PALABRAS_DOCUMENTO_ID)


def preprocesar_imagen_para_ocr(imagen: Image.Image, mejorar_contraste: bool = True, max_lado: int = 1800) -> Image.Image:
    """Corrige rotación EXIF, escala a tamaño óptimo y mejora contraste para carátulas o capturas."""
    img = ImageOps.exif_transpose(imagen)
    if img.mode != "RGB":
        img = img.convert("RGB")
    if max(img.size) > max_lado:
        img.thumbnail((max_lado, max_lado), Image.Resampling.LANCZOS)
    if mejorar_contraste:
        img = ImageOps.autocontrast(img, cutoff=1)
        img = ImageEnhance.Sharpness(img).enhance(1.35)
    return img


def ocr_sobre_imagen(imagen: Image.Image, mejorar_contraste: bool = True) -> tuple[str, float]:
    """
    Ejecuta OCR 100 % offline con RapidOCR sobre una imagen PIL.
    Devuelve (texto_reconstruido_por_lineas, confianza_promedio_0_100).
    """
    ocr = _obtener_ocr()
    if ocr is None:
        return "", 0.0

    img_prep = preprocesar_imagen_para_ocr(imagen, mejorar_contraste=mejorar_contraste)
    buf = io.BytesIO()
    img_prep.save(buf, format="PNG")
    resultado, _ = ocr(buf.getvalue())
    if not resultado:
        return "", 0.0

    elementos = []
    confianzas = []
    for box, texto, conf in resultado:
        txt = _limpiar_espacios(texto)
        if not txt:
            continue
        ys = [pt[1] for pt in box]
        xs = [pt[0] for pt in box]
        y_centro = sum(ys) / len(ys)
        x_izq = min(xs)
        alto = max(ys) - min(ys)
        elementos.append((y_centro, x_izq, alto, txt))
        try:
            confianzas.append(float(conf))
        except (TypeError, ValueError):
            pass

    if not elementos:
        return "", 0.0

    elementos.sort(key=lambda e: (e[0], e[1]))
    lineas_agrupadas = []
    linea_actual = [elementos[0]]

    for elem in elementos[1:]:
        y_ref = linea_actual[-1][0]
        alto_ref = max(linea_actual[-1][2], 12.0)
        if abs(elem[0] - y_ref) <= alto_ref * 0.65:
            linea_actual.append(elem)
        else:
            linea_actual.sort(key=lambda e: e[1])
            lineas_agrupadas.append(" ".join(e[3] for e in linea_actual))
            linea_actual = [elem]

    linea_actual.sort(key=lambda e: e[1])
    lineas_agrupadas.append(" ".join(e[3] for e in linea_actual))

    conf_prom = round((sum(confianzas) / len(confianzas)) * 100, 1) if confianzas else 0.0
    return "\n".join(lineas_agrupadas), conf_prom


def extraer_texto_archivo(
    ruta_archivo: Path,
    mejorar_contraste: bool = True,
    max_paginas_pdf: int = 12,
) -> dict:
    """Lee un archivo (PDF digital, PDF escaneado o foto) 100 % offline."""
    ext = ruta_archivo.suffix.lower()

    if ext in EXTENSIONES_IMAGEN:
        if not RAPIDOCR_DISPONIBLE:
            return {
                "archivo": ruta_archivo.name,
                "metodo": "SIN_OCR",
                "confianza": 0.0,
                "texto": "",
                "alerta": "Instala 'pip install rapidocr-onnxruntime' para leer imágenes offline.",
            }
        try:
            with Image.open(ruta_archivo) as img:
                texto, conf = ocr_sobre_imagen(img, mejorar_contraste=mejorar_contraste)
            return {
                "archivo": ruta_archivo.name,
                "metodo": "OCR Imagen (RapidOCR Offline)",
                "confianza": conf,
                "texto": texto,
                "alerta": "" if texto else "No se detectó texto legible en la imagen.",
            }
        except Exception as exc:
            return {
                "archivo": ruta_archivo.name,
                "metodo": "ERROR_IMAGEN",
                "confianza": 0.0,
                "texto": "",
                "alerta": f"Error al leer imagen: {exc}",
            }

    if ext in EXTENSIONES_PDF:
        textos_pag = []
        paginas_sin_texto = []

        if not PYPDF_DISPONIBLE:
            return {
                "archivo": ruta_archivo.name,
                "metodo": "SIN_PYPDF",
                "confianza": 0.0,
                "texto": "",
                "alerta": "Instala 'pip install pypdf' para leer archivos PDF.",
            }

        try:
            reader = PdfReader(str(ruta_archivo))
            num_paginas = min(len(reader.pages), max_paginas_pdf)
            for idx in range(num_paginas):
                txt_p = (reader.pages[idx].extract_text() or "").strip()
                if len(txt_p) >= 25:
                    textos_pag.append((idx, txt_p, 98.0, "PDF Digital"))
                else:
                    paginas_sin_texto.append(idx)
        except Exception as exc:
            return {
                "archivo": ruta_archivo.name,
                "metodo": "ERROR_PDF",
                "confianza": 0.0,
                "texto": "",
                "alerta": f"No se pudo abrir el PDF: {exc}",
            }

        alerta_esc = ""
        if paginas_sin_texto:
            if PYPDFIUM_DISPONIBLE and RAPIDOCR_DISPONIBLE:
                try:
                    pdf_doc = pdfium.PdfDocument(str(ruta_archivo))
                    for idx in paginas_sin_texto:
                        if idx >= len(pdf_doc):
                            continue
                        page = pdf_doc[idx]
                        bitmap = page.render(scale=2.2)
                        pil_img = bitmap.to_pil()
                        txt_ocr, conf_ocr = ocr_sobre_imagen(pil_img, mejorar_contraste=mejorar_contraste)
                        if txt_ocr:
                            textos_pag.append((idx, txt_ocr, conf_ocr, "PDF Escaneado OCR"))
                    pdf_doc.close()
                except Exception as exc:
                    alerta_esc = f"Error al aplicar OCR en páginas escaneadas: {exc}"
            else:
                alerta_esc = (
                    "El PDF contiene páginas escaneadas sin texto. "
                    "Instala 'pip install pypdfium2 rapidocr-onnxruntime' para leerlas offline."
                )

        textos_pag.sort(key=lambda x: x[0])
        texto_total = "\n".join(x[1] for x in textos_pag).strip()
        confs = [x[2] for x in textos_pag]
        conf_media = round(sum(confs) / len(confs), 1) if confs else 0.0
        metodos = sorted({x[3] for x in textos_pag})
        metodo_final = " + ".join(metodos) if metodos else "PDF Vacío"

        return {
            "archivo": ruta_archivo.name,
            "metodo": metodo_final,
            "confianza": conf_media,
            "texto": texto_total,
            "alerta": alerta_esc,
        }

    return {
        "archivo": ruta_archivo.name,
        "metodo": "NO_SOPORTADO",
        "confianza": 0.0,
        "texto": "",
        "alerta": f"Extensión no soportada: {ext}",
    }


def extraer_datos_socio_de_texto(texto: str) -> dict:
    """Extrae datos del socio si aparecen en una carta, certificación o declaración PDF."""
    socio = {"nombre": "", "cedula": "", "celular": "", "correo": ""}
    if not texto:
        return socio

    m_mail = re.search(r"[\w\.\-\+]+@[\w\.\-]+\.[a-zA-Z]{2,}", texto)
    if m_mail:
        socio["correo"] = m_mail.group(0).strip().upper()

    m_cel = re.search(
        r"(?:CEL(?:ULAR)?|TEL(?:[ÉE]FONO)?|WHATSAPP|M[ÓO]VIL)[^\d]{0,12}(3\d{2}[\s\-\.]?\d{3}[\s\-\.]?\d{4})",
        texto,
        re.IGNORECASE,
    )
    if m_cel:
        socio["celular"] = re.sub(r"\D", "", m_cel.group(1))

    m_cc = re.search(
        r"(?:C[ÉE]DULA(?:\s+DE\s+CIUDADAN[ÍI]A)?|C\.?\s*C\.?)\s*(?:N[°º\.\s]*)?([\d\.]{6,13})",
        texto,
        re.IGNORECASE,
    )
    if m_cc:
        dig = re.sub(r"\D", "", m_cc.group(1))
        if 6 <= len(dig) <= 10:
            socio["cedula"] = dig

    patrones_nombre = [
        r"(?:YO,?\s+)([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ\s]{4,60}?)(?:,\s*MAYOR DE EDAD|,\s*IDENTIFICAD[OA])",
        r"(?:QUE\s+(?:EL|LA)\s+(?:SEÑOR(?:A)?|M[ÚU]SICO|ARTISTA|INT[ÉE]RPRETE)\s+)([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ\s]{4,60}?)(?:,\s*IDENTIFICAD[OA]|\s+CON\s+C)",
        r"(?:NOMBRE(?:\s+COMPLETO|\s+DEL\s+SOCIO)?[ \t]*[:\-][ \t]*)([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ ]{4,60})",
    ]
    for pat in patrones_nombre:
        m_nom = re.search(pat, texto, re.IGNORECASE)
        if m_nom:
            candidato = _limpiar_espacios(m_nom.group(1)).upper().strip(",.:;")
            if 2 <= len(candidato.split()) <= 5:
                socio["nombre"] = candidato
                break

    return socio


def detectar_instrumentos_en_texto(texto: str) -> list[str]:
    encontrados = []
    for nombre_std, patron in INSTRUMENTOS_CONOCIDOS:
        if re.search(patron, texto, re.IGNORECASE):
            encontrados.append(nombre_std)
    return encontrados


def _es_linea_ruido(linea: str) -> bool:
    up = _sin_tildes(linea).upper()
    if len(up) < 2:
        return True
    return any(r in up for r in PALABRAS_RUIDO)


def _inferir_album_artista_desde_carpeta(nombre_carpeta: str) -> tuple[str, str]:
    """Si la subcarpeta se llama 'FARID ORTIZ - PONTE LAS PILAS', separa artista y álbum."""
    limpio = re.sub(r"[_]+", " ", str(nombre_carpeta or "")).strip()
    if not limpio or limpio.upper() in ("RAIZ", "ENTRADA_SOPORTES", "SUELTOS"):
        return "", ""
    if " - " in limpio:
        p1, p2 = [x.strip() for x in limpio.split(" - ", 1)]
        return p2.upper(), p1.upper()
    return limpio.upper(), ""


def parsear_bloque_soportes(
    texto_combinado: str,
    nombre_grupo: str,
    archivos_origen: list[str],
    confianza_base: float,
    instrumento_defecto: str = "",
) -> dict:
    """Extrae metadatos de álbum y pistas desde el texto consolidado de una subcarpeta o archivo."""
    album_carpeta, artista_carpeta = _inferir_album_artista_desde_carpeta(nombre_grupo)
    album_detectado = album_carpeta
    artista_detectado = artista_carpeta
    anio_detectado = ""
    tipo_detectado = (
        "DVD"
        if re.search(r"\bDVD\b", f"{nombre_grupo} {texto_combinado}", re.IGNORECASE)
        else (
            "En Vivo"
            if re.search(r"\bEN\s+VIVO\b|\bLIVE\b", f"{nombre_grupo} {texto_combinado}", re.IGNORECASE)
            else "Estudio"
        )
    )

    m_alb = re.search(
        r"(?:^|\n)[ \t]*(?:[AÁ]LBUM|PRODUCCI[ÓO]N(?:\s+MUSICAL)?|DISCO)[ \t]*[:\-][ \t]*([^\n,]{2,80})",
        texto_combinado,
        re.IGNORECASE,
    )
    if m_alb:
        alb_cand = re.sub(r"^(?:[AÁ]LBUM|DISCO)\s*[:\-]\s*", "", _limpiar_espacios(m_alb.group(1)), flags=re.IGNORECASE)
        if alb_cand:
            album_detectado = alb_cand.upper()

    m_art = re.search(
        r"(?:^|\n)[ \t]*(?:INTERPRETADO\s+POR|ARTISTA|AGRUPACI[ÓO]N)[ \t]*[:\-]?[ \t]*([^\n]{2,80}?)(?:,\s*EN\s+LAS\s+SIGUIENTES|\n|$)",
        texto_combinado,
        re.IGNORECASE,
    )
    if m_art:
        artista_detectado = _limpiar_espacios(m_art.group(1)).upper()

    anios = re.findall(r"\b(19[7-9]\d|20[0-2]\d)\b", texto_combinado)
    if anios:
        anio_detectado = anios[0]

    insts_texto = detectar_instrumentos_en_texto(texto_combinado)
    instrumento_grupo = "; ".join(insts_texto) if insts_texto else instrumento_defecto.strip().upper()
    isrcs_en_texto = re.findall(r"\b([A-Z]{2}[A-Z0-9]{3}\d{7})\b", texto_combinado.upper())

    pistas = []
    soportes_str = "; ".join(archivos_origen[:3]) + (" ..." if len(archivos_origen) > 3 else "")

    for linea_raw in texto_combinado.splitlines():
        linea = _limpiar_espacios(linea_raw)
        if not linea or _es_linea_ruido(linea):
            continue

        m_sub_inst = re.search(
            r"INTERPRETANDO\s+(?:LAS|LOS|LA|EL)?\s*([A-ZÁÉÍÓÚÑ\s]{3,30})\s+EN",
            linea,
            re.IGNORECASE,
        )
        if m_sub_inst:
            instrumento_grupo = _limpiar_espacios(m_sub_inst.group(1)).upper()
            continue

        m_sub_alb = re.match(
            r"[AÁ]LBUM\s*[:\-]\s*(.*?),\s*INTERPRETADO\s+POR\s*(.*?),\s*EN\s+LAS\s+SIGUIENTES\s+CANCIONES\s*[:\-]?\s*(.*)",
            linea,
            re.IGNORECASE,
        )
        if m_sub_alb:
            album_detectado = _limpiar_espacios(m_sub_alb.group(1)).upper()
            artista_detectado = _limpiar_espacios(m_sub_alb.group(2)).upper()
            bloque = m_sub_alb.group(3)
            for part in re.split(r"(?:^|,\s*|\.\s+)(?=\d+\.\s*)", bloque):
                part = part.strip(" ,.")
                tm = re.match(r"^(\d{1,2})\.\s*(.+)$", part)
                if tm:
                    pistas.append(
                        {
                            "incluir": True,
                            "album": album_detectado,
                            "artista": artista_detectado,
                            "anio": anio_detectado,
                            "tipo": tipo_detectado,
                            "num_declarado": int(tm.group(1)),
                            "titulo_declarado": _limpiar_espacios(tm.group(2)).upper(),
                            "instrumento": instrumento_grupo or "POR DEFINIR",
                            "duracion_detectada": "",
                            "soporte": soportes_str,
                            "confianza_pct": confianza_base,
                        }
                    )
            continue

        m_track = re.match(
            r"^(?:TRACK\s*)?0?(\d{1,2})\s*(?:[\.\)\-–:]|\s+)\s*([A-ZÁÉÍÓÚÑ0-9][^\n]{1,95})$",
            linea,
            re.IGNORECASE,
        )
        if m_track:
            num = int(m_track.group(1))
            if not (1 <= num <= 40):
                continue
            resto = _limpiar_espacios(m_track.group(2))
            if _es_linea_ruido(resto):
                continue

            dur_det = ""
            m_dur = re.search(r"[\(\[\s]+(\d{1,2}:\d{2})[\)\]]?\s*$", resto)
            if m_dur:
                dur_det = m_dur.group(1)
                resto = resto[: m_dur.start()].strip(" -–(")

            isrc_linea = ""
            m_isrc = re.search(r"\b([A-Z]{2}[A-Z0-9]{3}\d{7})\b", resto.upper())
            if m_isrc:
                isrc_linea = m_isrc.group(1)
                resto = re.sub(isrc_linea, "", resto, flags=re.IGNORECASE).strip(" -|/")

            titulo_limpio = re.sub(r"\s+", " ", resto).strip(" .,-–").upper()
            if len(titulo_limpio) < 2 or titulo_limpio.isdigit():
                continue

            soporte_final = f"{isrc_linea} | {soportes_str}" if isrc_linea else soportes_str
            pistas.append(
                {
                    "incluir": True,
                    "album": album_detectado or (nombre_grupo.upper() if nombre_grupo != "RAIZ" else "POR DEFINIR"),
                    "artista": artista_detectado or "POR DEFINIR",
                    "anio": anio_detectado,
                    "tipo": tipo_detectado,
                    "num_declarado": num,
                    "titulo_declarado": titulo_limpio,
                    "instrumento": instrumento_grupo or "POR DEFINIR",
                    "duracion_detectada": dur_det,
                    "soporte": soporte_final,
                    "confianza_pct": confianza_base,
                }
            )

    return {
        "grupo": nombre_grupo,
        "album_detectado": album_detectado,
        "artista_detectado": artista_detectado,
        "anio_detectado": anio_detectado,
        "instrumentos_detectados": insts_texto,
        "isrcs_detectados": isrcs_en_texto,
        "pistas": pistas,
    }


def _deduplicar_y_calificar(df_pistas: pd.DataFrame) -> pd.DataFrame:
    """Marca duplicados y asigna alerta visual de revisión humana."""
    if df_pistas.empty:
        return df_pistas

    vistos = set()
    alertas = []
    incluir_flags = []

    for _, row in df_pistas.iterrows():
        clave = (
            _sin_tildes(str(row["album"])).upper().strip(),
            _sin_tildes(str(row["titulo_declarado"])).upper().strip(),
        )
        motivos = []
        inc = bool(row.get("incluir", True))

        if clave in vistos:
            motivos.append("POSIBLE_DUPLICADO")
            inc = False
        else:
            vistos.add(clave)

        if not str(row.get("album", "")).strip() or str(row.get("album", "")).upper() == "POR DEFINIR":
            motivos.append("FALTA_ALBUM")
        if not str(row.get("artista", "")).strip() or str(row.get("artista", "")).upper() == "POR DEFINIR":
            motivos.append("FALTA_ARTISTA")
        if not str(row.get("instrumento", "")).strip() or str(row.get("instrumento", "")).upper() == "POR DEFINIR":
            motivos.append("FALTA_INSTRUMENTO")
        if float(row.get("confianza_pct") or 0) < 75:
            motivos.append("OCR_BAJA_CONFIANZA")

        incluir_flags.append(inc)
        alertas.append("OK" if not motivos else " | ".join(motivos))

    df_pistas = df_pistas.copy()
    df_pistas["incluir"] = incluir_flags
    df_pistas["alerta_revision"] = alertas
    return df_pistas


def extraer_zip_a_carpeta(zip_bytes: bytes, carpeta_destino: Path = SOPORTES_DIR) -> int:
    """Descomprime un archivo .zip con fotos/PDFs (preservando subcarpetas por álbum) en entrada_soportes/."""
    carpeta_destino.mkdir(parents=True, exist_ok=True)
    extraidos = 0
    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for member in zf.infolist():
            if member.is_dir():
                continue
            partes = [p for p in Path(member.filename).parts if p not in ("", ".", "..", "__MACOSX")]
            if not partes or any(p.startswith(".") for p in partes):
                continue
            ext = Path(partes[-1]).suffix.lower()
            if ext not in EXTENSIONES_SOPORTADAS:
                continue
            destino = carpeta_destino.joinpath(*partes)
            destino.parent.mkdir(parents=True, exist_ok=True)
            destino.write_bytes(zf.read(member))
            extraidos += 1
    return extraidos


def escanear_carpeta_soportes(
    carpeta_raiz: Path = SOPORTES_DIR,
    instrumento_defecto: str = "",
    excluir_documentos_id: bool = True,
    mejorar_contraste: bool = True,
    callback_progreso: Callable[[int, int, str], None] | None = None,
) -> dict:
    """
    Escanea 100 % offline todas las fotos y PDFs dentro de carpeta_raiz.
    - Cada subcarpeta se analiza de forma agrupada (ej: portada + contraportada + créditos = 1 álbum).
    - Los archivos sueltos en la raíz se analizan individualmente.
    - Extrae datos del socio si aparecen en cartas/certificaciones PDF.
    """
    carpeta_raiz = Path(carpeta_raiz)
    carpeta_raiz.mkdir(parents=True, exist_ok=True)

    todos_archivos = sorted(
        p for p in carpeta_raiz.rglob("*")
        if p.is_file() and p.suffix.lower() in EXTENSIONES_SOPORTADAS
    )

    omitidos_id = []
    archivos_validos = []
    for p in todos_archivos:
        if excluir_documentos_id and es_posible_documento_identidad(p.name):
            omitidos_id.append(str(p.relative_to(carpeta_raiz)))
        else:
            archivos_validos.append(p)

    grupos: dict[str, list[Path]] = {}
    for p in archivos_validos:
        rel = p.relative_to(carpeta_raiz)
        clave_grupo = rel.parts[0] if len(rel.parts) > 1 else f"ARCHIVO: {p.stem}"
        grupos.setdefault(clave_grupo, []).append(p)

    socio_detectado = {
        "nombre": "",
        "cedula": "",
        "telefono": "",
        "celular": "",
        "correo": "",
        "genero_default": "VALLENATO",
    }
    pistas_totales = []
    detalle_archivos = []
    total_files = len(archivos_validos)
    procesados = 0

    for nombre_grupo, lista_paths in grupos.items():
        textos_grupo = []
        confs_grupo = []
        nombres_rel = []

        for ruta in lista_paths:
            procesados += 1
            rel_str = str(ruta.relative_to(carpeta_raiz))
            if callback_progreso:
                callback_progreso(procesados, total_files, rel_str)

            res_file = extraer_texto_archivo(ruta, mejorar_contraste=mejorar_contraste)
            detalle_archivos.append(
                {
                    "grupo": nombre_grupo,
                    "archivo": rel_str,
                    "metodo": res_file["metodo"],
                    "confianza": res_file["confianza"],
                    "caracteres": len(res_file["texto"]),
                    "alerta": res_file["alerta"],
                    "texto_crudo": res_file["texto"],
                }
            )
            if res_file["texto"]:
                textos_grupo.append(res_file["texto"])
                confs_grupo.append(res_file["confianza"])
                nombres_rel.append(ruta.name)

                if ruta.suffix.lower() == ".pdf":
                    socio_pdf = extraer_datos_socio_de_texto(res_file["texto"])
                    for k, v in socio_pdf.items():
                        if v and not socio_detectado.get(k):
                            socio_detectado[k] = v

        if not textos_grupo:
            continue

        texto_unido = "\n".join(textos_grupo)
        conf_media = round(sum(confs_grupo) / len(confs_grupo), 1) if confs_grupo else 0.0
        grupo_etiqueta = nombre_grupo.replace("ARCHIVO: ", "")

        bloque = parsear_bloque_soportes(
            texto_combinado=texto_unido,
            nombre_grupo=grupo_etiqueta,
            archivos_origen=nombres_rel,
            confianza_base=conf_media,
            instrumento_defecto=instrumento_defecto,
        )
        pistas_totales.extend(bloque["pistas"])

    columnas = [
        "incluir",
        "album",
        "artista",
        "anio",
        "tipo",
        "num_declarado",
        "titulo_declarado",
        "instrumento",
        "duracion_detectada",
        "soporte",
        "confianza_pct",
        "alerta_revision",
    ]
    df_pistas = pd.DataFrame(pistas_totales)
    if df_pistas.empty:
        df_pistas = pd.DataFrame(columns=columnas)
    else:
        df_pistas = _deduplicar_y_calificar(df_pistas)[columnas]

    return {
        "socio_detectado": socio_detectado,
        "df_pistas": df_pistas,
        "detalle_archivos": detalle_archivos,
        "omitidos_id": omitidos_id,
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Digitalizador 100 % offline de fotos y PDFs para crear borrador de declaracion.docx."
    )
    parser.add_argument("--carpeta", type=str, default=str(SOPORTES_DIR), help="Carpeta con fotos y PDFs")
    parser.add_argument("--instrumento", type=str, default="", help="Instrumento por defecto si no figura en los créditos")
    args = parser.parse_args()

    print("Estado de motores offline:", estado_motores_offline())
    res = escanear_carpeta_soportes(
        carpeta_raiz=Path(args.carpeta),
        instrumento_defecto=args.instrumento,
        callback_progreso=lambda i, t, f: print(f"[{i:02d}/{t:02d}] Leyendo: {f}"),
    )
    print("Socio detectado en PDFs:", res["socio_detectado"])
    print("Pistas extraídas:", len(res["df_pistas"]))
    if not res["df_pistas"].empty:
        SALIDA_DIR.mkdir(parents=True, exist_ok=True)
        out_xlsx = SALIDA_DIR / "00_borrador_digitalizado.xlsx"
        res["df_pistas"].to_excel(out_xlsx, index=False)
        print(f"Borrador guardado en: {out_xlsx}")