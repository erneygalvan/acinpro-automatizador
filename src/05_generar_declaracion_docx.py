import argparse
import importlib.util
import json
import re
import shutil
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import pandas as pd

SRC_DIR = Path(__file__).resolve().parent
import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
ENTRADA_DOCX = BASE_DIR / "entrada" / "declaracion.docx"
RESPALDO_DIR = BASE_DIR / "entrada" / "respaldo"
SALIDA_DIR = BASE_DIR / "salida"
REPORTE_QA = SALIDA_DIR / "reporte_qa.xlsx"
JSON_EXTRAIDO = SALIDA_DIR / "01_catalogo_extraido.json"

# Paleta sobria (Azul Marino + Pizarra + Fondos suaves)
NAVY_HEX = "1B365D"
SLATE_HEX = "4A607A"
LIGHT_BG_HEX = "F2F5F9"
ALT_ALBUM_HEX = "F6F9FC"
WARN_BG_HEX = "FFF8E7"
BORDER_HEX = "CBD5E1"
DARK_TEXT = RGBColor(0x1E, 0x29, 0x3B)
MUTED_TEXT = RGBColor(0x47, 0x55, 0x69)
NAVY_RGB = RGBColor(0x1B, 0x36, 0x5D)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def _cargar_parser():
    ruta_parser = SRC_DIR / "01_parse_docx.py"
    if not ruta_parser.exists():
        raise FileNotFoundError(f"No se encontró {ruta_parser}")
    spec = importlib.util.spec_from_file_location("mod_parse_auto", str(ruta_parser))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _set_cell_shading(cell, color_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, box: bool = False) -> None:
    tblPr = table._tbl.tblPr
    side = (
        f'<w:left w:val="single" w:sz="6" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:right w:val="single" w:sz="6" w:space="0" w:color="{BORDER_HEX}"/>'
        if box
        else '<w:left w:val="none"/><w:right w:val="none"/>'
    )
    top_bottom_color = BORDER_HEX if box else NAVY_HEX
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{top_bottom_color}"/>'
        f'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="{top_bottom_color}"/>'
        f'  {side}'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_row_cant_split(row) -> None:
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def _set_row_header(row) -> None:
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def _add_footer_paginado(section) -> None:
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("Formato DJ-ACINPRO-01 v2.1 (Compatible Planilla FO-A-05 v09)   |   Página ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8)
    r1.font.color.rgb = MUTED_TEXT

    f1 = OxmlElement("w:fldSimple")
    f1.set(qn("w:instr"), "PAGE")
    p._p.append(f1)

    r2 = p.add_run(" de ")
    r2.font.name = "Calibri"
    r2.font.size = Pt(8)
    r2.font.color.rgb = MUTED_TEXT

    f2 = OxmlElement("w:fldSimple")
    f2.set(qn("w:instr"), "NUMPAGES")
    p._p.append(f2)


def _add_seccion(doc: Document, numero: str, titulo: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    p._p.get_or_add_pPr().append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'  <w:bottom w:val="single" w:sz="8" w:space="3" w:color="{NAVY_HEX}"/>'
            f'</w:pBdr>'
        )
    )
    run = p.add_run(f"{numero}. {titulo.upper()}")
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(10.2)
    run.font.color.rgb = NAVY_RGB


def _celda_texto(cell, texto, bold=False, size=8.5, color=DARK_TEXT, align=WD_ALIGN_PARAGRAPH.LEFT, italic=False):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.08
    r = p.add_run(str(texto or ""))
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    r.font.color.rgb = color


def _formatear_cedula_puntos(cedula: str) -> str:
    dig = re.sub(r"\D", "", str(cedula or ""))
    if not dig:
        return "____________________"
    return f"{int(dig):,}".replace(",", ".")


def _limpiar_nombre_archivo(texto: str) -> str:
    limpio = re.sub(r'[\\/*?:"<>|]', "", str(texto or ""))
    return re.sub(r"\s+", "_", limpio.strip()) or "SOCIO"


def generar_declaracion_optimizada(
    datos: dict,
    ruta_salida: str | Path,
    ciudad: str = "Valledupar, Cesar",
    fecha_str: str | None = None,
    es_tercero: bool = False,
    datos_declarante: dict | None = None,
) -> Path:
    """
    Genera automáticamente un documento Word (.docx) en formato DJ-ACINPRO-01 v2.1,
    100% compatible de ida y vuelta con 01_parse_docx.py y la planilla FO-A-05 v09.
    """
    socio = dict(datos.get("socio", {}))
    pistas = list(datos.get("pistas", []))
    pendientes = list(datos.get("pendientes", []))

    nombre_socio = (socio.get("nombre") or "POR DEFINIR").strip().upper()
    cedula_limpia = re.sub(r"\D", "", str(socio.get("cedula") or ""))
    telefono = str(socio.get("telefono") or "").strip()
    celular = str(socio.get("celular") or "").strip()
    correo = str(socio.get("correo") or "").strip().upper()
    genero_def = str(socio.get("genero_default") or "VALLENATO").strip().upper()
    fecha_doc = fecha_str or datetime.now().strftime("%d/%m/%Y")

    instrumentos_unicos = sorted({str(p.get("instrumento") or "").strip().upper() for p in pistas if p.get("instrumento")})
    albumes_unicos = list(dict.fromkeys(str(p.get("album") or "").strip() for p in pistas if p.get("album")))
    con_isrc = sum(1 for p in pistas if str(p.get("isrc") or p.get("isrc_previo") or "").strip())

    decl = datos_declarante or {}
    decl_nombre = (decl.get("nombre") or nombre_socio).strip().upper()
    decl_cedula = re.sub(r"\D", "", str(decl.get("cedula") or cedula_limpia))
    decl_rol = decl.get("rol") or (
        f"Intérprete / Músico ejecutante ({', '.join(instrumentos_unicos)})"
        if instrumentos_unicos
        else "Intérprete / Músico ejecutante"
    )
    decl_contacto = decl.get("contacto") or " / ".join(x for x in (celular, correo) if x)

    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.60)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.2)
    doc.styles["Normal"].font.color.rgb = DARK_TEXT
    _add_footer_paginado(section)

    # --- ENCABEZADO ---
    hdr = doc.add_table(rows=1, cols=2)
    hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr.autofit = False
    c0, c1 = hdr.rows[0].cells
    c0.width, c1.width = Inches(5.35), Inches(1.85)
    _set_cell_shading(c0, NAVY_HEX)
    _set_cell_shading(c1, SLATE_HEX)
    _set_cell_margins(c0, top=100, bottom=100, left=130, right=90)
    _set_cell_margins(c1, top=100, bottom=100, left=90, right=110)

    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r_tit = p0.add_run("DECLARACIÓN JURAMENTADA DE INTERPRETACIONES MUSICALES")
    r_tit.bold = True
    r_tit.font.size = Pt(11.8)
    r_tit.font.color.rgb = WHITE_RGB
    p0_sub = c0.add_paragraph()
    p0_sub.paragraph_format.space_before = Pt(0)
    p0_sub.paragraph_format.space_after = Pt(0)
    r_sub = p0_sub.add_run("Soporte estructurado para acreditación de fonogramas ante ACINPRO (Compatible FO-A-05 v09)")
    r_sub.font.size = Pt(8.4)
    r_sub.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_cod = p1.add_run("FORMATO: DJ-ACINPRO-01\n")
    r_cod.bold = True
    r_cod.font.size = Pt(8.5)
    r_cod.font.color.rgb = WHITE_RGB
    r_ver = p1.add_run(f"Versión: 2.1 Automática\nFecha: {fecha_doc}")
    r_ver.font.size = Pt(8.0)
    r_ver.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    # --- RESUMEN DE CONTROL (KPIs) ---
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3)
    p_sp.paragraph_format.space_after = Pt(3)

    t_kpi = doc.add_table(rows=1, cols=4)
    t_kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_kpi.autofit = False
    _set_table_borders(t_kpi, box=True)
    kpis = [
        ("ÁLBUMES", str(len(albumes_unicos))),
        ("FONOGRAMAS", str(len(pistas))),
        ("CON ISRC", f"{con_isrc} / {len(pistas)}"),
        ("PENDIENTES", str(len(pendientes))),
    ]
    for i, (etq, val) in enumerate(kpis):
        cell = t_kpi.rows[0].cells[i]
        cell.width = Inches(1.80)
        _set_cell_shading(cell, LIGHT_BG_HEX)
        _set_cell_margins(cell, top=45, bottom=45, left=60, right=60)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        rl = p.add_run(f"{etq}: ")
        rl.bold = True
        rl.font.size = Pt(8.0)
        rl.font.color.rgb = MUTED_TEXT
        rv = p.add_run(val)
        rv.bold = True
        rv.font.size = Pt(9.5)
        rv.font.color.rgb = NAVY_RGB

    # --- SECCIÓN 1: DATOS DEL SOCIO ---
    _add_seccion(doc, "1", "Datos del Socio Solicitante (Para encabezado de Planilla FO-A-05)")
    t_s = doc.add_table(rows=4, cols=4)
    t_s.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_s.autofit = False
    _set_table_borders(t_s, box=True)
    w_s = [Inches(1.55), Inches(2.25), Inches(1.45), Inches(1.95)]
    filas_s = [
        ("Nombre completo:", nombre_socio, "Cédula de ciudadanía:", cedula_limpia),
        ("Teléfono fijo:", telefono, "Celular / WhatsApp:", celular),
        ("Correo electrónico:", correo, "Género principal:", genero_def),
        ("Ciudad / Departamento:", ciudad, "Fecha declaración:", fecha_doc),
    ]
    for r_i, (l1, v1, l2, v2) in enumerate(filas_s):
        row = t_s.rows[r_i]
        _set_row_cant_split(row)
        for c_i, (txt, is_b, bg) in enumerate([(l1, True, LIGHT_BG_HEX), (v1, False, None), (l2, True, LIGHT_BG_HEX), (v2, False, None)]):
            c = row.cells[c_i]
            c.width = w_s[c_i]
            _set_cell_margins(c, top=48, bottom=48, left=75, right=75)
            if bg:
                _set_cell_shading(c, bg)
            _celda_texto(c, txt, bold=is_b, size=8.6, color=NAVY_RGB if is_b else DARK_TEXT)

    # --- SECCIÓN 2: CALIDAD DEL DECLARANTE ---
    _add_seccion(doc, "2", "Calidad del Declarante (Propio o Tercero Participante ante Notaría)")
    t_d = doc.add_table(rows=3, cols=4)
    t_d.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_d.autofit = False
    _set_table_borders(t_d, box=True)
    r0 = t_d.rows[0]
    _set_row_cant_split(r0)
    m0 = r0.cells[0].merge(r0.cells[3])
    m0.width = Inches(7.20)
    _set_cell_shading(m0, LIGHT_BG_HEX)
    _set_cell_margins(m0, top=48, bottom=48, left=75, right=75)
    chk_p = "[   ]" if es_tercero else "[ X ]"
    chk_t = "[ X ]" if es_tercero else "[   ]"
    _celda_texto(
        m0,
        f"Modalidad:   {chk_p} Declaración propia del socio solicitante     "
        f"{chk_t} Declaración de tercero participante / productor (autenticación notarial)",
        bold=True,
        size=8.4,
        color=NAVY_RGB,
    )
    for r_i, (l1, v1, l2, v2) in enumerate([
        ("Nombre declarante:", decl_nombre, "Cédula declarante:", decl_cedula),
        ("Rol en las obras:", decl_rol, "Contacto declarante:", decl_contacto),
    ], start=1):
        row = t_d.rows[r_i]
        _set_row_cant_split(row)
        for c_i, (txt, is_b, bg) in enumerate([(l1, True, LIGHT_BG_HEX), (v1, False, None), (l2, True, LIGHT_BG_HEX), (v2, False, None)]):
            c = row.cells[c_i]
            c.width = w_s[c_i]
            _set_cell_margins(c, top=45, bottom=45, left=75, right=75)
            if bg:
                _set_cell_shading(c, bg)
            _celda_texto(c, txt, bold=is_b, size=8.4, color=NAVY_RGB if is_b else DARK_TEXT)

    # --- SECCIÓN 3: DECLARACIÓN JURAMENTADA ---
    _add_seccion(doc, "3", "Declaración Bajo la Gravedad de Juramento")
    p_j = doc.add_paragraph()
    p_j.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_j.paragraph_format.space_before = Pt(3)
    p_j.paragraph_format.space_after = Pt(5)
    p_j.paragraph_format.line_spacing = 1.14
    rj = p_j.add_run(
        f"Yo, {decl_nombre}, mayor de edad, identificado(a) con cédula de ciudadanía N.º "
        f"{_formatear_cedula_puntos(decl_cedula)}, actuando en la calidad indicada en la Sección 2, "
        "DECLARO BAJO LA GRAVEDAD DE JURAMENTO —con pleno conocimiento de las responsabilidades legales y penales "
        "previstas en el numeral 4 del artículo 272 del Código Penal colombiano (modificado por el artículo 3.º de la "
        "Ley 1032 de 2006)— que el artista ejecutante identificado en la Sección 1 participó efectivamente interpretando "
        "los instrumentos o roles señalados en cada uno de los fonogramas detallados en la Tabla Maestra de la Sección 4, "
        "con el fin de adelantar el trámite oficial de acreditación ante la Asociación Colombiana de Intérpretes y "
        "Productores Fonográficos (ACINPRO)."
    )
    rj.font.size = Pt(8.9)

    # --- SECCIÓN 4: TABLA MAESTRA ---
    _add_seccion(doc, "4", "Relación Estructurada de Producciones y Fonogramas (Tabla Maestra)")
    headers = [
        "Álbum / Producción",
        "Artista / Agrupación",
        "Año",
        "Tipo",
        "N.º",
        "Nombre exacto del fonograma",
        "Instrumento(s)",
        "Sello / Soporte / ISRC",
    ]
    col_w = [
        Inches(1.22), Inches(1.12), Inches(0.43), Inches(0.55),
        Inches(0.35), Inches(1.68), Inches(0.83), Inches(1.02),
    ]

    t_m = doc.add_table(rows=1 + len(pistas), cols=len(headers))
    t_m.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_m.autofit = False
    _set_table_borders(t_m, box=False)

    hrow = t_m.rows[0]
    _set_row_header(hrow)
    _set_row_cant_split(hrow)
    for c_i, htxt in enumerate(headers):
        c = hrow.cells[c_i]
        c.width = col_w[c_i]
        _set_cell_shading(c, NAVY_HEX)
        _set_cell_margins(c, top=60, bottom=60, left=50, right=50)
        al = WD_ALIGN_PARAGRAPH.CENTER if c_i in (2, 3, 4) else WD_ALIGN_PARAGRAPH.LEFT
        _celda_texto(c, htxt, bold=True, size=8.1, color=WHITE_RGB, align=al)

    # Sombreado alterno por álbum para separar visualmente cada producción
    album_actual = None
    toggle_bg = False

    for idx, p in enumerate(pistas, start=1):
        album = str(p.get("album") or "").strip()
        if album != album_actual:
            album_actual = album
            toggle_bg = not toggle_bg

        artista = str(p.get("artista") or "").strip()
        anio = str(p.get("anio") or p.get("anio_declarado") or "").replace(".0", "").strip()
        tipo = str(p.get("tipo") or "Estudio").strip()
        num = str(p.get("num_declarado") or idx).replace(".0", "").strip()
        titulo = str(p.get("titulo_final") or p.get("titulo_declarado") or "").strip().upper()
        instrumento = str(p.get("instrumento") or "").strip().upper()

        isrc = str(p.get("isrc") or p.get("isrc_previo") or "").strip().upper()
        dur = str(p.get("duracion") or "").strip()
        soporte_prev = str(p.get("soporte") or "").strip()
        if isrc and dur:
            col8 = f"{isrc} ({dur})"
        elif isrc:
            col8 = isrc
        else:
            col8 = soporte_prev

        row = t_m.rows[idx]
        _set_row_cant_split(row)
        bg = ALT_ALBUM_HEX if toggle_bg else None
        if str(p.get("estado_qa") or "").upper() == "ROJO_REVISAR":
            bg = WARN_BG_HEX

        vals = [album, artista, anio, tipo, num, titulo, instrumento, col8]
        for c_i, val in enumerate(vals):
            c = row.cells[c_i]
            c.width = col_w[c_i]
            _set_cell_margins(c, top=38, bottom=38, left=50, right=50)
            if bg:
                _set_cell_shading(c, bg)
            al = WD_ALIGN_PARAGRAPH.CENTER if c_i in (2, 3, 4) else WD_ALIGN_PARAGRAPH.LEFT
            _celda_texto(c, val, bold=(c_i == 4), size=7.9, color=DARK_TEXT, align=al)

    # --- SECCIÓN 5: PENDIENTES Y SOPORTES ---
    _add_seccion(doc, "5", "Producciones Pendientes de Repertorio y Soportes Anexos")
    t_p = doc.add_table(rows=2, cols=2)
    t_p.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_p.autofit = False
    _set_table_borders(t_p, box=True)
    pend_txt = "\n".join(f"• {x}" for x in pendientes) if pendientes else "Ninguna producción pendiente registrada."
    sop_txt = (
        "[  ] Carátulas físicas/digitales con créditos   "
        "[  ] Certificación(es) firmada(s) por productor o sello   "
        "[  ] Archivos MP3 etiquetados (ID3 + ISRC)   "
        "[  ] Planillas FO-A-05 firmadas"
    )
    for r_i, (lbl, val) in enumerate([("Pendientes por completar:", pend_txt), ("Soportes que se anexan:", sop_txt)]):
        row = t_p.rows[r_i]
        _set_row_cant_split(row)
        row.cells[0].width, row.cells[1].width = Inches(2.05), Inches(5.15)
        _set_cell_shading(row.cells[0], LIGHT_BG_HEX)
        _set_cell_margins(row.cells[0], top=50, bottom=50, left=75, right=75)
        _set_cell_margins(row.cells[1], top=50, bottom=50, left=75, right=75)
        _celda_texto(row.cells[0], lbl, bold=True, size=8.4, color=NAVY_RGB)
        _celda_texto(row.cells[1], val, bold=False, size=8.4, color=DARK_TEXT)

    # --- SECCIÓN 6: HABEAS DATA, FIRMA Y NOTARÍA ---
    _add_seccion(doc, "6", "Autorización de Datos Personales, Firma y Diligencia Notarial")
    p_hd = doc.add_paragraph()
    p_hd.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_hd.paragraph_format.space_before = Pt(3)
    p_hd.paragraph_format.space_after = Pt(7)
    r_hd = p_hd.add_run(
        "Autorización Ley 1581 de 2012: Autorizo el tratamiento de los datos personales aquí suministrados para fines "
        "exclusivos de verificación, acreditación de interpretaciones y gestión de derechos conexos ante ACINPRO, "
        "conforme a su Política de Tratamiento de Datos Personales."
    )
    r_hd.font.size = Pt(8.2)
    r_hd.font.color.rgb = MUTED_TEXT

    t_sig = doc.add_table(rows=1, cols=3)
    t_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_sig.autofit = False
    _set_table_borders(t_sig, box=True)
    _set_row_cant_split(t_sig.rows[0])
    for idx_c, w_c in enumerate((Inches(3.25), Inches(1.35), Inches(2.60))):
        t_sig.rows[0].cells[idx_c].width = w_c
        _set_cell_margins(t_sig.rows[0].cells[idx_c], top=75, bottom=75, left=85, right=85)

    _celda_texto(
        t_sig.rows[0].cells[0],
        "\n\n____________________________________________\n"
        f"FIRMA DEL DECLARANTE\n"
        f"Nombre: {decl_nombre}\n"
        f"C.C. N.º: {_formatear_cedula_puntos(decl_cedula)}",
        size=8.4,
    )
    _celda_texto(
        t_sig.rows[0].cells[1],
        "\n\n\n\n\nHuella índice derecho",
        size=8.0,
        color=MUTED_TEXT,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        italic=True,
    )
    _set_cell_shading(t_sig.rows[0].cells[2], LIGHT_BG_HEX)
    _celda_texto(
        t_sig.rows[0].cells[2],
        "ESPACIO PARA DILIGENCIA NOTARIAL\n(Opcional / Requerido si declara tercero)\n\n\n"
        "Sello y firma del Notario / Fecha",
        size=8.0,
        color=MUTED_TEXT,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        italic=True,
    )

    ruta_salida = Path(ruta_salida)
    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(ruta_salida))
    return ruta_salida


def optimizar_declaracion_en_carpeta(
    ruta_entrada: Path = ENTRADA_DOCX,
    reemplazar_entrada: bool = False,
    datos_contacto: dict | None = None,
) -> tuple[Path, Path | None]:
    """
    Lee entrada/declaracion.docx (formato antiguo o nuevo), genera la salida optimizada en salida/
    y, si reemplazar_entrada=True, guarda respaldo con fecha en entrada/respaldo/ y actualiza el original.
    """
    if not ruta_entrada.exists():
        raise FileNotFoundError(f"No se encontró el archivo de entrada: {ruta_entrada}")

    mod_parse = _cargar_parser()
    datos = mod_parse.extraer_declaracion(ruta_entrada)

    if datos_contacto:
        for k, v in datos_contacto.items():
            if v and not datos["socio"].get(k):
                datos["socio"][k] = v

    nombre_slug = _limpiar_nombre_archivo(datos["socio"].get("nombre") or "SOCIO")
    ruta_salida = SALIDA_DIR / f"DECLARACION_OPTIMIZADA_{nombre_slug}.docx"
    generar_declaracion_optimizada(datos, ruta_salida)

    ruta_respaldo = None
    if reemplazar_entrada:
        RESPALDO_DIR.mkdir(parents=True, exist_ok=True)
        marca = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_respaldo = RESPALDO_DIR / f"{ruta_entrada.stem}_respaldo_{marca}.docx"
        shutil.copy2(ruta_entrada, ruta_respaldo)
        shutil.copy2(ruta_salida, ruta_entrada)

    return ruta_salida, ruta_respaldo


def generar_declaracion_desde_qa(
    ruta_qa: Path = REPORTE_QA,
    ruta_json_base: Path = JSON_EXTRAIDO,
) -> Path:
    """Genera la declaración final enriquecida con Año, Duración e ISRC desde salida/reporte_qa.xlsx."""
    if not ruta_qa.exists():
        raise FileNotFoundError(f"No existe {ruta_qa}. Ejecuta primero 02_buscar_metadatos.py.")

    df = pd.read_excel(ruta_qa, sheet_name="QA_Pistas", dtype=str).fillna("")
    socio = {"nombre": "", "cedula": "", "telefono": "", "celular": "", "correo": "", "genero_default": "VALLENATO"}
    pendientes = []

    xls = pd.ExcelFile(ruta_qa)
    if "Datos_Socio" in xls.sheet_names:
        df_s = pd.read_excel(ruta_qa, sheet_name="Datos_Socio", dtype=str).fillna("")
        for _, row in df_s.iterrows():
            k, v = str(row["Campo"]).strip(), str(row["Valor"]).strip()
            if k in socio and v:
                socio[k] = v

    if ruta_json_base.exists():
        base = json.loads(ruta_json_base.read_text(encoding="utf-8"))
        pendientes = base.get("pendientes", [])
        for k, v in base.get("socio", {}).items():
            if v and not socio.get(k):
                socio[k] = v

    datos = {"socio": socio, "pistas": df.to_dict(orient="records"), "pendientes": pendientes}
    nombre_slug = _limpiar_nombre_archivo(socio.get("nombre") or "SOCIO")
    ruta_salida = SALIDA_DIR / f"DECLARACION_FINAL_CON_ISRC_{nombre_slug}.docx"
    return generar_declaracion_optimizada(datos, ruta_salida)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Genera automáticamente la Declaración Juramentada en formato optimizado DJ-ACINPRO-01."
    )
    parser.add_argument(
        "--desde-qa",
        action="store_true",
        help="Genera la declaración final enriquecida con ISRC, año y duración desde salida/reporte_qa.xlsx.",
    )
    parser.add_argument(
        "--optimizar-entrada",
        action="store_true",
        help="Crea respaldo en entrada/respaldo/ y reemplaza entrada/declaracion.docx con el formato optimizado.",
    )
    parser.add_argument("--celular", type=str, default="", help="Celular del socio (si el Word antiguo no lo trae).")
    parser.add_argument("--correo", type=str, default="", help="Correo del socio (si el Word antiguo no lo trae).")
    args = parser.parse_args()

    if args.desde_qa:
        out = generar_declaracion_desde_qa()
        print(f"Declaración final con ISRC generada en:\n  - {out}")
    else:
        contacto = {"celular": args.celular, "correo": args.correo}
        out, backup = optimizar_declaracion_en_carpeta(
            ruta_entrada=ENTRADA_DOCX,
            reemplazar_entrada=args.optimizar_entrada,
            datos_contacto=contacto,
        )
        print(f"Declaración optimizada generada en:\n  - {out}")
        if backup:
            print(f"Respaldo del original guardado en:\n  - {backup}")
            print(f"Archivo optimizado actualizado en:\n  - {ENTRADA_DOCX}")