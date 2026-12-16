import argparse
import json
import re
import time
import unicodedata
from pathlib import Path
from typing import Callable

import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd
import requests
from rapidfuzz import fuzz

import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
SALIDA_DIR = BASE_DIR / "salida"
ENTRADA_JSON = SALIDA_DIR / "01_catalogo_extraido.json"

USER_AGENT_MB = "AcinproAutomatizador/1.0 (contacto@ejemplo.com)"


def normalizar(texto: str) -> str:
    if not texto:
        return ""
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", str(texto))
        if unicodedata.category(c) != "Mn"
    )
    limpio = sin_tildes.lower().split(" feat ")[0].split(" ft.")[0]
    limpio = "".join(ch if ch.isalnum() or ch.isspace() else " " for ch in limpio)
    return " ".join(limpio.split())


def formatear_duracion(segundos: int | float | None) -> str:
    if not segundos or segundos <= 0:
        return ""
    total = int(round(segundos))
    return f"{total // 60}:{total % 60:02d}"


def duracion_a_segundos(dur_str: str) -> int | None:
    m = re.match(r"^(\d+):(\d{2})$", str(dur_str or "").strip())
    if not m:
        return None
    return int(m.group(1)) * 60 + int(m.group(2))


def buscar_en_deezer(artista: str, titulo: str, album: str) -> dict | None:
    artista_base = artista.split(",")[0].strip()
    titulo_limpio = normalizar(titulo)

    consultas = [
        f'artist:"{artista_base}" track:"{titulo_limpio}"',
        f"{artista_base} {titulo_limpio}",
    ]

    candidatos = []
    for q in consultas:
        try:
            r = requests.get(
                "https://api.deezer.com/search",
                params={"q": q, "limit": 8},
                timeout=15,
            )
            if r.ok:
                candidatos = r.json().get("data", [])
                if candidatos:
                    break
        except requests.RequestException:
            continue
        time.sleep(0.15)

    if not candidatos:
        return None

    mejor = None
    mejor_puntaje = 0.0
    for c in candidatos:
        s_tit = fuzz.token_set_ratio(titulo_limpio, normalizar(c.get("title", "")))
        s_alb = fuzz.token_set_ratio(normalizar(album), normalizar(c.get("album", {}).get("title", "")))
        s_art = fuzz.token_set_ratio(normalizar(artista_base), normalizar(c.get("artist", {}).get("name", "")))
        puntaje = 0.55 * s_tit + 0.30 * s_alb + 0.15 * s_art
        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor = c

    if not mejor or mejor_puntaje < 65:
        return None

    try:
        track_det = requests.get(f"https://api.deezer.com/track/{mejor['id']}", timeout=15).json()
        album_id = mejor.get("album", {}).get("id")
        album_det = (
            requests.get(f"https://api.deezer.com/album/{album_id}", timeout=15).json()
            if album_id
            else {}
        )
    except requests.RequestException:
        return None

    time.sleep(0.15)

    isrc = (track_det.get("isrc") or "").strip().upper()
    anio = (album_det.get("release_date") or track_det.get("release_date") or "")[:4]
    duracion = formatear_duracion(track_det.get("duration", 0))

    if mejor_puntaje >= 88 and isrc:
        estado = "VERDE"
    elif mejor_puntaje >= 75:
        estado = "AMARILLO_VERIFICAR"
    else:
        estado = "ROJO_REVISAR"

    return {
        "estado_qa": estado,
        "puntaje": round(mejor_puntaje, 1),
        "titulo_api": track_det.get("title", ""),
        "album_api": album_det.get("title", mejor.get("album", {}).get("title", "")),
        "duracion": duracion,
        "isrc": isrc,
        "anio": anio,
        "fuente": "Deezer API",
    }


def buscar_en_musicbrainz(artista: str, titulo: str, album: str) -> dict | None:
    artista_base = artista.split(",")[0].strip()
    query = f'recording:"{normalizar(titulo)}" AND artist:"{normalizar(artista_base)}"'
    headers = {"User-Agent": USER_AGENT_MB}

    try:
        r = requests.get(
            "https://musicbrainz.org/ws/2/recording/",
            params={"query": query, "fmt": "json", "limit": 5},
            headers=headers,
            timeout=15,
        )
        time.sleep(1.1)
        if not r.ok:
            return None
        grabaciones = r.json().get("recordings", [])
    except requests.RequestException:
        return None

    if not grabaciones:
        return None

    mejor = None
    mejor_puntaje = 0.0
    for g in grabaciones:
        s_tit = fuzz.token_set_ratio(normalizar(titulo), normalizar(g.get("title", "")))
        releases = g.get("releases", [])
        s_alb = max(
            (fuzz.token_set_ratio(normalizar(album), normalizar(rel.get("title", ""))) for rel in releases),
            default=0,
        )
        puntaje = 0.70 * s_tit + 0.30 * s_alb
        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor = g

    if not mejor or mejor_puntaje < 72:
        return None

    isrcs = mejor.get("isrcs") or []
    isrc = isrcs[0].upper() if isrcs else ""
    dur_ms = mejor.get("length")
    duracion = formatear_duracion(dur_ms / 1000) if dur_ms else ""
    anio = ""
    for rel in mejor.get("releases", []):
        fecha = rel.get("date", "")
        if len(fecha) >= 4:
            anio = fecha[:4]
            break

    estado = "AMARILLO_VERIFICAR" if isrc else "ROJO_REVISAR"
    return {
        "estado_qa": estado,
        "puntaje": round(mejor_puntaje, 1),
        "titulo_api": mejor.get("title", ""),
        "album_api": (mejor.get("releases", [{}])[0].get("title", "") if mejor.get("releases") else ""),
        "duracion": duracion,
        "isrc": isrc,
        "anio": anio,
        "fuente": "MusicBrainz API",
    }


def consultar_isrc_directo(isrc: str) -> dict | None:
    """Consulta inversa por código ISRC exacto en Deezer y MusicBrainz como respaldo."""
    codigo = re.sub(r"[^A-Z0-9]", "", str(isrc or "").upper())
    if len(codigo) != 12:
        return None

    # 1. Consulta directa en Deezer (rápida y gratuita, sin clave)
    try:
        r = requests.get(f"https://api.deezer.com/track/isrc:{codigo}", timeout=15)
        time.sleep(0.15)
        if r.ok:
            data = r.json()
            if data and "error" not in data and data.get("title"):
                return {
                    "isrc_consultado": codigo,
                    "titulo_api": data.get("title", ""),
                    "artista_api": data.get("artist", {}).get("name", ""),
                    "album_api": data.get("album", {}).get("title", ""),
                    "duracion_api": formatear_duracion(data.get("duration", 0)),
                    "fuente": "Deezer ISRC",
                }
    except requests.RequestException:
        pass

    # 2. Respaldo en MusicBrainz por ISRC
    try:
        r = requests.get(
            f"https://musicbrainz.org/ws/2/isrc/{codigo}",
            params={"fmt": "json"},
            headers={"User-Agent": USER_AGENT_MB},
            timeout=15,
        )
        time.sleep(1.1)
        if r.ok:
            grabaciones = r.json().get("recordings", [])
            if grabaciones:
                g = grabaciones[0]
                dur_ms = g.get("length")
                return {
                    "isrc_consultado": codigo,
                    "titulo_api": g.get("title", ""),
                    "artista_api": "",
                    "album_api": "",
                    "duracion_api": formatear_duracion(dur_ms / 1000) if dur_ms else "",
                    "fuente": "MusicBrainz ISRC",
                }
    except requests.RequestException:
        pass

    return None


def validar_planilla_fo_a_05(
    ruta_planilla: str | Path,
    ruta_reporte_salida: str | Path | None = None,
    tolerancia_duracion_seg: int = 5,
) -> tuple[pd.DataFrame, Path]:
    """
    Audita una planilla FO-A-05 diligenciada:
    - Verifica cada ISRC directamente contra Deezer/MusicBrainz.
    - Detecta si dos canciones tienen sus códigos ISRC invertidos.
    - Detecta duplicados, códigos no encontrados y diferencias de duración.
    """
    ruta_planilla = Path(ruta_planilla)
    if not ruta_planilla.exists():
        raise FileNotFoundError(f"No se encontró la planilla: {ruta_planilla}")

    wb = openpyxl.load_workbook(str(ruta_planilla), data_only=True)
    ws = wb.active

    album = str(ws["E7"].value or "").strip()
    artista = str(ws["F8"].value or "").strip()

    filas = []
    for r in range(10, ws.max_row + 1):
        val_a = ws.cell(row=r, column=1).value
        if not val_a:
            continue
        texto_a = str(val_a).strip()
        if "AUTORIZACI" in texto_a.upper() and "DATOS" in texto_a.upper():
            break

        m = re.match(r"^(\d+)\.\s*(.+)$", texto_a)
        num = int(m.group(1)) if m else len(filas) + 1
        titulo = m.group(2).strip() if m else texto_a

        filas.append(
            {
                "fila_excel": r,
                "num": num,
                "titulo_planilla": titulo,
                "duracion_planilla": str(ws.cell(row=r, column=6).value or "").strip(),
                "isrc_planilla": str(ws.cell(row=r, column=7).value or "").strip().upper(),
                "anio_planilla": str(ws.cell(row=r, column=9).value or "").strip(),
            }
        )

    conteo_isrc = pd.Series([f["isrc_planilla"] for f in filas if f["isrc_planilla"]]).value_counts().to_dict()

    resultados = []
    print(f"\nAuditando planilla: {ruta_planilla.name}")
    print(f"Álbum: {album} | Artista: {artista} | Pistas detectadas: {len(filas)}\n")

    for f in filas:
        isrc = f["isrc_planilla"]
        print(f"  Fila {f['fila_excel']:02d} | #{f['num']:02d} {f['titulo_planilla']} ({isrc})...", end=" ")

        if not isrc:
            info = None
            estado = "SIN_ISRC"
            similitud = 0.0
            obs = "Celda de ISRC vacía en la planilla."
        else:
            info = consultar_isrc_directo(isrc)
            if not info:
                estado = "ISRC_NO_ENCONTRADO"
                similitud = 0.0
                obs = f"El ISRC {isrc} no devolvió resultados en Deezer ni MusicBrainz."
            else:
                similitud = fuzz.token_set_ratio(
                    normalizar(f["titulo_planilla"]),
                    normalizar(info["titulo_api"]),
                )

                if similitud >= 85:
                    estado = "OK_COINCIDE"
                    obs = "El ISRC corresponde al título declarado."
                else:
                    # Revisar si ese ISRC pertenece en realidad a OTRA fila de la misma planilla
                    mejor_otra = None
                    mejor_puntaje_otra = 0.0
                    for otra in filas:
                        if otra["fila_excel"] == f["fila_excel"]:
                            continue
                        sc = fuzz.token_set_ratio(
                            normalizar(otra["titulo_planilla"]),
                            normalizar(info["titulo_api"]),
                        )
                        if sc > mejor_puntaje_otra:
                            mejor_puntaje_otra = sc
                            mejor_otra = otra

                    if mejor_otra and mejor_puntaje_otra >= 85:
                        estado = "ISRC_INVERTIDO"
                        obs = (
                            f"¡CRUCE DETECTADO! El ISRC {isrc} pertenece realmente a "
                            f"'{info['titulo_api']}' (Fila {mejor_otra['fila_excel']}, Pista #{mejor_otra['num']})."
                        )
                    else:
                        estado = "ISRC_NO_CORRESPONDE"
                        obs = (
                            f"El ISRC {isrc} está registrado para '{info['titulo_api']}' "
                            f"(similitud {similitud:.1f}%)."
                        )

                # Verificar diferencia de duración contra la API
                seg_plan = duracion_a_segundos(f["duracion_planilla"])
                seg_api = duracion_a_segundos(info.get("duracion_api", ""))
                if seg_plan is not None and seg_api is not None:
                    diff_seg = abs(seg_plan - seg_api)
                    if diff_seg > tolerancia_duracion_seg:
                        obs += f" | Diferencia de duración: {diff_seg}s (planilla {f['duracion_planilla']} vs API {info['duracion_api']})."
                        if estado == "OK_COINCIDE":
                            estado = "ALERTA_DURACION"

        if isrc and conteo_isrc.get(isrc, 0) > 1:
            estado = "ISRC_DUPLICADO"
            obs = f"El ISRC {isrc} aparece repetido {conteo_isrc[isrc]} veces en la planilla. " + obs

        print(f"[{estado}]")

        resultados.append(
            {
                "fila_excel": f["fila_excel"],
                "num": f["num"],
                "titulo_planilla": f["titulo_planilla"],
                "isrc_planilla": isrc,
                "duracion_planilla": f["duracion_planilla"],
                "titulo_segun_isrc": info["titulo_api"] if info else "",
                "duracion_segun_isrc": info["duracion_api"] if info else "",
                "similitud_pct": round(similitud, 1),
                "estado_validacion": estado,
                "fuente": info["fuente"] if info else "SIN COINCIDENCIA",
                "observacion": obs,
            }
        )

    df_val = pd.DataFrame(resultados)

    SALIDA_DIR.mkdir(parents=True, exist_ok=True)
    if ruta_reporte_salida is None:
        nombre_limpio = re.sub(r'[\\/*?:"<>|]', "", ruta_planilla.stem)
        ruta_reporte_salida = SALIDA_DIR / f"auditoria_isrc_{nombre_limpio}.xlsx"
    else:
        ruta_reporte_salida = Path(ruta_reporte_salida)

    df_val.to_excel(ruta_reporte_salida, index=False, sheet_name="Auditoria_ISRC")

    # Aplicar formato de colores al reporte de validación
    wb_out = openpyxl.load_workbook(ruta_reporte_salida)
    ws_out = wb_out["Auditoria_ISRC"]
    fills = {
        "OK_COINCIDE": PatternFill("solid", fgColor="D9EAD3"),
        "ALERTA_DURACION": PatternFill("solid", fgColor="FFF2CC"),
        "ISRC_NO_ENCONTRADO": PatternFill("solid", fgColor="FFF2CC"),
        "ISRC_INVERTIDO": PatternFill("solid", fgColor="F4CCCC"),
        "ISRC_NO_CORRESPONDE": PatternFill("solid", fgColor="F4CCCC"),
        "ISRC_DUPLICADO": PatternFill("solid", fgColor="F4CCCC"),
        "SIN_ISRC": PatternFill("solid", fgColor="F4CCCC"),
    }
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    col_estado = None
    for c_idx in range(1, ws_out.max_column + 1):
        celda = ws_out.cell(row=1, column=c_idx)
        celda.fill = header_fill
        celda.font = header_font
        if celda.value == "estado_validacion":
            col_estado = c_idx

    if col_estado:
        for r_idx in range(2, ws_out.max_row + 1):
            est = ws_out.cell(row=r_idx, column=col_estado).value
            fill = fills.get(est)
            if fill:
                for c_idx in range(1, ws_out.max_column + 1):
                    ws_out.cell(row=r_idx, column=c_idx).fill = fill

    for col in ws_out.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws_out.column_dimensions[col[0].column_letter].width = min(max_len + 3, 60)

    wb_out.save(ruta_reporte_salida)

    # Resumen claro en consola
    alertas = df_val[df_val["estado_validacion"] != "OK_COINCIDE"]
    print("\n--- RESUMEN DE AUDITORÍA ---")
    print(df_val["estado_validacion"].value_counts().to_string())
    if not alertas.empty:
        print("\nHallazgos para corregir antes de radicar:")
        for _, row in alertas.iterrows():
            print(f"  - Fila {row['fila_excel']} ({row['titulo_planilla']}): {row['observacion']}")
    else:
        print("\nTodos los códigos ISRC coinciden correctamente con sus canciones.")
    print(f"\nReporte guardado en: {ruta_reporte_salida}")

    return df_val, ruta_reporte_salida


def enriquecer_catalogo(
    datos: dict,
    usar_musicbrainz_respaldo: bool = True,
    callback_progreso: Callable[[int, int, str], None] | None = None,
) -> dict:
    pistas = datos.get("pistas", [])
    total = len(pistas)
    enriquecidas = []

    for idx, p in enumerate(pistas, start=1):
        etiqueta = f"{p['album']} - {p['titulo_declarado']}"
        if callback_progreso:
            callback_progreso(idx, total, etiqueta)

        res = buscar_en_deezer(p["artista"], p["titulo_declarado"], p["album"])

        if usar_musicbrainz_respaldo and (not res or not res.get("isrc") or res["estado_qa"] == "ROJO_REVISAR"):
            res_mb = buscar_en_musicbrainz(p["artista"], p["titulo_declarado"], p["album"])
            if res_mb and (not res or (res_mb.get("isrc") and not res.get("isrc")) or res_mb["puntaje"] > res["puntaje"]):
                res = res_mb

        if not res:
            res = {
                "estado_qa": "ROJO_REVISAR",
                "puntaje": 0.0,
                "titulo_api": "",
                "album_api": "",
                "duracion": "",
                "isrc": "",
                "anio": "",
                "fuente": "SIN COINCIDENCIA",
            }

        registro = {
            **p,
            "titulo_final": res["titulo_api"].upper() if res["estado_qa"] == "VERDE" and res["titulo_api"] else p["titulo_declarado"].upper(),
            "duracion": res["duracion"],
            "isrc": res["isrc"],
            "genero": "VALLENATO",
            "anio": res["anio"],
            "estado_qa": res["estado_qa"],
            "puntaje": res["puntaje"],
            "album_api": res["album_api"],
            "fuente": res["fuente"],
        }
        enriquecidas.append(registro)

    return {
        "socio": datos.get("socio", {}),
        "pendientes": datos.get("pendientes", []),
        "pistas": enriquecidas,
    }


def exportar_reporte_qa(resultado: dict, salida_dir: Path = SALIDA_DIR) -> tuple[Path, Path]:
    salida_dir.mkdir(parents=True, exist_ok=True)
    ruta_json = salida_dir / "02_metadatos_enriquecidos.json"
    ruta_qa = salida_dir / "reporte_qa.xlsx"

    ruta_json.write_text(
        json.dumps(resultado, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    df = pd.DataFrame(resultado["pistas"])
    df.to_excel(ruta_qa, index=False, sheet_name="QA_Pistas")

    wb = openpyxl.load_workbook(ruta_qa)
    ws = wb["QA_Pistas"]

    fills = {
        "VERDE": PatternFill("solid", fgColor="D9EAD3"),
        "AMARILLO_VERIFICAR": PatternFill("solid", fgColor="FFF2CC"),
        "ROJO_REVISAR": PatternFill("solid", fgColor="F4CCCC"),
    }
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    col_estado = None
    for col_idx in range(1, ws.max_column + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.fill = header_fill
        celda.font = header_font
        if celda.value == "estado_qa":
            col_estado = col_idx

    if col_estado:
        for row_idx in range(2, ws.max_row + 1):
            estado = ws.cell(row=row_idx, column=col_estado).value
            fill = fills.get(estado)
            if fill:
                for col_idx in range(1, ws.max_column + 1):
                    ws.cell(row=row_idx, column=col_idx).fill = fill

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 3, 45)

    ws_socio = wb.create_sheet("Datos_Socio")
    ws_socio.append(["Campo", "Valor"])
    for k, v in resultado.get("socio", {}).items():
        ws_socio.append([k, v])

    wb.save(ruta_qa)
    return ruta_json, ruta_qa


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Busca metadatos ISRC para el catálogo o audita una planilla FO-A-05 existente."
    )
    parser.add_argument(
        "--validar-planilla",
        type=str,
        help="Ruta a un archivo Excel FO-A-05 ya diligenciado para validar sus códigos ISRC.",
    )
    args = parser.parse_args()

    if args.validar_planilla:
        validar_planilla_fo_a_05(args.validar_planilla)
    else:
        if not ENTRADA_JSON.exists():
            raise FileNotFoundError(
                "Ejecuta primero 01_parse_docx.py o usa --validar-planilla para auditar un Excel existente."
            )

        datos_base = json.loads(ENTRADA_JSON.read_text(encoding="utf-8"))

        def mostrar_progreso(actual: int, total: int, texto: str):
            print(f"[{actual:03d}/{total:03d}] Consultando: {texto}")

        resultado = enriquecer_catalogo(
            datos_base,
            usar_musicbrainz_respaldo=True,
            callback_progreso=mostrar_progreso,
        )
        ruta_json, ruta_qa = exportar_reporte_qa(resultado)

        conteo = pd.Series([p["estado_qa"] for p in resultado["pistas"]]).value_counts().to_dict()
        print("\nResumen QA:", conteo)
        print(f"Revisa y corrige filas amarillas/rojas en: {ruta_qa}")