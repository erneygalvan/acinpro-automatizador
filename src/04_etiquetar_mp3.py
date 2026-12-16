import io
import re
import shutil
import unicodedata
from pathlib import Path

from mutagen.id3 import (
    APIC,
    COMM,
    ID3,
    ID3NoHeaderError,
    TALB,
    TCON,
    TDRC,
    TIT2,
    TPE1,
    TRCK,
    TSRC,
)
from mutagen.mp3 import MP3
import pandas as pd
from rapidfuzz import fuzz
import requests

try:
    from PIL import Image
    PIL_DISPONIBLE = True
except ImportError:
    PIL_DISPONIBLE = False

try:
    from ytmusicapi import YTMusic
    YTMUSIC_DISPONIBLE = True
except ImportError:
    YTMUSIC_DISPONIBLE = False

import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
AUDIOS_ORIGEN = BASE_DIR / "audios_origen"
SALIDA_DIR = BASE_DIR / "salida"
REPORTE_QA = SALIDA_DIR / "reporte_qa.xlsx"
AUDIOS_SALIDA = SALIDA_DIR / "audios_etiquetados"
CACHE_CARATULAS_DIR = SALIDA_DIR / "caratulas_cache"

_YTM_CARATULA_CLIENT = None

# Catálogo base para priorizar SIEMPRE al cantante primero sobre acordeoneros o instrumentistas
CANTANTES_PRIORITARIOS = {
    "FARID ORTIZ",
    "EL GRAN MARTIN ELIAS",
    "MARTIN ELIAS",
    "PONCHO ZULETA",
    "DIEGO DAZA",
    "ERNESTO MENDOZA",
    "LUCHO FLOREZ",
    "BENNY CHARRIS",
    "TOÑO MERIÑO",
    "HENRY SANTANA Y SUS INVITADOS",
    "ZONA 8 R",
    "ZONA 8",
    "DIOMEDES DIAZ",
    "JORGE OÑATE",
    "IVAN VILLAZON",
    "RAFAEL OROZCO",
    "SILVESTRE DANGOND",
    "PETER MANJARRES",
    "BETO ZABALETA",
    "ELDER DAYAN",
    "ELDER DAYAN DIAZ",
    "JEAN CARLOS CENTENO",
    "JORGE CELEDON",
    "FELIPE PELAEZ",
    "RAFA PEREZ",
    "CHURO DIAZ",
    "MONO ZABALETA",
    "ANA DEL CASTILLO",
}

ACORDEONEROS_O_INSTRUMENTISTAS = {
    "ROLANDO OCHOA",
    "JADER DURAN",
    "ANUAR GARCIA",
    "OSCAR CORREA",
    "FRANCISCO SANCHEZ",
    "MARCOS JIMENEZ",
    "MARTIN CARMONA",
    "JUANMADRUMS",
    "JUANMA DRUMS",
    "JUANCHO DE LA ESPRIELLA",
    "SERGIO LUIS RODRIGUEZ",
    "LUCAS DANGOND",
    "ALVARO LOPEZ",
    "COCHA MOLINA",
    "GONZALO ARTURO MOLINA",
    "SAUL LALLEMAND",
    "OMAR GELES",
    "FRANCO ARGUELLES",
    "CARLOS RUEDA",
    "RUBEN LALLEMAND",
}


def normalizar_texto(texto: str) -> str:
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", str(texto or ""))
        if unicodedata.category(c) != "Mn"
    )
    limpio = "".join(ch if ch.isalnum() or ch.isspace() else " " for ch in sin_tildes.lower())
    return " ".join(limpio.split())


def _clave_persona(texto: str) -> str:
    return normalizar_texto(texto).upper()


CANT_NORM = {_clave_persona(x) for x in CANTANTES_PRIORITARIOS}
ACORD_NORM = {_clave_persona(x) for x in ACORDEONEROS_O_INSTRUMENTISTAS}


def limpiar_nombre_archivo(texto: str) -> str:
    limpio = re.sub(r'[\\/*?:"<>|]', "", str(texto or ""))
    return re.sub(r"\s+", " ", limpio).strip()


def construir_etiqueta_cancion(
    num_pista: int | str,
    artista: str,
    titulo: str,
    incluir_feat_en_interpretes: bool = True,
) -> tuple[str, str, str]:
    """
    Construye el nombre estándar ACINPRO/archivo y etiquetas:
      - interpretes_mayus: Intérpretes en MAYÚSCULAS priorizando al cantante primero.
      - titulo_mayus: Nombre de la canción en MAYÚSCULAS.
      - etiqueta_completa: '{num}. {INTERPRETES} - {NOMBRE_CANCION}'
        Ejemplo: '2. FARID ORTIZ, JADER DURAN - ESTE AMOR ME MOTIVA'
    """
    num_str = str(num_pista or "").replace(".0", "").strip()
    art_raw = str(artista or "").strip().upper()
    tit_raw = str(titulo or "").strip().upper()

    feats = []
    tit_limpio = tit_raw
    m_feat = re.search(r"\s+(?:FEAT\.?|FT\.?)\s+(.+)$", tit_raw, flags=re.IGNORECASE)
    if m_feat and incluir_feat_en_interpretes:
        bloque_feat = m_feat.group(1).strip(" ()-")
        feats = [x.strip() for x in re.split(r"[,&/]", bloque_feat) if x.strip()]
        tit_limpio = tit_raw[: m_feat.start()].strip(" -")

    base_list = [x.strip() for x in re.split(r"[,/]", art_raw) if x.strip()]

    todos = []
    vistos = set()
    for nombre in base_list + feats:
        clave = _clave_persona(nombre)
        if clave and clave not in vistos:
            vistos.add(clave)
            todos.append(re.sub(r"\s+", " ", nombre).strip().upper())

    def _prioridad(nombre: str) -> int:
        clave = _clave_persona(nombre)
        if clave in CANT_NORM:
            return 0
        if clave in ACORD_NORM:
            return 2
        return 1

    ordenados = sorted(todos, key=_prioridad)
    interpretes_mayus = ", ".join(ordenados)
    prefijo = f"{num_str}. " if num_str else ""
    etiqueta_completa = f"{prefijo}{interpretes_mayus} - {tit_limpio}"
    return interpretes_mayus, tit_limpio, etiqueta_completa


def duracion_str_a_segundos(dur_str: str) -> int | None:
    m = re.match(r"^(\d+):(\d{2})$", str(dur_str or "").strip())
    if not m:
        return None
    return int(m.group(1)) * 60 + int(m.group(2))


def segundos_a_str(segundos: float) -> str:
    total = int(round(segundos))
    return f"{total // 60}:{total % 60:02d}"


def _obtener_ytmusic():
    global _YTM_CARATULA_CLIENT
    if not YTMUSIC_DISPONIBLE:
        return None
    if _YTM_CARATULA_CLIENT is None:
        try:
            _YTM_CARATULA_CLIENT = YTMusic()
        except Exception:
            return None
    return _YTM_CARATULA_CLIENT


def _normalizar_caratula_jpg(raw_bytes: bytes, max_px: int = 600) -> tuple[bytes, str] | tuple[None, None]:
    """
    Convierte cualquier imagen (WebP, PNG o miniatura rectangular 16:9 de YouTube)
    a una portada cuadrada JPG estándar (máx. 600x600 px) compatible con ID3v2.3 (APIC).
    """
    if not raw_bytes:
        return None, None

    if PIL_DISPONIBLE:
        try:
            with Image.open(io.BytesIO(raw_bytes)) as img:
                w, h = img.size
                if w != h:
                    lado = min(w, h)
                    izq = (w - lado) // 2
                    sup = (h - lado) // 2
                    img = img.crop((izq, sup, izq + lado, sup + lado))
                img = img.convert("RGB")
                img.thumbnail((max_px, max_px), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                img.save(buf, format="JPEG", quality=88, optimize=True)
                return buf.getvalue(), "image/jpeg"
        except Exception:
            return None, None

    # Respaldo sin Pillow: aceptar JPEG o PNG nativos
    if raw_bytes.startswith(b"\xff\xd8"):
        return raw_bytes, "image/jpeg"
    if raw_bytes.startswith(b"\x89PNG"):
        return raw_bytes, "image/png"
    return None, None


def _descargar_imagen_url(url: str) -> bytes | None:
    if not url or not str(url).startswith("http"):
        return None
    try:
        r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        if r.ok and r.content and len(r.content) > 1024:
            return r.content
    except requests.RequestException:
        return None
    return None


def _es_caratula_cuadrada_oficial(url: str) -> bool:
    u = str(url or "").lower()
    return any(dom in u for dom in ("dzcdn.net", "lh3.googleusercontent.com", "i.scdn.co", "mzstatic.com"))


def _buscar_url_caratula_deezer(pista: dict) -> str | None:
    """Busca la carátula oficial 500x500 JPG en Deezer por ISRC o por Artista + Álbum/Título."""
    isrc = re.sub(r"[^A-Z0-9]", "", str(pista.get("isrc") or "").upper())
    if len(isrc) == 12:
        try:
            r = requests.get(f"https://api.deezer.com/track/isrc:{isrc}", timeout=12)
            if r.ok:
                data = r.json()
                alb = data.get("album") or {}
                url = alb.get("cover_big") or alb.get("cover_medium") or alb.get("cover_xl")
                if url:
                    return url
        except requests.RequestException:
            pass

    artista = str(pista.get("artista") or "").split(",")[0].strip()
    album = str(pista.get("album") or "").strip()
    titulo = str(pista.get("titulo_final") or pista.get("titulo_declarado") or "").strip()

    consultas = []
    if artista and album:
        consultas.append(("https://api.deezer.com/search/album", f"{artista} {album}"))
    if artista and titulo:
        consultas.append(("https://api.deezer.com/search", f"{artista} {titulo}"))

    for endpoint, q in consultas:
        try:
            r = requests.get(endpoint, params={"q": q, "limit": 3}, timeout=12)
            if not r.ok:
                continue
            items = r.json().get("data") or []
            if not items:
                continue
            cand = items[0]
            if endpoint.endswith("/album"):
                url = cand.get("cover_big") or cand.get("cover_medium") or cand.get("cover_xl")
            else:
                alb = cand.get("album") or {}
                url = alb.get("cover_big") or alb.get("cover_medium") or alb.get("cover_xl")
            if url:
                return url
        except requests.RequestException:
            continue

    return None


def _buscar_url_caratula_ytmusic(pista: dict) -> str | None:
    """Busca la portada cuadrada de mayor resolución en YouTube Music."""
    ytm = _obtener_ytmusic()
    if ytm is None:
        return None

    artista = str(pista.get("artista") or "").split(",")[0].strip()
    titulo = str(pista.get("titulo_final") or pista.get("titulo_declarado") or "").strip()
    album = str(pista.get("album") or "").strip()

    for filtro, q in (("albums", f"{artista} {album}".strip()), ("songs", f"{artista} {titulo}".strip())):
        if not q:
            continue
        try:
            resultados = ytm.search(q, filter=filtro, limit=3) or []
            for item in resultados:
                thumbs = item.get("thumbnails") or []
                if thumbs:
                    url = thumbs[-1].get("url", "")
                    if url:
                        return re.sub(r"=w\d+-h\d+", "=w600-h600", url)
        except Exception:
            continue
    return None


def obtener_caratula_bytes(
    pista: dict,
    url_caratula: str | None = None,
    usar_cache: bool = True,
) -> tuple[bytes, str] | tuple[None, None]:
    """
    Obtiene la carátula JPG del álbum usando caché local por álbum en salida/caratulas_cache/
    para descargarla una sola vez por producción.
    """
    album = str(pista.get("album") or "").strip()
    artista_base = str(pista.get("artista") or "").split(",")[0].strip()
    clave_cache = limpiar_nombre_archivo(f"{artista_base}__{album}").upper()
    ruta_cache = CACHE_CARATULAS_DIR / f"{clave_cache}.jpg" if clave_cache else None

    if usar_cache and ruta_cache and ruta_cache.exists():
        try:
            return ruta_cache.read_bytes(), "image/jpeg"
        except OSError:
            pass

    url_candidata = url_caratula or pista.get("caratula_url") or ""
    urls_a_intentar = []

    if url_candidata and _es_caratula_cuadrada_oficial(url_candidata):
        urls_a_intentar.append(url_candidata)

    url_dz = _buscar_url_caratula_deezer(pista)
    if url_dz:
        urls_a_intentar.append(url_dz)

    url_ytm = _buscar_url_caratula_ytmusic(pista)
    if url_ytm:
        urls_a_intentar.append(url_ytm)

    if url_candidata and url_candidata not in urls_a_intentar:
        urls_a_intentar.append(url_candidata)

    for url in urls_a_intentar:
        raw = _descargar_imagen_url(url)
        if not raw:
            continue
        img_bytes, mime = _normalizar_caratula_jpg(raw, max_px=600)
        if img_bytes and mime:
            if usar_cache and ruta_cache and mime == "image/jpeg":
                try:
                    CACHE_CARATULAS_DIR.mkdir(parents=True, exist_ok=True)
                    ruta_cache.write_bytes(img_bytes)
                except OSError:
                    pass
            return img_bytes, mime

    return None, None


def escribir_etiquetas_id3(
    ruta_mp3: Path,
    pista: dict,
    usar_nombre_completo_en_tit2: bool = True,
    incrustar_caratula: bool = True,
    url_caratula: str | None = None,
) -> tuple[float, str]:
    """
    Incrusta metadatos ID3v2.3 completos (incluyendo ISRC en TSRC, participación en COMM
    y carátula del álbum JPG como etiqueta APIC Front Cover) y devuelve (duracion_real_seg, etiqueta_completa).
    """
    audio = MP3(str(ruta_mp3))
    duracion_real = float(audio.info.length)

    try:
        tags = ID3(str(ruta_mp3))
    except ID3NoHeaderError:
        tags = ID3()

    num = str(pista.get("num_declarado", "")).replace(".0", "").strip()
    artista_orig = str(pista.get("artista", "")).strip()
    titulo_orig = str(pista.get("titulo_final") or pista.get("titulo_declarado", "")).strip()
    album = str(pista.get("album", "")).strip().upper()
    anio = str(pista.get("anio", "")).replace(".0", "").strip()
    genero = str(pista.get("genero") or "VALLENATO").strip().upper()
    isrc = str(pista.get("isrc", "")).strip().upper()
    instrumento = str(pista.get("instrumento", "")).strip().upper()

    interpretes_mayus, titulo_mayus, etiqueta_completa = construir_etiqueta_cancion(
        num_pista=num,
        artista=artista_orig,
        titulo=titulo_orig,
    )

    tags["TIT2"] = TIT2(encoding=3, text=etiqueta_completa if usar_nombre_completo_en_tit2 else titulo_mayus)
    tags["TPE1"] = TPE1(encoding=3, text=interpretes_mayus)
    tags["TALB"] = TALB(encoding=3, text=album)
    tags["TCON"] = TCON(encoding=3, text=genero)
    if anio:
        tags["TDRC"] = TDRC(encoding=3, text=anio)
    if num:
        tags["TRCK"] = TRCK(encoding=3, text=num)
    if isrc:
        tags["TSRC"] = TSRC(encoding=3, text=isrc)
    if instrumento:
        tags["COMM"] = COMM(
            encoding=3,
            lang="spa",
            desc="Participacion",
            text=f"PARTICIPACION EN EL FONOGRAMA: {instrumento}",
        )

    # Incrustar portada del álbum como etiqueta APIC (type=3: Cover front)
    if incrustar_caratula:
        img_bytes, mime = obtener_caratula_bytes(pista, url_caratula=url_caratula)
        if img_bytes and mime:
            tags.delall("APIC")
            tags.add(
                APIC(
                    encoding=3,
                    mime=mime,
                    type=3,
                    desc="Portada del album",
                    data=img_bytes,
                )
            )

    tags.save(str(ruta_mp3), v2_version=3)
    return duracion_real, etiqueta_completa


def tiene_caratula_apic(ruta_mp3: Path) -> bool:
    try:
        tags = ID3(str(ruta_mp3))
        return len(tags.getall("APIC")) > 0
    except Exception:
        return False


def procesar_audios_mp3(
    carpeta_origen: Path = AUDIOS_ORIGEN,
    carpeta_salida: Path = AUDIOS_SALIDA,
    ruta_qa: Path = REPORTE_QA,
    tolerancia_seg: int = 5,
    separar_carpetas_por_participacion: bool = True,
    incrustar_caratula: bool = True,
) -> tuple[pd.DataFrame, Path]:
    if not ruta_qa.exists():
        raise FileNotFoundError(f"No se encontró el archivo QA en: {ruta_qa}")

    df = pd.read_excel(ruta_qa, sheet_name="QA_Pistas", dtype=str).fillna("")
    archivos_mp3 = list(carpeta_origen.rglob("*.mp3"))
    registros_auditoria = []

    for _, fila in df.iterrows():
        pista = fila.to_dict()
        album = pista["album"]
        instrumento = str(pista.get("instrumento", "")).strip().upper() or "GENERAL"
        titulo = pista.get("titulo_final") or pista["titulo_declarado"]
        objetivo_norm = normalizar_texto(titulo)
        album_norm = normalizar_texto(album)

        mejor_archivo = None
        mejor_puntaje = 0.0

        for mp3_path in archivos_mp3:
            nombre_norm = normalizar_texto(mp3_path.stem)
            carpeta_norm = normalizar_texto(mp3_path.parent.name)
            s_tit = fuzz.token_set_ratio(objetivo_norm, nombre_norm)
            bono_carpeta = 15 if album_norm and fuzz.partial_ratio(album_norm, carpeta_norm) >= 80 else 0
            puntaje = min(100.0, s_tit + bono_carpeta)
            if puntaje > mejor_puntaje:
                mejor_puntaje = puntaje
                mejor_archivo = mp3_path

        _, _, etiqueta_esperada = construir_etiqueta_cancion(
            pista.get("num_declarado", ""),
            pista.get("artista", ""),
            titulo,
        )

        if not mejor_archivo or mejor_puntaje < 78:
            registros_auditoria.append(
                {
                    "album": album,
                    "participacion": instrumento,
                    "num_declarado": pista["num_declarado"],
                    "nombre_etiquetado": etiqueta_esperada,
                    "caratula_apic": "NO",
                    "estado_mp3": "FALTANTE",
                    "archivo_origen": "",
                    "archivo_destino": "",
                    "duracion_planilla": pista.get("duracion", ""),
                    "duracion_mp3": "",
                    "diferencia_seg": "",
                    "observacion": "No se encontró MP3 coincidente en audios_origen",
                }
            )
            continue

        carpeta_nombre = (
            limpiar_nombre_archivo(f"{album} - {instrumento}")
            if separar_carpetas_por_participacion
            else limpiar_nombre_archivo(album)
        )
        carpeta_album_out = carpeta_salida / carpeta_nombre
        carpeta_album_out.mkdir(parents=True, exist_ok=True)

        nombre_archivo_mp3 = f"{limpiar_nombre_archivo(etiqueta_esperada)}.mp3"
        destino = carpeta_album_out / nombre_archivo_mp3

        shutil.copy2(mejor_archivo, destino)
        dur_real, etiqueta_final = escribir_etiquetas_id3(
            destino,
            pista,
            incrustar_caratula=incrustar_caratula,
        )
        con_caratula = tiene_caratula_apic(destino)

        dur_planilla_seg = duracion_str_a_segundos(pista.get("duracion", ""))
        diff = abs(round(dur_real) - dur_planilla_seg) if dur_planilla_seg is not None else None

        if diff is not None and diff > tolerancia_seg:
            estado_mp3 = "ALERTA_DURACION"
            obs = f"Diferencia de {diff}s entre planilla y MP3 (verificar versión/intro)"
        else:
            estado_mp3 = "OK_ETIQUETADO"
            obs = (
                "Etiquetas ID3v2.3 + ISRC + portada APIC aplicadas"
                if con_caratula
                else "Etiquetas ID3v2.3 + ISRC aplicadas (sin portada disponible)"
            )

        registros_auditoria.append(
            {
                "album": album,
                "participacion": instrumento,
                "num_declarado": pista["num_declarado"],
                "nombre_etiquetado": etiqueta_final,
                "caratula_apic": "SI" if con_caratula else "NO",
                "estado_mp3": estado_mp3,
                "archivo_origen": str(mejor_archivo.relative_to(carpeta_origen)),
                "archivo_destino": str(destino.relative_to(carpeta_salida)),
                "duracion_planilla": pista.get("duracion", ""),
                "duracion_mp3": segundos_a_str(dur_real),
                "diferencia_seg": diff if diff is not None else "N/A",
                "observacion": obs,
            }
        )

    df_aud = pd.DataFrame(registros_auditoria)
    ruta_reporte = SALIDA_DIR / "reporte_auditoria_mp3.xlsx"
    df_aud.to_excel(ruta_reporte, index=False)
    return df_aud, ruta_reporte


if __name__ == "__main__":
    if not AUDIOS_ORIGEN.exists():
        AUDIOS_ORIGEN.mkdir(parents=True, exist_ok=True)
        print(f"Se creó {AUDIOS_ORIGEN}. Coloca los MP3 allí o usa 06_youtube_a_mp3.py.")
    else:
        df_res, reporte = procesar_audios_mp3()
        print("Resumen auditoría MP3:", df_res["estado_mp3"].value_counts().to_dict())
        print("Portadas APIC incrustadas:", df_res["caratula_apic"].value_counts().to_dict())
        print(f"Reporte guardado en: {reporte}")