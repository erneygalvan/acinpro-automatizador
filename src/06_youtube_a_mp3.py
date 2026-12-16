import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import hashlib
import importlib.util
import re
import shutil
import time
import unicodedata
from pathlib import Path
from typing import Callable

import pandas as pd
from rapidfuzz import fuzz
import requests
import yt_dlp

# Soporte opcional de YouTube Music (Art Tracks oficiales de estudio sin intros de video)
try:
    from ytmusicapi import YTMusic
    YTMUSIC_DISPONIBLE = True
except ImportError:
    YTMUSIC_DISPONIBLE = False

SRC_DIR = Path(__file__).resolve().parent
import os
BASE_DIR = Path(os.environ['ACINPRO_WORK_DIR']) if os.environ.get('ACINPRO_WORK_DIR') else Path(__file__).resolve().parent.parent
SALIDA_DIR = BASE_DIR / "salida"
REPORTE_QA = SALIDA_DIR / "reporte_qa.xlsx"
AUDIOS_SALIDA = SALIDA_DIR / "audios_etiquetados"
REPORTE_YT = SALIDA_DIR / "reporte_youtube_links.xlsx"
REPORTE_YT_APROBADAS = SALIDA_DIR / "reporte_youtube_aprobadas.xlsx"
PREVIEW_CACHE_DIR = SALIDA_DIR / "preview_cache"

# Umbrales estrictos anti-coladas
UMBRAL_TITULO_MIN = 70.0       # Piso obligatorio de similitud de título
UMBRAL_ARTISTA_MIN = 65.0      # Piso obligatorio de similitud de artista
UMBRAL_AUTO_APROBAR = 85.0     # Coincidencia estricta (artista >= 85% Y título >= 85%) para auto-aprobar
DURACION_MIN_SEG = 90          # Descarta previews de 30s de SoundCloud y YouTube Shorts (< 1:30)
DURACION_MAX_SEG = 570         # Descarta podcasts, bodas y mixes completos (> 9:30), salvo mosaicos/DVD

ARTISTAS_INVALIDOS = (
    "NO VISIBLE",
    "POR DEFINIR",
    "DESCONOCIDO",
    "SIN ARTISTA",
    "N/A",
    "PENDIENTE",
)

STOPWORDS_ARTISTA = {
    "DE", "DEL", "LA", "LAS", "LOS", "EL", "Y", "E", "CON",
    "SU", "SUS", "FEAT", "FT", "TOPIC", "OFICIAL", "OFFICIAL",
}

_YTM_CLIENT = None


def _obtener_cliente_ytmusic():
    global _YTM_CLIENT
    if not YTMUSIC_DISPONIBLE:
        return None
    if _YTM_CLIENT is None:
        try:
            _YTM_CLIENT = YTMusic()
        except Exception:
            return None
    return _YTM_CLIENT


def _cargar_mod_mp3():
    ruta = SRC_DIR / "04_etiquetar_mp3.py"
    spec = importlib.util.spec_from_file_location("mod_mp3_yt", str(ruta))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def obtener_ruta_ffmpeg() -> str | None:
    """Detecta FFmpeg instalado en Windows o usa el binario incluido en imageio-ffmpeg."""
    ruta_sistema = shutil.which("ffmpeg")
    if ruta_sistema:
        return ruta_sistema
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except ImportError:
        return None


def _norm_simple(texto: str) -> str:
    sin_tildes = "".join(
        c for c in unicodedata.normalize("NFD", str(texto or ""))
        if unicodedata.category(c) != "Mn"
    )
    limpio = "".join(ch if ch.isalnum() or ch.isspace() else " " for ch in sin_tildes.lower())
    return " ".join(limpio.split())


def es_artista_invalido(artista: str) -> bool:
    txt = _norm_simple(artista).upper()
    if len(txt) < 3:
        return True
    return any(inv in txt for inv in ARTISTAS_INVALIDOS)


def _duracion_ytmusic_a_seg(dur_texto: str) -> int | None:
    partes = str(dur_texto or "").strip().split(":")
    try:
        if len(partes) == 2:
            return int(partes[0]) * 60 + int(partes[1])
        if len(partes) == 3:
            return int(partes[0]) * 3600 + int(partes[1]) * 60 + int(partes[2])
    except ValueError:
        return None
    return None


def _extraer_mejor_thumb(item: dict) -> str:
    thumbs = item.get("thumbnails") or []
    if thumbs and isinstance(thumbs, list):
        url = str(thumbs[-1].get("url") or "")
        if url:
            return re.sub(r"=w\d+-h\d+", "=w600-h600", url)
    return str(item.get("thumbnail") or "")


def extraer_youtube_id(url: str) -> str | None:
    """Extrae el ID de 11 caracteres de enlaces de YouTube o YouTube Music."""
    u = str(url or "").strip()
    m = re.search(
        r"(?:youtube\.com/watch\?.*v=|music\.youtube\.com/watch\?.*v=|youtu\.be/|youtube\.com/embed/|youtube\.com/shorts/)([A-Za-z0-9_-]{11})",
        u,
    )
    return m.group(1) if m else None


def _similitud_token_nombre(tok: str, cand_tok: str) -> float:
    r = fuzz.ratio(tok, cand_tok)
    if len(tok) >= 4 and len(cand_tok) >= 4 and (cand_tok.startswith(tok) or tok.startswith(cand_tok)):
        return max(r, 90.0)
    return r


def calcular_similitud_artista_estricta(artista_objetivo: str, candidato_texto: str) -> float:
    """
    Evalúa la coincidencia real de artista evitando falsos positivos por apellido suelto
    (ej. 'Jairo Serrano' vs 'Irma Serrano' o 'Javier Fernández' vs 'Vicente Fernández').
    """
    cand_norm = _norm_simple(candidato_texto)
    if not cand_norm:
        return 0.0

    partes_art = [p.strip() for p in re.split(r"[,&/]", str(artista_objetivo or "")) if p.strip()]
    if not partes_art:
        return 0.0

    cand_tokens = [t for t in cand_norm.split() if len(t) >= 2]
    mejor_score = 0.0

    for art in partes_art:
        art_sin_apodo = re.sub(r'"[^"]*"|\'[^\']*\'|\([^)]*\)', " ", art)
        art_norm = _norm_simple(art_sin_apodo) or _norm_simple(art)
        if not art_norm:
            continue

        tokens = [t for t in art_norm.split() if t.upper() not in STOPWORDS_ARTISTA and len(t) >= 2]
        if not tokens:
            continue

        if art_norm in cand_norm:
            return 100.0

        hits = [max((_similitud_token_nombre(tok, ct) for ct in cand_tokens), default=0.0) for tok in tokens]
        if len(tokens) == 1:
            score = hits[0]
        else:
            tokens_ok = sum(1 for h in hits if h >= 82.0)
            promedio = sum(hits) / len(hits)
            minimo = min(hits)
            if tokens_ok >= 2:
                score = 0.65 * promedio + 0.35 * minimo
            elif tokens_ok == 1:
                score = min(45.0, promedio * 0.55)
            else:
                score = min(35.0, promedio * 0.50)

        if score > mejor_score:
            mejor_score = score

    return round(mejor_score, 1)


def calcular_similitud_titulo_estricta(titulo_objetivo: str, candidato_titulo: str, artista_objetivo: str = "") -> float:
    """
    Calcula la similitud de título quitando el nombre del artista y ruidos ('video oficial', 'audio')
    para evitar que la coincidencia del artista infle falsamente el puntaje del título.
    """
    tit_obj = _norm_simple(titulo_objetivo)
    cand = _norm_simple(candidato_titulo)
    if not tit_obj or not cand:
        return 0.0

    ruido_re = r"\b(video oficial|audio oficial|official video|official audio|lyric video|letra|hd|4k|en vivo|live|cd \d{4}|autor\b.*$)\b"
    cand_limpio = re.sub(ruido_re, " ", cand).strip()

    for parte in re.split(r"[,&/]", str(artista_objetivo or "")):
        p_norm = _norm_simple(re.sub(r'"[^"]*"|\([^)]*\)', " ", parte))
        if p_norm and len(p_norm) >= 4:
            cand_limpio = cand_limpio.replace(p_norm, " ")
    cand_limpio = " ".join(cand_limpio.split()) or cand

    s_full = fuzz.token_set_ratio(tit_obj, cand_limpio)
    s_sort = fuzz.token_sort_ratio(tit_obj, cand_limpio)
    s_part = fuzz.partial_ratio(tit_obj, cand_limpio)

    if len(tit_obj.split()) <= 2:
        score = 0.55 * s_sort + 0.45 * s_full
    else:
        score = 0.50 * s_full + 0.35 * s_sort + 0.15 * s_part

    return round(min(100.0, score), 1)


def _duracion_valida(dur_seg: int | float | None, album: str = "", titulo: str = "", tipo: str = "") -> tuple[bool, str]:
    """Descarta previews de 30s, shorts y videos larguísimos (mixes/podcasts)."""
    if dur_seg is None:
        return True, ""
    try:
        seg = int(round(float(dur_seg)))
    except (TypeError, ValueError):
        return True, ""

    if seg < DURACION_MIN_SEG:
        return False, f"Duración muy corta ({seg}s < {DURACION_MIN_SEG}s, posible preview/short)"

    es_especial = any(k in f"{album} {titulo} {tipo}".lower() for k in ("mosaico", "popurri", "popurrí", "medley", "mix"))
    tope = 900 if es_especial else DURACION_MAX_SEG
    if seg > tope:
        return False, f"Duración excesiva ({seg // 60}:{seg % 60:02d}, posible álbum completo/podcast)"
    return True, ""


def clasificar_resultado(
    score_titulo: float,
    score_artista: float,
    fuente_audio: str,
    diff_seg: int | None,
    estado_qa: str = "",
    tiene_url: bool = True,
) -> tuple[str, bool]:
    """
    Clasificación y auto-aprobación estricta:
      - 🟢 ALTA (aprobar=True): ISRC verificado (no ROJO_REVISAR) O artista >= 85% Y título >= 85% sin alertas de duración.
      - 🟡 MEDIA (aprobar=False): pasó el doble candado (>= 70 título y >= 65 artista), pendiente de pre-escucha.
      - 🔴 REVISAR (aprobar=False): coincidencia débil o alerta de duración.
      - ⚫ NO ENCONTRADO (aprobar=False): sin enlace válido.
    """
    if not tiene_url:
        return "⚫ NO ENCONTRADO", False

    if diff_seg is not None and diff_seg > 15:
        return "🔴 REVISAR (DURACIÓN)", False

    if (
        "ISRC" in str(fuente_audio).upper()
        and str(estado_qa).upper() != "ROJO_REVISAR"
        and score_titulo >= 75.0
    ):
        return "🟢 ALTA", True

    if score_titulo >= UMBRAL_AUTO_APROBAR and score_artista >= UMBRAL_AUTO_APROBAR:
        return "🟢 ALTA", True

    if score_titulo >= UMBRAL_TITULO_MIN and score_artista >= UMBRAL_ARTISTA_MIN:
        return "🟡 MEDIA", False

    return "🔴 REVISAR", False


def resolver_enlace_spotify_o_deezer(url: str) -> dict | None:
    """Extrae metadatos + ISRC + carátula de un enlace de Spotify o Deezer."""
    url = str(url or "").strip()

    m_dz = re.search(r"deezer\.com/(?:[a-z]{2}/)?track/(\d+)", url, re.IGNORECASE)
    if m_dz:
        track_id = m_dz.group(1)
        try:
            r = requests.get(f"https://api.deezer.com/track/{track_id}", timeout=15)
            if r.ok:
                data = r.json()
                if data and "error" not in data:
                    dur_seg = data.get("duration", 0)
                    alb = data.get("album") or {}
                    return {
                        "origen": "Deezer URL",
                        "titulo": data.get("title", ""),
                        "artista": data.get("artist", {}).get("name", ""),
                        "album": alb.get("title", ""),
                        "isrc": (data.get("isrc") or "").upper(),
                        "duracion": f"{dur_seg // 60}:{dur_seg % 60:02d}" if dur_seg else "",
                        "caratula_url": alb.get("cover_big") or alb.get("cover_medium") or "",
                        "preview_mp3": data.get("preview", ""),
                    }
        except requests.RequestException:
            return None

    if "open.spotify.com" in url.lower() and "/track/" in url.lower():
        try:
            r = requests.get("https://open.spotify.com/oembed", params={"url": url}, timeout=15)
            oembed_data = r.json() if r.ok else {}
            titulo_sp = oembed_data.get("title", "")
            caratula_sp = oembed_data.get("thumbnail_url", "")
            artista_sp = ""

            page = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
            if page.ok:
                m_desc = re.search(
                    r'<meta\s+property="og:description"\s+content="([^"]+)"',
                    page.text,
                    re.IGNORECASE,
                )
                if m_desc:
                    partes = [p.strip() for p in m_desc.group(1).split("·")]
                    if partes:
                        artista_sp = re.sub(r"^.*Spotify\.\s*", "", partes[0]).strip()

            isrc_dz, dur_dz, album_dz, caratula_dz, preview_dz = "", "", "", "", ""
            if titulo_sp:
                q_dz = f"{artista_sp} {titulo_sp}".strip()
                rdz = requests.get("https://api.deezer.com/search", params={"q": q_dz, "limit": 3}, timeout=15)
                if rdz.ok and rdz.json().get("data"):
                    cand = rdz.json()["data"][0]
                    tdet = requests.get(f"https://api.deezer.com/track/{cand['id']}", timeout=15).json()
                    alb = tdet.get("album") or {}
                    isrc_dz = (tdet.get("isrc") or "").upper()
                    dseg = tdet.get("duration", 0)
                    dur_dz = f"{dseg // 60}:{dseg % 60:02d}" if dseg else ""
                    album_dz = alb.get("title", "")
                    caratula_dz = alb.get("cover_big") or alb.get("cover_medium") or ""
                    preview_dz = tdet.get("preview", "")
                    if not artista_sp:
                        artista_sp = tdet.get("artist", {}).get("name", "")

            if titulo_sp:
                return {
                    "origen": "Spotify URL",
                    "titulo": titulo_sp,
                    "artista": artista_sp,
                    "album": album_dz,
                    "isrc": isrc_dz,
                    "duracion": dur_dz,
                    "caratula_url": caratula_sp or caratula_dz,
                    "preview_mp3": preview_dz,
                }
        except requests.RequestException:
            return None

    return None


def _buscar_por_isrc_en_youtube(
    isrc: str,
    interpretes: str,
    tit_limpio: str,
    dur_obj_seg: int | None,
    estado_qa: str,
    mod_mp3,
) -> dict | None:
    """
    Nivel 1: Busca el código ISRC exacto en YouTube.
    Bloquea automáticamente códigos ISRC provenientes de filas ROJO_REVISAR.
    """
    if str(estado_qa or "").upper() == "ROJO_REVISAR":
        return None

    codigo = re.sub(r"[^A-Z0-9]", "", str(isrc or "").upper())
    if len(codigo) != 12:
        return None

    ydl_opts = {
        "quiet": True,
        "no_warnings": True,
        "extract_flat": "in_playlist",
        "skip_download": True,
    }
    try:
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(f'ytsearch3:"{codigo}"', download=False)
            entradas = info.get("entries") or []
    except Exception:
        return None

    for item in entradas:
        if not item or not item.get("id"):
            continue
        vid_titulo = str(item.get("title") or "")
        canal = str(item.get("channel") or item.get("uploader") or "")
        dur_vid = item.get("duration")

        ok_dur, _ = _duracion_valida(dur_vid, titulo=tit_limpio)
        if not ok_dur:
            continue

        s_tit = calcular_similitud_titulo_estricta(tit_limpio, vid_titulo, interpretes)
        s_art = calcular_similitud_artista_estricta(interpretes, f"{vid_titulo} {canal}")
        if s_tit < 65.0:
            continue

        diff_seg = abs(int(round(dur_vid)) - dur_obj_seg) if (dur_obj_seg and dur_vid) else None
        if diff_seg is None or diff_seg <= 12:
            s_art_ef = max(s_art, 92.0) if ("topic" in canal.lower() or not canal) else s_art
            puntaje = 99.0 if (diff_seg is not None and diff_seg <= 5) else 95.0
            conf, aprobar = clasificar_resultado(s_tit, s_art_ef, "YouTube Art Track (por ISRC)", diff_seg, estado_qa, True)
            return {
                "fuente_audio": "YouTube Art Track (por ISRC)",
                "youtube_url": f"https://www.youtube.com/watch?v={item['id']}",
                "youtube_titulo": vid_titulo,
                "youtube_canal": canal,
                "youtube_duracion": mod_mp3.segundos_a_str(dur_vid) if dur_vid else "",
                "diferencia_seg": diff_seg if diff_seg is not None else "",
                "score_titulo": s_tit,
                "score_artista": s_art_ef,
                "puntaje_yt": puntaje,
                "confianza_busqueda": conf,
                "aprobar": aprobar,
                "motivo_descarte": "",
                "caratula_url": _extraer_mejor_thumb(item),
            }
    return None


def _buscar_en_ytmusic(
    interpretes: str,
    tit_limpio: str,
    album: str,
    tipo: str,
    dur_obj_seg: int | None,
    estado_qa: str,
    mod_mp3,
) -> dict | None:
    """Nivel 2: YouTube Music (solo filter='songs') con doble candado artista + título."""
    ytm = _obtener_cliente_ytmusic()
    if ytm is None:
        return None

    artista_principal = interpretes.split(",")[0].strip()
    consulta = f"{artista_principal} {tit_limpio}".strip()

    try:
        resultados = ytm.search(consulta, filter="songs", limit=6) or []
    except Exception:
        return None

    mejor = None
    mejor_score = -999.0

    for item in resultados:
        vid_id = item.get("videoId")
        if not vid_id:
            continue
        vid_titulo = str(item.get("title") or "")
        artistas_res = ", ".join(a.get("name", "") for a in (item.get("artists") or []) if a.get("name"))
        album_res = (item.get("album") or {}).get("name", "") if isinstance(item.get("album"), dict) else ""
        dur_seg = item.get("duration_seconds") or _duracion_ytmusic_a_seg(item.get("duration", ""))

        ok_dur, _ = _duracion_valida(dur_seg, album=album, titulo=tit_limpio, tipo=tipo)
        if not ok_dur:
            continue

        s_tit = calcular_similitud_titulo_estricta(tit_limpio, vid_titulo, interpretes)
        s_art = calcular_similitud_artista_estricta(interpretes, f"{artistas_res} {vid_titulo}")

        if s_tit < UMBRAL_TITULO_MIN or s_art < UMBRAL_ARTISTA_MIN:
            continue

        s_alb = fuzz.token_set_ratio(_norm_simple(album), _norm_simple(album_res)) if album_res and album else 70
        score = 0.50 * s_tit + 0.40 * s_art + 0.10 * s_alb

        diff_seg = None
        if dur_obj_seg and dur_seg:
            diff_seg = abs(int(round(dur_seg)) - dur_obj_seg)
            if diff_seg <= 5:
                score += 8
            elif diff_seg > 25:
                score -= 20

        if score > mejor_score:
            mejor_score = score
            conf, aprobar = clasificar_resultado(s_tit, s_art, "YouTube Music (Songs)", diff_seg, estado_qa, True)
            mejor = {
                "fuente_audio": "YouTube Music (Songs)",
                "youtube_url": f"https://music.youtube.com/watch?v={vid_id}",
                "youtube_titulo": vid_titulo,
                "youtube_canal": artistas_res or "YouTube Music",
                "youtube_duracion": mod_mp3.segundos_a_str(dur_seg) if dur_seg else "",
                "diferencia_seg": diff_seg if diff_seg is not None else "",
                "score_titulo": s_tit,
                "score_artista": s_art,
                "puntaje_yt": round(min(100.0, score), 1),
                "confianza_busqueda": conf,
                "aprobar": aprobar,
                "motivo_descarte": "",
                "caratula_url": _extraer_mejor_thumb(item),
            }

    return mejor


def _buscar_en_plataforma_ytdlp(
    prefijo_busqueda: str,
    etiqueta_fuente: str,
    consulta: str,
    interpretes: str,
    tit_limpio: str,
    album: str,
    tipo: str,
    dur_obj_seg: int | None,
    estado_qa: str,
    mod_mp3,
    max_resultados: int = 5,
) -> dict | None:
    """Motor estricto para SoundCloud ('scsearch') y YouTube ('ytsearch') con doble candado y filtro de duración."""
    ydl_opts = {
        "quiet": True,
        "no_warnings": True,
        "extract_flat": "in_playlist",
        "skip_download": True,
    }
    try:
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(f"{prefijo_busqueda}{max_resultados}:{consulta}", download=False)
            entradas = info.get("entries") or []
    except Exception:
        return None

    mejor = None
    mejor_score = -999.0

    for item in entradas:
        if not item:
            continue
        url_cand = item.get("webpage_url") or item.get("url")
        if prefijo_busqueda == "ytsearch" and item.get("id"):
            url_cand = f"https://www.youtube.com/watch?v={item['id']}"
        if not url_cand or not str(url_cand).startswith("http"):
            continue

        vid_titulo = str(item.get("title") or "")
        canal = str(item.get("channel") or item.get("uploader") or "")
        dur_vid = item.get("duration")

        ok_dur, _ = _duracion_valida(dur_vid, album=album, titulo=tit_limpio, tipo=tipo)
        if not ok_dur:
            continue

        s_tit = calcular_similitud_titulo_estricta(tit_limpio, vid_titulo, interpretes)
        s_art = calcular_similitud_artista_estricta(interpretes, f"{vid_titulo} {canal}")

        if s_tit < UMBRAL_TITULO_MIN or s_art < UMBRAL_ARTISTA_MIN:
            continue

        score = 0.55 * s_tit + 0.45 * s_art

        tit_lower = vid_titulo.lower()
        canal_lower = canal.lower()
        if any(k in canal_lower or k in tit_lower for k in ("topic", "codiscos", "oficial", "official audio")):
            score += 4
        if any(p in tit_lower for p in ("karaoke", "pista", "cover", "tutorial", "yo me llamo", "imitador", "remix")):
            score -= 25
        if any(p in tit_lower for p in ("en vivo", "live")) and "dvd" not in f"{album} {tipo}".lower() and "vivo" not in f"{album} {tipo}".lower():
            score -= 15

        diff_seg = None
        if dur_obj_seg and dur_vid:
            diff_seg = abs(int(round(dur_vid)) - dur_obj_seg)
            if diff_seg <= 5:
                score += 6
            elif diff_seg > 25:
                score -= 20

        if score < 68.0:
            continue

        if score > mejor_score:
            mejor_score = score
            conf, aprobar = clasificar_resultado(s_tit, s_art, etiqueta_fuente, diff_seg, estado_qa, True)
            mejor = {
                "fuente_audio": etiqueta_fuente,
                "youtube_url": str(url_cand),
                "youtube_titulo": vid_titulo,
                "youtube_canal": canal,
                "youtube_duracion": mod_mp3.segundos_a_str(dur_vid) if dur_vid else "",
                "diferencia_seg": diff_seg if diff_seg is not None else "",
                "score_titulo": s_tit,
                "score_artista": s_art,
                "puntaje_yt": round(min(100.0, score), 1),
                "confianza_busqueda": conf,
                "aprobar": aprobar,
                "motivo_descarte": "",
                "caratula_url": _extraer_mejor_thumb(item),
            }

    return mejor


def buscar_mejor_video_youtube(
    artista: str,
    titulo: str,
    album: str = "",
    duracion_objetivo_str: str = "",
    isrc: str = "",
    estado_qa: str = "",
    tipo: str = "",
    max_resultados: int = 5,
    incluir_soundcloud: bool = True,
) -> dict:
    """
    Búsqueda multiplataforma estricta v3.0 (anti-coladas):
      0. Verifica que el artista sea válido (descarta '(NO VISIBLE...)').
      1. Búsqueda exacta por ISRC (solo si estado_qa != ROJO_REVISAR).
      2. YouTube Music API (filter='songs', doble candado título + artista).
      3. YouTube Estándar con consulta limpia + consulta con álbum.
      4. SoundCloud (descartando previews de 30s).
    """
    vacio = {
        "fuente_audio": "NO ENCONTRADO",
        "youtube_url": "",
        "youtube_titulo": "NO ENCONTRADO",
        "youtube_canal": "",
        "youtube_duracion": "",
        "diferencia_seg": "",
        "score_titulo": 0.0,
        "score_artista": 0.0,
        "puntaje_yt": 0.0,
        "confianza_busqueda": "⚫ NO ENCONTRADO",
        "aprobar": False,
        "motivo_descarte": "Sin coincidencia válida (doble candado artista + título)",
        "caratula_url": "",
    }

    if es_artista_invalido(artista):
        return {
            **vacio,
            "fuente_audio": "OMITIDO_SIN_ARTISTA",
            "youtube_titulo": "FALTA NOMBRE DE ARTISTA",
            "confianza_busqueda": "⚫ FALTA ARTISTA",
            "motivo_descarte": "Artista no visible o vacío; corregir antes de buscar",
        }

    mod_mp3 = _cargar_mod_mp3()
    interpretes, tit_limpio, _ = mod_mp3.construir_etiqueta_cancion("", artista, titulo)
    dur_obj_seg = mod_mp3.duracion_str_a_segundos(duracion_objetivo_str)
    artista_principal = interpretes.split(",")[0].strip()

    if isrc:
        res_isrc = _buscar_por_isrc_en_youtube(isrc, interpretes, tit_limpio, dur_obj_seg, estado_qa, mod_mp3)
        if res_isrc:
            return res_isrc

    res_ytm = _buscar_en_ytmusic(interpretes, tit_limpio, album, tipo, dur_obj_seg, estado_qa, mod_mp3)
    if res_ytm and res_ytm["aprobar"]:
        return res_ytm

    candidatos = [c for c in (res_ytm,) if c]

    q_yt_base = f"{artista_principal} {tit_limpio}".strip()
    res_yt = _buscar_en_plataforma_ytdlp(
        "ytsearch", "YouTube Estándar", q_yt_base, interpretes, tit_limpio, album, tipo, dur_obj_seg, estado_qa, mod_mp3, max_resultados
    )
    if res_yt:
        candidatos.append(res_yt)

    if not any(c.get("aprobar") for c in candidatos) and album and not es_artista_invalido(album):
        q_yt_alb = f"{artista_principal} {tit_limpio} {album}".strip()
        res_yt_alb = _buscar_en_plataforma_ytdlp(
            "ytsearch", "YouTube (por Álbum)", q_yt_alb, interpretes, tit_limpio, album, tipo, dur_obj_seg, estado_qa, mod_mp3, 4
        )
        if res_yt_alb:
            candidatos.append(res_yt_alb)

    if incluir_soundcloud and not any(c.get("aprobar") for c in candidatos):
        res_sc = _buscar_en_plataforma_ytdlp(
            "scsearch", "SoundCloud", q_yt_base, interpretes, tit_limpio, album, tipo, dur_obj_seg, estado_qa, mod_mp3, max_resultados
        )
        if res_sc:
            candidatos.append(res_sc)

    if not candidatos:
        return vacio

    return max(candidatos, key=lambda c: (1 if c.get("aprobar") else 0, c.get("puntaje_yt", 0.0)))


def deduplicar_urls_por_album(df: pd.DataFrame) -> pd.DataFrame:
    """
    Evita que una misma URL quede asignada a 2 canciones distintas dentro del mismo álbum/instrumento.
    Mantiene solo la de mayor coincidencia de título.
    """
    if df.empty or "youtube_url" not in df.columns:
        return df

    df = df.copy()
    mask_url = df["youtube_url"].astype(str).str.startswith("http")
    grupos_cols = [c for c in ("album", "instrumento") if c in df.columns] or ["album"]

    vistos: dict[tuple, int] = {}
    indices_ord = sorted(
        df[mask_url].index.tolist(),
        key=lambda i: (
            float(df.at[i, "score_titulo"]) if "score_titulo" in df.columns and pd.notna(df.at[i, "score_titulo"]) else 0.0,
            float(df.at[i, "puntaje_yt"]) if "puntaje_yt" in df.columns and pd.notna(df.at[i, "puntaje_yt"]) else 0.0,
        ),
        reverse=True,
    )

    for idx in indices_ord:
        url = str(df.at[idx, "youtube_url"]).strip()
        clave = tuple(str(df.at[idx, c]).strip().upper() for c in grupos_cols) + (url,)
        if clave in vistos:
            df.at[idx, "youtube_url"] = ""
            df.at[idx, "fuente_audio"] = "DUPLICADO_DESCARTADO"
            df.at[idx, "confianza_busqueda"] = "⚫ NO ENCONTRADO"
            df.at[idx, "aprobar"] = False
            df.at[idx, "motivo_descarte"] = "Enlace repetido en otra canción con mejor coincidencia del mismo álbum"
        else:
            vistos[clave] = idx

    return df


def buscar_links_youtube_lote(
    df_pistas: pd.DataFrame,
    callback_progreso: Callable[[int, int, str, dict], None] | None = None,
    max_workers: int = 4,
    incluir_soundcloud: bool = True,
    solo_pendientes: bool = False,
) -> tuple[pd.DataFrame, Path]:
    """Busca enlaces multiplataforma en paralelo controlado con filtros anti-coladas y deduplicación."""
    total = len(df_pistas)
    registros_orig = [row.to_dict() for _, row in df_pistas.iterrows()]
    resultados_ordenados: list[dict | None] = [None] * total

    stats = {"aprobadas": 0, "revisar": 0, "no_halladas": 0}
    completados = 0

    def _procesar_fila(pos: int, pista: dict) -> tuple[int, dict, str]:
        titulo = str(pista.get("titulo_final") or pista.get("titulo_declarado", "")).strip()
        etiqueta = f"{pista.get('album', '')} - {titulo}"

        url_existente = str(pista.get("youtube_url", "")).strip()
        ya_aprobada = str(pista.get("aprobar", "")).strip().lower() in ("true", "1", "si", "sí")

        if solo_pendientes and ya_aprobada and url_existente.startswith("http"):
            res = {
                "fuente_audio": pista.get("fuente_audio", "Aprobada previa"),
                "youtube_url": url_existente,
                "youtube_titulo": pista.get("youtube_titulo", ""),
                "youtube_canal": pista.get("youtube_canal", ""),
                "youtube_duracion": pista.get("youtube_duracion", ""),
                "diferencia_seg": pista.get("diferencia_seg", ""),
                "score_titulo": float(pista.get("score_titulo") or 100.0),
                "score_artista": float(pista.get("score_artista") or 100.0),
                "puntaje_yt": float(pista.get("puntaje_yt") or 100.0),
                "confianza_busqueda": pista.get("confianza_busqueda", "🟢 ALTA"),
                "aprobar": True,
                "motivo_descarte": "",
                "caratula_url": pista.get("caratula_url", ""),
            }
            return pos, {**pista, **res}, etiqueta

        res = buscar_mejor_video_youtube(
            artista=str(pista.get("artista", "")),
            titulo=titulo,
            album=str(pista.get("album", "")),
            duracion_objetivo_str=str(pista.get("duracion", "")),
            isrc=str(pista.get("isrc", "")),
            estado_qa=str(pista.get("estado_qa", "")),
            tipo=str(pista.get("tipo", "")),
            incluir_soundcloud=incluir_soundcloud,
        )
        return pos, {**pista, **res}, etiqueta

    workers = max(1, min(int(max_workers), 6))
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futuros = [ex.submit(_procesar_fila, i, p) for i, p in enumerate(registros_orig)]
        for fut in as_completed(futuros):
            pos, fila_res, etiqueta = fut.result()
            resultados_ordenados[pos] = fila_res
            completados += 1

            if fila_res.get("aprobar"):
                stats["aprobadas"] += 1
            elif str(fila_res.get("youtube_url", "")).startswith("http"):
                stats["revisar"] += 1
            else:
                stats["no_halladas"] += 1

            if callback_progreso:
                try:
                    callback_progreso(completados, total, etiqueta, dict(stats))
                except TypeError:
                    callback_progreso(completados, total, etiqueta)

    df_out = pd.DataFrame(resultados_ordenados)
    df_out = deduplicar_urls_por_album(df_out)
    SALIDA_DIR.mkdir(parents=True, exist_ok=True)
    df_out.to_excel(REPORTE_YT, index=False)
    return df_out, REPORTE_YT


def exportar_excel_aprobadas(
    df_links: pd.DataFrame,
    ruta_aprobadas: Path = REPORTE_YT_APROBADAS,
    ruta_auditoria: Path = REPORTE_YT,
) -> tuple[pd.DataFrame, Path, Path]:
    """
    Guarda dos archivos separados:
      1. Auditoría completa (todas las canciones, aprobadas y descartadas).
      2. Excel limpio SOLO con canciones marcadas con aprobar == True y URL válida.
    """
    SALIDA_DIR.mkdir(parents=True, exist_ok=True)
    df_links.to_excel(ruta_auditoria, index=False)

    if "aprobar" in df_links.columns:
        mask_ok = df_links["aprobar"].astype(str).str.lower().isin(["true", "1", "si", "sí"])
    else:
        mask_ok = pd.Series([True] * len(df_links), index=df_links.index)

    mask_url = df_links["youtube_url"].astype(str).str.startswith("http")
    df_aprob = df_links[mask_ok & mask_url].copy()
    df_aprob.to_excel(ruta_aprobadas, index=False)
    return df_aprob, ruta_aprobadas, ruta_auditoria


def obtener_audio_preescucha(url: str, isrc: str = "") -> dict:
    """
    Prepara la pre-escucha rápida antes de vaciar al Excel:
      - YouTube / YouTube Music: embed_url instantáneo (cero descargas).
      - SoundCloud / otros: descarga audio temporal en salida/preview_cache/ (o preview 30s de Deezer).
    """
    url_limpia = str(url or "").strip()
    yt_id = extraer_youtube_id(url_limpia)
    if yt_id:
        return {
            "modo": "youtube_embed",
            "youtube_id": yt_id,
            "embed_url": f"https://www.youtube.com/embed/{yt_id}",
            "watch_url": f"https://www.youtube.com/watch?v={yt_id}",
            "mensaje": "Reproductor embebido directo de YouTube (instantáneo).",
        }

    if any(d in url_limpia.lower() for d in ("deezer.com", "open.spotify.com")):
        meta = resolver_enlace_spotify_o_deezer(url_limpia)
        if meta and meta.get("preview_mp3"):
            return {
                "modo": "audio_url",
                "audio_url": meta["preview_mp3"],
                "mensaje": f"Vista previa directa de {meta['origen']} (30s).",
            }

    if url_limpia.startswith("http"):
        PREVIEW_CACHE_DIR.mkdir(parents=True, exist_ok=True)
        clave = hashlib.md5(url_limpia.encode("utf-8")).hexdigest()[:12]
        existentes = list(PREVIEW_CACHE_DIR.glob(f"prev_{clave}.*"))
        if existentes:
            return {
                "modo": "audio_archivo",
                "ruta_archivo": str(existentes[0]),
                "mensaje": "Audio temporal cargado desde caché local.",
            }

        ffmpeg_exe = obtener_ruta_ffmpeg()
        ydl_opts = {
            "format": "bestaudio/best",
            "outtmpl": str(PREVIEW_CACHE_DIR / f"prev_{clave}.%(ext)s"),
            "quiet": True,
            "no_warnings": True,
            "noplaylist": True,
        }
        if ffmpeg_exe:
            ydl_opts["ffmpeg_location"] = str(Path(ffmpeg_exe).parent)
            ydl_opts["postprocessors"] = [
                {
                    "key": "FFmpegExtractAudio",
                    "preferredcodec": "mp3",
                    "preferredquality": "128",
                }
            ]
        try:
            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                ydl.download([url_limpia])
            nuevos = list(PREVIEW_CACHE_DIR.glob(f"prev_{clave}.*"))
            if nuevos:
                return {
                    "modo": "audio_archivo",
                    "ruta_archivo": str(nuevos[0]),
                    "mensaje": "Audio temporal descargado para pre-escucha.",
                }
        except Exception as exc:
            codigo = re.sub(r"[^A-Z0-9]", "", str(isrc or "").upper())
            if len(codigo) == 12:
                try:
                    r = requests.get(f"https://api.deezer.com/track/isrc:{codigo}", timeout=10)
                    if r.ok and r.json().get("preview"):
                        return {
                            "modo": "audio_url",
                            "audio_url": r.json()["preview"],
                            "mensaje": "Vista previa 30s de Deezer por ISRC.",
                        }
                except requests.RequestException:
                    pass
            return {"modo": "error", "mensaje": f"No se pudo cargar pre-escucha: {exc}"}

    return {"modo": "vacio", "mensaje": "Esta fila no tiene un enlace de audio asignado."}


def descargar_y_etiquetar_mp3(
    youtube_url: str,
    pista: dict,
    carpeta_salida: Path = AUDIOS_SALIDA,
    calidad_kbps: str = "192",
    separar_por_participacion: bool = True,
    incrustar_caratula: bool = True,
) -> dict:
    """
    Convierte a MP3, escribe etiquetas ID3v2.3 + ISRC e incrusta automáticamente
    la carátula JPG del álbum como etiqueta APIC.
    """
    ffmpeg_exe = obtener_ruta_ffmpeg()
    if not ffmpeg_exe:
        raise RuntimeError(
            "No se encontró FFmpeg. Instala 'pip install imageio-ffmpeg' o 'winget install Gyan.FFmpeg'."
        )

    url_objetivo = str(youtube_url or "").strip()
    pista_act = dict(pista)
    fuente_usada = "URL directa"
    url_caratula = str(pista_act.get("caratula_url") or "")

    if any(dom in url_objetivo.lower() for dom in ("open.spotify.com", "deezer.com")):
        meta_ext = resolver_enlace_spotify_o_deezer(url_objetivo)
        if not meta_ext:
            raise ValueError("No se pudieron leer los metadatos del enlace de Spotify/Deezer.")

        if meta_ext.get("isrc") and not pista_act.get("isrc"):
            pista_act["isrc"] = meta_ext["isrc"]
        if meta_ext.get("duracion") and not pista_act.get("duracion"):
            pista_act["duracion"] = meta_ext["duracion"]
        if meta_ext.get("titulo") and not pista_act.get("titulo_final"):
            pista_act["titulo_final"] = meta_ext["titulo"]
        if meta_ext.get("artista") and not pista_act.get("artista"):
            pista_act["artista"] = meta_ext["artista"]
        if meta_ext.get("album") and not pista_act.get("album"):
            pista_act["album"] = meta_ext["album"]
        if meta_ext.get("caratula_url"):
            url_caratula = meta_ext["caratula_url"]

        match = buscar_mejor_video_youtube(
            artista=pista_act.get("artista", ""),
            titulo=pista_act.get("titulo_final") or pista_act.get("titulo_declarado", ""),
            album=pista_act.get("album", ""),
            duracion_objetivo_str=pista_act.get("duracion", ""),
            isrc=pista_act.get("isrc", ""),
        )
        if not match or not match.get("youtube_url"):
            raise FileNotFoundError(
                f"Se identificó '{meta_ext['titulo']}' desde {meta_ext['origen']}, "
                "pero no se encontró fuente de audio válida en YouTube Music ni SoundCloud."
            )
        url_objetivo = match["youtube_url"]
        if not url_caratula and match.get("caratula_url"):
            url_caratula = match["caratula_url"]
        fuente_usada = f"{meta_ext['origen']} → {match['fuente_audio']}"

    mod_mp3 = _cargar_mod_mp3()
    album = str(pista_act.get("album") or "SIN_ALBUM").strip()
    instrumento = str(pista_act.get("instrumento") or "GENERAL").strip().upper()
    titulo = pista_act.get("titulo_final") or pista_act.get("titulo_declarado", "")

    _, _, etiqueta_completa = mod_mp3.construir_etiqueta_cancion(
        pista_act.get("num_declarado", ""),
        pista_act.get("artista", ""),
        titulo,
    )
    nombre_limpio = mod_mp3.limpiar_nombre_archivo(etiqueta_completa)

    carpeta_album = (
        mod_mp3.limpiar_nombre_archivo(f"{album} - {instrumento}")
        if separar_por_participacion
        else mod_mp3.limpiar_nombre_archivo(album)
    )
    destino_dir = carpeta_salida / carpeta_album
    destino_dir.mkdir(parents=True, exist_ok=True)

    plantilla_out = str(destino_dir / f"{nombre_limpio}.%(ext)s")
    ruta_mp3_final = destino_dir / f"{nombre_limpio}.mp3"

    ydl_opts = {
        "format": "bestaudio/best",
        "outtmpl": plantilla_out,
        "ffmpeg_location": str(Path(ffmpeg_exe).parent),
        "quiet": True,
        "no_warnings": True,
        "overwrites": True,
        "postprocessors": [
            {
                "key": "FFmpegExtractAudio",
                "preferredcodec": "mp3",
                "preferredquality": str(calidad_kbps),
            }
        ],
    }

    with yt_dlp.YoutubeDL(ydl_opts) as ydl:
        ydl.download([url_objetivo])

    if not ruta_mp3_final.exists():
        raise FileNotFoundError(f"No se generó el MP3 esperado en {ruta_mp3_final}")

    dur_real, etiqueta_id3 = mod_mp3.escribir_etiquetas_id3(
        ruta_mp3_final,
        pista_act,
        incrustar_caratula=incrustar_caratula,
        url_caratula=url_caratula or None,
    )
    con_caratula = mod_mp3.tiene_caratula_apic(ruta_mp3_final)
    dur_planilla_seg = mod_mp3.duracion_str_a_segundos(pista_act.get("duracion", ""))
    diff = abs(round(dur_real) - dur_planilla_seg) if dur_planilla_seg is not None else None

    return {
        "fuente_usada": fuente_usada,
        "url_final": url_objetivo,
        "archivo_mp3": str(ruta_mp3_final),
        "nombre_etiquetado": etiqueta_id3,
        "caratula_apic": "SI" if con_caratula else "NO",
        "duracion_mp3": mod_mp3.segundos_a_str(dur_real),
        "diferencia_seg": diff if diff is not None else "N/A",
        "estado": "ALERTA_DURACION" if (diff is not None and diff > 5) else "OK_CONVERTIDO_Y_ETIQUETADO",
    }


def convertir_lote_youtube_a_mp3(
    df_con_links: pd.DataFrame,
    carpeta_salida: Path = AUDIOS_SALIDA,
    calidad_kbps: str = "192",
    callback_progreso: Callable[[int, int, str], None] | None = None,
    incrustar_caratula: bool = True,
    solo_aprobadas: bool = True,
) -> tuple[pd.DataFrame, Path]:
    """Convierte a MP3 únicamente las filas marcadas con aprobar == True (cuando solo_aprobadas=True)."""
    df_trabajo = df_con_links.copy()
    if solo_aprobadas and "aprobar" in df_trabajo.columns:
        df_trabajo = df_trabajo[
            df_trabajo["aprobar"].astype(str).str.lower().isin(["true", "1", "si", "sí"])
        ].copy()

    resultados = []
    total = len(df_trabajo)

    for idx, (_, row) in enumerate(df_trabajo.iterrows(), start=1):
        pista = row.to_dict()
        url = str(pista.get("youtube_url") or "").strip()
        titulo = pista.get("titulo_final") or pista.get("titulo_declarado", "")
        if callback_progreso:
            callback_progreso(idx, total, f"{pista.get('album', '')} - {titulo}")

        if not url.startswith("http"):
            resultados.append(
                {
                    "album": pista.get("album", ""),
                    "participacion": pista.get("instrumento", ""),
                    "titulo": titulo,
                    "fuente_audio": pista.get("fuente_audio", ""),
                    "youtube_url": "",
                    "caratula_apic": "NO",
                    "estado": "OMITIDO_SIN_URL",
                    "archivo_mp3": "",
                    "duracion_mp3": "",
                    "diferencia_seg": "",
                }
            )
            continue

        try:
            res = descargar_y_etiquetar_mp3(
                youtube_url=url,
                pista=pista,
                carpeta_salida=carpeta_salida,
                calidad_kbps=calidad_kbps,
                incrustar_caratula=incrustar_caratula,
            )
            resultados.append(
                {
                    "album": pista.get("album", ""),
                    "participacion": pista.get("instrumento", ""),
                    "titulo": titulo,
                    "fuente_audio": pista.get("fuente_audio", res.get("fuente_usada", "")),
                    "youtube_url": url,
                    **res,
                }
            )
        except Exception as exc:
            resultados.append(
                {
                    "album": pista.get("album", ""),
                    "participacion": pista.get("instrumento", ""),
                    "titulo": titulo,
                    "fuente_audio": pista.get("fuente_audio", ""),
                    "youtube_url": url,
                    "caratula_apic": "NO",
                    "estado": f"ERROR: {exc}",
                    "archivo_mp3": "",
                    "duracion_mp3": "",
                    "diferencia_seg": "",
                }
            )

    df_res = pd.DataFrame(resultados)
    ruta_rep = SALIDA_DIR / "reporte_descarga_mp3.xlsx"
    df_res.to_excel(ruta_rep, index=False)
    return df_res, ruta_rep


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Buscador multiplataforma anti-coladas v3.0 (ISRC, YT Music, SoundCloud, Spotify/Deezer) y conversor MP3 con portada APIC."
    )
    parser.add_argument("--solo-buscar", action="store_true")
    parser.add_argument("--convertir", action="store_true")
    parser.add_argument("--url", type=str)
    parser.add_argument("--num", type=str, default="1")
    parser.add_argument("--artista", type=str, default="")
    parser.add_argument("--titulo", type=str, default="")
    parser.add_argument("--album", type=str, default="SENCILLO")
    parser.add_argument("--instrumento", type=str, default="CONGAS")
    parser.add_argument("--isrc", type=str, default="")
    parser.add_argument("--calidad", type=str, default="192")
    parser.add_argument("--hilos", type=int, default=4)
    parser.add_argument("--sin-caratula", action="store_true")
    args = parser.parse_args()

    incrustar = not args.sin_caratula

    if args.url:
        res = descargar_y_etiquetar_mp3(
            youtube_url=args.url,
            pista={
                "num_declarado": args.num,
                "artista": args.artista,
                "titulo_final": args.titulo,
                "album": args.album,
                "instrumento": args.instrumento,
                "isrc": args.isrc,
            },
            calidad_kbps=args.calidad,
            incrustar_caratula=incrustar,
        )
        print("Resultado:", res)
    elif args.convertir:
        origen = REPORTE_YT_APROBADAS if REPORTE_YT_APROBADAS.exists() else REPORTE_YT
        if not origen.exists():
            raise FileNotFoundError("Primero ejecuta --solo-buscar para generar el reporte de enlaces.")
        df_links = pd.read_excel(origen, dtype=str).fillna("")
        df_r, rep = convertir_lote_youtube_a_mp3(
            df_links,
            calidad_kbps=args.calidad,
            incrustar_caratula=incrustar,
            solo_aprobadas=True,
            callback_progreso=lambda i, t, txt: print(f"[{i:03d}/{t:03d}] Convirtiendo: {txt}"),
        )
        print("Resumen conversión:", df_r["estado"].value_counts().to_dict())
        print(f"Reporte guardado en: {rep}")
    else:
        if not REPORTE_QA.exists():
            raise FileNotFoundError("Ejecuta primero 02_buscar_metadatos.py para crear salida/reporte_qa.xlsx.")
        df_qa = pd.read_excel(REPORTE_QA, sheet_name="QA_Pistas", dtype=str).fillna("")
        t0 = time.time()
        df_yt, rep = buscar_links_youtube_lote(
            df_qa,
            max_workers=args.hilos,
            callback_progreso=lambda i, t, txt, st: print(
                f"[{i:03d}/{t:03d}] OK:{st['aprobadas']} Rev:{st['revisar']} No:{st['no_halladas']} | {txt}"
            ),
        )
        df_aprob, rep_aprob, _ = exportar_excel_aprobadas(df_yt)
        print(f"Tiempo total: {time.time() - t0:.1f}s | Aprobadas auto: {len(df_aprob)}/{len(df_yt)}")
        print(f"Auditoría completa: {rep}\nSolo aprobadas: {rep_aprob}")