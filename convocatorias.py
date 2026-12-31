"""Consolidado de convocatorias de convocatoriasdetrabajo.com.

Flujo:
  1. Descubre ofertas (sitemap + listados por categoría, paginados).
  2. Descarga el detalle de las ofertas nuevas y las que siguen vigentes.
  3. Descarga las bases (PDF/DOCX) por institución y extrae su texto.
  4. Clasifica requisitos, experiencia, sector, materias y cursos.
  5. Guarda el estado en SQLite (evita duplicados) y exporta Excel.

Uso:
  python convocatorias.py                  # ejecución normal (incremental)
  python convocatorias.py --sin-documentos # solo datos de la página, sin bases
"""

import argparse
import datetime as dt
from collections import deque
import json
import re
import sqlite3
import time
import unicodedata
import zlib
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.table import Table, TableStyleInfo
from pypdf import PdfReader
from urllib.robotparser import RobotFileParser


BASE_DIR = Path(__file__).resolve().parent
CONFIG = json.loads((BASE_DIR / "config.json").read_text(encoding="utf-8"))
BASE = CONFIG["base_url"].rstrip("/")
OUT_DIR = BASE_DIR / CONFIG["output_dir"]
DB_PATH = BASE_DIR / CONFIG["db_file"]



# Momento de inicio de la ejecución (hora de la zona configurada, en Lima con TZ=America/Lima).
MOMENTO = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
AHORA = dt.datetime.strptime(MOMENTO, "%Y%m%d_%H%M%S").isoformat(sep=" ", timespec="seconds")


def ventana_diaria():
    """Ofertas detectadas entre la misma hora del día anterior y la de esta ejecución (AAAA-MM-DD HH:MM:SS)."""
    fin = dt.datetime.strptime(AHORA, "%Y-%m-%d %H:%M:%S")
    inicio = fin - dt.timedelta(days=1)
    return inicio.isoformat(sep=" ", timespec="seconds"), AHORA


def excel_del_dia(today):
    """Excel de la ejecución: data/Convocatorias_AAAAMMDD_HHMMSS.xlsx (solo ofertas nuevas del día)."""
    return OUT_DIR / f"Convocatorias_{MOMENTO}.xlsx"


LOG_DIR = BASE_DIR / "log"
LOG_FILE = None

# Ambos formatos de URL comparten el ID numérico final: ...-90105.html / ...-636906.html
OFFER_PATH = re.compile(r"^/((?:oferta-de-empleo|oportunidad-laboral)[^/?#]*-(\d+)\.html)$")

SESSION = requests.Session()
SESSION.headers["User-Agent"] = CONFIG["user_agent"]


# ---------------------------------------------------------------- utilidades

def log(msg):
    line = f"[{dt.datetime.now():%H:%M:%S}] {msg}"
    print(line, flush=True)
    if LOG_FILE is not None:
        LOG_FILE.write(line + "\n")
        LOG_FILE.flush()


def norm(text):
    """Minúsculas, sin tildes y con espacios simples, para comparar términos."""
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", text).lower().strip()


def hits(text, terms):
    """Términos de la lista que aparecen en el texto (inicio de palabra)."""
    t = norm(text)
    return sorted({term for term in terms if re.search(r"\b" + re.escape(norm(term)), t)})


def safe_name(text, limit=120):
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", text or "").strip()
    return re.sub(r"\s+", " ", text)[:limit].strip() or "sin_nombre"


def load_robots(base):
    """Lee robots.txt de un sitio con la misma sesión, para respetar las rutas bloqueadas."""
    parser = RobotFileParser()
    try:
        r = SESSION.get(f"{base}/robots.txt", timeout=CONFIG["timeout_seconds"])
        if r.status_code == 200:
            parser.parse(r.text.splitlines())
        else:
            parser.allow_all = True
    except requests.RequestException:
        parser.disallow_all = True
    return parser


ROBOTS_POR_SITIO = {}


def permitido(url):
    """Indica si robots.txt del sitio de la URL permite pedirla. Carga cada robots.txt una sola vez."""
    p = urlparse(url)
    base = f"{p.scheme}://{p.netloc}"
    if base not in ROBOTS_POR_SITIO:
        ROBOTS_POR_SITIO[base] = load_robots(base)
    return ROBOTS_POR_SITIO[base].can_fetch(CONFIG["user_agent"], url)


def get(url, params=None):
    """GET con reintentos y pausa entre peticiones. Devuelve bytes o None."""
    if not permitido(url):
        return None
    for attempt in range(3):
        try:
            r = SESSION.get(url, params=params, timeout=CONFIG["timeout_seconds"])
            r.raise_for_status()
            time.sleep(CONFIG["request_delay_seconds"])
            return r.content
        except requests.RequestException as exc:
            log(f"  reintento {attempt + 1} en {url}: {exc}")
            time.sleep(2 ** attempt)
    return None


# ---------------------------------------------------------------- descubrimiento

def offer_links(soup):
    found = {}
    for a in soup.find_all("a", href=True):
        path = urlparse(urljoin(BASE, a["href"])).path
        m = OFFER_PATH.match(path)
        if m:
            found[int(m.group(2))] = f"{BASE}{path}"
    return found


def category_links(soup):
    cats = set()
    for a in soup.find_all("a", href=True):
        p = urlparse(urljoin(BASE, a["href"]))
        if not p.netloc.endswith("convocatoriasdetrabajo.com"):
            continue
        name = p.path.lstrip("/")
        if name.endswith((".html", ".php")) and any(name.startswith(x) for x in CONFIG["category_prefixes"]):
            cats.add(f"{BASE}/{name}")
    return cats


def urls_recientes(xml):
    """URLs del mapa del sitio modificadas dentro de los últimos días de config.json > dias_descubrimiento."""
    limite = (dt.date.today() - dt.timedelta(days=CONFIG["dias_descubrimiento"])).isoformat()
    for bloque in re.findall(rb"<url>(.*?)</url>", xml, re.S):
        loc = re.search(rb"<loc>([^<]+)</loc>", bloque)
        lastmod = re.search(rb"<lastmod>([^<]+)</lastmod>", bloque)
        if loc and lastmod and lastmod.group(1).decode()[:10] >= limite:
            yield loc.group(1).decode("utf-8", "replace")


def sitemap_offers():
    xml = get(BASE + CONFIG["sitemap"])
    if not xml:
        return {}
    found = {}
    for url in urls_recientes(xml):
        m = re.search(r"-(\d+)\.html$", url)
        if m and re.search(r"/(oferta-de-empleo|oportunidad-laboral)", url):
            found[int(m.group(1))] = url
    return found


def crawl_listings(seeds):
    """Recorre cada listado paginado (?page=N&sort=1-fechapublicacion) hasta que se vacía."""
    offers, queue, seen = {}, [f"{BASE}{s}" for s in seeds], set()
    while queue:
        cat = queue.pop(0)
        if cat in seen:
            continue
        seen.add(cat)
        pages_with_offers = 0
        for page in range(1, CONFIG["max_pages_per_listing"] + 1):
            content = get(cat, {"page": page, "sort": "1-fechapublicacion"})
            if not content:
                log(f"  ATENCIÓN: no se pudo leer {cat} página {page}; el listado puede quedar incompleto")
                break
            soup = BeautifulSoup(content, "html.parser")
            found = offer_links(soup)
            if not found:
                break
            if page == 1:
                queue += [c for c in category_links(soup) if c not in seen]
            offers.update(found)
            pages_with_offers += 1
        log(f"  {cat.replace(BASE, '')}: {pages_with_offers} páginas con ofertas (total {len(offers)})")
    return offers


# ---------------------------------------------------------------- detalle

def section(text, start, ends):
    i = text.find(start)
    if i < 0:
        return ""
    j = len(text)
    for e in ends:
        k = text.find(e, i + len(start))
        if k != -1:
            j = min(j, k)
    return text[i:j]


def first_group(pattern, text, flags=0):
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else ""


MESES = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
         "jul": 7, "ago": 8, "set": 9, "sep": 9, "oct": 10, "nov": 11, "dic": 12}


def money_to_float(raw):
    """'S/ 6 400.00 soles' → 6400.0; también separa miles con coma ('5,300') o punto ('10.300')."""
    raw = raw or ""
    m = re.search(r"\d[\d.,\s]*\d|\d", raw.split("S/")[-1] if "S/" in raw else raw)
    if not m:
        return None
    num = re.sub(r"\s", "", m.group(0))
    if "," in num and "." in num:
        num = num.replace(",", "")
    elif re.fullmatch(r"\d{1,3}(,\d{3})+", num):
        num = num.replace(",", "")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", num):
        num = num.replace(".", "")
    else:
        num = num.replace(",", ".")
    try:
        return float(num)
    except ValueError:
        return None


def spanish_date(raw):
    """'27 oct 2026' → '2026-10-27'. Devuelve '' si no se reconoce."""
    m = re.search(r"(\d{1,2})\s+(?:de\s+)?([a-z]{3})[a-z]*\.?\s+(?:de\s+)?(\d{4})", norm(raw))
    if not m or m.group(2) not in MESES:
        return ""
    return f"{m.group(3)}-{MESES[m.group(2)]:02d}-{int(m.group(1)):02d}"


def cut_related(text):
    """Quita los bloques de otras ofertas que la página añade al final."""
    for marker in ["Te sugerimos", "Convocatorias destacadas", "Únete a nuestros", "Guarda tus oportunidades"]:
        i = text.find(marker)
        if i > 0:
            text = text[:i]
    return text


def parse_offer(url, html):
    soup = BeautifulSoup(html, "html.parser")

    # Datos estructurados (JSON-LD), presentes en el formato 'oportunidad-laboral'.
    jp = {}
    for tag in soup.find_all("script", type="application/ld+json"):
        raw = tag.string or ""
        if '"JobPosting"' not in raw:
            continue
        jp = {
            "titulo": first_group(r'"title"\s*:\s*"([^"]*)"', raw),
            "fecha_publicacion": first_group(r'"datePosted"\s*:\s*"([^"]*)"', raw),
            "vigente_hasta": first_group(r'"validThrough"\s*:\s*"([^"]*)"', raw),
            "tipo_contrato": first_group(r'"employmentType"\s*:\s*"([^"]*)"', raw),
            "institucion": first_group(r'"hiringOrganization"\s*:\s*\{[^}]*?"name"\s*:\s*"([^"]*)"', raw, re.S),
            "departamento": first_group(r'"addressRegion"\s*:\s*"([^"]*)"', raw),
        }

    for s in soup(["script", "style"]):
        s.decompose()
    text = cut_related(re.sub(r"\s+", " ", soup.get_text(" ")).strip())

    h1 = soup.find("h1")
    titulo = jp.get("titulo") or (h1.get_text(" ", strip=True) if h1 else "")

    # Formato 'oportunidad-laboral': bloques con títulos claros.
    req = section(text, "Requisitos para el puesto",
                  ["Condiciones del contrato", "¿Cómo postular", "Recomendaciones para postular"])
    cond = section(text, "Condiciones del contrato",
                   ["¿Cómo postular", "Recomendaciones para postular", "Descarga aquí"])
    source = cond or text

    remuneracion = first_group(r"Remuneraci[oó]n:?\s*(.{1,60}?)\s*(?:Nro|N[uú]mero de vacantes|Modalidad|$)", source)
    vacantes = first_group(r"(?:Nro|N[uú]mero) de vacantes:?\s*(\d+)", text)
    lugar = first_group(r"Lugar de prestaci[oó]n del servicio:?\s*(.{1,120}?)\s*Remuneraci", source)
    modalidad = jp.get("tipo_contrato") or first_group(
        r"Modalidad de contrato:?\s*([A-Za-zÁÉÍÓÚáéíóúÑñ0-9 ]{2,30}?)\s*(?:Ingresa|Recomendaciones|$)", text)

    # Formato 'oferta-de-empleo' (listados de puestos con etiquetas distintas).
    if not req:
        req = section(text, "Se requiere:", ["Para mayor detalle", "Subvenci", "Sueldo", "Remuneraci",
                                             "Lugar de pr", "Finaliza", "PUBLICIDAD", "Recomendaciones"])
    if not remuneracion:
        remuneracion = first_group(r"(?:Sueldo|Remuneraci[oó]n|Subvenci[oó]n)\s*:?\s*(S/\.?\s*[\d.,]+\s*\w*)", text)
    if not vacantes:
        vacantes = first_group(r"(?:Cantidad de plazas|N[º°]? de vacantes:?|Vacantes)\s*:?\s*(\d+)", text)
    if not lugar:
        lugar = first_group(r"Lugar de pr[aá]cticas:?\s*(.{1,80}?)\s*(?:Finaliza|Para mayor|$)", text)
    if not modalidad:
        modalidad = first_group(r"Tipo de contrato\s+([A-Z]+)", text) or first_group(r"Contrato\s+([A-Z]+)", text)
    vigente_hasta = jp.get("vigente_hasta") or spanish_date(
        first_group(r"(?:Vigencia Finaliza el|Finaliza el|Vigente hasta:?)\s*(\d{1,2}\s+\w+\.?\s+\d{4})", text))
    fecha_pub = jp.get("fecha_publicacion", "")

    exp_general = first_group(r"General:?\s*0?(\d+)\s*a[ñn]os", req)
    exp_especifica = first_group(r"Espec[ií]fica.*?0?(\d+)\s*a[ñn]os", req, re.S)
    formacion = section(req, "Formación Académica", ["Experiencia:", "Cursos", "Nota:"])
    sector_req = sector_of(req)

    # Archivos directos (PDF/DOCX) y páginas de bases de gob.pe, que contienen sus propios archivos.
    documentos = []
    for a in soup.find_all("a", href=True):
        href = urljoin(url, a["href"])
        p = urlparse(href)
        es_archivo = re.search(r"\.(pdf|docx?)$", p.path, re.I)
        es_pagina_bases = p.netloc.endswith("gob.pe") and "/informes-publicaciones/" in p.path
        if (es_archivo or es_pagina_bases) and href not in documentos:
            documentos.append(href)

    # Páginas de resumen: cada puesto (<article>) tiene su propio enlace y su propio ID.
    # Las tarjetas de "Convocatorias destacadas" / "Te sugerimos" van después de estos títulos: no son puestos.
    relacionadas = set()
    for m in soup.find_all(["h2", "h3"]):
        if any(k in m.get_text() for k in ["Convocatorias destacadas", "Te sugerimos"]):
            relacionadas.update(id(a) for a in m.find_all_next("article"))
    puestos = []
    for art in soup.select("article.convocatoria"):
        if id(art) in relacionadas:
            continue
        a = art.select_one("h2 a[href]")
        if not a:
            continue
        pu = urljoin(url, a["href"])
        if pu != url and OFFER_PATH.match(urlparse(pu).path) and pu not in puestos:
            puestos.append(pu)

    # Departamento: nombre oficial (Lima, Junín…) tomado del campo de la tarjeta o del texto de lugar.
    dep_label = first_group(r"Departamento\s+([A-Za-zÁÉÍÓÚáéíóúÑñ ]{3,25}?)\s+(?:Vacantes|Contrato|Sueldo|Más|Compartir|$)", text)
    departamento = departamento_de(" ".join([jp.get("departamento", ""), dep_label, lugar or ""]))

    institucion = jp.get("institucion") or titulo.split(" requiere")[0].split(" - ")[0]

    return {
        "titulo": titulo,
        "institucion": canonical_institution(institucion),
        "institucion_original": institucion,
        "fecha_publicacion": fecha_pub,
        "vigente_hasta": vigente_hasta,
        "tipo_contrato": modalidad,
        "lugar": lugar or jp.get("departamento", ""),
        "departamento": departamento,
        "vacantes": int(vacantes) if vacantes else None,
        "remuneracion_texto": remuneracion,
        "remuneracion_monto": money_to_float(remuneracion),
        "formacion_academica": formacion,
        "exp_general_anios": int(exp_general) if exp_general else None,
        "exp_especifica_anios": int(exp_especifica) if exp_especifica else None,
        "sector_experiencia": sector_req,
        "colegiatura": "Sí" if re.search(r"colegiatura|habilitaci", norm(req)) else "No",
        "requisitos_texto": req,
        "documentos_url": documentos,
        "puestos_url": puestos,
    }


YAEMPLEO_BASE = "https://www.yaempleo.net"


def yaempleo_offers():
    """Puestos de yaempleo.net según su mapa del sitio. El ID sale de la URL, porque no tiene número."""
    xml = get(YAEMPLEO_BASE + "/puestos-sitemap.xml")
    if not xml:
        return {}
    found = {}
    for url in urls_recientes(xml):
        found[1_000_000_000 + zlib.crc32(urlparse(url).path.encode("utf-8"))] = url
    return found


def parse_yaempleo(url, html):
    """Página de puesto de yaempleo.net. Devuelve los mismos campos que parse_offer."""
    soup = BeautifulSoup(html, "html.parser")
    for s in soup(["script", "style"]):
        s.decompose()
    text = re.sub(r"\s+", " ", soup.get_text(" ")).strip()

    h1 = soup.find("h1")
    titulo = h1.get_text(" ", strip=True) if h1 else ""
    # Hay dos diseños de página: 'Entidad :' con dos puntos, o 'ENTIDAD' en mayúsculas con el valor debajo.
    institucion = first_group(r"(?i)Entidad\s*:?\s*(.{2,120}?)\s+(?:Ubicaci[oó]n|Remuneraci|Regi[oó]n|Formaci)", text)
    ubicacion = first_group(r"(?i)Ubicaci[oó]n\s*:?\s*(.{2,40}?)\s+(?:Remuneraci|Formaci|Regi[oó]n|Fecha|Cierre)", text)
    region = first_group(r"(?i)Regi[oó]n\s*:?\s*(.{2,30}?)\s+(?:Fecha|Modalidad|Requisitos)", text)
    lugar = first_group(r"(?i)Lugar de labores\s*:?\s*(.{1,200}?)\s+Total de plazas", text)
    remuneracion = first_group(r"(?i)Remuneraci[oó]n\s*:?\s*(S/\.?\s*[\d.,]+)", text)
    vacantes = first_group(r"(?i)Total de plazas:?\s*(\d+)", text) or first_group(r"(?i)(\d+)\s+vacantes?\b", text)
    cierre = first_group(r"(?i)Cierre de (?:convocatoria|postulaci[oó]n)\s*:?\s*(\d{1,2}\s+\S+\s+\d{4})", text)
    vigente_hasta = spanish_date(cierre)
    # Programa MAC: si la página no trae la fecha de cierre, se usa el 18 de diciembre de 2026.
    if not vigente_hasta and "programa mac" in norm(institucion):
        vigente_hasta = "2026-12-18"

    req = section(text, "Requisitos", ["¿Cómo postular", "Importante:"])
    formacion = section(req, "Formación académica:", ["Cursos y", "Experiencia general"])
    exp_general = first_group(r"Experiencia general:\s*0?(\d+)\s*a[ñn]os", req)
    exp_especifica = first_group(r"Experiencia espec[ií]fica:\s*0?(\d+)\s*a[ñn]os", req)

    documentos = []
    for a in soup.find_all("a", href=True):
        href = urljoin(url, a["href"])
        if re.search(r"\.(pdf|docx?)$", urlparse(href).path, re.I) and href not in documentos:
            documentos.append(href)

    return {
        "titulo": titulo,
        "institucion": canonical_institution(institucion),
        "institucion_original": institucion,
        "fecha_publicacion": "",
        "vigente_hasta": vigente_hasta,
        "tipo_contrato": "",
        "lugar": lugar or ubicacion,
        "departamento": departamento_de(" ".join([region, ubicacion, lugar])),
        "vacantes": int(vacantes) if vacantes else None,
        "remuneracion_texto": remuneracion,
        "remuneracion_monto": money_to_float(remuneracion),
        "formacion_academica": formacion,
        "exp_general_anios": int(exp_general) if exp_general else None,
        "exp_especifica_anios": int(exp_especifica) if exp_especifica else None,
        "sector_experiencia": sector_of(req),
        "colegiatura": "Sí" if re.search(r"colegiatura|habilitaci", norm(req)) else "No",
        "requisitos_texto": req,
        "documentos_url": documentos,
        "puestos_url": [],
    }


def parse_any(url, html):
    """Elige el analizador según el sitio de la oferta."""
    if urlparse(url).netloc.endswith("yaempleo.net"):
        return parse_yaempleo(url, html)
    return parse_offer(url, html)


def departamento_de(texto):
    """Nombre oficial del departamento que aparece en el texto, o '' si no hay ninguno."""
    t = norm(texto)
    for dep in CONFIG["departamentos"]:
        if re.search(r"\b" + re.escape(norm(dep)) + r"\b", t):
            return dep
    return ""


def perfil_de_oferta(titulo, texto):
    """Hasta 3 palabras que resumen el perfil: primero el cargo (título), luego el documento de perfil."""
    etiquetas = []
    t = norm(texto)
    i = t.find("perfil")
    seccion = t[i:i + 2500] if i >= 0 else ""  # solo la sección de perfil, no todo el documento
    fuentes = [norm(cargo_de(titulo)), seccion]
    for fuente in fuentes:
        for patron, etiqueta in CONFIG["perfiles"]:
            if len(etiquetas) == 3:
                break
            if etiqueta not in etiquetas and re.search(patron, fuente):
                etiquetas.append(etiqueta)
    return ", ".join(etiquetas)


NIVELES_INGLES = {"basico": "Básico", "intermedio": "Intermedio", "avanzado": "Avanzado"}


def ingles_de(texto):
    """Nivel de inglés que pide el documento; vacío si no se menciona."""
    t = norm(texto)
    for m in re.finditer(r"ingles", t):
        ventana = t[max(0, m.start() - 120): m.end() + 120]
        nivel = re.search(r"basico|intermedio|avanzado", ventana)
        if nivel:
            return NIVELES_INGLES[nivel.group(0)]
    return ""


def perfil_de(texto):
    """Palabras clave del perfil. Si el documento tiene una sección 'Perfil', solo se mira desde ahí."""
    t = norm(texto)
    i = t.find("perfil")
    segmento = texto[i:i + 3000] if i >= 0 else texto
    return ", ".join(hits(segmento, CONFIG["perfil_terminos"]))


def documento_de_perfil(docs):
    """Elige entre los documentos de bases el que describe el perfil del puesto.

    Prioridad: nombre con 'perfil'; luego texto con 'perfil del puesto' o 'conocimientos'.
    Devuelve (link, ruta, texto) o None.
    """
    for link, ruta, txt in docs:
        if "perfil" in norm(Path(ruta).name):
            return link, ruta, txt
    for link, ruta, txt in docs:
        if re.search(r"perfil del puesto|perfil de puesto|conocimientos", norm(txt)):
            return link, ruta, txt
    return None


def conocimientos_de(texto):
    """Conocimientos técnicos que pide el perfil. Si hay una zona 'Conocimientos', se busca solo ahí;
    si no, en todo el texto (los formatos de perfil no son uniformes)."""
    t = norm(texto)
    m = re.search(r"conocimientos?", t)
    segmento = t[m.start():m.start() + 1500] if m else t
    return hits(segmento, CONFIG["conocimientos_terminos"])


def canonical_institution(name):
    key = norm(name)
    for alias, canon in CONFIG["instituciones_alias"].items():
        if alias in key:
            return canon
    return (name or "").strip() or "Sin institución"


def sector_of(text):
    """Sector de experiencia: solo público, solo privado, público y privado, público o privado,
    o no especificado. Se analizan solo las frases que hablan de experiencia."""
    t = norm(text)
    frases = [f for f in re.split(r"[.;\n]", t) if "experiencia" in f and "sector" in f]
    if not frases:
        return "No especificado"
    t = " ".join(frases)
    if re.search(r"publico\s*(?:y/?o|o|/)\s*(?:sector\s+)?privado|privado\s*(?:y/?o|o|/)\s*(?:sector\s+)?publico", t):
        return "Público o privado"
    if re.search(r"publico\s*(?:y|,)\s*(?:sector\s+)?privado|privado\s*(?:y|,)\s*(?:sector\s+)?publico", t):
        return "Público y privado"
    pub = "publico" in t
    priv = "privado" in t
    if pub and priv:
        return "Público y privado"
    if pub:
        return "Público"
    if priv:
        return "Privado"
    return "No especificado"


EXCL_JSON = json.loads((BASE_DIR / CONFIG["exclusiones_file"]).read_text(encoding="utf-8"))
EXCLUSIONES = EXCL_JSON["terminos"]
EXCL_CATEGORIA = {norm(e["termino"]): e["categoria"] for e in EXCLUSIONES}
# Fuera de perfil: se excluyen aunque el cargo tenga un término de interés (p. ej. "sistemas de televisión").
TERMINOS_FUERTES = EXCL_JSON.get("terminos_fuertes", [])


def cargo_de(titulo):
    """El cargo es lo que va después del último ':' (sin el nombre de la entidad)."""
    return titulo.rsplit(":", 1)[1].strip() if ":" in titulo else titulo


def excluded_reason(titulo, formacion=""):
    """Motivo de exclusión, evaluado sobre el cargo (no sobre la entidad).

    Protegen de exclusión (en este orden):
      - el cargo tiene un término de interés, o
      - la formación académica menciona una carrera afín.
    Si nada protege, se excluye por la bitácora (exclusiones.json) o por formación no afín.
    """
    cargo = cargo_de(titulo)
    fuera = hits(cargo, TERMINOS_FUERTES)
    if fuera:
        return f"Fuera de perfil: {', '.join(fuera)}"
    if hits(cargo, CONFIG["terminos_interes"]):
        return ""
    if formacion and hits(formacion, CONFIG["formacion_afin"]):
        return ""
    found = hits(cargo, list(EXCL_CATEGORIA))
    if found:
        cats = sorted({EXCL_CATEGORIA[t] for t in found})
        return f"{', '.join(cats)} ({', '.join(found)})"
    if formacion and not hits(formacion, CONFIG["formacion_afin"]):
        return f"Formación no afín: {formacion[:200]}"
    return ""


def classify_area(titulo, requisitos, bases_text, formacion=""):
    """Devuelve (área, términos, motivo_exclusión, términos_en_bases).

    Excluida: bitácora o formación no afín.
    Relevante: el título tiene términos de interés.
    Revisar: el título no, pero la formación académica del puesto menciona una carrera afín.
    No relevante: sin coincidencias. Conocimientos o herramientas (ofimática, sistemas, etc.)
    solo se informan en la última columna y no deciden el área.
    """
    inc_title = hits(cargo_de(titulo), CONFIG["terminos_interes"])
    motivo = excluded_reason(titulo, formacion)
    if motivo:
        return "Excluida", "", motivo, ""
    inc_form = hits(formacion, CONFIG["formacion_afin"])
    if inc_title:
        area = "Relevante"
    elif inc_form:
        area = "Revisar"
    else:
        area = "No relevante"
    terminos = ", ".join(sorted(set(inc_title) | set(inc_form)))
    otros = hits(requisitos + " " + bases_text, CONFIG["terminos_interes"])
    otros = [t for t in otros if t not in terminos.split(", ")]
    return area, terminos, "", ", ".join(otros)


def cursos_de(text, limit=5):
    """Oraciones que mencionan cursos, programas o especializaciones."""
    frases = re.split(r"(?<=[.;])\s+", text)
    keys = ("curso", "diplomado", "especializaci", "maestr", "certificaci")
    out = [f[:250] for f in frases if any(k in norm(f) for k in keys)]
    return " | ".join(out[:limit])


# ---------------------------------------------------------------- documentos

def extract_text(path):
    try:
        if path.suffix.lower() == ".pdf":
            return "\n".join((p.extract_text() or "") for p in PdfReader(str(path)).pages)
        if path.suffix.lower() == ".docx":
            doc = Document(str(path))
            parts = [p.text for p in doc.paragraphs]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(c.text for c in row.cells))
            return "\n".join(parts)
    except Exception as exc:
        log(f"  no se pudo leer {path.name}: {exc}")
    return ""


def download_documents(offer_id, institucion, titulo, links):
    """Guarda las bases en data/bases/<institución>/<id>_<cargo>/.

    Devuelve una lista de (url, ruta_relativa, texto_extraido), una por documento descargado.
    """
    # Rutas cortas: Windows limita a 260 caracteres. Se usa el ID como referencia principal.
    folder = OUT_DIR / "bases" / safe_name(institucion, 40) / f"{offer_id}_{safe_name(titulo, 30)}"
    result = []
    # Si el enlace es una página (p. ej. gob.pe), se leen los archivos que contiene.
    archivos = []
    for link in links:
        if re.search(r"\.(pdf|docx?)$", urlparse(link).path, re.I):
            archivos.append(link)
            continue
        html = get(link)
        if not html:
            continue
        for a in BeautifulSoup(html, "html.parser").find_all("a", href=True):
            href = urljoin(link, a["href"])
            if re.search(r"\.(pdf|docx?)(\?|$)", href, re.I) and href not in archivos:
                archivos.append(href)
    for link in archivos:
        nombre = safe_name(unquote(Path(urlparse(link).path).name), 60) or "documento"
        dest = folder / nombre
        try:
            if not dest.exists():
                content = get(link)
                if not content:
                    log(f"  no se pudo descargar {link}")
                    continue
                folder.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(content)
            result.append((link, str(dest.relative_to(BASE_DIR)), extract_text(dest)))
        except OSError as exc:
            log(f"  no se pudo guardar {nombre} (offer {offer_id}): {exc}")
    return result


# ---------------------------------------------------------------- base de datos

def init_db(conn):
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS offers (
            id INTEGER PRIMARY KEY,
            url TEXT NOT NULL,
            first_seen TEXT NOT NULL,
            last_seen TEXT NOT NULL,
            valid_through TEXT,
            data TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS runs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT NOT NULL,
            descubiertas INTEGER,
            procesadas INTEGER,
            nuevas INTEGER,
            errores INTEGER
        );
    """)


def upsert_offer(conn, offer_id, url, data, today):
    conn.execute(
        """INSERT INTO offers (id, url, first_seen, last_seen, valid_through, data)
           VALUES (?, ?, ?, ?, ?, ?)
           ON CONFLICT(id) DO UPDATE SET
             url = excluded.url,
             last_seen = excluded.last_seen,
             valid_through = excluded.valid_through,
             data = excluded.data""",
        (offer_id, url, AHORA, AHORA, data.get("vigente_hasta", ""), json.dumps(data, ensure_ascii=False)),
    )


def is_open(valid_through, today):
    return not valid_through or valid_through[:10] >= today


# ---------------------------------------------------------------- Excel

COLUMNS = [
    ("id", "ID"), ("url", "Enlace convocatoria"), ("institucion", "Institución"), ("titulo", "Cargo / convocatoria"),
    ("estado", "Estado"), ("area", "Área de interés"),
    ("tipo_contrato", "Tipo de contrato"), ("departamento", "Departamento"),
    ("lugar", "Lugar (detalle)"), ("vacantes", "Vacantes"),
    ("remuneracion_monto", "Remuneración (S/)"), ("remuneracion_texto", "Remuneración (texto)"),
    ("fecha_publicacion", "Publicación"), ("vigente_hasta", "Vigente hasta"),
    ("formacion_academica", "Formación académica"), ("exp_general_anios", "Exp. general (años)"),
    ("exp_especifica_anios", "Exp. específica (años)"), ("sector_experiencia", "Sector de experiencia"),
    ("colegiatura", "Colegiatura / habilitación"), ("perfil", "Perfil"), ("ingles", "Inglés"),
    ("conocimientos", "Conocimientos"),
    ("cursos_programas", "Cursos / programas"), ("documentos", "Cantidad de documentos"),
    ("carpeta_bases", "Carpeta de bases"), ("fecha_extraccion", "Fecha de extracción"),
]


LINK_FONT = Font(color="0563C1", underline="single")


def link_cell(cell, alias, target):
    """Muestra un alias legible y enlaza a la ruta o URL real."""
    cell.value = alias
    cell.hyperlink = target
    cell.font = LINK_FONT


def en_ventana(d, first_seen, inicio, fin):
    """Con fecha de publicación con hora, manda esa fecha. Sin ella, manda la detección: solo entra si es nueva en la ventana."""
    pub = (d.get("fecha_publicacion") or "").replace("T", " ")
    if len(pub) >= 16:
        return inicio <= pub[:19] <= fin
    return inicio <= (first_seen or "") <= fin


def export_excel(conn, today, destino, solo_nuevas=False):
    """Escribe el Excel de ofertas en 'destino'. Con solo_nuevas, solo las detectadas en la ventana diaria."""
    rows, excluidas, pendientes = [], [], []
    inicio, fin = ventana_diaria()
    for offer_id, url, first_seen, data_json in conn.execute("SELECT id, url, first_seen, data FROM offers"):
        d = json.loads(data_json)
        if solo_nuevas and not en_ventana(d, first_seen, inicio, fin):
            continue
        d["id"] = offer_id
        d["url"] = url
        d["estado"] = estado(d.get("vigente_hasta"), today)
        if d.get("pendiente"):
            pendientes.append(d)
        if not d.get("titulo") or d.get("area") == "Resumen":
            continue  # sin datos todavía, o página de resumen (sus puestos ya están en la lista)
        (excluidas if d.get("area") == "Excluida" else rows).append(d)
    rows.sort(key=lambda d: (d.get("fecha_publicacion") or ""), reverse=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "convocatorias"
    headers = [h for _, h in COLUMNS]
    ws.append(headers)
    url_col = [k for k, _ in COLUMNS].index("url") + 1
    carpeta_col = [k for k, _ in COLUMNS].index("carpeta_bases") + 1
    for d in rows:
        ws.append([d.get(k) if d.get(k) not in ("", None) else None for k, _ in COLUMNS])
        r = ws.max_row
        if d.get("url"):
            link_cell(ws.cell(r, url_col), "Ver convocatoria", d["url"])
        if d.get("carpeta_bases"):
            link_cell(ws.cell(r, carpeta_col), "Abrir carpeta", (BASE_DIR / d["carpeta_bases"]).as_uri())
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for i, width in enumerate([10, 40, 28, 50, 12, 16, 30, 14, 22, 10, 14, 22, 14, 14, 40, 14, 14, 18, 22, 60, 60, 12, 50, 18], 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = width
    ws.freeze_panes = "B2"
    if rows:
        ref = f"A1:{ws.cell(len(rows) + 1, len(headers)).coordinate}"
        table = Table(displayName="Convocatorias", ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)

    wp = wb.create_sheet("pendientes")
    wp.append(["ID", "Cargo / convocatoria", "Motivo pendiente", "Último intento", "Fecha de extracción", "Enlace convocatoria"])
    for d in sorted(pendientes, key=lambda d: d["id"]):
        wp.append([d["id"], d.get("titulo") or None, d.get("pendiente"), d.get("ultimo_intento"), d.get("fecha_extraccion"), None])
        if d.get("url"):
            link_cell(wp.cell(wp.max_row, 6), "Ver convocatoria", d["url"])

    we = wb.create_sheet("exclusiones")
    we.append(["ID", "Cargo", "Institución", "Motivo (bitácora)", "Fecha de extracción", "Enlace convocatoria"])
    for d in sorted(excluidas, key=lambda d: d.get("titulo") or ""):
        we.append([d["id"], d.get("titulo"), d.get("institucion"), d.get("motivo_exclusion"), d.get("fecha_extraccion"), None])
        if d.get("url"):
            link_cell(we.cell(we.max_row, 6), "Ver convocatoria", d["url"])

    wd = wb.create_sheet("documentos")
    wd.append(["ID", "Institución", "Cargo", "Archivo local", "Caracteres extraídos", "Fecha de extracción", "Enlace original"])
    for offer_id, inst, cargo, ruta, caracteres, url in conn.execute(
            "SELECT offer_id, institucion, cargo, ruta, caracteres, url FROM docs ORDER BY offer_id"):
        fila = conn.execute("SELECT json_extract(data, '$.fecha_extraccion') FROM offers WHERE id = ?", (offer_id,)).fetchone()
        wd.append([offer_id, inst, cargo, Path(ruta).name, caracteres, fila[0] if fila else None, None])
        link_cell(wd.cell(wd.max_row, 4), Path(ruta).name, (BASE_DIR / ruta).as_uri())
        link_cell(wd.cell(wd.max_row, 7), "Ver documento", url)

    wl = wb.create_sheet("log")
    wl.append(["Fecha", "Descubiertas", "Procesadas", "Nuevas", "Errores"])
    for row in conn.execute("SELECT fecha, descubiertas, procesadas, nuevas, errores FROM runs ORDER BY id DESC LIMIT 100"):
        wl.append(list(row))

    wb.save(destino)
    return len(rows)


def exportar_excel_todo(conn, today):
    """Dos archivos: el completo (acumulado, nombre fijo) y el del día (solo ofertas nuevas hoy)."""
    total = export_excel(conn, today, OUT_DIR / "convocatorias_completo.xlsx")
    export_excel(conn, today, excel_del_dia(today), solo_nuevas=True)
    return total


def es_seleccionada(d, first_seen, today):
    """Criterios de selección de config.json > seleccion (estado, antigüedad, tipo, sector, colegiatura)."""
    sel = CONFIG["seleccion"]
    if d.get("area") in ("Excluida", "Resumen") or not d.get("titulo"):
        return False
    if estado(d.get("vigente_hasta"), today) != sel["estado"]:
        return False
    limite = (dt.date.fromisoformat(today) - dt.timedelta(days=sel["dias_antiguedad"])).isoformat()
    if (d.get("fecha_publicacion") or first_seen or "")[:10] < limite:
        return False
    tipo = norm(d.get("tipo_contrato") or "") + " " + norm(d["titulo"])
    if any(norm(t) in tipo for t in sel["excluir_tipo_contrato"]):
        return False
    if d.get("sector_experiencia") in sel["sectores_excluidos"]:
        return False
    if d.get("colegiatura") == sel["excluir_colegiatura"]:
        return False
    # Sin departamento identificable se incluye para revisión manual.
    if d.get("departamento") and d["departamento"] not in sel["departamentos_permitidos"]:
        return False
    return True


def estado(vigente, today):
    if not vigente:
        return "Sin dato"
    return "Vigente" if vigente[:10] >= today else "Cerrada"


# ---------------------------------------------------------------- principal

def motivo_departamento(d):
    """Motivo de exclusion si el departamento no esta permitido; vacio si lo esta o no se identifico."""
    dep = d.get("departamento")
    if dep and dep not in CONFIG["seleccion"]["departamentos_permitidos"]:
        return f"Departamento fuera de selección: {dep}"
    return ""


def process_offer(conn, offer_id, url, download, today):
    """Procesa una oferta completa. Devuelve (excluida, motivo_pendiente, puestos_hijos).

    Lanza excepción si la página no se puede leer o algo falla; main() la registra como pendiente.
    Una página de resumen (varios puestos) no se guarda como fila: sus puestos se procesan aparte.
    """
    html = get(url)
    if not html:
        raise RuntimeError("no se pudo leer la página de la convocatoria")
    data = parse_any(url, html)

    if data["puestos_url"]:
        hijos = [(int(OFFER_PATH.match(urlparse(p).path).group(2)), p) for p in data["puestos_url"]]
        resumen = {"titulo": data["titulo"], "institucion": data["institucion"], "area": "Resumen",
                   "puestos": len(hijos), "fecha_extraccion": today}
        upsert_offer(conn, offer_id, url, resumen, today)
        return False, "", hijos

    motivo = excluded_reason(data["titulo"], data["formacion_academica"]) or motivo_departamento(data)
    if motivo:
        data.update({"area": "Excluida", "terminos_area": "", "terminos_bases": "",
                     "motivo_exclusion": motivo,
                     "fecha_extraccion": today, "documentos": len(data["documentos_url"])})
        data.pop("documentos_url", None)
        upsert_offer(conn, offer_id, url, data, today)
        return True, "", []

    bases_text = ""
    data["carpeta_bases"] = ""
    faltan = 0
    docs = []
    # Solo se descargan bases de las ofertas que quedarían como Relevante o Revisar (ahorra descargas).
    area_previa = classify_area(data["titulo"], data["requisitos_texto"], "", data["formacion_academica"])[0]
    if download and data["documentos_url"] and area_previa in ("Relevante", "Revisar"):
        docs = download_documents(offer_id, data["institucion"], data["titulo"], data["documentos_url"])
        for link, ruta, txt in docs:
            conn.execute("INSERT OR REPLACE INTO docs VALUES (?,?,?,?,?,?,?)",
                         (offer_id, link, ruta, data["titulo"], data["institucion"], len(txt), txt))
            bases_text += "\n" + txt
        if docs:
            data["carpeta_bases"] = str(Path(docs[0][1]).parent)
        faltan = max(0, len(data["documentos_url"]) - len(docs))

    full = data["requisitos_texto"] + " " + bases_text
    data["materias_especialidades"] = ", ".join(hits(full, CONFIG["especialidades"]))
    data["cursos_programas"] = cursos_de(full)
    if bases_text and data["sector_experiencia"] == "No especificado":
        data["sector_experiencia"] = sector_of(bases_text)
    (data["area"], data["terminos_area"], data["motivo_exclusion"],
     data["terminos_bases"]) = classify_area(data["titulo"], data["requisitos_texto"], bases_text,
                                             data["formacion_academica"])
    # Perfil y conocimientos se sacan del documento de perfil; si no hay uno, de todo el texto de bases.
    perfil_doc = documento_de_perfil(docs)
    texto_perfil = perfil_doc[2] if perfil_doc else (bases_text or data["requisitos_texto"])
    data["documento_perfil"] = Path(perfil_doc[1]).name if perfil_doc else ""
    data["perfil"] = perfil_de_oferta(data["titulo"], texto_perfil)
    data["ingles"] = ingles_de(texto_perfil)
    data["conocimientos"] = ", ".join(sorted(set(conocimientos_de(texto_perfil)) | set(conocimientos_de(data["requisitos_texto"]))))
    data["documentos"] = len(data["documentos_url"])
    data["fecha_extraccion"] = today
    data.pop("documentos_url", None)
    # Bases sin descargar: la oferta queda pendiente para reintentar en la siguiente pasada.
    if faltan:
        data["pendiente"] = f"{faltan} base(s) sin descargar"
    upsert_offer(conn, offer_id, url, data, today)
    return False, data.get("pendiente", ""), []


def mark_pending(conn, offer_id, url, motivo, today):
    """Marca una oferta como pendiente sin perder los datos que ya tuviera."""
    row = conn.execute("SELECT data FROM offers WHERE id = ?", (offer_id,)).fetchone()
    data = json.loads(row[0]) if row else {"titulo": ""}
    data["pendiente"] = motivo
    data["ultimo_intento"] = today
    upsert_offer(conn, offer_id, url, data, today)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sin-documentos", action="store_true", help="no descargar PDF/DOCX de las bases")
    ap.add_argument("--reclasificar", action="store_true",
                    help="reaplicar exclusiones.json a lo guardado, sin consultar el sitio")
    args = ap.parse_args()

    global LOG_FILE
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    LOG_FILE = open(LOG_DIR / f"ejecucion_{dt.datetime.now():%Y%m%d_%H%M%S}.log", "w", encoding="utf-8")
    try:
        _ejecutar(args)
    finally:
        LOG_FILE.close()


def _ejecutar(args):
    if args.reclasificar:
        reclasificar()
        return
    download = CONFIG["download_documents"] and not args.sin_documentos

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    init_db(conn)
    conn.execute("CREATE TABLE IF NOT EXISTS docs (offer_id INTEGER, url TEXT, ruta TEXT, cargo TEXT, "
                 "institucion TEXT, caracteres INTEGER, texto TEXT, PRIMARY KEY (offer_id, url))")
    today = dt.date.today().isoformat()

    log("Descubriendo convocatorias (sitemap + listados)...")
    # Solo ofertas recientes según los mapas del sitio. Los listados no traen fecha, así que
    # solo se aceptan si la oferta también aparece en un mapa reciente.
    recientes = sitemap_offers()
    recientes.update(yaempleo_offers())
    discovered = dict(recientes)
    for oid, ourl in crawl_listings(CONFIG["seed_pages"]).items():
        if oid in recientes:
            discovered[oid] = ourl
    log(f"Ofertas descubiertas: {len(discovered)}")

    # Pendientes guardadas: se reintentan con la URL que ya tienen, aunque el rastreo no las liste de nuevo.
    for oid, ourl in conn.execute(
            "SELECT id, url FROM offers WHERE json_extract(data, '$.pendiente') IS NOT NULL"):
        discovered.setdefault(oid, ourl)

    # Excluidas: no se vuelven a consultar ni se descargan sus bases.
    # Se reprocesan: nuevas, vigentes (salvo excluidas) y las marcadas como pendientes en una pasada anterior.
    known = {row[0]: (row[1], row[2], row[3]) for row in conn.execute(
        "SELECT id, valid_through, json_extract(data, '$.area'), json_extract(data, '$.pendiente') FROM offers")}
    # Solo ofertas nuevas, y pendientes (error o bases sin descargar) que sigan vigentes.
    # Una pendiente ya cerrada no se vuelve a leer: cambiaría su fecha de extracción sin aportar nada.
    pendientes = [i for i in discovered
                  if i not in known
                  or (known[i][2] is not None and is_open(known[i][0], today))]
    nuevas = sum(1 for i in pendientes if i not in known)
    log(f"Por procesar: {len(pendientes)} (nuevas: {nuevas}; reintentos y vigentes: {len(pendientes) - nuevas})")

    errores = 0
    excluidas = 0
    incompletas = 0
    cola = deque(sorted(pendientes, reverse=True))
    en_cola = set(cola)
    total = len(cola)
    n = 0
    while cola:
        offer_id = cola.popleft()
        n += 1
        url = discovered[offer_id]
        # Bloqueada por robots.txt: no se pide ni queda como pendiente, así no se reintenta en cada ejecución.
        if not permitido(url):
            log(f"  omitida por robots.txt: {url}")
            continue
        # Un fallo en una oferta no detiene la ejecución: queda marcada y se continúa con la siguiente.
        try:
            es_excluida, motivo_pendiente, hijos = process_offer(conn, offer_id, url, download, today)
            excluidas += int(es_excluida)
            if motivo_pendiente:
                incompletas += 1
                log(f"  incompleta {offer_id}: {motivo_pendiente}")
            # Puestos de una página de resumen: se procesan en esta misma pasada.
            for cid, curl in hijos:
                discovered[cid] = curl
                if cid not in en_cola and (cid not in known or known[cid][2] is not None
                                           or is_open(known[cid][0], today) and known[cid][1] != "Excluida"):
                    cola.append(cid)
                    en_cola.add(cid)
                    total += 1
        except Exception as exc:
            errores += 1
            mark_pending(conn, offer_id, url, str(exc)[:300], today)
            log(f"  pendiente {offer_id}: {exc}")
        conn.commit()
        if n % 25 == 0:
            log(f"  procesadas {n}/{total}")

    conn.execute("INSERT INTO runs (fecha, descubiertas, procesadas, nuevas, errores) VALUES (?,?,?,?,?)",
                 (today, len(discovered), len(pendientes), nuevas, errores))
    conn.commit()

    total = exportar_excel_todo(conn, today)
    seleccion = exportar_seleccion(conn, today)
    conn.close()
    log(f"Selección (config.json > seleccion): {seleccion} ofertas en Convocatorias_seleccion_{MOMENTO}.xlsx")
    log(f"Listo. Excluidas por bitácora en esta ejecución: {excluidas}. Con error: {errores}. "
        f"Incompletas (bases sin descargar): {incompletas}. Ofertas en Excel: {total}. Excel: {excel_del_dia(today)}")


def exportar_seleccion(conn, today):
    """Excel de selección: solo las ofertas que cumplen config.json > seleccion."""
    rows = []
    for oid, url, first_seen, data_json in conn.execute("SELECT id, url, first_seen, data FROM offers").fetchall():
        d = json.loads(data_json)
        if es_seleccionada(d, first_seen, today):
            d["id"], d["url"], d["estado"] = oid, url, estado(d.get("vigente_hasta"), today)
            rows.append(d)
    rows.sort(key=lambda d: d.get("fecha_publicacion") or "", reverse=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "seleccion"
    keys = [k for k, _ in COLUMNS]
    ws.append([h for _, h in COLUMNS])
    for d in rows:
        ws.append([d.get(k) if d.get(k) not in ("", None) else None for k in keys])
        r = ws.max_row
        link_cell(ws.cell(r, keys.index("url") + 1), "Ver convocatoria", d["url"])
        if d.get("carpeta_bases"):
            link_cell(ws.cell(r, keys.index("carpeta_bases") + 1), "Abrir carpeta", (BASE_DIR / d["carpeta_bases"]).as_uri())
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "B2"
    if rows:
        ref = f"A1:{ws.cell(len(rows) + 1, len(keys)).coordinate}"
        table = Table(displayName="Seleccion", ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(table)
    wb.save(OUT_DIR / f"Convocatorias_seleccion_{MOMENTO}.xlsx")
    return len(rows)


def reclasificar():
    """Reaplica la bitácora de exclusiones a lo ya guardado, sin consultar el sitio."""
    today = dt.date.today().isoformat()
    conn = sqlite3.connect(DB_PATH)
    init_db(conn)
    for offer_id, url, data_json in conn.execute("SELECT id, url, data FROM offers").fetchall():
        d = json.loads(data_json)
        if d.get("area") == "Resumen":
            continue
        # Las filas guardadas antes de este cambio no tienen el texto de requisitos: se vuelve a leer la página.
        if "requisitos_texto" not in d and d.get("area") != "Excluida":
            html = get(url)
            if html:
                fresh = parse_any(url, html)
                d["requisitos_texto"] = fresh["requisitos_texto"]
        bases = "\n".join(t for (t,) in conn.execute("SELECT texto FROM docs WHERE offer_id = ?", (offer_id,)))
        (d["area"], d["terminos_area"], d["motivo_exclusion"],
         d["terminos_bases"]) = classify_area(d["titulo"], d.get("requisitos_texto", ""), bases,
                                              d.get("formacion_academica", ""))
        motivo_dep = motivo_departamento(d)
        if motivo_dep:
            d["area"], d["motivo_exclusion"] = "Excluida", motivo_dep
        if d["area"] != "Excluida":
            d["conocimientos"] = ", ".join(sorted(set(conocimientos_de(bases)) |
                                                  set(conocimientos_de(d.get("requisitos_texto", "")))))
        if d["area"] != "Excluida":
            docs_rows = conn.execute("SELECT url, ruta, texto FROM docs WHERE offer_id = ?", (offer_id,)).fetchall()
            perfil_doc = documento_de_perfil(docs_rows)
            texto_perfil = perfil_doc[2] if perfil_doc else (bases or d.get("requisitos_texto", ""))
            d["perfil"] = perfil_de_oferta(d["titulo"], texto_perfil)
            d["ingles"] = ingles_de(texto_perfil)
        d["sector_experiencia"] = sector_of(d.get("requisitos_texto", ""))
        if d["sector_experiencia"] == "No especificado" and bases:
            d["sector_experiencia"] = sector_of(bases)
        d.pop("terminos_area", None)
        d.pop("terminos_bases", None)
        d.pop("materias_especialidades", None)
        conn.execute("UPDATE offers SET data = ? WHERE id = ?", (json.dumps(d, ensure_ascii=False), offer_id))
    conn.commit()
    total = exportar_excel_todo(conn, today)
    seleccion = exportar_seleccion(conn, today)
    conn.close()
    log(f"Selección:{seleccion} ofertas. Reclasificado. Ofertas en Excel: {total}. Excel: {excel_del_dia(today)}")


if __name__ == "__main__":
    main()
