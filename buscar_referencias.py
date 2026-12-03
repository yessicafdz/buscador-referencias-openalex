#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Buscador y descargador de referencias científicas de ACCESO ABIERTO usando OpenAlex.

Qué hace:
  1. Consulta OpenAlex (base de datos académica abierta) con búsquedas
     organizadas por temas, definidas en un archivo JSON (temas.json).
  2. Se queda con trabajos de acceso abierto (artículos y revisiones).
  3. Los ordena por relevancia, número de citas y disponibilidad de PDF.
  4. Descarga los PDFs a una carpeta por tema, respetando una cuota por tema.
  5. Genera:
       - indice_referencias.csv   (se abre en Excel: título, autores, año,
                                   revista, DOI, citas, resumen, archivo)
       - referencias_zotero.ris   (Zotero > Archivo > Importar)

Requisitos: solo Python 3.8 o superior (no necesita instalar nada).

Uso:
    python buscar_referencias.py --temas temas.json
    python buscar_referencias.py --temas temas.json --key TU_API_KEY --email tu@correo.com
    python buscar_referencias.py --temas temas.json --solo-listar      (sin descargar)

La API key de OpenAlex es GRATIS: crea una cuenta en https://openalex.org
y copia la key en https://openalex.org/settings/api
También puedes guardarla en la variable de entorno OPENALEX_API_KEY.
Si el script se interrumpe, vuelve a correrlo: continúa donde se quedó.
"""

import argparse
import csv
import http.cookiejar
import json
import math
import os
import re
import socket
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

# ----------------------------------------------------------------------------
# Configuración general
# ----------------------------------------------------------------------------
API = "https://api.openalex.org/works"
CONTENT = "https://content.openalex.org/works/{wid}.pdf"

TOTAL_OBJETIVO = 100          # PDFs a descargar en total (si el JSON no indica otro)
MAX_DESCARGAS_PAGADAS = 80    # descargas vía servidor de OpenAlex ($0.01 c/u, salen del $1 diario gratis)
POR_PAGINA = 100              # máximo permitido por OpenAlex
MAX_BYTES_PDF = 80 * 1024 * 1024

# Filtro por defecto: acceso abierto, artículos y revisiones, de 2010 en adelante
FILTRO_BASE = "is_oa:true,type:article|review,publication_year:>2009"

CARPETA_CLAVE = "00_articulos_clave"
USER_AGENT = "buscador-referencias-openalex/1.0"

# ----------------------------------------------------------------------------
# Temas de búsqueda: se cargan desde un archivo JSON (ver temas_ejemplo.json)
# ----------------------------------------------------------------------------
TEMAS = []


def cargar_configuracion(ruta):
    """Lee el JSON de temas. Devuelve (config, temas, articulos_clave).

    Formato:
    {
      "nombre": "Mi proyecto",
      "carpeta_salida": "Referencias_MiProyecto",
      "total": 60,
      "variables": {"CDS": "(\"carbon dots\" OR CQDs)"},
      "temas": [
        {"carpeta": "01_tema", "cuota": 10,
         "busquedas": [{"consulta": "{CDS} AND biomass", "filtro": "...", "orden": null}]}
      ],
      "articulos_clave": [{"doi": "10.xxxx/yyyy", "palabra": "titulo", "nota": "por qué es clave"}]
    }
    """
    cfg = json.loads(Path(ruta).read_text(encoding="utf-8"))
    variables = cfg.get("variables") or {}

    def expandir(texto):
        for nombre, valor in variables.items():
            texto = texto.replace("{" + nombre + "}", valor)
        return texto

    temas = []
    for t in cfg.get("temas") or []:
        busquedas = []
        for b in t.get("busquedas") or []:
            if isinstance(b, str):
                b = {"consulta": b}
            busquedas.append((expandir(b["consulta"]), b.get("filtro") or FILTRO_BASE, b.get("orden")))
        temas.append({"carpeta": t["carpeta"], "cuota": int(t.get("cuota", 10)), "busquedas": busquedas})
    if not temas:
        raise ValueError("El archivo de temas no tiene ningún tema en la lista \"temas\".")

    claves = [(a["doi"], a.get("palabra", ""), a.get("nota", a["doi"])) for a in cfg.get("articulos_clave") or []]
    return cfg, temas, claves

HEADERS_NAVEGADOR = {
    "User-Agent": ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                   "(KHTML, like Gecko) Chrome/130.0 Safari/537.36"),
    "Accept": "application/pdf,text/html;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,es;q=0.8",
}

_cookies = http.cookiejar.CookieJar()
OPENER = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(_cookies))


class ErrorAPI(Exception):
    def __init__(self, codigo, detalle=""):
        super().__init__(f"{codigo} {detalle}")
        self.codigo = codigo
        self.detalle = detalle


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def log(msg=""):
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        print(msg.encode("ascii", "replace").decode(), flush=True)


def ascii_seguro(texto):
    texto = unicodedata.normalize("NFKD", texto or "")
    return texto.encode("ascii", "ignore").decode()


def nombre_archivo(w):
    anio = w.get("publication_year") or "s-f"
    autores = w.get("authorships") or []
    apellido = "SinAutor"
    if autores and (autores[0].get("author") or {}).get("display_name"):
        apellido = autores[0]["author"]["display_name"].split()[-1]
    titulo = w.get("display_name") or w.get("title") or "sin_titulo"
    palabras = re.sub(r"[^A-Za-z0-9 ]+", " ", ascii_seguro(titulo)).split()[:8]
    base = f"{anio}_{ascii_seguro(apellido)}_{'_'.join(palabras)}"
    base = re.sub(r"[^A-Za-z0-9_\-]+", "", base)[:95].rstrip("_")
    return base + ".pdf"


def clave_titulo(w):
    t = ascii_seguro((w.get("display_name") or "").lower())
    return re.sub(r"[^a-z0-9]+", "", t)[:120]


def id_corto(w):
    return (w.get("id") or "").rsplit("/", 1)[-1]


def resumen(w, max_chars=500):
    inv = w.get("abstract_inverted_index")
    if not inv:
        return ""
    posiciones = []
    for palabra, idxs in inv.items():
        for i in idxs:
            posiciones.append((i, palabra))
    texto = " ".join(p for _, p in sorted(posiciones))
    return texto[:max_chars] + ("..." if len(texto) > max_chars else "")


def revista(w):
    src = ((w.get("primary_location") or {}).get("source") or {})
    return src.get("display_name") or ""


def autores_txt(w, maximo=6):
    nombres = [(a.get("author") or {}).get("display_name", "") for a in (w.get("authorships") or [])]
    nombres = [n for n in nombres if n]
    if len(nombres) > maximo:
        return "; ".join(nombres[:maximo]) + "; et al."
    return "; ".join(nombres)


def doi_limpio(w):
    d = w.get("doi") or ""
    return d.replace("https://doi.org/", "")


def urls_pdf(w):
    urls = []
    best = w.get("best_oa_location") or {}
    if best.get("pdf_url"):
        urls.append(best["pdf_url"])
    for loc in w.get("locations") or []:
        u = (loc or {}).get("pdf_url")
        if u and u not in urls:
            urls.append(u)
    oa = (w.get("open_access") or {}).get("oa_url")
    if oa and oa not in urls:
        urls.append(oa)   # a veces es la página del artículo; se intenta extraer el PDF
    return urls


def tiene_contenido_openalex(w):
    return bool((w.get("has_content") or {}).get("pdf"))


def puntuar(w, posicion):
    citas = w.get("cited_by_count") or 0
    p = 10.0 / (1 + posicion)                 # relevancia según OpenAlex
    p += math.log10(1 + citas)                # trabajos más citados
    if urls_pdf(w) or tiene_contenido_openalex(w):
        p += 2.0                              # más probable que se pueda descargar
    if (w.get("publication_year") or 0) >= 2021:
        p += 0.5                              # estado del arte reciente
    return p


# ----------------------------------------------------------------------------
# API de OpenAlex
# ----------------------------------------------------------------------------
def api_get(params, key, email):
    p = dict(params)
    if key:
        p["api_key"] = key
    if email:
        p["mailto"] = email
    url = API + "?" + urllib.parse.urlencode(p)
    ua = f"{USER_AGENT} (mailto:{email})" if email else USER_AGENT
    espera = 2
    for _ in range(5):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": ua})
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            detalle = e.read()[:300].decode("utf-8", "replace")
            if e.code == 429 or e.code >= 500:
                time.sleep(espera)
                espera *= 2
                continue
            raise ErrorAPI(e.code, detalle)
        except (urllib.error.URLError, socket.timeout, ConnectionError):
            time.sleep(espera)
            espera *= 2
    raise ErrorAPI("sin_respuesta", "No se pudo conectar con OpenAlex. Revisa tu internet.")


def obra_por_doi(doi, key, email):
    """Consulta gratuita (singleton) de un trabajo por DOI. Devuelve el registro o None."""
    p = {}
    if key:
        p["api_key"] = key
    if email:
        p["mailto"] = email
    url = API + "/doi:" + urllib.parse.quote(doi, safe="/") + ("?" + urllib.parse.urlencode(p) if p else "")
    ua = USER_AGENT
    for intento in range(4):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": ua})
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code == 404:
                return None
            if e.code == 429 or e.code >= 500:
                time.sleep(2 * (intento + 1))
                continue
            return None
        except (urllib.error.URLError, socket.timeout, ConnectionError):
            time.sleep(2 * (intento + 1))
    return None


def buscar(consulta, filtro, orden, key, email):
    base = {"filter": filtro, "per_page": POR_PAGINA}
    if orden:
        base["sort"] = orden
    # 1) solo título + resumen (más preciso); 2) búsqueda general (más amplia)
    variantes = [dict(base, **{"search.title_and_abstract": consulta}), dict(base, search=consulta)]
    for params in variantes:
        try:
            datos = api_get(params, key, email)
        except ErrorAPI as e:
            if e.codigo == 400:
                continue
            raise
        resultados = datos.get("results") or []
        if resultados:
            return resultados
    return []


# ----------------------------------------------------------------------------
# Descarga de PDFs
# ----------------------------------------------------------------------------
def es_pdf(datos):
    return b"%PDF" in datos[:1024]


def bajar(url, timeout=45):
    req = urllib.request.Request(url, headers=HEADERS_NAVEGADOR)
    with OPENER.open(req, timeout=timeout) as r:
        datos = r.read(MAX_BYTES_PDF + 1)
        final = r.geturl()
    if len(datos) > MAX_BYTES_PDF:
        raise ValueError("archivo demasiado grande")
    return datos, final


def pdf_desde_html(html_bytes, url_base):
    texto = html_bytes[:400000].decode("utf-8", "ignore")
    patrones = [
        r'<meta[^>]+name=["\']citation_pdf_url["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+name=["\']citation_pdf_url["\']',
    ]
    for pat in patrones:
        m = re.search(pat, texto, re.I)
        if m:
            return urllib.parse.urljoin(url_base, m.group(1).replace("&amp;", "&"))
    return None


def intentar_url(url):
    """Devuelve los bytes del PDF o None."""
    try:
        datos, final = bajar(url)
    except Exception:
        return None
    if es_pdf(datos):
        return datos
    siguiente = pdf_desde_html(datos, final)
    if siguiente and siguiente != url:
        try:
            datos2, _ = bajar(siguiente)
            if es_pdf(datos2):
                return datos2
        except Exception:
            return None
    return None


def puede_usar_respaldo(w, key, estado):
    return bool(tiene_contenido_openalex(w) and key and estado["pagadas"] < estado["max_pagadas"])


def descargar_trabajo(w, destino, key, estado, saltar_directas=False):
    """Intenta todas las fuentes. Devuelve (ok, fuente, se_intento_respaldo)."""
    if not saltar_directas:
        for url in urls_pdf(w):
            datos = intentar_url(url)
            if datos and len(datos) > 15000:
                destino.write_bytes(datos)
                return True, url, False
            time.sleep(0.3)
    # Respaldo: copia del PDF en el servidor de OpenAlex (cuesta $0.01 de tu saldo diario gratis)
    if puede_usar_respaldo(w, key, estado):
        url = CONTENT.format(wid=id_corto(w)) + "?" + urllib.parse.urlencode({"api_key": key})
        try:
            datos, _ = bajar(url, timeout=60)
            estado["pagadas"] += 1
            if es_pdf(datos) and len(datos) > 15000:
                destino.write_bytes(datos)
                return True, "OpenAlex (copia en servidor)", True
            return False, "", True
        except urllib.error.HTTPError as e:
            if e.code in (402, 409, 429):
                log("    (se acabó el saldo diario de OpenAlex para descargas de respaldo)")
                estado["pagadas"] = estado["max_pagadas"]
                return False, "", False   # no contó: se reintenta otro día
            return False, "", True
        except Exception:
            return False, "", False
    return False, "", False


def compacto(w):
    """Versión ligera del registro para guardarla en _estado.json."""
    src = ((w.get("primary_location") or {}).get("source") or {})
    return {
        "id": w.get("id"),
        "doi": w.get("doi"),
        "display_name": w.get("display_name"),
        "publication_year": w.get("publication_year"),
        "type": w.get("type"),
        "cited_by_count": w.get("cited_by_count"),
        "authorships": [{"author": {"display_name": (a.get("author") or {}).get("display_name")}}
                        for a in (w.get("authorships") or [])],
        "primary_location": {"source": {"display_name": src.get("display_name")}},
        "abstract_inverted_index": w.get("abstract_inverted_index"),
        "has_content": w.get("has_content"),
        "best_oa_location": {"pdf_url": (w.get("best_oa_location") or {}).get("pdf_url")},
        "locations": [{"pdf_url": (l or {}).get("pdf_url")} for l in (w.get("locations") or []) if (l or {}).get("pdf_url")],
        "open_access": {"oa_url": (w.get("open_access") or {}).get("oa_url"),
                        "is_oa": (w.get("open_access") or {}).get("is_oa")},
    }


# ----------------------------------------------------------------------------
# Salidas: CSV para Excel y RIS para Zotero
# ----------------------------------------------------------------------------
CAMPOS_CSV = ["tema", "estado", "archivo", "titulo", "autores", "anio", "revista", "tipo",
              "citas", "doi", "enlace_abierto", "openalex", "resumen"]


def fila_csv(w, tema, estado_txt, archivo):
    urls = urls_pdf(w)
    if estado_txt.startswith("no se pudo") and (w.get("open_access") or {}).get("is_oa") is False:
        estado_txt = "de paga: consíguelo con tu biblioteca o pídelo al autor"
    return {
        "tema": tema,
        "estado": estado_txt,
        "archivo": archivo,
        "titulo": w.get("display_name") or "",
        "autores": autores_txt(w),
        "anio": w.get("publication_year") or "",
        "revista": revista(w),
        "tipo": w.get("type") or "",
        "citas": w.get("cited_by_count") or 0,
        "doi": doi_limpio(w),
        "enlace_abierto": urls[0] if urls else (w.get("doi") or ""),
        "openalex": w.get("id") or "",
        "resumen": resumen(w),
    }


def escribir_csv(filas, ruta):
    with open(ruta, "w", newline="", encoding="utf-8-sig") as f:
        wr = csv.DictWriter(f, fieldnames=CAMPOS_CSV)
        wr.writeheader()
        wr.writerows(filas)


def escribir_ris(registros, ruta):
    lineas = []
    for w, archivo_abs, tema in registros:
        tipo = "JOUR"
        lineas.append(f"TY  - {tipo}")
        lineas.append(f"TI  - {w.get('display_name') or ''}")
        for a in w.get("authorships") or []:
            n = (a.get("author") or {}).get("display_name")
            if n:
                lineas.append(f"AU  - {n}")
        if w.get("publication_year"):
            lineas.append(f"PY  - {w['publication_year']}")
        if revista(w):
            lineas.append(f"T2  - {revista(w)}")
        if doi_limpio(w):
            lineas.append(f"DO  - {doi_limpio(w)}")
            lineas.append(f"UR  - https://doi.org/{doi_limpio(w)}")
        ab = resumen(w, max_chars=5000)
        if ab:
            lineas.append(f"AB  - {ab}")
        lineas.append(f"KW  - {tema}")
        if w.get("type") == "review":
            lineas.append("KW  - revision")
        if archivo_abs:
            lineas.append(f"L1  - file:///{str(archivo_abs).replace(os.sep, '/').lstrip('/')}")
        lineas.append("ER  - ")
        lineas.append("")
    Path(ruta).write_text("\n".join(lineas), encoding="utf-8")


# ----------------------------------------------------------------------------
# Programa principal
# ----------------------------------------------------------------------------
def carpeta_por_defecto(nombre):
    home = Path.home()
    for cand in (home / "Documents", home / "OneDrive" / "Documents", home / "Documentos", home):
        if cand.exists():
            return cand / nombre
    return home / nombre


def main():
    try:
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass

    ap = argparse.ArgumentParser(description="Busca y descarga referencias científicas de acceso abierto con OpenAlex.")
    ap.add_argument("--temas", default="temas.json",
                    help="archivo JSON con los temas de búsqueda (ver temas_ejemplo.json)")
    ap.add_argument("--key", default=os.environ.get("OPENALEX_API_KEY", ""), help="API key gratuita de OpenAlex")
    ap.add_argument("--email", default="", help="tu correo (opcional, OpenAlex lo agradece)")
    ap.add_argument("--total", type=int, default=0, help="número de PDFs a descargar (sin contar artículos clave)")
    ap.add_argument("--max-pagadas", type=int, default=MAX_DESCARGAS_PAGADAS,
                    help="máximo de descargas de respaldo desde OpenAlex ($0.01 c/u del saldo gratis)")
    ap.add_argument("--out", default="", help="carpeta de salida")
    ap.add_argument("--excluir", default="",
                    help="carpeta de una búsqueda anterior cuyos artículos no se deben repetir")
    ap.add_argument("--solo-listar", action="store_true", help="solo genera el índice, sin descargar")
    args = ap.parse_args()

    global TEMAS
    ruta_temas = Path(args.temas)
    if not ruta_temas.exists():
        ejemplo = Path(__file__).with_name("temas_ejemplo.json")
        if args.temas == "temas.json" and ejemplo.exists():
            log("No se encontró temas.json; se usa temas_ejemplo.json.")
            log("Copia temas_ejemplo.json como temas.json y escribe ahí tus propios temas.\n")
            ruta_temas = ejemplo
        else:
            log(f"No se encontró el archivo de temas: {ruta_temas}")
            return 1
    try:
        config, TEMAS, claves = cargar_configuracion(ruta_temas)
    except (ValueError, KeyError, json.JSONDecodeError) as e:
        log(f"El archivo de temas tiene un error: {e}")
        return 1
    nombre = config.get("nombre", "Referencias")

    if not args.out:
        args.out = str(carpeta_por_defecto(config.get("carpeta_salida", "Referencias_OpenAlex")))
    if not args.total:
        args.total = int(config.get("total", TOTAL_OBJETIVO))

    if not args.key and sys.stdin and sys.stdin.isatty():
        log("Pega tu API key de OpenAlex (gratis en https://openalex.org/settings/api)")
        log("o presiona Enter para seguir sin key (alcanza para muy poco):")
        args.key = input("> ").strip()

    salida = Path(args.out)
    salida.mkdir(parents=True, exist_ok=True)
    ruta_estado = salida / "_estado.json"
    previo = {}
    if ruta_estado.exists():
        try:
            previo = json.loads(ruta_estado.read_text(encoding="utf-8"))
        except Exception:
            previo = {}
    hoy = time.strftime("%Y-%m-%d")

    # Lo ya descargado en corridas anteriores (solo si el archivo sigue existiendo)
    descargados = {}   # id -> {"archivo", "tema", "w"}
    for wid, info in (previo.get("descargados") or {}).items():
        if isinstance(info, dict) and info.get("w") and (salida / info.get("archivo", "")).exists():
            descargados[wid] = info
    fallidos = {wid: f for wid, f in (previo.get("fallidos") or {}).items() if isinstance(f, dict) and f.get("w")}
    for wid in descargados:
        fallidos.pop(wid, None)

    estado = {"pagadas": previo.get("pagadas_hoy", 0) if previo.get("fecha") == hoy else 0,
              "max_pagadas": args.max_pagadas if args.key else 0}

    def guardar_estado():
        tmp = ruta_estado.with_suffix(".tmp")
        tmp.write_text(json.dumps({
            "fecha": hoy,
            "pagadas_hoy": estado["pagadas"],
            "descargados": descargados,
            "fallidos": fallidos,
        }, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, ruta_estado)

    # Escalar cuotas si se pide otro total
    suma = sum(t["cuota"] for t in TEMAS)
    for t in TEMAS:
        t["cuota_real"] = max(1, round(t["cuota"] * args.total / suma))

    log("=" * 70)
    log(f" Búsqueda de referencias abiertas — {nombre}")
    log(f" Carpeta de salida: {salida}")
    log(f" Objetivo: {args.total} PDFs | Ya tienes: {len(descargados)} | API key: {'sí' if args.key else 'NO (modo limitado)'}")
    log("=" * 70)

    # Artículos de una búsqueda anterior que no se deben repetir
    excluidos_id, excluidos_tit = set(), set()
    if args.excluir:
        ruta_exc = Path(args.excluir) / "_estado.json"
        if ruta_exc.exists() and ruta_exc.resolve() != ruta_estado.resolve():
            try:
                prev_exc = json.loads(ruta_exc.read_text(encoding="utf-8"))
                for wid, info in (prev_exc.get("descargados") or {}).items():
                    excluidos_id.add(wid)
                    if isinstance(info, dict) and info.get("w"):
                        excluidos_tit.add(clave_titulo(info["w"]))
                log(f" Se omitirán {len(excluidos_id)} artículos que ya tienes en {Path(args.excluir).name}")
            except Exception:
                pass

    if sum(1 for i in descargados.values() if i.get("tema") != CARPETA_CLAVE) >= args.total and not args.solo_listar and not claves:
        log("\nYa tienes la meta de PDFs. Solo se regeneran el índice y el archivo de Zotero.")
        candidatos = {t["carpeta"]: [] for t in TEMAS}
    else:
        # 1) Buscar candidatos por tema
        vistos_id = set(descargados) | excluidos_id
        vistos_titulo = {clave_titulo(i["w"]) for i in descargados.values()} | excluidos_tit
        candidatos = {}   # carpeta -> lista [(puntaje, w)]
        for t in TEMAS:
            log(f"\n[Buscando] {t['carpeta']}")
            mejores = {}
            for consulta, filtro, orden in t["busquedas"]:
                try:
                    res = buscar(consulta, filtro, orden, args.key, args.email)
                except ErrorAPI as e:
                    if e.codigo in (401, 403, 409):
                        log("  ! OpenAlex rechazó la consulta: falta API key o se acabó el saldo del día.")
                        log("    Crea tu key gratis en https://openalex.org/settings/api y vuelve a correr.")
                        break
                    log(f"  ! Error en la consulta ({e.codigo}); se omite.")
                    continue
                log(f"  {len(res):>3} resultados  <- {consulta[:80]}...")
                for pos, w in enumerate(res):
                    wid = w.get("id")
                    if not wid:
                        continue
                    s = puntuar(w, pos)
                    if wid not in mejores or s > mejores[wid][0]:
                        mejores[wid] = (s, w)
                time.sleep(0.2)
            lista = []
            for wid, (s, w) in sorted(mejores.items(), key=lambda kv: -kv[1][0]):
                kt = clave_titulo(w)
                if wid in vistos_id or (kt and kt in vistos_titulo):
                    continue
                vistos_id.add(wid)
                if kt:
                    vistos_titulo.add(kt)
                lista.append((s, w))
            candidatos[t["carpeta"]] = lista
            log(f"  -> {len(lista)} candidatos nuevos")
        if not any(candidatos.values()) and not descargados:
            log("\nNo se obtuvo ningún resultado. Revisa tu API key y tu conexión.")
            return 1

    # 2) Modo solo listar
    if args.solo_listar:
        filas = []
        for t in TEMAS:
            for s, w in candidatos[t["carpeta"]][: int(t["cuota_real"] * 1.5) + 2]:
                filas.append(fila_csv(w, t["carpeta"], "candidato", ""))
        escribir_csv(filas, salida / "indice_candidatos.csv")
        log(f"\nListo. {len(filas)} candidatos en {salida / 'indice_candidatos.csv'}")
        return 0

    # 3) Descargar por tema, respetando cuotas
    usados = set(descargados)
    ok_por_tema = {t["carpeta"]: 0 for t in TEMAS}
    for info in descargados.values():
        if info.get("tema") in ok_por_tema:
            ok_por_tema[info["tema"]] += 1

    def total_ok():
        return sum(1 for i in descargados.values() if i.get("tema") != CARPETA_CLAVE)

    def procesar(w, carpeta):
        """True = descargado, False = falló, None = se omitió (ya había fallado antes)."""
        wid = w["id"]
        if wid in descargados:
            return None
        usados.add(wid)
        saltar = False
        if wid in fallidos:
            f = fallidos[wid]
            if f.get("respaldo_intentado") or not puede_usar_respaldo(w, args.key, estado):
                return None
            saltar = True   # las fuentes directas ya fallaron; solo probar el respaldo
        dir_tema = salida / carpeta
        dir_tema.mkdir(exist_ok=True)
        destino = dir_tema / nombre_archivo(w)
        n = 2
        while destino.exists():
            destino = dir_tema / (nombre_archivo(w)[:-4] + f"_{n}.pdf")
            n += 1
        log(f"  [{total_ok() + 1}/{args.total}] {(w.get('display_name') or '')[:75]}")
        ok, fuente, intento_respaldo = descargar_trabajo(w, destino, args.key, estado, saltar_directas=saltar)
        if ok:
            descargados[wid] = {"archivo": str(destino.relative_to(salida)), "tema": carpeta, "w": compacto(w)}
            fallidos.pop(wid, None)
            ok_por_tema[carpeta] = ok_por_tema.get(carpeta, 0) + 1
            log(f"       OK  ({destino.stat().st_size // 1024} KB)")
        else:
            previo_f = fallidos.get(wid, {})
            fallidos[wid] = {"tema": carpeta, "w": compacto(w),
                             "respaldo_intentado": bool(intento_respaldo or previo_f.get("respaldo_intentado"))}
            log("       --  sin PDF descargable, queda en el índice con su enlace")
        guardar_estado()
        time.sleep(0.5)
        return ok

    try:
        if claves:
            log(f"\n[Artículos clave por DOI] {len(claves)}")
            for doi, palabra, nota in claves:
                w = obra_por_doi(doi, args.key, args.email)
                if not w or not w.get("id"):
                    log(f"  ? No se encontró en OpenAlex: {doi}  ({nota})")
                    continue
                if palabra.lower() not in (w.get("display_name") or "").lower():
                    log(f"  ? El DOI {doi} devolvió otro título; revísalo a mano: {(w.get('display_name') or '')[:70]}")
                    continue
                if w["id"] in excluidos_id or w["id"] in descargados:
                    log(f"  = Ya lo tienes: {nota}")
                    continue
                if not (w.get("open_access") or {}).get("is_oa") and not urls_pdf(w) and not tiene_contenido_openalex(w):
                    fallidos[w["id"]] = {"tema": CARPETA_CLAVE, "w": compacto(w), "respaldo_intentado": True}
                    log(f"  $ De paga (queda en el índice): {nota}")
                    guardar_estado()
                    continue
                procesar(w, CARPETA_CLAVE)

        for t in TEMAS:
            carpeta, cuota = t["carpeta"], t["cuota_real"]
            if total_ok() >= args.total:
                break
            falta = cuota - ok_por_tema[carpeta]
            log(f"\n[Descargando] {carpeta}  (meta {cuota}, ya tienes {ok_por_tema[carpeta]})")
            intentos = 0
            for s, w in candidatos[carpeta]:
                if falta <= 0 or intentos >= cuota * 4 or total_ok() >= args.total:
                    break
                r = procesar(w, carpeta)
                if r is None:
                    continue
                intentos += 1
                if r:
                    falta -= 1

        # 4) Completar el total turnándose entre temas (para no cargar uno solo)
        if total_ok() < args.total:
            log(f"\n[Completando] faltan {args.total - total_ok()} para llegar a {args.total}")
            colas = {t["carpeta"]: [w for s, w in candidatos[t["carpeta"]] if w["id"] not in usados] for t in TEMAS}
            limite = (args.total - total_ok()) * 4
            intentos = 0
            while total_ok() < args.total and intentos < limite and any(colas.values()):
                for carpeta in list(colas):
                    if not colas[carpeta] or total_ok() >= args.total:
                        continue
                    w = colas[carpeta].pop(0)
                    if procesar(w, carpeta) is not None:
                        intentos += 1
    except KeyboardInterrupt:
        log("\nInterrumpido. Guardando lo que llevas; vuelve a correr para continuar.")

    guardar_estado()

    # 5) Índice y archivo de Zotero
    filas, registros_ris = [], []
    for wid, info in descargados.items():
        filas.append(fila_csv(info["w"], info["tema"], "descargado", info["archivo"]))
        registros_ris.append((info["w"], (salida / info["archivo"]).resolve(), info["tema"]))
    for wid, f in fallidos.items():
        filas.append(fila_csv(f["w"], f["tema"], "no se pudo descargar (abre el enlace)", ""))
    filas.sort(key=lambda f: (f["tema"], f["estado"] != "descargado", -int(f["citas"] or 0)))
    registros_ris.sort(key=lambda r: r[2])
    escribir_csv(filas, salida / "indice_referencias.csv")
    escribir_ris(registros_ris, salida / "referencias_zotero.ris")

    log("\n" + "=" * 70)
    log(f" PDFs descargados en total: {total_ok()}")
    n_clave = sum(1 for i in descargados.values() if i.get("tema") == CARPETA_CLAVE)
    if claves:
        log(f"   {n_clave:>3}  {CARPETA_CLAVE} (de {len(claves)}; los de paga quedan en el índice)")
    for t in TEMAS:
        log(f"   {ok_por_tema.get(t['carpeta'], 0):>3}  {t['carpeta']}")
    log(f" Descargas de respaldo usadas hoy en OpenAlex: {estado['pagadas']}")
    log(f"\n Índice para Excel:  {salida / 'indice_referencias.csv'}")
    log(f" Para Zotero:        {salida / 'referencias_zotero.ris'}")
    if total_ok() < args.total:
        log("\n Si faltan PDFs, vuelve a correr el script mañana (se renueva el saldo gratis)")
        log(" o abre los enlaces de las filas 'no se pudo descargar' en el índice.")
    log("=" * 70)
    try:
        if os.name == "nt":
            os.startfile(str(salida))
    except Exception:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
