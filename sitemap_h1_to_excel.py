#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Sitemap → Excel (URL | Seitentitel | Anzahl_H1)

Funktion:
- Liest eine Sitemap (als URL ODER lokale Datei, inkl. .xml.gz).
- Extrahiert alle Seiten-URLs aus <loc>-Tags (urlset oder sitemapindex).
- Ruft die Seiten parallel ab und liest:
    * <title> (Fallback: og:title oder meta[name="title"])
    * Anzahl der <h1>-Tags
- Schreibt eine Excel-Datei mit GENAU den 3 Spalten:
    URL | Seitentitel | Anzahl_H1

Beispiele (Kommandozeile):
    python sitemap_h1_to_excel.py --sitemap https://www.example.com/sitemap.xml --output result.xlsx
    python sitemap_h1_to_excel.py --sitemap ./gpm-sitemap.xml --only-path-prefix /wissen/ --limit 200 --max-workers 6 --delay 0.1
"""

import argparse
import gzip
import sys
import time
import xml.etree.ElementTree as ET
from typing import Dict, List, Set
from urllib.parse import urlparse

# HTTP + HTML Parsing + Excel
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup
import pandas as pd


# -----------------------------
# Hilfsfunktionen: HTTP-Session
# -----------------------------
def build_session(timeout: int = 25, max_retries: int = 3) -> requests.Session:
    """
    Erstellt eine requests.Session mit:
    - sinnvollem User-Agent,
    - Timeout,
    - automatischen Retries für typische Serverfehler (429/5xx).

    Diese Session verwenden wir in allen HTTP-Requests.
    """
    s = requests.Session()
    s.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36 "
            "(SitemapH1Scanner/1.0)"
        ),
        "Accept-Language": "de-DE,de;q=0.9,en;q=0.8",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    })
    retry = Retry(
        total=max_retries,
        backoff_factor=1.0,                        # Wartezeiten bei Wiederholungen: 1s, 2s, 4s ...
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "HEAD"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry, pool_maxsize=100)
    s.mount("http://", adapter)
    s.mount("https://", adapter)
    # eigenes Attribut, damit wir es überall einheitlich nutzen können
    s.request_timeout = timeout
    return s


# -----------------------------
# Sitemap laden (URL oder Datei)
# -----------------------------
def read_bytes_from_url_or_file(session: requests.Session, path_or_url: str) -> bytes:
    """
    Liest Rohbytes von:
    - HTTP/HTTPS-URL (via requests)
    - lokalem Dateipfad (via open)

    Besonderheit:
    - Wenn der Name auf ".gz" endet, versuchen wir zu entpacken (Sitemaps sind oft .xml.gz).
    """
    parsed = urlparse(path_or_url)
    if parsed.scheme in ("http", "https"):
        r = session.get(path_or_url, timeout=session.request_timeout, allow_redirects=True)
        r.raise_for_status()
        content = r.content
    else:
        with open(path_or_url, "rb") as f:
            content = f.read()

    # .gz-Dateien entpacken (falls wirklich gzip-komprimiert)
    if path_or_url.lower().endswith(".gz"):
        try:
            content = gzip.decompress(content)
        except Exception:
            # Falls der Server bereits entpackt hat, ignorieren wir den Fehler einfach.
            pass

    return content


def parse_sitemap_collect_urls(session: requests.Session, sitemap_path_or_url: str, max_depth: int = 5) -> Set[str]:
    """
    Sammeln ALLER Seiten-URLs (<loc>) aus einer Sitemap oder einem Sitemap-Index.
    - Funktioniert rekursiv (sitemapindex → weitere sitemaps).
    - Robust gegenüber Namespaces (wir suchen { * }loc).

    Rückgabe: Set mit eindeutigen URLs.
    """
    urls: Set[str] = set()

    def _parse(xml_bytes: bytes, depth: int, label: str):
        if depth > max_depth:
            print(f"[WARN] Maximale Tiefe erreicht bei: {label}")
            return

        try:
            root = ET.fromstring(xml_bytes)
        except Exception as e:
            print(f"[ERROR] Konnte XML nicht parsen ({label}): {e}")
            return

        tag = (root.tag or "").lower()
        loc_elems = root.findall(".//{*}loc")  # namespace-agnostisch

        if tag.endswith("sitemapindex"):
            # Der Index verweist auf weitere Sitemaps (.xml oder .xml.gz)
            for loc in loc_elems:
                child = (loc.text or "").strip()
                if not child:
                    continue
                try:
                    child_bytes = read_bytes_from_url_or_file(session, child)
                    _parse(child_bytes, depth + 1, child)
                except Exception as e:
                    print(f"[WARN] Konnte Kind-Sitemap nicht laden ({child}): {e}")
        else:
            # Normale urlset (oder "unbekannt", aber mit loc-Tags):
            for loc in loc_elems:
                page = (loc.text or "").strip()
                if page:
                    urls.add(page)

    # Einstieg: erste Sitemap lesen und parsen
    try:
        first_bytes = read_bytes_from_url_or_file(session, sitemap_path_or_url)
        _parse(first_bytes, 0, sitemap_path_or_url)
    except Exception as e:
        print(f"[ERROR] Sitemap nicht lesbar ({sitemap_path_or_url}): {e}")

    return urls


# -----------------------------
# HTML-Erkennung & Extraktion
# -----------------------------
def is_html_like(content_type: str) -> bool:
    """
    Prüft grob, ob der Content-Typ wie HTML aussieht.
    PDFs/Bilder liefern keinen Titel/H1 → werden übersprungen.
    """
    ct = (content_type or "").lower()
    return ("html" in ct) or (ct.startswith("text/")) or ("xml" in ct and "rss" not in ct)


def extract_title_and_h1(session: requests.Session, url: str, delay: float = 0.0) -> Dict[str, object]:
    """
    Holt eine Seite und liefert GENAU diese drei Felder:
      - URL        (finale URL nach Redirects)
      - Seitentitel
      - Anzahl_H1
    Fehler werden abgefangen; wir liefern trotzdem einen Datensatz (ggf. leer/0).
    """
    if delay > 0:
        time.sleep(delay)  # kleine Pause pro Request → faireres Crawling

    out = {"URL": url, "Seitentitel": "", "Anzahl_H1": 0}

    try:
        resp = session.get(url, timeout=session.request_timeout, allow_redirects=True)
        out["URL"] = resp.url or url  # finale URL nach Redirects (falls vorhanden)

        ctype = resp.headers.get("Content-Type", "")
        if not is_html_like(ctype):
            return out  # Nicht-HTML → 0 H1 und leerer Titel

        soup = BeautifulSoup(resp.content, "lxml")

        # Titel: bevorzugt <title>, dann og:title, dann meta[name=title]
        title = ""
        if soup.title and soup.title.string:
            title = soup.title.string.strip()
        if not title:
            og = soup.find("meta", attrs={"property": "og:title"})
            if og and og.get("content"):
                title = og["content"].strip()
        if not title:
            mt = soup.find("meta", attrs={"name": "title"})
            if mt and mt.get("content"):
                title = mt["content"].strip()
        out["Seitentitel"] = title

        # Anzahl <h1>
        out["Anzahl_H1"] = len(soup.find_all("h1"))

    except Exception:
        # Keine harten Abbrüche → im Zweifel bleibt der Datensatz leer/0
        pass

    return out


# -----------------------------
# CLI / Main
# -----------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Sitemap scannen und (URL | Seitentitel | Anzahl_H1) als Excel exportieren."
    )
    parser.add_argument("--sitemap", required=True, help="Sitemap-URL ODER lokaler Pfad (auch .xml.gz)")
    parser.add_argument("--output", default="sitemap_h1.xlsx", help="Ausgabedatei (.xlsx)")
    parser.add_argument("--max-workers", type=int, default=8, help="Parallelität für Seitenabrufe")
    parser.add_argument("--limit", type=int, default=0, help="Max. Anzahl zu verarbeitender URLs (0 = alle)")
    parser.add_argument("--only-path-prefix", default="", help="Nur URLs mit diesem Pfadpräfix (z. B. /wissen/)")
    parser.add_argument("--delay", type=float, default=0.0, help="Optionale Pause (Sek.) pro Request (Crawl-Fairness)")
    args = parser.parse_args()

    session = build_session()

    print(f"[INFO] Lese Sitemap: {args.sitemap}")
    all_urls = parse_sitemap_collect_urls(session, args.sitemap)

    if not all_urls:
        print("[ERROR] Keine URLs in der Sitemap gefunden.")
        sys.exit(1)

    # Optional: auf Pfadpräfix filtern (z. B. nur /wissen/)
    urls: List[str] = sorted(all_urls)
    if args.only_path_prefix:
        pref = args.only_path_prefix.strip()
        urls = [u for u in urls if urlparse(u).path.startswith(pref)]

    # Optional: Menge begrenzen für schnelle Tests
    if args.limit and args.limit > 0:
        urls = urls[:args.limit]

    if not urls:
        print("[WARN] Nach Filterung/Limit keine URLs übrig.")
        sys.exit(0)

    print(f"[INFO] Verarbeite {len(urls)} Seiten ...")

    # Parallel abrufen (ThreadPool)
    from concurrent.futures import ThreadPoolExecutor, as_completed
    rows: List[Dict[str, object]] = []
    with ThreadPoolExecutor(max_workers=args.max_workers) as ex:
        futures = [ex.submit(extract_title_and_h1, session, u, args.delay) for u in urls]
        for i, fut in enumerate(as_completed(futures), 1):
            rows.append(fut.result())
            if i % 50 == 0:
                print(f"[INFO] {i}/{len(urls)} erledigt")

    # Excel erzeugen (GENAU 3 Spalten)
    df = pd.DataFrame(rows, columns=["URL", "Seitentitel", "Anzahl_H1"])
    try:
        df.to_excel(args.output, index=False)
        print(f"[OK] Excel gespeichert: {args.output} (Zeilen: {len(df)})")
    except Exception as e:
        print(f"[ERROR] Konnte Excel nicht schreiben: {e}")
        sys.exit(2)


if __name__ == "__main__":
    main()
