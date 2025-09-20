# Sitemap‑H1‑Scanner (Docker + Python)

Dieses kleine Projekt liest eine **Sitemap (XML oder XML.GZ)** ein, ruft alle darin enthaltenen Seiten parallel ab und exportiert eine **Excel‑Datei mit genau drei Spalten**:

```
URL | Seitentitel | Anzahl_H1
```

Ideal für schnelle Qualitätschecks: Gibt es eine `<h1>`? Gibt es ggf. zu viele? Fehlt der `<title>`?

---

## Features
- Liest **Sitemap-URL** (HTTP/HTTPS) **oder lokale Datei** – inkl. `.xml.gz`.
- Versteht **sitemapindex** (rekursiv) und **urlset**.
- Ruft Seiten **parallel** ab (konfigurierbare Worker).
- Robuste Requests mit **Retry**, **Timeout**, **User‑Agent**.
- Extrahiert **Seitentitel** (Fallback: `og:title` bzw. `meta[name=title]`).
- Zählt **alle `<h1>`‑Tags** pro Seite.
- Export nach **Excel (.xlsx)** für bequeme Weiterverarbeitung in Excel, LibreOffice, etc.
- Optionale **Pfadfilter** (z. B. nur `/wissen/…`), **Limit** und **Delay** für „fair crawling“.
- Fortschritt in der Konsole (alle 50 Seiten ein Status‑Ping).

---

## Systemvoraussetzungen

### Variante A – Lokal (ohne Docker)
- **Python 3.10+** (empfohlen: 3.12)
- **pip** zum Installieren der Abhängigkeiten
- Internetzugang zu den zu prüfenden Domains

### Variante B – Mit Docker
- **Docker Desktop** (Windows/macOS) oder Docker Engine (Linux)

---

## Installation & Start

### A) Lokal auf Windows 11 (z. B. in PhpStorm)

1. **Repository entpacken / öffnen** (dieser Ordner enthält `sitemap_h1_to_excel.py`, `requirements.txt`, `Dockerfile`).
2. (Optional, empfohlen) **Virtuelle Umgebung** anlegen:
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   ```
3. **Abhängigkeiten installieren**:
   ```bash
   pip install -r requirements.txt
   ```
4. **Skript ausführen** (Beispiel):
   ```bash
   python sitemap_h1_to_excel.py --sitemap https://www.example.com/sitemap.xml --output out\pages_h1.xlsx
   ```

**PhpStorm‑Tipp:** „Run/Debug Configuration“ → „Python“ anlegen, Script: `sitemap_h1_to_excel.py`, Parameters: `--sitemap https://…/sitemap.xml --output out\pages_h1.xlsx`. Arbeitsverzeichnis auf das Projektverzeichnis setzen.

### B) Mit Docker

1. **Image bauen**:
   ```bash
   docker build -t sitemap-h1:latest .
   ```
2. **Container starten** (mit gemountetem `out/`‑Ordner für die Ausgabe):
   ```bash
   docker run --rm -v "%cd%/out:/app/out" sitemap-h1:latest      python /app/sitemap_h1_to_excel.py --sitemap https://www.example.com/sitemap.xml --output /app/out/pages_h1.xlsx
   ```
   > macOS/Linux: den Volume‑Pfad entsprechend anpassen (`$(pwd)/out:/app/out`).

---

## Kommandozeilen‑Argumente

```
--sitemap           (Pflicht) Sitemap-URL ODER lokaler Pfad (auch .xml.gz)
--output            Ausgabedatei (.xlsx), Standard: sitemap_h1.xlsx
--max-workers       Parallelität (Threads), Standard: 8
--limit             Max. Anzahl zu verarbeitender URLs (0 = alle), Standard: 0
--only-path-prefix  Optionaler Pfadpräfix-Filter, z. B. /wissen/
--delay             Optionale Pause (Sek.) pro Request (Crawl‑Fairness), Standard: 0.0
```

**Beispiele**

- Nur Unterseiten unter `/wissen/` prüfen, 2 Sekunden Pause je Request:
  ```bash
  python sitemap_h1_to_excel.py --sitemap https://www.example.com/sitemap.xml     --only-path-prefix /wissen/ --delay 2.0 --output out\wissen_h1.xlsx
  ```

- Erstmal nur 100 Seiten testen:
  ```bash
  python sitemap_h1_to_excel.py --sitemap https://www.example.com/sitemap.xml --limit 100
  ```

---

## Ausgabeformat (Excel)

Die erzeugte Excel‑Datei hat **genau drei Spalten** und **keine zusätzlichen Metadaten**:

- **URL** (Text)
- **Seitentitel** (Text; Fallbacks möglich)
- **Anzahl_H1** (Zahl)

> Hinweis: Die Spalte `Anzahl_H1` wird als Zahl geschrieben. **Sortieren** in Excel funktioniert damit ohne weiteres. Falls Excel nicht sortiert:
> - Prüfen, ob **die ganze Tabelle** markiert ist (Strg + A) und unter *Daten → Sortieren* die richtige Spalte gewählt wurde.
> - Alternativ die Liste in eine **intelligente Tabelle** umwandeln (*Strg + T*) und dort sortieren/filtern.
> - Vergewissern, dass keine zweite Überschriftszeile vorhanden ist (nur 1 Headerzeile).

---

## Technische Details

- **HTTP‑Abrufe:** `requests`‑Session mit User‑Agent, Timeout und „Retry bei 429/5xx“.
- **Sitemap‑Parsing:** `xml.etree.ElementTree`; erkennt `sitemapindex` (rekursiv) und `urlset`.
- **HTML‑Parsing:** `BeautifulSoup` (`lxml`‑Parser). Titel‑Erkennung in dieser Reihenfolge:
    1. `<title>`
    2. `<meta property="og:title">`
    3. `<meta name="title">`
    4. Sonst leer
- **H1‑Zählung:** `soup.find_all("h1")` (kein Text‑Abgleich).
- **Excel‑Export:** `pandas` + `openpyxl`.

---

## Best Practices & Fair Use

- Respektiere **robots.txt** und **Nutzungsbedingungen** der Zielseite.
- Setze bei größeren Sitemaps **`--delay`** (z. B. 0.2–1.0 Sek.) und reduziere **`--max-workers`**.
- Führe „Teilstichproben“ mit **`--limit`** aus, bevor du alles crawlt.
- Prüfe, ob du die Zielseite **belasten** könntest (insb. bei Shared‑Hosting).

---

## Ordnerstruktur

```
.
├─ sitemap_h1_to_excel.py   # Hauptskript
├─ requirements.txt         # Python-Abhängigkeiten
├─ Dockerfile               # Docker-Build
└─ out/                     # Ausgabeordner (im Repo enthalten)
   └─ pages_h1.xlsx         # Beispielausgabe (kann gelöscht werden)
```

---

## Troubleshooting

- **„Keine URLs in der Sitemap gefunden“**  
  Manche Sitemaps sind nur Indexe. Das Skript folgt `sitemapindex` automatisch. Prüfe mit Browser, ob `<loc>`‑Tags vorhanden sind.

- **„Excel lässt sich nicht sortieren“**  
  Siehe Hinweise unter *Ausgabeformat*. Häufig sind Filter/Sortierbereiche in Excel falsch markiert oder es gibt mehrere Headerzeilen.

- **SSL/Proxy‑Probleme**  
  Hinter Unternehmens‑Proxys ggf. `HTTP_PROXY`/`HTTPS_PROXY` setzen oder Zertifikate hinterlegen.

- **Sehr große Sitemaps**  
  Mit `--limit` testen, `--delay` erhöhen, `--max-workers` senken.

---

## Lizenz & Haftung

Dieses Tool dient der internen Qualitätssicherung. Die Nutzung erfolgt auf eigene Verantwortung. Prüfe rechtliche Rahmenbedingungen (AGB, robots.txt) der Zielseiten.
