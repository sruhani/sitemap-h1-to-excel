# Basis: kleines offizielles Python-Image
FROM python:3.12-slim

# Pip modern halten (kürzere Installzeiten, bessere Wheel-Unterstützung)
RUN pip install --no-cache-dir --upgrade pip

# Arbeitsverzeichnis im Container
WORKDIR /app

# Zuerst nur requirements kopieren → Layer-Caching für schnellere Rebuilds
COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

# Jetzt das eigentliche Skript
COPY sitemap_h1_to_excel.py /app/sitemap_h1_to_excel.py

# Standardbefehl (wird beim "docker run" leicht überschrieben)
CMD ["python", "/app/sitemap_h1_to_excel.py", "--help"]
