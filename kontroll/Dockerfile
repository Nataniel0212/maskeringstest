# Kontrollen i en Linux-container (Debian 12), med Tesseract och den svenska språkfilen.
#
# Bygg från paketets rot:
#
#   docker build -f kontroll/Dockerfile -t maskeringstest-kontroll .
#
# Kör utan nät, med paketet monterat skrivskyddat som /paket och en egen mapp för rapporten som /ut,
# bredvid paketets mapp (så att paketets mapp förblir som den var och SHA256SUMS fortfarande stämmer):
#
#   mkdir -p "$(dirname "$PWD")/rapport"
#   docker run --rm --network none --user "$(id -u):$(id -g)" -v "$PWD:/paket:ro" \
#       -v "$(dirname "$PWD")/rapport:/ut" -w /paket maskeringstest-kontroll \
#       referens/privera_1.0.0_automatiskt --tesseract /usr/bin/tesseract --ut /ut
#
# Bygget hämtar basbilden, Debians paket och Python-paketen från PyPI. pip installerar bara filer
# vars SHA-256 står i kontroll/requirements.txt (--require-hashes). Själva kontrollen behöver inget
# nät. Basbilden är låst på en exakt Python-version och på sin digest (indexet för alla arkitekturer,
# så som Docker Hubs register angav det 2026-12-10). Taggen uppdateras inte längre, så Debians paket
# i bilden är från maj 2025: en sårbarhetsskanner kan flagga dem, men containern körs utan nät.
#
# Tesseract ur Debian 12 är version 5.3, och den svenska språkfilen kommer ur Tesseract-projektets
# tessdata_fast. Referensresultaten kördes med Tesseract 5.4.1 och den svenska språkfilen ur tessdata,
# så utfall som bara Tesseract avgör kan skilja sig från referensens.
#
# Filen är inte provad: den byggdes inte på byggdatorn, där Docker inte kunde hämta något.
# MIT-licens, se LICENSE i paketet.
FROM python:3.12.10-slim-bookworm@sha256:fd95fa221297a88e1cf49c55ec1828edd7c5a428187e67b5d1805692d11588db

RUN apt-get update \
 && apt-get install -y --no-install-recommends tesseract-ocr tesseract-ocr-swe \
 && rm -rf /var/lib/apt/lists/*

COPY kontroll/requirements.txt /tmp/requirements.txt
RUN python -m pip install --no-cache-dir --require-hashes --no-deps -r /tmp/requirements.txt \
 && rm /tmp/requirements.txt

ENV PYTHONIOENCODING=utf-8
ENTRYPOINT ["python", "/paket/kontroll/kontrollera.py"]
