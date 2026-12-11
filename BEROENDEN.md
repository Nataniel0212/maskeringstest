# Beroenden och licenser

Licenserna i tabellerna är de som varje paket själv anger i sin metadata (fältet License-Expression,
annars License, annars klassificeraren "License :: ..."), så som de stod i de installerade paketen
på byggdatorn 2026-12-10. Licenstexterna ligger efter installationen i paketets `*.dist-info`-mapp,
oftast i undermappen `licenses/` (asn1crypto och oscrypto har filen `LICENSE` direkt i mappen).
Paket med kompilerad kod har med sig bibliotek i kompilerad form (till exempel PDFium i pypdfium2
och bildbiblioteken i Pillow), och där paketet har tagit med deras licenstexter ligger de i samma
mapp.

## Kontrollen

`kontroll/kontrollera.py` behöver Python (Pythons standardbibliotek, licens PSF-2.0) och de här
paketen, låsta med version och SHA-256 i `kontroll/requirements.txt` (gjord med pip-tools ur
`kontroll/requirements.in`). Paketen för Windows x64 och CPython 3.11, 3.12 och 3.13 ligger i
`kontroll/wheels/` i zip-filen. Provat är CPython 3.12.10 på Windows 11 x64; 3.11 och 3.13 är inte
provade. Från PyPI går de låsta paketen att installera också för CPython 3.14 och 3.15 och på andra
plattformar (hasharna står i `kontroll/requirements.txt`), men det är inte provat. Med CPython 3.10
går installationen från `kontroll/wheels/` inte: där finns inga paket för den versionen (provat).
`README.md` säger exakt vad som är provat.

| Paket | Version | Licens | Varför |
|---|---|---|---|
| pypdf | 7.3.1 | BSD-3-Clause | Läser PDF-filens objekt, strömmar, tidigare versioner, metadata, bokmärken, formulär, anteckningar och bilagor. Ren Python. |
| pypdfium2 | 5.15.2 | BSD-3-Clause, Apache-2.0, dependency licenses | PDFium, den PDF-motor som Chrome använder: sidans text med teckenrutor, och sidan ritad som bild för att avgöra om en uppgift syns. |
| Pillow | 13.0.0 | MIT-CMU | Bilder: avkodning, jämförelse av ytor, EXIF. |
| cryptography | 51.0.1 | Apache-2.0 OR BSD-3-Clause | pypdf behöver det för att läsa AES-krypterade PDF-filer. |
| cffi | 2.1.1 | MIT-0 | Krävs av cryptography. |
| pycparser | 3.12 | BSD-3-Clause | Krävs av cffi. |
| asn1crypto | 1.5.1 | MIT | Läser certifikaten i PDF-filernas signaturer. |
| lxml | 6.2.1 | BSD-3-Clause | Läser Word-filernas XML-delar och XMP. |

Inget av paketen har AGPL-licens (kontrollen använder inte PyMuPDF), och kontrollen använder inte
nätverket.

**Tesseract** (frivilligt, följer inte med paketet) läser text i bilder. Tesseract har licensen
Apache-2.0. Språkfilerna kommer från Tesseract-projektets tessdata (svenska, `swe.traineddata`) och
tessdata_fast (engelska, `eng.traineddata`), som båda har Apache-2.0. Referensresultaten kördes med
Tesseract 5.4.1 och de språkfilerna ur Privera-installationen, där licenstexten ligger i
`resources\tesseract\LICENSER\tesseract`. Språkfilernas SHA-256 där:

    24e2dd15cc0088d211c5f1bd49971e600317f201502deadbc417f0ffd6c9a6f8  swe.traineddata
    7d4322bd2a7749724879683fc3912cb542f19906c83bcc1a52132556427170b2  eng.traineddata

En annan Tesseract eller andra språkfiler kan läsa annorlunda. Debian 12 (Linux och
`kontroll/Dockerfile`) har Tesseract 5.3 och den svenska språkfilen ur tessdata_fast.

### Interna delar av pypdf

pypdf är låst till exakt 7.3.1, eftersom koden använder delar av pypdf som inte är en del av dess
offentliga gränssnitt och kan ändras i en ny version:

- `kontroll/kontrollera.py` använder `PdfReader._encryption.decrypt_object` för att dekryptera objekt
  i en krypterad PDF-fil som xref inte pekar på (till exempel i en tidigare version). Provet
  `test_krypterad_fil_lases_dekrypterad` i `kontroll/test/test_pdf_barare.py` fäller ett brott.
  Uppgradera inte pypdf utan att köra proven.
- `bygg/pdf_fall.py`, `bygg/jamforelser.py` och `kontroll/test/fixturer_pdf.py` använder
  `PdfWriter._add_object` för att lägga till objekt i en PDF-fil. Det gäller bygget och proven, inte
  kontrollen.

## Bygget och proven

Skripten i `bygg/` och proven i `kontroll/test/` och `bygg/test/` använder direkt paketen i
`requirements-bygg.txt` och `kontroll/requirements-dev.txt`. Hela miljön, med kontrollens paket
ovan, paketen nedan och alla deras beroenden, också pip, setuptools och wheel, är låst med version
och SHA-256 i `requirements-lock.txt`. Den är gjord med pip-tools ur de två filerna (kommandot står
överst i den) och har de versioner som användes på byggdatorn (Windows, CPython 3.12). pywin32
installeras bara på Windows.

| Paket | Version | Licens | Varför |
|---|---|---|---|
| reportlab | 5.1.3 | BSD license (see license.txt for details), Copyright (c) 2000-2025, ReportLab Inc. | Bygger PDF-fallen som görs med skript, och provens PDF-filer. |
| pyHanko | 0.38.2 | MIT | Signerar fall 06 och provens signerade filer. |
| pywin32 | 312 | PSF | Styr Word 16 via COM (Windows). |
| pip-tools | 7.7.0 | BSD-3-Clause | Gör `kontroll/requirements.txt` med hashar. |
| Markdown | 3.11.4 | BSD-3-Clause | Gör HTML av `README.md` för `LAS_MIG.pdf`. |
| pytest | 9.2.0 | MIT | Kör proven, också provet av `referens/` i `bygg/gor_release.py`. |
| charset-normalizer | 3.5.3 | MIT | Krävs av reportlab. |
| pyhanko-certvalidator | 0.33.1 | MIT | Krävs av pyHanko. |
| tzlocal | 5.4.5 | MIT | Krävs av pyHanko. |
| tzdata | 2026.6 | Apache-2.0 | Krävs av tzlocal. |
| oscrypto | 1.3.0 | MIT | Krävs av pyhanko-certvalidator. |
| uritools | 7.0.3 | MIT | Krävs av pyhanko-certvalidator. |
| certifi | 2026.11.20 | MPL-2.0 | Krävs av pyhanko-certvalidator. |
| aiohttp | 3.14.5 | Apache-2.0 AND MIT | Krävs av pyhanko-certvalidator. |
| aiohappyeyeballs | 2.7.1 | PSF-2.0 | Krävs av aiohttp. |
| aiosignal | 1.4.0 | Apache 2.0 | Krävs av aiohttp. |
| attrs | 26.1.0 | MIT | Krävs av aiohttp. |
| frozenlist | 1.8.0 | Apache-2.0 | Krävs av aiohttp. |
| multidict | 7.2.1 | Apache-2.0 | Krävs av aiohttp. |
| propcache | 0.5.4 | Apache-2.0 | Krävs av aiohttp. |
| yarl | 1.25.1 | Apache-2.0 | Krävs av aiohttp. |
| idna | 3.21 | BSD-3-Clause | Krävs av yarl. |
| typing_extensions | 4.16.0 | PSF-2.0 | Krävs av aiosignal. |
| build | 1.6.1 | MIT | Krävs av pip-tools. |
| click | 8.5.1 | BSD-3-Clause | Krävs av pip-tools. |
| pip | 26.3 | MIT | Krävs av pip-tools; `bygg/ladda_ner_wheels.py` hämtar paketen med pip. |
| setuptools | 84.2.1 | MIT | Krävs av pip-tools. |
| wheel | 0.48.0 | MIT | Krävs av pip-tools. |
| packaging | 26.4 | Apache-2.0 OR BSD-2-Clause | Krävs av build; `bygg/ladda_ner_wheels.py` prövar med det vilka paket som passar vilken Python-version. |
| pyproject_hooks | 1.3.3 | MIT | Krävs av build. |
| colorama | 0.4.6 | BSD License | Krävs av build och pytest på Windows. |
| iniconfig | 2.3.1 | MIT | Krävs av pytest. |
| pluggy | 1.7.0 | MIT | Krävs av pytest. |
| Pygments | 2.21.0 | BSD-2-Clause | Krävs av pytest. |

Program som bygget använder, och som inte följer med:

- **Word 16** (Microsoft 365), styrt via COM, bygger Word-fallen (11, 12, 13, 14 och 17), PDF-filerna
  som Word sparar (fall 01, 08 och 15), de rena Word-filerna och jämförelsernas Word-filer. Kontrollen
  behöver inte Word.
- **Microsoft Edge** skriver ut fall 16 (e-post utskriven till PDF) och `LAS_MIG.pdf` till PDF.
- **git** används av `bygg/frys.py` (när fallen fryses), `bygg/sha256sums.py` och `bygg/sok_igenom.py`
  (i git-repot) och `bygg/gor_release.py` (filerna som packas i zip-filen).

`bygg/sok_igenom.py` använder bara Pythons standardbibliotek och pypdfium2 (för sidornas text i
PDF-filerna), så den går att köra i kontrollens miljö. `bygg/gor_release.py` använder också packaging
(genom `bygg/ladda_ner_wheels.py`) och pytest (för provet som kör kontrollen igen på `referens/`), och
utan pypdfium2 gör det ingen zip-fil.

## Licenser för paketets egna filer

- Koden (kontrollen och byggskripten) och texterna har MIT-licens, se `LICENSE`.
- Testfilerna i `original/` har CC0, se `original/LICENSE`.
- De fem rena filerna i `kontroll/test/rena/` är testfiler som de i `original/` och har också CC0.
  Mappen har ingen egen licensfil, eftersom proven kräver att den bara innehåller de fem filerna.
- Utfilerna i `referens/` är testfilerna efter maskering och har, som testfilerna, CC0. Rapporterna
  och beskrivningarna där är texter och har MIT-licens.
