"""Gemensamt för kontrollens prov: gör kontrollera.py importerbar och ger testmiljön som fixtur.

Byggarna av små PDF- och Word-filer ligger i provfiler.py (se varför där). Proven av
PDF-bärarna bygger sina filer i fixturer_pdf.py, också med reportlab och pyHanko, och proven av
Word-bärarna i fixturer_docx.py. Allt som proven behöver står i kontroll/requirements-dev.txt.

Prov som behöver Tesseract (fixturen `ocr`) tar den ur KONTROLL_TESSERACT och KONTROLL_TESSDATA,
annars ur PATH, annars den som följer med Privera 1.0.0 (provfiler.hitta_tesseract). Saknas den
hoppas proven över, och pytest -rs skriver ut skälet för vart och ett.
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

KONTROLL = Path(__file__).resolve().parents[1]
if str(KONTROLL) not in sys.path:
    sys.path.insert(0, str(KONTROLL))

import kontrollera as k  # noqa: E402
from provfiler import UTAN_TESSERACT, bygg_testmiljo, hitta_tesseract  # noqa: E402  (provfiler ligger här)


@pytest.fixture
def testmiljo(tmp_path: Path) -> dict:
    """original/ med fall 01 (PDF) och 02 (Word), facit.json och en tom mapp för utfiler."""
    return bygg_testmiljo(tmp_path)


@pytest.fixture
def bygg_miljo():
    """Bygger testmiljön i en given mapp (för prov som vill välja mappnamnet själva)."""
    return bygg_testmiljo


@pytest.fixture
def ocr() -> k.Ocr:
    hittad = hitta_tesseract()
    if hittad is None:
        pytest.skip(UTAN_TESSERACT)
    return k.Ocr(*hittad)
