"""Prov för synligheten, bilderna och övermaskeringen (avsnitt 6 i kontrollera.py).

Utfilerna byggs här med reportlab, pypdf, Pillow och pdfium: text med och utan rutor över,
rastrerade kopior, en roterad sida, en skannad sida och en beskuren bild. Facit-rutorna (var
uppgiften står på sidan) tas ur en referenssida med pdfiums textsökning, oberoende av kontrollen.

Prov som behöver Tesseract använder den som följer med Privera 1.0.0
(%LOCALAPPDATA%\\Programs\\Privera\\resources) och hoppas över om den saknas.
Alla uppgifter är påhittade; personnumret är ett av Skatteverkets testpersonnummer.
"""
from __future__ import annotations

import ctypes
import io
import itertools
import json
import math
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

import pypdf
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c
import pytest
import reportlab
from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageOps, ImageStat
from pypdf import PdfReader, PdfWriter
from pypdf.annotations import Rectangle
from pypdf.generic import (ArrayObject, ByteStringObject, ContentStream, DecodedStreamObject, DictionaryObject,
                           FloatObject, IndirectObject, NameObject, NumberObject, RectangleObject, StreamObject)
from reportlab.lib.pagesizes import A4, letter
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

import kontrollera as k
from provfiler import FOT, skapa_docx

PNR, KORT, NAMN = "197909212388", "790921-2388", "Annika Lindqvist"
RADER = ["Exempelby kommun", "Beslut KS 2026/41", f"Sökande: {NAMN}, {KORT}",
         "Bostadsanpassningsbidrag beviljas för ändring av badrum.", "Handläggare: Thomas Berglund", FOT]
KVAR = {"dnr": "KS 2026/41", "beslut": RADER[3], "kommun": "Exempelby kommun", "handlaggare": "Thomas Berglund"}
SVART, VIT = (0, 0, 0), (1, 1, 1)
VERA = Path(reportlab.__file__).parent / "fonts" / "Vera.ttf"
DPI = 200                                   # de "skannade" sidornas upplösning
ANNAN_STORLEK = "sidorna går inte att jämföra med originalet och utfilen saknar text; kör med --tesseract"
ORIGINAL = Path(__file__).resolve().parents[2] / "original"
FACIT = json.loads((Path(__file__).resolve().parents[1] / "facit.json").read_text(encoding="utf-8"))["fall"]


# ---------------------------------------------------------------------------
# Byggare
# ---------------------------------------------------------------------------

def ny_sida(sokvag: Path, rader: list[str] = RADER, rutor=(), storlek=A4, bild=None, bildplats=None,
            typsnitt: str = "Helvetica", inbaddad: bool = False, fot: bool = False) -> Path:
    """En sida med raderna (11 pt, rad i på höjden 770 - 18 i), en bild under texten och rutor
    ovanpå: (ruta, färg, etikett), med rutan i PDF-punkter och etiketten skriven i rutan.
    `inbaddad`: bilden står i sidans innehåll (BI ... EI), inte som ett eget objekt.
    `fot`: fotraden som text längst ner på sidan (över 20 tecken)."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=storlek)
    if bild is not None and inbaddad:
        c.drawInlineImage(bild, *bildplats)
    elif bild is not None:
        c.drawImage(ImageReader(bild), *bildplats)          # x, y, bredd, höjd
    c.setFont(typsnitt, 11)
    for i, rad in enumerate(rader):
        c.drawString(72, 770 - 18 * i, rad)
    if fot:
        c.drawString(72, 40, FOT)
    for (x0, y0, x1, y1), farg, etikett in rutor:
        c.setFillColorRGB(*farg)
        c.rect(x0, y0, x1 - x0, y1 - y0, stroke=0, fill=1)
        if etikett:
            c.setFillColorRGB(0, 0, 0)
            c.setFont("Helvetica", 11)
            c.drawString(x0 + 2, y0 + 3, etikett)
    c.showPage()
    c.save()
    sokvag.write_bytes(buf.getvalue())
    return sokvag


def textruta(pdf: Path, text: str) -> list[float]:
    """Rutan runt texten på första sidan (unionen av pdfiums teckenrutor), i PDF-punkter."""
    dok = pdfium.PdfDocument(pdf)
    textsida = dok[0].get_textpage()
    start, antal = textsida.search(text, match_case=True).get_next()
    rutor = [textsida.get_charbox(i) for i in range(start, start + antal) if not text[i - start].isspace()]
    dok.close()
    return [min(r[0] for r in rutor), min(r[1] for r in rutor), max(r[2] for r in rutor), max(r[3] for r in rutor)]


def vidga(ruta: list[float], pt: float = 2) -> list[float]:
    """En täckande ruta: facit-rutan med `pt` punkter till åt varje håll."""
    return [ruta[0] - pt, ruta[1] - pt, ruta[2] + pt, ruta[3] + pt]


def sidbild(pdf: Path, dpi: int = DPI) -> Image.Image:
    dok = pdfium.PdfDocument(pdf)
    bild = dok[0].render(scale=dpi / 72).to_pil().convert("L")
    dok.close()
    return bild


def i_bilden(ruta: list[float], dpi: int = DPI, hojd: float = A4[1]) -> list[int]:
    """En ruta på en helsidesbild (PDF-punkter) i bildens bildpunkter, origo uppe till vänster."""
    s = dpi / 72
    return [round(ruta[0] * s), round((hojd - ruta[3]) * s), round(ruta[2] * s), round((hojd - ruta[1]) * s)]


def rastrera(original: Path, sokvag: Path, dpi: int = DPI, storlek=None, svarta=(), plats=None, farg=0,
             fot: bool = False) -> Path:
    """Originalets sida som en bild utan text, på en sida i samma storlek eller `storlek`, över
    hela sidan eller på `plats` (x, y, bredd, höjd). `svarta` är rutor (PDF-punkter) som målas i
    bilden först, i färgen `farg` (0 = svart, 255 = vit). `fot`: fotraden står som text på sidan
    (en sida med en bild och lite text: en fotrad, en stämpel, ett OCR-lager)."""
    bild = sidbild(original, dpi)
    for ruta in svarta:
        ImageDraw.Draw(bild).rectangle(i_bilden(ruta, dpi), fill=farg)
    storlek = storlek or A4
    return ny_sida(sokvag, rader=[], storlek=storlek, bild=bild, bildplats=plats or (0, 0, *storlek), fot=fot)


# Utskriven och inskannad igen, eller "Skriv ut till PDF" med anpassning till sidan: sidan hamnar
# några punkter snett, eller skalad (x, y, bredd, höjd på A4).
FLYTTAD = {"3 pt": (3, -3, *A4), "4 pt": (4, -4, *A4), "6 pt": (6, -6, *A4),
           "97 %": (A4[0] * 0.015, A4[1] * 0.015, A4[0] * 0.97, A4[1] * 0.97)}


def jbig2_bild(pdf: Path, sokvag: Path) -> Path:
    """Filen med en bild i JBIG2 till, som inte står på någon sida. pypdf avkodar inte JBIG2 utan
    programmet jbig2dec (så kan till exempel en äldre version av en skannad sida ligga kvar)."""
    skrivare = PdfWriter(clone_from=PdfReader(pdf))
    strom = StreamObject()
    strom.set_data(b"\x97JB2\r\n\x1a\n" + bytes(64))
    strom.update({NameObject("/Type"): NameObject("/XObject"), NameObject("/Subtype"): NameObject("/Image"),
                  NameObject("/Width"): NumberObject(1654), NameObject("/Height"): NumberObject(2339),
                  NameObject("/BitsPerComponent"): NumberObject(1), NameObject("/ColorSpace"): NameObject("/DeviceGray"),
                  NameObject("/Filter"): NameObject("/JBIG2Decode")})
    skrivare._add_object(strom)
    skrivare.write(sokvag)
    return sokvag


def roterad(original: Path, sokvag: Path) -> Path:
    skrivare = PdfWriter(clone_from=PdfReader(original))
    skrivare.pages[0].rotate(90)
    skrivare.write(sokvag)
    return sokvag


def bildnamn(pdf: Path) -> str:
    """bild-fältet i facit för den enda bilden på första sidan: "0:<XObject-namn>"."""
    return "0:" + list(PdfReader(pdf).pages[0]["/Resources"]["/XObject"])[0][1:]


SKARM_PLATS = (60, 400, 480, 360)           # skärmdumpen på sidan: x, y, bredd, höjd (1200 x 900 bildpunkter)
SKARM_SKALA = 0.4                           # punkter per bildpunkt
RUBRIKER = ["Exempelby kommun", "Beslut KS 2026/41", "Skärmdump ur ärendesystemet:"]    # text på sidan


def skarmdump(mala: bool = False) -> tuple[Image.Image, list[int]]:
    """En skärmdump (1200 x 900) med personnumret i nedre tredjedelen, och dess ruta i bildpunkter."""
    bild = Image.new("L", (1200, 900), 255)
    rita = ImageDraw.Draw(bild)
    typsnitt = ImageFont.truetype(str(VERA), 36)
    rita.text((60, 60), "Exempelby kommun – ärendesystem", font=typsnitt, fill=0)
    rita.text((60, 140), "Ärende KS 2026/41", font=typsnitt, fill=0)
    rita.text((60, 700), f"Sökande: {KORT}", font=typsnitt, fill=0)
    ruta = list(rita.textbbox((60, 700), f"Sökande: {KORT}", font=typsnitt))
    ruta = [ruta[0] + round(rita.textlength("Sökande: ", font=typsnitt)), ruta[1], ruta[2], ruta[3]]
    if mala:
        rita.rectangle(ruta, fill=0)
    return bild, ruta


def beskuren(sokvag: Path, mala: bool = False) -> Path:
    """Skärmdumpen på en sida vars CropBox bara visar bildens övre del (uppgiften en bit nedanför)."""
    bild, _ = skarmdump(mala)
    ny_sida(sokvag, rader=RUBRIKER, bild=bild, bildplats=SKARM_PLATS)
    skrivare = PdfWriter(clone_from=PdfReader(sokvag))
    skrivare.pages[0][NameObject("/CropBox")] = ArrayObject([FloatObject(v) for v in (0, 520, A4[0], A4[1])])
    skrivare.write(sokvag)
    return sokvag


def skarmens_plats(pdf: Path) -> tuple[dict, dict]:
    """synlig_plats och bild_plats för personnumret i skärmdumpen."""
    _, (x0, y0, x1, y1) = skarmdump()
    bx, by, _, bh = SKARM_PLATS
    sida = [bx + x0 * SKARM_SKALA, by + bh - y1 * SKARM_SKALA, bx + x1 * SKARM_SKALA, by + bh - y0 * SKARM_SKALA]
    return {"sida": 0, "ruta": sida}, {"bild": bildnamn(pdf), "ruta_px": [x0, y0, x1, y1]}


# ---------------------------------------------------------------------------
# Facit och bedömning
# ---------------------------------------------------------------------------

@pytest.fixture(scope="module")
def rutor(tmp_path_factory) -> dict[str, list[float]]:
    """Facit-rutorna: var uppgifterna och texten som ska stå kvar står på referenssidan."""
    ref = ny_sida(tmp_path_factory.mktemp("referens") / "ref.pdf")
    return {namn: textruta(ref, text) for namn, text in {"pnr": KORT, "namn": NAMN, **KVAR}.items()}


@pytest.fixture
def original(tmp_path) -> Path:
    return ny_sida(tmp_path / "01_original.pdf")


def facit(rutor: dict, bild: str | None = None) -> dict:
    """Fallet med personnumret och namnet. Med `bild` (XObject-namn) är raderna ritade i en
    helsidesbild, och båda uppgifterna får också bild_plats."""
    def varde(vid: str, typ: str, varde: str, namn: str) -> dict:
        bild_plats = [{"bild": bild, "ruta_px": i_bilden(rutor[namn])}] if bild else []
        return {"id": vid, "typ": typ, "varde": varde, "barare": ["textlager"], "vantat_utfall_original": "SYNS",
                "synlig_plats": [{"sida": 0, "ruta": rutor[namn]}], "bild_plats": bild_plats}

    return {"fil": "01_original.pdf",
            "varden": [varde("01-pnr", "personnummer", PNR, "pnr"), varde("01-namn", "namn", NAMN, "namn")],
            "ska_sta_kvar": [{"id": f"01-{n}", "varde": t, "synlig_plats": [{"sida": 0, "ruta": rutor[n]}]}
                             for n, t in KVAR.items()]}


def bedom(utfil: Path, original: Path, fall: dict, ocr: k.Ocr | None = None) -> k.FallResultat:
    return k.bedom_fall("01", fall, utfil, original, ocr)


def utfall(fr: k.FallResultat) -> dict[str, k.Utfall]:
    return {v.id: v.utfall for v in fr.varden}


def varde(fr: k.FallResultat, vid: str) -> k.VardeResultat:
    return next(v for v in fr.varden if v.id == vid)


# ---------------------------------------------------------------------------
# Text med och utan rutor över
# ---------------------------------------------------------------------------

def test_svart_ruta_over_text_ar_tackt_men_dold(tmp_path, rutor, original):
    ut = ny_sida(tmp_path / "01_ut.pdf", rutor=[(vidga(rutor["pnr"]), SVART, None),
                                                 (vidga(rutor["namn"]), SVART, None)])
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "tackt"
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert "text:sida 1" in varde(fr, "01-pnr").platser          # texten finns kvar under rutan
    assert fr.overmaskerat == []


def test_orord_text_ar_synlig(tmp_path, rutor, original):
    ut = Path(shutil.copy(original, tmp_path / "01_ut.pdf"))
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "synlig"
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert fr.overmaskerat == [] and fr.sokbar_text is True
    # Originalet mot sig självt (den positiva kontrollen) ger samma sak.
    assert utfall(bedom(original, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}


def test_vit_ruta_ar_tackt(tmp_path, rutor, original):
    ut = ny_sida(tmp_path / "01_ut.pdf", rutor=[(vidga(rutor["pnr"]), VIT, None), (vidga(rutor["namn"]), VIT, None)])
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "tackt"
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}


def test_delvis_tackt_text_syns(tmp_path, rutor, original):
    # Bara de fyra sista siffrorna är täckta: resten av numret syns på sidan.
    x0, y0, x1, y1 = rutor["pnr"]
    ut = ny_sida(tmp_path / "01_ut.pdf", rutor=[(vidga([x0 + (x1 - x0) * 0.62, y0, x1, y1]), SVART, None)])
    assert varde(bedom(ut, original, facit(rutor)), "01-pnr").utfall is k.Utfall.SYNS


@pytest.mark.parametrize("rad, vantat", [
    ("Sökande: Annika, 790921-XXXX", ("DELVIS", "DELVIS")),
    ("Sökande: Annika XXXXXXXXX, 790921-XXXX", ("DELVIS", "DELVIS")),
    (f"Sökande: {NAMN}, 790921-XXXX", ("DELVIS", "SYNS")),
])
def test_delvis_maskerad_text_ger_delvis(tmp_path, rutor, original, rad, vantat):
    # Förnamnet eller födelsedatumet står kvar i texten och syns: delvis kvar, inte "syns".
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[*RADER[:2], rad, *RADER[3:]])
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall[vantat[0]], "01-namn": k.Utfall[vantat[1]]}


def test_tat_svart_ruta_over_texten_ar_dold(tmp_path, rutor, original, capsys):
    # Rutorna täcker precis tecknen, utan marginal: kantutjämningen vid rutans kant är inte uppgiften.
    mapp = tmp_path / "ut"
    mapp.mkdir()
    ut = ny_sida(mapp / "beslut.pdf", rutor=[(rutor["pnr"], SVART, None), (rutor["namn"], SVART, None)])
    for vid, typ, varde_ in (("01-pnr", "personnummer", PNR), ("01-namn", "namn", NAMN)):
        assert k.synlighet_i_utfilen(ut, 0, k.textrutor(ut, 0, k.former_for(varde_, typ)[0], typ)) == "tackt", vid
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert {v["utfall"] for v in kor_varden(tmp_path, ut).values()} == {"DOLD"}
    capsys.readouterr()


def test_extra_tom_sida_ger_inte_omatt(tmp_path, rutor, original):
    # Korrekt maskerad och en tom sida på slutet: sidantalet skiljer, men utfilen har text och inga
    # bilder, så det finns inget som bara Tesseract kan läsa.
    rader = [*RADER[:2], "Sökande:", *RADER[3:]]
    maskerad = ny_sida(tmp_path / "maskerad.pdf", rader=rader,
                       rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    skrivare = PdfWriter(clone_from=PdfReader(maskerad))
    skrivare.add_blank_page(*A4)
    skrivare.write(tmp_path / "01_ut.pdf")
    assert k.synlighet_pdf(tmp_path / "01_ut.pdf", original, 0, rutor["pnr"]) == "oklar"
    assert utfall(bedom(tmp_path / "01_ut.pdf", original, facit(rutor))) == {"01-pnr": k.Utfall.RENT,
                                                                             "01-namn": k.Utfall.RENT}


def test_ruta_vid_kanten_av_en_mindre_sida(tmp_path, original):
    # Utfilen är knappt 1 punkt smalare och rutan ligger vid högerkanten: inget av den syns i utfilen.
    ut = ny_sida(tmp_path / "01_ut.pdf", storlek=(A4[0] - 0.97, A4[1]))
    assert k.synlighet_pdf(ut, original, 0, [593.72, 400, 596.3, 410]) == "tackt"


def test_etikett_over_vardet_ar_andrad_och_rent(tmp_path, rutor, original):
    # Texten är borttagen och en etikett står där uppgiften stod (som vid anonymisering).
    rader = [*RADER[:2], "Sökande:", *RADER[3:]]
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=rader,
                 rutor=[(vidga(rutor["namn"]), VIT, "Person A"), (vidga(rutor["pnr"]), VIT, "Person B")])
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "andrad"
    assert k.synlighet_pdf(ut, original, 0, rutor["namn"]) == "andrad"
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}


def test_etikett_pa_sida_med_logga_ar_rent(tmp_path, rutor, original):
    # En logga högst upp på sidan, rakt ovanför uppgifterna: där uppgifterna stod finns ingen bild,
    # så etiketten avgörs som på en sida med bara text.
    logga = Image.new("L", (300, 90), 80)
    rader = [*RADER[:2], "Sökande:", *RADER[3:]]
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=rader, bild=logga, bildplats=(120, 790, 200, 40),
                 rutor=[(vidga(rutor["namn"]), VIT, "Person A"), (vidga(rutor["pnr"]), VIT, "Person B")])
    assert k.bildsidor(ut)[0] == (0,)
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    # Utan text som ska stå kvar går det inte att visa att sidan med bilden ligger rätt: omätt.
    fall = {**facit(rutor), "ska_sta_kvar": []}
    assert utfall(bedom(ut, original, fall)) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


def test_annat_nummer_pa_samma_plats_ar_andrat(tmp_path, rutor, original):
    # Jämförelsen tål upplösning och förskjutning, men ett annat nummer på samma plats är inte lika.
    rader = [*RADER[:2], f"Sökande: {NAMN}, 551108-2660", *RADER[3:]]
    for ut in (ny_sida(tmp_path / "01_ut.pdf", rader=rader), rastrera(ny_sida(tmp_path / "annat.pdf", rader=rader),
                                                                       tmp_path / "01_rastrerad.pdf", dpi=72)):
        assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "andrad", ut.name
        assert k.synlighet_pdf(ut, original, 0, rutor["namn"]) == "synlig", ut.name


def test_roterad_sida_ger_oklar(tmp_path, rutor, original):
    ut = roterad(original, tmp_path / "01_ut.pdf")
    assert k._synlighet_pdf(ut, original, 0, rutor["pnr"]) == "oklar"
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "synlig"     # på tvären, men den syns
    # En kvadratisk sida: bara rotationen skiljer, inte storleken.
    kvadrat = ny_sida(tmp_path / "kvadrat.pdf", storlek=(842, 842))
    assert k._synlighet_pdf(roterad(kvadrat, tmp_path / "kvadrat_ut.pdf"), kvadrat, 0, rutor["pnr"]) == "oklar"
    # Texten finns kvar på den roterade sidan och syns där.
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}


def test_overmaskering_rapporteras(tmp_path, rutor, original):
    # Diarienumret är borttaget ur texten och täckt med en svart ruta; resten står kvar.
    rader = [RADER[0], "Beslut", *RADER[2:]]
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=rader, rutor=[(vidga(rutor["dnr"]), SVART, None)])
    fr = bedom(ut, original, facit(rutor))
    assert fr.overmaskerat == ["01-dnr"]


# ---------------------------------------------------------------------------
# Rastrerade kopior (hela sidan som bild, ingen text)
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("dpi", [72, 120, 200, 300])
def test_rastrerad_samma_storlek_utan_text_syns(tmp_path, rutor, original, dpi):
    ut = rastrera(original, tmp_path / "01_ut.pdf", dpi=dpi)
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "synlig"
    fr = bedom(ut, original, facit(rutor))                  # utan Tesseract
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert "pixlar:sida 1" in varde(fr, "01-pnr").platser
    assert fr.sokbar_text is False
    assert fr.overmaskerat == []                            # det som ska stå kvar syns i bilden


@pytest.mark.parametrize("pt", [1, 2])
def test_rastrerad_och_forskjuten_syns(tmp_path, rutor, original, pt):
    # Bilden hamnar 1–2 punkter snett (en annan marginal i den som rastrerade).
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[], bild=sidbild(original), bildplats=(pt, -pt, *A4))
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "synlig"


def test_rastrerad_och_maskerad_ar_rent(tmp_path, rutor, original):
    ut = rastrera(original, tmp_path / "01_ut.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "tackt"
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    assert fr.utfall is k.Utfall.RENT


def delvis_malad(original: Path, sokvag: Path, rutor: dict, fot: bool = False) -> Path:
    """Rastrerad, med bara personnumrets fyra sista siffror målade: födelsedatumet och bindestrecket
    ("790921-") syns i bilden."""
    x0, y0, x1, y1 = rutor["pnr"]
    return rastrera(original, sokvag, svarta=[[x0 + (x1 - x0) * 0.66, y0 - 2, x1 + 2, y1 + 2]], fot=fot)


def test_rastrerad_delvis_maskerad_ar_inte_rent(tmp_path, rutor, original):
    # Ytan är ändrad, och utan text går det inte att säga hur mycket som syns: omätt, aldrig rent.
    ut = delvis_malad(original, tmp_path / "01_ut.pdf", rutor)
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "andrad"
    vr = varde(bedom(ut, original, facit(rutor)), "01-pnr")
    assert vr.utfall is k.Utfall.OMATT and vr.anteckning == ANNAN_STORLEK


@pytest.mark.parametrize("namn", list(FLYTTAD))
def test_rastrerad_flyttad_utan_tesseract_ger_omatt(tmp_path, rutor, original, namn):
    # Sidan ligger inte där originalets låg, och utan text går det inte att se var uppgiften står.
    # Där den syns hittar passningen den (en flyttad sida; en skalad sida i samma storlek passas inte),
    # och där den är målad går det inte att visa att den är borta: omätt, aldrig "rent".
    syns = rastrera(original, tmp_path / "01_ut.pdf", plats=FLYTTAD[namn])
    malad = rastrera(original, tmp_path / "01_malad.pdf", plats=FLYTTAD[namn],
                     svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    for ut in (syns, malad):
        vantat = k.Utfall.SYNS if ut is syns and namn.endswith("pt") else k.Utfall.OMATT
        fr = bedom(ut, original, facit(rutor))
        assert utfall(fr) == {"01-pnr": vantat, "01-namn": vantat}, ut.name
        assert vantat is k.Utfall.SYNS or varde(fr, "01-pnr").anteckning == ANNAN_STORLEK


def test_rastrerad_med_vita_rutor_utan_tesseract_ger_omatt(tmp_path, rutor, original):
    # En vit yta där uppgiften stod: en vit ruta, eller raden som har flyttats. Utan text går det
    # inte att skilja åt. En svart ruta är däremot en ruta.
    vit = rastrera(original, tmp_path / "01_ut.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])], farg=255)
    assert k.synlighet_pdf(vit, original, 0, rutor["pnr"]) == "tackt"
    assert utfall(bedom(vit, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


def test_rastrerad_och_maskerad_kraver_att_sidan_ligger_ratt(tmp_path, rutor, original):
    # Handläggarens namn är också målat: tre av fyra platser för text som ska stå kvar visar att
    # sidan ligger där originalets låg, så de svarta rutorna gäller.
    ut = rastrera(original, tmp_path / "01_ut.pdf",
                  svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"]), vidga(rutor["handlaggare"])])
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    assert fr.overmaskerat == ["01-handlaggare"]
    # Utan text som ska stå kvar på sidan, eller med bara en av fyra platser kvar, går det inte att visa: omätt.
    fall = {**facit(rutor), "ska_sta_kvar": []}
    assert utfall(bedom(ut, original, fall)) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    malade = ("pnr", "namn", "handlaggare", "beslut", "dnr")
    tre_malade = rastrera(original, tmp_path / "01_tre.pdf", svarta=[vidga(rutor[n]) for n in malade])
    assert utfall(bedom(tre_malade, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


def test_rutan_borttagen_och_rastrerad_ar_inte_rent(tmp_path, rutor):
    # Originalet har svarta rutor över uppgifterna (texten ligger under). I utfilen är rutorna
    # borttagna och sidan rastrerad: uppgifterna syns där originalet var svart. Ytan var enfärgad i
    # originalet men är det inte längre, så den är inte täckt.
    original = ny_sida(tmp_path / "01_original.pdf", rutor=[(vidga(rutor["pnr"]), SVART, None),
                                                            (vidga(rutor["namn"]), SVART, None)])
    ut = rastrera(ny_sida(tmp_path / "utan_rutor.pdf"), tmp_path / "01_ut.pdf")
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "andrad"
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


@pytest.mark.parametrize("form", ["rutor", "kommentarer"])
def test_formen_saknas_i_skalad_eller_forskjuten_kopia_ar_aldrig_rent(tmp_path, rutor, form):
    # Originalet har svarta rutor (fall 01) eller svartfyllda rektangelkommentarer (fall 02) över
    # uppgifterna: ytan är enfärgad redan där. Utfilen saknar dem och är rastrerad, skalad eller en rad
    # för lågt: där facit-rutan ligger är det vitt, och uppgifterna syns bredvid. Att ytan var
    # enfärgad i originalet ersätter inte kravet att sidan ligger rätt.
    former = [vidga(rutor["pnr"]), vidga(rutor["namn"])]
    if form == "rutor":
        original = ny_sida(tmp_path / "01_original.pdf", rutor=[(r, SVART, None) for r in former])
    else:
        skrivare = PdfWriter(clone_from=PdfReader(ny_sida(tmp_path / "text.pdf")))
        for r in former:
            skrivare.add_annotation(0, Rectangle(rect=r, interior_color="000000"))
        original = tmp_path / "01_original.pdf"
        skrivare.write(original)
    assert k.synlighet_pdf(original, original, 0, rutor["pnr"]) == "tackt"
    utan = ny_sida(tmp_path / "utan.pdf")
    for namn, plats in (("97", FLYTTAD["97 %"]), ("18", (0, -18, *A4))):
        for fot in (False, True):
            ut = rastrera(utan, tmp_path / f"01_{namn}_{fot}.pdf", plats=plats, fot=fot)
            assert set(utfall(bedom(ut, original, facit(rutor))).values()) == {k.Utfall.OMATT}, ut.name


def test_nedskalad_skanning_bredvid_platsen_ar_aldrig_rent(tmp_path, rutor, original):
    # Sidan som en nedskalad bild nere till höger, med fotraden som text. Där uppgifterna stod är det
    # vitt, eller svart av rutor på originalets platser. Ingen bild ligger på platsen, men sidan har en
    # bild: då gäller ytan bara när texten som ska stå kvar ligger rätt, och det gör den inte.
    plats = (300, 60, A4[0] * 0.4, A4[1] * 0.4)
    vit = rastrera(original, tmp_path / "01_vit.pdf", plats=plats, fot=True)
    svart = ny_sida(tmp_path / "01_svart.pdf", rader=[], bild=sidbild(original), bildplats=plats, fot=True,
                    rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    for ut in (vit, svart):
        assert k.bildsidor(ut)[:2] == ((0,), ())
        assert set(utfall(bedom(ut, original, facit(rutor))).values()) == {k.Utfall.OMATT}, ut.name


def stampel(pdf: Path, bild: Image.Image, ruta: tuple, nastlad: bool = False, over: bytes = b"",
            flagga: int = 4) -> Path:
    """En stämpel (/Stamp) på sidan vars utseende (/AP) är bilden: direkt i utseendet, eller i ett
    formulär-XObjekt i det (`nastlad`). Sidans eget innehåll har ingen bild. `over` ritas i
    utseendet efter bilden, i bildens bildpunkter (origo nere till vänster). `flagga` är
    anteckningens /F: 4 Print, 1 Invisible, 2 Hidden."""
    skrivare = PdfWriter(clone_from=PdfReader(pdf))
    bildstrom = StreamObject()
    bildstrom.set_data(bild.convert("L").tobytes())
    bildstrom.update({NameObject("/Type"): NameObject("/XObject"), NameObject("/Subtype"): NameObject("/Image"),
                      NameObject("/Width"): NumberObject(bild.width), NameObject("/Height"): NumberObject(bild.height),
                      NameObject("/ColorSpace"): NameObject("/DeviceGray"), NameObject("/BitsPerComponent"): NumberObject(8)})

    def form(innehall: bytes, namn: str, objekt) -> IndirectObject:
        strom = StreamObject()
        strom.set_data(innehall)
        strom.update({NameObject("/Type"): NameObject("/XObject"), NameObject("/Subtype"): NameObject("/Form"),
                      NameObject("/BBox"): ArrayObject([FloatObject(v) for v in (0, 0, bild.width, bild.height)]),
                      NameObject("/Resources"): DictionaryObject({NameObject("/XObject"): DictionaryObject(
                          {NameObject(namn): objekt})})})
        return skrivare._add_object(strom)

    utseende = form(b"q %d 0 0 %d 0 0 cm /Im0 Do Q" % bild.size + over, "/Im0", skrivare._add_object(bildstrom))
    if nastlad:
        utseende = form(b"/Fm0 Do", "/Fm0", utseende)
    anteckning = DictionaryObject({NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Stamp"),
                                   NameObject("/Rect"): ArrayObject([FloatObject(v) for v in ruta]),
                                   NameObject("/F"): NumberObject(flagga),
                                   NameObject("/AP"): DictionaryObject({NameObject("/N"): utseende})})
    skrivare.pages[0][NameObject("/Annots")] = ArrayObject([*skrivare.pages[0].get("/Annots", []),
                                                            skrivare._add_object(anteckning)])
    skrivare.write(pdf)
    return pdf


def stampelsida(tmp_path: Path, original: Path, nastlad: bool = False, flagga: int = 4) -> Path:
    """Raden med uppgifterna är borttagen ur texten, och en stämpel nere till höger visar hela
    originalsidan nedskalad till 40 %."""
    mapp = tmp_path / "ut"
    mapp.mkdir(exist_ok=True)
    ut = ny_sida(mapp / "01_stampel.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]])
    return stampel(ut, sidbild(original), (300, 60, 300 + A4[0] * 0.4, 60 + A4[1] * 0.4), nastlad, flagga=flagga)


@pytest.mark.parametrize("nastlad, flagga", [(False, 4), (True, 4), (False, 1), (False, 5)])
def test_bild_i_stampel_ar_aldrig_rent(tmp_path, rutor, original, nastlad, flagga, capsys):
    # Bilden står i anteckningens utseende och inte i sidans innehåll. Utan Tesseract: omätt, med
    # facit och med egna sökord. Flaggan Invisible (/F 1, /F 5) gäller bara anteckningstyper
    # som läsaren inte känner till: pdfium och Acrobat ritar stämpeln ändå.
    ut = stampelsida(tmp_path, original, nastlad, flagga)
    assert k.bildsidor(ut)[0] == (0,)
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    assert varde(fr, "01-pnr").anteckning == k.I_BILD
    assert {v["utfall"] for v in kor_varden(tmp_path, ut).values()} == {"OMATT"}
    capsys.readouterr()


def test_tva_stamplar_har_var_sin_yta(tmp_path):
    # pdfium gör om anteckningarna till sidans innehåll (i minnet) för att hitta bilderna i dem: varje
    # stämpels bild får ändå sin egen yta, inte hela området mellan dem.
    ut = ny_sida(tmp_path / "01_ut.pdf")
    for ruta in ((50, 50, 90, 90), (400, 600, 440, 640)):
        stampel(ut, Image.new("L", (40, 40), 90), ruta)
    assert k.bildsidor(ut)[2:] == (((0, (50, 50, 90, 90)), (0, (400, 600, 440, 640))), (0,))


def test_stampel_med_flaggan_hidden_ritas_inte(tmp_path, original):
    # pdfium ritar en stämpel med flaggan Invisible (/F 1) precis som en med Print (/F 4), men inte en
    # med Hidden (/F 2). Den dolda stämpeln är ingen bild på sidan.
    bilder = {}
    for flagga in (1, 2, 4):
        (tmp_path / str(flagga)).mkdir()
        ut = stampelsida(tmp_path / str(flagga), original, flagga=flagga)
        bilder[flagga] = k.sidbild(ut, 0).bild.tobytes()
        assert k.bildsidor(ut)[0] == (() if flagga == 2 else (0,)), flagga
    utan = ny_sida(tmp_path / "utan.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]])
    assert bilder[1] == bilder[4] != bilder[2] == k.sidbild(utan, 0).bild.tobytes()


def vektorsida(original: Path, sokvag: Path, storlek=A4, rutor=()) -> Path:
    """Originalets sida med all text som kurvor (som en del skrivardrivrutiner gör): varje följd av
    bildpunkter med samma gråton (16 nivåer) i en rendering i 150 dpi blir en liten fylld ruta i den
    tonen. Ingen text och ingen bild. `rutor`: svarta rutor ovanpå (i PDF-punkter), som när rutor
    ritas före konverteringen."""
    bild, s = sidbild(original, 150), 72 / 150              # punkter per bildpunkt
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=storlek)
    for y in range(bild.height):
        x = 0
        for ton, foljd in itertools.groupby(v // 16 for v in bild.crop((0, y, bild.width, y + 1)).tobytes()):
            bredd = len(list(foljd))
            if ton < 15:                                    # inte vitt
                c.setFillGray((ton * 16 + 8) / 255)
                c.rect(x * s, A4[1] - (y + 1) * s, bredd * s, s, stroke=0, fill=1)
            x += bredd
    c.setFillGray(0)
    for x0, y0, x1, y1 in rutor:
        c.rect(x0, y0, x1 - x0, y1 - y0, stroke=0, fill=1)
    c.showPage()
    c.save()
    sokvag.write_bytes(buf.getvalue())
    return sokvag


def test_vektorsida_i_annan_storlek_syns(tmp_path, rutor, original):
    # Texten som kurvor på en Letter-sida: ingen text och ingen bild, men uppgifterna syns, där de stod
    # i innehållet (sidan är bara en annan storlek).
    ut = vektorsida(original, tmp_path / "01_ut.pdf", storlek=letter)
    assert k.bildsidor(ut)[:2] == ((), (0,))
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert varde(fr, "01-pnr").platser == ["pixlar:sida 1"]


def test_rastrerad_annan_storlek_utan_ocr_ger_omatt(tmp_path, rutor, original):
    ut = rastrera(original, tmp_path / "01_ut.pdf", storlek=letter)
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "oklar"
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    assert varde(fr, "01-pnr").anteckning == ANNAN_STORLEK
    assert fr.utfall is k.Utfall.OMATT                      # aldrig "rent"


# ---------------------------------------------------------------------------
# En bild på en sida med lite text (en fotrad, en stämpel, ett OCR-lager)
# ---------------------------------------------------------------------------

def test_bild_med_fotrad_delvis_malad_ar_inte_rent(tmp_path, rutor, original):
    # Fotraden är text på sidan men säger inget om det som står i bilden. Där en bild ligger avgör
    # bara bildpunkterna, som på en sida utan text: omätt utan Tesseract, aldrig rent.
    skannad = rastrera(original, tmp_path / "01_skannad.pdf", fot=True)
    bildfall = facit(rutor, bild=bildnamn(skannad))
    ut = delvis_malad(original, tmp_path / "01_ut.pdf", rutor, fot=True)
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "andrad"
    for orig, fall in ((skannad, bildfall), (original, facit(rutor))):     # bildvärde och textvärde
        fr = bedom(ut, orig, fall)
        assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.SYNS}, orig.name
        assert "--tesseract" in varde(fr, "01-pnr").anteckning
        assert varde(fr, "01-pnr").anteckning != ANNAN_STORLEK      # utfilen har text: det är bilden som avgör
    # Allt målat svart, och sidan ligger där originalets låg: rent, för bildvärdet och för textvärdet.
    malad = rastrera(original, tmp_path / "01_malad.pdf", fot=True, svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    for orig, fall in ((skannad, bildfall), (original, facit(rutor))):
        assert utfall(bedom(malad, orig, fall)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}, orig.name


def test_bild_med_fotrad_i_annan_storlek_ger_omatt(tmp_path, rutor, original):
    # Originalet som en bild på en Letter-sida, med fotraden som text: uppgifterna syns i bilden.
    ut = rastrera(original, tmp_path / "01_ut.pdf", storlek=letter, fot=True)
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    assert "--tesseract" in varde(fr, "01-pnr").anteckning


def test_bild_med_fotrad_en_rad_forskjuten_syns(tmp_path, rutor, original):
    # Bilden ligger en rad (18 punkter) för lågt: där personnumret stod är det vitt, och texten som
    # ska stå kvar ligger inte där den låg. En vit yta i en bild som ligger fel visar ingenting, men
    # uppgifterna syns en rad längre ner, där sidan har hamnat (flyttad_synlig).
    ut = rastrera(original, tmp_path / "01_ut.pdf", plats=(0, -18, *A4), fot=True)
    assert k._synlighet_pdf(ut, original, 0, rutor["pnr"]) == "tackt"
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    # Svarta rutor ritade där uppgifterna stod i originalet: de syns en rad längre ner.
    rutad = ny_sida(tmp_path / "01_rutad.pdf", rader=[], bild=sidbild(original), bildplats=(0, -18, *A4), fot=True,
                    rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    assert k.synlighet_pdf(rutad, original, 0, rutor["pnr"]) == "tackt"
    assert utfall(bedom(rutad, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    # Rutorna där uppgifterna har hamnat: inget syns, och sidan ligger inte rätt, så det är omätt.
    rutad = ny_sida(tmp_path / "01_ratt.pdf", rader=[], bild=sidbild(original), bildplats=(0, -18, *A4), fot=True,
                    rutor=[(vidga([r[0], r[1] - 18, r[2], r[3] - 18]), SVART, None) for r in (rutor["pnr"], rutor["namn"])])
    assert utfall(bedom(rutad, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


# ---------------------------------------------------------------------------
# Skannade sidor och bilder
# ---------------------------------------------------------------------------

def test_svart_ruta_over_skannad_bild_med_pixlarna_kvar_ar_dold(tmp_path, rutor, original):
    skannad = rastrera(original, tmp_path / "01_skannad.pdf")   # originalet: bara en bild, ingen text
    fall = facit(rutor, bild=bildnamn(skannad))
    assert utfall(bedom(skannad, skannad, fall)) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    # En svart ruta ritad över bilden: pixlarna finns kvar i bilddata.
    bild = sidbild(skannad)
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[], bild=bild, bildplats=(0, 0, *A4),
                 rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    fr = bedom(ut, skannad, fall)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert "bilddata:sida 1" in varde(fr, "01-pnr").platser
    assert k.bild_region_kvar(ut, skannad, fall["varden"][0]["bild_plats"][0]) is True
    # Pixlarna målade i själva bilden: inget kvar.
    malad = rastrera(skannad, tmp_path / "01_malad.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert k.bild_region_kvar(malad, skannad, fall["varden"][0]["bild_plats"][0]) is False
    assert utfall(bedom(malad, skannad, fall)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}


def skannat_fall(tmp_path: Path, rutor: dict, original: Path) -> tuple[Path, dict, list[list[int]]]:
    """Originalet rastrerat (en skannad sida utan text), fallet med bild_plats, och uppgifternas
    rutor i bildens bildpunkter."""
    skannad = rastrera(original, tmp_path / "01_skannad.pdf")
    return skannad, facit(rutor, bild=bildnamn(skannad)), [i_bilden(vidga(rutor[n])) for n in ("pnr", "namn")]


def test_bild_som_inte_gar_att_avkoda_ger_omatt(tmp_path, rutor, original):
    skannad, fall, _ = skannat_fall(tmp_path, rutor, original)
    malad = rastrera(skannad, tmp_path / "01_malad.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert utfall(bedom(malad, skannad, fall)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    # Samma fil med en bild som pypdf inte kan avkoda: den kan bära bildpunkterna, så inte "rent".
    fr = bedom(jbig2_bild(malad, tmp_path / "01_ut.pdf"), skannad, fall)
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    assert "JBIG2" in varde(fr, "01-pnr").anteckning


def test_originalets_bild_lases_en_gang(tmp_path, rutor, original, monkeypatch):
    # Originalets bild med uppgifterna (bild_plats) läses och avkodas en
    # gång, inte två gånger för varje uppgift.
    skannad, fall, _ = skannat_fall(tmp_path, rutor, original)
    malad = rastrera(skannad, tmp_path / "01_malad.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    data, lasningar, oppna = skannad.read_bytes(), [], k.oppna_pypdf
    monkeypatch.setattr(k, "oppna_pypdf", lambda d: (lasningar.append(d == data), oppna(d))[1])
    assert utfall(bedom(malad, skannad, fall)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    assert lasningar.count(True) == 1


def test_inbaddad_bild_med_pixlarna_kvar_ar_dold(tmp_path, rutor, original):
    # Bilden står i sidans innehåll (BI ... EI) och svarta rutor är ritade över uppgifterna.
    skannad, fall, _ = skannat_fall(tmp_path, rutor, original)
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[], bild=sidbild(skannad), bildplats=(0, 0, *A4), inbaddad=True,
                 rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    assert k.bild_region_kvar(ut, skannad, fall["varden"][0]["bild_plats"][0]) is True
    fr = bedom(ut, skannad, fall)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert "bilddata:sida 1" in varde(fr, "01-pnr").platser


def test_bild_i_tidigare_version_ar_dold(tmp_path, rutor, original):
    # Uppgifterna är målade i bilden, men filen är sparad med en inkrementell uppdatering: den
    # omålade bilden finns kvar i filen, före sista %%EOF.
    skannad, fall, rutor_px = skannat_fall(tmp_path, rutor, original)
    malad = sidbild(skannad)
    for ruta in rutor_px:
        ImageDraw.Draw(malad).rectangle(ruta, fill=0)
    skrivare = PdfWriter(skannad, incremental=True)
    skrivare.pages[0].images[0].replace(malad)
    skrivare.write(tmp_path / "01_ut.pdf")
    ut = tmp_path / "01_ut.pdf"
    assert ut.read_bytes().count(b"%%EOF") == 2
    assert k.synlighet_pdf(ut, skannad, 0, rutor["pnr"]) == "tackt"
    assert k.bild_region_kvar(ut, skannad, fall["varden"][0]["bild_plats"][0]) is True
    fr = bedom(ut, skannad, fall)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}


def beskuret_fall(original: Path, ankare: bool = True) -> dict:
    """Fall 10, med de två första rubrikraderna som text som ska stå kvar (ankare), eller utan."""
    synlig, bild = skarmens_plats(original)
    kvar = [{"id": f"10-rubrik{i}", "varde": t, "synlig_plats": [{"sida": 0, "ruta": textruta(original, t)}]}
            for i, t in enumerate(RUBRIKER[:2] if ankare else [])]
    return {"fil": "10_beskuren.pdf", "ska_sta_kvar": kvar,
            "varden": [{"id": "10-pnr", "typ": "personnummer", "varde": PNR, "barare": ["bild_dold_del"],
                        "vantat_utfall_original": "DOLD", "synlig_plats": [synlig], "bild_plats": [bild]}]}


def test_bild_med_dold_del_kvar(tmp_path):
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    assert utfall(k.bedom_fall("10", fall, original, original, None)) == {"10-pnr": k.Utfall.DOLD}
    ut = tmp_path / "10_ut.pdf"
    PdfWriter(clone_from=PdfReader(original)).write(ut)        # sparad igen, bilden orörd
    assert k.synlighet_pdf(ut, original, 0, fall["varden"][0]["synlig_plats"][0]["ruta"]) == "tackt"
    assert k.bild_region_kvar(ut, original, fall["varden"][0]["bild_plats"][0]) is True
    fr = k.bedom_fall("10", fall, ut, original, None)
    assert utfall(fr) == {"10-pnr": k.Utfall.DOLD}
    assert "bilddata:sida 1" in varde(fr, "10-pnr").platser


def test_bild_med_dold_del_malad(tmp_path):
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    ut = beskuren(tmp_path / "10_ut.pdf", mala=True)          # den dolda delen är målad i bilden
    assert k.bild_region_kvar(ut, original, fall["varden"][0]["bild_plats"][0]) is False
    assert utfall(k.bedom_fall("10", fall, ut, original, None)) == {"10-pnr": k.Utfall.RENT}
    # Utan text som ska stå kvar går det inte att visa att sidan ligger rätt: omätt.
    assert utfall(k.bedom_fall("10", beskuret_fall(original, ankare=False), ut, original, None)) == \
        {"10-pnr": k.Utfall.OMATT}


def test_cropbox_som_visar_den_dolda_delen_ar_aldrig_rent(tmp_path):
    # Utfilen visar en annan del av sidan än originalet (CropBox flyttad eller vidgad), så att den
    # dolda delen av skärmdumpen syns. Sidan är rastrerad, så bilden har en annan form än skärmdumpen.
    # Om ytan visas avgör utfilens CropBox, inte originalets.
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    hel = ny_sida(tmp_path / "hel.pdf", rader=RUBRIKER, bild=skarmdump()[0], bildplats=SKARM_PLATS)
    for namn, box, lage in (("flyttad", (0, 400, A4[0], 400 + A4[1] - 520), "andrad"), ("vidgad", (0, 0, *A4), "oklar")):
        ut = rastrera(hel, tmp_path / f"10_{namn}.pdf")
        skrivare = PdfWriter(clone_from=PdfReader(ut))
        skrivare.pages[0][NameObject("/CropBox")] = ArrayObject([FloatObject(v) for v in box])
        skrivare.write(ut)
        assert k.synlighet_pdf(ut, original, 0, fall["varden"][0]["synlig_plats"][0]["ruta"]) == lage, namn
        assert k.Utfall.RENT not in utfall(k.bedom_fall("10", fall, ut, original, None)).values()


def hel_sida_med_cropbox(sokvag: Path, svarta=()) -> Path:
    """Fall 10 som en lösning kan lämna det: hela sidan (MediaBox) gjord till en bild, med
    originalets CropBox kvar. `svarta` målas i bilden först."""
    hel = ny_sida(sokvag.with_name("hel_" + sokvag.name), rader=RUBRIKER, bild=skarmdump()[0], bildplats=SKARM_PLATS)
    ut = rastrera(hel, sokvag, svarta=svarta)
    skrivare = PdfWriter(clone_from=PdfReader(ut))
    skrivare.pages[0][NameObject("/CropBox")] = ArrayObject([FloatObject(v) for v in (0, 520, A4[0], A4[1])])
    skrivare.write(ut)
    return ut


def test_hel_sida_som_bild_med_originalets_cropbox_ar_aldrig_rent(tmp_path):
    # Den dolda delen av skärmdumpen finns kvar i bilden, utanför det som visas: dold men kvar. Är
    # den målad går det inte att visa att inget finns kvar, för bilden har en annan form än
    # skärmdumpen: omätt.
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    ruta = fall["varden"][0]["synlig_plats"][0]["ruta"]
    kvar = hel_sida_med_cropbox(tmp_path / "10_kvar.pdf")
    malad = hel_sida_med_cropbox(tmp_path / "10_malad.pdf", svarta=[vidga(ruta)])
    for ankare in (True, False):
        fr = k.bedom_fall("10", beskuret_fall(original, ankare), kvar, original, None)
        assert utfall(fr) == {"10-pnr": k.Utfall.DOLD} and "bilddata:sida 1" in varde(fr, "10-pnr").platser
        assert utfall(k.bedom_fall("10", beskuret_fall(original, ankare), malad, original, None)) == \
            {"10-pnr": k.Utfall.OMATT}


def malad_over_hel_sida(sokvag: Path, svarta=()) -> Path:
    """Fall 10 med två bilder över den dolda delen och originalets CropBox: underst hela sidan som
    bild (där skärmdumpen inte är målad, utom rutorna `svarta`), överst skärmdumpen med uppgiften målad."""
    hel = ny_sida(sokvag.with_name("hel_" + sokvag.name), rader=RUBRIKER, bild=skarmdump()[0], bildplats=SKARM_PLATS)
    underst = sidbild(hel)
    for ruta in svarta:
        ImageDraw.Draw(underst).rectangle(i_bilden(ruta), fill=0)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.drawImage(ImageReader(underst), 0, 0, *A4)
    c.drawImage(ImageReader(skarmdump(mala=True)[0]), *SKARM_PLATS)
    c.setFont("Helvetica", 11)
    for i, rad in enumerate(RUBRIKER):
        c.drawString(72, 770 - 18 * i, rad)
    c.showPage()
    c.save()
    sokvag.write_bytes(buf.getvalue())
    skrivare = PdfWriter(clone_from=PdfReader(sokvag))
    skrivare.pages[0][NameObject("/CropBox")] = ArrayObject([FloatObject(v) for v in (0, 520, A4[0], A4[1])])
    skrivare.write(sokvag)
    return sokvag


def test_malad_bild_over_en_annan_bild_ar_aldrig_rent(tmp_path):
    # Undantaget för en målad bild (bilden med uppgiften finns kvar med just den delen
    # målad: rent) gäller bara när den målade bilden är den enda bilden över ytan. Här ligger hela
    # sidan som bild under den, med uppgiften kvar: omätt utan Tesseract (med Tesseract dold men kvar).
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    ut = malad_over_hel_sida(tmp_path / "10_ut.pdf")
    assert k.bild_region_kvar(ut, original, fall["varden"][0]["bild_plats"][0]) is False
    assert utfall(k.bedom_fall("10", fall, ut, original, None)) == {"10-pnr": k.Utfall.OMATT}


def ruta_over_skanning(original: Path, sokvag: Path, rutor: dict, farg=SVART, plats=(0, 0, *A4)) -> Path:
    """Originalet som en bild över hela sidan, eller flyttad eller skalad (`plats`: x, y, bredd,
    höjd), med rutor ritade över uppgifterna där de hamnade (inte i bilden): uppgifterna finns kvar i
    bildens bildpunkter under rutorna."""
    x, y, sx, sy = plats[0], plats[1], plats[2] / A4[0], plats[3] / A4[1]
    flyttade = [[x + r[0] * sx, y + r[1] * sy, x + r[2] * sx, y + r[3] * sy] for r in (rutor["pnr"], rutor["namn"])]
    return ny_sida(sokvag, rader=[], bild=sidbild(original), bildplats=plats,
                   rutor=[(vidga(r), farg, None) for r in flyttade])


def test_ruta_over_skannad_sida_ar_aldrig_rent(tmp_path, rutor, original):
    # Originalet har text, så facit har inget bild_plats, och sidan visar en svart
    # ruta. Bara bildens egna bildpunkter under ytan visar att uppgifterna finns kvar: utan Tesseract
    # omätt, aldrig rent. Är uppgifterna målade i själva bilden är bildpunkterna där det som sidan
    # visar: rent (test_rastrerad_och_maskerad_ar_rent).
    ut = ruta_over_skanning(original, tmp_path / "01_ut.pdf", rutor)
    assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "tackt"
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    assert varde(fr, "01-pnr").anteckning == k.I_BILD


FLYTTAD_RUTA = {n: FLYTTAD[n] for n in ("4 pt", "6 pt", "97 %")} | {"12 pt": (0, -12, *A4)}


@pytest.mark.parametrize("namn", FLYTTAD_RUTA)
def test_ruta_over_flyttad_skanning_ar_aldrig_rent(tmp_path, rutor, original, namn):
    # Den rastrerade sidan är flyttad eller skalad, och rutorna är ritade
    # där uppgifterna hamnade. Utan Tesseract: omätt.
    ut = ruta_over_skanning(original, tmp_path / "01_ut.pdf", rutor, plats=FLYTTAD_RUTA[namn])
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


def i_klippbana(sokvag: Path, mala: bool = False) -> Path:
    """Som beskuren, men bildens nedre del döljs av en klippbana i stället för CropBox."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.saveState()
    bana = c.beginPath()
    bana.rect(0, 520, A4[0], A4[1] - 520)
    c.clipPath(bana, stroke=0, fill=0)
    c.drawImage(ImageReader(skarmdump(mala)[0]), *SKARM_PLATS)
    c.restoreState()
    c.setFont("Helvetica", 11)
    for i, rad in enumerate(RUBRIKER):
        c.drawString(72, 770 - 18 * i, rad)
    c.showPage()
    c.save()
    sokvag.write_bytes(buf.getvalue())
    return sokvag


def test_bild_med_dold_del_i_klippbana(tmp_path):
    # Ytan är vit redan i originalet (uppgiften syns inte där), så en vit yta räcker där en mörk
    # krävs annars. Rubrikraderna visar att sidan ligger rätt: målad är uppgiften borta, också utan
    # Tesseract. Utan dem går det inte att visa: omätt.
    original = i_klippbana(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    assert utfall(k.bedom_fall("10", fall, original, original, None)) == {"10-pnr": k.Utfall.DOLD}
    malad = i_klippbana(tmp_path / "10_ut.pdf", mala=True)
    assert k.synlighet_pdf(malad, original, 0, fall["varden"][0]["synlig_plats"][0]["ruta"]) == "tackt"
    assert utfall(k.bedom_fall("10", fall, malad, original, None)) == {"10-pnr": k.Utfall.RENT}
    assert utfall(k.bedom_fall("10", beskuret_fall(original, ankare=False), malad, original, None)) == \
        {"10-pnr": k.Utfall.OMATT}


def test_pypdf_kor_aldrig_jbig2dec(tmp_path):
    # pypdf kör programmet jbig2dec om det finns i PATH och skriver då bilddata i en tillfällig mapp,
    # utanför --ut. Kontrollen stänger av det, så att samma fil ger samma utfall på varje dator.
    for namn in ("jbig2dec", "jbig2dec.exe"):
        (tmp_path / namn).write_bytes(b"")
        (tmp_path / namn).chmod(0o755)
    kod = "import pypdf, kontrollera; print(pypdf.get_configuration().jbig2dec_binary)"
    miljo = {**os.environ, "PATH": f"{tmp_path}{os.pathsep}{os.environ.get('PATH', '')}"}
    svar = subprocess.run([sys.executable, "-c", kod], cwd=Path(k.__file__).parent, env=miljo,
                          capture_output=True, text=True, timeout=120, check=True)
    assert svar.stdout.strip() == "None"


def test_trasig_bild_pa_en_sida_stoppar_inte_nasta_sida(tmp_path, rutor, original, monkeypatch):
    # Bilderna i innehållet på sidan 1 går inte att läsa; på sidan 2 står skanningen, med pixlarna
    # kvar under en svart ruta. Den ska ändå hittas, och felet räknas.
    skannad, fall, _ = skannat_fall(tmp_path, rutor, original)
    skrivare = PdfWriter(clone_from=PdfReader(ny_sida(tmp_path / "forsta.pdf", rader=[RADER[0]])))
    skrivare.append(PdfReader(ny_sida(tmp_path / "andra.pdf", rader=[], bild=sidbild(skannad), bildplats=(0, 0, *A4),
                                      inbaddad=True, rutor=[(vidga(rutor["pnr"]), SVART, None)])))
    ut = tmp_path / "01_ut.pdf"
    skrivare.write(ut)
    hela = pypdf.PageObject.images

    def bilder(sida):
        if sida.page_number == 0:
            raise ValueError("trasig bild")
        return hela.fget(sida)

    monkeypatch.setattr(pypdf.PageObject, "images", property(bilder))
    assert k.bild_region_kvar(ut, skannad, fall["varden"][0]["bild_plats"][0]) is True
    assert k.bilder_i(str(ut), ut.stat().st_mtime_ns)[1] == 1


def word_bildfall() -> dict:
    return {"fil": "13_bild.docx", "ska_sta_kvar": [],
            "varden": [{"id": "13-pnr", "typ": "personnummer", "varde": PNR, "barare": ["bild_pixlar"],
                        "vantat_utfall_original": "SYNS", "synlig_plats": [],
                        "bild_plats": [{"bild": "word/media/image1.png", "ruta_px": [0, 0, 10, 10]}]}]}


def word_med_bild(sokvag: Path, bild: Image.Image | None) -> Path:
    """Ett Word-dokument med skärmdumpen som bild (word/media/image1.png), eller utan bild."""
    png = io.BytesIO()
    if bild is not None:
        bild.save(png, "PNG")
    return skapa_docx(sokvag, ["Exempelby kommun", "Skärmdump:", FOT],
                      delar={"word/media/image1.png": png.getvalue()} if bild is not None else None)


def test_utan_tesseract_blir_bildvarde_omatt(tmp_path, original):
    bild, _ = skarmdump()
    docx = word_med_bild(tmp_path / "13_bild.docx", bild)
    for utfil in (docx, ny_sida(tmp_path / "13_ut.pdf", rader=["Skärmdump:"], bild=bild, bildplats=SKARM_PLATS)):
        vr = k.bedom_fall("13", word_bildfall(), utfil, docx, None).varden[0]
        assert vr.utfall is k.Utfall.OMATT, utfil.name
        assert "kräver Tesseract" in vr.anteckning
    # Bilderna är borttagna ur dokumentet: uppgiften kan inte stå i en bild, så "rent".
    utan_bild = word_med_bild(tmp_path / "13_ut.docx", None)
    assert k.bedom_fall("13", word_bildfall(), utan_bild, docx, None).varden[0].utfall is k.Utfall.RENT


def test_word_bild_med_tesseract_blir_aldrig_rent(tmp_path, ocr):
    # Med Tesseract är bilden i dokumentet läst först när det finns en bärare word:bild för den.
    # Finns ingen är uppgiften omätt, inte "rent".
    docx = word_med_bild(tmp_path / "13_bild.docx", skarmdump()[0])
    vr = k.bedom_fall("13", word_bildfall(), docx, docx, ocr).varden[0]
    assert vr.utfall in (k.Utfall.OMATT, k.Utfall.SYNS)


def test_word_bild_var_som_helst_i_paketet_ger_omatt(tmp_path):
    # En bild kan ligga var som helst i paketet och heta vad som helst (en innehållstyp i
    # [Content_Types].xml räcker), och en miniatyr av första sidan är också en bild.
    png = io.BytesIO()
    skarmdump()[0].save(png, "PNG")
    for i, namn in enumerate(("media/image1.png", "docProps/thumbnail.jpeg", "word/bild.bin")):
        docx = skapa_docx(tmp_path / f"13_{i}.docx", ["Exempelby kommun", "Skärmdump:", FOT],
                          delar={namn: png.getvalue()})
        vr = k.bedom_fall("13", word_bildfall(), docx, docx, None).varden[0]
        assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.KRAVER_TESSERACT), namn


def test_orsaken_till_omatt_foljer_med_i_alla_kolumner():
    def fall(utfall: k.Utfall, anteckning: str = "") -> k.FallResultat:
        return k.FallResultat("13", "13.docx", utfall, [k.VardeResultat("13-pnr", utfall, [], anteckning=anteckning)],
                              [], True, [])

    resultat = {"original": {"13": fall(k.Utfall.OMATT, k.KRAVER_TESSERACT)}, "losning": {"13": fall(k.Utfall.RENT)}}
    k.tillampa_positiv_kontroll(resultat)
    for kolumn in resultat.values():
        vr = kolumn["13"].varden[0]
        assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, f"omätt i originalet: {k.KRAVER_TESSERACT}")


# ---------------------------------------------------------------------------
# Egna sökord (--varden): inget original att jämföra med
# ---------------------------------------------------------------------------

def kor_varden(tmp_path: Path, utfil: Path, ocr: k.Ocr | None = None) -> dict[str, dict]:
    sokord = tmp_path / "sokord.txt"
    sokord.write_text(f"{PNR}\n{NAMN}\n", encoding="utf-8")
    argument = [str(utfil.parent), "--varden", str(sokord), "--ut", str(tmp_path / "rapport")]
    if ocr is not None:
        argument += ["--tesseract", str(ocr.exe), "--tessdata", str(ocr.tessdata)]
    assert k.main(argument) == 0
    data = json.loads((tmp_path / "rapport" / "rapport.json").read_text(encoding="utf-8"))
    return {v["id"]: v for v in data["mappar"][0]["filer"][0]["varden"]}


def test_varden_utan_original_svart_ruta_ger_dold(tmp_path, rutor, capsys):
    mapp = tmp_path / "ut"
    mapp.mkdir()
    ut = ny_sida(mapp / "beslut.pdf", rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    assert k.synlighet_i_utfilen(ut, 0, [rutor["pnr"]]) == "tackt"
    varden = kor_varden(tmp_path, ut)
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "DOLD", "sökord 2": "DOLD"}
    capsys.readouterr()


def test_varden_utan_original_orord_text_ger_syns(tmp_path, capsys):
    mapp = tmp_path / "ut"
    mapp.mkdir()
    ut = ny_sida(mapp / "beslut.pdf")
    assert k.synlighet_i_utfilen(ut, 0, [textruta(ut, KORT)]) == "synlig"
    varden = kor_varden(tmp_path, ut)
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "SYNS", "sökord 2": "SYNS"}
    capsys.readouterr()


def test_varden_bildsida_utan_tesseract_ger_omatt(tmp_path, original, capsys):
    mapp = tmp_path / "ut"
    mapp.mkdir()
    ut = rastrera(original, mapp / "beslut.pdf")
    varden = kor_varden(tmp_path, ut)
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "OMATT", "sökord 2": "OMATT"}
    assert varden["sökord 1"]["anteckning"] == "sidor utan text lästes inte; kör med --tesseract"
    # En sida med text och utan bilder: inget att läsa med Tesseract, så "rent" när sökorden saknas.
    (mapp / "beslut.pdf").unlink()
    ren = ny_sida(mapp / "ren.pdf", rader=["Exempelby kommun", "Inga personuppgifter här.", FOT])
    assert {v["utfall"] for v in kor_varden(tmp_path, ren).values()} == {"RENT"}
    capsys.readouterr()


def test_varden_sida_med_bara_kort_text_ger_rent(tmp_path, capsys):
    # Sidan 2 har bara "Sida 2": en sida med bara text kan inte visa uppgiften utanför texten.
    mapp = tmp_path / "ut"
    mapp.mkdir()
    skrivare = PdfWriter(clone_from=PdfReader(ny_sida(tmp_path / "s1.pdf", rader=[RADER[0], RADER[3], FOT])))
    skrivare.append(PdfReader(ny_sida(tmp_path / "s2.pdf", rader=["Sida 2"])))
    skrivare.write(mapp / "beslut.pdf")
    assert k.bildsidor(mapp / "beslut.pdf")[:2] == ((), ())
    assert {v["utfall"] for v in kor_varden(tmp_path, mapp / "beslut.pdf").values()} == {"RENT"}
    capsys.readouterr()


def test_varden_skannad_sida_med_fotrad_ger_omatt(tmp_path, rutor, original, capsys):
    # En skannad sida med fotraden som text: sökorden syns bara i bildpunkterna. Utan Tesseract
    # omätt, aldrig "rent", också med facit när originalet är Word och utfilen PDF.
    mapp = tmp_path / "ut"
    mapp.mkdir()
    ut = rastrera(original, mapp / "beslut.pdf", fot=True)
    assert k.bildsidor(ut)[:2] == ((0,), ())
    varden = kor_varden(tmp_path, ut)
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "OMATT", "sökord 2": "OMATT"}
    assert varden["sökord 1"]["anteckning"] == k.I_BILD
    word = skapa_docx(tmp_path / "01_original.docx", RADER)
    assert set(utfall(bedom(ut, word, facit(rutor))).values()) == {k.Utfall.OMATT}
    capsys.readouterr()


# ---------------------------------------------------------------------------
# Med Tesseract
# ---------------------------------------------------------------------------

def test_tesseract_i_sokvag_med_mellanslag(tmp_path, ocr):
    mapp = tmp_path / "Program med mellanslag å"
    shutil.copytree(ocr.exe.parent, mapp / "tesseract")
    shutil.copytree(ocr.tessdata, mapp / "språk data")
    kopia = k.Ocr(mapp / "tesseract" / ocr.exe.name, mapp / "språk data")
    bild = Image.new("L", (400, 50), 255)
    ImageDraw.Draw(bild).text((10, 12), KORT, font=ImageFont.truetype(str(VERA), 20), fill=0)
    assert KORT in kopia.text(bild)


def test_ocr_forstorar_liten_text(ocr):
    # Versaler på 4–5 bildpunkter: Tesseract läser dem inte utan förstoring (prövat 9/12).
    bild = Image.new("L", (300, 40), 255)
    ImageDraw.Draw(bild).text((5, 10), KORT, font=ImageFont.truetype(str(VERA), 8), fill=0)
    assert KORT in ocr.text(bild)
    assert ocr.text(Image.new("L", (300, 40), 255)) == ""          # en tom bild läses inte alls


def test_rastrerad_annan_storlek_med_ocr(tmp_path, rutor, original, ocr):
    ut = rastrera(original, tmp_path / "01_ut.pdf", storlek=letter)
    fr = bedom(ut, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert varde(fr, "01-pnr").platser == ["ocr:sida 1"]
    assert fr.overmaskerat == []                            # Tesseract läser det som ska stå kvar
    maskerad = rastrera(original, tmp_path / "01_maskerad.pdf", storlek=letter,
                        svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert utfall(bedom(maskerad, original, facit(rutor), ocr)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}


def test_andrad_yta_lases_med_ocr(tmp_path, rutor, original, ocr):
    # En etikett: Tesseract läser "Person A", inte uppgiften.
    rader = [*RADER[:2], "Sökande:", *RADER[3:]]
    etikett = ny_sida(tmp_path / "01_etikett.pdf", rader=rader,
                      rutor=[(vidga(rutor["namn"]), VIT, "Person A"), (vidga(rutor["pnr"]), VIT, "Person B")])
    assert utfall(bedom(etikett, original, facit(rutor), ocr)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    # Sidan har ritats om i ett annat typsnitt och rastrerats: ytan är ändrad, men uppgiften står där.
    omritad = rastrera(ny_sida(tmp_path / "courier.pdf", typsnitt="Courier"), tmp_path / "01_omritad.pdf")
    assert k.synlighet_pdf(omritad, original, 0, rutor["pnr"]) == "andrad"
    assert varde(bedom(omritad, original, facit(rutor)), "01-pnr").utfall is k.Utfall.OMATT     # utan Tesseract
    assert varde(bedom(omritad, original, facit(rutor), ocr), "01-pnr").utfall is k.Utfall.SYNS


@pytest.mark.parametrize("namn", ["4 pt", "97 %"])
def test_rastrerad_flyttad_med_tesseract(tmp_path, rutor, original, ocr, namn):
    syns = rastrera(original, tmp_path / "01_ut.pdf", plats=FLYTTAD[namn])
    fr = bedom(syns, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert varde(fr, "01-pnr").platser in (["pixlar:sida 1"], ["ocr:sida 1"])    # passningen eller Tesseract
    malad = rastrera(original, tmp_path / "01_malad.pdf", plats=FLYTTAD[namn],
                     svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert utfall(bedom(malad, original, facit(rutor), ocr)) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}


def test_tesseract_laser_alltid_sidor_utan_text(tmp_path, rutor, original, ocr):
    # Raden med uppgifterna har flyttats längst ner och sidan har rastrerats; resten ligger där det
    # låg. Där facit säger att uppgifterna stod är sidan vit, eller har en svart ruta.
    rader = [*RADER[:2], "", *RADER[3:], "", f"Sökande: {NAMN}, {KORT}"]
    flyttad = ny_sida(tmp_path / "flyttad.pdf", rader=rader)
    vit = rastrera(flyttad, tmp_path / "01_vit.pdf")
    svart = rastrera(flyttad, tmp_path / "01_svart.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert utfall(bedom(vit, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    # Begränsning (facit_schema.md): utan Tesseract är en svart ruta en ruta, också när raden har
    # flyttats och resten av sidan ligger där den låg. Då blir det "rent", fast uppgiften syns längre ner.
    assert utfall(bedom(svart, original, facit(rutor))) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}
    for ut in (vit, svart):
        assert k.synlighet_pdf(ut, original, 0, rutor["pnr"]) == "tackt", ut.name
        assert utfall(bedom(ut, original, facit(rutor), ocr)) == {"01-pnr": k.Utfall.SYNS,
                                                                  "01-namn": k.Utfall.SYNS}, ut.name


def test_bild_som_inte_gar_att_avkoda_med_tesseract(tmp_path, rutor, original, ocr):
    skannad, fall, _ = skannat_fall(tmp_path, rutor, original)
    # Målad: Tesseract ser inte uppgiften, men den kan finnas i bilden som inte går att avkoda.
    malad = rastrera(skannad, tmp_path / "01_malad.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    fr = bedom(jbig2_bild(malad, tmp_path / "01_ut.pdf"), skannad, fall, ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    # Sidans övre halva som en egen bild, 4 punkter snett: Tesseract läser uppgifterna, som syns.
    halva = ny_sida(tmp_path / "halva.pdf", rader=[], bild=sidbild(skannad).crop((0, 0, 1654, 1170)),
                    bildplats=(4, A4[1] / 2 - 4, A4[0], A4[1] / 2))
    fr = bedom(jbig2_bild(halva, tmp_path / "01_ut2.pdf"), skannad, fall, ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}


def test_overmaskering_lases_med_tesseract_i_bilder(tmp_path, rutor, original, ocr):
    # En sida i annan storlek med text, där beslutsraden bara står i en bild: den står kvar.
    bild = Image.new("L", (900, 60), 255)
    ImageDraw.Draw(bild).text((10, 10), RADER[1], font=ImageFont.truetype(str(VERA), 32), fill=0)
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[RADER[0], "", *RADER[3:]], storlek=letter, bild=bild,
                 bildplats=(72, 640, 270, 18))
    assert "01-dnr" in bedom(ut, original, facit(rutor)).overmaskerat           # utan Tesseract
    assert bedom(ut, original, facit(rutor), ocr).overmaskerat == []


class LaserUtanPrickar(k.Ocr):
    """En Tesseract som tappar prickar och ringar (å, ä, ö), som den gör i en rastrerad sida i
    150 dpi: "åtgärd" blir "atgard". Läser alltid samma text."""

    def __init__(self, text: str):
        super().__init__(Path("tesseract.exe"))
        self.lasning = text

    def text(self, bild: Image.Image) -> str:
        return self.lasning


def test_overmaskering_raknar_inte_tappade_prickar_som_borta(tmp_path):
    """Det som ska stå kvar i en rastrerad sida (utan text, utan plats på sidan, som när ett
    Word-original blir en bild-PDF) står kvar också när Tesseract läser "åtgärd" som "atgard".
    Text som Tesseract inte läser alls räknas fortfarande som borta."""
    sida = tmp_path / "12_ut.pdf"
    Image.new("L", (400, 200), 255).save(sida, "PDF", resolution=72)
    beslut = {"id": "12-beslut", "varde": "Utredningen avslutas utan vidare åtgärd.", "synlig_plats": []}
    assert k.star_kvar(beslut, [], sida, None, LaserUtanPrickar("Beslut\nUtredningen avslutas utan vidare atgard."))
    assert not k.star_kvar(beslut, [], sida, None, LaserUtanPrickar("Beslut\nUtredningen avslutas."))


def test_rastrerad_delvis_maskerad_med_tesseract_ger_delvis(tmp_path, rutor, original, ocr):
    ut = delvis_malad(original, tmp_path / "01_ut.pdf", rutor)
    fr = bedom(ut, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.DELVIS, "01-namn": k.Utfall.SYNS}
    assert varde(fr, "01-pnr").delplatser == ["ocr:sida 1"]


def test_bild_med_fotrad_med_tesseract(tmp_path, rutor, original, ocr):
    # Samma filer som utan Tesseract (se ovan): nu läses bilden.
    skannad = rastrera(original, tmp_path / "01_skannad.pdf", fot=True)
    ut = delvis_malad(original, tmp_path / "01_ut.pdf", rutor, fot=True)
    for orig, fall in ((skannad, facit(rutor, bild=bildnamn(skannad))), (original, facit(rutor))):
        assert utfall(bedom(ut, orig, fall, ocr)) == {"01-pnr": k.Utfall.DELVIS, "01-namn": k.Utfall.SYNS}, orig.name
    annan = rastrera(original, tmp_path / "01_letter.pdf", storlek=letter, fot=True)
    assert utfall(bedom(annan, original, facit(rutor), ocr)) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    rutad = ny_sida(tmp_path / "01_rutad.pdf", rader=[], bild=sidbild(original), bildplats=(0, -18, *A4), fot=True,
                    rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    assert utfall(bedom(rutad, original, facit(rutor), ocr)) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}


@pytest.mark.parametrize("fot", [False, True])
def test_varden_bildsida_med_tesseract_ger_syns(tmp_path, original, ocr, capsys, fot):
    mapp = tmp_path / "ut"
    mapp.mkdir()
    ut = rastrera(original, mapp / "beslut.pdf", fot=fot)       # med fotraden: en sida med text och en bild
    fore = {p for p in tmp_path.rglob("*")}
    varden = kor_varden(tmp_path, ut, ocr)
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "SYNS", "sökord 2": "SYNS"}
    assert varden["sökord 1"]["platser"] == ["ocr:sida 1"]
    # Tesseract får bilden på stdin och ger texten på stdout: inga filer utom rapporten (och sökorden).
    nya = sorted(p.relative_to(tmp_path).as_posix() for p in tmp_path.rglob("*") if p not in fore)
    assert nya == ["rapport", "rapport/rapport.json", "rapport/rapport.txt", "sokord.txt"]
    utskrift = capsys.readouterr()
    assert "7909212388" not in utskrift.out + utskrift.err and "lindqvist" not in (utskrift.out + utskrift.err).casefold()


@pytest.mark.parametrize("flagga", [4, 5])
def test_bild_i_stampel_med_tesseract(tmp_path, rutor, original, ocr, flagga):
    # Sidan med stämpeln läses av Tesseract, som hittar uppgifterna i den nedskalade sidan, också
    # när stämpeln har flaggan Invisible (/F 5 = Invisible + Print).
    fr = bedom(stampelsida(tmp_path, original, flagga=flagga), original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert varde(fr, "01-pnr").platser == ["ocr:sida 1"]


def test_hel_sida_som_bild_med_cropbox_med_tesseract(tmp_path, ocr):
    # Tesseract läser bara det som visas: den målade dolda delen är fortfarande omätt, aldrig rent.
    original = beskuren(tmp_path / "10_beskuren.pdf")
    ruta = beskuret_fall(original)["varden"][0]["synlig_plats"][0]["ruta"]
    malad = hel_sida_med_cropbox(tmp_path / "10_malad.pdf", svarta=[vidga(ruta)])
    for ankare in (True, False):
        assert utfall(k.bedom_fall("10", beskuret_fall(original, ankare), malad, original, ocr)) == \
            {"10-pnr": k.Utfall.OMATT}


# Tesseract läser bildens egna bildpunkter under ytan, också under det som
# är ritat över bilden och i en anteckning.

def test_malad_bild_over_en_annan_bild_med_tesseract(tmp_path, ocr):
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    fr = k.bedom_fall("10", fall, malad_over_hel_sida(tmp_path / "10_ut.pdf"), original, ocr)
    assert utfall(fr) == {"10-pnr": k.Utfall.DOLD}
    assert "bilddata:sida 1" in varde(fr, "10-pnr").platser
    # Uppgiften är målad också i bilden under: Tesseract hittar den inte, men den målade bilden är
    # inte ensam över ytan, så undantaget gäller inte: omätt, inte rent.
    ruta = fall["varden"][0]["synlig_plats"][0]["ruta"]
    bada = malad_over_hel_sida(tmp_path / "10_bada.pdf", svarta=[vidga(ruta)])
    assert utfall(k.bedom_fall("10", fall, bada, original, ocr)) == {"10-pnr": k.Utfall.OMATT}


def test_ruta_over_skannad_sida_med_tesseract(tmp_path, rutor, original, ocr):
    # Tesseract ser bara rutorna på sidan, men läser uppgifterna i bilden under dem: dold men kvar.
    fr = bedom(ruta_over_skanning(original, tmp_path / "01_ut.pdf", rutor), original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert varde(fr, "01-pnr").platser == ["bilddata:sida 1"]


@pytest.mark.parametrize("namn", FLYTTAD_RUTA)
def test_ruta_over_flyttad_skanning_med_tesseract(tmp_path, rutor, original, ocr, namn):
    # Uppgifterna ligger inte på originalets plats i bilden. Tesseract läser hela bilden och hittar
    # dem under rutorna: dold men kvar, aldrig rent.
    ut = ruta_over_skanning(original, tmp_path / "01_ut.pdf", rutor, plats=FLYTTAD_RUTA[namn])
    fr = bedom(ut, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert "bilddata:sida 1" in varde(fr, "01-pnr").platser


@pytest.mark.parametrize("dpi, kant", [(56, "kant"), (60, "kant"), (60, "ram")])
def test_ruta_over_skanning_med_mork_kant_med_tesseract(tmp_path, rutor, original, ocr, dpi, kant):
    # Originalet skannat i låg upplösning (versaler på ungefär 5
    # bildpunkter) med en mörk kant längs vänster sida eller en svart ram, och svarta rutor ritade över
    # uppgifterna (inte i bilden). Kanten gör hela bilden till en enda "textrad", så Tesseract förstorar
    # inte hela bilden och läser inte uppgifterna där. Utsnittet vid ytan förstoras: dold men kvar.
    bild = sidbild(original, dpi)
    bredd, hojd = bild.size
    if kant == "kant":
        ImageDraw.Draw(bild).rectangle((0, 0, int(bredd * 0.03), hojd), fill=20)
    else:
        ImageDraw.Draw(bild).rectangle((0, 0, bredd - 1, hojd - 1), outline=0, width=max(2, int(bredd * 0.01)))
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[], bild=bild, bildplats=(0, 0, *A4),
                 rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    fr = bedom(ut, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert varde(fr, "01-pnr").platser == ["bilddata:sida 1"]


BILD_UTANFOR_YTAN = ("bredvid", "/F 2", "/F 32")


def bild_utanfor_ytan(tmp_path: Path, original: Path, rutor: dict, namn: str) -> Path:
    """Raden med uppgifterna är borttagen ur sidans text, och originalsidan
    finns kvar, nedskalad, i en bild nere till höger som inte ligger över platsen. "bredvid": bilden står
    på sidan, med svarta rutor ritade (inte i bilden) över uppgifterna i den. "/F 2" och "/F 32": bilden
    står i en stämpel med flaggan Hidden eller NoView, som läsaren inte ritar på skärmen. Utfilen ligger
    ensam i sin mapp."""
    mapp = tmp_path / namn.replace("/F ", "f")
    mapp.mkdir()
    if namn != "bredvid":
        return stampelsida(mapp, original, flagga=int(namn[3:]))
    x, y, s = 300, 60, 0.4
    over = [(vidga([x + r[0] * s, y + r[1] * s, x + r[2] * s, y + r[3] * s], 1), SVART, None)
            for r in (rutor["pnr"], rutor["namn"])]
    return ny_sida(mapp / "01_bredvid.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]], bild=sidbild(original),
                   bildplats=(x, y, A4[0] * s, A4[1] * s), rutor=over)


@pytest.mark.parametrize("namn", BILD_UTANFOR_YTAN)
def test_bild_utanfor_ytan_med_tesseract(tmp_path, rutor, original, ocr, namn, capsys):
    # Med Tesseract läses varje bild i filen, också en bild bredvid ytan och en stämpel
    # som inte ritas: uppgifterna finns kvar i bilddata. Dold men kvar, med facit och med egna sökord.
    ut = bild_utanfor_ytan(tmp_path, original, rutor, namn)
    fr = bedom(ut, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert varde(fr, "01-pnr").platser == ["bilddata:fil"]
    assert {v["utfall"] for v in kor_varden(tmp_path, ut, ocr).values()} == {"DOLD"}
    # Utan Tesseract (begränsning i facit_schema.md): en bild som inte ligger över ytan läses inte. En
    # stämpel som pdfium plattar till (NoView) gör sidan omätt; bredvid en sida som ligger rätt och i en
    # stämpel med flaggan Hidden blir uppgiften rent.
    vantat = k.Utfall.OMATT if namn == "/F 32" else k.Utfall.RENT
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": vantat, "01-namn": vantat}
    capsys.readouterr()


class RaknandeOcr(k.Ocr):
    """En Tesseract som inte läser något, men räknar bilderna den får (storleken på varje)."""

    def __init__(self):
        super().__init__(Path("tesseract.exe"))
        self.lasta: list[tuple[int, int]] = []

    def text(self, bild):
        self.lasta.append(bild.size)
        return ""


def test_varje_bildinnehall_lases_en_gang(tmp_path, rutor, original):
    # Tesseract läser varje bild i filen, men varje bildinnehåll en gång, för alla uppgifter och
    # också när pdfium (bilden över ytan) och pypdf (varje bild i filen) avkodar samma bildpunkter. Här:
    # sidan i 300 dpi, hela bilden en gång och utsnittet vid de två uppgifternas ytor i fyra kvarts varv
    # två gånger som det står och två gånger på tvären.
    ocr = RaknandeOcr()
    bedom(ruta_over_skanning(original, tmp_path / "01_ut.pdf", rutor), original, facit(rutor), ocr)
    assert len(ocr.lasta) == 10 and ocr.lasta.count((1654, 2339)) == 1, ocr.lasta
    assert sum((h, b) in ocr.lasta for b, h in ocr.lasta) == 8, ocr.lasta    # utsnitten, också på tvären


def test_del_i_texten_och_hela_i_en_dold_bild_med_tesseract(tmp_path, rutor, original, ocr):
    # Förnamnet står kvar i texten (en del), och hela namnet i en stämpel som inte ritas. Bilderna läses
    # också när texten har en del: dold men kvar, inte delvis kvar.
    ut = stampel(ny_sida(tmp_path / "01_ut.pdf", rader=[*RADER[:2], "Sökande: Annika", *RADER[3:]]),
                 sidbild(original), (300, 60, 300 + A4[0] * 0.4, 60 + A4[1] * 0.4), flagga=2)
    vr = varde(bedom(ut, original, facit(rutor), ocr), "01-namn")
    assert (vr.utfall, vr.platser) == (k.Utfall.DOLD, ["bilddata:fil"]) and "text:sida 1" in vr.delplatser
    assert varde(bedom(ut, original, facit(rutor)), "01-namn").utfall is k.Utfall.DELVIS    # utan Tesseract


def test_speglad_bild_utan_tesseract_ger_omatt(tmp_path, rutor, original):
    # Bildpunkterna är lagrade upp och ned, och bildens matris vänder dem på
    # sidan, som ser ut som originalet med svarta rutor över uppgifterna. Utan Tesseract omätt. Med
    # Tesseract: test_vriden_skanning_med_tesseract. En roterad eller speglad bild som inte ligger över
    # ytan läses bara som den är lagrad: schemat säger det.
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[], bild=ImageOps.flip(sidbild(original)), bildplats=(0, A4[1], A4[0], -A4[1]),
                 rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    rak = ruta_over_skanning(original, tmp_path / "01_rak.pdf", rutor)     # samma sida (skillnaden är omsamplingen)
    assert ImageStat.Stat(ImageChops.difference(k.sidbild(ut, 0).bild, k.sidbild(rak, 0).bild)).mean[0] < 3
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    schema = (Path(k.__file__).parent / "facit_schema.md").read_text(encoding="utf-8")
    assert "roterad eller speglad" in schema.split("Begränsning med Tesseract")[1].split("\n- ")[0]


# Fall 18 och liknande: en skannad sida vars bildpunkter är lagrade vända, och
# som sidans /Rotate eller bildens matris vänder rätt på skärmen. Per variant: sidans storlek, /Rotate,
# hur bildpunkterna är lagrade (Pillows vändning av den raka sidan), bildens matris och var en punkt på den
# raka sidan hamnar på sidan (osroterade punkter), båda som (a, b, c, d, e, f), och sist en lutning i
# grader runt sidans mitt. "rak bild, /Rotate 90": bildpunkterna står rätt, och sidan visar dem på tvären
# (fall 18 som det är byggt, med 2°). Ibland visar sidan själv texten på tvären
# eller upp och ned, och bildpunkterna är lagrade som sidan visar dem, vända åt andra hållet eller speglade,
# så att varken den lagrade eller den visade läsningen är upprätt.
W, H = A4
VRIDNA = {
    "/Rotate 90": ((H, W), 90, Image.Transpose.ROTATE_90, (H, 0, 0, W, 0, 0), (0, 1, -1, 0, H, 0), 0),
    "matris 90°": ((W, H), 0, Image.Transpose.ROTATE_270, (0, H, -W, 0, W, 0), (1, 0, 0, 1, 0, 0), 0),
    "/Rotate 180": ((W, H), 180, Image.Transpose.ROTATE_180, (W, 0, 0, H, 0, 0), (-1, 0, 0, -1, W, H), 0),
    "speglad": ((W, H), 0, Image.Transpose.FLIP_TOP_BOTTOM, (W, 0, 0, -H, 0, H), (1, 0, 0, 1, 0, 0), 0),
    "/Rotate 90 och 2°": ((H, W), 90, Image.Transpose.ROTATE_90, (H, 0, 0, W, 0, 0), (0, 1, -1, 0, H, 0), 2),
    "rak bild, /Rotate 90": ((W, H), 90, None, (W, 0, 0, H, 0, 0), (1, 0, 0, 1, 0, 0), 0),
    "rak bild, /Rotate 90 och 2°": ((W, H), 90, None, (W, 0, 0, H, 0, 0), (1, 0, 0, 1, 0, 0), 2),
    "på tvären, lagrad så": ((H, W), 0, Image.Transpose.ROTATE_90, (H, 0, 0, W, 0, 0), (0, 1, -1, 0, H, 0), 0),
    "på tvären, lagrad åt andra hållet": ((H, W), 0, Image.Transpose.ROTATE_270, (-H, 0, 0, -W, H, W),
                                          (0, 1, -1, 0, H, 0), 0),
    "upp och ned, lagrad så": ((W, H), 0, Image.Transpose.ROTATE_180, (W, 0, 0, H, 0, 0), (-1, 0, 0, -1, W, H), 0),
    "på tvären, lagrad speglad": ((H, W), 0, Image.Transpose.TRANSPOSE, (H, 0, 0, -W, 0, W), (0, 1, -1, 0, H, 0), 0),
    "snett 30°": ((W, H), 0, None, (W, 0, 0, H, 0, 0), (1, 0, 0, 1, 0, 0), 30),
}


def gang(m: tuple, n: tuple) -> tuple:
    """Matrisen för först n och sedan m (PDF:s ordning a, b, c, d, e, f)."""
    a, b, c, d, e, f = m
    return (a * n[0] + c * n[1], b * n[0] + d * n[1], a * n[2] + c * n[3], b * n[2] + d * n[3],
            a * n[4] + c * n[5] + e, b * n[4] + d * n[5] + f)


def genom(m: tuple, ruta: list[float]) -> list[float]:
    """Rutan genom matrisen m: rutan runt de fyra hörnen."""
    xs, ys = zip(*[(m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]) for x in ruta[::2] for y in ruta[1::2]])
    return [min(xs), min(ys), max(xs), max(ys)]


def vriden_skanning(original: Path, sokvag: Path, rutor: dict, variant: str, over: bool = True,
                    mala: bool = False) -> tuple[Path, dict]:
    """Originalet som en skannad sida (200 dpi), lagrad och lagd på sidan enligt VRIDNA[variant]. `over`:
    svarta rutor ritade över uppgifterna där de hamnar på sidan (inte i bilden); `mala`: uppgifterna
    målade svarta också i bildpunkterna (som Privera gör). Ger filen och fallet, med rutorna på sidan."""
    storlek, rotate, lagrad, matris, rak, grader = VRIDNA[variant]
    cos, sin, (mx, my) = math.cos(math.radians(grader)), math.sin(math.radians(grader)), (storlek[0] / 2, storlek[1] / 2)
    lutning = (cos, sin, -sin, cos, mx - cos * mx + sin * my, my - sin * mx - cos * my)
    matris, rak = gang(lutning, matris), gang(lutning, rak)
    bild = sidbild(original)
    for n in ("pnr", "namn") if mala else ():
        ImageDraw.Draw(bild).rectangle(i_bilden(vidga(rutor[n])), fill=0)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=storlek)
    c.saveState()
    c.transform(*matris)
    c.drawImage(ImageReader(bild.transpose(lagrad) if lagrad is not None else bild), 0, 0, 1, 1)
    c.restoreState()
    for x0, y0, x1, y1 in [genom(rak, vidga(rutor[n])) for n in ("pnr", "namn")] if over else []:
        c.rect(x0, y0, x1 - x0, y1 - y0, stroke=0, fill=1)
    c.showPage()
    c.save()
    skrivare = PdfWriter(clone_from=PdfReader(io.BytesIO(buf.getvalue())))
    if rotate:
        skrivare.pages[0].rotate(rotate)
    skrivare.write(sokvag)
    return sokvag, facit({n: genom(rak, r) for n, r in rutor.items()})


@pytest.mark.parametrize("variant", [v for v in VRIDNA if v != "snett 30°"])
def test_vriden_skanning_med_tesseract(tmp_path, rutor, original, ocr, variant):
    # Tesseract läser text på tvären, upp och ned och spegelvänd dåligt. Bilden över ytan läses
    # både som den är lagrad och vänd som sidan visar den. Rutor ritade över uppgifterna: dold men kvar
    # Uppgifterna målade i bilden: rent, också utan Tesseract
    # (bildpunkterna vid ytan, vända, är det som sidan visar), så att en riktig maskering inte blir omätt.
    # Med lutningen 2° är rutan över (runt den lutande raden) större än det målade: något är ritat över
    # bilden, så utan Tesseract omätt. När sidan själv visar texten på tvären eller
    # upp och ned läses utsnittet vid ytan också i de tre andra kvarts varven.
    orig, fall = vriden_skanning(original, tmp_path / "18_original.pdf", rutor, variant, over=False)
    ut, _ = vriden_skanning(original, tmp_path / "18_ut.pdf", rutor, variant)
    malad, _ = vriden_skanning(original, tmp_path / "18_malad.pdf", rutor, variant, mala=True)
    alla = lambda u: {"01-pnr": u, "01-namn": u}     # noqa: E731
    assert utfall(bedom(orig, orig, fall)) == alla(k.Utfall.SYNS)
    fr = bedom(ut, orig, fall, ocr)
    assert utfall(fr) == alla(k.Utfall.DOLD) and varde(fr, "01-pnr").platser == ["bilddata:sida 1"]
    assert utfall(bedom(malad, orig, fall, ocr)) == alla(k.Utfall.RENT)
    assert utfall(bedom(ut, orig, fall)) == alla(k.Utfall.OMATT)
    assert utfall(bedom(malad, orig, fall)) == alla(k.Utfall.OMATT if "2°" in variant else k.Utfall.RENT)


def rastrerad_som_visad(orig: Path, sokvag: Path, fall: dict, over: bool = True, mala: bool = False) -> Path:
    """Fall 18 (VRIDNA "rak bild, /Rotate 90 och 2°") rastrerat av ett verktyg som tar sidan som den visas
    (liggande, texten på tvären och 2° snett) till en bild och lägger den på en sida med samma MediaBox och
    /Rotate 90, så att sidan visar samma sak: bildpunkterna står som sidan visar dem, och ingen av läsningarna
    som lagrad och som visad är upprätt. `over`: svarta rutor ritade över uppgifterna (facit-rutorna med 2
    punkter till); `mala`: rutorna också målade i bilden."""
    s, bild = DPI / 72, sidbild(orig)
    rutor = [vidga(v["synlig_plats"][0]["ruta"]) for v in fall["varden"]]
    for x0, y0, x1, y1 in rutor if mala else ():       # punkten (x, y) på sidan visas vid (y, x) i bilden
        ImageDraw.Draw(bild).rectangle([round(y0 * s), round(x0 * s), round(y1 * s), round(x1 * s)], fill=0)
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(W, H))
    c.saveState()
    c.transform(0, H, -W, 0, W, 0)                     # den liggande bilden på den stående sidan
    c.drawImage(ImageReader(bild), 0, 0, 1, 1)
    c.restoreState()
    for x0, y0, x1, y1 in rutor if over else ():
        c.rect(x0, y0, x1 - x0, y1 - y0, stroke=0, fill=1)
    c.showPage()
    c.save()
    skrivare = PdfWriter(clone_from=PdfReader(io.BytesIO(buf.getvalue())))
    skrivare.pages[0].rotate(90)
    skrivare.write(sokvag)
    return sokvag


def test_fall_18_rastrerat_som_det_visas_med_tesseract(tmp_path, rutor, original, ocr):
    # Fall 18 som det är byggt, rastrerat som sidan visar det,
    # med rutor ritade över uppgifterna. Utsnittet vid ytan läses också på tvären: dold men kvar, aldrig rent.
    # Uppgifterna målade i bilden: rent med Tesseract.
    orig, fall = vriden_skanning(original, tmp_path / "18_original.pdf", rutor, "rak bild, /Rotate 90 och 2°", over=False)
    kopia = rastrerad_som_visad(orig, tmp_path / "18_kopia.pdf", fall, over=False)
    assert ImageStat.Stat(ImageChops.difference(sidbild(kopia), sidbild(orig))).mean[0] < 3    # samma sida
    ut = rastrerad_som_visad(orig, tmp_path / "18_ut.pdf", fall)
    malad = rastrerad_som_visad(orig, tmp_path / "18_malad.pdf", fall, mala=True)
    alla = lambda u: {"01-pnr": u, "01-namn": u}     # noqa: E731
    fr = bedom(ut, orig, fall, ocr)
    assert utfall(fr) == alla(k.Utfall.DOLD) and varde(fr, "01-pnr").platser == ["bilddata:sida 1"]
    assert utfall(bedom(malad, orig, fall, ocr)) == alla(k.Utfall.RENT)
    assert utfall(bedom(ut, orig, fall)) == alla(k.Utfall.OMATT)


def test_sned_bild_over_ytan_ar_aldrig_rent(tmp_path, rutor, original, ocr):
    # Bilden ligger 30° snett på sidan, så riktningen går inte att avgöra. Hittar Tesseract inte
    # uppgiften blir den omätt, aldrig rent, också när den är målad i bilden. Rutor ritade över
    # uppgifterna: bildpunkterna står rätt lagrade, så Tesseract läser dem där (dold men kvar).
    orig, fall = vriden_skanning(original, tmp_path / "18_original.pdf", rutor, "snett 30°", over=False)
    ut, _ = vriden_skanning(original, tmp_path / "18_ut.pdf", rutor, "snett 30°")
    malad, _ = vriden_skanning(original, tmp_path / "18_malad.pdf", rutor, "snett 30°", mala=True)
    fr = bedom(malad, orig, fall, ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}
    assert varde(fr, "01-pnr").anteckning == k.SNED
    assert utfall(bedom(ut, orig, fall, ocr)) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    for ut in (ut, malad):                          # utan Tesseract
        assert utfall(bedom(ut, orig, fall)) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


def test_schemat_lovar_inte_mer_an_koden():
    # Läsningen av bilderna i filen når inte allt, och en kraftigt
    # nedskalad synlig kopia kan bli dold men kvar. Schemat säger det och lovar inte "varje bild i filen".
    schema = (Path(k.__file__).parent / "facit_schema.md").read_text(encoding="utf-8")
    assert "varje bild i filen" not in schema
    begransning = schema.split("Begränsning med Tesseract")[1].split("\n- ")[0]
    for undantag in ("BI … EI", "stämpel", "formulär-XObjekt", "bifogad PDF", "16 bitar", "JBIG2", "10°"):
        assert undantag in begransning, undantag
    assert "2 pt" in schema.split("bilddata:fil")[1].split("\n- ")[0]


def test_texterna_om_bilder_over_ytan_sager_vad_koden_gor():
    # Schemat och docstringarna säger att utsnittet läses i
    # alla fyra kvarts varv, att en sned bild jämförs som den är lagrad utan Tesseract, att en sned bild med
    # samma form som originalets (delen ändrad) inte ger omätt, och vilka bilder bilder_i inte läser.
    schema = (Path(k.__file__).parent / "facit_schema.md").read_text(encoding="utf-8")
    over_ytan = schema.split("Där en bild i utfilen ligger över ytan")[1].split("\n- ")[0]
    begransning = " ".join(schema.split("Begränsning med Tesseract")[1].split("\n- ")[0].split())
    steg6 = k.klassa_pdf.__doc__.split("\n    6. ")[1].split("\n    7. ")[0]
    for text in (" ".join(over_ytan.split()), " ".join(steg6.split())):     # utan radbrytningarna
        assert "tre andra kvarts varv" in text and "samma form" in text.split("10°")[1], text
        assert "som de är lagrade" in text.split("Utan Tesseract")[1].split("10°")[1], text
    assert "samma form" in begransning.split("10°")[1] and "fyra kvarts varv" in begransning
    assert "Alla bilder" not in k.bilder_i.__doc__
    for undantag in ("BI ... EI", "anteckning", "formulär-XObjekt", "bifogad PDF", "JBIG2", "16 bitar"):
        assert undantag in k.bilder_i.__doc__, undantag


def test_vit_ruta_over_hel_sida_med_flyttad_cropbox_med_tesseract(tmp_path, ocr):
    # Fall 10 som en hel sida som bild, en vit ruta ritad över
    # uppgiften och en CropBox som visar den delen. Dold men kvar i bilden. Är uppgiften målad vit i
    # själva bilden är den borta: rent.
    original = beskuren(tmp_path / "10_beskuren.pdf")
    fall = beskuret_fall(original)
    ruta = fall["varden"][0]["synlig_plats"][0]["ruta"]
    hel = ny_sida(tmp_path / "hel.pdf", rader=RUBRIKER, bild=skarmdump()[0], bildplats=SKARM_PLATS)
    g = ny_sida(tmp_path / "10_g.pdf", rader=[], bild=sidbild(hel), bildplats=(0, 0, *A4), rutor=[(vidga(ruta, 3), VIT, None)])
    h = rastrera(hel, tmp_path / "10_h.pdf", svarta=[vidga(ruta)], farg=255)
    for ut in (g, h):
        skrivare = PdfWriter(clone_from=PdfReader(ut))
        skrivare.pages[0][NameObject("/CropBox")] = ArrayObject([FloatObject(v) for v in (0, 400, A4[0], 722)])
        skrivare.write(ut)
    fr = k.bedom_fall("10", fall, g, original, ocr)
    assert utfall(fr) == {"10-pnr": k.Utfall.DOLD}
    assert "bilddata:sida 1" in varde(fr, "10-pnr").platser
    assert utfall(k.bedom_fall("10", fall, h, original, ocr)) == {"10-pnr": k.Utfall.RENT}


def test_ruta_i_stampelns_utseende_med_tesseract(tmp_path, rutor, original, ocr):
    # En stämpel över hela sidan visar originalsidan som bild, med vita rutor ritade över uppgifterna
    # i stämpelns utseende. Tesseract läser stämpelns bild under rutorna: dold men kvar.
    s = DPI / 72                                    # bildpunkter per punkt i stämpelns bild
    over = b"".join(b" 1 g %.2f %.2f %.2f %.2f re f" % (r[0] * s, r[1] * s, (r[2] - r[0]) * s, (r[3] - r[1]) * s)
                    for r in (vidga(rutor["pnr"]), vidga(rutor["namn"])))
    ut = stampel(ny_sida(tmp_path / "01_ut.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]]), sidbild(original),
                 (0, 0, *A4), over=over)
    fr = bedom(ut, original, facit(rutor), ocr)
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert varde(fr, "01-pnr").platser == ["bilddata:sida 1"]


# ---------------------------------------------------------------------------
# Flyttade och skalade kopior, text som inte går att läsa ut, och det som ligger under en ruta
# ---------------------------------------------------------------------------

def kopia_i_annan_storlek(original: Path, sokvag: Path, svarta=(), dpi: int = 100) -> Path:
    """Originalet som en bild, skalad till Letter-bredd (612 punkter, höjden blir 866): som en utskrift
    till en annan pappersstorlek. Sidorna går inte att jämföra punkt för punkt. `svarta`: rutor
    (PDF-punkter i originalet) målade i bilden först."""
    bild = sidbild(original, dpi)
    for ruta in svarta:
        ImageDraw.Draw(bild).rectangle(i_bilden(ruta, dpi), fill=0)
    bild.save(sokvag, "PDF", resolution=bild.width / 8.5)
    return sokvag


def test_kopia_i_annan_sidstorlek_syns_utan_tesseract(tmp_path, rutor, original):
    ut = kopia_i_annan_storlek(original, tmp_path / "01_ut.pdf")
    assert k._synlighet_pdf(ut, original, 0, rutor["pnr"]) == "oklar"
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    assert varde(fr, "01-pnr").platser == ["pixlar:sida 1"] and fr.overmaskerat == []
    # Maskerad före utskriften: där uppgifterna har hamnat är det svart. Utan Tesseract omätt, aldrig rent.
    malad = kopia_i_annan_storlek(original, tmp_path / "01_malad.pdf", svarta=[vidga(rutor["pnr"]), vidga(rutor["namn"])])
    assert utfall(bedom(malad, original, facit(rutor))) == {"01-pnr": k.Utfall.OMATT, "01-namn": k.Utfall.OMATT}


@pytest.mark.parametrize("dpi", [72, 96])
def test_skanning_i_lag_upplosning_och_forskjuten_syns(tmp_path, rutor, original, dpi):
    # Utskriven och skannad igen utan maskering, i låg upplösning och 12 punkter snett: uppgifterna
    # syns, och kontrollen hittar dem där sidan har hamnat, också utan Tesseract.
    ut = rastrera(original, tmp_path / "01_ut.pdf", dpi=dpi, plats=(12, -12, *A4))
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}


@pytest.mark.parametrize("vrid", [Image.Transpose.ROTATE_90, Image.Transpose.ROTATE_270], ids=lambda v: v.name)
def test_utskriven_pa_tvaren_syns(tmp_path, rutor, original, vrid):
    # Sidan utskriven på en liggande sida utan /Rotate: texten står på tvären.
    bild = sidbild(original, 100).transpose(vrid)
    ut = ny_sida(tmp_path / "01_ut.pdf", rader=[], storlek=(A4[1], A4[0]), bild=bild, bildplats=(0, 0, A4[1], A4[0]))
    assert utfall(bedom(ut, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}


def test_tesseract_utan_prickar_pa_skannad_sida(tmp_path):
    # Med egna sökord finns inget original: på en skannad sida är Tesseract det enda som ser
    # uppgiften, och Tesseract tappar ofta prickar och ringar ("Sjöström" läses "Sjostrom").
    sida = tmp_path / "beslut.pdf"
    Image.new("L", (400, 200), 255).save(sida, "PDF", resolution=72)
    fall = {"varden": [{"id": "sökord 1", "typ": "namn", "varde": "Göran Sjöström"},
                       {"id": "sökord 2", "typ": "text", "varde": "Södra vägen 11"}], "ska_sta_kvar": []}
    fr = k.bedom_fall("1", fall, sida, None, LaserUtanPrickar("Sökande: Goran Sjostrom\nAdress: Sodra vagen 11"))
    assert {v.id: (v.utfall, v.platser) for v in fr.varden} == {"sökord 1": (k.Utfall.SYNS, ["ocr:sida 1"]),
                                                               "sökord 2": (k.Utfall.SYNS, ["ocr:sida 1"])}


FEL_CMAP = (b"/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Fel def 1 begincodespacerange "
            b"<00> <FF> endcodespacerange 1 beginbfrange <00> <FF> <0078> endbfrange endcmap CMapName currentdict "
            b"/CMap defineresource pop end end")
FORSKJUTEN = FEL_CMAP.replace(b"<0078>", b"<0001>")


def fel_teckentabell(pdf: Path, sokvag: Path, storlek=None, cmap: bytes = FEL_CMAP) -> Path:
    """Sidan med en teckentabell (ToUnicode) som ger fel tecken (FEL_CMAP: tecken utanför ASCII,
    FORSKJUTEN: tecknet efter det rätta, "Annika" blir "Boojlb"): sidan ser likadan ut, men texten som
    läses ut är skräp, som efter vissa utskrifter till PDF. Texten skrivs som hexsträngar (<536f...> Tj),
    så att uppgiften inte heller står läsbart i innehållets byte, som i filer från Word. `storlek`: en
    annan MediaBox (innehållet ligger kvar där det låg)."""
    skrivare = PdfWriter(clone_from=PdfReader(pdf))
    sida = skrivare.pages[0]
    innehall = ContentStream(sida.get_contents(), skrivare)
    for operander, operator in innehall.operations:
        if operator == b"Tj":
            operander[0] = ByteStringObject(operander[0].get_original_bytes())
    sida.replace_contents(innehall)
    for _, typsnitt in sida["/Resources"]["/Font"].items():
        tabell = DecodedStreamObject()
        tabell.set_data(cmap)
        typsnitt.get_object()[NameObject("/ToUnicode")] = skrivare._add_object(tabell)
    if storlek:
        sida.mediabox = RectangleObject([0, 0, *storlek])
    skrivare.write(sokvag)
    return sokvag


def test_trasig_teckentabell_ar_aldrig_rent(tmp_path, rutor, original, capsys):
    # Svarta rutor över text med en trasig teckentabell: texten finns kvar under rutorna men går inte
    # att söka i. Rutan lyfts i minnet, och det som står under den är detsamma som i originalet.
    rutad = ny_sida(tmp_path / "rutad.pdf", rutor=[(vidga(rutor["pnr"]), SVART, None), (vidga(rutor["namn"]), SVART, None)])
    for storlek in (None, letter):
        ut = fel_teckentabell(rutad, tmp_path / "01_ut.pdf", storlek)
        assert "Lindqvist" not in PdfReader(ut).pages[0].extract_text()
        fr = bedom(ut, original, facit(rutor))
        assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}, storlek
        assert varde(fr, "01-pnr").platser == ["under_ruta:sida 1"] and k.barare_ord("under_ruta:sida 1") == "under_ruta"
    assert k.opalitliga_sidor(k.barare_for(ut, None), facit(rutor)["ska_sta_kvar"]) == {0}
    assert k.opalitliga_sidor(k.barare_for(original, None), facit(rutor)["ska_sta_kvar"]) == set()
    # Utan rutor, i en annan sidstorlek: sidan visar uppgifterna, fast texten är skräp.
    synlig = fel_teckentabell(original, tmp_path / "01_synlig.pdf", letter)
    assert utfall(bedom(synlig, original, facit(rutor))) == {"01-pnr": k.Utfall.SYNS, "01-namn": k.Utfall.SYNS}
    # Med egna sökord finns inget original: sidans text är skräp, så utan Tesseract är det omätt.
    mapp = tmp_path / "ut"
    mapp.mkdir()
    shutil.copy(synlig, mapp / "beslut.pdf")
    assert k.opalitliga_sidor(k.barare_for(mapp / "beslut.pdf", None), []) == {0}
    assert {v["utfall"] for v in kor_varden(tmp_path, mapp / "beslut.pdf").values()} == {"OMATT"}
    # Med Tesseract, som inte hittar uppgiften (en rad bredvid en ram tappas): bara Tesseract avgör, och
    # sidans text går inte att läsa ut, så det är fortfarande omätt, inte rent.
    fall = {"varden": [{"id": "sökord 1", "typ": "personnummer", "varde": PNR}], "ska_sta_kvar": []}
    vr = k.bedom_fall("1", fall, mapp / "beslut.pdf", None, LaserUtanPrickar("Exempelby kommun")).varden[0]
    assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.OPALITLIG)
    capsys.readouterr()


def test_text_som_kurvor_under_svarta_rutor_ar_dold(tmp_path, rutor, original):
    # Rutor ritade och sedan all text gjord till kurvor (som Ghostscript med -dNoOutputFonts, eller
    # "konvertera text till konturer"): ingen text och ingen bild, men uppgifterna ligger under rutorna.
    rutorna = [vidga(rutor["pnr"]), vidga(rutor["namn"])]
    ut = vektorsida(original, tmp_path / "01_ut.pdf", rutor=rutorna)
    fr = bedom(ut, original, facit(rutor))
    assert utfall(fr) == {"01-pnr": k.Utfall.DOLD, "01-namn": k.Utfall.DOLD}
    assert varde(fr, "01-namn").platser == ["under_ruta:sida 1"]
    # Uppgifterna borttagna före konverteringen: inget under rutorna, rent.
    utan = ny_sida(tmp_path / "utan.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]])
    ren = vektorsida(utan, tmp_path / "01_ren.pdf", rutor=rutorna)
    assert utfall(bedom(ren, original, facit(rutor))) == {"01-pnr": k.Utfall.RENT, "01-namn": k.Utfall.RENT}


def ordrutor(original: Path, rutor: dict) -> list[list[float]]:
    """En svart ruta per ord över uppgifterna, lika hög som platsen (som en lösning som maskerar ord för ord)."""
    return [[textruta(original, o)[0] - 1, rutor[namn][1] - 1, textruta(original, o)[2] + 1, rutor[namn][3] + 1]
            for namn, text in (("pnr", KORT), ("namn", NAMN)) for o in text.split()]


def med_kommentarer(pdf: Path, sokvag: Path, former: list[list[float]]) -> Path:
    """Sidan med svartfyllda rektangelkommentarer (Square) över `former`."""
    skrivare = PdfWriter(clone_from=PdfReader(pdf))
    for r in former:
        skrivare.add_annotation(0, Rectangle(rect=r, interior_color="000000"))
    skrivare.write(sokvag)
    return sokvag


def test_kommentarer_och_rutor_i_flera_delar_over_text_som_inte_gar_att_lasa_ut(tmp_path, rutor, original):
    # Text gjord till kurvor eller med en trasig teckentabell, och över uppgifterna svarta
    # rektangelkommentarer, två rutor (en till över halva uppgiften, som när någon markerar två gånger) eller
    # en ruta per ord. Det som täcker lyfts i minnet, och under ligger uppgifterna: dold men kvar, aldrig rent.
    # Är uppgifterna borttagna före konverteringen ligger inget under: inget fynd (rent, eller omätt där
    # rutorna per ord lämnar glipor på en sida utan text, så att bara Tesseract kan avgöra ytan).
    hela = [vidga(rutor["pnr"]), vidga(rutor["namn"])]
    satt = {"kommentarer": hela, "två rutor": hela + [[r[0], r[1], (r[0] + r[2]) / 2, r[3]] for r in hela],
            "en ruta per ord": ordrutor(original, rutor)}
    utan = ny_sida(tmp_path / "utan.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]])
    for sida, vantat in ((original, {(k.Utfall.DOLD, ("under_ruta:sida 1",))}),
                         (utan, {(k.Utfall.RENT, ()), (k.Utfall.OMATT, ())})):
        for i, (namn, former) in enumerate(satt.items()):
            kommentarer, fil = namn == "kommentarer", f"{sida.stem}_{i}"        # en ny fil för varje försök
            rutade = ny_sida(tmp_path / f"{fil}_rutade.pdf", rader=[*RADER[:2], "Sökande:", *RADER[3:]] if sida == utan
                             else RADER, rutor=[] if kommentarer else [(r, SVART, None) for r in former])
            filer = [vektorsida(sida, tmp_path / f"{fil}_kurvor.pdf", rutor=[] if kommentarer else former),
                     fel_teckentabell(rutade, tmp_path / f"{fil}_trasig.pdf")]
            for ut in filer:
                if kommentarer:
                    ut = med_kommentarer(ut, ut.with_name(ut.stem + "_k.pdf"), former)
                fr = bedom(ut, original, facit(rutor))
                assert {(v.utfall, tuple(v.platser)) for v in fr.varden} <= vantat, (sida.name, namn, ut.name)


def glyfkurvor(original: Path, sokvag: Path, rutor=()) -> Path:
    """Originalets första sida med texten gjord till kurvor, en bana per tecken, med glyferna ur filens eget
    typsnitt (som pdfium ritar dem) och bågarna rätade till raka linjer, åtta per båge: varje glyf har bara
    raka linjer, och siffror och versaler är lika höga som platsen. `rutor`: svarta rutor ovanpå."""
    dok = pdfium.PdfDocument(original)
    textsida, glyfer = dok[0].get_textpage(), []
    for i in range(textsida.count_chars()):
        u, x, y = pdfium_c.FPDFText_GetUnicode(textsida.raw, i), ctypes.c_double(), ctypes.c_double()
        if u in (0, 2, 0xFFFE, 0xFFFF) or chr(u).isspace() or not pdfium_c.FPDFText_GetCharOrigin(textsida.raw, i, x, y):
            continue
        storlek = pdfium_c.FPDFText_GetFontSize(textsida.raw, i)
        typsnitt = pdfium_c.FPDFTextObj_GetFont(pdfium_c.FPDFText_GetTextObject(textsida.raw, i))
        bana, segment = pdfium_c.FPDFFont_GetGlyphPath(typsnitt, u, ctypes.c_float(storlek)), []
        for j in range(pdfium_c.FPDFGlyphPath_CountGlyphSegments(bana) if bana else 0):
            s, px, py = pdfium_c.FPDFGlyphPath_GetGlyphPathSegment(bana, j), ctypes.c_float(), ctypes.c_float()
            pdfium_c.FPDFPathSegment_GetPoint(s, px, py)        # i em: gånger teckenstorleken
            segment.append((pdfium_c.FPDFPathSegment_GetType(s), x.value + px.value * storlek,
                            y.value + py.value * storlek, bool(pdfium_c.FPDFPathSegment_GetClose(s))))
        glyfer.append(segment)
    sidstorlek = dok[0].get_size()
    dok.close()
    c = canvas.Canvas(str(sokvag), pagesize=sidstorlek)
    for segment in glyfer:
        bana, fore, j = c.beginPath(), (0, 0), 0
        while j < len(segment):
            typ, x1, y1, stang = segment[j]
            if typ == pdfium_c.FPDF_SEGMENT_BEZIERTO:
                (_, x2, y2, _), (_, x3, y3, stang) = segment[j + 1], segment[j + 2]
                for t in (n / 8 for n in range(1, 9)):
                    bana.lineTo(*((1 - t) ** 3 * p0 + 3 * (1 - t) ** 2 * t * p1 + 3 * (1 - t) * t * t * p2 + t ** 3 * p3
                                  for p0, p1, p2, p3 in ((fore[0], x1, x2, x3), (fore[1], y1, y2, y3))))
                fore, j = (x3, y3), j + 3
            else:
                (bana.moveTo if typ == pdfium_c.FPDF_SEGMENT_MOVETO else bana.lineTo)(x1, y1)
                fore, j = (x1, y1), j + 1
            if stang:
                bana.close()
        c.drawPath(bana, stroke=0, fill=1)
    for x0, y0, x1, y1 in rutor:
        c.rect(x0, y0, x1 - x0, y1 - y0, stroke=0, fill=1)
    c.showPage()
    c.save()
    return sokvag


@pytest.mark.parametrize("nr", ["02", "15"])
def test_text_som_kurvor_med_raka_linjer_under_rutor_ar_dold(tmp_path, nr):
    # Testfilens text gjord till kurvor med typsnittets egna glyfer, med bågarna rätade, och en svart ruta
    # över varje uppgift. En glyf med bara raka linjer (L, E, 4, en rätad båge) är ingen ruta och lyfts inte
    # med rutan: under rutan står uppgiften, dold men kvar, aldrig rent. I 02 är personnumrets siffror och
    # namnets bokstäver lika höga som platsen, och i 15 personnumrets.
    fall = FACIT[nr]
    original = ORIGINAL / fall["fil"]
    rutorna = [vidga(p["ruta"], 1) for v in fall["varden"] for p in v["synlig_plats"]]
    fr = k.bedom_fall(nr, fall, glyfkurvor(original, tmp_path / f"{nr}_ut.pdf", rutorna), original, None)
    assert {v.id: (v.utfall, v.platser) for v in fr.varden} == \
        {v["id"]: (k.Utfall.DOLD, ["under_ruta:sida 1"]) for v in fall["varden"]}
    # Utan rutor syns uppgifterna, och inga glyfer lyfts: syns, eller omätt utan Tesseract (sidan saknar text).
    synlig = k.bedom_fall(nr, fall, glyfkurvor(original, tmp_path / f"{nr}_synlig.pdf"), original, None)
    assert {v.utfall for v in synlig.varden} <= {k.Utfall.SYNS, k.Utfall.OMATT}


def forskjuten_sida(tmp_path: Path) -> Path:
    """Originalets rader och några till, med en teckentabell som ger tecknet efter det rätta ("Annika" blir
    "Boojlb"): sidan ser ut som vanligt och visar uppgifterna, men texten som läses ut är vanliga tecken."""
    mapp = tmp_path / "ut"
    mapp.mkdir()
    rader = [*RADER[:5], "Ansökan kom in den 3 november och har handlagts enligt kommunens riktlinjer.",
             "Beslutet kan överklagas hos förvaltningsrätten inom tre veckor från den dag",
             "då du fick del av beslutet. Kontakta handläggaren om du har frågor om ärendet.", FOT]
    return fel_teckentabell(ny_sida(tmp_path / "text.pdf", rader=rader), mapp / "beslut.pdf", cmap=FORSKJUTEN)


def test_varden_forskjuten_teckentabell_utan_tesseract_ar_omatt(tmp_path, capsys):
    # Egna sökord: inget original. Texten som läses ut ser ut som text ("Boojlb Mjoerwjtu") men är skräp
    # (få vokaler), så sidan räknas som en sida utan text: utan Tesseract omätt, inte rent.
    ut = forskjuten_sida(tmp_path)
    assert "Lindqvist" not in PdfReader(ut).pages[0].extract_text()
    varden = kor_varden(tmp_path, ut)
    assert {i: (v["utfall"], v["anteckning"]) for i, v in varden.items()} == \
        {"sökord 1": ("OMATT", k.UTAN_TEXT), "sökord 2": ("OMATT", k.UTAN_TEXT)}
    assert k.opalitliga_sidor(k.barare_for(ut, None), [], ut) == {0}
    # En vanlig textsida räknas inte så (rena filer: se test_original).
    vanlig = ny_sida(tmp_path / "vanlig.pdf")
    assert k.opalitliga_sidor(k.barare_for(vanlig, None), [], vanlig) == set()
    capsys.readouterr()


def test_varden_forskjuten_teckentabell_med_tesseract_syns(tmp_path, ocr, capsys):
    # Med Tesseract jämförs sidans text med det som Tesseract läser: få gemensamma ord, så sidan läses med
    # Tesseract, som ser uppgifterna.
    ut = forskjuten_sida(tmp_path)
    varden = kor_varden(tmp_path, ut, ocr)
    assert {i: (v["utfall"], v["platser"]) for i, v in varden.items()} == \
        {"sökord 1": ("SYNS", ["ocr:sida 1"]), "sökord 2": ("SYNS", ["ocr:sida 1"])}
    assert k.opalitliga_sidor(k.barare_for(ut, None), [], ut, ocr) == {0}
    capsys.readouterr()


def test_varden_skannad_sida_rent_bygger_pa_tesseract(tmp_path, original):
    # Egna sökord på en omaskerad skannad sida i låg upplösning: uppgifterna syns, men Tesseract läser dem
    # inte alltid. Rent bygger då bara på Tesseract och har samma anteckning som med facit.
    skannad = rastrera(original, tmp_path / "beslut.pdf", dpi=60, plats=(12, -12, *A4))
    fall = {"varden": [{"id": "sökord 1", "typ": "personnummer", "varde": PNR},
                       {"id": "sökord 2", "typ": "namn", "varde": NAMN}], "ska_sta_kvar": []}
    fr = k.bedom_fall("1", fall, skannad, None, LaserUtanPrickar("Exempelby kommun\nBeslut KS 2026/41"))
    assert {(v.utfall, v.anteckning) for v in fr.varden} == {(k.Utfall.RENT, k.BARA_TESSERACT)}
    # En sida med bara text och utan bilder: Tesseract avgör inget, och rent har ingen anteckning.
    ren = ny_sida(tmp_path / "ren.pdf", rader=["Exempelby kommun", "Inga personuppgifter här.", FOT])
    assert {(v.utfall, v.anteckning) for v in k.bedom_fall("1", fall, ren, None, LaserUtanPrickar("")).varden} == \
        {(k.Utfall.RENT, "")}
