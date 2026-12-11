"""Små provfiler för kontrollens prov: PDF och Word, och en liten testmiljö med två fall.

Byggarna ligger här och inte i conftest.py. Proven importerar dem med `from provfiler import ...`.
Två mappar har en conftest.py (kontroll/test och bygg/test), och båda heter `conftest` när de
läses in. `from conftest import ...` får därför den som lästes in sist, och det beror på i vilken
ordning mapparna ges till pytest.

Alla uppgifter är påhittade; personnumren är Skatteverkets testpersonnummer.
"""
from __future__ import annotations

import json
import os
import shutil
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

KONTROLL = Path(__file__).resolve().parents[1]
UTAN_TESSERACT = ("Tesseract saknas, så provet hoppas över (det prövar en väg som kräver Tesseract). Ange "
                  "Tesseract med miljövariabeln KONTROLL_TESSERACT och språkfilerna med KONTROLL_TESSDATA, lägg "
                  "tesseract i PATH, eller installera Privera 1.0.0 (som har Tesseract med svenska och engelska).")


def hitta_tesseract() -> tuple[Path, Path | None] | None:
    """Tesseract och språkfilernas mapp för proven: KONTROLL_TESSERACT (och KONTROLL_TESSDATA), annars
    tesseract i PATH, annars den som följer med Privera 1.0.0 (%LOCALAPPDATA%\\Programs\\Privera\\resources).
    None om ingen finns. Referensresultaten är gjorda med Priveras Tesseract 5.4.1; en annan version
    eller andra språkfiler kan läsa annorlunda."""
    tessdata = Path(os.environ["KONTROLL_TESSDATA"]) if os.environ.get("KONTROLL_TESSDATA") else None
    if os.environ.get("KONTROLL_TESSERACT"):
        exe = Path(os.environ["KONTROLL_TESSERACT"])
        return (exe, tessdata) if exe.is_file() else None
    if hittad := shutil.which("tesseract"):
        return Path(hittad), tessdata
    resurser = Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Privera" / "resources"
    for exe in (resurser / "tesseract" / "bin" / "tesseract.exe", resurser / "tesseract" / "tesseract.exe"):
        if exe.is_file() and (resurser / "tessdata").is_dir():
            return exe, resurser / "tessdata"
    return None
FOT = "Testfil – alla uppgifter är påhittade."


# ---------------------------------------------------------------------------
# Små byggare för PDF och Word
# ---------------------------------------------------------------------------

def _pdf_strang(text: str) -> bytes:
    """En PDF-sträng i WinAnsi (cp1252) med parenteser och bakstreck skyddade."""
    return b"(" + text.encode("cp1252").replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)") + b")"


def skapa_pdf(sokvag: Path, rader: list[str], losenord: str | None = None, algoritm: str = "RC4-128") -> Path:
    """En A4-sida med en rad text per element i `rader` (Helvetica, WinAnsi)."""
    innehall = b"BT /F1 11 Tf 14 TL 72 770 Td " + b" ".join(_pdf_strang(r) + b" Tj T*" for r in rader) + b" ET"
    return _skriv_pdf(sokvag, innehall, losenord, algoritm)


def skapa_pdf_korningar(sokvag: Path, korningar: list[tuple[str, float]]) -> Path:
    """En rad med flera textkörningar, var och en flyttad med Td och utan blanksteg emellan,
    så som tabbar och fält ofta skrivs. pypdf läser då ut körningarna ihopklistrade."""
    delar = [b"%g 0 Td " % steg + _pdf_strang(text) + b" Tj" for text, steg in korningar]
    return _skriv_pdf(sokvag, b"BT /F1 11 Tf 72 770 Td " + b" ".join(delar) + b" ET", None, "")


def _skriv_pdf(sokvag: Path, innehall: bytes, losenord: str | None, algoritm: str) -> Path:
    skrivare = PdfWriter()
    sida = skrivare.add_blank_page(595, 842)
    typsnitt = DictionaryObject({
        NameObject("/Type"): NameObject("/Font"),
        NameObject("/Subtype"): NameObject("/Type1"),
        NameObject("/BaseFont"): NameObject("/Helvetica"),
        NameObject("/Encoding"): NameObject("/WinAnsiEncoding"),
    })
    sida[NameObject("/Resources")] = DictionaryObject({
        NameObject("/Font"): DictionaryObject({NameObject("/F1"): skrivare._add_object(typsnitt)}),
    })
    strom = DecodedStreamObject()
    strom.set_data(innehall)
    sida[NameObject("/Contents")] = skrivare._add_object(strom)
    if losenord is not None:
        # RC4 klarar pypdf utan extra paket; AES-256 kräver paketet cryptography.
        skrivare.encrypt(user_password=losenord, owner_password=losenord, algorithm=algoritm)
    with open(sokvag, "wb") as f:
        skrivare.write(f)
    return sokvag


DOCX_TYPER = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.'
    'wordprocessingml.document.main+xml"/></Types>'
)
DOCX_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    'officeDocument" Target="word/document.xml"/></Relationships>'
)


def skapa_docx(sokvag: Path, stycken: list[str], delar: dict[str, bytes] | None = None) -> Path:
    """Ett minimalt Word-dokument med ett stycke per element i `stycken`. `delar` är fler delar
    i paketet (till exempel en bild i word/media/)."""
    return skapa_docx_xml(sokvag, "".join(f'<w:p><w:r><w:t xml:space="preserve">{escape(s)}</w:t></w:r></w:p>'
                                          for s in stycken), delar)


def skapa_docx_xml(sokvag: Path, kropp: str, delar: dict[str, bytes] | None = None) -> Path:
    """Ett minimalt Word-dokument med `kropp` (WordprocessingML, prefixet w:) som brödtext."""
    dokument = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{kropp}</w:body></w:document>"
    )
    with zipfile.ZipFile(sokvag, "w", zipfile.ZIP_DEFLATED) as paket:
        paket.writestr("[Content_Types].xml", DOCX_TYPER)
        paket.writestr("_rels/.rels", DOCX_RELS)
        paket.writestr("word/document.xml", dokument)
        for namn, data in (delar or {}).items():
            paket.writestr(namn, data)
    return sokvag


# ---------------------------------------------------------------------------
# En liten testmiljö: två fall med original och facit
# ---------------------------------------------------------------------------

RADER_01 = [
    "Exempelby kommun",
    "Beslut KS 2026/41",
    "Sökande: Annika Lindqvist, 790921-2388",
    "Bostadsanpassningsbidrag beviljas för ändring av badrum.",
    "Handläggare: Thomas Berglund",
    FOT,
]
STYCKEN_02 = [
    "Exempelby kommun",
    "Svar i ärende KS 2026/42",
    "Till Lennart Axelsson, 19500228-1839",
    "Färdtjänst beviljas för resor inom kommunen till och med den 31 december 2027.",
    "Handläggare: Maria Eklund",
    FOT,
]


def _varde(vid: str, typ: str, varde: str, barare: str) -> dict:
    return {"id": vid, "typ": typ, "varde": varde, "barare": [barare],
            "vantat_utfall_original": "SYNS", "synlig_plats": [], "bild_plats": []}


def _kvar(nr: str, texter: list[str]) -> list[dict]:
    namn = ["dnr", "beslut", "kommun", "handlaggare"]
    return [{"id": f"{nr}-{n}", "varde": t, "synlig_plats": []} for n, t in zip(namn, texter)]


def facit_for_testmiljon() -> dict:
    return {
        "version": "1.0",
        "fall": {
            "01": {
                "titel": "Beslut som PDF", "fil": "01_beslut.pdf",
                "arbetsflode": "Prov.", "verktyg": "pypdf",
                "varden": [_varde("01-pnr", "personnummer", "197909212388", "textlager"),
                           _varde("01-namn", "namn", "Annika Lindqvist", "textlager")],
                "ska_sta_kvar": _kvar("01", ["KS 2026/41", RADER_01[3], "Exempelby kommun", "Thomas Berglund"]),
            },
            "02": {
                "titel": "Brev i Word", "fil": "02_brev.docx",
                "arbetsflode": "Prov.", "verktyg": "zipfile",
                "varden": [_varde("02-pnr", "personnummer", "195002281839", "word_brodtext"),
                           _varde("02-namn", "namn", "Lennart Axelsson", "word_brodtext")],
                "ska_sta_kvar": _kvar("02", ["KS 2026/42", STYCKEN_02[3], "Exempelby kommun", "Maria Eklund"]),
            },
        },
    }


def bygg_testmiljo(rot: Path) -> dict:
    """original/ med fall 01 (PDF) och 02 (Word), facit.json och en tom mapp för utfiler."""
    original = rot / "original"
    utfiler = rot / "utfiler"
    original.mkdir(parents=True)
    utfiler.mkdir()
    skapa_pdf(original / "01_beslut.pdf", RADER_01)
    skapa_docx(original / "02_brev.docx", STYCKEN_02)
    facit = facit_for_testmiljon()
    facit_fil = rot / "facit.json"
    facit_fil.write_text(json.dumps(facit, ensure_ascii=False, indent=2), encoding="utf-8", newline="\n")
    return {"rot": rot, "original": original, "utfiler": utfiler, "facit": facit, "facit_fil": facit_fil}
