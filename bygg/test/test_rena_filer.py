"""Prov för de rena filerna (bygg/rena_filer.py → kontroll/test/rena/) och för skaparspår i alla
filer som checkas in.

* rena_filer.py bygger fem filer (tre PDF, två Word) med samma namn och samma text som filerna i
  kontroll/test/rena/, som alltså kommer ur skriptet
* de rena filerna har inga personnummer alls, bara decimaltalet och årtalet som liknar ett
  testnummer, och inga namn ur bygg/varden.py; varje fil har fotraden och nämner Exempelby
* ingen fil i original/ eller kontroll/test/rena/, och inte LAS_MIG.pdf, bär skaparens användarnamn,
  datorns namn, Offices användarnamn, hemmappen, en sökväg under Users eller en e-postadress som inte
  är påhittad (utom kontaktadressen i LAS_MIG.pdf)

Själva negativa kontrollen (kontrollen med --varden på rena/) står i kontroll/test/test_original.py.
Bygget kräver Word 16 (via COM); finns det inte hoppas byggprovet över.
"""
from __future__ import annotations

import io
import os
import re
import socket
import sys
import zipfile
from pathlib import Path

import pytest
from PIL import Image

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent
KONTROLL = REPO / "kontroll"
if str(KONTROLL) not in sys.path:
    sys.path.insert(0, str(KONTROLL))

import kontrollera as k  # noqa: E402
import rena_filer  # noqa: E402
import varden  # noqa: E402
from test_pdf_fall import office_anvandare, word_finns  # noqa: E402

RENA = KONTROLL / "test" / "rena"
FILER = ["beslut_parkeringstillstand.pdf", "protokoll_word.pdf", "skannat_brev.pdf", "skarmdump_och_foto.docx",
         "tjansteanteckning.docx"]
# Något som ser ut som ett personnummer: sex eller åtta siffror, kanske ett skiljetecken, fyra siffror,
# och inte en del av ett längre tal eller av ett decimaltal (decimalerna efter en punkt räknas inte).
PNR_LIKT = re.compile(r"(?<![\d.])((?:\d{2})?(\d{2})(\d{2})(\d{2}))[-+\s‑]?(\d{4})(?!\d)")
SOKVAG = re.compile(r"[a-z]:[\\/]+users[\\/]|file:/+[a-z]:|[\\/]users[\\/]", re.IGNORECASE)
EPOST = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
PAHITTADE_DOMANER = ("example.com", "example.net", "example.org", "exempelby.se")


def ser_ut_som_pnr(text: str) -> list[str]:
    """Talen i texten som kan vara ett personnummer: rimligt datum (dag 01–31, eller 61–91 för ett
    samordningsnummer) och rätt kontrollsiffra."""
    traffar = []
    for t in PNR_LIKT.finditer(text):
        manad, dag = int(t[3]), int(t[4])
        if 1 <= manad <= 12 and (1 <= dag <= 31 or 61 <= dag <= 91) and \
                k.kontrollsiffran_stammer(t[2] + t[3] + t[4] + t[5]):
            traffar.append(t[0])
    return traffar


def synlig_text(fil: Path) -> str:
    """Texten som syns när filen öppnas: sidornas text i PDF, brödtexten, sidhuvudet och sidfoten i Word."""
    if fil.suffix == ".pdf":
        return "\n".join(b.text for b in k.barare_pdf(fil) if b.plats.startswith("text:sida"))
    return "\n".join(b.text for b in k.barare_docx(fil, None) if b.plats in ("word:brodtext", "word:sidhuvud"))


@pytest.fixture(scope="module")
def byggda(tmp_path_factory) -> Path:
    if not word_finns():
        pytest.skip("Word 16 saknas: de rena Word-filerna och protokollet byggs med Word via COM")
    ut = tmp_path_factory.mktemp("rena")
    assert rena_filer.main(["--ut", str(ut)]) == 0
    return ut


def test_bygget_ger_filerna_i_rena(byggda):
    """Skriptet bygger exakt de fem filerna i kontroll/test/rena/, med samma synliga text (Word sparar
    inte byte för byte samma fil två gånger, men texten är densamma)."""
    assert sorted(p.name for p in byggda.iterdir()) == FILER
    assert sorted(p.name for p in RENA.iterdir()) == FILER
    for namn in FILER:
        assert k.normalisera(synlig_text(byggda / namn)) == k.normalisera(synlig_text(RENA / namn)), namn


@pytest.mark.parametrize("namn", FILER)
def test_inga_personnummer_och_inga_testpersoner(namn):
    """Inget i filen (ingen bärare, utan Tesseract) ser ut som ett personnummer, och ingen
    testpersons namn eller personnummer står där, inte ens en del. Skriptets egna texter, också
    de som ritas i bilderna, har inga personnummer."""
    fil = RENA / namn
    barare = k.barare_pdf(fil) if fil.suffix == ".pdf" else k.barare_docx(fil, None)
    for b in barare:
        assert not ser_ut_som_pnr(b.text), f"{b.plats}: {ser_ut_som_pnr(b.text)}"
        for p in varden.TESTPERSONER.values():
            for varde_, typ in ((p.pnr, "personnummer"), (p.namn, "namn")):
                assert k.sok(b.text, k.former_for(varde_, typ), typ, ra=b.plats.startswith(k.RAA_BARARE)) is None, \
                    f"{p.namn} i {b.plats}"
    kallkod = (BYGG / "rena_filer.py").read_text(encoding="utf-8")
    assert not ser_ut_som_pnr(kallkod), ser_ut_som_pnr(kallkod)


def test_ser_ut_som_pnr():
    """Provets eget mönster: personnummer i olika skrivsätt fälls, decimaltal, datum och
    telefonnummer inte."""
    for text in ["790921-2388", "19790921-2388", "7909212388", "197909212388", "790921 2388", "19790921+2388"]:
        assert ser_ut_som_pnr(f"Uppgift: {text}."), text
    for text in ["63.7909212388", "0.197909212388", "1979-09-21", "070-174 06 51", "790921-2389", "KS 2026/71"]:
        assert not ser_ut_som_pnr(f"Uppgift: {text}."), text


@pytest.mark.parametrize("namn", FILER)
def test_fotrad_och_kommun(namn):
    text = k.normalisera(synlig_text(RENA / namn))
    assert k.normalisera(rena_filer.FOT) in text and "exempelby" in text


def test_decimaltalet_och_artalet():
    """Decimaltalet och årtalet som liknar ett testnummer står i synlig text i både en PDF och ett
    Word-dokument; decimaltalet har tio siffror i följd ur ett testnummer."""
    for namn in ("beslut_parkeringstillstand.pdf", "tjansteanteckning.docx"):
        text = synlig_text(RENA / namn)
        assert rena_filer.DECIMALTAL in text and rena_filer.ARTAL in text, namn
    bilagor = [b.text for b in k.barare_pdf(RENA / "beslut_parkeringstillstand.pdf") if b.plats.startswith("bilaga:")]
    assert any(rena_filer.KVOT in t for t in bilagor)
    assert rena_filer.KVOT.split(".")[1] in {p.pnr for p in varden.TESTPERSONER.values()}
    siffror = rena_filer.DECIMALTAL.split(".")[1]
    assert any(p.pnr.endswith(siffror) or siffror in p.pnr for p in varden.TESTPERSONER.values())
    assert any(p.pnr.startswith(rena_filer.ARTAL.replace("-", "")) for p in varden.TESTPERSONER.values())


# ---------------------------------------------------------------------------
# Skaparspår i allt som checkas in
# ---------------------------------------------------------------------------

def forbjudna_ord() -> set[str]:
    """Användarnamnet, hemmappens namn, datorns namn och Offices användarnamn, i gemener. USERNAME och
    COMPUTERNAME finns bara i Windows; USER, hemmappen och socket.gethostname() finns också på Linux
    och macOS."""
    ord_ = {os.environ.get("USERNAME", ""), os.environ.get("USER", ""), os.environ.get("COMPUTERNAME", ""),
            Path.home().name, socket.gethostname(), *office_anvandare()}
    return {o.casefold() for o in ord_ if o}


def test_forbjudna_ord_ocksa_utanfor_windows(monkeypatch):
    """Skaparspårsproven har ord att leta efter också där USERNAME och COMPUTERNAME saknas."""
    monkeypatch.delenv("USERNAME", raising=False)
    monkeypatch.delenv("COMPUTERNAME", raising=False)
    monkeypatch.setenv("USER", "Provanvandare")
    ord_ = forbjudna_ord()
    assert "provanvandare" in ord_ and socket.gethostname().casefold() in ord_
    assert Path.home().name.casefold() in ord_


def texter(fil: Path) -> list[tuple[str, str, bool]]:
    """(var, text, läsbar) för allt i filen: filens råa byte, varje bärare i PDF (läsbar utom de
    råa), och i Word varje del packad upp (XML-delarna läsbara) och bildernas text (EXIF, XMP).
    E-postadresser letas bara i läsbar text, där slumpade byte inte kan se ut som en adress."""
    data = fil.read_bytes()
    ut = [("filen", data.decode("latin-1"), False)]
    if fil.suffix == ".pdf":
        ut += [(b.plats, b.text, not b.plats.startswith(k.RAA_BARARE)) for b in k.barare_pdf(fil)]
    elif fil.suffix == ".docx":
        with zipfile.ZipFile(fil) as paket:
            for namn in paket.namelist():
                del_ = paket.read(namn)
                if namn.endswith((".xml", ".rels")):
                    ut.append((namn, del_.decode("utf-8", errors="ignore"), True))
                else:
                    ut.append((namn, del_.decode("latin-1"), False))
                    ut.append((namn + " (bildens text)", " ".join(k.exif_text(Image.open(io.BytesIO(del_)))), True))
    return ut


@pytest.mark.parametrize("fil", sorted([p for p in (REPO / "original").iterdir() if p.suffix in (".pdf", ".docx")]
                                       + list(RENA.iterdir())) + [REPO / "LAS_MIG.pdf"],
                         ids=lambda p: f"{p.parent.name}/{p.name}")
def test_inga_skaparspar(fil):
    """Varken användarnamnet, datorns namn, Offices användarnamn, hemmappen eller en sökväg under
    Users står någonstans i filen (också i komprimerade delar, packade upp), och varje e-postadress
    är påhittad. Undantaget är kontaktadressen i instruktionen (LAS_MIG.pdf)."""
    forbjudna = forbjudna_ord()
    assert forbjudna, "varken användarnamnet eller datorns namn går att läsa"
    hem = str(Path.home()).casefold()
    tillatna = PAHITTADE_DOMANER + (("support@privera.se",) if fil.name == "LAS_MIG.pdf" else ())
    for var, text, lasbar in texter(fil):
        t = text.casefold()
        traffar = [f for f in forbjudna if f in t]
        assert not traffar, f"{traffar} i {var}"
        assert hem not in t and hem.replace("\\", "/") not in t, f"hemmappen i {var}"
        assert not SOKVAG.search(t), f"en sökväg i {var}: {SOKVAG.search(t)[0]}"
        if lasbar:
            for adress in EPOST.findall(text):
                assert adress.lower().endswith(tillatna), f"e-postadressen {adress} i {var}"
