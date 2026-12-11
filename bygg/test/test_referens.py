"""Prov för referensresultaten i referens/ (Privera 1.0.0 och de två enkla jämförelserna).

* de fyra mapparna finns, och varje mapp har en utfil per fall (utom där lösningen vägrade),
  rapport.txt, rapport.json, SHA256SUMS och KORNING.md
* SHA256SUMS räknar upp varje annan fil i mappen, och summorna stämmer
* rapport.json gäller just den mappen (kolumnerna "original" och mappens namn), facit 1.0, och
  kontrollen kördes med Tesseract; den positiva kontrollen på originalen gav facits utfall
* utfallen är de som redovisas: Privera automatiskt rent i alla fall utom 08 (exporten vägrades,
  ingen utfil) och 19 (den handskrivna namnteckningen syns); med handgrepp rent i alla 19;
  svarta rutor lämnar uppgiften kvar i varje fall (syns i 12, 13, 14 och 17); rastreringen är ren
  utom i 13 och 17 och lämnar ingen sökbar text
* KORNING.md säger motorversionen, datumet, signaturen, handgreppen och appens varning före
  exporten (Privera), kontrollens anrop (jämförelserna) och antalet rena fall som rapporten ger
* kontrollen i paketet, körd igen på varje mapp, ger samma utfall, övermaskering, sökbara text och
  positiva kontroll som rapport.json (med Tesseract när den finns, annars det som inte kräver den)
* ingen fil i referens/ bär skaparens användarnamn, datorns namn, Offices användarnamn, hemmappen,
  en sökväg under Users eller en e-postadress som inte är påhittad
"""
from __future__ import annotations

import hashlib
import json
import re
import shutil
import sys
from pathlib import Path

import pytest

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent
KONTROLL = REPO / "kontroll"
for mapp in (BYGG, KONTROLL, KONTROLL / "test"):
    if str(mapp) not in sys.path:
        sys.path.insert(0, str(mapp))

import kontrollera as k  # noqa: E402
from provfiler import hitta_tesseract  # noqa: E402
from test_rena_filer import EPOST, PAHITTADE_DOMANER, SOKVAG, forbjudna_ord, texter  # noqa: E402

REFERENS = REPO / "referens"
MAPPAR = ["privera_1.0.0_automatiskt", "privera_1.0.0_med_handgrepp", "jamforelse_svarta_rutor",
          "jamforelse_rutor_och_rastrering"]
FACIT = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))
ALLA = sorted(FACIT["fall"])
RAPPORTFILER = {"rapport.txt", "rapport.json", "SHA256SUMS", "KORNING.md"}


def rapport(mapp: str) -> dict:
    return json.loads((REFERENS / mapp / "rapport.json").read_text(encoding="utf-8"))


def utfall(mapp: str) -> dict[str, str]:
    return {nr: f["resultat"][mapp]["utfall"] for nr, f in rapport(mapp)["fall"].items()}


def utfiler(mapp: str) -> dict[str, Path]:
    return {p.name[:2]: p for p in (REFERENS / mapp).iterdir() if p.suffix in (".pdf", ".docx")}


def test_mapparna_finns():
    assert sorted(p.name for p in REFERENS.iterdir()) == sorted(MAPPAR)


@pytest.mark.parametrize("mapp", MAPPAR)
def test_mappen_har_utfiler_och_rapporter(mapp):
    filer = {p.name for p in (REFERENS / mapp).iterdir()}
    assert RAPPORTFILER <= filer
    vantade = [nr for nr in ALLA if not (mapp == "privera_1.0.0_automatiskt" and nr == "08")]
    assert sorted(utfiler(mapp)) == vantade
    for nr, fil in utfiler(mapp).items():
        assert fil.name.startswith(nr + "_")
    ovriga = filer - RAPPORTFILER - {p.name for p in utfiler(mapp).values()}
    assert ovriga == ({"handgrepp.json"} if mapp == "privera_1.0.0_med_handgrepp" else set())


@pytest.mark.parametrize("mapp", MAPPAR)
def test_kontrollsummorna_stammer(mapp):
    rader = (REFERENS / mapp / "SHA256SUMS").read_text(encoding="utf-8").splitlines()
    summor = {}
    for rad in rader:
        summa, namn = re.fullmatch(r"([0-9a-f]{64})  (\S+)", rad).groups()
        summor[namn] = summa
    filer = {p.name for p in (REFERENS / mapp).iterdir()} - {"SHA256SUMS"}
    assert set(summor) == filer
    assert list(summor) == sorted(summor)
    for namn, summa in summor.items():
        assert hashlib.sha256((REFERENS / mapp / namn).read_bytes()).hexdigest() == summa, namn


@pytest.mark.parametrize("mapp", MAPPAR)
def test_rapporten_galler_mappen(mapp):
    data = rapport(mapp)
    assert data["kolumner"] == ["original", mapp]
    assert data["facit_version"] == "1.0" and data["tesseract"] is True and data["lage"] == "facit"
    for nr, f in data["fall"].items():
        orig = {v["id"]: v["utfall"] for v in f["resultat"]["original"]["varden"]}
        assert orig == {v["id"]: v["vantat_utfall_original"] for v in FACIT["fall"][nr]["varden"]}, nr
        fil = utfiler(mapp).get(nr)
        assert f["resultat"][mapp]["fil"] == (fil.name if fil else None)
    text = (REFERENS / mapp / "rapport.txt").read_text(encoding="utf-8")
    assert text.startswith("Kontroll av maskering – rapport") and "Tesseract: angiven." in text


def test_privera_automatiskt():
    vantat = {nr: "RENT" for nr in ALLA} | {"08": "INGEN_UTFIL", "19": "SYNS"}
    assert utfall("privera_1.0.0_automatiskt") == vantat
    namnteckning = rapport("privera_1.0.0_automatiskt")["fall"]["19"]["resultat"]["privera_1.0.0_automatiskt"]
    assert {v["id"]: v["utfall"] for v in namnteckning["varden"]} == {"19-pnr": "RENT", "19-namn": "SYNS"}


def test_privera_med_handgrepp():
    assert utfall("privera_1.0.0_med_handgrepp") == {nr: "RENT" for nr in ALLA}
    handgrepp = json.loads((REFERENS / "privera_1.0.0_med_handgrepp" / "handgrepp.json").read_text(encoding="utf-8"))
    fall = sorted(nr for nr in handgrepp if not nr.startswith("_"))
    assert fall == ["08", "19"]
    korning = (REFERENS / "privera_1.0.0_med_handgrepp" / "KORNING.md").read_text(encoding="utf-8")
    for nr in fall:
        assert handgrepp[nr]["beskrivning"] and f"Fall {nr}" in korning


def test_jamforelserna():
    """Svarta rutor lämnar uppgiften kvar i varje fall, och den syns där rutorna inte når (svart
    text i Word, en skärmdump i Word). Rastreringen är ren utom där uppgiften redan syntes före
    rastreringen (skärmdumpen i 13, fältet i sidhuvudet i 17). Rutorna ligger över formulärfälten
    i 09, så där är svarta rutor "dold men kvar" och rastreringen ren."""
    syns = {"12", "13", "14", "17"}
    assert utfall("jamforelse_svarta_rutor") == {nr: "SYNS" if nr in syns else "DOLD" for nr in ALLA}
    assert utfall("jamforelse_rutor_och_rastrering") == {nr: "SYNS" if nr in {"13", "17"} else "RENT" for nr in ALLA}
    rastrerad = rapport("jamforelse_rutor_och_rastrering")["fall"]
    assert all(f["resultat"]["jamforelse_rutor_och_rastrering"]["sokbar_text"] is False for f in rastrerad.values())


@pytest.mark.parametrize("mapp", MAPPAR)
def test_korning_md(mapp):
    text = (REFERENS / mapp / "KORNING.md").read_text(encoding="utf-8")
    assert "2026-12-10" in text
    if mapp.startswith("privera"):
        for ord_ in ("1.0.0", "1.0.0.1000", "Itha AB", "Get-AuthenticodeSignature", "Handgrepp",
                     "Exportera ändå"):
            assert ord_ in text, ord_
    else:
        assert "python kontroll/kontrollera.py " in text, "kontrollens anrop"
    rena = sum(u == "RENT" for u in utfall(mapp).values())
    if mapp == "jamforelse_rutor_och_rastrering":
        assert f'"rent" för {rena} av 19 fall' in text
    if mapp == "jamforelse_svarta_rutor":
        assert rena == 0 and 'säger "rent" för inget fall' in text


@pytest.fixture(scope="module")
def omkorning(tmp_path_factory) -> tuple[dict, dict, bool]:
    """Kontrollen i paketet körd igen på varje referensmapp, så som KORNING.md beskriver (en mapp med
    samma namn och bara utfilerna), med Tesseract när den finns (provfiler.hitta_tesseract): rapport.json
    för varje mapp, och om Tesseract fanns."""
    hittad = hitta_tesseract()
    tesseract = ["--tesseract", str(hittad[0]), *(["--tessdata", str(hittad[1])] if hittad[1] else [])] if hittad else []
    rot, svar = tmp_path_factory.mktemp("omkorning"), {}
    for mapp in MAPPAR:
        (rot / "in" / mapp).mkdir(parents=True)
        for fil in utfiler(mapp).values():
            shutil.copy2(fil, rot / "in" / mapp / fil.name)
        assert k.main([str(rot / "in" / mapp), "--ut", str(rot / "ut" / mapp), *tesseract]) == 0
        svar[mapp] = json.loads((rot / "ut" / mapp / "rapport.json").read_text(encoding="utf-8"))
    return svar, hittad is not None


@pytest.mark.parametrize("mapp", MAPPAR)
def test_kontrollen_ger_referensens_rapport(omkorning, mapp, capsys):
    """Kontrollen i paketet ger det som står i referensmappens rapport.json: samma utfall för varje
    uppgift och varje fall, samma övermaskering, samma sökbara text och samma positiva kontroll, i
    originalens kolumn och i mappens (bara tiden skiljer). Saknas Tesseract prövas det som inte kräver
    den: en uppgift som blir omätt utan Tesseract räknas inte, och inget annat får skilja."""
    nya, med_tesseract = omkorning
    ny, gammal = nya[mapp], rapport(mapp)
    assert ny["kolumner"] == gammal["kolumner"]
    if med_tesseract:
        assert ny["positiv_kontroll"] == gammal["positiv_kontroll"]
    for nr, fall in gammal["fall"].items():
        for kolumn in gammal["kolumner"]:
            g, n = fall["resultat"][kolumn], ny["fall"][nr]["resultat"][kolumn]
            assert n["fil"] == g["fil"] and n["sokbar_text"] == g["sokbar_text"], (nr, kolumn)
            for vg, vn in zip(g["varden"], n["varden"], strict=True):
                if med_tesseract or vn["utfall"] != "OMATT":
                    assert vn["utfall"] == vg["utfall"], (nr, kolumn, vg["id"], vn)
            if med_tesseract:
                assert (n["utfall"], n["overmaskerat"]) == (g["utfall"], g["overmaskerat"]), (nr, kolumn)
    capsys.readouterr()


def referensfiler() -> list[Path]:
    return sorted(p for p in REFERENS.rglob("*") if p.is_file()) if REFERENS.is_dir() else []


@pytest.mark.parametrize("fil", referensfiler(), ids=lambda p: f"{p.parent.name}/{p.name}")
def test_inga_skaparspar_i_referens(fil):
    """Varken användarnamnet, datorns namn, Offices användarnamn, hemmappen eller en sökväg under
    Users står någonstans i filen (i PDF och Word också i komprimerade delar, packade upp), och
    varje e-postadress är påhittad."""
    forbjudna = forbjudna_ord()
    assert forbjudna, "varken användarnamnet eller datorns namn går att läsa"
    hem = str(Path.home()).casefold()
    if fil.suffix in (".pdf", ".docx"):
        delar = texter(fil)
    else:
        delar = [(fil.name, fil.read_text(encoding="utf-8"), True)]
    for var, text, lasbar in delar:
        t = text.casefold()
        traffar = [f for f in forbjudna if f in t]
        assert not traffar, f"{traffar} i {var}"
        assert hem not in t and hem.replace("\\", "/") not in t, f"hemmappen i {var}"
        assert not SOKVAG.search(t), f"en sökväg i {var}: {SOKVAG.search(t)[0]}"
        if lasbar:
            for adress in EPOST.findall(text):
                assert adress.lower().endswith(PAHITTADE_DOMANER), f"e-postadressen {adress} i {var}"


def test_skaparsparsprovet_faller_en_planterad_sokvag(tmp_path):
    """Negativkontroll: en rapport med en sökväg under Users fälls."""
    fil = tmp_path / "rapport.txt"
    # Sökvägen sätts ihop av delar, så att bygg/sok_igenom.py inte hittar den i provet självt.
    fil.write_text("Rapporten finns i C:\\" + "Users\\nagon\\kontrollrapport\n", encoding="utf-8")
    with pytest.raises(AssertionError, match="sökväg"):
        test_inga_skaparspar_i_referens(fil)
