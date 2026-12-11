"""Den positiva och den negativa kontrollen av de frysta fallen, och frysningen.

Proven kör kontrollen från kommandoraden (main), så som IT kör den, och läser rapport.json:

* Positiv kontroll: original/ som utmapp. Varje uppgift i varje fall får precis det utfall som
  facit säger (vantat_utfall_original, SYNS eller DOLD), både i kolumnen för originalen och i
  mappen; inget blir omätt eller rent, uppgiften hittas i varje textbärare som facit anger (en
  uppgift som bara står i en bild hittas i bilden), och inget som ska stå kvar saknas. Rapportens
  positiva kontroll säger att alla uppgifter har facits utfall. Med Tesseract, som läser
  skärmdumpen i fall 13; en bild på en PDF-sida jämförs geometriskt och kräver inte Tesseract.
* Samma utan Tesseract: exakt de uppgifter som bara kan läsas med Tesseract (en uppgift som bara
  står i en bild i ett Word-dokument: skärmdumpens personnummer i fall 13) blir omätta, aldrig
  rena; alla andra får facits utfall, och rapportens positiva kontroll säger det.
* Negativ kontroll: --varden med alla testpersoners personnummer och namn (sokord_testpersoner.txt,
  samma som i bygg/varden.py, den fil som README säger att IT kör med) på de fem rena filerna i
  rena/ (byggda av bygg/rena_filer.py med andra påhittade uppgifter, ett decimaltal och ett årtal
  som liknar ett testnummer). Med Tesseract är varje sökord rent i varje fil; utan Tesseract larmar
  inget, och filerna med bilder blir omätta. Med decimalregeln avstängd
  larmar kontrollen i de två filer som har decimaltalen: filerna prövar regeln på riktigt.
* Frysningen: FRYST.txt stämmer med original/ och facit (bygg/frys.py --kontrollera) och pekar
  inte på någon git-commit.

Tesseract tas ur KONTROLL_TESSERACT, PATH eller Privera 1.0.0 (provfiler.hitta_tesseract); saknas den
hoppas proven med Tesseract över, med skälet utskrivet.
"""
from __future__ import annotations

import hashlib
import json
import re
import sys
from pathlib import Path

import pytest

TEST = Path(__file__).resolve().parent
KONTROLL = TEST.parent
REPO = KONTROLL.parent
BYGG = REPO / "bygg"
ORIGINAL = REPO / "original"
RENA = TEST / "rena"
for mapp in (KONTROLL, BYGG):
    if str(mapp) not in sys.path:
        sys.path.insert(0, str(mapp))

import kontrollera as k  # noqa: E402
import varden  # noqa: E402
from provfiler import UTAN_TESSERACT, hitta_tesseract  # noqa: E402

FACIT = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))
# Facits bärarord för text på sidan, som kontrollen redovisar som sidans text (facit_schema.md).
SOM_TEXTLAGER = {"under_ruta": "textlager", "epost_rubrik": "textlager"}
BILDBARARE = {"bild_pixlar", "bild_dold_del"}
# De rena filerna som har bilder: utan Tesseract kan kontrollen inte säga något om dem (omätt).
RENA_MED_BILDER = {"skannat_brev.pdf", "skarmdump_och_foto.docx"}


@pytest.fixture(scope="module")
def tesseract() -> list[str]:
    """Argumenten för Tesseract (provfiler.hitta_tesseract)."""
    hittad = hitta_tesseract()
    if hittad is None:
        pytest.skip(UTAN_TESSERACT)
    exe, tessdata = hittad
    return ["--tesseract", str(exe), *(["--tessdata", str(tessdata)] if tessdata else [])]


def kor(ut: Path, *argument: str) -> dict:
    """Kör kontrollen som från kommandoraden och ger rapport.json."""
    assert k.main([*argument, "--ut", str(ut)]) == 0
    return json.loads((ut / "rapport.json").read_text(encoding="utf-8"))


def ocr_beroende(fall: dict) -> set[str]:
    """Uppgifterna som bara kan läsas med Tesseract: de som bara står i en bild i ett Word-dokument.
    En bild på en PDF-sida jämförs geometriskt med originalet och kräver inte Tesseract."""
    return {v["id"] for v in fall["varden"] if fall["fil"].endswith(".docx") and set(v["barare"]) <= {"bild_pixlar"}}


# ---------------------------------------------------------------------------
# Positiv kontroll
# ---------------------------------------------------------------------------

@pytest.fixture(scope="module")
def positiv(tmp_path_factory, tesseract) -> dict:
    """rapport.json när kontrollen körs med original/ som utmapp, med Tesseract."""
    return kor(tmp_path_factory.mktemp("positiv"), str(ORIGINAL), *tesseract)


@pytest.fixture(scope="module")
def positiv_utan_tesseract(tmp_path_factory) -> dict:
    return kor(tmp_path_factory.mktemp("positiv_utan"), str(ORIGINAL))


def test_fallen_i_facit():
    """Facit har de 19 fallen, och varje uppgift har ett förväntat utfall på originalet."""
    assert sorted(FACIT["fall"]) == [f"{i:02d}" for i in range(1, 20)]
    for nr, fall in FACIT["fall"].items():
        assert fall["fil"].startswith(nr + "_") and (ORIGINAL / fall["fil"]).is_file()
        assert fall["varden"] and all(v["vantat_utfall_original"] in ("SYNS", "DOLD") for v in fall["varden"])
    assert set().union(*(ocr_beroende(f) for f in FACIT["fall"].values())) == {"13-pnr"}


def test_positiv_kontroll(positiv):
    """Med Tesseract: varje uppgift i varje fall får facits utfall i båda kolumnerna, i varje textbärare
    som facit anger (en uppgift som bara står i en bild hittas i bilden). Inget är omätt eller rent,
    inget som ska stå kvar saknas, och originalen har sökbar text och inget aktivt innehåll."""
    assert positiv["tesseract"] is True and positiv["kolumner"] == ["original", "original (2)"]
    antal = sum(len(f["varden"]) for f in FACIT["fall"].values())
    assert positiv["positiv_kontroll"] == {"uppgifter": antal, "som_facit": antal, "avviker": []}
    assert sorted(positiv["fall"]) == sorted(FACIT["fall"])
    assert positiv["ej_knutna_filer"] == {"original (2)": []}
    assert positiv["ej_lasta_filer"] == {"original (2)": ["LICENSE"]}
    for nr, fall in FACIT["fall"].items():
        vantat = {v["id"]: v["vantat_utfall_original"] for v in fall["varden"]}
        for kolumn, fr in positiv["fall"][nr]["resultat"].items():
            utfall = {v["id"]: v["utfall"] for v in fr["varden"]}
            assert utfall == vantat, f"fall {nr}, {kolumn}: {fr['varden']}"
            assert fr["fil"] == fall["fil"]
            assert fr["utfall"] == ("SYNS" if "SYNS" in vantat.values() else "DOLD"), f"fall {nr}, {kolumn}"
            assert fr["overmaskerat"] == [], f"fall {nr}, {kolumn}"
            assert fr["sokbar_text"] is True and fr["aktivt_innehall"] == [], f"fall {nr}, {kolumn}"
            for v, resultat in zip(fall["varden"], fr["varden"]):
                assert resultat["id"] == v["id"]
                # Bärarna med text ska alla finnas bland platserna. En bild nämns bara när uppgiften
                # inte står som text (finns texten avgör den), så en uppgift som bara står i en
                # bild ska hittas i bilden.
                hittade = {k.barare_ord(p) for p in resultat["platser"]}
                text = {SOM_TEXTLAGER.get(b, b) for b in v["barare"]} - BILDBARARE
                assert not text - hittade, f"{v['id']} ({kolumn}): inte i {sorted(text - hittade)}, " \
                                           f"hittad i {sorted(hittade)}"
                if not text:
                    assert hittade & set(v["barare"]), f"{v['id']} ({kolumn}): hittad i {sorted(hittade)}"


def test_positiv_kontroll_utan_tesseract(positiv_utan_tesseract):
    """Utan Tesseract: exakt de uppgifter som bara kan läsas med Tesseract blir omätta (med
    anteckningen att de kräver Tesseract), alla andra får facits utfall. Inget blir rent."""
    rapport = positiv_utan_tesseract
    assert rapport["tesseract"] is False
    assert [a["id"] for a in rapport["positiv_kontroll"]["avviker"]] == ["13-pnr"]
    for nr, fall in FACIT["fall"].items():
        kraver = ocr_beroende(fall)
        vantat = {v["id"]: "OMATT" if v["id"] in kraver else v["vantat_utfall_original"] for v in fall["varden"]}
        for kolumn, fr in rapport["fall"][nr]["resultat"].items():
            assert {v["id"]: v["utfall"] for v in fr["varden"]} == vantat, f"fall {nr}, {kolumn}: {fr['varden']}"
            for v in fr["varden"]:
                if v["id"] in kraver:
                    assert k.KRAVER_TESSERACT in v["anteckning"], v
            assert fr["utfall"] != "RENT" and fr["overmaskerat"] == [], f"fall {nr}, {kolumn}"


# ---------------------------------------------------------------------------
# Negativ kontroll
# ---------------------------------------------------------------------------

SOKORD = TEST / "sokord_testpersoner.txt"


def sokordsfil(mapp: Path) -> Path:
    """Sökordsfilen i paketet (kontroll/test/sokord_testpersoner.txt), den som README säger att IT
    kör den negativa kontrollen med. Provet nedan ser till att den har alla testpersoner."""
    return SOKORD


def sokordets_rad(sokord: str) -> int:
    """Radnumret i sökordsfilen (så som rapporten skriver det: "sökord N" är rad N)."""
    return SOKORD.read_text(encoding="utf-8").splitlines().index(sokord) + 1


def test_sokordsfilen_har_alla_testpersoner():
    """Sökordsfilen har varje testpersons personnummer och namn ur bygg/varden.py, ett per rad och
    inget annat (utom kommentarer), och inget sökord är kortare än fyra tecken (ett kort sökord kan
    hittas av en slump i binärdata)."""
    rader = SOKORD.read_text(encoding="utf-8").splitlines()
    sokord = [r for r in rader if r.strip() and not r.startswith("#")]
    vantat = [s for p in varden.TESTPERSONER.values() for s in (p.pnr, p.namn)]
    assert sokord == vantat
    assert all(len(s) > 3 for s in sokord)
    assert b"\r" not in SOKORD.read_bytes()


def rena_filer() -> list[str]:
    return sorted(p.name for p in RENA.iterdir() if p.is_file())


def test_rena_filerna_finns():
    """Fem rena filer: tre PDF och två Word."""
    filer = rena_filer()
    assert len(filer) == 5, filer
    assert sum(f.endswith(".pdf") for f in filer) == 3 and sum(f.endswith(".docx") for f in filer) == 2
    assert RENA_MED_BILDER <= set(filer)


def test_negativ_kontroll_rena_filer(tmp_path, tesseract):
    """Med Tesseract: varje testpersons personnummer och namn är rent i varje ren fil."""
    rapport = kor(tmp_path / "rapport", str(RENA), "--varden", str(sokordsfil(tmp_path)), *tesseract)
    (mapp,) = rapport["mappar"]
    assert sorted(f["fil"] for f in mapp["filer"]) == rena_filer() and mapp["ej_lasta_filer"] == []
    for fil in mapp["filer"]:
        larm = {v["id"]: (v["utfall"], v["platser"], v["delplatser"]) for v in fil["varden"] if v["utfall"] != "RENT"}
        assert not larm, f"{fil['fil']}: {larm}"
        assert fil["utfall"] == "RENT" and fil["aktivt_innehall"] == [] and fil["sokbar_text"] is True, fil
    assert len(mapp["filer"][0]["varden"]) == 2 * len(varden.TESTPERSONER)


def test_negativ_kontroll_provar_decimalregeln(tmp_path, monkeypatch):
    """De rena filerna prövar decimalregeln på riktigt: med regeln avstängd hittar kontrollen
    testnumret i decimaltalen, i exakt de två filer som har dem. Den negativa kontrollen fäller
    alltså en kontroll som larmar på decimaltal."""
    monkeypatch.setattr(k, "DECIMALTAL", re.compile(r"(?!)"))      # ett mönster som aldrig träffar
    rapport = kor(tmp_path / "rapport", str(RENA), "--varden", str(sokordsfil(tmp_path)))
    larm = {f["fil"]: sorted({v["id"] for v in f["varden"] if v["utfall"] in ("SYNS", "DOLD", "DELVIS")})
            for f in rapport["mappar"][0]["filer"]}
    rad = sokordets_rad(varden.TESTPERSONER["04"].pnr)              # raden med testnumret i fall 04
    assert {f: ids for f, ids in larm.items() if ids} == \
        {"beslut_parkeringstillstand.pdf": [f"sökord {rad}"], "tjansteanteckning.docx": [f"sökord {rad}"]}


def test_negativ_kontroll_utan_tesseract(tmp_path):
    """Utan Tesseract larmar inget: filerna utan bilder är rena, och de med bilder är omätta (en
    uppgift kan stå i en bild som bara Tesseract kan läsa), aldrig rena och aldrig ett fynd."""
    rapport = kor(tmp_path / "rapport", str(RENA), "--varden", str(sokordsfil(tmp_path)))
    for fil in rapport["mappar"][0]["filer"]:
        vantat = "OMATT" if fil["fil"] in RENA_MED_BILDER else "RENT"
        assert {v["utfall"] for v in fil["varden"]} <= {"RENT", "OMATT"}, fil
        assert fil["utfall"] == vantat, fil


# ---------------------------------------------------------------------------
# Frysningen
# ---------------------------------------------------------------------------

def test_fryst_stammer():
    """FRYST.txt stämmer: frys.py --kontrollera går igenom, och FRYST.txt har datumet och en
    kontrollsumma för varje fil i original/ och för facit, men ingen git-commit (commit-id:n ändras
    när den publicerade historiken görs, och frysningen visas med SHA-256 och datum)."""
    import frys
    assert frys.main(["--kontrollera"]) == 0
    fryst = frys.las_fryst(REPO / frys.FRYST)
    assert fryst.datum == "2026-12-10" and fryst.version == "1.0"
    assert sorted(fryst.summor) == sorted([f"original/{p.name}" for p in ORIGINAL.iterdir()] + ["kontroll/facit.json"])
    for sokvag, summa in fryst.summor.items():
        assert hashlib.sha256((REPO / sokvag).read_bytes()).hexdigest() == summa, sokvag
    huvud = (REPO / frys.FRYST).read_text(encoding="utf-8").split("SHA-256:", 1)[0]
    assert "commit" not in huvud.lower() and not re.search(r"\b[0-9a-f]{40}\b", huvud)
