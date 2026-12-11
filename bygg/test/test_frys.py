"""Prov för frys.py: frysningen av fallen och facit (FRYST.txt) och kontrollen av den.

Proven bygger ett litet paket i en tillfällig mapp (original/ med 19 fall och licensfilen,
kontroll/facit.json och bygg/) som ett eget git-repo, och kör frys.py mot det:

* frysningen skriver datum och SHA-256 för varje fil i original/ och för facit, men ingen
  git-commit, och --kontrollera går igenom direkt efteråt
* --kontrollera går med felkod när en fil är ändrad, saknas eller har tillkommit (också en lös
  .ny-fil från bygget), och när facit är ändrat; filer som operativsystemet lägger dit
  (.DS_Store, Thumbs.db, desktop.ini, ._namn) räknas upp men är ingen ändring
* frysningen vägrar när original/ inte har exakt de 19 fallens filer (och licensfilen), när facit
  inte har fallen 01–19, när något i original/, facit eller bygg/ inte är incheckat, och när
  FRYST.txt redan finns
"""
from __future__ import annotations

import hashlib
import json
import re
import subprocess
from pathlib import Path

import pytest

import frys

FALL = [f"{i:02d}" for i in range(1, 20)]


def git(rot: Path, *argument: str) -> str:
    svar = subprocess.run(["git", "-C", str(rot), "-c", "user.name=Prov", "-c", "user.email=prov@example.com",
                           "-c", "commit.gpgsign=false", *argument], capture_output=True, text=True, check=True)
    return svar.stdout.strip()


@pytest.fixture
def paket(tmp_path: Path) -> Path:
    """Ett litet paket med 19 fall, licensfilen och facit, incheckat i ett eget git-repo."""
    rot = tmp_path / "paket med å"
    (rot / "original").mkdir(parents=True)
    (rot / "kontroll").mkdir()
    (rot / "bygg").mkdir()
    for nr in FALL:
        (rot / "original" / f"{nr}_fall.pdf").write_bytes(f"%PDF fall {nr}".encode())
    (rot / "original" / "LICENSE").write_text("CC0 1.0\n", encoding="utf-8", newline="\n")
    facit = {"version": "1.0", "fall": {nr: {"fil": f"{nr}_fall.pdf", "varden": []} for nr in FALL}}
    (rot / "kontroll" / "facit.json").write_text(json.dumps(facit), encoding="utf-8", newline="\n")
    (rot / "bygg" / "bygg_alla.py").write_text("# bygget\n", encoding="utf-8", newline="\n")
    (rot / ".gitattributes").write_text("* -text\n", encoding="utf-8", newline="\n")
    git(rot, "init", "-q")
    git(rot, "add", "-A")
    git(rot, "commit", "-q", "-m", "start")
    return rot


def frys_paket(rot: Path) -> int:
    return frys.main(["--datum", "2026-12-10"], rot=rot)


def test_frys_skriver_datum_och_summor(paket, capsys):
    assert frys_paket(paket) == 0
    data = (paket / frys.FRYST).read_bytes()
    assert b"\r" not in data and not data.startswith(b"\xef\xbb\xbf")
    fryst = frys.las_fryst(paket / frys.FRYST)
    assert fryst.datum == "2026-12-10" and fryst.version == "1.0"
    vantade = [f"original/{nr}_fall.pdf" for nr in FALL] + ["original/LICENSE", "kontroll/facit.json"]
    assert sorted(fryst.summor) == sorted(vantade)
    for sokvag, summa in fryst.summor.items():
        assert summa == hashlib.sha256((paket / sokvag).read_bytes()).hexdigest()
    # Raderna med kontrollsummor har samma format som sha256sum.
    assert f"{fryst.summor['kontroll/facit.json']}  kontroll/facit.json\n" in data.decode("utf-8")
    assert frys.main(["--kontrollera"], rot=paket) == 0
    assert "OK" in capsys.readouterr().out


def test_kontrollera_faller_andrade_filer(paket, capsys):
    assert frys_paket(paket) == 0
    fil = paket / "original" / "03_fall.pdf"
    gammal = fil.read_bytes()
    fil.write_bytes(gammal + b"\n")
    assert frys.main(["--kontrollera"], rot=paket) == 1
    assert "original/03_fall.pdf" in capsys.readouterr().out
    fil.write_bytes(gammal)
    assert frys.main(["--kontrollera"], rot=paket) == 0
    facit = paket / "kontroll" / "facit.json"
    facit.write_text(facit.read_text(encoding="utf-8").replace('"1.0"', '"1.1"'), encoding="utf-8", newline="\n")
    assert frys.main(["--kontrollera"], rot=paket) == 1
    assert "kontroll/facit.json" in capsys.readouterr().out


def test_kontrollera_faller_extra_och_saknade_filer(paket, capsys):
    assert frys_paket(paket) == 0
    los = paket / "original" / ".03_fall.pdf.ny"
    los.write_bytes(b"halv")
    assert frys.main(["--kontrollera"], rot=paket) == 1
    assert ".03_fall.pdf.ny" in capsys.readouterr().out
    los.unlink()
    (paket / "original" / "05_fall.pdf").unlink()
    assert frys.main(["--kontrollera"], rot=paket) == 1
    assert "05_fall.pdf" in capsys.readouterr().out


def test_fryst_pekar_inte_pa_en_commit(paket):
    """FRYST.txt har datumet och kontrollsummorna men ingen git-commit: commit-id:n ändras när den
    publicerade historiken görs, och då skulle en hänvisning peka ut i tomma luften."""
    assert frys_paket(paket) == 0
    text = (paket / frys.FRYST).read_text(encoding="utf-8")
    huvud = text.split("SHA-256:", 1)[0]
    assert git(paket, "rev-parse", "HEAD") not in text
    assert "commit" not in huvud.lower() and not re.search(r"\b[0-9a-f]{40}\b", huvud)
    assert "Datum: 2026-12-10" in huvud and "Facit: version 1.0" in huvud


def test_paketets_fryst_txt_har_skriptets_form():
    """FRYST.txt i paketet är skriven så som frys.py skriver den (utan git-commit)."""
    fil = frys.REPO / frys.FRYST
    assert fil.read_text(encoding="utf-8") == frys.fryst_text(frys.las_fryst(fil))


def test_kontrollera_tal_systemets_egna_filer(paket, capsys):
    """Filer som operativsystemet lägger i en mapp som öppnas (.DS_Store och ._-filer i macOS,
    Thumbs.db och desktop.ini i Windows) är ingen ändring av de frysta filerna: --kontrollera går
    igenom och räknar upp dem på en egen rad. En ändrad fil fälls fortfarande."""
    assert frys_paket(paket) == 0
    for namn in (".DS_Store", "Thumbs.db", "desktop.ini", "._03_fall.pdf"):
        (paket / "original" / namn).write_bytes(b"systemets egen fil")
    capsys.readouterr()
    assert frys.main(["--kontrollera"], rot=paket) == 0
    ut = capsys.readouterr().out
    assert "OK" in ut and "systemet" in ut and ".DS_Store" in ut and "._03_fall.pdf" in ut
    (paket / "original" / "03_fall.pdf").write_bytes(b"%PDF annan")
    assert frys.main(["--kontrollera"], rot=paket) == 1


def test_kontrollera_utan_fryst(paket, capsys):
    assert frys.main(["--kontrollera"], rot=paket) == 2
    assert "FRYST.txt" in capsys.readouterr().err


@pytest.mark.parametrize("fel", ["lös fil", "undermapp", "saknad fil", "18 fall", "fel namn", "ej incheckad",
                                 "ändrat bygge", "finns redan"])
def test_frys_vagrar(paket, fel, capsys):
    """Frysningen vägrar (felkod 1, ingen ny FRYST.txt) när original/ inte har exakt fallens filer,
    när facit inte har fallen 01–19, när något inte är incheckat och när FRYST.txt redan finns."""
    original, facit_fil = paket / "original", paket / "kontroll" / "facit.json"
    facit = json.loads(facit_fil.read_text(encoding="utf-8"))
    if fel == "lös fil":
        (original / ".03_fall.pdf.ny").write_bytes(b"halv")
    elif fel == "undermapp":
        (original / "gammalt").mkdir()
        (original / "gammalt" / "03_fall.pdf").write_bytes(b"gammal")
    elif fel == "saknad fil":
        (original / "05_fall.pdf").unlink()
    elif fel == "18 fall":
        del facit["fall"]["19"]
        (original / "19_fall.pdf").unlink()
    elif fel == "fel namn":
        facit["fall"]["07"]["fil"] = "08_fall.pdf"
    elif fel == "ej incheckad":
        (original / "03_fall.pdf").write_bytes(b"%PDF ny")
    elif fel == "ändrat bygge":
        (paket / "bygg" / "bygg_alla.py").write_text("# ändrat\n", encoding="utf-8")
    if fel in ("18 fall", "fel namn"):
        facit_fil.write_text(json.dumps(facit), encoding="utf-8", newline="\n")
        git(paket, "add", "-A")
        git(paket, "commit", "-q", "-m", fel)
    if fel == "finns redan":
        (paket / frys.FRYST).write_text("gammal frysning\n", encoding="utf-8")
    assert frys_paket(paket) == 1
    assert capsys.readouterr().err
    if fel == "finns redan":
        assert (paket / frys.FRYST).read_text(encoding="utf-8") == "gammal frysning\n"
    else:
        assert not (paket / frys.FRYST).exists()
