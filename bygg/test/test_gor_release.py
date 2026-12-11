"""Prov för release-zippen (bygg/gor_release.py), i ett litet git-repo som byggs i provet.

* zippen har en toppmapp, maskeringstest-pdf-word-1.0/, och innehåller git-filerna och
  kontroll/wheels/, aldrig något i en mapp vars namn börjar med punkt (.git, .venv, verktygs egna
  mappar), dist, bygg/ca eller __pycache__ (inte heller om något av det har checkats in av misstag)
* SHA256SUMS i zippen gäller allt som packas, också kontroll/wheels/, och stämmer i den uppackade
  mappen; bredvid zippen ligger .sha256 med zippens summa
* zippen är reproducerbar: samma commit ger samma byte (fasta tider och attribut, sorterad ordning), och
  kommentaren är paketets namn, utan git-commit (den publicerade historiken är inte byggets egen)
* zippen görs inte om något inte är incheckat (utom med --utkast), om fallen inte stämmer med
  FRYST.txt, om SHA256SUMS i repot inte stämmer, om en wheel inte stämmer med
  kontroll/requirements.txt, om genomsökningen (bygg/sok_igenom.py) hittar ett personnummer, en
  sökväg eller ett namn från datorn som bygger, eller om den inte kunde läsa sidornas text i en
  PDF-fil (pypdfium2 saknas), eller om provet som kör kontrollen igen på referens/ inte går igenom;
  då blir varken zip eller .sha256 kvar
* ett fel när zippen skrivs, eller en mapp efter --ut som inte går att skapa, ger exitkod 2
* genomsökningen söker i proven efter ett påhittat namn i stället för namnen på datorn som kör dem
"""
from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent

import frys  # noqa: E402
import gor_release as gr  # noqa: E402
import sha256sums  # noqa: E402
from test_sok_igenom import pnr  # noqa: E402

TOPP = "maskeringstest-pdf-word-1.0/"
HJUL = b"ett hjul"
PACKAS = [".gitignore", "README.md", "bygg/x.py", "kontroll/kontrollera.py", "kontroll/requirements.txt",
          "kontroll/wheels/ett-1.0-py3-none-any.whl"]


def git(rot: Path, *argument: str) -> str:
    miljo = {**os.environ, "GIT_AUTHOR_DATE": "2026-12-10T12:00:00+00:00",
             "GIT_COMMITTER_DATE": "2026-12-10T12:00:00+00:00"}
    return subprocess.run(["git", "-C", str(rot), "-c", "user.name=Prov", "-c", "user.email=prov@example.org",
                           "-c", "core.autocrlf=false", *argument], capture_output=True, text=True, check=True,
                          env=miljo).stdout


def skriv(rot: Path, namn: str, innehall: str | bytes) -> None:
    fil = rot / namn
    fil.parent.mkdir(parents=True, exist_ok=True)
    if isinstance(innehall, bytes):
        fil.write_bytes(innehall)
    else:
        fil.write_text(innehall, encoding="utf-8", newline="\n")


def checka_in(rot: Path, meddelande: str = "ändring") -> None:
    """Som i repot: nya filer läggs till i git, SHA256SUMS skrivs om (för git-filerna) och allt checkas in."""
    git(rot, "add", "-A")
    sha256sums.main([str(rot)])
    git(rot, "add", "-A")
    git(rot, "commit", "-q", "-m", meddelande)


@pytest.fixture
def repo(tmp_path) -> Path:
    rot = tmp_path / "repo"
    rot.mkdir()
    git(rot, "init", "-q")
    skriv(rot, ".gitignore", "kontroll/wheels/\ndist/\nbygg/ca/\n.venv/\n__pycache__/\n.lokalt/\n")
    skriv(rot, "README.md", "# Paket\n")
    skriv(rot, "bygg/x.py", "print('x')\n")
    skriv(rot, "kontroll/kontrollera.py", "print('kontroll')\n")
    skriv(rot, "kontroll/requirements.txt", f"ett==1.0 \\\n    --hash=sha256:{hashlib.sha256(HJUL).hexdigest()}\n")
    skriv(rot, "kontroll/wheels/ett-1.0-py3-none-any.whl", HJUL)
    skriv(rot, ".venv/pyvenv.cfg", "x")
    skriv(rot, "bygg/__pycache__/x.cpython-312.pyc", b"\x00")
    skriv(rot, "dist/gammal.zip", b"PK")
    # Incheckat av misstag: följer ändå inte med.
    skriv(rot, "bygg/ca/nyckel.pem", "hemlig")
    skriv(rot, ".lokalt/logg.md", "internt")            # mappar som börjar med punkt, som verktyg gör:
    skriv(rot, ".vscode/settings.json", "{}")          # en ignorerad och en som inte står i .gitignore
    git(rot, "add", "-A")
    git(rot, "add", "-f", "bygg/ca/nyckel.pem", ".lokalt/logg.md")
    checka_in(rot, "start")
    return rot


@pytest.fixture(autouse=True)
def datorns_namn(monkeypatch):
    """gor_release söker efter namnen på datorn som bygger (användaren, datorn, git, Office). I proven
    är det ett påhittat namn: ett kort namn hos den som kör proven, eller ett med bara bokstäverna
    a–f, kunde annars råka stå i zip-filens komprimerade byte och ge ett falsklarm."""
    monkeypatch.setattr(gr.sok_igenom, "namn_ur_miljon", lambda rot: ["Provskapare"])


def bygg(rot: Path, ut: Path, *flaggor: str) -> int:
    return gr.main(["--ut", str(ut), *flaggor], rot=rot)


def test_filerna_som_packas(repo):
    assert gr.filer_att_packa(repo) == PACKAS


def test_zippen_och_sha256(repo, tmp_path):
    ut = tmp_path / "dist"
    assert bygg(repo, ut) == 0
    zipfil = ut / "maskeringstest-pdf-word-1.0.zip"
    with zipfile.ZipFile(zipfil) as z:
        namn = z.namelist()
        assert namn == sorted(namn)
        assert sorted(namn) == sorted([TOPP + f for f in PACKAS] + [TOPP + "SHA256SUMS"])
        summor = z.read(TOPP + "SHA256SUMS").decode("utf-8").splitlines()
        assert summor == [f"{hashlib.sha256(z.read(TOPP + f)).hexdigest()}  {f}" for f in PACKAS]
        assert z.read(TOPP + "kontroll/wheels/ett-1.0-py3-none-any.whl") == HJUL
        assert z.comment.decode("utf-8") == "maskeringstest-pdf-word-1.0"     # ingen git-commit
        z.extractall(tmp_path / "uppackad")
    assert sha256sums.kontrollera(tmp_path / "uppackad" / TOPP.rstrip("/")) == []
    data = zipfil.read_bytes()
    assert (ut / "maskeringstest-pdf-word-1.0.zip.sha256").read_text(encoding="utf-8") == \
        f"{hashlib.sha256(data).hexdigest()}  maskeringstest-pdf-word-1.0.zip\n"


def test_zippen_ar_reproducerbar(repo, tmp_path):
    assert bygg(repo, tmp_path / "a") == 0
    for fil in repo.rglob("*"):
        if fil.is_file() and ".git" not in fil.parts:
            os.utime(fil, (1_900_000_000, 1_900_000_000))
    assert bygg(repo, tmp_path / "b") == 0
    a = (tmp_path / "a" / "maskeringstest-pdf-word-1.0.zip").read_bytes()
    assert a == (tmp_path / "b" / "maskeringstest-pdf-word-1.0.zip").read_bytes()
    with zipfile.ZipFile(tmp_path / "a" / "maskeringstest-pdf-word-1.0.zip") as z:
        for info in z.infolist():
            assert info.date_time == (2026, 12, 10, 12, 0, 0)
            assert info.compress_type == zipfile.ZIP_DEFLATED
            assert info.external_attr == 0o100644 << 16 and info.create_system == 3


def inget_i(ut: Path) -> bool:
    return not ut.exists() or not any(ut.iterdir())


def test_vagrar_det_som_inte_ar_incheckat(repo, tmp_path):
    skriv(repo, "README.md", "# Paket, ändrad\n")
    assert bygg(repo, tmp_path / "a") != 0 and inget_i(tmp_path / "a")
    git(repo, "checkout", "--", "README.md")
    skriv(repo, "ny.txt", "inte tillagd")
    assert bygg(repo, tmp_path / "b") != 0 and inget_i(tmp_path / "b")
    # --utkast: för att pröva zippen före commit. Zippen säger att den inte är incheckad.
    (repo / "ny.txt").unlink()
    skriv(repo, "README.md", "# Paket, ändrad\n")
    sha256sums.main([str(repo)])
    assert bygg(repo, tmp_path / "c", "--utkast") == 0
    with zipfile.ZipFile(tmp_path / "c" / "maskeringstest-pdf-word-1.0.zip") as z:
        assert "inte är incheckade" in z.comment.decode("utf-8")
        assert z.read(TOPP + "README.md") == "# Paket, ändrad\n".encode("utf-8")


def test_vagrar_fel_sha256sums_och_wheels(repo, tmp_path):
    skriv(repo, "README.md", "# Paket 2\n")
    git(repo, "commit", "-q", "-am", "utan SHA256SUMS")
    assert bygg(repo, tmp_path / "a") != 0 and inget_i(tmp_path / "a")
    checka_in(repo)
    skriv(repo, "kontroll/wheels/ett-1.0-py3-none-any.whl", b"ett annat hjul")
    assert bygg(repo, tmp_path / "b") != 0 and inget_i(tmp_path / "b")


@pytest.mark.parametrize("innehall", [lambda: f"Sökande {pnr()}\n", lambda: "Mall: C:\\" + "Users\\nagon\\x.dotm\n",
                                      lambda: "Sparad av PROVSKAPARE\n"],
                         ids=["personnummer", "sokvag", "namn"])
def test_vagrar_nar_genomsokningen_hittar_nagot(repo, tmp_path, innehall, capsys, monkeypatch):
    # Namnen ur miljön på datorn som bygger, här ett påhittat (sok_igenom.namn_ur_miljon läser
    # användarens, datorns, gits och Offices namn).
    monkeypatch.setattr(gr.sok_igenom, "namn_ur_miljon", lambda rot: ["Provskapare"])
    skriv(repo, "bygg/brev.txt", innehall())
    checka_in(repo)
    assert gr.forkontroller(repo, utkast=False) == []          # det är genomsökningen som stoppar
    assert bygg(repo, tmp_path / "dist") == 1 and inget_i(tmp_path / "dist")
    assert "genomsökningen" in capsys.readouterr().err


def test_vagrar_nar_sidornas_text_i_pdf_inte_lases(repo, tmp_path, monkeypatch, capsys):
    """Utan pypdfium2 (eller när pdfium inte kan öppna en PDF-fil) söks inte sidornas text, och den är
    i PDF-filerna från Word den enda vägen till texten (glyferna står som hexkoder). Då ingen zip-fil."""
    from reportlab.pdfgen import canvas
    fil = repo / "bygg" / "brev.pdf"
    c = canvas.Canvas(str(fil))
    c.drawString(72, 720, "Testfil")
    c.save()
    checka_in(repo)
    monkeypatch.setitem(sys.modules, "pypdfium2", None)        # import pypdfium2 ger ImportError
    assert bygg(repo, tmp_path / "dist") == 1 and inget_i(tmp_path / "dist")
    assert "pypdfium2 saknas" in capsys.readouterr().err


def test_vagrar_nar_fallen_inte_stammer_med_fryst(repo, tmp_path, capsys):
    facit = {"version": "1", "fall": {f"{i:02d}": {"fil": f"{i:02d}_fall.pdf", "varden": []} for i in range(1, 20)}}
    skriv(repo, "kontroll/facit.json", json.dumps(facit))
    for i in range(1, 20):
        skriv(repo, f"original/{i:02d}_fall.pdf", f"fall {i}\n")
    skriv(repo, "original/LICENSE", "CC0\n")
    checka_in(repo, "fallen")
    frys.frys(repo, "2026-12-10")
    checka_in(repo, "fryst")
    assert bygg(repo, tmp_path / "a") == 0
    skriv(repo, "original/01_fall.pdf", "ändrad\n")
    checka_in(repo, "ändrat fall")
    assert bygg(repo, tmp_path / "b") == 1 and inget_i(tmp_path / "b")
    assert "FRYST.txt: original/01_fall.pdf är ändrad" in capsys.readouterr().err


def test_vagrar_nar_kontrollen_inte_ger_referensens_rapporter(repo, tmp_path, capsys):
    """Före paketeringen körs provet som kör kontrollen igen på varje mapp i referens/ och jämför med
    mappens rapport.json (bygg/test/test_referens.py). Går det inte igenom blir det ingen zip-fil.
    Här står ett litet prov med samma namn i stället för det riktiga."""
    skriv(repo, "referens/a/rapport.json", "{}\n")
    prov = "bygg/test/test_referens.py"
    skriv(repo, prov, "def test_kontrollen_ger_referensens_rapport():\n    assert 1 == 2\n")
    checka_in(repo)
    assert bygg(repo, tmp_path / "a") == 1 and inget_i(tmp_path / "a")
    assert "referens" in capsys.readouterr().err
    skriv(repo, prov, "def test_kontrollen_ger_referensens_rapport():\n    assert 1 == 1\n")
    checka_in(repo)
    assert bygg(repo, tmp_path / "b") == 0


def test_ut_som_inte_gar_att_skriva_ger_exitkod_2(repo, tmp_path, capsys):
    """Går mappen efter --ut inte att skapa (här ligger en fil i vägen) blir det exitkod 2 och en rad
    som säger det, inte ett avbrott."""
    hinder = tmp_path / "hinder"
    hinder.write_text("en fil", encoding="utf-8")
    assert bygg(repo, hinder / "dist") == 2
    assert "Zippen gick inte att göra" in capsys.readouterr().err


def test_fel_vid_packningen_ger_exitkod_2(repo, tmp_path, monkeypatch, capsys):
    def fel(*argument):
        raise OSError(28, "Disken är full")
    monkeypatch.setattr(gr, "packa", fel)
    assert bygg(repo, tmp_path / "dist") == 2 and inget_i(tmp_path / "dist")
    assert "Disken är full" in capsys.readouterr().err


def test_dist_ignoreras_i_repot():
    assert "dist/" in (REPO / ".gitignore").read_text(encoding="utf-8").splitlines()
