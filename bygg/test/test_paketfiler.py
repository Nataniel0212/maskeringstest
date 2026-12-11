"""Prov för filerna som gör att kontrollen går att installera utan nät och att paketet går att
kontrollera: kontroll/requirements.txt, requirements-lock.txt, bygg/ladda_ner_wheels.py,
kontroll/Dockerfile och bygg/sha256sums.py (SHA256SUMS i roten).

* requirements.txt är låst: varje paket med exakt version och minst en hash, samma versioner som
  requirements.in och requirements-dev.txt, och bara kontrollens körberoenden (inte pytest)
* requirements-lock.txt låser hela miljön för bygget och proven, också pip, setuptools och wheel,
  med hashar och samma versioner som de andra kravfilerna
* ladda_ner_wheels.py hämtar med pip download för Windows x64 och CPython 3.11, 3.12 och 3.13, och
  dess kontroll fäller en mapp där en wheel saknas, inte passar eller har fel hash; finns
  kontroll/wheels/ ska den klara kontrollen
* Dockerfile: basbilden låst på version och digest, Tesseract med svenska ur apt, pip med
  --require-hashes, och exemplet skriver rapporten utanför paketet; .dockerignore skickar bara
  kravfilen till bygget
* sha256sums.py skriver en rad per fil i paketet (aldrig i en mapp som börjar med punkt, __pycache__;
  i ett git-repo bara git-filerna, i en release-mapp allt, också kontroll/wheels/), och kontrollen
  fäller en ändrad, saknad eller extra fil; filer som operativsystemet lägger dit (.DS_Store,
  Thumbs.db, desktop.ini, ._namn) räknas upp men är ingen avvikelse; paketets SHA256SUMS stämmer
"""
from __future__ import annotations

import hashlib
import re
import subprocess
import sys
from pathlib import Path

import pytest

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent
KONTROLL = REPO / "kontroll"

import ladda_ner_wheels as lw  # noqa: E402
import sha256sums  # noqa: E402
from packaging.utils import canonicalize_name  # noqa: E402

KONTROLLENS_PAKET = {"pypdf", "pypdfium2", "pillow", "cryptography", "cffi", "pycparser", "asn1crypto", "lxml"}
LAS = REPO / "requirements-lock.txt"


def pins(fil: Path) -> dict[str, str]:
    """name==version ur en requirements-fil (namnen i gemener, kommentarer och flaggor bortsett)."""
    ut = {}
    for rad in fil.read_text(encoding="utf-8").splitlines():
        t = re.match(r"\s*([A-Za-z0-9_.-]+)==([^\s;\\]+)", rad)
        if t:
            ut[t[1].lower().replace("_", "-")] = t[2]
    return ut


# ---------------------------------------------------------------------------
# requirements.txt
# ---------------------------------------------------------------------------

def test_requirements_txt_ar_last_med_hashar():
    krav = lw.las_krav(KONTROLL / "requirements.txt")
    assert set(krav) == KONTROLLENS_PAKET
    for namn, (version, hashar) in krav.items():
        assert re.fullmatch(r"\d+(\.\d+)*", version), namn
        assert hashar and all(re.fullmatch(r"[0-9a-f]{64}", h) for h in hashar), namn
    assert "pytest" not in (KONTROLL / "requirements.txt").read_text(encoding="utf-8")


def test_requirements_samma_versioner_som_in_och_dev():
    txt, inn, dev = (pins(KONTROLL / n) for n in ("requirements.txt", "requirements.in", "requirements-dev.txt"))
    assert inn == txt
    for namn, version in txt.items():
        if namn in dev:
            assert dev[namn] == version, namn
    assert txt["pypdf"] == "7.3.1"


def test_lasfilen_for_bygget_och_proven():
    """requirements-lock.txt är hela miljön för bygget och proven, gjord med pip-compile
    --generate-hashes --allow-unsafe: varje paket med exakt version och hashar, också pip, setuptools
    och wheel (som pip-compile annars lämnar olåsta), och samma versioner som requirements-bygg.txt,
    kontroll/requirements-dev.txt och kontroll/requirements.txt."""
    las = lw.las_krav(LAS)
    for namn, (version, hashar) in las.items():
        assert re.fullmatch(r"\d+(\.\d+)*", version), namn
        assert hashar and all(re.fullmatch(r"[0-9a-f]{64}", h) for h in hashar), namn
    assert {"pip", "setuptools", "wheel", "pytest", "pip-tools", "certifi"} <= set(las)
    assert KONTROLLENS_PAKET <= set(las)
    for fil in (REPO / "requirements-bygg.txt", KONTROLL / "requirements-dev.txt", KONTROLL / "requirements.txt"):
        for namn, version in pins(fil).items():
            assert las[canonicalize_name(namn)][0] == version, (fil.name, namn)
    kommando = [r for r in LAS.read_text(encoding="utf-8").splitlines() if r.startswith("#    pip-compile ")]
    assert len(kommando) == 1, "kommandot som gjorde filen står överst"
    for flagga in ("--allow-unsafe", "--generate-hashes", "requirements-bygg.txt", "kontroll/requirements-dev.txt"):
        assert flagga in kommando[0].split(), flagga


def test_las_krav_laser_fortsattningsrader(tmp_path):
    fil = tmp_path / "krav.txt"
    fil.write_text("# kommentar\nabc==1.2 \\\n    --hash=sha256:" + "a" * 64 + " \\\n    --hash=sha256:"
                   + "b" * 64 + "\n    # via -r x.in\nDef_Gh==3 \\\n    --hash=sha256:" + "c" * 64 + "\n",
                   encoding="utf-8")
    assert lw.las_krav(fil) == {"abc": ("1.2", {"a" * 64, "b" * 64}), "def-gh": ("3", {"c" * 64})}


# ---------------------------------------------------------------------------
# ladda_ner_wheels.py
# ---------------------------------------------------------------------------

def test_pip_kommandot():
    kommando = lw.pip_kommando("3.11", Path("kontroll/requirements.txt"), Path("kontroll/wheels"))
    assert kommando[:4] == [sys.executable, "-m", "pip", "download"]
    for del_ in (["--only-binary=:all:"], ["--platform", "win_amd64"], ["--python-version", "3.11"],
                 ["--implementation", "cp"], ["--require-hashes"], ["--no-deps"],
                 ["-r", str(Path("kontroll/requirements.txt"))], ["-d", str(Path("kontroll/wheels"))]):
        i = kommando.index(del_[0])
        assert kommando[i:i + len(del_)] == del_, del_
    assert lw.VERSIONER == ("3.11", "3.12", "3.13")


@pytest.mark.parametrize("fil, versioner", [
    ("pypdf-7.3.1-py3-none-any.whl", ["3.11", "3.12", "3.13"]),
    ("asn1crypto-1.5.1-py2.py3-none-any.whl", ["3.11", "3.12", "3.13"]),
    ("pypdfium2-5.15.2-py3-none-win_amd64.whl", ["3.11", "3.12", "3.13"]),
    ("cryptography-51.0.1-cp311-abi3-win_amd64.whl", ["3.11", "3.12", "3.13"]),
    ("lxml-6.2.1-cp312-cp312-win_amd64.whl", ["3.12"]),
    ("pillow-13.0.0-cp313-cp313t-win_amd64.whl", []),          # fritrådad: inte vanlig CPython
    ("pillow-13.0.0-cp313-cp313-win32.whl", []),
    ("pillow-13.0.0-cp313-cp313-win_arm64.whl", []),
    ("lxml-6.2.1-cp312-cp312-manylinux_2_28_x86_64.whl", []),
])
def test_passar(fil, versioner):
    assert [v for v in lw.VERSIONER if lw.passar(fil, v)] == versioner


def falsk_wheelmapp(tmp_path: Path) -> tuple[Path, Path]:
    """En mapp med påhittade wheels (bara namnen och innehållet spelar roll) och en kravfil med deras hashar."""
    mapp = tmp_path / "wheels"
    mapp.mkdir()
    filer = {"ett": ["ett-1.0-py3-none-any.whl"],
             "tva": [f"tva-2.0-cp3{v}-cp3{v}-win_amd64.whl" for v in (11, 12, 13)]}
    rader = []
    for namn, namnlista in filer.items():
        version = namnlista[0].split("-")[1]
        rader.append(f"{namn}=={version} \\")
        for i, filnamn in enumerate(namnlista):
            (mapp / filnamn).write_bytes(filnamn.encode())
            h = hashlib.sha256(filnamn.encode()).hexdigest()
            rader.append(f"    --hash=sha256:{h}" + (" \\" if i < len(namnlista) - 1 else ""))
    krav = tmp_path / "requirements.txt"
    krav.write_text("\n".join(rader) + "\n", encoding="utf-8")
    return krav, mapp


def test_kontrollera_godkanner_en_hel_mapp(tmp_path):
    krav, mapp = falsk_wheelmapp(tmp_path)
    assert lw.kontrollera(krav, mapp) == []


def test_kontrollera_faller_saknad_wheel(tmp_path):
    krav, mapp = falsk_wheelmapp(tmp_path)
    (mapp / "tva-2.0-cp313-cp313-win_amd64.whl").unlink()
    fel = lw.kontrollera(krav, mapp)
    assert len(fel) == 1 and "tva==2.0" in fel[0] and "3.13" in fel[0]


def test_kontrollera_faller_fel_hash_och_okand_fil(tmp_path):
    krav, mapp = falsk_wheelmapp(tmp_path)
    (mapp / "ett-1.0-py3-none-any.whl").write_bytes(b"annat innehall")
    (mapp / "tre-1.0-py3-none-any.whl").write_bytes(b"x")
    fel = "\n".join(lw.kontrollera(krav, mapp))
    assert "ett-1.0-py3-none-any.whl" in fel and "hash" in fel
    assert "tre-1.0-py3-none-any.whl" in fel


def test_kontrollera_faller_wheel_med_fel_version(tmp_path):
    krav, mapp = falsk_wheelmapp(tmp_path)
    gammal = mapp / "ett-1.0-py3-none-any.whl"
    gammal.rename(mapp / "ett-0.9-py3-none-any.whl")
    fel = "\n".join(lw.kontrollera(krav, mapp))
    assert "ett==1.0" in fel and "ett-0.9-py3-none-any.whl" in fel


def test_kontrollera_faller_wheel_som_inte_passar_nagon_version(tmp_path):
    """En wheel med rätt namn, version och hash men för en annan plattform (hasharna i
    requirements.txt gäller alla filer på PyPI) ska inte ligga i mappen."""
    krav, mapp = falsk_wheelmapp(tmp_path)
    annan = "tva-2.0-cp312-cp312-manylinux_2_28_x86_64.whl"
    (mapp / annan).write_bytes(annan.encode())
    h = hashlib.sha256(annan.encode()).hexdigest()
    krav.write_text(krav.read_text(encoding="utf-8").replace("tva==2.0 \\\n", f"tva==2.0 \\\n    --hash=sha256:{h} \\\n"),
                    encoding="utf-8")
    fel = lw.kontrollera(krav, mapp)
    assert len(fel) == 1 and annan in fel[0] and "passar inte" in fel[0]


@pytest.mark.skipif(not (KONTROLL / "wheels").is_dir(), reason="kontroll/wheels/ är inte hämtad (följer med zippen)")
def test_paketets_wheels():
    """kontroll/wheels/ har en wheel per paket och Python-version, med rätt hash, och inget annat."""
    assert lw.kontrollera(KONTROLL / "requirements.txt", KONTROLL / "wheels") == []


def test_wheels_checkas_inte_in():
    assert "kontroll/wheels/" in (REPO / ".gitignore").read_text(encoding="utf-8").splitlines()


# ---------------------------------------------------------------------------
# Dockerfile
# ---------------------------------------------------------------------------

def test_dockerfile():
    text = (KONTROLL / "Dockerfile").read_text(encoding="utf-8")
    rader = [r for r in text.splitlines() if r.strip() and not r.lstrip().startswith("#")]
    fran = [r for r in rader if r.upper().startswith("FROM ")]
    assert len(fran) == 1
    bild = fran[0].split()[1]
    assert ":" in bild and not bild.endswith(":latest"), "basbilden ska vara låst"
    assert re.search(r":\d+\.\d+\.\d+-", bild), "basbilden ska ha en exakt Python-version"
    assert re.search(r"@sha256:[0-9a-f]{64}$", bild), "basbilden ska vara låst på sin digest"
    # Exemplet skriver rapporten utanför paketets mapp, som monteras skrivskyddad.
    assert ':/paket:ro"' in text and "--ut /ut" in text and "--ut kontrollrapport" not in text
    assert "tesseract-ocr" in text and "tesseract-ocr-swe" in text and "apt-get" in text
    assert "--require-hashes" in text and "requirements.txt" in text
    assert "kontrollera.py" in text
    # Bygget behöver bara kravfilen; utan .dockerignore skickas hela mappen (.venv, wheels, referens/).
    ignorera = [r.strip() for r in (REPO / ".dockerignore").read_text(encoding="utf-8").splitlines()
                if r.strip() and not r.lstrip().startswith("#")]
    assert ignorera == ["*", "!kontroll/requirements.txt"]
    assert "COPY kontroll/requirements.txt " in text and text.count("COPY ") == 1


# ---------------------------------------------------------------------------
# sha256sums.py
# ---------------------------------------------------------------------------

def litet_paket(rot: Path) -> None:
    for namn, innehall in {"README.md": "a", "original/01_x.pdf": "b", "kontroll/wheels/x-1-py3-none-any.whl": "c",
                           ".git/HEAD": "d", ".venv/pyvenv.cfg": "e", ".lokalt/logg.md": "f",
                           "bygg/__pycache__/x.pyc": "g", ".pytest_cache/v": "h", "dist/zip.zip": "i",
                           "bygg/ca/nyckel.pem": "j", "referens/a/SHA256SUMS": "k", "bygg/.cache/x": "l"}.items():
        fil = rot / namn
        fil.parent.mkdir(parents=True, exist_ok=True)
        fil.write_text(innehall, encoding="utf-8")


def test_sha256sums_tar_med_paketets_filer(tmp_path):
    litet_paket(tmp_path)
    assert sha256sums.paketets_filer(tmp_path) == ["README.md", "kontroll/wheels/x-1-py3-none-any.whl",
                                                   "original/01_x.pdf", "referens/a/SHA256SUMS"]


def test_sha256sums_skriver_och_kontrollerar(tmp_path):
    litet_paket(tmp_path)
    assert sha256sums.main([str(tmp_path)]) == 0
    rader = (tmp_path / "SHA256SUMS").read_bytes().decode("utf-8").splitlines()
    assert rader[0] == f"{hashlib.sha256(b'a').hexdigest()}  README.md"
    assert len(rader) == 4 and b"\r" not in (tmp_path / "SHA256SUMS").read_bytes()
    assert sha256sums.kontrollera(tmp_path) == []
    assert sha256sums.main([str(tmp_path), "--kontrollera"]) == 0


def test_sha256sums_faller_andrad_saknad_och_extra_fil(tmp_path):
    litet_paket(tmp_path)
    sha256sums.main([str(tmp_path)])
    (tmp_path / "README.md").write_text("ändrad", encoding="utf-8")
    (tmp_path / "original" / "01_x.pdf").unlink()
    (tmp_path / "FACIT.md").write_text("ny", encoding="utf-8")
    fel = "\n".join(sha256sums.kontrollera(tmp_path))
    assert "README.md" in fel and "original/01_x.pdf" in fel and "FACIT.md" in fel
    assert sha256sums.main([str(tmp_path), "--kontrollera"]) == 1


SYSTEMFILER = ["original/.DS_Store", "Thumbs.db", "referens/a/desktop.ini", "kontroll/Desktop.ini",
               "original/._01_x.pdf"]


def test_sha256sums_systemfiler_ar_ingen_avvikelse(tmp_path, capsys):
    """Filer som operativsystemet lägger i en mapp som öppnas (.DS_Store och ._-filer i macOS,
    Thumbs.db och desktop.ini i Windows) hör inte till paketet: de skrivs inte i SHA256SUMS, och
    --kontrollera räknar upp dem på en egen rad och går igenom. En annan ny fil fälls fortfarande."""
    litet_paket(tmp_path)
    for namn in SYSTEMFILER:
        (tmp_path / namn).parent.mkdir(parents=True, exist_ok=True)
        (tmp_path / namn).write_bytes(b"systemets egen fil")
    assert sha256sums.main([str(tmp_path)]) == 0
    assert not any(n in (tmp_path / "SHA256SUMS").read_text(encoding="utf-8") for n in SYSTEMFILER)
    assert sha256sums.kontrollera(tmp_path) == []
    capsys.readouterr()
    assert sha256sums.main([str(tmp_path), "--kontrollera"]) == 0
    ut = capsys.readouterr().out
    assert "OK" in ut and "systemet" in ut
    assert all(n in ut for n in SYSTEMFILER), ut
    (tmp_path / "original" / "02_ny.pdf").write_text("ny", encoding="utf-8")
    assert sha256sums.main([str(tmp_path), "--kontrollera"]) == 1


def test_sha256sums_i_git_tar_git_filerna(tmp_path):
    """I ett git-repo räknas bara de filer som git har: inte en kvarglömd rapportmapp och inte
    kontroll/wheels/ (som inte checkas in; den står med i release-mappens SHA256SUMS)."""
    litet_paket(tmp_path)
    (tmp_path / ".git" / "HEAD").unlink()
    subprocess.run(["git", "init", "-q", str(tmp_path)], check=True)
    subprocess.run(["git", "-C", str(tmp_path), "add", "README.md", "original/01_x.pdf"], check=True)
    (tmp_path / "kontrollrapport").mkdir()
    (tmp_path / "kontrollrapport" / "rapport.txt").write_text("x", encoding="utf-8")
    assert sha256sums.paketets_filer(tmp_path) == ["README.md", "original/01_x.pdf"]


def test_arbetskopian_har_radsluten_som_git():
    """SHA256SUMS räknas på filerna här. Den stämmer i en annan klon bara om varje textfil har samma
    radslut här som i git (LF, se .gitattributes); pip-compile skriver till exempel CRLF på Windows."""
    if not (REPO / ".git").exists():
        pytest.skip("paketet är inte ett git-repo (till exempel en uppackad zip-fil)")
    ut = subprocess.run(["git", "-C", str(REPO), "ls-files", "--eol"], capture_output=True, text=True,
                        encoding="utf-8", check=True).stdout
    fel = [r.split("\t")[-1] for r in ut.splitlines() if re.search(r"\bw/(crlf|mixed)\b", r)]
    assert not fel, f"CRLF i arbetskopian (gör om till LF och kör bygg/sha256sums.py): {fel}"


def test_paketets_sha256sums_stammer():
    """SHA256SUMS i roten stämmer med filerna (kör `python bygg/sha256sums.py` efter varje ändring)."""
    assert (REPO / "SHA256SUMS").is_file()
    assert sha256sums.kontrollera(REPO) == []
    namn = [r.split("  ", 1)[1] for r in (REPO / "SHA256SUMS").read_text(encoding="utf-8").splitlines()]
    for maste in ("README.md", "LAS_MIG.pdf", "FACIT.md", "BEROENDEN.md", "LICENSE", "FRYST.txt",
                  "kontroll/kontrollera.py", "kontroll/requirements.txt", "kontroll/Dockerfile",
                  "kontroll/facit.json", "original/LICENSE", "bygg/sha256sums.py", "requirements-lock.txt",
                  ".dockerignore"):
        assert maste in namn, maste
    assert not any(any(d.startswith(".") or d == "__pycache__" for d in n.split("/")[:-1]) for n in namn)
    # Ingen incheckad fil ligger i en mapp som börjar med punkt: regeln tar inte bort något av paketet.
    if (filer := sha256sums.git_filer(REPO)) is not None:
        assert not [f for f in filer if any(d.startswith(".") for d in f.split("/")[:-1])]
