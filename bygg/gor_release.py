"""Gör release-zippen: dist/maskeringstest-pdf-word-1.0.zip och dist/maskeringstest-pdf-word-1.0.zip.sha256.

    python bygg/gor_release.py [--ut dist] [--utkast]

Zippen har en toppmapp, maskeringstest-pdf-word-1.0/, med

* filerna som git har (git ls-files), så som de står i arbetskopian
* kontroll/wheels/ (paketen för installation utan nät, som inte checkas in i git)
* SHA256SUMS, gjord för just det som packas: git-filerna och kontroll/wheels/ (repots egen
  SHA256SUMS gäller bara git-filerna och följer inte med)

och aldrig något i en mapp vars namn börjar med punkt (.git, .venv, .pytest_cache och andra verktygs
egna mappar), i dist, __pycache__ eller bygg/ca (signeringsnycklarna för fall 06), inte heller om något
av det har checkats in av misstag (bygg/sha256sums.py avgör vad som hör till paketet).

Innan zippen görs prövas att allt är incheckat (annars --utkast), att testfilerna och facit stämmer
med FRYST.txt (bygg/frys.py), att SHA256SUMS i repot stämmer (bygg/sha256sums.py), att
kontroll/wheels/ stämmer med kontroll/requirements.txt (bygg/ladda_ner_wheels.py) och att kontrollen
i paketet, körd igen på varje mapp i referens/, ger det som står i mappens rapport.json (provet
test_kontrollen_ger_referensens_rapport i bygg/test/test_referens.py, med pytest; det tar några
minuter med Tesseract, som tas där proven tar den). Efteråt packas
zippen upp i en tillfällig mapp och prövas mot sin SHA256SUMS, och den genomsöks med
bygg/sok_igenom.py: personnummer som inte är testnummer, skaparens namn (namnen på den dator som
bygger: användaren, hemmappen, datorn, git och Office) och sökvägar under Users. Kunde
genomsökningen inte läsa sidornas text i en PDF-fil (pypdfium2 saknas, eller pdfium kan inte öppna
filen) görs ingen zip: i PDF-filerna från Word är sidornas text den enda vägen till texten. Stämmer
något inte tas zippen bort, och ingen .sha256 skrivs.

Zippen är reproducerbar: två körningar på samma commit med samma kontroll/wheels/ ger samma byte med
samma Python (samma zlib). Posterna står i sorterad ordning, och varje post har commitens tid (UTC) och
samma attribut (vanlig fil, 0644). Zippens kommentar är paketets namn och pekar inte på någon git-commit:
den publicerade historiken är inte byggets egen (som för FRYST.txt, se bygg/frys.py). Commiten skrivs
bara på skärmen, för den som bygger.

--utkast tillåter ändringar som inte är incheckade, för att pröva zippen före en commit. Kommentaren
säger det då.

Exitkod 0 när zippen är gjord, 1 när en kontroll eller genomsökningen inte stämmer, 2 vid fel i
anropet eller när repot eller zippen inte går att läsa eller skriva (också när mappen efter --ut inte
går att skapa). Skriptet publicerar ingenting. Kräver packaging (för bygg/ladda_ner_wheels.py),
pypdfium2 (för genomsökningen av PDF-filernas sidor) och pytest (för provet av referens/), alltså
byggets miljö (requirements-lock.txt). MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import frys
import ladda_ner_wheels
import sha256sums
import sok_igenom

REPO = Path(__file__).resolve().parents[1]
NAMN = "maskeringstest-pdf-word-1.0"
ZIP = NAMN + ".zip"
WHEELS = "kontroll/wheels"
ATTRIBUT = 0o100644 << 16                        # vanlig fil, rw-r--r--
UNIX = 3
REFERENSPROV = "bygg/test/test_referens.py::test_kontrollen_ger_referensens_rapport"


def git(rot: Path, *argument: str) -> str:
    return subprocess.run(["git", "-C", str(rot), *argument], capture_output=True, text=True, encoding="utf-8",
                          check=True).stdout


def filer_att_packa(rot: Path) -> list[str]:
    """Sökvägarna (relativa, med /) som packas, utom SHA256SUMS, sorterade."""
    filer = sha256sums.git_filer(rot)
    if filer is None:
        raise ValueError(f"{rot} är inte roten i ett git-repo")
    hjul = rot / WHEELS
    if hjul.is_dir():
        filer += [f"{WHEELS}/{p.name}" for p in hjul.iterdir() if p.is_file()]
    return sorted({f for f in filer if sha256sums.hor_till_paketet(f)})


def forkontroller(rot: Path, utkast: bool) -> list[str]:
    """Det som hindrar en release, tom lista om inget gör det."""
    fel = []
    andrat = git(rot, "status", "--porcelain", "--untracked-files=all").strip()
    if andrat and not utkast:
        fel.append("Det finns ändringar som inte är incheckade (checka in, eller använd --utkast):\n" + andrat)
    if (rot / frys.FRYST).is_file() or (rot / frys.ORIGINAL).is_dir():
        try:
            fel += [f"{frys.FRYST}: {f}" for f in frys.kontrollera(rot, frys.las_fryst(rot / frys.FRYST))]
        except (OSError, ValueError) as e:
            fel.append(f"{frys.FRYST} går inte att läsa: {e}")
    fel += [f"{sha256sums.FILNAMN}: {f} (kör python bygg/sha256sums.py)" for f in sha256sums.kontrollera(rot)]
    krav, hjul = rot / "kontroll" / "requirements.txt", rot / WHEELS
    if not hjul.is_dir():
        fel.append(f"{WHEELS}/ saknas (kör python bygg/ladda_ner_wheels.py)")
    else:
        fel += [f"{WHEELS}/: {f}" for f in ladda_ner_wheels.kontrollera(krav, hjul)]
    if (rot / "referens").is_dir():
        fel += referensprovet(rot)
    return fel


def referensprovet(rot: Path) -> list[str]:
    """Kör provet som kör kontrollen i paketet igen på varje mapp i referens/ och jämför utfallen,
    övermaskeringen, den sökbara texten och den positiva kontrollen med mappens rapport.json. Ett tomt
    svar när provet går igenom. pytest skriver inget i repot (-B, ingen cache)."""
    fil = rot / REFERENSPROV.split("::", 1)[0]
    if not fil.is_file():
        return [f"referens/: {fil.relative_to(rot).as_posix()} saknas, så kontrollen kan inte prövas mot rapporterna"]
    print("Kontrollen körs igen på referens/ och jämförs med rapporterna (några minuter med Tesseract) ...",
          flush=True)
    kommando = [sys.executable, "-B", "-m", "pytest", "-p", "no:cacheprovider", "-W", "error", "-q", REFERENSPROV]
    try:
        svar = subprocess.run(kommando, cwd=rot, capture_output=True, text=True, encoding="utf-8",
                              errors="replace", check=False)
    except OSError as e:
        return [f"referens/: provet gick inte att köra ({e})"]
    if svar.returncode != 0:
        sista = (svar.stdout.strip().splitlines() or [svar.stderr.strip()])[-1]
        return [f"referens/: kontrollen ger inte det som står i rapporterna ({REFERENSPROV}, exitkod "
                f"{svar.returncode}: {sista})"]
    return []


def packa(rot: Path, filer: list[str], zipfil: Path, tid: tuple, kommentar: str) -> None:
    """Skriver zippen: filerna och en SHA256SUMS för dem, under toppmappen, med fasta tider och attribut."""
    poster = {f: (rot / f).read_bytes() for f in filer}
    summor = "".join(f"{hashlib.sha256(data).hexdigest()}  {f}\n" for f, data in poster.items())
    poster[sha256sums.FILNAMN] = summor.encode("utf-8")
    with zipfile.ZipFile(zipfil, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as arkiv:
        for namn in sorted(poster, key=lambda n: f"{NAMN}/{n}"):
            info = zipfile.ZipInfo(f"{NAMN}/{namn}", date_time=tid)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.create_system = UNIX
            info.external_attr = ATTRIBUT
            arkiv.writestr(info, poster[namn], compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
        arkiv.comment = kommentar.encode("utf-8")


def efterkontroller(rot: Path, zipfil: Path) -> tuple[list[str], sok_igenom.Sokning]:
    """Zippen uppackad mot sin SHA256SUMS, och genomsökningen av zippen med namnen på datorn som
    bygger. Att genomsökningen inte kunde läsa sidornas text i en PDF-fil är också ett fel."""
    fel = []
    with tempfile.TemporaryDirectory(prefix="maskeringstest-release-") as tmp:
        with zipfile.ZipFile(zipfil) as arkiv:
            arkiv.extractall(tmp)
        fel += [f"uppackad: {f}" for f in sha256sums.kontrollera(Path(tmp) / NAMN)]
    sokning = sok_igenom.Sokning(sok_igenom.tillatna_nummer(rot), namn=sok_igenom.namn_ur_miljon(rot))
    sokning.sok_zipfil(zipfil, ZIP)
    fel += [f"genomsökningen: {orsak}, {antal} st" for orsak, antal in sorted(sokning.ej_lasta.items())
            if orsak.startswith("sidans text i PDF")]
    return fel, sokning


def main(argv: list[str] | None = None, rot: Path = REPO) -> int:
    tolk = argparse.ArgumentParser(prog="gor_release.py", description=f"Gör {ZIP} och {ZIP}.sha256.")
    tolk.add_argument("--ut", default=str(rot / "dist"), help="mappen för zippen (standard: dist/)")
    tolk.add_argument("--utkast", action="store_true", help="tillåt ändringar som inte är incheckade")
    arg = tolk.parse_args(argv)
    ut = Path(arg.ut)
    try:
        fel = forkontroller(rot, arg.utkast)
        filer = filer_att_packa(rot)
        commit = git(rot, "rev-parse", "HEAD").strip()
        sekund = int(git(rot, "log", "-1", "--format=%ct", "HEAD").strip())
        incheckat = not git(rot, "status", "--porcelain", "--untracked-files=all").strip()
    except (subprocess.CalledProcessError, OSError, ValueError) as e:
        print(f"Går inte att läsa repot: {e}", file=sys.stderr)
        return 2
    if fel:
        print("Ingen release:\n" + "\n".join(f"  {f}" for f in fel), file=sys.stderr)
        return 1
    tid = dt.datetime.fromtimestamp(sekund, dt.timezone.utc).timetuple()[:6]
    kommentar = NAMN + ("" if incheckat else ", med ändringar som inte är incheckade")
    zipfil, summafil, tillfallig = ut / ZIP, ut / (ZIP + ".sha256"), ut / (ZIP + ".ny")
    try:
        ut.mkdir(parents=True, exist_ok=True)
        summafil.unlink(missing_ok=True)        # en gammal release får inte bli kvar om den nya inte går igenom
        zipfil.unlink(missing_ok=True)
        packa(rot, filer, tillfallig, tid, kommentar)
        fel, sokning = efterkontroller(rot, tillfallig)
        sok_igenom.skriv_rapport(sokning, [zipfil])
        fel += [f"genomsökningen: {t.regel} i {t.kalla}" for t in sokning.fel()]
        if fel:
            print("\nIngen release:\n" + "\n".join(f"  {f}" for f in fel), file=sys.stderr)
            return 1
        tillfallig.replace(zipfil)
        summa = hashlib.sha256(zipfil.read_bytes()).hexdigest()
        summafil.write_text(f"{summa}  {ZIP}\n", encoding="utf-8", newline="\n")
        with zipfile.ZipFile(zipfil) as arkiv:
            uppackat = sum(i.file_size for i in arkiv.infolist())
    except (OSError, zipfile.BadZipFile) as e:
        print(f"Zippen gick inte att göra: {e}", file=sys.stderr)
        if ut.is_dir():                         # ingen halv release: varken zip eller .sha256
            for fil in (zipfil, summafil):
                fil.unlink(missing_ok=True)
        return 2
    finally:
        if ut.is_dir():
            tillfallig.unlink(missing_ok=True)
            if not any(ut.iterdir()):
                ut.rmdir()
    print(f"\n{zipfil}: {len(filer) + 1} filer, {zipfil.stat().st_size:,} byte packat, {uppackat:,} byte uppackat."
          f"\nSHA-256 {summa}\nKommentar: {kommentar}\nGjord ur git-commit {commit} (står inte i zip-filen).")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    sys.exit(main())
