"""Skriver eller kontrollerar SHA256SUMS i paketets rot: en SHA-256-summa per fil i paketet.

    python bygg/sha256sums.py [MAPP]                 skriver MAPP/SHA256SUMS (standard: paketets rot)
    python bygg/sha256sums.py [MAPP] --kontrollera   prövar MAPP mot MAPP/SHA256SUMS

Formatet är detsamma som sha256sum (summa, två blanksteg, sökvägen med /), en rad per fil,
sorterat på sökvägen. På Linux går filen också att pröva med `sha256sum -c SHA256SUMS`; i
PowerShell med Get-FileHash -Algorithm SHA256.

Vilka filer som hör till paketet:
* I ett git-repo: filerna som git har (git ls-files). SHA256SUMS i git-repot gäller alltså det som
  checkas in, och kontroll/wheels/ (som inte checkas in) står inte med, också om mappen finns här.
* Annars (en uppackad release-mapp): alla filer i mappen, också kontroll/wheels/.
Aldrig SHA256SUMS i roten själv, och aldrig något i en mapp vars namn börjar med punkt (.git, .venv,
.pytest_cache och andra verktygs egna mappar; paketet har inga egna sådana mappar, bara filer som
.gitignore), i __pycache__, i dist eller i bygg/ca (signeringsnycklarna för fall 06, som aldrig lämnar
byggdatorn).
Inte heller filer som operativsystemet lägger i en mapp som öppnas: .DS_Store och filer som börjar
med ._ (macOS), Thumbs.db och desktop.ini (Windows).

--kontrollera säger vilka filer som har ändrats, saknas eller har tillkommit, och ger exitkod 1
om något inte stämmer. Operativsystemets filer räknas upp på en egen rad och är ingen avvikelse.
MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import hashlib
import os
import subprocess
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parents[1]
FILNAMN = "SHA256SUMS"
UTESLUTNA_MAPPAR = {"__pycache__", "dist"}             # och varje mapp vars namn börjar med punkt
UTESLUTNA_SOKVAGAR = ("bygg/ca/",)
# Filer som operativsystemet lägger i en mapp när den öppnas (Finder, Utforskaren). De hör inte till
# paketet, och att de finns är ingen ändring av det.
SYSTEMFILER = {".ds_store", "thumbs.db", "desktop.ini"}


def systemfil(sokvag: str) -> bool:
    """Sant för en fil som operativsystemet har lagt dit: .DS_Store, ._namn (macOS), Thumbs.db och
    desktop.ini (Windows, oavsett skiftläge)."""
    namn = sokvag.replace("\\", "/").rsplit("/", 1)[-1]
    return namn.casefold() in SYSTEMFILER or namn.startswith("._")


def utesluten_mapp(namn: str) -> bool:
    """Sant för en mapp som aldrig hör till paketet: namnet börjar med punkt, eller är __pycache__ eller dist."""
    return namn.startswith(".") or namn in UTESLUTNA_MAPPAR


def hor_till_paketet(sokvag: str) -> bool:
    delar = sokvag.split("/")
    return (sokvag != FILNAMN and not any(utesluten_mapp(d) for d in delar[:-1])
            and not sokvag.startswith(UTESLUTNA_SOKVAGAR) and not systemfil(sokvag))


def systemfiler(rot: Path) -> list[str]:
    """Operativsystemets filer i paketets mapp (utom i de uteslutna mapparna), sorterade."""
    ut = []
    for mapp, undermappar, filer in os.walk(rot):
        undermappar[:] = [m for m in undermappar if not utesluten_mapp(m)]
        ut += [(Path(mapp) / f).relative_to(rot).as_posix() for f in filer if systemfil(f)]
    return sorted(ut)


def git_filer(rot: Path) -> list[str] | None:
    """Filerna som git har i rot, eller None om rot inte är roten i ett git-repo."""
    try:
        topp = subprocess.run(["git", "-C", str(rot), "rev-parse", "--show-toplevel"], capture_output=True,
                              text=True, check=True).stdout.strip()
        if Path(topp).resolve() != rot.resolve():
            return None
        lista = subprocess.run(["git", "-C", str(rot), "ls-files", "-z"], capture_output=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        return None
    return [n for n in lista.decode("utf-8").split("\0") if n and (rot / n).is_file()]


def paketets_filer(rot: Path) -> list[str]:
    """Sökvägarna (relativa, med /) till paketets filer, sorterade."""
    filer = git_filer(rot)
    if filer is None:
        filer = [p.relative_to(rot).as_posix() for p in rot.rglob("*") if p.is_file()]
    return sorted({f for f in filer if hor_till_paketet(f)})


def summa(fil: Path) -> str:
    h = hashlib.sha256()
    with fil.open("rb") as f:
        for bit in iter(lambda: f.read(1 << 20), b""):
            h.update(bit)
    return h.hexdigest()


def skriv(rot: Path) -> int:
    filer = paketets_filer(rot)
    rader = [f"{summa(rot / f)}  {f}\n" for f in filer]
    (rot / FILNAMN).write_text("".join(rader), encoding="utf-8", newline="\n")
    return len(rader)


def kontrollera(rot: Path) -> list[str]:
    """Det som inte stämmer, tom lista om allt stämmer."""
    lista = rot / FILNAMN
    if not lista.is_file():
        return [f"{FILNAMN} finns inte"]
    angivna = {}
    for rad in lista.read_text(encoding="utf-8").splitlines():
        if rad.strip():
            h, _, namn = rad.partition("  ")
            angivna[namn] = h
    fel = []
    for namn in paketets_filer(rot):
        if namn not in angivna:
            fel.append(f"{namn}: finns i paketet men inte i {FILNAMN}")
        elif summa(rot / namn) != angivna[namn]:
            fel.append(f"{namn}: ändrad (summan stämmer inte)")
    for namn in angivna:
        if not (rot / namn).is_file():
            fel.append(f"{namn}: står i {FILNAMN} men saknas")
    return fel


def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(description="Skriver eller kontrollerar SHA256SUMS i paketets rot.")
    tolk.add_argument("mapp", nargs="?", default=str(REPO), help="paketets rot (standard: mappen ovanför bygg/)")
    tolk.add_argument("--kontrollera", action="store_true", help="pröva filerna mot SHA256SUMS")
    arg = tolk.parse_args(argv)
    rot = Path(arg.mapp)
    if arg.kontrollera:
        fel = kontrollera(rot)
        for rad in fel:
            print(rad, file=sys.stderr)
        if fel:
            return 1
        print(f"OK: {len(paketets_filer(rot))} filer stämmer med {FILNAMN}.")
        if ignorerade := systemfiler(rot):
            print("Filer som operativsystemet har lagt dit räknas inte (de hör inte till paketet): "
                  + ", ".join(ignorerade))
        return 0
    print(f"{FILNAMN}: {skriv(rot)} filer.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
