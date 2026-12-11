"""Fryser testfilerna och facit: FRYST.txt med datum och SHA-256 för varje fil.

    python bygg/frys.py [--datum ÅÅÅÅ-MM-DD]    fryser: skriver FRYST.txt i paketets rot
    python bygg/frys.py --kontrollera           stämmer filerna fortfarande med FRYST.txt?

Fallen och facit fryses innan Privera eller någon annan lösning körs på dem, så att vem som helst
kan se att de inte har ändrats efteråt. FRYST.txt har:

* datum för frysningen och facits version
* SHA-256 för varje fil i original/ och för kontroll/facit.json, i samma format som sha256sum
  ("<summa>  <sökväg>").

FRYST.txt pekar inte på någon git-commit: den publicerade historiken är inte byggets egen, och en
commit som inte finns där säger ingenting. Frysningen vägrar ändå om något i original/, facit eller
bygg/ inte är incheckat, så att det frysta också är det som checkas in.

Både frysningen och --kontrollera kräver att original/ har exakt fallens filer enligt facit (fallen
01–19) och licensfilen, inget mer och inget mindre: en kvarglömd fil (till exempel en halvt
skriven .ny-fil från bygget), en undermapp eller en fil som saknas stoppar frysningen och ger
felkod vid kontrollen. Undantaget är filer som operativsystemet lägger i en mapp som öppnas
(.DS_Store och ._namn i macOS, Thumbs.db och desktop.ini i Windows): de räknas upp på en egen rad
och är ingen ändring. Finns FRYST.txt redan vägrar frysningen också: en ny frysning är ett eget
beslut (ta bort filen och skriv varför i commiten).

Exitkod: 0 när allt stämmer (eller frysningen är gjord), 1 när något inte stämmer (eller
frysningen vägrades), 2 vid fel i anropet (till exempel att FRYST.txt saknas vid --kontrollera).
Skriptet använder bara Pythons standardbibliotek (och bygg/sha256sums.py, som också gör det).

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import re
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path

from sha256sums import systemfil

REPO = Path(__file__).resolve().parent.parent
FRYST = "FRYST.txt"
ORIGINAL = "original"
FACIT = "kontroll/facit.json"
FALLEN = [f"{i:02d}" for i in range(1, 20)]
ANDRA_FILER = ("LICENSE",)              # filer i original/ som inte är fall: testfilernas licens (CC0)
INCHECKAT = (ORIGINAL, FACIT, "bygg")   # det som måste vara incheckat när filerna fryses
SUMMA = re.compile(r"([0-9a-f]{64})  (\S.*)")


class Avvikelse(Exception):
    """Filerna stämmer inte (med facit, med git eller med FRYST.txt). Exitkod 1."""


@dataclass
class Fryst:
    datum: str
    version: str
    summor: dict[str, str] = field(default_factory=dict)     # sökväg (med /) → SHA-256


def frysta_filer(rot: Path) -> list[str]:
    """Sökvägarna som fryses, relativa paketets rot: filerna i original/ i namnordning och sist
    facit. Kastar Avvikelse om facit inte har fallen 01–19 eller om original/ inte har exakt
    fallens filer och licensfilen."""
    try:
        fall = json.loads((rot / FACIT).read_text(encoding="utf-8"))["fall"]
        filer = {nr: fall[nr]["fil"] for nr in fall}
    except (OSError, ValueError, KeyError, TypeError):
        raise Avvikelse(f"{FACIT} går inte att läsa som facit") from None
    fel = []
    if sorted(filer) != FALLEN:
        fel.append(f"{FACIT} har inte fallen 01–19 (utan {', '.join(sorted(filer)) or 'inga'})")
    fel += [f"fall {nr}: filen {namn} börjar inte med {nr}_" for nr, namn in sorted(filer.items())
            if not str(namn).startswith(nr + "_")]
    vantade = set(filer.values()) | set(ANDRA_FILER)
    mapp = rot / ORIGINAL
    finns = {p.name: p for p in mapp.iterdir() if not systemfil(p.name)} if mapp.is_dir() else {}
    fel += [f"{ORIGINAL}/{namn} hör inte till något fall i facit" for namn in sorted(set(finns) - vantade)]
    fel += [f"{ORIGINAL}/{namn} är inte en fil" for namn in sorted(vantade & set(finns)) if not finns[namn].is_file()]
    fel += [f"{ORIGINAL}/{namn} saknas" for namn in sorted(vantade - set(finns))]
    if fel:
        raise Avvikelse("\n".join(fel))
    return [f"{ORIGINAL}/{namn}" for namn in sorted(vantade)] + [FACIT]


def systemfiler_i_original(rot: Path) -> list[str]:
    """Filer i original/ som operativsystemet har lagt dit (.DS_Store, Thumbs.db ...), sorterade."""
    mapp = rot / ORIGINAL
    return sorted(f"{ORIGINAL}/{p.name}" for p in mapp.iterdir() if systemfil(p.name)) if mapp.is_dir() else []


def summa(fil: Path) -> str:
    return hashlib.sha256(fil.read_bytes()).hexdigest()


def kontrollera_incheckat(rot: Path) -> None:
    """Kastar Avvikelse om något i original/, facit eller bygg/ inte är incheckat (ändrat, nytt eller
    borttaget), eller om git inte går att köra."""
    try:
        svar = subprocess.run(["git", "-C", str(rot), "status", "--porcelain", "--untracked-files=all", "--",
                               *INCHECKAT], capture_output=True, text=True, encoding="utf-8", check=False)
    except OSError:
        raise Avvikelse("git går inte att köra") from None
    if svar.returncode != 0:
        raise Avvikelse(f"git status gick inte: {svar.stderr.strip()}")
    if svar.stdout.strip():
        raise Avvikelse("inte incheckat (checka in först, så att det frysta också är det som checkas in):\n"
                        + svar.stdout.strip())


def fryst_text(fryst: Fryst) -> str:
    rader = ["Testfiler för maskering av PDF och Word: fallen och facit är frysta", "",
             f"Datum: {fryst.datum}",
             f"Facit: version {fryst.version}", "",
             "Fallen och facit frystes innan Privera eller någon annan lösning kördes på dem. Att filerna",
             "stämmer med kontrollsummorna nedan kontrolleras med",
             "",
             "    python bygg/frys.py --kontrollera",
             "",
             "eller genom att jämföra kontrollsummorna med egna (SHA-256, samma format som sha256sum; i",
             "PowerShell: Get-FileHash -Algorithm SHA256). När frysningen gjordes går inte att kontrollera",
             "ur paketet: det är vårt eget besked. README.md säger vad som går att kontrollera.", "",
             "SHA-256:"]
    rader += [f"{s}  {sokvag}" for sokvag, s in fryst.summor.items()]
    return "\n".join(rader) + "\n"


def las_fryst(fil: Path) -> Fryst:
    """FRYST.txt som den skrevs av fryst_text. Kastar OSError om filen inte går att läsa och
    ValueError om den inte har ett datum och en version."""
    text = fil.read_text(encoding="utf-8")
    falt = dict(re.findall(r"^(Datum|Facit): (.+)$", text, re.MULTILINE))
    if not (re.fullmatch(r"\d{4}-\d{2}-\d{2}", falt.get("Datum", ""))
            and re.fullmatch(r"version \S+", falt.get("Facit", ""))):
        raise ValueError(f"{FRYST} saknar datum eller facits version")
    summor = {}
    for rad in text.splitlines():
        if traff := SUMMA.fullmatch(rad):
            summor[traff[2]] = traff[1]
    return Fryst(falt["Datum"], falt["Facit"].split()[1], summor)


def frys(rot: Path, datum: str) -> Fryst:
    """Fryser filerna: skriver FRYST.txt i paketets rot. Kastar Avvikelse när frysningen vägras."""
    if (rot / FRYST).exists():
        raise Avvikelse(f"{FRYST} finns redan. En ny frysning är ett eget beslut: ta bort filen och skriv "
                        "varför i commiten.")
    filer = frysta_filer(rot)
    kontrollera_incheckat(rot)
    version = json.loads((rot / FACIT).read_text(encoding="utf-8")).get("version", "")
    fryst = Fryst(datum, str(version), {sokvag: summa(rot / sokvag) for sokvag in filer})
    (rot / FRYST).write_text(fryst_text(fryst), encoding="utf-8", newline="\n")
    return fryst


def kontrollera(rot: Path, fryst: Fryst) -> list[str]:
    """Det som inte stämmer med FRYST.txt: filer som har ändrats, saknas eller har tillkommit, och
    filer som inte hör till fallen. En tom lista när allt stämmer."""
    fel = []
    try:
        filer = frysta_filer(rot)
    except Avvikelse as avvikelse:
        fel += str(avvikelse).splitlines()
        finns = sorted(f"{ORIGINAL}/{p.name}" for p in (rot / ORIGINAL).iterdir()
                       if not systemfil(p.name)) if (rot / ORIGINAL).is_dir() else []
        filer = finns + ([FACIT] if (rot / FACIT).is_file() else [])
    fel += [f"{sokvag} finns inte i {FRYST}" for sokvag in filer if sokvag not in fryst.summor]
    for sokvag, vantad in fryst.summor.items():
        fil = rot / sokvag
        if not fil.is_file():
            fel.append(f"{sokvag} saknas")
        elif summa(fil) != vantad:
            fel.append(f"{sokvag} är ändrad (SHA-256 stämmer inte)")
    return list(dict.fromkeys(fel))           # samma fel en gång, i ordning


def main(argv: list[str] | None = None, rot: Path = REPO) -> int:
    tolk = argparse.ArgumentParser(prog="frys.py", description="Fryser testfilerna och facit (FRYST.txt), "
                                   "eller kontrollerar att de inte har ändrats sedan frysningen.")
    tolk.add_argument("--kontrollera", action="store_true", help="kontrollera filerna mot FRYST.txt")
    tolk.add_argument("--datum", default=dt.date.today().isoformat(), help="frysningens datum (standard: i dag)")
    arg = tolk.parse_args(argv)
    if arg.kontrollera:
        try:
            fryst = las_fryst(rot / FRYST)
        except (OSError, ValueError) as fel:
            print(f"{FRYST} går inte att läsa: {fel}", file=sys.stderr)
            return 2
        fel = kontrollera(rot, fryst)
        if fel:
            print(f"Stämmer INTE med {FRYST} (fryst {fryst.datum}):")
            print("\n".join(f"  {f}" for f in fel))
        else:
            print(f"OK: {len(fryst.summor)} filer stämmer med {FRYST} (fryst {fryst.datum}).")
        if systemets := systemfiler_i_original(rot):
            print("Filer som operativsystemet har lagt dit räknas inte (de är ingen ändring): "
                  + ", ".join(systemets))
        return 1 if fel else 0
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", arg.datum):
        print("--datum ska skrivas ÅÅÅÅ-MM-DD", file=sys.stderr)
        return 2
    try:
        fryst = frys(rot, arg.datum)
    except Avvikelse as fel:
        print(f"Frysningen vägras:\n{fel}", file=sys.stderr)
        return 1
    print(f"Fryst {fryst.datum}: {len(fryst.summor)} filer. Se {FRYST}.")
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    sys.exit(main())
