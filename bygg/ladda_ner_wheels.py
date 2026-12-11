"""Hämtar de färdiga paketen (wheels) som gör att kontrollen går att installera utan nät.

    python bygg/ladda_ner_wheels.py [--ut kontroll/wheels]
    python bygg/ladda_ner_wheels.py --kontrollera [--ut kontroll/wheels]

Utan flagga hämtar skriptet, med pip download, varje paket i kontroll/requirements.txt för
Windows x64 och CPython 3.11, 3.12 och 3.13 till kontroll/wheels/. Bara färdiga paket
(--only-binary=:all:), och pip prövar varje fil mot hasharna i requirements.txt. Mappen följer
med release-zippen, inte med git.

--kontrollera prövar mappen utan nät: för varje paket och varje Python-version ska det finnas en
wheel med rätt version som passar CPython på Windows x64 (en wheel utan inbyggd kod, py3-none-any,
passar alla), varje wheel ska ha en hash som står i requirements.txt och passa minst en av
versionerna, och inga andra filer får ligga där. Exitkod 0 när allt stämmer, annars 1.

Installationen hos IT (utan nät):

    python -m pip install --require-hashes --no-deps --no-index --find-links kontroll/wheels -r kontroll/requirements.txt

Kräver pip och paketet packaging (följer med pip-tools, se requirements-bygg.txt). MIT-licens, se
LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import hashlib
import re
import subprocess
import sys
from pathlib import Path

from packaging.tags import compatible_tags, cpython_tags
from packaging.utils import InvalidWheelFilename, canonicalize_name, parse_wheel_filename

REPO = Path(__file__).resolve().parents[1]
KRAV = REPO / "kontroll" / "requirements.txt"
WHEELS = REPO / "kontroll" / "wheels"
VERSIONER = ("3.11", "3.12", "3.13")
PLATTFORM = "win_amd64"


def las_krav(fil: Path) -> dict[str, tuple[str, set[str]]]:
    """Paketen i en låst requirements-fil: namn (normaliserat) → (version, hashar)."""
    text = fil.read_text(encoding="utf-8").replace("\\\n", " ")
    krav = {}
    for rad in text.splitlines():
        rad = rad.split(" #", 1)[0].strip()
        t = re.match(r"([A-Za-z0-9_.-]+)==(\S+)", rad)
        if t:
            krav[canonicalize_name(t[1])] = (t[2], set(re.findall(r"--hash=sha256:([0-9a-f]{64})", rad)))
    return krav


def pip_kommando(version: str, krav: Path, ut: Path) -> list[str]:
    """pip download för en Python-version: bara färdiga paket för Windows x64, inga beroenden utöver
    listan (den är redan hel), och varje fil prövad mot hasharna."""
    return [sys.executable, "-m", "pip", "download", "--only-binary=:all:", "--platform", PLATTFORM,
            "--python-version", version, "--implementation", "cp", "--require-hashes", "--no-deps",
            "-r", str(krav), "-d", str(ut)]


def passar(wheel: str, version: str) -> bool:
    """Sant om wheel-filen kan installeras i CPython <version> (vanlig, inte fritrådad) på Windows x64."""
    storre, mindre = (int(d) for d in version.split("."))
    taggar = set(cpython_tags((storre, mindre), platforms=[PLATTFORM]))
    taggar |= set(compatible_tags((storre, mindre), interpreter=f"cp{storre}{mindre}", platforms=[PLATTFORM]))
    return bool(parse_wheel_filename(wheel)[3] & taggar)


def kontrollera(krav_fil: Path, mapp: Path) -> list[str]:
    """Felen i mappen, tom lista om allt stämmer."""
    krav = las_krav(krav_fil)
    fel, hittade = [], {(namn, v): [] for namn in krav for v in VERSIONER}
    for fil in sorted(mapp.iterdir()):
        try:
            namn, version, _, _ = parse_wheel_filename(fil.name)
        except InvalidWheelFilename:
            fel.append(f"{fil.name}: inte en wheel")
            continue
        if namn not in krav or str(version) != krav[namn][0]:
            fel.append(f"{fil.name}: står inte i {krav_fil.name} med den versionen")
            continue
        if hashlib.sha256(fil.read_bytes()).hexdigest() not in krav[namn][1]:
            fel.append(f"{fil.name}: hash som inte står i {krav_fil.name}")
            continue
        passande = [v for v in VERSIONER if passar(fil.name, v)]
        if not passande:
            # Hasharna i requirements.txt gäller alla filer på PyPI, också för Linux och 32 bitar.
            fel.append(f"{fil.name}: passar inte CPython {', '.join(VERSIONER)} på Windows x64")
        for v in passande:
            hittade[(namn, v)].append(fil.name)
    for (namn, v), filer in hittade.items():
        if not filer:
            fel.append(f"{namn}=={krav[namn][0]}: ingen wheel för CPython {v} på Windows x64")
    return fel


def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(description="Hämtar eller kontrollerar kontroll/wheels/.")
    tolk.add_argument("--ut", default=str(WHEELS), help="mappen för paketen (standard: kontroll/wheels)")
    tolk.add_argument("--kontrollera", action="store_true", help="pröva mappen i stället för att hämta")
    arg = tolk.parse_args(argv)
    ut = Path(arg.ut)
    if not arg.kontrollera:
        ut.mkdir(parents=True, exist_ok=True)
        for version in VERSIONER:
            print(f"Hämtar för CPython {version} ...")
            subprocess.run(pip_kommando(version, KRAV, ut), check=True)
    if not ut.is_dir():
        print(f"{ut} finns inte", file=sys.stderr)
        return 1
    fel = kontrollera(KRAV, ut)
    for rad in fel:
        print(rad, file=sys.stderr)
    if fel:
        return 1
    print(f"OK: {len(list(ut.iterdir()))} wheels, varje paket i {KRAV.name} för CPython {', '.join(VERSIONER)} "
          f"på Windows x64.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
