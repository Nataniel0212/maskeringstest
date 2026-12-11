"""Bygger testfilerna i original/ och facit i kontroll/facit.json.

    python bygg/bygg_alla.py [--bara 01,02] [--original MAPP] [--facit FIL]

Utan --bara byggs alla fall och facit skrivs om från början. Med --bara byggs bara de valda
fallen, och deras poster byts ut i facit; övriga fall i facit står kvar. Mellanfiler (bilder, HTML,
Edges profil) läggs i en tillfällig mapp som tas bort efteråt. Engångsnycklarna för fall 06
skapas om i bygg/ca/ (gitignorerad).

Varje fall byggs i den tillfälliga mappen. Först när fallet har lyckats flyttas filen in i original/
(en äldre fil för fallet tas bort då) och posten skrivs i facit. Går ett fall fel står dess gamla
fil och post kvar, så att original/ och facit alltid hör ihop.

Kräver Windows med Word 16 (fall 01, 08 och 15 och Word-fallen 11, 12, 13, 14 och 17) och Microsoft
Edge (fall 16); se requirements-bygg.txt.

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
import time
from pathlib import Path

BYGG = Path(__file__).resolve().parent
if str(BYGG) not in sys.path:
    sys.path.insert(0, str(BYGG))

import pdf_fall  # noqa: E402
import word_fall  # noqa: E402

REPO = BYGG.parent
VERSION = "1.0"


def alla_fall() -> dict:
    """Fallnummer → byggfunktion, i nummerordning: PDF-fallen och Word-fallen."""
    fall = {**pdf_fall.FALL, **word_fall.FALL}
    return dict(sorted(fall.items()))


def skriv_facit(fil: Path, facit: dict) -> None:
    """UTF-8 utan BOM, LF, fallen i nummerordning."""
    facit["fall"] = dict(sorted(facit["fall"].items()))
    fil.parent.mkdir(parents=True, exist_ok=True)
    fil.write_text(json.dumps(facit, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")


def flytta_in(ny: Path, original: Path, nr: str) -> None:
    """Flyttar det färdiga bygget till original/ och tar bort en äldre fil för fallet, kanske med
    ett annat namn. Filen kopieras först bredvid målet och byter sedan namn, så att original/ aldrig
    har en halvt skriven fil. En äldre fil tas bort först när den nya är på plats, och går något
    steg fel tas den tillfälliga kopian bort: original/ får aldrig en lös .ny-fil (som annars
    skulle frysas med)."""
    if not ny.is_file():
        raise RuntimeError(f"fall {nr} skrev ingen fil {ny.name}")
    mal = original / ny.name
    tillfallig = original / f".{ny.name}.ny"
    try:
        shutil.copyfile(ny, tillfallig)
        os.replace(tillfallig, mal)
    except BaseException:
        tillfallig.unlink(missing_ok=True)
        raise
    for gammal in original.glob(f"{nr}_*"):
        if gammal.name != ny.name:
            gammal.unlink()


def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(description="Bygger testfilerna och facit.")
    tolk.add_argument("--bara", help="kommaseparerade fallnummer, t.ex. 01,02")
    tolk.add_argument("--original", default=str(REPO / "original"), help="mappen för testfilerna")
    tolk.add_argument("--facit", default=str(REPO / "kontroll" / "facit.json"), help="facit-filen")
    arg = tolk.parse_args(argv)
    fall = alla_fall()
    valda = [n.strip().zfill(2) for n in arg.bara.split(",")] if arg.bara else list(fall)
    okanda = [n for n in valda if n not in fall]
    if okanda:
        print(f"okänt fall: {', '.join(okanda)} (finns: {', '.join(fall)})", file=sys.stderr)
        return 2
    original, facit_fil = Path(arg.original), Path(arg.facit)
    original.mkdir(parents=True, exist_ok=True)
    # Posterna byts ut en i taget, i takt med filerna; facit skrivs efter varje fall som har lyckats.
    facit = json.loads(facit_fil.read_text(encoding="utf-8")) if facit_fil.is_file() else {}
    facit = {"version": VERSION, "fall": facit.get("fall", {})}
    with tempfile.TemporaryDirectory(prefix="maskeringstest-bygg-") as tmp:
        for nr in valda:
            start = time.monotonic()
            ut, arbete = Path(tmp) / nr / "ut", Path(tmp) / nr / "arbete"
            ut.mkdir(parents=True)
            arbete.mkdir()
            post = fall[nr](ut, arbete)
            flytta_in(ut / post["fil"], original, nr)
            facit["fall"][nr] = post
            skriv_facit(facit_fil, facit)
            print(f"{nr}  {post['fil']}  ({time.monotonic() - start:.1f} s)")
    if not arg.bara:                                    # alla fall byggda: facit har bara dem
        facit["fall"] = {nr: facit["fall"][nr] for nr in valda}
        skriv_facit(facit_fil, facit)
    print(f"facit: {facit_fil} ({len(facit['fall'])} fall)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
