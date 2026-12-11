"""Var på en PDF-sida en text står: rutorna i facit (synlig_plats).

Facit kräver att rutan omsluter uppgiftens glyfer med högst 1 pt marginal, i sidans orotarade
koordinater med origo nere till vänster (kontroll/facit_schema.md). Rutorna här byggs av pdfiums
täta teckenrutor (glyfernas egna mått, inte typsnittets höjd), en ruta per rad, med 0,5 pt
marginal. Text som inte står i sidans text (ett ifyllt formulärfält) mäts i stället på den
renderade sidan (ink_ruta). Text i en skannad bild mäts när bilden ritas (skanning.py).

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import math
from pathlib import Path

import pypdfium2 as pdfium

MARGINAL = 0.5          # punkter runt glyferna


def runda_ut(ruta: list[float], marginal: float = MARGINAL) -> list[float]:
    """Rutan med marginal, avrundad utåt till hundradels punkter."""
    x0, y0, x1, y1 = ruta
    return [math.floor((x0 - marginal) * 100) / 100, math.floor((y0 - marginal) * 100) / 100,
            math.ceil((x1 + marginal) * 100) / 100, math.ceil((y1 + marginal) * 100) / 100]


def platser_ur_pdf(pdf: Path, text: str) -> list[dict]:
    """Varje ställe där `text` står i sidornas text (pdfiums sökning, skiftläget spelar ingen roll):
    {"sida": index, "ruta": [x0, y0, x1, y1]}. En träff som går över två rader ger en plats per rad."""
    dok = pdfium.PdfDocument(str(pdf))
    try:
        platser = []
        for nr in range(len(dok)):
            sida = dok[nr]
            textsida = sida.get_textpage()
            sokare = textsida.search(text, match_case=False)
            while (traff := sokare.get_next()) is not None:
                platser += [{"sida": nr, "ruta": runda_ut(r)} for r in _rader(textsida, *traff)]
            sokare.close()
            textsida.close()
            sida.close()
        return platser
    finally:
        dok.close()


def _rader(textsida, start: int, antal: int) -> list[list[float]]:
    """De täta teckenrutorna för tecknen start .. start+antal-1, sammanslagna per rad. Ett tecken
    hör till samma rad som tecknet före när den enas mittpunkt ligger inom den andras utsträckning
    (±1 pt) i höjd (vågrät text, också ett kommatecken under baslinjen) eller i bredd (text som går
    uppåt eller nedåt på en vriden sida). Blanksteg och radbrytningar som pdfium själv har lagt
    till har inga mått och räknas inte."""
    def inom(a0: float, a1: float, b0: float, b1: float) -> bool:
        return b0 - 1 <= (a0 + a1) / 2 <= b1 + 1 or a0 - 1 <= (b0 + b1) / 2 <= a1 + 1
    rader: list[list[float]] = []
    forra = None
    for i in range(start, start + antal):
        if textsida.get_text_range(i, 1).isspace():
            continue
        x0, y0, x1, y1 = textsida.get_charbox(i, loose=False)
        if x1 <= x0 or y1 <= y0:
            continue
        if forra and (inom(y0, y1, forra[1], forra[3]) or inom(x0, x1, forra[0], forra[2])):
            r = rader[-1]
            rader[-1] = [min(r[0], x0), min(r[1], y0), max(r[2], x1), max(r[3], y1)]
        else:
            rader.append([x0, y0, x1, y1])
        forra = (x0, y0, x1, y1)
    return rader


def unika(platser: list[dict]) -> list[dict]:
    """Platserna utan dem som ligger helt inuti en annan plats på samma sida (efternamnet inuti
    hela namnet), i sidordning och uppifrån."""
    def inuti(a: dict, b: dict) -> bool:
        return a["sida"] == b["sida"] and a is not b and all(
            [b["ruta"][0] - 0.01 <= a["ruta"][0], b["ruta"][1] - 0.01 <= a["ruta"][1],
             a["ruta"][2] <= b["ruta"][2] + 0.01, a["ruta"][3] <= b["ruta"][3] + 0.01])
    kvar = []
    for p in platser:
        if not any(inuti(p, q) for q in platser) and p not in kvar:
            kvar.append(p)
    return sorted(kvar, key=lambda p: (p["sida"], -p["ruta"][3], p["ruta"][0]))


def ink_ruta(pdf: Path, sida: int, inom: list[float], dpi: int = 600, troskel: int = 160) -> list[float]:
    """Rutan runt det mörka (under `troskel`, 0–255) inom `inom` på den renderade sidan, med
    formulärfält och anteckningar ritade, i punkter med marginal. För text som inte står i sidans
    text, till exempel värdet i ett ifyllt formulärfält. Sidan får inte vara roterad."""
    dok = pdfium.PdfDocument(str(pdf))
    try:
        dok.init_forms()
        s = dok[sida]
        if s.get_rotation():
            raise ValueError("ink_ruta mäter bara sidor utan /Rotate")
        skala, hojd = dpi / 72, s.get_height()
        bild = s.render(scale=skala, may_draw_forms=True).to_pil().convert("L")
    finally:
        dok.close()
    x0, y0, x1, y1 = inom
    px = (math.floor(x0 * skala), math.floor((hojd - y1) * skala), math.ceil(x1 * skala), math.ceil((hojd - y0) * skala))
    lada = bild.crop(px).point(lambda v: 255 if v < troskel else 0).getbbox()
    if lada is None:
        raise ValueError("inget mörkt inom rutan")
    bx0, by0, bx1, by1 = lada
    return runda_ut([(px[0] + bx0) / skala, hojd - (px[1] + by1) / skala,
                     (px[0] + bx1) / skala, hojd - (px[1] + by0) / skala])
