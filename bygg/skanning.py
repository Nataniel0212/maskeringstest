"""Skannade sidor: ett pappersark ritat som en gråskalebild i 300 dpi, så som en skanner lämnar det.

Pappret ritas med ett typsnitt ur Windows (Arial, annars DejaVu Sans), lätt suddigt, med brus och
prickar, och ligger lite snett (`lutning` i grader). `liggande` är en sida som har gått på tvären
genom skannern: bilden lagras vriden ett kvarts varv, och sidan får /Rotate 90 så att läsaren visar
den upprätt (fall 18). Namnteckningar ritas med Bezierkurvor, inte med ett typsnitt (fall 19).

Varje del med en nyckel (en uppgift eller text som ska stå kvar) ritas också ensam på en mask som
vrids exakt som sidan. Maskens yttersta bildpunkter ger delens ruta i den lagrade bilden, med två
bildpunkters marginal (0,5 pt): så får facit täta rutor också när texten ligger snett.

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import io
import math
import os
import random
from dataclasses import dataclass, field
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

DPI = 300
PX = DPI / 72                           # bildpunkter per punkt
A4 = (595.2756, 841.8898)               # punkter
PAPPER = (round(A4[0] * PX), round(A4[1] * PX))     # 2480 × 3508 bildpunkter
PAPPERSFARG, BLACK, BADD = 247, 35, 252     # pappret, svärtan, skannerns lock runt ett snett papper
MARGINAL_PX = 2                         # runt delens yttersta bildpunkter


def typsnitt(fet: bool = False) -> str:
    """Arial ur Windows, annars DejaVu Sans (Windows eller Linux)."""
    fonts = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    for namn in (["arialbd.ttf", "DejaVuSans-Bold.ttf"] if fet else ["arial.ttf", "DejaVuSans.ttf"]):
        for mapp in (fonts, Path("/usr/share/fonts/truetype/dejavu")):
            if (mapp / namn).is_file():
                return str(mapp / namn)
    raise FileNotFoundError("varken Arial eller DejaVu Sans finns")


@dataclass
class Text:
    """En rad på pappret. `delar` är (text, nyckel); en del med nyckel mäts. x och baslinjen i
    punkter från pappersarkets övre vänstra hörn."""
    delar: list[tuple[str, str | None]]
    x: float
    baslinje: float
    storlek: float = 11
    fet: bool = False

    @property
    def text(self) -> str:
        return "".join(d for d, _ in self.delar)


@dataclass
class Namnteckning:
    """En handskriven namnteckning av `namn` ("Förnamn Efternamn", ur varden.py) i rutan (x, y,
    bredd, höjd) i punkter från övre vänstra hörnet."""
    nyckel: str
    namn: str
    x: float
    y: float
    bredd: float
    hojd: float
    fro: int = 1


@dataclass
class Ord:
    """Ett ord för ett osynligt textlager: baslinjens början och slut i den lagrade bilden
    (bildpunkter, y nedåt) och typsnittets storlek i bildpunkter."""
    text: str
    start: tuple[float, float]
    slut: tuple[float, float]
    storlek_px: float


@dataclass
class Skanning:
    bild: Image.Image                                   # så som den lagras (gråskala)
    rutor: dict[str, list[tuple[int, int, int, int]]]   # nyckel → rutor i bildpunkter (x1, y1 exklusiva)
    ord: list[Ord] = field(default_factory=list)
    liggande: bool = False

    def jpeg(self, kvalitet: int = 80) -> bytes:
        ut = io.BytesIO()
        self.bild.save(ut, "JPEG", quality=kvalitet, optimize=True)
        return ut.getvalue()


def skanna(innehall: list[Text | Namnteckning], lutning: float = 0.0, liggande: bool = False,
           fro: int = 1) -> Skanning:
    """Ritar pappret, skannar det (suddigt, snett, brus) och mäter varje del med nyckel."""
    papper = Image.new("L", PAPPER, PAPPERSFARG)
    rita = ImageDraw.Draw(papper)
    masker: list[tuple[str, callable]] = []                 # (nyckel, ritar delen på en mask)
    ord_: list[Ord] = []
    for sak in innehall:
        if isinstance(sak, Namnteckning):
            streck = namnteckning(sak)
            _rita_streck(rita, streck, BLACK + 10)
            masker.append((sak.nyckel, lambda r, s=streck: _rita_streck(r, s, 255)))
            continue
        font = ImageFont.truetype(typsnitt(sak.fet), round(sak.storlek * PX))
        x, y = sak.x * PX, sak.baslinje * PX
        for del_, nyckel in sak.delar:
            rita.text((x, y), del_, font=font, fill=BLACK, anchor="ls")
            if nyckel:
                masker.append((nyckel, lambda r, p=(x, y), d=del_, f=font: r.text(p, d, font=f, fill=255, anchor="ls")))
            x += font.getlength(del_)
        for i, ordet in _ord_i(sak.text):
            ox = sak.x * PX + font.getlength(sak.text[:i])
            ord_.append(Ord(ordet, _flytta((ox, y), lutning, liggande),
                            _flytta((ox + font.getlength(ordet), y), lutning, liggande), font.size))
    bild = _skanna(papper, lutning, liggande, fro)
    rutor: dict[str, list[tuple[int, int, int, int]]] = {}
    for nyckel, ritare in masker:
        mask = Image.new("L", PAPPER, 0)
        ritare(ImageDraw.Draw(mask))
        mask = _vrid(mask, lutning, liggande, fyll=0)
        lada = mask.point(lambda v: 255 if v > 64 else 0).getbbox()
        if lada is None:
            raise ValueError(f"delen {nyckel} syns inte på pappret")
        x0, y0, x1, y1 = lada
        rutor.setdefault(nyckel, []).append((max(0, x0 - MARGINAL_PX), max(0, y0 - MARGINAL_PX),
                                             min(bild.width, x1 + MARGINAL_PX), min(bild.height, y1 + MARGINAL_PX)))
    return Skanning(bild, rutor, ord_, liggande)


def _ord_i(text: str) -> list[tuple[int, str]]:
    ut, i = [], 0
    for ordet in text.split(" "):
        if ordet:
            ut.append((i, ordet))
        i += len(ordet) + 1
    return ut


def _vrid(bild: Image.Image, lutning: float, liggande: bool, fyll: int) -> Image.Image:
    """Samma geometri för sidan och maskerna: snett (moturs, runt mitten), sedan ett kvarts varv
    moturs om sidan gick på tvären genom skannern."""
    if lutning:
        bild = bild.rotate(lutning, resample=Image.Resampling.BICUBIC, fillcolor=fyll)
    return bild.transpose(Image.Transpose.ROTATE_90) if liggande else bild


def _flytta(punkt: tuple[float, float], lutning: float, liggande: bool) -> tuple[float, float]:
    """En punkt på pappret (bildpunkter) i den lagrade bilden, som _vrid flyttar bildpunkterna."""
    cx, cy = PAPPER[0] / 2, PAPPER[1] / 2
    a = math.radians(lutning)
    dx, dy = punkt[0] - cx, punkt[1] - cy
    x, y = cx + dx * math.cos(a) + dy * math.sin(a), cy - dx * math.sin(a) + dy * math.cos(a)
    return (y, PAPPER[0] - x) if liggande else (x, y)


def _skanna(papper: Image.Image, lutning: float, liggande: bool, fro: int) -> Image.Image:
    """Skannerns spår: lätt suddiga kanter, pappret snett på glaset, brus och enstaka prickar."""
    bild = papper.filter(ImageFilter.GaussianBlur(0.7))
    if lutning:
        bild = bild.rotate(lutning, resample=Image.Resampling.BICUBIC, fillcolor=BADD)
    slump = random.Random(fro)
    sida = 509                                             # brusrutan (ett primtal, så att mönstret inte syns)
    brus = Image.frombytes("L", (sida, sida), bytes(
        max(0, min(255, round(128 + slump.gauss(0, 2.5)))) for _ in range(sida * sida)))
    lager = Image.new("L", bild.size)
    for x in range(0, bild.width, sida):
        for y in range(0, bild.height, sida):
            lager.paste(brus, (x, y))
    bild = ImageChops.add(bild, lager, scale=1.0, offset=-128)
    punkter = bild.load()
    for _ in range(2500):                                  # damm och prickar
        x, y = slump.randrange(bild.width - 2), slump.randrange(bild.height - 2)
        nyans = slump.choice((150, 175, 200))
        for dx, dy in ((0, 0), (1, 0), (0, 1))[:slump.choice((1, 1, 3))]:
            punkter[x + dx, y + dy] = nyans
    return bild.transpose(Image.Transpose.ROTATE_90) if liggande else bild


# ---------------------------------------------------------------- namnteckningen

def _bezier(p0, p1, p2, p3, steg: int = 14) -> list[tuple[float, float]]:
    """Punkter längs en kubisk Bezierkurva."""
    ut = []
    for i in range(steg + 1):
        t = i / steg
        u = 1 - t
        ut.append((u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
                   u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1]))
    return ut


def _kurva(punkter: list[tuple[float, float]]) -> list[tuple[float, float]]:
    """En mjuk kurva genom punkterna: en kubisk Bezierkurva mellan varje par (Catmull-Rom)."""
    p = [punkter[0], *punkter, punkter[-1]]
    ut: list[tuple[float, float]] = []
    for i in range(1, len(p) - 2):
        a, b, c, d = p[i - 1], p[i], p[i + 1], p[i + 2]
        k1 = (b[0] + (c[0] - a[0]) / 6, b[1] + (c[1] - a[1]) / 6)
        k2 = (c[0] - (d[0] - b[0]) / 6, c[1] - (d[1] - b[1]) / 6)
        ut += _bezier(b, k1, k2, c)[(1 if ut else 0):]
    return ut


# Gemener i skrivstil, som punkter (x framåt, y uppåt) i x-höjder från bokstavens början. Bokstäver
# med uppstapel får en ögla, med nedstapel en ögla nedåt; resten är bågar.
GEMENER = {
    "u": [(0.15, 1.0), (0.2, 0.15), (0.55, 0.05), (0.75, 1.0), (0.8, 0.1), (1.05, 0.25)],
    "n": [(0.1, 0.8), (0.3, 1.0), (0.35, 0.0), (0.5, 0.8), (0.8, 0.95), (0.85, 0.1), (1.05, 0.3)],
    "i": [(0.25, 1.0), (0.3, 0.1), (0.55, 0.3)],
    "l": [(0.35, 1.6), (0.55, 2.4), (0.35, 2.5), (0.2, 1.6), (0.3, 0.1), (0.6, 0.3)],
    "a": [(0.6, 0.9), (0.2, 0.95), (0.05, 0.4), (0.3, 0.0), (0.6, 0.5), (0.65, 0.95), (0.7, 0.1), (0.95, 0.3)],
    "k": [(0.35, 1.6), (0.55, 2.4), (0.35, 2.5), (0.2, 1.6), (0.25, 0.0), (0.35, 0.8), (0.7, 0.9),
          (0.45, 0.5), (0.75, 0.05), (0.95, 0.3)],
    "s": [(0.3, 0.9), (0.55, 0.95), (0.25, 0.55), (0.6, 0.25), (0.35, 0.0), (0.1, 0.15), (0.7, 0.2)],
    "t": [(0.35, 1.9), (0.3, 0.1), (0.6, 0.3)],
    "r": [(0.2, 1.0), (0.4, 0.85), (0.55, 1.0), (0.6, 0.1), (0.85, 0.35)],
    "ö": [(0.5, 0.95), (0.15, 0.7), (0.25, 0.05), (0.6, 0.25), (0.55, 0.9), (0.4, 0.6), (0.9, 0.45)],
    "m": [(0.1, 0.8), (0.25, 1.0), (0.3, 0.0), (0.4, 0.8), (0.6, 1.0), (0.65, 0.0), (0.75, 0.8),
          (0.95, 1.0), (1.0, 0.1), (1.2, 0.3)],
}
BREDD = {"m": 1.25, "u": 1.05, "n": 1.0, "a": 0.95, "k": 0.95, "ö": 0.9, "r": 0.85, "s": 0.75,
         "l": 0.6, "t": 0.6, "i": 0.55}

# Versaler i skrivstil, i samma enheter: ett stort G (ögla med krok) och ett stort E (två bågar).
VERSALER = {
    "G": [(1.6, 2.6), (0.9, 3.0), (0.1, 2.2), (0.0, 0.9), (0.6, 0.0), (1.3, 0.4), (1.45, 1.2), (0.9, 1.1),
          (1.6, 0.9), (1.7, 0.2)],
    "E": [(1.5, 2.7), (0.7, 3.0), (0.4, 2.4), (1.0, 1.6), (0.3, 1.4), (0.0, 0.6), (0.6, 0.0), (1.3, 0.2),
          (1.6, 0.5)],
}


def namnteckning(n: Namnteckning) -> list[list[tuple[float, float]]]:
    """Streck (listor med punkter i bildpunkter på pappret) för en handskriven namnteckning av
    `n.namn`: varje ord med stor begynnelsebokstav och resten i skrivstil, t-streck och prickar över
    ö, en understrykning. Formen varierar lite med `fro`, som en riktig namnteckning. Kastar
    ValueError om namnet har en bokstav som skrivstilen saknar (VERSALER, GEMENER), så att ett nytt
    namn i varden.py aldrig ritas som ett annat."""
    ord_ = n.namn.split()
    saknas = sorted({o[0] for o in ord_} - set(VERSALER) | {g for o in ord_ for g in o[1:]} - set(GEMENER))
    if not ord_ or saknas:
        raise ValueError(f"namnteckningen kan inte skriva {n.namn!r}: skrivstilen saknar {', '.join(saknas)}")
    slump = random.Random(n.fro)
    x0, y0, b, h = n.x * PX, n.y * PX, n.bredd * PX, n.hojd * PX
    xh = h * 0.22                                           # x-höjden
    bas = y0 + h * 0.68                                     # baslinjen
    lutar = 0.3                                             # skrivstilens lutning åt höger

    def kursiv(punkter):
        return [(px + lutar * (bas - py), py) for px, py in punkter]

    streck, t_streck, o_prickar = [], [], []
    x = x0
    for i, ordet in enumerate(ord_):
        start = x if i == 0 else x + 0.8 * xh               # mellanrum före efternamnet
        versal = VERSALER[ordet[0]]
        punkter = [(start + dx * xh, bas - dy * xh) for dx, dy in versal]
        x = start + max(dx for dx, _ in versal) * xh * 0.85
        for g in ordet[1:]:
            for dx, dy in GEMENER[g]:
                punkter.append((x + dx * xh + slump.uniform(-0.05, 0.05) * xh,
                                bas - (dy + slump.uniform(-0.06, 0.06)) * xh))
            if g == "t":                                    # t-strecket, från bokstavens början
                t_streck.append(kursiv(_kurva([(x - 0.1 * xh, bas - 1.4 * xh), (x + 0.6 * xh, bas - 1.5 * xh)])))
            if g == "ö":                                    # två prickar
                for dx in (0.3, 0.65):
                    o_prickar.append(kursiv([(x + dx * xh, bas - 1.35 * xh), (x + (dx + 0.08) * xh, bas - 1.4 * xh)]))
            x += BREDD[g] * xh
        streck.append(kursiv(_kurva(punkter)))
    slut = x
    streck += t_streck + o_prickar
    # Understrykningen: från slutet och tillbaka åt vänster, lite uppåt.
    streck.append(_kurva([(slut + 0.3 * xh, bas + 0.2 * xh), (slut - 1.0 * xh, bas + 0.75 * xh),
                          (x0 + 0.35 * b, bas + 0.9 * xh), (x0 + 0.2 * xh, bas + 0.55 * xh)]))
    return streck


def _rita_streck(rita: ImageDraw.ImageDraw, streck: list[list[tuple[float, float]]], farg: int) -> None:
    for punkter in streck:
        rita.line(punkter, fill=farg, width=6, joint="curve")
