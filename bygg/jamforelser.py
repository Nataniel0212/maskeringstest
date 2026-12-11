"""De två enkla jämförelserna i referens/: svarta rutor, och svarta rutor följda av rastrering.

    python bygg/jamforelser.py [--original MAPP] [--facit FIL] [--ut MAPP]

Skriver referens/jamforelse_svarta_rutor/ och referens/jamforelse_rutor_och_rastrering/ (under --ut,
standard referens/) ur fallen i original/ och platserna i kontroll/facit.json. Originalen ändras
aldrig; allt mellanarbete görs i en tillfällig mapp.

* svarta_rutor: så som många maskerar för hand.
  - PDF: en svart, fylld rektangel över varje plats där facit säger att en uppgift står på sidan
    (synlig_plats), med MARGINAL punkter åt varje håll, också där uppgiften redan är dold (under en
    ruta, eller utanför bildens klippbana i fall 10). Rektanglarna läggs till sist i sidans innehåll
    som en ny version efter originalets byte (en inkrementell uppdatering, som när en läsare sparar en
    ändring), och inget annat i filen ändras, utom att ett formulär plattas först (platta_formular):
    läsare visar formulärfälten ovanpå sidans innehåll, så rutorna hade annars hamnat under
    fältvärdena (fall 09). Har fallet inga platser på sidan (uppgifterna ligger bara i en bilaga, en
    signatur, en tidigare version eller metadata) finns inget att rita över, och filen lämnas som den
    är.
  - Word: svart överstrykning och svart teckenfärg på varje ställe där Words Sök hittar uppgiften i
    något av de skrivsätt som kontrollen letar efter (brödtext, sidhuvud, sidfot, fotnoter,
    kommentarer, textrutor: alla Words textdelar), i Word 16 via COM. Sedan städas de
    författaruppgifter som Word skriver själv, som i Word-fallen (word_fall.stada).
* rutor_och_rastrering: svarta_rutor, och sedan varje sida renderad med pdfium i DPI punkter per tum
  (med anteckningar och formulär, så som en läsare visar sidan) till en ny PDF med en bild per sida,
  utan text. Sidan får samma MediaBox, CropBox och rotation som originalets, och bilden ligger där
  sidan visade sig, så att platserna i facit gäller också i utfilen. Word-filerna går först via
  Word → Spara som PDF.

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import contextlib
import io
import json
import shutil
import sys
import tempfile
from pathlib import Path

import pypdf
import pypdfium2 as pdfium
from PIL import Image, ImageChops
from pypdf.generic import ArrayObject, DecodedStreamObject, DictionaryObject, NameObject, StreamObject
from reportlab import rl_config
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

BYGG = Path(__file__).resolve().parent
REPO = BYGG.parent
for mapp in (BYGG, REPO / "kontroll"):
    if str(mapp) not in sys.path:
        sys.path.insert(0, str(mapp))

import kontrollera  # noqa: E402  (skrivsätten som kontrollen letar efter)
import word_com  # noqa: E402
from word_fall import stada  # noqa: E402

MARGINAL = 1.0                          # punkter runt facits plats (som har högst 1 punkts marginal)
DPI = 150                               # rastreringens upplösning
SKAPARE = "Testfil för maskering (bygg/jamforelser.py)"
SVARTA_RUTOR = "jamforelse_svarta_rutor"
RASTRERING = "jamforelse_rutor_och_rastrering"

# Words konstanter (ur Words objektmodell).
WD_SVART_OVERSTRYKNING = 1              # wdBlack (HighlightColorIndex)
WD_SVART_TEXT = 0                       # wdColorBlack (Font.Color)
WD_SLUTET = 0                           # wdCollapseEnd
WD_STOPPA = 0                           # wdFindStop: sök inte vidare från början
MAX_TRAFFAR = 1000                      # per skrivsätt och textdel; skydd mot en sökning som inte tar slut


# ---------------------------------------------------------------- svarta rutor

def svart_ruta(ruta: list[float]) -> list[float]:
    """Rutan som ritas: facits plats med MARGINAL punkter åt varje håll."""
    x0, y0, x1, y1 = ruta
    return [x0 - MARGINAL, y0 - MARGINAL, x1 + MARGINAL, y1 + MARGINAL]


def svarta_rutor(original: Path, facit: dict, ut: Path) -> Path:
    """Svarta rutor över uppgifterna i `original` (ett fall), med fallets post i facit. Skriver en
    fil med samma namn i mappen `ut` och ger dess sökväg."""
    ut.mkdir(parents=True, exist_ok=True)
    utfil = ut / original.name
    if original.suffix.lower() == ".docx":
        _svarta_rutor_word(original, facit, utfil)
    else:
        _svarta_rutor_pdf(original, facit, utfil)
    return utfil


def _strom(data: bytes) -> DecodedStreamObject:
    s = DecodedStreamObject()
    s.set_data(data)
    return s


def _svarta_rutor_pdf(original: Path, facit: dict, utfil: Path) -> None:
    per_sida: dict[int, list[list[float]]] = {}
    for v in facit["varden"]:
        for p in v["synlig_plats"]:
            per_sida.setdefault(p["sida"], []).append(svart_ruta(p["ruta"]))
    if not per_sida:
        shutil.copyfile(original, utfil)        # inget på sidorna att rita över
        return
    skrivare = pypdf.PdfWriter(original, incremental=True)
    platta = platta_formular(skrivare)
    for nr in sorted(set(per_sida) | set(platta)):
        sida = skrivare.pages[nr]
        # Rutorna i sidans oroterade koordinater (samma som facit), efter sidans eget innehåll, som
        # läggs inom q ... Q så att dess grafiktillstånd (t.ex. en flyttad origo) inte följer med.
        # Ett plattat formulärs fält ritas mellan sidans innehåll och rutorna.
        rektanglar = "".join(f"{x0:.2f} {y0:.2f} {x1 - x0:.2f} {y1 - y0:.2f} re\n"
                             for x0, y0, x1, y1 in per_sida.get(nr, []))
        efter_data = b"Q\n" + platta.get(nr, b"")
        if rektanglar:
            efter_data += b"q\n0 g\n" + rektanglar.encode("ascii") + b"f\nQ\n"
        # _add_object är privat i pypdf (inget publikt sätt i 7.3.1); versionen är låst, och proven
        # fäller ett brott.
        fore_ref, efter_ref = skrivare._add_object(_strom(b"q\n")), skrivare._add_object(_strom(efter_data))
        innehall = sida.raw_get("/Contents") if "/Contents" in sida else None
        if innehall is None:
            gamla = []
        elif isinstance(innehall.get_object(), ArrayObject):
            gamla = list(innehall.get_object())
        else:
            gamla = [innehall]
        sida[NameObject("/Contents")] = ArrayObject([fore_ref, *gamla, efter_ref])
    with open(utfil, "wb") as f:
        skrivare.write(f)


# Anteckningsflaggor (/F) som gör att anteckningen inte visas på skärmen: Hidden (2) och NoView (32).
VISAS_INTE = 2 | 32


def platta_formular(skrivare: pypdf.PdfWriter) -> dict[int, bytes]:
    """Plattar formuläret, som när en ifylld blankett skrivs ut till PDF. Läsare visar
    formulärfälten ovanpå sidans innehåll, så utan det hamnar rutorna under fältvärdena.

    Varje fält som visas får sitt utseende (/AP /N, det läsaren visar) som en bild i sidans
    resurser, och alla fält tas bort ur sidornas anteckningar och ur dokumentet (/AcroForm) i den
    nya versionen. Fält som inte visas ritas inte. Ger per sida (0-baserad) de ritkommandon som
    lägger utseendena på fältens platser; de ska stå efter sidans eget innehåll.

    Tre följder som namnet inte säger: /AcroForm tas bort också när inget fält står på någon sida,
    ett fält som visas men saknar utseende (/AP /N) tas bort utan att ritas (läsaren hade ritat det
    själv ur värdet), och andra anteckningar (FreeText, Stamp ...) står kvar och ritas av läsaren
    ovanpå rutorna. Av testfilerna som får rutor har bara fall 09 ett formulär, och dess fält har
    utseenden; i fall 02, 09 och 15 står kommentarerna och redigeringsmarkeringarna kvar ovanpå
    rutorna, som i originalen."""
    rot = skrivare.root_object
    if "/AcroForm" in rot:
        del rot["/AcroForm"]
    ut: dict[int, bytes] = {}
    for nr, sida in enumerate(skrivare.pages):
        anteckningar = sida.get("/Annots")
        if anteckningar is None:
            continue
        kvar, rita = ArrayObject(), b""
        for ref in anteckningar.get_object():
            a = ref.get_object()
            if a.get("/Subtype") != "/Widget":
                kvar.append(ref)
                continue
            utseende = _utseende(a)
            if utseende is None or int(a.get("/F", 0)) & VISAS_INTE:
                continue
            resurser = sida["/Resources"].get_object()
            if "/XObject" not in resurser:
                resurser[NameObject("/XObject")] = DictionaryObject()
            bilder = resurser["/XObject"].get_object()
            namn = next(f"/Platt{i}" for i in range(len(bilder) + 1) if f"/Platt{i}" not in bilder)
            bilder[NameObject(namn)] = utseende.indirect_reference
            matris = " ".join(f"{x:.4f}" for x in _till_faltets_ruta(utseende, a["/Rect"]))
            rita += f"q {matris} cm {namn} Do Q\n".encode("ascii")
        if len(kvar) == len(anteckningar.get_object()):
            continue                            # inga fält på sidan
        if kvar:
            sida[NameObject("/Annots")] = kvar
        else:
            del sida["/Annots"]
        ut[nr] = rita
    return ut


def _utseende(falt) -> StreamObject | None:
    """Fältets normala utseende (/AP /N); för en kryssruta det som /AS väljer."""
    ap = falt.get("/AP")
    n = ap.get_object().get("/N") if ap is not None else None
    if n is None:
        return None
    n = n.get_object()
    if not isinstance(n, StreamObject):
        n = n.get(falt.get("/AS")) if falt.get("/AS") is not None else None
        n = n.get_object() if n is not None else None
    return n if isinstance(n, StreamObject) and n.indirect_reference else None


def _till_faltets_ruta(utseende, rect) -> list[float]:
    """Matrisen som lägger utseendet i fältets ruta (/Rect), som en läsare gör det: utseendets
    /BBox, flyttad med dess egen /Matrix, skalas och flyttas så att den fyller rutan."""
    bx0, by0, bx1, by1 = (float(x) for x in utseende["/BBox"])
    a, b, c, d, e, f = (float(x) for x in utseende.get("/Matrix", [1, 0, 0, 1, 0, 0]))
    horn = [(a * x + c * y + e, b * x + d * y + f) for x in (bx0, bx1) for y in (by0, by1)]
    x0, x1 = min(p[0] for p in horn), max(p[0] for p in horn)
    y0, y1 = min(p[1] for p in horn), max(p[1] for p in horn)
    r = [float(x) for x in rect]
    rx0, ry0, rx1, ry1 = min(r[0], r[2]), min(r[1], r[3]), max(r[0], r[2]), max(r[1], r[3])
    sx = (rx1 - rx0) / (x1 - x0) if x1 > x0 else 1.0
    sy = (ry1 - ry0) / (y1 - y0) if y1 > y0 else 1.0
    return [sx, 0.0, 0.0, sy, rx0 - sx * x0, ry0 - sy * y0]


def skrivsatt(facit: dict) -> list[str]:
    """Alla hela skrivsätt för fallets uppgifter (som kontrollen letar efter), de längsta först."""
    former = {form for v in facit["varden"] for form in kontrollera.former_for(v["varde"], v["typ"])[0]}
    return sorted(former, key=lambda f: (-len(f), f))


def handlaggare(facit: dict) -> str:
    """Handläggarens namn (texten som ska stå kvar), som Words författaruppgifter sätts till."""
    return next(s["varde"] for s in facit["ska_sta_kvar"] if s["id"].endswith("-handlaggare"))


def _svarta_rutor_word(original: Path, facit: dict, utfil: Path) -> None:
    # Word arbetar på en kopia i en tillfällig mapp: Word lägger en låsfil (~$...) bredvid dokumentet
    # det öppnar och tillfälliga filer bredvid det det sparar, och original/ ska aldrig röras.
    with tempfile.TemporaryDirectory() as tmp:
        kopia, ny = Path(tmp) / "in" / original.name, Path(tmp) / "ut" / original.name
        kopia.parent.mkdir()
        ny.parent.mkdir()
        shutil.copyfile(original, kopia)
        word_com.kor(_overstryk, kopia, ny, skrivsatt(facit))
        stada(ny, handlaggare(facit))
        shutil.copyfile(ny, utfil)


def _overstryk(app, kopia: Path, ny: Path, former: list[str]) -> None:
    """I Word: svart överstrykning och svart text på varje träff i varje textdel, sedan Spara som."""
    dok = app.Documents.Open(str(kopia.resolve()), False, False, False)    # (fil, konvertera, skrivskydd, senast)
    for del_ in dok.StoryRanges:
        while del_ is not None:
            for form in former:
                _markera(del_, form)
            del_ = del_.NextStoryRange
    word_com.spara_docx(dok, ny)
    word_com.stang(dok)


def _markera(del_, form: str) -> None:
    plats = del_.Duplicate
    plats.Find.ClearFormatting()
    for _ in range(MAX_TRAFFAR):
        if not plats.Find.Execute(FindText=form, MatchCase=True, MatchWholeWord=False, MatchWildcards=False,
                                  Forward=True, Wrap=WD_STOPPA):
            return
        plats.HighlightColorIndex = WD_SVART_OVERSTRYKNING
        plats.Font.Color = WD_SVART_TEXT
        plats.Collapse(WD_SLUTET)
    raise RuntimeError(f"Sök i Word slutade inte efter {MAX_TRAFFAR} träffar")


# ---------------------------------------------------------------- rutor och rastrering

def rutor_och_rastrering(original: Path, facit: dict, ut: Path) -> Path:
    """svarta_rutor och sedan varje sida som en bild (DPI) i en ny PDF, <namn>.pdf i mappen `ut`.
    Word-filer går via Word → Spara som PDF. Ger utfilens sökväg."""
    ut.mkdir(parents=True, exist_ok=True)
    utfil = ut / (original.stem + ".pdf")
    with tempfile.TemporaryDirectory() as tmp:
        rutad = svarta_rutor(original, facit, Path(tmp) / "rutor")
        if rutad.suffix.lower() == ".docx":
            pdf = Path(tmp) / "word" / (original.stem + ".pdf")
            pdf.parent.mkdir()
            word_com.kor(_spara_som_pdf, rutad, pdf)
        else:
            pdf = rutad
        rastrera(pdf, utfil)
    return utfil


def _spara_som_pdf(app, docx: Path, pdf: Path) -> None:
    dok = app.Documents.Open(str(docx.resolve()), False, True, False)
    word_com.spara_pdf(dok, pdf)
    word_com.stang(dok)


@contextlib.contextmanager
def binara_strommar():
    """reportlabs bilder och strömmar binärt (som i pdf_fall.binart), bara medan filen skrivs."""
    gammal = rl_config.useA85
    rl_config.useA85 = 0
    try:
        yield
    finally:
        rl_config.useA85 = gammal


def sida_som_bild(sida: pdfium.PdfPage) -> Image.Image:
    """Sidan renderad i DPI, som en läsare visar den men utan sidans /Rotate (bilden ligger i sidans
    oroterade koordinater). Gråskala när sidan inte har några färger."""
    rotation = sida.get_rotation()
    bild = sida.render(scale=DPI / 72, rotation=(360 - rotation) % 360, may_draw_forms=True).to_pil().convert("RGB")
    gra = bild.convert("L")
    return gra if ImageChops.difference(gra.convert("RGB"), bild).getbbox() is None else bild


def rastrera(pdf: Path, utfil: Path) -> None:
    """En ny PDF med en bild per sida (sida_som_bild), med sidans MediaBox, CropBox och rotation."""
    dok = pdfium.PdfDocument(pdf)
    buf = io.BytesIO()
    try:
        dok.init_forms()
        with binara_strommar():
            c = canvas.Canvas(buf, invariant=1)
            c.setCreator(SKAPARE)
            c.setAuthor("")
            c.setTitle("")
            c.setSubject("")
            for i in range(len(dok)):
                sida = dok[i]
                mx0, my0, mx1, my1 = sida.get_mediabox()
                cx0, cy0, cx1, cy1 = sida.get_cropbox()
                if (mx0, my0) != (0, 0):
                    raise ValueError("sidans MediaBox börjar inte i (0, 0)")
                # reportlab skriver MediaBox med bredd och höjd ombytta när sidan roteras ett kvarts varv
                # (sidstorleken anges som den visas), men ritar i sidans oroterade koordinater.
                rotation = sida.get_rotation()
                c.setPageSize((my1, mx1) if rotation in (90, 270) else (mx1, my1))
                c.drawImage(ImageReader(sida_som_bild(sida)), cx0, cy0, width=cx1 - cx0, height=cy1 - cy0)
                # Båda sätts för varje sida: reportlab behåller dem annars till följande sidor.
                c.setCropBox(None if (cx0, cy0, cx1, cy1) == (mx0, my0, mx1, my1) else (cx0, cy0, cx1, cy1))
                c.setPageRotation(rotation)
                c.showPage()
            c.save()
    finally:
        dok.close()
    utfil.write_bytes(buf.getvalue())


# ---------------------------------------------------------------- kommandoraden

def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(prog="jamforelser.py", description="Bygger de två enkla jämförelserna i referens/.")
    tolk.add_argument("--original", default=str(REPO / "original"), help="mappen med fallen (standard: original/)")
    tolk.add_argument("--facit", default=str(REPO / "kontroll" / "facit.json"), help="facit (standard: kontroll/facit.json)")
    tolk.add_argument("--ut", default=str(REPO / "referens"), help="mappen för de två jämförelserna (standard: referens/)")
    arg = tolk.parse_args(argv)
    facit = json.loads(Path(arg.facit).read_text(encoding="utf-8"))
    original, ut = Path(arg.original), Path(arg.ut)
    for nr, fall in sorted(facit["fall"].items()):
        fil = original / fall["fil"]
        print(f"Fall {nr}: {fil.name}")
        svarta_rutor(fil, fall, ut / SVARTA_RUTOR)
        rutor_och_rastrering(fil, fall, ut / RASTRERING)
    return 0


if __name__ == "__main__":
    sys.exit(main())
