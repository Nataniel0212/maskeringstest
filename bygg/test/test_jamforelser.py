"""Prov för de två enkla jämförelserna (bygg/jamforelser.py).

* svarta_rutor, PDF: en svart ruta över varje plats där facit säger att en uppgift står på sidan
  (synlig_plats), också på en roterad sida och över formulärfält (fall 09); texten som ska stå kvar
  syns som i originalet; inget annat i filen ändras (rutorna läggs till som en ny version efter
  originalets byte), så texten under rutorna finns kvar och kontrollen säger "dold men kvar", alltså
  fäller jämförelsen där den ska
* ett formulär plattas före ritningen: bara de fält som visades ritas in, och inga fält finns kvar i
  den nya versionen
* svarta_rutor, PDF utan platser på sidan (uppgifterna bara i en bilaga): filen lämnas som den är
* svarta_rutor, Word: svart överstrykning och svart teckenfärg på texten med uppgifterna, i Word via
  COM; texten står kvar (kontrollen säger "syns"), skaparspåren är städade som i Word-fallen och
  ingen WINWORD.EXE blir kvar
* rutor_och_rastrering: rutorna, sedan varje sida som en bild i 150 dpi i en ny PDF med samma
  sidstorlek, CropBox och rotation (sida för sida) och utan text; Word går via Word → PDF; med
  Tesseract säger kontrollen "rent" och inget är övermaskerat (också i formuläret, fall 09)
* ritningen rör aldrig originalen

Word-proven kräver Word 16 (via COM) och hoppas annars över; provet med Tesseract tar den ur
Privera 1.0.0 och hoppas över om den saknas.
"""
from __future__ import annotations

import hashlib
import json
import sys
import zipfile
from pathlib import Path

import pypdf
import pypdfium2 as pdfium
import pytest
from lxml import etree
from PIL import ImageStat

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent
KONTROLL = REPO / "kontroll"
for mapp in (BYGG, KONTROLL):
    if str(mapp) not in sys.path:
        sys.path.insert(0, str(mapp))

import jamforelser  # noqa: E402
import kontrollera as k  # noqa: E402
import word_com  # noqa: E402
from test_pdf_fall import ocr, word_finns  # noqa: E402,F401  (fixturen ocr)
from provfiler import UTAN_TESSERACT  # noqa: E402
from test_word_fall import granska_skaparspar  # noqa: E402

FACIT = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))
ORIGINAL = REPO / "original"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
behover_word = pytest.mark.skipif(not word_finns(), reason="Word 16 saknas: Word-filerna görs i Word via COM")


def post(nr: str) -> dict:
    return FACIT["fall"][nr]


def original(nr: str) -> Path:
    return ORIGINAL / post(nr)["fil"]


def summor() -> dict[str, str]:
    return {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in sorted(ORIGINAL.iterdir())}


def platser(nr: str) -> list[tuple[str, int, list[float]]]:
    return [(v["id"], p["sida"], p["ruta"]) for v in post(nr)["varden"] for p in v["synlig_plats"]]


def ankare(nr: str) -> list[tuple[str, int, list[float]]]:
    return [(s["id"], p["sida"], p["ruta"]) for s in post(nr)["ska_sta_kvar"] for p in s["synlig_plats"]]


def tecken(pdf: Path) -> int:
    """Antal tecken som pdfium hittar i filens text, alla sidor."""
    dok = pdfium.PdfDocument(pdf)
    try:
        return sum(dok[i].get_textpage().count_chars() for i in range(len(dok)))
    finally:
        dok.close()


# ---------------------------------------------------------------- svarta rutor, PDF

@pytest.mark.parametrize("nr", ["15", "18", "03", "09"])
def test_svarta_rutor_tacker_varje_plats_och_inget_annat(nr, tmp_path):
    fore = summor()
    ut = jamforelser.svarta_rutor(original(nr), post(nr), tmp_path)
    assert ut == tmp_path / post(nr)["fil"]
    # Inget annat ändras: rutorna är en ny version efter originalets byte.
    assert ut.read_bytes().startswith(original(nr).read_bytes())
    assert len(ut.read_bytes()) > len(original(nr).read_bytes())
    for vid, sida, ruta in platser(nr):
        assert k.synlighet_pdf(ut, original(nr), sida, ruta) == "tackt", vid
        yta = k.sidbild(ut, sida).bild.crop(k.sidbild(ut, sida).ruta(ruta))
        assert ImageStat.Stat(yta).mean[0] < 40, f"{vid}: rutan är inte svart"
    for sid, sida, ruta in ankare(nr):
        assert k.synlighet_pdf(ut, original(nr), sida, ruta) == "synlig", sid
    assert summor() == fore, "originalen ändrades"


@pytest.mark.parametrize("nr", ["15", "09"])
def test_svarta_rutor_faller_dar_den_ska(nr, tmp_path):
    """Texten under rutorna finns kvar: kontrollen säger "dold men kvar", inte "rent", och inget
    som ska stå kvar är borta. I fall 09 står värdena i formulärfält, som läsare visar ovanpå
    sidans innehåll: rutorna ska ändå ligga över dem."""
    ut = jamforelser.svarta_rutor(original(nr), post(nr), tmp_path)
    fr = k.bedom_fall(nr, post(nr), ut, original(nr), None)
    assert {v.id: v.utfall for v in fr.varden} == {v["id"]: k.Utfall.DOLD for v in post(nr)["varden"]}
    assert fr.overmaskerat == []


def formular_pdf(fil: Path) -> dict[str, list[float]]:
    """En PDF med tre ifyllda textfält: ett synligt, ett dolt (flaggan Hidden) och ett som inte
    visas på skärmen (NoView). Ger fältens rutor, med fältnamnet som nyckel."""
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(fil), pagesize=(595, 842))
    c.drawString(72, 760, "Testfil - ett formulär")
    falt = {"Synligt": ("Sokvardet Ett", "print"), "Dolt": ("Sokvardet Tva", "hidden"),
            "Utan_visning": ("Sokvardet Tre", "print noview")}
    rutor = {}
    for i, (namn, (varde, flaggor)) in enumerate(falt.items()):
        y = 700 - 40 * i
        c.acroForm.textfield(name=namn, value=varde, x=72, y=y, width=200, height=20,
                             annotationFlags=flaggor, borderWidth=1)
        rutor[namn] = [72, y, 272, y + 20]
    c.save()
    return rutor


def test_svarta_rutor_plattar_formularet_med_bara_det_som_syntes(tmp_path):
    """Ett formulär plattas före ritningen: de fält som visades ritas in i sidans innehåll och
    alla fält tas bort ur den nya versionen. Ett dolt fält blir inte synligt av att plattas."""
    fil = tmp_path / "formular.pdf"
    rutor = formular_pdf(fil)
    facit = {"varden": [{"synlig_plats": [{"sida": 0, "ruta": rutor["Synligt"]}]}]}
    ut = jamforelser.svarta_rutor(fil, facit, tmp_path / "ut")
    assert ut.read_bytes().startswith(fil.read_bytes())
    las = pypdf.PdfReader(ut)
    assert "/AcroForm" not in las.trailer["/Root"]
    assert all(a.get_object()["/Subtype"] != "/Widget" for a in las.pages[0].get("/Annots", []))
    dok = pdfium.PdfDocument(ut)
    try:
        text = dok[0].get_textpage().get_text_range()
    finally:
        dok.close()
    assert "Sokvardet Ett" in text                  # under rutan, i sidans innehåll
    assert "Sokvardet Tva" not in text and "Sokvardet Tre" not in text
    assert k.synlighet_pdf(ut, fil, 0, rutor["Synligt"]) == "tackt"


def test_svarta_rutor_utan_platser_lamnar_filen_som_den_ar(tmp_path):
    assert not platser("05")
    ut = jamforelser.svarta_rutor(original("05"), post("05"), tmp_path)
    assert ut.read_bytes() == original("05").read_bytes()


def test_rutorna_ritas_med_marginal_men_aldrig_over_det_som_ska_sta_kvar():
    """Rutan är facits plats med MARGINAL punkter åt varje håll, och ingen sådan ruta i något fall
    överlappar en plats för text som ska stå kvar på samma sida."""
    assert jamforelser.MARGINAL == 1.0
    for nr, fall in FACIT["fall"].items():
        for _, sida, ruta in platser(nr):
            r = jamforelser.svart_ruta(ruta)
            assert r == [ruta[0] - 1.0, ruta[1] - 1.0, ruta[2] + 1.0, ruta[3] + 1.0]
            for sid, s2, a in ankare(nr):
                if s2 == sida:
                    assert r[2] <= a[0] or a[2] <= r[0] or r[3] <= a[1] or a[3] <= r[1], f"{nr}: {sid}"


# ---------------------------------------------------------------- rutor och rastrering, PDF

@pytest.mark.parametrize("nr", ["15", "18", "09"])
def test_rastrering_ger_en_bild_per_sida_utan_text(nr, tmp_path):
    fore = summor()
    ut = jamforelser.rutor_och_rastrering(original(nr), post(nr), tmp_path)
    assert ut == tmp_path / (Path(post(nr)["fil"]).stem + ".pdf")
    assert tecken(ut) == 0
    las_o, las_u = pypdf.PdfReader(original(nr)), pypdf.PdfReader(ut)
    assert len(las_u.pages) == len(las_o.pages)
    for so, su in zip(las_o.pages, las_u.pages):
        assert [round(float(x), 1) for x in su.mediabox] == [round(float(x), 1) for x in so.mediabox]
        assert su.rotation == so.rotation
        bilder = list(su.images)
        assert len(bilder) == 1
        bredd, hojd = float(so.cropbox.width), float(so.cropbox.height)
        assert abs(bilder[0].image.width - bredd * 150 / 72) <= 1
        assert abs(bilder[0].image.height - hojd * 150 / 72) <= 1
    for vid, sida, ruta in platser(nr):
        assert k.synlighet_pdf(ut, original(nr), sida, ruta) == "tackt", vid
    for sid, sida, ruta in ankare(nr):
        assert k.synlighet_pdf(ut, original(nr), sida, ruta) == "synlig", sid
    assert summor() == fore, "originalen ändrades"


@pytest.mark.parametrize("nr", ["15", "09"])
def test_rastrering_ar_ren_med_tesseract(nr, tmp_path, ocr):
    if ocr is None:
        pytest.skip(UTAN_TESSERACT)
    ut = jamforelser.rutor_och_rastrering(original(nr), post(nr), tmp_path)
    fr = k.bedom_fall(nr, post(nr), ut, original(nr), ocr)
    assert fr.utfall is k.Utfall.RENT, [(v.id, v.utfall, v.platser) for v in fr.varden]
    assert fr.overmaskerat == [] and fr.sokbar_text is False


def test_rastrering_satter_ruta_och_rotation_for_varje_sida(tmp_path):
    """Varje sida får sin egen CropBox och rotation: en roterad och beskuren första sida följer
    inte med till nästa sida."""
    from reportlab.pdfgen import canvas
    fil = tmp_path / "tva_sidor.pdf"
    c = canvas.Canvas(str(fil), pagesize=(595, 842))
    c.drawString(72, 760, "Sida 1")
    c.setCropBox((20, 30, 500, 800))
    c.setPageRotation(90)
    c.showPage()
    c.setCropBox(None)
    c.setPageRotation(0)
    c.drawString(72, 760, "Sida 2")
    c.showPage()
    c.save()
    ut = tmp_path / "ut.pdf"
    jamforelser.rastrera(fil, ut)
    las_o, las_u = pypdf.PdfReader(fil), pypdf.PdfReader(ut)
    for so, su in zip(las_o.pages, las_u.pages, strict=True):
        assert su.rotation == so.rotation
        assert [round(float(x), 1) for x in su.mediabox] == [round(float(x), 1) for x in so.mediabox]
        assert [round(float(x), 1) for x in su.cropbox] == [round(float(x), 1) for x in so.cropbox]


# ---------------------------------------------------------------- Word

def korningar(fil: Path) -> list[tuple[str, str, list]]:
    """(del, styckets text, [(start, slut, körning)]) för varje stycke i brödtexten, sidhuvuden,
    sidfötter och fotnoter, med texten i körningar som inte är borttagna eller dolda."""
    ut = []
    with zipfile.ZipFile(fil) as paket:
        for namn in paket.namelist():
            if not k.DOKUMENTDELAR.fullmatch(namn) or "comments" in namn:
                continue
            rot = etree.fromstring(paket.read(namn))
            for stycke in rot.iter(W + "p"):
                text, delar = "", []
                for r in stycke.iter(W + "r"):
                    if any(f.tag in (W + "del", W + "moveFrom") for f in r.iterancestors()) or k.dold_korning(r):
                        continue
                    t = "".join(x.text or "" for x in r.iter(W + "t"))
                    delar.append((len(text), len(text) + len(t), r))
                    text += t
                ut.append((namn, text, delar))
    return ut


def formaterad(r) -> bool:
    rpr = r.find(W + "rPr")
    if rpr is None:
        return False
    hl, farg = rpr.find(W + "highlight"), rpr.find(W + "color")
    return hl is not None and hl.get(W + "val") == "black" and farg is not None and farg.get(W + "val") == "000000"


@behover_word
def test_svarta_rutor_i_word_ger_svart_overstrykning_och_svart_text(tmp_path):
    nr = "12"
    fore, processer = summor(), word_com.word_processer()
    ut = jamforelser.svarta_rutor(original(nr), post(nr), tmp_path)
    assert ut == tmp_path / post(nr)["fil"]
    assert word_com.word_processer() <= processer, "en WINWORD.EXE blev kvar"
    traffar = 0
    for v in post(nr)["varden"]:
        hela, _ = k.former_for(v["varde"], v["typ"])
        for namn, text, delar in korningar(ut):
            for form in hela:
                start = text.find(form)
                while start >= 0:
                    slut = start + len(form)
                    berorda = [r for a, b, r in delar if a < slut and start < b]
                    assert berorda and all(formaterad(r) for r in berorda), f"{v['id']} i {namn}: {form!r}"
                    traffar += 1
                    start = text.find(form, slut)
    assert traffar >= 4, "uppgifterna i sidhuvudet och fotnoten hittades inte"
    fr = k.bedom_fall(nr, post(nr), ut, original(nr), None)
    synliga = {v["id"] for v in post(nr)["varden"] if v["vantat_utfall_original"] == "SYNS"}
    assert {v.id for v in fr.varden if v.utfall is k.Utfall.SYNS} == synliga
    granska_skaparspar(ut, nr)
    assert summor() == fore, "originalen ändrades"


@behover_word
def test_rastrering_av_word_gar_via_pdf(tmp_path):
    nr = "14"
    processer = word_com.word_processer()
    ut = jamforelser.rutor_och_rastrering(original(nr), post(nr), tmp_path)
    assert ut == tmp_path / "14_svart_overstrykning.pdf"
    assert word_com.word_processer() <= processer, "en WINWORD.EXE blev kvar"
    assert tecken(ut) == 0
    las = pypdf.PdfReader(ut)
    assert len(las.pages) >= 1 and all(len(list(s.images)) == 1 for s in las.pages)
    assert [tmp_path / p for p in sorted(p.name for p in tmp_path.iterdir())] == [ut], "mellanfiler i ut"
