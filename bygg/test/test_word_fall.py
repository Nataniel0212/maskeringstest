"""Prov för Word-testfilerna (fall 11, 12, 13, 14 och 17) och deras facit-poster.

Varje fall byggs en gång i en tillfällig mapp (fall_NN i bygg/word_fall.py) och läses sedan med
kontrollens egna funktioner (kontroll/kontrollera.py), så att facit och kontrollen prövas mot
varandra innan fallen fryses:

* varje värde finns i varje bärare som facit anger, och inget värde ur ett annat fall finns i filen
* filen är byggd som facit säger (spårad borttagning och kommentar, sidhuvud, dold text, fotnot,
  egenskaper, skärmdump i 100 % och foto med EXIF, svart överstrykning, innehållskontroller och
  DOCPROPERTY-fält)
* inget i paketet bär skaparens användarnamn, datorns namn, Offices användarnamn, en e-postadress
  som inte är påhittad eller en sökväg på byggdatorn (också i filerna i original/, som checkas in),
  och paketet har bara XML-delar och bilder; stada, som byter Words egna författaruppgifter, prövas
  också utan Word
* facit-posten följer facit_schema.md
* den positiva kontrollen: kontrollen ger på originalet precis det utfall som facit säger
  (vantat_utfall_original); bildvärdet i fall 13 kräver Tesseract (en bild i Word står inte på
  någon PDF-sida, så det finns inga bildpunkter på en sida att jämföra)
* Word öppnar filen och visar det som facit säger syns, men inte det som är dolt
* Word stängs efter bygget, också när bygget går fel, och en Word som inte stänger avslutas

Fallen kräver Word 16 (via COM); finns det inte hoppas de över. Tesseract tas ur Privera 1.0.0
när den finns.
"""
from __future__ import annotations

import io
import json
import os
import re
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from PIL import Image, ImageChops, ImageStat

BYGG = Path(__file__).resolve().parents[1]
KONTROLL = BYGG.parent / "kontroll"
for mapp in (BYGG, KONTROLL, KONTROLL / "test"):
    if str(mapp) not in sys.path:
        sys.path.insert(0, str(mapp))

import kontrollera as k  # noqa: E402
from provfiler import UTAN_TESSERACT, hitta_tesseract  # noqa: E402,F401
import varden  # noqa: E402
import word_com  # noqa: E402
import word_fall  # noqa: E402
from test_pdf_fall import BARAREORD, TYPER, hittade_barare, las_i_bild, office_anvandare, word_finns  # noqa: E402

FALL = ["11", "12", "13", "14", "17"]
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
CP = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
DC = "{http://purl.org/dc/elements/1.1/}"
APP = "{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}"
CUSTOM = "{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}"
DS = "{http://schemas.openxmlformats.org/officeDocument/2006/customXml}"
# Facits bärarord som syns när dokumentet öppnas (facit_schema.md, vantat_utfall_original).
SYNLIGA_ORD = {"word_brodtext", "word_sidhuvud", "word_fotnot", "bild_pixlar"}
# Ett id som Word slumpar (rsid och paraId med 8 hexadecimala tecken, GUID): minst åtta tecken
# 0–9, A–F och bindestreck, med minst en siffra och minst en bokstav (så att ett personnummer, som
# bara har siffror och bindestreck, aldrig tas bort).
SLUMPAT_ID = re.compile(r"(?<![0-9A-Za-z])(?=[0-9A-Fa-f-]*[0-9])(?=[0-9A-Fa-f-]*[A-Fa-f])[0-9A-Fa-f-]{8,}"
                        r"(?![0-9A-Za-z])")


@pytest.fixture(scope="session")
def byggda(tmp_path_factory):
    """Bygger ett fall första gången det behövs: (filen, facit-posten), i en egen mapp per fall."""
    rot = tmp_path_factory.mktemp("word_fall")
    klara: dict[str, tuple[Path, dict]] = {}

    def bygg(nr: str) -> tuple[Path, dict]:
        if not word_finns():
            pytest.skip("Word 16 saknas: fallet byggs med Word via COM")
        if nr not in klara:
            ut, arbete = rot / nr / "original", rot / nr / "arbete"
            ut.mkdir(parents=True)
            arbete.mkdir(parents=True)
            post = word_fall.FALL[nr](ut, arbete)
            klara[nr] = (ut / post["fil"], post)
        return klara[nr]
    return bygg


@pytest.fixture(scope="session")
def ocr():
    """Tesseract (provfiler.hitta_tesseract: KONTROLL_TESSERACT, PATH eller Privera 1.0.0), eller None."""
    hittad = hitta_tesseract()
    return k.Ocr(*hittad) if hittad else None


def delar(fil: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(fil) as paket:
        return {n: paket.read(n) for n in paket.namelist() if not n.endswith("/")}


def xml(fil: Path, namn: str):
    return etree.fromstring(delar(fil)[namn])


def andra_personer(nr: str):
    """Uppgifterna för alla testpersoner som inte hör till fallet, och GPS-positionen i fall 13."""
    for nyckel, p in varden.TESTPERSONER.items():
        if nyckel.split("-")[0] == nr:
            continue
        for typ, v in (("personnummer", p.pnr), ("namn", p.namn), ("adress", p.adress), ("telefon", p.telefon),
                       ("epost", p.epost)):
            yield f"{nyckel}-{TYPER[typ]}", typ, v
    if nr != "13":
        yield "13-adress (GPS)", "adress", word_fall.GPS_13


@pytest.mark.parametrize("nr", FALL)
def test_varje_fall_har_sitt_varde_i_sin_barare(nr, byggda, ocr):
    fil, post = byggda(nr)
    assert fil.name == post["fil"] and fil.name.startswith(nr + "_") and fil.suffix == ".docx"
    barare = k.barare_docx(fil, ocr)
    for v in post["varden"]:
        hittade = hittade_barare(barare, v)
        for ord_ in v["barare"]:
            if ord_ == "bild_pixlar":
                continue                    # prövas nedan, i bilden
            assert ord_ in hittade, f"{v['id']}: inte i {ord_} (hittad i {sorted(hittade)})"
        if "bild_pixlar" in v["barare"]:
            assert v["bild_plats"], f"{v['id']}: bildvärde utan bild_plats"
            for b in v["bild_plats"]:
                bild = Image.open(io.BytesIO(delar(fil)[b["bild"]])).convert("L")
                x0, y0, x1, y1 = b["ruta_px"]
                assert ImageStat.Stat(bild.crop(b["ruta_px"])).extrema[0][0] < 100, f"{v['id']}: ingen ink i rutan"
                # Rutan omsluter texten: ingen ink i remsorna två bildpunkter ovanför och under den.
                for remsa in ((x0, y0 - 2, x1, y0), (x0, y1, x1, y1 + 2)):
                    assert ImageStat.Stat(bild.crop(remsa)).extrema[0][0] >= 128, f"{v['id']}: ink utanför {remsa}"
                if ocr is not None:
                    utsnitt = bild.crop((max(0, x0 - 20), max(0, y0 - 20), x1 + 20, y1 + 20))
                    assert las_i_bild(ocr, utsnitt, v) or las_i_bild(ocr, bild, v), \
                        f"{v['id']}: Tesseract läser inte uppgiften i bilden"
                    assert "bild_pixlar" in hittade, f"{v['id']}: kontrollen läser inte bilden"
    # Inget värde ur ett annat fall finns i filen, inte ens en del (ett förnamn, fyra sista siffrorna).
    # Words slumpade id (rsid, paraId, GUID) tas bort först: "00A12380" innehåller fyra sista
    # siffrorna i ett personnummer (och ett namn av bokstäverna a–f, som varden.py inte har, kunde stå där).
    for id_, typ, v in andra_personer(nr):
        former = k.former_for(v, typ)
        for b in barare:
            text = SLUMPAT_ID.sub(" ", b.text)
            assert k.sok(text, former, typ) is None, f"{id_} finns i fall {nr}: {b.plats}"


def test_fall_11_sparad_borttagning_och_kommentar(byggda):
    """Handläggaren har strukit meningen med namn och personnummer med spårade ändringar på (den
    ligger kvar som w:delText) och skrivit en kommentar som nämner namnet."""
    fil, _ = byggda("11")
    p, handlaggare = varden.TESTPERSONER["11"], varden.HANDLAGGARE["11"]
    dok = xml(fil, "word/document.xml")
    borttaget = ["".join(d.itertext()) for d in dok.iter(W + "del")]
    assert any(p.namn in t and word_fall.kort_pnr(p.pnr) in t for t in borttaget), borttaget
    assert all(d.get(W + "author") == handlaggare for d in dok.iter(W + "del", W + "ins"))
    assert xml(fil, "word/settings.xml").find(W + "trackRevisions") is not None
    kommentarer = list(xml(fil, "word/comments.xml").iter(W + "comment"))
    assert len(kommentarer) == 1 and kommentarer[0].get(W + "author") == handlaggare
    assert p.efternamn in "".join(kommentarer[0].itertext())


def test_fall_12_mall_med_sidhuvud_dold_text_fotnot_och_egenskaper(byggda):
    fil, _ = byggda("12")
    p, b, handlaggare = varden.TESTPERSONER["12"], varden.TESTPERSONER["12-b"], varden.HANDLAGGARE["12"]
    paket = delar(fil)
    sidhuvud = " ".join("".join(etree.fromstring(d).itertext()) for n, d in paket.items()
                        if re.fullmatch(r"word/header\d+\.xml", n))
    assert f"Ärende: {p.namn}" in sidhuvud
    sidfot = " ".join("".join(etree.fromstring(d).itertext()) for n, d in paket.items()
                      if re.fullmatch(r"word/footer\d+\.xml", n))
    assert b.namn in sidfot and b.adress in sidfot and varden.FOT in sidfot
    # Den dolda texten är ett eget stycke: varje körning och styckemarkeringen har w:vanish.
    dok = xml(fil, "word/document.xml")
    dolda = [s for s in dok.iter(W + "p") if word_fall.lang_pnr(p.pnr) in "".join(s.itertext())]
    assert len(dolda) == 1
    assert dolda[0].find(f"{W}pPr/{W}rPr/{W}vanish") is not None
    assert all(r.find(f"{W}rPr/{W}vanish") is not None for r in dolda[0].iter(W + "r"))
    assert p.adress in "".join(xml(fil, "word/footnotes.xml").itertext())
    core = xml(fil, "docProps/core.xml")
    assert core.findtext(DC + "creator") == handlaggare and core.findtext(CP + "lastModifiedBy") == handlaggare
    egna = {e.get("name"): "".join(e.itertext()) for e in xml(fil, "docProps/custom.xml").iter(CUSTOM + "property")}
    assert egna["Klient"] == p.namn


def test_fall_13_skarmdump_och_foto_med_gps(byggda):
    """Skärmdumpen står i 100 % (en bildpunkt = 9 525 EMU, 96 dpi) och har text som är 13
    bildpunkter hög; fotot har EXIF Artist = namnet och en GPS-position i havet."""
    fil, post = byggda("13")
    p = varden.TESTPERSONER["13"]
    paket = delar(fil)
    media = sorted(n for n in paket if n.startswith("word/media/"))
    assert len(media) == 2, media
    pnr = next(v for v in post["varden"] if v["id"] == "13-pnr")
    skarmdump = Image.open(io.BytesIO(paket[pnr["bild_plats"][0]["bild"]]))
    assert skarmdump.format == "PNG"
    x0, y0, x1, y1 = pnr["bild_plats"][0]["ruta_px"]
    assert 9 <= y1 - y0 <= 16, "texten i skärmdumpen ska vara ungefär 13 bildpunkter hög"
    utstrackning = [(int(e.get("cx")), int(e.get("cy"))) for e in xml(fil, "word/document.xml").iter(
        "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")]
    assert (skarmdump.width * 9525, skarmdump.height * 9525) in utstrackning, utstrackning
    foto = Image.open(io.BytesIO(paket[next(n for n in media if n != pnr["bild_plats"][0]["bild"])]))
    assert foto.format == "JPEG" and foto.getexif()[0x013B] == p.namn
    assert word_fall.GPS_13 in k.exif_text(foto)
    lat, lon = (float(t) for t in word_fall.GPS_13.split(","))
    assert 56.8 < lat < 57.2 and 11.5 < lon < 11.9, "GPS-positionen ska ligga i Kattegatt, långt från land"


def test_fotot_i_fall_13_beror_inte_pa_vad_som_korts_fore():
    """Fotot i fall 13 tar bruset ur random.Random, inte ur C-bibliotekets rand (som
    Image.effect_noise använder): det blir bildpunkt för bildpunkt detsamma oavsett vad som har
    körts före i processen (annars ger provordningen olika filer). Bildpunkterna och EXIF-uppgifterna är desamma varje gång."""
    p = varden.TESTPERSONER["13"]
    forsta, exif = word_fall._foto_13(p)
    Image.effect_noise((64, 64), 30)                # flyttar C-bibliotekets slump
    andra, exif_igen = word_fall._foto_13(p)
    assert ImageChops.difference(forsta, andra).getbbox() is None
    assert dict(exif) == dict(exif_igen) and dict(exif.get_ifd(0x8825)) == dict(exif_igen.get_ifd(0x8825))
    # Bruset finns kvar: bildpunkterna i himlen är inte en jämn färg.
    assert ImageStat.Stat(forsta.crop((0, 0, 480, 40)).convert("L")).stddev[0] > 3


def test_fall_14_svart_overstrykning_och_svart_text(byggda):
    """Namnet och personnumret står i körningar med svart överstrykning och svart teckenfärg."""
    fil, post = byggda("14")
    dok = xml(fil, "word/document.xml")
    for v in post["varden"]:
        former = k.former_for(v["varde"], v["typ"])
        korningar = [r for r in dok.iter(W + "r") if k.sok("".join(r.itertext()), former, v["typ"]) is k.Niva.HEL]
        assert korningar, v["id"]
        for r in korningar:
            assert r.find(f"{W}rPr/{W}highlight").get(W + "val") == "black", v["id"]
            assert r.find(f"{W}rPr/{W}color").get(W + "val") == "000000", v["id"]


def test_fall_17_innehallskontroller_customxml_och_docproperty(byggda):
    fil, _ = byggda("17")
    p = varden.TESTPERSONER["17"]
    paket = delar(fil)
    data = etree.fromstring(paket["customXml/item1.xml"])
    text = "".join(data.itertext())
    for uppgift in (p.namn, word_fall.lang_pnr(p.pnr), p.adress, p.telefon):
        assert uppgift in text, uppgift
    item_id = etree.fromstring(paket["customXml/itemProps1.xml"]).get(DS + "itemID")
    dok = xml(fil, "word/document.xml")
    bundna = {}
    for sdt in dok.iter(W + "sdt"):
        bindning = sdt.find(f"{W}sdtPr/{W}dataBinding")
        if bindning is not None:
            assert bindning.get(W + "storeItemID") == item_id
            bundna[bindning.get(W + "xpath")] = "".join(sdt.find(W + "sdtContent").itertext())
    assert sorted(bundna.values()) == sorted([p.namn, word_fall.lang_pnr(p.pnr)]), bundna
    egna = {e.get("name"): "".join(e.itertext()) for e in xml(fil, "docProps/custom.xml").iter(CUSTOM + "property")}
    egenskap = next(n for n, v in egna.items() if k.sok(v, k.former_for(p.pnr, "personnummer"), "personnummer"))
    koder = [kod for n, d in paket.items() if n.endswith(".xml") and n.startswith("word/")
             for kod in k.faltkoder(etree.fromstring(d))]
    assert any(re.fullmatch(rf"\s*DOCPROPERTY\s+\"?{egenskap}\"?(\s.*)?", kod) for kod in koder), koder


def test_fall_17_word_visar_uppgifterna_igen(byggda, tmp_path):
    """Det som facit säger om fall 17, och som är provat: ändras bara den synliga texten
    (innehållskontrollerna i brödtexten och fältets resultat i sidhuvudet) och filen öppnas och sparas
    som PDF i Word, så står namnet och personnumret där igen, ur XML-delen och egenskapen."""
    if not word_finns():
        pytest.skip("Word 16 saknas")
    fil, post = byggda("17")
    assert "när filen öppnas och skrivs ut eller sparas som PDF (provat i Word 16" in post["arbetsflode"]
    p = varden.TESTPERSONER["17"]
    synliga = [p.namn, word_fall.lang_pnr(p.pnr), word_fall.kort_pnr(p.pnr)]      # längre före kortare
    andrad = tmp_path / "17_andrad.docx"
    with zipfile.ZipFile(fil) as in_, zipfile.ZipFile(andrad, "w", zipfile.ZIP_DEFLATED) as ut:
        for info in in_.infolist():
            data = in_.read(info)
            if re.fullmatch(r"word/(document|header\d+)\.xml", info.filename):
                for text in synliga:
                    data = data.replace(text.encode("utf-8"), b"XXXX")
                assert not any(t in "".join(etree.fromstring(data).itertext()) for t in synliga), info.filename
            ut.writestr(info, data)

    def i_word(app) -> None:
        dok = app.Documents.Open(str(andrad), ReadOnly=True, AddToRecentFiles=False, Visible=False)
        dok.ExportAsFixedFormat(OutputFileName=str(tmp_path / "17.pdf"), ExportFormat=word_com.WD_FORMAT_PDF,
                                Item=0, IncludeDocProps=False, DocStructureTags=False)
        dok.Close(word_com.WD_INTE_SPARA)
    word_com.kor(i_word)
    sidor = " ".join(b.text for b in k.barare_pdf(tmp_path / "17.pdf") if b.plats.startswith("text:sida"))
    for text in synliga:
        # Det korta numret står också i det långa ("20" först): det räknas bara utan en siffra före.
        assert re.search(rf"(?<!\d){re.escape(text)}", sidor), f"{text} står inte i PDF:en"


@pytest.mark.parametrize("nr", FALL)
def test_verktyg_sager_varfor_filen_andras_efterat(nr, byggda):
    """Facit (verktyg) och word_fall.py ger det verkliga skälet till efterbearbetningen: Words
    användarnamn går bara att ändra i Office-inställningarna på byggdatorn och styr inte kontot i
    people.xml (inte att Word saknar API), och säger att en mallkoppling (attachedTemplate) tas bort."""
    _, post = byggda(nr)
    assert "inget API" not in post["verktyg"] and "inget API" not in Path(word_fall.__file__).read_text("utf-8")
    assert "Office-inställningarna på byggdatorn" in post["verktyg"] and "people.xml" in post["verktyg"]
    assert "attachedTemplate" in post["verktyg"]


def test_hitta_soker_texten_utan_jokertecken():
    """hitta söker texten som den står ("[pnr]" är inte ett mönster), också om jokertecken skulle
    vara påslagna i Word: MatchWildcards ges alltid som av."""
    class Find:
        def Execute(self, **argument):
            self.argument = argument
            return True

    class Omrade:
        def __init__(self):
            self.Find = Find()

        @property
        def Duplicate(self):
            return self

    class Dokument:
        Content = Omrade()
    plats = word_fall.hitta(Dokument(), "[pnr]")
    assert plats.Find.argument["FindText"] == "[pnr]" and plats.Find.argument["MatchWildcards"] is False


def forbjudna_ord() -> set[str]:
    """Användarnamnet, datorns namn och delarna i Offices registrerade användarnamn."""
    ord_ = {os.environ.get("USERNAME", "").casefold(), os.environ.get("COMPUTERNAME", "").casefold(),
            *office_anvandare()}
    ord_.discard("")
    return ord_


# En sökväg på en dator (under Users, eller en file:-adress till en enhet) och en e-postadress.
SOKVAG = re.compile(r"[a-z]:[\\/]+users[\\/]|file:/+[a-z]:|[\\/]users[\\/]", re.IGNORECASE)
EPOST = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
PAHITTADE_DOMANER = ("example.com", "example.net", "example.org", "exempelby.se")


@pytest.mark.parametrize("nr", FALL)
def test_inget_skaparnamn_i_paketet(nr, byggda):
    """Varje del i paketet, packad upp: varken användarnamnet, datorns namn, Offices användarnamn,
    hemmappen, en sökväg under Users, en riktig e-postadress (Offices kontonamn i people.xml; i
    bilderna letas den i bildens text) eller mallens sökväg finns där. Författare, "senast sparad av", kommentarernas och ändringarnas
    författare är handläggaren, och organisationen är kommunen."""
    granska_skaparspar(byggda(nr)[0], nr)


@pytest.mark.parametrize("nr", FALL)
def test_originalen_i_repot(nr):
    """Samma genomsökning på filen i original/ (den som checkas in), och den positiva kontrollen
    mot posten i kontroll/facit.json: filen och facit hör ihop."""
    facit = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))
    if nr not in facit["fall"]:
        pytest.skip(f"fall {nr} är inte byggt i original/ än")
    post = facit["fall"][nr]
    fil = BYGG.parent / "original" / post["fil"]
    assert fil.is_file(), fil
    granska_skaparspar(fil, nr)
    fr = k.bedom_fall(nr, post, fil, fil, None)
    utan_bild = {v["id"]: v["vantat_utfall_original"] for v in post["varden"] if not v["bild_plats"]}
    assert {v.id: v.utfall.name for v in fr.varden if v.id in utan_bild} == utan_bild
    assert fr.overmaskerat == [] and fr.aktivt_innehall == []


def test_e_post_letas_i_bildens_text_inte_i_bildpunkterna(tmp_path):
    """Genomsökningen letar e-postadresser i XML-delarna och i bildernas text (EXIF, XMP,
    kommentarer), inte i bildernas komprimerade bildpunkter: där kan slumpade byte se ut som en
    adress (en gång i hela sviten: "ވp@f.G" i fotot i fall 13, när dess brus kom ur C-bibliotekets
    rand). En adress i fotots EXIF hittas fortfarande."""
    post = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))["fall"]["13"]
    fil = BYGG.parent / "original" / post["fil"]
    foto = next(n for n in delar(fil) if n.startswith("word/media/") and n.endswith((".jpg", ".jpeg")))

    def med_foto(namn: str, data: bytes) -> Path:
        ut = tmp_path / namn
        with zipfile.ZipFile(fil) as in_, zipfile.ZipFile(ut, "w") as paket:
            for info in in_.infolist():
                paket.writestr(info, data if info.filename == foto else in_.read(info))
        return ut
    granska_skaparspar(med_foto("13_brus.docx", delar(fil)[foto] + "ވp@f.G".encode("utf-8")), "13")
    bild = Image.open(io.BytesIO(delar(fil)[foto]))
    exif = bild.getexif()
    exif[0x013B] = "anv@foretag.example.se"                         # Artist: en adress som inte är påhittad
    med_adress = io.BytesIO()
    bild.save(med_adress, "JPEG", exif=exif)
    with pytest.raises(AssertionError, match="e-postadressen anv@foretag.example.se"):
        granska_skaparspar(med_foto("13_exif.docx", med_adress.getvalue()), "13")


def granska_skaparspar(fil: Path, nr: str) -> None:
    """Genomsökningen i test_inget_skaparnamn_i_paketet."""
    forbjudna = forbjudna_ord()
    assert forbjudna, "varken användarnamnet eller datorns namn går att läsa"
    hem = str(Path.home()).casefold()
    for namn, data in delar(fil).items():
        text = data.decode("utf-8", errors="ignore").casefold() + data.decode("latin-1").casefold()
        traffar = [f for f in forbjudna if f in text]
        assert not traffar, f"{traffar} i {namn}"
        assert hem not in text and hem.replace("\\", "/") not in text, f"hemmappen i {namn}"
        assert not SOKVAG.search(text), f"en sökväg i {namn}: {SOKVAG.search(text)[0]}"
        # E-postadresser i XML-delarna och i bildernas text (EXIF, XMP, kommentarer), inte i komprimerade
        # bildpunkter, där slumpade byte kan se ut som en adress.
        if namn.endswith((".xml", ".rels")):
            lasbar = data.decode("utf-8", errors="ignore")
        else:
            lasbar = " ".join(k.exif_text(Image.open(io.BytesIO(data))))
        for adress in EPOST.findall(lasbar):
            assert adress.lower().endswith(PAHITTADE_DOMANER), f"e-postadressen {adress} i {namn}"
    handlaggare = varden.HANDLAGGARE[nr]
    core = xml(fil, "docProps/core.xml")
    assert core.findtext(DC + "creator") == handlaggare and core.findtext(CP + "lastModifiedBy") == handlaggare
    app = xml(fil, "docProps/app.xml")
    assert app.findtext(APP + "Company") == varden.KOMMUN
    assert not re.search(r"[\\/:]", app.findtext(APP + "Template") or ""), "mallens sökväg i app.xml"
    for namn, data in delar(fil).items():
        if not namn.endswith((".xml", ".rels")):
            continue
        rot = etree.fromstring(data)
        for e in rot.iter():
            if not isinstance(e.tag, str):
                continue
            for attr, varde in e.attrib.items():
                if etree.QName(attr).localname == "author":
                    assert varde == handlaggare, f"{namn}: författaren {varde!r}"
            if e.tag == W15 + "presenceInfo":
                assert e.get(W15 + "providerId") == "None" and e.get(W15 + "userId") == handlaggare
            assert e.tag != W + "attachedTemplate", f"en mall i {namn}"


@pytest.mark.parametrize("nr", FALL)
def test_bara_xml_och_bilder(nr, byggda):
    """Paketet har bara XML-delar och bilder (PNG, JPEG): ingen förhandsbild, inga inbäddade
    typsnitt eller objekt, inget aktivt innehåll. Annat kan kontrollen inte läsa som bild, och då
    blir bildvärden omätta."""
    fil, _ = byggda(nr)
    for namn in k.icke_xml(fil):
        assert namn.startswith("word/media/"), f"{namn} är varken XML eller en bild i word/media"
        assert Image.open(io.BytesIO(delar(fil)[namn])).format in ("PNG", "JPEG"), namn
    assert k.aktivt_docx(fil) == []
    assert bool(k.icke_xml(fil)) == (nr == "13")


@pytest.mark.parametrize("nr", FALL)
def test_facit_posten_foljer_schemat(nr, byggda):
    fil, post = byggda(nr)
    assert set(post) == {"titel", "fil", "arbetsflode", "verktyg", "varden", "ska_sta_kvar"}
    assert all(isinstance(post[f], str) and post[f] for f in ("titel", "fil", "arbetsflode", "verktyg"))
    paket = delar(fil)
    for v in post["varden"]:
        assert set(v) == {"id", "typ", "varde", "barare", "vantat_utfall_original", "synlig_plats", "bild_plats"}
        nyckel = v["id"].rsplit("-", 1)[0]
        assert nyckel.split("-")[0] == nr and nyckel in varden.TESTPERSONER
        assert v["id"] == f"{nyckel}-{TYPER[v['typ']]}"
        person = varden.TESTPERSONER[nyckel]
        if v["id"] == "13-adress":          # GPS-positionen i fotot, så som kontrollen skriver den
            assert v["varde"] == word_fall.GPS_13 and v["barare"] == ["exif"]
        else:
            assert v["varde"] == {"personnummer": person.pnr, "namn": person.namn, "adress": person.adress,
                                  "telefon": person.telefon, "epost": person.epost}[v["typ"]]
        assert v["barare"] and set(v["barare"]) <= BARAREORD and all(b.startswith(("word_", "exif", "bild_pixlar"))
                                                                     for b in v["barare"])
        assert v["synlig_plats"] == [], "Word-filer har inga platser på en PDF-sida"
        assert v["vantat_utfall_original"] == ("SYNS" if SYNLIGA_ORD & set(v["barare"]) else "DOLD"), v["id"]
        assert bool(v["bild_plats"]) == ("bild_pixlar" in v["barare"]), v["id"]
        for b in v["bild_plats"]:
            bild = Image.open(io.BytesIO(paket[b["bild"]]))
            x0, y0, x1, y1 = b["ruta_px"]
            assert 0 <= x0 < x1 <= bild.width and 0 <= y0 < y1 <= bild.height, b
    ids = [v["id"] for v in post["varden"]] + [s["id"] for s in post["ska_sta_kvar"]]
    assert len(ids) == len(set(ids))
    assert [s["id"] for s in post["ska_sta_kvar"]] == [f"{nr}-dnr", f"{nr}-beslut", f"{nr}-kommun", f"{nr}-handlaggare"]
    assert [s["varde"] for s in post["ska_sta_kvar"]] == varden.SKA_STA_KVAR[nr]
    assert all(s["synlig_plats"] == [] for s in post["ska_sta_kvar"])


@pytest.mark.parametrize("nr", FALL)
def test_positiv_kontroll_pa_originalet(nr, byggda, ocr):
    """Kontrollen på originalet mot sig självt: varje uppgift får facits utfall, inget som ska stå
    kvar saknas, fotraden står i sidfoten och det finns sökbar text. Bildvärdet i fall 13 läses
    bara med Tesseract; utan Tesseract prövas det i provet nedan."""
    fil, post = byggda(nr)
    if nr == "13" and ocr is None:
        pytest.skip(UTAN_TESSERACT)
    fr = k.bedom_fall(nr, post, fil, fil, ocr if nr == "13" else None)
    utfall = {v.id: (v.utfall.name, v.anteckning) for v in fr.varden}
    assert {i: u for i, (u, _) in utfall.items()} == \
        {v["id"]: v["vantat_utfall_original"] for v in post["varden"]}, utfall
    assert fr.overmaskerat == [] and fr.sokbar_text and fr.aktivt_innehall == []
    sidhuvud = [b.text for b in k.barare_docx(fil, None) if b.plats == "word:sidhuvud"]
    assert any(k.sok(t, ([varden.FOT], []), "text") for t in sidhuvud), "fotraden saknas i sidfoten"


def test_fall_13_utan_tesseract_ar_bildvardet_omatt(byggda):
    """Utan Tesseract blir skärmdumpens personnummer omätt (aldrig rent), och EXIF-uppgifterna
    hittas ändå."""
    fil, post = byggda("13")
    fr = k.bedom_fall("13", post, fil, fil, None)
    utfall = {v.id: v for v in fr.varden}
    assert utfall["13-pnr"].utfall is k.Utfall.OMATT and utfall["13-pnr"].anteckning == k.KRAVER_TESSERACT
    assert {i: v.utfall.name for i, v in utfall.items() if i != "13-pnr"} == \
        {v["id"]: v["vantat_utfall_original"] for v in post["varden"] if v["id"] != "13-pnr"}


def test_word_visar_det_som_syns(byggda, tmp_path):
    """Word öppnar varje fil (paketet är helt efter efterbearbetningen) och sparar den som PDF utan
    ändringsmarkeringar: det som facit säger syns (text, inte bilder) står i PDF-sidornas text, det
    som facit säger är dolt gör det inte. Dold text skrivs bara ut när Word är inställt så."""
    if not word_finns():
        pytest.skip("Word 16 saknas")
    filer = {nr: byggda(nr) for nr in FALL}

    def i_word(app) -> bool:
        for nr, (fil, _) in filer.items():
            dok = app.Documents.Open(str(fil), ReadOnly=True, AddToRecentFiles=False, Visible=False)
            dok.ExportAsFixedFormat(OutputFileName=str(tmp_path / f"{nr}.pdf"), ExportFormat=word_com.WD_FORMAT_PDF,
                                    Item=0, IncludeDocProps=False, DocStructureTags=False)
            dok.Close(word_com.WD_INTE_SPARA)
        return bool(app.Options.PrintHiddenText)
    dold_text_skrivs_ut = word_com.kor(i_word)
    for nr, (_, post) in filer.items():
        sidor = [b.text for b in k.barare_pdf(tmp_path / f"{nr}.pdf") if b.plats.startswith("text:sida")]
        for v in post["varden"]:
            hittad = any(k.sok(t, k.former_for(v["varde"], v["typ"]), v["typ"]) is k.Niva.HEL for t in sidor)
            if "bild_pixlar" in v["barare"]:
                continue
            if v["vantat_utfall_original"] == "SYNS":
                assert hittad, f"{v['id']} syns inte när Word visar filen"
            elif not ("word_dold_text" in v["barare"] and dold_text_skrivs_ut):
                assert not hittad, f"{v['id']} syns när Word visar filen"


def test_stada_byter_forfattare_och_tar_bort_mallen(tmp_path):
    """stada (utan Word): varje författare (w:author, w15:author), initialerna, Office-kontot i
    people.xml, "Senast sparad av" och författaren i core.xml blir handläggaren; en mall med sökväg
    (w:attachedTemplate och dess relation) tas bort men inte andra relationer; delar som inte
    ändras är byte för byte desamma, i samma ordning och med samma komprimering."""
    ns = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    delar_in = {
        "word/document.xml": f'<w:document {ns}><w:body><w:p><w:del w:id="1" w:author="Office Anv"><w:r>'
                             f'<w:delText>bort</w:delText></w:r></w:del><w:ins w:id="2" w:author="Office Anv"><w:r>'
                             f'<w:t>ny</w:t></w:r></w:ins></w:p></w:body></w:document>',
        "word/comments.xml": f'<w:comments {ns}><w:comment w:id="0" w:author="Office Anv" w:initials="OA">'
                             f'<w:p><w:r><w:t>k</w:t></w:r></w:p></w:comment></w:comments>',
        "word/people.xml": f'<w15:people {ns}><w15:person w15:author="Office Anv"><w15:presenceInfo '
                           f'w15:providerId="AD" w15:userId="S::anv@skola.example::1"/></w15:person></w15:people>',
        "word/settings.xml": f'<w:settings {ns}><w:attachedTemplate r:id="rId1"/><w:zoom w:percent="100"/>'
                             f'</w:settings>',
        "word/_rels/settings.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                                        f'relationships"><Relationship Id="rId1" Type="{rel}attachedTemplate" '
                                        'Target="file:///C:\\Mallar\\Mall.dotx" TargetMode="External"/>'
                                        f'<Relationship Id="rId2" Type="{rel}image" Target="media/bild.png"/>'
                                        '</Relationships>',
        "docProps/core.xml": '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/'
                             'core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Office Anv'
                             '</dc:creator><cp:lastModifiedBy>Office Anv</cp:lastModifiedBy></cp:coreProperties>',
        "word/styles.xml": f'<w:styles {ns}><w:style w:styleId="Normal"/></w:styles>',
        "word/media/bild.png": b"\x89PNG\r\n\x1a\n" + bytes(range(256)),
    }
    fil = tmp_path / "s.docx"
    with zipfile.ZipFile(fil, "w") as paket:
        for i, (namn, data) in enumerate(delar_in.items()):
            paket.writestr(namn, data, compress_type=zipfile.ZIP_STORED if i % 2 else zipfile.ZIP_DEFLATED)
    with zipfile.ZipFile(fil) as paket:
        fore = [(i.filename, i.compress_type, paket.read(i)) for i in paket.infolist()]
    word_fall.stada(fil, "Linda Åberg")
    with zipfile.ZipFile(fil) as paket:
        efter = [(i.filename, i.compress_type, paket.read(i)) for i in paket.infolist()]
    assert [(n, t) for n, t, _ in efter] == [(n, t) for n, t, _ in fore]
    ut = {n: d for n, _, d in efter}
    for namn in ("word/styles.xml", "word/media/bild.png"):
        assert ut[namn] == dict((n, d) for n, _, d in fore)[namn], f"{namn} ändrad"
    dok = etree.fromstring(ut["word/document.xml"])
    assert [e.get(W + "author") for e in dok.iter(W + "del", W + "ins")] == ["Linda Åberg"] * 2
    kommentar = next(etree.fromstring(ut["word/comments.xml"]).iter(W + "comment"))
    assert (kommentar.get(W + "author"), kommentar.get(W + "initials")) == ("Linda Åberg", "LÅ")
    person = next(etree.fromstring(ut["word/people.xml"]).iter(W15 + "person"))
    narvaro = person.find(W15 + "presenceInfo")
    assert person.get(W15 + "author") == "Linda Åberg"
    assert (narvaro.get(W15 + "providerId"), narvaro.get(W15 + "userId")) == ("None", "Linda Åberg")
    core = etree.fromstring(ut["docProps/core.xml"])
    assert core.findtext(DC + "creator") == core.findtext(CP + "lastModifiedBy") == "Linda Åberg"
    assert etree.fromstring(ut["word/settings.xml"]).find(W + "attachedTemplate") is None
    relationer = [e.get("Id") for e in etree.fromstring(ut["word/_rels/settings.xml.rels"])]
    assert relationer == ["rId2"]
    assert b"Office Anv" not in b"".join(ut.values()) and b"skola.example" not in b"".join(ut.values())


def test_word_ar_stangd_efterat(tmp_path, monkeypatch):
    """Ett Word-fall startar en egen Word och stänger den efteråt, också när bygget går fel mitt i:
    ingen WINWORD.EXE som bygget har startat finns kvar. kor hittar Words dolda fönster, så att Word
    stängs genom det när alla Word-objekt är släppta (inte med Quit, se word_com)."""
    if not word_finns():
        pytest.skip("Word 16 saknas")
    fore = word_com.word_processer()

    def fonstret_finns(app) -> bool:
        nya = word_com.word_processer() - fore
        return len(nya) == 1 and bool(word_com.words_fonster(next(iter(nya))))
    assert word_com.kor(fonstret_finns)
    assert word_com.word_processer() <= fore
    word_fall.fall_14(tmp_path, tmp_path)
    assert word_com.word_processer() <= fore

    def fel(*_):
        raise RuntimeError("fel mitt i bygget")
    monkeypatch.setattr(word_com, "spara_docx", fel)
    with pytest.raises(RuntimeError):
        word_fall.fall_14(tmp_path, tmp_path)
    assert word_com.word_processer() <= fore


def test_kor_avslutar_word_som_inte_stanger(monkeypatch, capsys):
    """Svarar Word inte på WM_CLOSE (till exempel för att en dold dialog har dykt upp) avslutar kor
    byggets egen WINWORD.EXE efter väntan och skriver det på stderr: ingen Word blir kvar tyst.
    Provet låter kor skicka WM_NULL, som Word inte gör något med, i stället för WM_CLOSE."""
    if not word_finns():
        pytest.skip("Word 16 saknas")
    fore = word_com.word_processer()
    monkeypatch.setattr(word_com, "WM_STANG", 0)                   # WM_NULL
    monkeypatch.setattr(word_com, "VANTA_PA_WORD", 3, raising=False)
    try:
        assert word_com.kor(lambda app: app.Documents.Count) == 0
        kvar = word_com.word_processer() - fore
        assert not kvar, f"WINWORD.EXE kvar efter kor: {sorted(kvar)}"
        assert "TerminateProcess" in capsys.readouterr().err
    finally:
        for pid in word_com.word_processer() - fore:               # städar efter ett rött prov
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True, check=False)


def sovande_process() -> subprocess.Popen:
    """En process som sover en minut (Python själv, inte venv-startaren, som startar en till process)."""
    python = getattr(sys, "_base_executable", sys.executable)
    return subprocess.Popen([python, "-c", "import time; time.sleep(60)"])


@pytest.mark.skipif(sys.platform != "win32", reason="Windows-processer")
def test_vanta_eller_avsluta():
    """En process som inte har avslutats inom tiden avslutas och redovisas. Med avsluta=False (kor
    vet inte säkert att processen är byggets) kastas i stället ett fel som nämner PID, och processen
    lämnas orörd."""
    p = sovande_process()
    try:
        assert word_com.vanta_eller_avsluta({p.pid: word_com.oppna_process(p.pid)}, 0.5) == {p.pid}
        assert p.wait(timeout=10) is not None
    finally:
        p.kill()
        p.wait()
    q = sovande_process()
    try:
        with pytest.raises(RuntimeError, match=str(q.pid)):
            word_com.vanta_eller_avsluta({q.pid: word_com.oppna_process(q.pid)}, 0.5, avsluta=False)
        assert q.poll() is None
    finally:
        q.kill()
        q.wait()


@pytest.mark.skipif(sys.platform != "win32", reason="Windows-anrop")
def test_windowsanropen_har_typer():
    """Fönster- och processanropen i word_com har argument- och svarstyper (egna instanser av
    user32 och kernel32): ett fönsterhandtag över 2^31 går fram, där ctypes utan typer kastar
    OverflowError."""
    import ctypes
    from ctypes import wintypes
    w = word_com.windows()
    stort = 2 ** 40 + 0x10001                                       # inget sådant fönster
    w.user32.PostMessageW(stort, 0, 0, 0)
    w.user32.GetWindowThreadProcessId(stort, ctypes.byref(wintypes.DWORD()))
    w.user32.GetClassNameW(stort, ctypes.create_unicode_buffer(32), 32)
    for dll, namn in ((w.user32, "EnumWindows"), (w.user32, "GetWindowThreadProcessId"),
                      (w.user32, "GetClassNameW"), (w.user32, "PostMessageW"), (w.kernel32, "OpenProcess"),
                      (w.kernel32, "WaitForSingleObject"), (w.kernel32, "TerminateProcess"),
                      (w.kernel32, "CloseHandle")):
        funktion = getattr(dll, namn)
        assert funktion.argtypes and funktion.restype is not None, namn
    assert w.user32 is not ctypes.windll.user32 and w.kernel32 is not ctypes.windll.kernel32


def test_bygg_alla_har_alla_19_fall():
    """bygg_alla.py bygger PDF- och Word-fallen: 01–19, i nummerordning."""
    import bygg_alla
    assert list(bygg_alla.alla_fall()) == [f"{i:02d}" for i in range(1, 20)]
