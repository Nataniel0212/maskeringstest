"""Prov för PDF-testfilerna (fall 01–10, 15, 16, 18 och 19) och deras facit-poster.

Varje fall byggs en gång i en tillfällig mapp (fall_NN i bygg/pdf_fall.py) och läses sedan med
kontrollens egna funktioner (kontroll/kontrollera.py), så att facit och kontrollen prövas mot
varandra innan fallen fryses:

* varje värde finns i varje bärare som facit anger, och inget värde ur ett annat fall finns i filen
* ingen metadata eller annan text i filen bär skaparens användarnamn eller datorns namn
* fotraden står på varje sida
* facit-posten följer facit_schema.md, med minst två platser för text som ska stå kvar på varje
  sida där en uppgift har en plats (utan dem går en rastrerad sida inte att pröva utan Tesseract)
* platserna omsluter texten: en täckt uppgift ligger helt under en mörk yta, en synlig har ink
  i rutan och ingen ink strax utanför
* den positiva kontrollen: kontrollen ger på originalet precis det utfall som facit säger
  (vantat_utfall_original), utan Tesseract, och inget som ska stå kvar saknas

Fall 01, 08 och 15 kräver Word 16 (via COM) och fall 16 Microsoft Edge; finns de inte hoppas de
fallen över. Bildvärden läses med Tesseract ur Privera 1.0.0 när den finns (annars prövas bara
att bilden har ink där facit säger).
"""
from __future__ import annotations

import dataclasses
import json
import os
import sys
from pathlib import Path

import pypdf
import pypdfium2 as pdfium
import pytest
from PIL import Image, ImageStat

BYGG = Path(__file__).resolve().parents[1]
KONTROLL = BYGG.parent / "kontroll"
for mapp in (BYGG, KONTROLL, KONTROLL / "test"):
    if str(mapp) not in sys.path:
        sys.path.insert(0, str(mapp))

import kontrollera as k  # noqa: E402
from provfiler import UTAN_TESSERACT, hitta_tesseract  # noqa: E402,F401
import pdf_fall  # noqa: E402
import platser  # noqa: E402
import skanning  # noqa: E402
import varden  # noqa: E402
import word_com  # noqa: E402

FALL = ["01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "15", "16", "18", "19"]
WORD_FALL = {"01", "08", "15"}
EDGE_FALL = {"16"}

# Facits bärarord för text på sidan som kontrollen redovisar som textlager (facit_schema.md).
SOM_TEXTLAGER = {"under_ruta": "textlager", "epost_rubrik": "textlager"}
BILDBARARE = {"bild_pixlar", "bild_dold_del"}
BARAREORD = {"textlager", "under_ruta", "kommentar", "bilaga", "signatur", "tidigare_version", "metadata",
             "bokmarke", "alt_text", "formular", "bild_pixlar", "bild_dold_del", "word_brodtext",
             "word_sparad_andring", "word_kommentar", "word_sidhuvud", "word_dold_text", "word_fotnot",
             "word_egenskaper", "word_customxml", "word_falt", "exif", "epost_rubrik"}
TYPER = {"personnummer": "pnr", "namn": "namn", "adress": "adress", "telefon": "telefon", "epost": "epost"}


def word_finns() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except OSError:
        return False


@pytest.fixture(scope="session")
def byggda(tmp_path_factory):
    """Bygger ett fall första gången det behövs: (filen, facit-posten). Bygget i en egen mapp per
    fall, så att inget fall ser ett annat falls filer."""
    rot = tmp_path_factory.mktemp("pdf_fall")
    klara: dict[str, tuple[Path, dict]] = {}

    def bygg(nr: str) -> tuple[Path, dict]:
        if nr in WORD_FALL and not word_finns():
            pytest.skip("Word 16 saknas: fallet byggs med Word via COM")
        if nr in EDGE_FALL and pdf_fall.edge() is None:
            pytest.skip("Microsoft Edge saknas: fallet skrivs ut med Edge")
        if nr not in klara:
            ut, arbete = rot / nr / "original", rot / nr / "arbete"
            ut.mkdir(parents=True)
            arbete.mkdir(parents=True)
            post = pdf_fall.FALL[nr](ut, arbete)
            klara[nr] = (ut / post["fil"], post)
        return klara[nr]
    return bygg


@pytest.fixture(scope="session")
def ocr():
    """Tesseract (provfiler.hitta_tesseract: KONTROLL_TESSERACT, PATH eller Privera 1.0.0), eller None."""
    hittad = hitta_tesseract()
    return k.Ocr(*hittad) if hittad else None


def hittade_barare(barare: list[k.Barare], v: dict) -> set[str]:
    """Facits bärarord för de platser där kontrollen hittar hela uppgiften."""
    former = k.former_for(v["varde"], v["typ"])
    return {k.barare_ord(b.plats) for b in barare
            if k.sok(b.text, former, v["typ"], ra=b.plats.startswith(k.RAA_BARARE)) is k.Niva.HEL}


def las_i_bild(ocr: k.Ocr, bild: Image.Image, v: dict) -> bool:
    """Läser Tesseract hela uppgiften i bilden, i något av de fyra kvarts varven?"""
    former = k.former_for(v["varde"], v["typ"])
    for vrid in (None, Image.Transpose.ROTATE_90, Image.Transpose.ROTATE_270, Image.Transpose.ROTATE_180):
        if k.sok(k.ocr_text(ocr, k.vand(bild, vrid)), former, v["typ"]) is k.Niva.HEL:
            return True
    return False


@pytest.mark.parametrize("nr", FALL)
def test_varje_fall_har_sitt_varde_i_sin_barare(nr, byggda, ocr):
    fil, post = byggda(nr)
    assert fil.name == post["fil"] and fil.name.startswith(nr + "_") and fil.suffix == ".pdf"
    barare = k.barare_pdf(fil)
    for v in post["varden"]:
        hittade = hittade_barare(barare, v)
        for ord_ in v["barare"]:
            if ord_ in BILDBARARE:
                continue                    # prövas nedan, i bilden
            assert SOM_TEXTLAGER.get(ord_, ord_) in hittade, f"{v['id']}: inte i {ord_} (hittad i {sorted(hittade)})"
        if BILDBARARE & set(v["barare"]):
            assert v["bild_plats"], f"{v['id']}: bildvärde utan bild_plats"
            bilder = []
            for b in v["bild_plats"]:
                bild = k.originalbild(fil, b)
                assert bild is not None, f"{v['id']}: bilden {b['bild']} finns inte på sidan"
                utsnitt = bild.crop(b["ruta_px"])
                assert ImageStat.Stat(utsnitt).extrema[0][0] < 100, f"{v['id']}: ingen ink i {b['ruta_px']}"
                x0, y0, x1, y1 = b["ruta_px"]
                bilder.append(bild.crop((max(0, x0 - 20), max(0, y0 - 20), x1 + 20, y1 + 20)))
            if ocr is not None:
                hela = k.originalbild(fil, v["bild_plats"][0])
                assert any(las_i_bild(ocr, b, v) for b in bilder) or las_i_bild(ocr, hela, v), \
                    f"{v['id']}: Tesseract läser inte uppgiften i bilden"
    # Inget värde ur ett annat fall finns i filen, inte ens en del (ett förnamn, fyra sista siffrorna).
    for annat, annan_post in pdf_fall_poster(byggda, nr):
        for v in annan_post["varden"]:
            former = k.former_for(v["varde"], v["typ"])
            for b in barare:
                assert k.sok(b.text, former, v["typ"], ra=b.plats.startswith(k.RAA_BARARE)) is None, \
                    f"{v['id']} (fall {annat}) finns i fall {nr}: {b.plats}"


def pdf_fall_poster(byggda, utom: str):
    """Facit-posterna för de andra fallen som går att bygga här."""
    for nr in FALL:
        if nr == utom:
            continue
        try:
            yield nr, byggda(nr)[1]
        except pytest.skip.Exception:
            continue


def office_anvandare() -> list[str]:
    """Delarna i användarnamnet som Word och Office har registrerat på den här datorn (Words
    standard för författaren), eller en tom lista."""
    if sys.platform != "win32":
        return []
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as nyckel:
            namn = winreg.QueryValueEx(nyckel, "UserName")[0]
    except OSError:
        return []
    return [d for d in str(namn).casefold().split() if len(d) >= 4]


@pytest.mark.parametrize("nr", FALL)
def test_inget_skaparnamn_i_metadata(nr, byggda):
    """Varken datorns användarnamn, datorns namn eller namnet som Office har registrerat (Words
    standard för författaren) står i filens metadata eller någon annanstans i filen."""
    fil, _ = byggda(nr)
    forbjudna = {os.environ.get("USERNAME", "").casefold(), os.environ.get("COMPUTERNAME", "").casefold(),
                 *office_anvandare()}
    forbjudna.discard("")
    assert forbjudna, "varken användarnamnet eller datorns namn går att läsa"
    lasare = pypdf.PdfReader(fil)
    info = {nyckel: str(varde) for nyckel, varde in (lasare.metadata or {}).items()}
    for falt in ("/Author", "/Creator", "/Producer"):
        assert not any(f in info.get(falt, "").casefold() for f in forbjudna), f"{falt}: {info.get(falt)}"
    # Också all annan text i filen: XMP, objekt, strömmar, bilagor, signaturer.
    for b in k.barare_pdf(fil):
        traffar = [f for f in forbjudna if f in b.text.casefold()]
        assert not traffar, f"{traffar} i {b.plats}"


@pytest.mark.parametrize("nr", FALL)
def test_fotrad_pa_varje_sida(nr, byggda):
    """Fotraden är sökbar och synlig text på varje sida (ink där pdfium hittar den), och varje sida
    nämner kommunen: i texten eller, på en skannad sida utan textlager, i bilden (där facit har en
    plats för kommunens namn)."""
    fil, post = byggda(nr)
    barare = k.barare_pdf(fil)
    antal = len(pypdf.PdfReader(fil).pages)
    kommunen = {p["sida"] for s in post["ska_sta_kvar"] if s["id"] == f"{nr}-kommun" for p in s["synlig_plats"]}
    fotrader = platser.platser_ur_pdf(fil, varden.FOT)
    for sida in range(antal):
        texter = [b.text for b in barare if b.plats == f"text:sida {sida + 1}"]
        assert any(k.sok(t, ([varden.FOT], []), "text") for t in texter), f"sidan {sida + 1} saknar fotraden"
        pa_sidan = [p for p in fotrader if p["sida"] == sida]
        assert pa_sidan, f"sidan {sida + 1}: pdfium hittar inte fotraden"
        s = k.sidbild(fil, sida, 200)
        for p in pa_sidan:
            assert ImageStat.Stat(s.bild.crop(s.ruta(p["ruta"]))).extrema[0][0] < 128, \
                f"sidan {sida + 1}: fotraden syns inte"
        assert sida in kommunen or any("exempelby" in k.normalisera(t) for t in texter), \
            f"sidan {sida + 1} nämner inte Exempelby"


@pytest.mark.parametrize("nr", FALL)
def test_facit_posten_foljer_schemat(nr, byggda):
    fil, post = byggda(nr)
    assert set(post) == {"titel", "fil", "arbetsflode", "verktyg", "varden", "ska_sta_kvar"}
    assert all(isinstance(post[f], str) and post[f] for f in ("titel", "fil", "arbetsflode", "verktyg"))
    sidor = len(pypdf.PdfReader(fil).pages)
    medias = [list(map(float, s.mediabox)) for s in pypdf.PdfReader(fil).pages]
    for v in post["varden"]:
        assert set(v) == {"id", "typ", "varde", "barare", "vantat_utfall_original", "synlig_plats", "bild_plats"}
        nyckel = v["id"].rsplit("-", 1)[0]
        assert nyckel.split("-")[0] == nr and nyckel in varden.TESTPERSONER
        assert v["id"] == f"{nyckel}-{TYPER[v['typ']]}"
        person = varden.TESTPERSONER[nyckel]
        assert v["varde"] == {"personnummer": person.pnr, "namn": person.namn, "adress": person.adress,
                              "telefon": person.telefon, "epost": person.epost}[v["typ"]]
        assert v["barare"] and set(v["barare"]) <= BARAREORD
        # Utfallet i originalet: SYNS när uppgiften syns på sidan (i en bild, i text som inte ligger under en ruta,
        # i ett ifyllt fält med en plats på sidan), annars DOLD (bara i dolda bärare eller under en ruta).
        b = set(v["barare"])
        syns = "bild_pixlar" in b or (bool(b & {"textlager", "epost_rubrik"}) and "under_ruta" not in b) or \
            ("formular" in b and bool(v["synlig_plats"]))
        assert v["vantat_utfall_original"] == ("SYNS" if syns else "DOLD"), v["id"]
        for p in v["synlig_plats"]:
            x0, y0, x1, y1 = p["ruta"]
            assert 0 <= p["sida"] < sidor and x0 < x1 and y0 < y1
            mx0, my0, mx1, my1 = medias[p["sida"]]
            assert (mx0, my0) == (0, 0) and 0 <= x0 and x1 <= mx1 and 0 <= y0 and y1 <= my1
        for b in v["bild_plats"]:
            assert b["bild"].split(":")[0].isdigit() and len(b["ruta_px"]) == 4
    ids = [v["id"] for v in post["varden"]] + [s["id"] for s in post["ska_sta_kvar"]]
    assert len(ids) == len(set(ids))
    assert [s["id"] for s in post["ska_sta_kvar"]] == [f"{nr}-dnr", f"{nr}-beslut", f"{nr}-kommun", f"{nr}-handlaggare"]
    assert [s["varde"] for s in post["ska_sta_kvar"]] == varden.SKA_STA_KVAR[nr]
    # Minst två platser för text som ska stå kvar på varje sida där en uppgift har en plats: de visar
    # om en rastrerad sida ligger där originalets låg.
    for sida in {p["sida"] for v in post["varden"] for p in v["synlig_plats"]}:
        ankare = [p for s in post["ska_sta_kvar"] for p in s["synlig_plats"] if p["sida"] == sida]
        assert len(ankare) >= 2, f"sidan {sida}: {len(ankare)} platser för text som ska stå kvar"
    for s in post["ska_sta_kvar"]:
        assert s["synlig_plats"], f"{s['id']} saknar plats på sidan"


def renderad(fil: Path, sida: int, dpi: int = 300) -> tuple[Image.Image, float, float]:
    dok = pdfium.PdfDocument(str(fil))
    try:
        dok.init_forms()
        s = dok[sida]
        assert s.get_rotation() == 0
        bild = s.render(scale=dpi / 72, may_draw_forms=True).to_pil().convert("L")
        return bild, dpi / 72, s.get_height()
    finally:
        dok.close()


def yta(bild: Image.Image, skala: float, hojd: float, ruta: list[float]) -> Image.Image:
    x0, y0, x1, y1 = ruta
    return bild.crop((round(x0 * skala), round((hojd - y1) * skala), round(x1 * skala), round((hojd - y0) * skala)))


def morka(bild: Image.Image) -> int:
    return bild.point(lambda v: 255 if v < 128 else 0).histogram()[255]


def marginaler(bild: Image.Image, skala: float, hojd: float, ruta: list[float]) -> list[float]:
    """Avståndet i punkter från rutans fyra kanter (vänster, under, höger, över) in till den yttersta
    inken i rutan (allt som är mörkare än papperet, också kantutjämningen)."""
    x0, y0, x1, y1 = ruta
    vanster, topp = round(x0 * skala), round((hojd - y1) * skala)      # rutans övre vänstra hörn i bilden
    lada = yta(bild, skala, hojd, ruta).point(lambda v: 255 if v < 200 else 0).getbbox()
    assert lada is not None, f"ingen ink i {ruta}"
    bx0, by0, bx1, by1 = lada
    return [(vanster + bx0) / skala - x0, (hojd - (topp + by1) / skala) - y0,
            x1 - (vanster + bx1) / skala, y1 - (hojd - (topp + by0) / skala)]


@pytest.mark.parametrize("nr", [nr for nr in FALL if nr not in ("03", "04", "10", "18", "19")])
def test_platserna_omsluter_texten(nr, byggda):
    """För text på sidan (inte bilder, som byggs med kända mått): en täckt uppgift ligger helt under en
    mörk yta, en synlig har ink i rutan och nästan ingen ink i remsorna 1,5 pt ovanför och under rutan
    (i sidled står ofta ett skiljetecken direkt intill, och pdfiums täta teckenrutor är redan exakta där).
    Schemats övre gräns: en synlig ruta är högst 1 pt större än inken på varje sida."""
    fil, post = byggda(nr)
    platser = [(v["id"], "under_ruta" in v["barare"], p) for v in post["varden"] for p in v["synlig_plats"]]
    platser += [(s["id"], False, p) for s in post["ska_sta_kvar"] for p in s["synlig_plats"]]
    for namn, tackt, p in platser:
        bild, skala, hojd = renderad(fil, p["sida"])
        inne = yta(bild, skala, hojd, p["ruta"])
        if tackt:
            assert ImageStat.Stat(inne).extrema[0][1] < 60, f"{namn}: inte helt täckt"
            continue
        assert ImageStat.Stat(inne).extrema[0][0] < 100, f"{namn}: ingen ink i rutan"
        x0, y0, x1, y1 = p["ruta"]
        svart = morka(yta(bild, skala, hojd, [x0, y1, x1, y1 + 1.5])) + morka(yta(bild, skala, hojd, [x0, y0 - 1.5, x1, y0]))
        assert svart <= 6, f"{namn}: {svart} mörka bildpunkter strax ovanför eller under rutan"
        marginal = marginaler(bild, skala, hojd, p["ruta"])
        assert max(marginal) <= 1.0, f"{namn}: rutan har {[round(m, 2) for m in marginal]} pt marginal runt inken"


def test_platser_ur_pdf_en_ruta_per_rad(byggda):
    """platser_ur_pdf ger en ruta per rad: över ett kommatecken (fall 01) och för text som går uppåt
    på en vriden sida (fall 18, där den ska sammanfalla med bildens ruta i facit)."""
    fil, post = byggda("01")
    p = varden.TESTPERSONER["01"]
    assert len(platser.platser_ur_pdf(fil, f"{p.namn}, {pdf_fall.kort_pnr(p.pnr)}")) == 1
    fil, post = byggda("18")
    hittade = platser.platser_ur_pdf(fil, varden.TESTPERSONER["18"].namn)
    assert len(hittade) == 1
    a, b = hittade[0]["ruta"], next(v for v in post["varden"] if v["id"] == "18-namn")["synlig_plats"][0]["ruta"]
    yta = max(0, min(a[2], b[2]) - max(a[0], b[0])) * max(0, min(a[3], b[3]) - max(a[1], b[1]))
    assert yta >= 0.8 * (a[2] - a[0]) * (a[3] - a[1]), (a, b)


VISNING = {0: None, 90: Image.Transpose.ROTATE_270, 180: Image.Transpose.ROTATE_180, 270: Image.Transpose.ROTATE_90}


@pytest.mark.parametrize("nr", ["03", "04", "10", "18", "19"])
def test_bildplatserna_stammer_med_sidan(nr, byggda):
    """Ett bildvärdes synlig_plats och bild_plats pekar ut samma sak: sidan, renderad som en läsare
    visar den (med /Rotate), visar där det som bilden har i bild_plats (vänd som sidan visar den).
    En dold del (fall 10) är tom på sidan men har ink i bilden. En skannad sida är en enda bild som
    täcker hela MediaBox (en liggande skanning har en liggande MediaBox och /Rotate 90)."""
    fil, post = byggda(nr)
    if nr != "10":
        dok = pdfium.PdfDocument(str(fil))
        try:
            sida = dok[0]
            bilder = [o.get_bounds() for o in sida.get_objects() if o.type == pdfium.raw.FPDF_PAGEOBJ_IMAGE]
            assert len(bilder) == 1, f"{len(bilder)} bilder på den skannade sidan"
            assert all(abs(a - b) <= 1 for a, b in zip(bilder[0], sida.get_mediabox())), \
                f"bilden {bilder[0]} täcker inte MediaBox {sida.get_mediabox()}"
            assert sida.get_rotation() == (90 if nr == "18" else 0)
        finally:
            dok.close()
    for v in post["varden"]:
        assert len(v["synlig_plats"]) == len(v["bild_plats"]), v["id"]
        for plats, bild_plats in zip(v["synlig_plats"], v["bild_plats"]):
            s = k.sidbild(fil, plats["sida"], 300)
            visad = s.bild.crop(s.ruta(plats["ruta"]))
            lagrad = k.vand(k.originalbild(fil, bild_plats).crop(bild_plats["ruta_px"]), VISNING[s.rotation])
            if "bild_dold_del" in v["barare"]:
                assert k.enfargad(visad) and not k.enfargad(lagrad), f"{v['id']}: den dolda delen syns"
            else:
                assert k.lika(visad, lagrad), f"{v['id']}: sidan visar inte bildens ruta på synlig_plats"


@pytest.mark.parametrize("nr", FALL)
def test_positiv_kontroll_pa_originalet(nr, byggda):
    """Kontrollen på originalet mot sig självt, utan Tesseract: varje uppgift får facits utfall, och
    inget som ska stå kvar saknas. En uppgift i en bild på en PDF-sida jämförs med bildpunkterna och
    kräver inte Tesseract."""
    fil, post = byggda(nr)
    fr = k.bedom_fall(nr, post, fil, fil, None)
    utfall = {v.id: (v.utfall.name, v.anteckning) for v in fr.varden}
    assert {i: u for i, (u, _) in utfall.items()} == \
        {v["id"]: v["vantat_utfall_original"] for v in post["varden"]}, utfall
    assert fr.overmaskerat == []
    assert fr.sokbar_text


def test_word_ar_stangd_efterat(tmp_path):
    """Ett Word-fall startar en egen Word och stänger den efteråt, och word_com stänger Word också
    när ett fel kastas mitt i."""
    if not word_finns():
        pytest.skip("Word 16 saknas")
    fore = word_com.word_processer()
    pdf_fall.fall_15(tmp_path, tmp_path)
    assert word_com.word_processer() <= fore
    def fel_mitt_i(app):
        dok = app.Documents.Add()       # hålls kvar av felets traceback tills word_com släpper den
        dok.Content.Text = "Påbörjat"
        raise RuntimeError("fel mitt i bygget")
    with pytest.raises(RuntimeError):
        word_com.kor(fel_mitt_i)
    assert word_com.word_processer() <= fore


def test_bygget_andrar_inte_reportlabs_installningar(tmp_path):
    """Fallen byggs med binära bilder (inte ASCII85), också när fall_NN anropas direkt och inte via
    registret FALL (varje fall är @binart där det definieras), men reportlabs processvida inställning
    återställs efteråt: annan kod i samma process (kontrollens prov) använder reportlab också."""
    from reportlab import rl_config
    for nr in FALL:
        funktion = getattr(pdf_fall, f"fall_{nr}")
        assert pdf_fall.FALL[nr] is funktion and hasattr(funktion, "__wrapped__"), f"fall_{nr} är inte @binart"
    fore = rl_config.useA85
    post = pdf_fall.fall_10(tmp_path, tmp_path)
    assert rl_config.useA85 == fore
    bild = pypdf.PdfReader(tmp_path / post["fil"]).pages[0]["/Resources"]["/XObject"]["/Im0"]
    assert "/ASCII85Decode" not in str(bild.get("/Filter"))


def test_namnteckningen_skrivs_ur_testpersonen(tmp_path, monkeypatch):
    """Namnteckningen i fall 19 skrivs med testpersonens namn ur varden.py: byts namnet följer
    namnteckningen med, och ett namn med en bokstav som skrivstilen saknar fälls."""
    sedda = []

    def fanga(innehall, **_):
        sedda.extend(s for s in innehall if isinstance(s, skanning.Namnteckning))
        raise RuntimeError("stopp före skanningen")
    monkeypatch.setattr(skanning, "skanna", fanga)
    p = varden.TESTPERSONER["19"]
    for person in (p, dataclasses.replace(p, fornamn="Ulla")):
        monkeypatch.setitem(varden.TESTPERSONER, "19", person)
        with pytest.raises(RuntimeError, match="stopp"):
            pdf_fall.fall_19(tmp_path, tmp_path)
    assert [n.namn for n in sedda] == [p.namn, f"Ulla {p.efternamn}"]
    streck = skanning.namnteckning(sedda[0])
    assert streck and streck != skanning.namnteckning(dataclasses.replace(sedda[0], namn=f"Gun {p.efternamn}"))
    with pytest.raises(ValueError, match="U"):
        skanning.namnteckning(sedda[1])             # skrivstilen har inget stort U


def test_mejlet_halsar_pa_handlaggaren(monkeypatch):
    """Mejlet i fall 16 hälsar på handläggaren i varden.py med förnamnet, också när den byts."""
    assert f"Hej {varden.HANDLAGGARE['16'].split()[0]}," in pdf_fall._mejl_html("16")
    monkeypatch.setitem(varden.HANDLAGGARE, "16", "Karin Holmberg")
    html = pdf_fall._mejl_html("16")
    assert "Hej Karin," in html and "Stefan" not in html


def test_bygg_alla_bara_och_facit(tmp_path):
    """bygg_alla.py --bara bygger bara de valda fallen och lägger dem i facit.json bredvid de fall som
    redan står där; facit skrivs som UTF-8 utan BOM med LF."""
    import bygg_alla
    original, facit = tmp_path / "original", tmp_path / "facit.json"
    assert bygg_alla.main(["--bara", "02", "--original", str(original), "--facit", str(facit)]) == 0
    assert bygg_alla.main(["--bara", "05", "--original", str(original), "--facit", str(facit)]) == 0
    data = facit.read_bytes()
    assert not data.startswith(b"\xef\xbb\xbf") and b"\r\n" not in data
    innehall = json.loads(data.decode("utf-8"))
    assert innehall["version"] == "1.0" and list(innehall["fall"]) == ["02", "05"]
    assert sorted(p.name for p in original.iterdir()) == [innehall["fall"]["02"]["fil"], innehall["fall"]["05"]["fil"]]
    assert bygg_alla.main(["--bara", "99", "--original", str(original), "--facit", str(facit)]) == 2


def test_flytta_in_lamnar_ingen_ny_fil_nar_bytet_gar_fel(tmp_path, monkeypatch):
    """Går det sista steget fel (filen i original/ är låst, så att namnbytet inte går) tas den
    tillfälliga .ny-filen bort, och fallets gamla fil står kvar: original/ har aldrig en lös fil
    som skulle frysas med."""
    import bygg_alla
    original, ny = tmp_path / "original", tmp_path / "ut" / "01_ny.pdf"
    original.mkdir()
    ny.parent.mkdir()
    ny.write_bytes(b"ny 01")
    (original / "01_gammal.pdf").write_bytes(b"gammal 01")

    def last(*_):
        raise PermissionError("filen används av en annan process")
    monkeypatch.setattr(bygg_alla.os, "replace", last)
    with pytest.raises(PermissionError):
        bygg_alla.flytta_in(ny, original, "01")
    monkeypatch.undo()
    assert sorted(p.name for p in original.iterdir()) == ["01_gammal.pdf"]
    assert (original / "01_gammal.pdf").read_bytes() == b"gammal 01"
    bygg_alla.flytta_in(ny, original, "01")
    assert sorted(p.name for p in original.iterdir()) == ["01_ny.pdf"]


def test_bygg_alla_flyttar_in_filen_forst_nar_fallet_lyckats(tmp_path, monkeypatch):
    """bygg_alla bygger varje fall i arbetsmappen och flyttar in filen i original/ (och posten i
    facit) först när fallet har lyckats: går ett fall fel står dess gamla fil och post kvar, och
    fallen före det har både ny fil och ny post. Utan --bara skrivs facit om från början när alla
    fall är byggda (en post för ett fall som inte finns längre försvinner)."""
    import bygg_alla
    original, facit = tmp_path / "original", tmp_path / "facit.json"
    original.mkdir()
    for nr in ("01", "02"):
        (original / f"{nr}_gammal.pdf").write_bytes(f"gammal {nr}".encode())
    facit.write_text(json.dumps({"version": "1.0", "fall": {"01": {"fil": "01_gammal.pdf"},
                                                            "02": {"fil": "02_gammal.pdf"},
                                                            "03": {"fil": "03_borttaget.pdf"}}}), encoding="utf-8")
    mappar = {}

    def fall_01(ut: Path, arbete: Path) -> dict:
        mappar["01"] = ut
        (ut / "01_ny.pdf").write_bytes(b"ny 01")
        return {"fil": "01_ny.pdf"}

    def fall_02_fel(ut: Path, arbete: Path) -> dict:
        mappar["02"] = ut
        (ut / "02_halv.pdf").write_bytes(b"halvfardig")
        raise RuntimeError("Word saknas")
    monkeypatch.setattr(bygg_alla, "alla_fall", lambda: {"01": fall_01, "02": fall_02_fel})
    argument = ["--original", str(original), "--facit", str(facit)]
    with pytest.raises(RuntimeError, match="Word saknas"):
        bygg_alla.main(argument)
    assert original not in (mappar["01"], mappar["02"])
    assert sorted(p.name for p in original.iterdir()) == ["01_ny.pdf", "02_gammal.pdf"]
    assert (original / "02_gammal.pdf").read_bytes() == b"gammal 02"
    assert json.loads(facit.read_text(encoding="utf-8"))["fall"] == \
        {"01": {"fil": "01_ny.pdf"}, "02": {"fil": "02_gammal.pdf"}, "03": {"fil": "03_borttaget.pdf"}}

    def fall_02(ut: Path, arbete: Path) -> dict:
        (ut / "02_ny.pdf").write_bytes(b"ny 02")
        return {"fil": "02_ny.pdf"}
    monkeypatch.setattr(bygg_alla, "alla_fall", lambda: {"01": fall_01, "02": fall_02})
    assert bygg_alla.main(argument) == 0
    assert sorted(p.name for p in original.iterdir()) == ["01_ny.pdf", "02_ny.pdf"]
    assert json.loads(facit.read_text(encoding="utf-8")) == \
        {"version": "1.0", "fall": {"01": {"fil": "01_ny.pdf"}, "02": {"fil": "02_ny.pdf"}}}
