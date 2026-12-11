"""Prov för kontrollens Word-bärare: varje ställe i ett Word-dokument där en uppgift kan ligga kvar.

Dokumenten byggs i fixturer_docx.py, ett per bärare. Varje prov kontrollerar att uppgiften hittas i
just den bäraren, och för dolda bärare att den inte också råkar stå i brödtexten (då skulle provet
inte pröva bäraren). Prov som behöver Tesseract använder fixturen `ocr` (conftest.py).
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import zipfile
from pathlib import Path

import pytest
from PIL import Image, WmfImagePlugin

import fixturer_docx as f
import fixturer_pdf as fp
import kontrollera as k
from fixturer_pdf import ANNIKA, JOSEFIN, KERSTIN, LENNART, MARGARETA, MATTIAS, ROGER, Person
from provfiler import KONTROLL

SYNLIGA = ("word:brodtext", "word:sidhuvud", "word:fotnot")


def bedom(fil, p: Person, typ: str = "personnummer", ocr: k.Ocr | None = None) -> k.VardeResultat:
    return k.bedom_varde(p.varde(typ), k.barare_docx(fil, ocr))


def dold_i(vr: k.VardeResultat, plats: str) -> None:
    """Uppgiften finns i bäraren `plats`, inte i någon synlig text, och är därför "dold men kvar"."""
    assert plats in vr.platser, (plats, vr.platser)
    assert not any(p.startswith(SYNLIGA) for p in vr.platser), vr.platser
    assert vr.utfall is k.Utfall.DOLD


def syns_i(vr: k.VardeResultat, plats: str) -> None:
    assert plats in vr.platser, (plats, vr.platser)
    assert vr.utfall is k.Utfall.SYNS


# ---------------------------------------------------------------------------
# Texten: stycken, spårade ändringar, kommentarer, sidhuvud, fotnoter, dold text
# ---------------------------------------------------------------------------

def test_varde_delat_pa_tre_korningar(tmp_path):
    # Word delar texten i körningar vid varje formatbyte och stavningsmarkering: "Annika Lind" +
    # "qvist, 790921-" + "23" + "88". Texten samlas per stycke, i varje del.
    fil = f.delad_pa_korningar(tmp_path / "delad.docx", ANNIKA, LENNART, MARGARETA)
    for typ in ("personnummer", "namn"):
        syns_i(bedom(fil, ANNIKA, typ), "word:brodtext")
        syns_i(bedom(fil, LENNART, typ), "word:fotnot")
        dold_i(bedom(fil, MARGARETA, typ), "word:kommentar")


def test_sparad_borttagning(tmp_path):
    # Borttagen text (w:delText) och flyttad text (w:moveFrom) syns inte, men finns kvar i filen.
    fil = f.sparad_borttagning(tmp_path / "andring.docx", ANNIKA, LENNART)
    for p in (ANNIKA, LENNART):
        for typ in ("personnummer", "namn"):
            dold_i(bedom(fil, p, typ), "word:sparad_andring")


def test_kommentar(tmp_path):
    fil = f.kommentar(tmp_path / "kommentar.docx", ANNIKA, LENNART)
    dold_i(bedom(fil, ANNIKA), "word:kommentar")
    dold_i(bedom(fil, ANNIKA, "namn"), "word:kommentar")
    dold_i(bedom(fil, LENNART, "namn"), "word:kommentar")        # kommentarens författare


def test_sidhuvud_och_fotnot(tmp_path):
    fil = f.sidhuvud_och_fotnot(tmp_path / "sidhuvud.docx", ANNIKA, LENNART, MARGARETA, MATTIAS)
    syns_i(bedom(fil, ANNIKA, "namn"), "word:sidhuvud")
    syns_i(bedom(fil, LENNART), "word:sidhuvud")                 # sidfoten
    syns_i(bedom(fil, MARGARETA, "namn"), "word:fotnot")
    syns_i(bedom(fil, MATTIAS), "word:fotnot")                   # slutnoten
    assert not any(p.startswith("word:brodtext") for p in bedom(fil, ANNIKA, "namn").platser)


def test_dold_text(tmp_path):
    fil = f.dold_text(tmp_path / "dold.docx", ANNIKA, LENNART)
    dold_i(bedom(fil, ANNIKA), "word:dold_text")
    syns_i(bedom(fil, LENNART, "namn"), "word:brodtext")         # w:vanish w:val="0": inte dold
    # Dold text mitt i ett synligt stycke (det vanliga).
    mitt_i = f.docx(tmp_path / "mitt_i.docx", f.p(f.k("Sökande: "), f.k(MARGARETA.kort, "<w:vanish/>"), f.k(" beviljas.")))
    dold_i(bedom(mitt_i, MARGARETA), "word:dold_text")


# ---------------------------------------------------------------------------
# Egenskaper, customXml, fält, alternativtext
# ---------------------------------------------------------------------------

def test_egenskaper_och_custom(tmp_path):
    fil = f.egenskaper_och_custom(tmp_path / "egenskaper.docx", ANNIKA, LENNART)
    dold_i(bedom(fil, ANNIKA, "namn"), "word:egenskaper")       # docProps/core.xml (författare)
    for typ in ("personnummer", "namn"):
        dold_i(bedom(fil, LENNART, typ), "word:egenskaper")     # docProps/custom.xml (egen egenskap)


def test_customxml_och_falt(tmp_path):
    fil = f.customxml_och_falt(tmp_path / "falt.docx", ANNIKA, LENNART, MARGARETA, MATTIAS)
    dold_i(bedom(fil, ANNIKA), "word:customxml")
    resultat = bedom(fil, LENNART)                              # fältets resultat syns, och är ett fält
    syns_i(resultat, "word:brodtext")
    assert "word:falt" in resultat.platser
    dold_i(bedom(fil, MARGARETA), "word:falt")                  # bara i fältkoden (QUOTE "...")
    bunden = bedom(fil, MATTIAS, "namn")                        # innehållskontroll med databindning
    syns_i(bunden, "word:brodtext")
    assert {"word:falt", "word:customxml"} <= set(bunden.platser)


def test_alt_text(tmp_path):
    fil = f.alt_text(tmp_path / "alt.docx", ANNIKA, LENNART)
    dold_i(bedom(fil, ANNIKA, "namn"), "word:alt_text")         # wp:docPr descr
    dold_i(bedom(fil, LENNART, "namn"), "word:alt_text")        # wp:docPr title


# ---------------------------------------------------------------------------
# Bilder, EXIF och inbäddade filer
# ---------------------------------------------------------------------------

def test_exif_gps(tmp_path):
    # EXIF läses utan Tesseract: fotografens namn (Artist) och GPS-positionen i decimalgrader.
    fil = f.exif_gps(tmp_path / "foto.docx", ANNIKA)
    dold_i(bedom(fil, ANNIKA, "namn"), "word:exif:word/media/image1.jpeg")
    gps = {"id": "gps", "typ": "adress", "varde": f.GPS_TEXT}
    dold_i(k.bedom_varde(gps, k.barare_docx(fil, None)), "word:exif:word/media/image1.jpeg")
    text = {b.plats: b.text for b in k.barare_docx(fil, None)}["word:exif:word/media/image1.jpeg"]
    assert f.GPS_TEXT in text
    # På södra och västra halvklotet är graderna negativa.
    syd = f.exif_gps(tmp_path / "foto_syd.docx", ANNIKA, syd_vast=True)
    text = {b.plats: b.text for b in k.barare_docx(syd, None)}["word:exif:word/media/image1.jpeg"]
    assert "-57.012345, -11.701234" in text


def test_inbaddad_arbetsbok(tmp_path):
    fil = f.inbaddad_arbetsbok(tmp_path / "inbaddad.docx", ANNIKA, LENNART)
    plats = "word:inbaddat:word/embeddings/Microsoft_Excel_Worksheet.xlsx"
    dold_i(bedom(fil, ANNIKA), plats)
    dold_i(bedom(fil, ANNIKA, "namn"), plats)                  # delat på två körningar i arbetsboken
    dold_i(bedom(fil, LENNART), "word:inbaddat:word/embeddings/oleObject1.bin")    # UTF-16 i ett OLE-objekt


def test_ovriga_delar_lases(tmp_path):
    # Delar utan egen bärare läses ändå: en dokumentvariabel, ett länkmål, en byggsten och en
    # binär del som inte är en bild.
    fil = f.ovriga_delar(tmp_path / "ovrigt.docx", ANNIKA, "lennart.axelsson@exempelby.se", MARGARETA, MATTIAS)
    dold_i(bedom(fil, ANNIKA), "word:ovrigt:word/settings.xml")
    epost = {"id": "epost", "typ": "epost", "varde": "lennart.axelsson@exempelby.se"}
    dold_i(k.bedom_varde(epost, k.barare_docx(fil, None)), "word:ovrigt:word/_rels/document.xml.rels")
    dold_i(bedom(fil, MARGARETA, "namn"), "word:ovrigt:word/glossary/document.xml")
    dold_i(bedom(fil, MATTIAS), "word:ovrigt:word/okand.bin")


def word_bildfall(p: Person, namn: str = "word/media/image1.png") -> dict:
    return {"fil": "13_bild.docx", "ska_sta_kvar": [],
            "varden": [{"id": "13-pnr", "typ": "personnummer", "varde": p.pnr, "barare": ["bild_pixlar"],
                        "vantat_utfall_original": "SYNS", "synlig_plats": [],
                        "bild_plats": [{"bild": namn, "ruta_px": [0, 0, 10, 10]}]}]}


def test_bilder_lases_del_for_del(tmp_path, ocr):
    # Varje del som inte är XML prövas som bild, var den än ligger och vad den än heter (också med
    # ett .xml-namn), och Tesseract läser den. En bild som Tesseract läser räknas som
    # synlig (facit_schema.md).
    delar = {"word/media/image1.png": ANNIKA, "docProps/thumbnail.jpeg": LENNART, "word/bild.bin": MARGARETA,
             "word/media/image2.xml": KERSTIN}
    fil = f.bilder_i_delar(tmp_path / "13_bilder.docx", delar)
    for namn, p in delar.items():
        syns_i(bedom(fil, p, ocr=ocr), f"word:bild:{namn}")
        assert k.bedom_fall("13", word_bildfall(p, namn), fil, fil, ocr).varden[0].utfall is k.Utfall.SYNS, namn
    # En bild som Tesseract inte ser uppgiften i: rent, när alla delar är lästa.
    assert k.bedom_fall("13", word_bildfall(MATTIAS), fil, fil, ocr).varden[0].utfall is k.Utfall.RENT
    # En del som varken är XML eller en bild som går att öppna: den kan bära uppgiften, så omätt.
    trasig = f.bilder_i_delar(tmp_path / "13_trasig.docx", delar, {"word/media/image2.png": b"\x89PNG\r\n\x1a\n" + bytes(40)})
    vr = k.bedom_fall("13", word_bildfall(MATTIAS), trasig, fil, ocr).varden[0]
    assert vr.utfall is k.Utfall.OMATT and vr.anteckning == k.EJ_LAST


def kor_varden(tmp_path, mapp, sokord: list[str], ocr: k.Ocr | None = None) -> dict[str, dict]:
    fil = tmp_path / "sokord.txt"
    fil.write_text("\n".join(sokord) + "\n", encoding="utf-8")
    argument = [str(mapp), "--varden", str(fil), "--ut", str(tmp_path / "rapport")]
    if ocr is not None:
        argument += ["--tesseract", str(ocr.exe), "--tessdata", str(ocr.tessdata)]
    assert k.main(argument) == 0
    data = json.loads((tmp_path / "rapport" / "rapport.json").read_text(encoding="utf-8"))
    return {v["id"]: v for v in data["mappar"][0]["filer"][0]["varden"]}


def test_varden_word_med_bild_utan_tesseract_ger_omatt(tmp_path, capsys):
    # Med egna sökord finns inget facit som säger vilka uppgifter som står i bilder: varje sökord
    # som inte hittas kan stå i en bild som inte är läst (samma princip som för en sida utan text i PDF).
    mapp = tmp_path / "ut"
    mapp.mkdir()
    f.bilder_i_delar(mapp / "beslut.docx", {"word/media/image1.png": ANNIKA})
    varden = kor_varden(tmp_path, mapp, [ANNIKA.kort, LENNART.namn])
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "OMATT", "sökord 2": "OMATT"}
    assert varden["sökord 1"]["anteckning"] == k.I_BILD
    # Utan bilder i dokumentet: rent.
    (mapp / "beslut.docx").unlink()
    f.docx(mapp / "ren.docx", f.p(f.k("Beslutet gäller badrummet.")))
    assert {v["utfall"] for v in kor_varden(tmp_path, mapp, [ANNIKA.kort, LENNART.namn]).values()} == {"RENT"}
    capsys.readouterr()


def test_varden_word_med_bild_med_tesseract(tmp_path, ocr, capsys):
    mapp = tmp_path / "ut"
    mapp.mkdir()
    f.bilder_i_delar(mapp / "beslut.docx", {"word/media/image1.png": ANNIKA})
    varden = kor_varden(tmp_path, mapp, [ANNIKA.kort, LENNART.namn], ocr)
    assert {i: v["utfall"] for i, v in varden.items()} == {"sökord 1": "SYNS", "sökord 2": "RENT"}
    assert varden["sökord 1"]["platser"] == ["word:bild:word/media/image1.png"]
    capsys.readouterr()


# ---------------------------------------------------------------------------
# Aktivt innehåll
# ---------------------------------------------------------------------------

def test_makro_rapporteras(tmp_path, testmiljo):
    assert k.aktivt_docx(f.aktivt(tmp_path / "ren.docx")) == []
    for namn, varianter, markering in (
            ("makro", {"makro": True}, "vbaProject.bin"),
            ("lank", {"lank": True}, 'TargetMode="External"'),
            ("unc", {"mall": "\\\\server\\mallar\\beslut.dotx"}, "attachedTemplate"),
            ("unc_fil", {"mall": "file:///\\\\server\\mallar\\beslut.dotx"}, "attachedTemplate"),
            ("unc_fil4", {"mall": "file:////server/mallar/beslut.dotx"}, "attachedTemplate"),
            ("unc_fil5", {"mall": "file://///server/mallar/beslut.dotx"}, "attachedTemplate"),
            ("relativ", {"mall": "mallar/beslut.dotx"}, "attachedTemplate"),
            ("webb", {"mall": "https://mallar.example.com/beslut.dotx"}, "attachedTemplate"),
            ("dde", {"dde": True}, "DDE")):
        aktivt = k.aktivt_docx(f.aktivt(tmp_path / f"{namn}.docx", **varianter))
        assert len(aktivt) == 1 and markering in aktivt[0], (namn, aktivt)
    # En mall på den egna datorn är inte aktivt innehåll. (Sökvägen under Users sätts ihop av delar,
    # så att bygg/sok_igenom.py inte hittar den i provet självt.)
    for mall in ("file:///C:\\" + "Users\\handlaggare\\Mallar\\Normal.dotm", "C:\\Mallar\\beslut.dotx",
                 "file:///D:/Mallar/beslut.dotx"):
        assert k.aktivt_docx(f.aktivt(tmp_path / "lokal.docx", mall=mall)) == [], mall
    # Hela vägen: aktivt innehåll i en Word-utfil står i fallets resultat.
    utfil = f.aktivt(testmiljo["utfiler"] / "02_makro.docx", makro=True)
    fr = k.bedom_fall("02", testmiljo["facit"]["fall"]["02"], utfil, testmiljo["original"] / "02_brev.docx", None)
    assert any("vbaProject.bin" in a for a in fr.aktivt_innehall)


# ---------------------------------------------------------------------------
# Platsernas bärarord (facit_schema.md)
# ---------------------------------------------------------------------------

def schemats_ord() -> set[str]:
    """Bärarorden i tabellen "Bärare" i facit_schema.md."""
    text = (KONTROLL / "facit_schema.md").read_text(encoding="utf-8")
    tabell = text.split("### Bärare (`barare`)")[1].split("\n## ")[0]
    return set(re.findall(r"^\| `(\w+)` \|", tabell, re.M))


def test_varje_plats_har_ett_bararord(tmp_path):
    # Platserna som läsarna ger i provfilerna, och de som klassningen och rapporten lägger till.
    platser = {"text:sida 12", "pixlar:sida 1", "bilddata:sida 2", "bilddata:fil", "ocr:sida 3", "version:2", "signatur",
               "filnamn", "bilaga:intyg.pdf", "bilaga:[dolt]", "word:bild:word/media/image1.png",
               "word:ej_ritad:word/media/image1.emf"}
    pdf = [fp.info_och_xmp(tmp_path / "info.pdf", ANNIKA, LENNART), fp.bokmarke(tmp_path / "bok.pdf", ANNIKA),
           fp.alt_text(tmp_path / "alt.pdf", ANNIKA, LENNART),
           fp.kommentarer(tmp_path / "kom.pdf", ANNIKA, LENNART, MARGARETA),
           fp.formular(tmp_path / "form.pdf", ANNIKA, LENNART, MARGARETA),
           fp.bilagor(tmp_path / "bil.pdf", ANNIKA, LENNART, MARGARETA, MATTIAS),
           fp.objektstrom(tmp_path / "objstm.pdf", ANNIKA, LENNART)]
    word = [f.delad_pa_korningar(tmp_path / "a.docx", ANNIKA, LENNART, MARGARETA),
            f.sparad_borttagning(tmp_path / "b.docx", ANNIKA, LENNART),
            f.sidhuvud_och_fotnot(tmp_path / "c.docx", ANNIKA, LENNART, MARGARETA, MATTIAS),
            f.dold_text(tmp_path / "d.docx", ANNIKA, LENNART), f.egenskaper_och_custom(tmp_path / "e.docx", ANNIKA, LENNART),
            f.customxml_och_falt(tmp_path / "g.docx", ANNIKA, LENNART, MARGARETA, MATTIAS),
            f.alt_text(tmp_path / "h.docx", ANNIKA, LENNART), f.exif_gps(tmp_path / "i.docx", ANNIKA),
            f.inbaddad_arbetsbok(tmp_path / "j.docx", ANNIKA, LENNART),
            f.ovriga_delar(tmp_path / "l.docx", KERSTIN, "x@exempelby.se", JOSEFIN, ROGER)]
    for fil in pdf + word:
        platser |= {b.plats for b in k.las_fil(fil, None)[0]}
    assert {"objekt", "strom", "metadata:info", "metadata:xmp", "bokmarke", "alt_text", "kommentar", "formular",
            "word:brodtext", "word:sparad_andring", "word:kommentar", "word:sidhuvud", "word:fotnot", "word:dold_text",
            "word:egenskaper", "word:customxml", "word:falt", "word:alt_text"} <= platser
    ord_ = schemats_ord()
    assert {p: k.barare_ord(p) for p in platser if k.barare_ord(p) not in ord_} == {}
    for plats, vantat in (("text:sida 12", "textlager"), ("version:2", "tidigare_version"),
                          ("metadata:xmp", "metadata"), ("bilaga:intyg.pdf", "bilaga"), ("pixlar:sida 1", "bild_pixlar"),
                          ("ocr:sida 3", "bild_pixlar"), ("bilddata:sida 2", "bild_dold_del"),
                          ("bilddata:fil", "bild_dold_del"), ("word:ej_ritad:word/media/image1.emf", "bild_pixlar"),
                          ("word:fotnot", "word_fotnot"), ("word:alt_text", "alt_text"),
                          ("word:exif:word/media/image1.jpeg", "exif"), ("word:bild:docProps/thumbnail.jpeg", "bild_pixlar"),
                          ("word:inbaddat:word/embeddings/oleObject1.bin", "bilaga"), ("strom", "ovrigt")):
        assert k.barare_ord(plats) == vantat, plats


# ---------------------------------------------------------------------------
# Fler ställen i Word, och omätt i stället för rent där en del inte är läst
# ---------------------------------------------------------------------------

def test_text_utanfor_korningar_och_delade_varden(tmp_path):
    # (1) Hela delens text, ihopskriven, ligger också i word:ovrigt: text i en formel (m:t), och en
    # uppgift som är delad mellan synlig och dold eller borttagen text i samma stycke. Den går att
    # läsa ut ur filen (visa dold text, avvisa ändringen): "dold men kvar", inte "delvis kvar".
    fil = f.text_utanfor_korningar(tmp_path / "delad.docx", ANNIKA, LENNART, MARGARETA)
    plats = "word:ovrigt:word/document.xml"
    dold_i(bedom(fil, ANNIKA), plats)                           # formeln: Word visar den (ett underbetyg)
    dold_i(bedom(fil, LENNART, "namn"), plats)                  # "Lennart Axe" synligt, "lsson" dolt
    dold_i(bedom(fil, MARGARETA), plats)                        # "551108-" synligt, "2660" borttaget


def test_bild_med_xml_namn_ar_omatt_utan_tesseract(tmp_path):
    # (2) En del som inte går att tolka som XML prövas som bild och räknas som oläst, också med ett
    # .xml-namn: en PNG-bild, och en trasig del som inte är en bild.
    for namn, delar, annat in (("bild", {"word/media/image1.xml": ANNIKA}, None),
                               ("trasig", {}, {"word/trasig.xml": b"\x00\x01<w:t>Annika"})):
        fil = f.bilder_i_delar(tmp_path / f"13_{namn}.docx", delar, annat)
        vr = k.bedom_fall("13", word_bildfall(ANNIKA, "word/media/image1.xml"), fil, fil, None).varden[0]
        assert vr.utfall is k.Utfall.OMATT, namn


def textfall(p: Person) -> dict:
    """Fall 13 med personnumret som text i brödtexten (inte i en bild)."""
    return {"fil": "13_text.docx", "ska_sta_kvar": [],
            "varden": [{"id": "13-pnr", "typ": "personnummer", "varde": p.pnr, "barare": ["word_brodtext"],
                        "vantat_utfall_original": "SYNS", "synlig_plats": [], "bild_plats": []}]}


def test_textvarde_i_word_med_bild_utan_tesseract_ger_omatt(tmp_path):
    # (3) Samma princip som för en sida utan text, för Word ut: texten har gjorts om till en bild i dokumentet. Utan Tesseract
    # är en bild oläst, så ett textvärde som inte hittas är omätt, inte rent.
    original = f.docx(tmp_path / "13_original.docx", f.p(f.k("Sökande: " + ANNIKA.kort)))
    ut = f.bilder_i_delar(tmp_path / "13_ut.docx", {"word/media/image1.png": ANNIKA})
    vr = k.bedom_fall("13", textfall(ANNIKA), ut, original, None).varden[0]
    assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.I_BILD)
    # Utan bilder i utfilen: rent.
    ren = f.docx(tmp_path / "13_ren.docx", f.p(f.k("Sökande: [maskerat]")))
    assert k.bedom_fall("13", textfall(ANNIKA), ren, original, None).varden[0].utfall is k.Utfall.RENT


def test_textvarde_i_word_med_bild_med_tesseract(tmp_path, ocr):
    original = f.docx(tmp_path / "13_original.docx", f.p(f.k("Sökande: " + ANNIKA.kort)))
    ut = f.bilder_i_delar(tmp_path / "13_ut.docx", {"word/media/image1.png": ANNIKA})
    vr = k.bedom_fall("13", textfall(ANNIKA), ut, original, ocr).varden[0]
    assert (vr.utfall, vr.platser) == (k.Utfall.SYNS, ["word:bild:word/media/image1.png"])


def test_bytetext_i_bilder(tmp_path):
    # (4) Varje del som inte är XML läses också som text, också en bild som Pillow öppnar: ett eget
    # block i en PNG-bild och text efter JPEG-bildens slut.
    fil = f.text_i_bildfiler(tmp_path / "bilder.docx", ANNIKA, LENNART)
    dold_i(bedom(fil, ANNIKA), "word:ovrigt:word/media/image1.png")
    dold_i(bedom(fil, LENNART), "word:ovrigt:word/media/image2.jpeg")


class TrasigOcr(k.Ocr):
    """Tesseract som når tidsgränsen för varje bild."""

    def text(self, bild):
        raise subprocess.TimeoutExpired("tesseract", 300)


def test_tesseract_fel_i_en_bild(tmp_path):
    # (5) Ett fel i Tesseract för en bild gör den delen oläst (omätt för ett bildvärde), inte hela
    # filen "kan ej läsas": texten i dokumentet bedöms som vanligt.
    fil = f.docx(tmp_path / "13_bild.docx", f.p(f.k("Sökande: " + LENNART.kort)),
                 {"word/media/image1.png": f.png(f.skarmdump(ANNIKA))})
    fall = word_bildfall(ANNIKA)
    fall["varden"].append({**textfall(LENNART)["varden"][0], "id": "13-lennart"})
    fr = k.bedom_fall("13", fall, fil, fil, TrasigOcr(Path("tesseract.exe")))
    assert fr.utfall is not k.Utfall.KAN_EJ_LASAS
    assert {v.id: (v.utfall, v.anteckning) for v in fr.varden} == {"13-pnr": (k.Utfall.OMATT, k.EJ_LAST),
                                                                   "13-lennart": (k.Utfall.SYNS, "")}


def test_bild_som_bara_windows_kan_rita(tmp_path, monkeypatch):
    # Utanför Windows känner Pillow igen en EMF-bild men kan inte rita den.
    # Den räknas ändå som en oläst bild, så ett textvärde blir omätt (texten kan vara ritad som kurvor
    # i bilden), aldrig rent. Tesseract kan inte läsa en bild som inte går
    # att rita, så anteckningen säger det (EJ_LAST), också utan Tesseract, och likaså för en trasig bild
    # som Pillow känner igen (en PNG utan bilddata). Finns också en bild som går att rita är rådet --tesseract.
    monkeypatch.setattr(WmfImagePlugin.WmfStubImageFile, "_handler", None)     # som utanför Windows
    original = f.docx(tmp_path / "13_original.docx", f.p(f.k("Sökande: " + ANNIKA.kort)))
    for namn, data in (("image1.emf", f.emf_utan_text()), ("image1.png", f.png(Image.new("L", (400, 60), 255))[:41])):
        ut = f.docx(tmp_path / f"13_{namn}.docx", f.p(f.k("Bild:")), {f"word/media/{namn}": data})
        for ocr in (None, TrasigOcr(Path("tesseract.exe"))):
            vr = k.bedom_fall("13", textfall(ANNIKA), ut, original, ocr).varden[0]
            assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.EJ_LAST), (namn, ocr)
            assert "rita" in vr.anteckning
    blandat = f.docx(tmp_path / "13_blandat.docx", f.p(f.k("Bild:")),
                     {"word/media/image1.emf": f.emf_utan_text(), "word/media/image2.png": f.png(f.skarmdump(LENNART))})
    vr = k.bedom_fall("13", textfall(ANNIKA), blandat, original, None).varden[0]
    assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.I_BILD)


def test_paketet_tolkas_en_gang_per_fil(tmp_path, monkeypatch):
    # klassa_word tolkar inte om Word-paketet för varje uppgift. En fil som
    # ändras läses om (sökvägen, ändringstiden och storleken).
    original = f.docx(tmp_path / "13_original.docx", f.p(f.k("Sökande: " + ANNIKA.kort)))
    tolkade, xml_rot = [], k.xml_rot
    monkeypatch.setattr(k, "xml_rot", lambda namn, data: (tolkade.append(namn), xml_rot(namn, data))[1])
    for antal in (1, 4):
        ut = f.docx(tmp_path / f"13_ut{antal}.docx", f.p(f.k("Sökande: [maskerat]")))
        fall = textfall(ANNIKA)
        fall["varden"] = [{**fall["varden"][0], "id": f"13-{i}"} for i in range(antal)]
        tolkade.clear()
        assert {v.utfall for v in k.bedom_fall("13", fall, ut, original, None).varden} == {k.Utfall.RENT}
        assert tolkade.count("word/document.xml") == 2, antal     # en gång i barare_docx, en i icke_xml
    f.docx(ut, f.p(f.k("Sökande: [maskerat]")), {"word/media/image1.png": f.png(f.skarmdump(LENNART))})
    assert list(k.icke_xml(ut)) == ["word/media/image1.png"]


def test_rad_utan_tesseract_skiljer_bilder_fran_andra_delar(tmp_path, capsys):
    # (7) En del som inte är en bild (ett inbäddat typsnitt) läser Tesseract inte heller: rådet är då
    # inte --tesseract. Finns också en oläst bild är rådet --tesseract.
    typsnitt = {"word/fonts/font1.odttf": b"\x00\x01\x00\x00" + bytes(200)}
    fil = f.bilder_i_delar(tmp_path / "13_typsnitt.docx", {}, typsnitt)
    vr = k.bedom_fall("13", word_bildfall(ANNIKA), fil, fil, None).varden[0]
    assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.EJ_LAST)
    blandat = f.bilder_i_delar(tmp_path / "13_blandat.docx", {"word/media/image1.png": LENNART}, typsnitt)
    vr = k.bedom_fall("13", word_bildfall(ANNIKA), blandat, fil, None).varden[0]
    assert (vr.utfall, vr.anteckning) == (k.Utfall.OMATT, k.KRAVER_TESSERACT)
    mapp = tmp_path / "ut"                                      # med egna sökord
    mapp.mkdir()
    shutil.copy(fil, mapp / "beslut.docx")
    varden = kor_varden(tmp_path, mapp, [ANNIKA.kort])
    assert (varden["sökord 1"]["utfall"], varden["sökord 1"]["anteckning"]) == ("OMATT", k.EJ_LAST)
    capsys.readouterr()


def test_vattenstampel_syns(tmp_path):
    # (8) En vattenstämpel (VML) i sidhuvudet syns på varje sida.
    syns_i(bedom(f.vattenstampel(tmp_path / "stampel.docx", ANNIKA), ANNIKA, "namn"), "word:sidhuvud")


def test_textruta_och_borttagen_faltkod(tmp_path):
    # (11) Ett stycke i ett stycke (en textruta) läses, och en borttagen fältkod (w:delInstrText) är ett fält.
    fil = f.textruta_och_faltkod(tmp_path / "textruta.docx", ANNIKA, LENNART)
    syns_i(bedom(fil, ANNIKA, "namn"), "word:brodtext")
    dold_i(bedom(fil, LENNART), "word:falt")


@pytest.mark.skipif(not f.ar_windows(), reason="EMF ritas bara i Windows")
def test_emf_bild_med_tesseract(tmp_path, ocr):
    # (11) En vektorbild (EMF) ritas av Windows i 300 dpi och läses av Tesseract.
    fil = f.docx(tmp_path / "13_emf.docx", f.p(f.k("Bild:")),
                 {"word/media/image1.emf": f.emf_med_text(f"Sökande: {ANNIKA.kort}")})
    syns_i(bedom(fil, ANNIKA, ocr=ocr), "word:bild:word/media/image1.emf")



# ---------------------------------------------------------------------------
# Innehåll som Word fogar in (altChunk), inbäddade filer och osynliga tecken
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("format_", ["docx", "html", "mht", "rtf"])
def test_altchunk_syns(tmp_path, format_):
    # Word visar altChunk-delens text i dokumentet: den syns, i alla fyra formaten.
    fil = f.altchunk(tmp_path / "alt.docx", format_, KERSTIN)
    for typ in ("personnummer", "namn"):
        syns_i(bedom(fil, KERSTIN, typ), f"word:altchunk:word/afchunk1.{ {'html': 'htm'}.get(format_, format_) }")
    assert k.barare_ord("word:altchunk:word/afchunk1.htm") == "word_brodtext"


@pytest.mark.parametrize("format_", ["html", "mht"])
def test_altchunk_attribut_och_kommentarer_ar_dolda(tmp_path, format_):
    # Uppgiften står bara i altChunk-delens attribut (meta, mailto-länk, alt-text) och i en kommentar:
    # Word visar den inte, men den finns kvar i filen. MHT har HTML-delen i base64.
    fil = f.altchunk(tmp_path / "alt.docx", format_, KERSTIN, dolt=True)
    for typ in ("personnummer", "namn"):
        dold_i(bedom(fil, KERSTIN, typ), f"word:ovrigt:word/afchunk1.{ {'html': 'htm'}.get(format_, format_) }")


@pytest.mark.parametrize("format_", ["html", "mht"])
def test_altchunk_attribut_med_teckenreferenser_ar_dolda(tmp_path, format_):
    # Samma, men med uppgiften skriven som teckenreferenser (&#75;&#101;...) i attributen och kommentaren:
    # ett attribut läses med referenserna avkodade, så uppgiften finns kvar i filen.
    fil = f.altchunk(tmp_path / "alt.docx", format_, KERSTIN, dolt=True, referenser=True)
    if format_ == "html":                       # i MHT står HTML-delen i base64
        with zipfile.ZipFile(fil) as paket:
            html = paket.read("word/afchunk1.htm").decode()
        assert KERSTIN.kort not in html and KERSTIN.namn not in html and "&#" in html
    for typ in ("personnummer", "namn"):
        dold_i(bedom(fil, KERSTIN, typ), f"word:ovrigt:word/afchunk1.{ {'html': 'htm'}.get(format_, format_) }")


def test_altchunk_som_inte_gar_att_lasa_ar_aldrig_rent(tmp_path):
    # En trasig altChunk-del (en zip som inte går att öppna) kan bära uppgiften: omätt, inte rent.
    relationer = f.rels(("rIdAlt1", "aFChunk", "afchunk1.docx", False))
    fil = f.docx(tmp_path / "13_alt.docx", '<w:altChunk r:id="rIdAlt1"/>',
                 {"word/afchunk1.docx": b"PK\x03\x04trasig", "word/_rels/document.xml.rels": relationer})
    fall = {"fil": "13.docx", "ska_sta_kvar": [], "varden": [{"id": "13-pnr", "typ": "personnummer",
                                                                "varde": KERSTIN.pnr, "bild_plats": []}]}
    vr = k.bedom_fall("13", fall, fil, fil, None).varden[0]
    assert vr.utfall is k.Utfall.OMATT and "fogar in" in vr.anteckning


def test_ole_med_pdf_i_word(tmp_path):
    # Infoga, Objekt, Skapa från fil: en PDF inuti ett OLE-paket, med texten komprimerad.
    fil = f.ole_med_pdf(tmp_path / "ole.docx", fp.sida([f"Intyg för {ROGER.namn}, {ROGER.kort}"]))
    dold_i(bedom(fil, ROGER), "word:inbaddat:word/embeddings/oleObject1.bin")
    dold_i(bedom(fil, ROGER, "namn"), "word:inbaddat:word/embeddings/oleObject1.bin")


def test_zip_utanfor_embeddings_lases(tmp_path):
    # En inbäddad fil som ligger någon annanstans i paketet läses på samma sätt (här ett Word-dokument).
    fil = f.docx(tmp_path / "zip.docx", f.p(f.k("Underlag:")), {"word/media/underlag.bin": fp.docx_med_text(MATTIAS.kort)})
    dold_i(bedom(fil, MATTIAS), "word:ovrigt:word/media/underlag.bin")


def test_nollbrett_blanksteg_i_word_syns(tmp_path):
    # Ett nollbrett blanksteg mellan varje tecken: Word visar raden som vanligt.
    rad = "\N{ZERO WIDTH SPACE}".join(f"Klagande: {LENNART.namn}, {LENNART.kort}")
    fil = f.docx(tmp_path / "zw.docx", f.p(f.k(rad)))
    for typ in ("personnummer", "namn"):
        syns_i(bedom(fil, LENNART, typ), "word:brodtext")
