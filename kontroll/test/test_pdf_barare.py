"""Prov för kontrollens PDF-bärare: varje ställe i en PDF-fil där en uppgift kan ligga kvar.

Filerna byggs i fixturer_pdf.py, en per bärare. Varje prov kontrollerar att uppgiften hittas i
just den bäraren, och för dolda bärare att den inte också råkar stå på sidan (då skulle provet
inte pröva bäraren).
"""
from __future__ import annotations

import json
import zipfile

import pypdf
import pypdfium2 as pdfium
import pytest

import fixturer_pdf as f
import kontrollera as k
from fixturer_pdf import (ANNIKA, BIRGITTA, GORAN, JOSEFIN, KERSTIN, LENNART, MARGARETA, MATTIAS, ROGER,
                          TORBJORN, Person)
from provfiler import KONTROLL, skapa_pdf


def bedom(fil, p: Person, typ: str = "personnummer") -> k.VardeResultat:
    return k.bedom_varde(p.varde(typ), k.barare_pdf(fil))


def dold_i(vr: k.VardeResultat, plats: str) -> None:
    """Uppgiften finns i bäraren `plats`, inte i sidans text, och är därför "dold men kvar"."""
    assert plats in vr.platser, (plats, vr.platser)
    assert not any(p.startswith("text:sida") for p in vr.platser), vr.platser
    assert vr.utfall is k.Utfall.DOLD


# ---------------------------------------------------------------------------
# Sidans text
# ---------------------------------------------------------------------------

def test_text_under_ruta_lases(tmp_path):
    fil = f.text_under_ruta(tmp_path / "ruta.pdf", ANNIKA)
    barare = k.barare_pdf(fil)
    sidor = [b for b in barare if b.plats.startswith("text:sida")]
    assert {b.plats for b in sidor} == {"text:sida 1"} and {b.sida for b in sidor} == {0}
    for typ in ("personnummer", "namn"):
        vr = k.bedom_varde(ANNIKA.varde(typ), barare)
        assert vr.platser[0] == "text:sida 1"
        assert vr.utfall is k.Utfall.SYNS           # om rutan täcker texten avgörs geometriskt


def test_sidans_text_lases_med_bade_pypdf_och_pdfium(tmp_path, monkeypatch):
    fil = f.text_under_ruta(tmp_path / "ruta.pdf", ANNIKA)
    with monkeypatch.context() as m:                # pypdf ser ingen text: pdfium hittar den
        m.setattr(pypdf.PageObject, "extract_text", lambda *a, **kw: "")
        assert "text:sida 1" in bedom(fil, ANNIKA).platser
    with monkeypatch.context() as m:                # pdfium ser ingen text: pypdf hittar den
        m.setattr(pdfium.PdfTextPage, "get_text_range", lambda *a, **kw: "")
        assert "text:sida 1" in bedom(fil, ANNIKA).platser
    with monkeypatch.context() as m:                # pypdf kraschar på sidan: pdfium räcker
        m.setattr(pypdf.PageObject, "extract_text", lambda *a, **kw: 1 / 0)
        assert "text:sida 1" in bedom(fil, ANNIKA).platser


def test_sokbar_text_raknas_en_gang_per_sida(tmp_path, testmiljo):
    # 15 tecken: med båda läsarnas text räknad två gånger skulle det bli 30 och "sökbar".
    fil = skapa_pdf(tmp_path / "01_kort.pdf", ["Exempelby kommun"])
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], fil, testmiljo["original"] / "01_beslut.pdf", None)
    assert fr.sokbar_text is False


# ---------------------------------------------------------------------------
# Objekt och strömmar
# ---------------------------------------------------------------------------

def test_strang_i_lost_objekt_lases(tmp_path):
    fil = f.losa_objekt(tmp_path / "losa.pdf", ANNIKA, LENNART, MARGARETA, GORAN, MATTIAS, KERSTIN)
    dold_i(bedom(fil, ANNIKA), "objekt")            # i xref, men nås inte från roten
    dold_i(bedom(fil, ANNIKA, "namn"), "objekt")
    dold_i(bedom(fil, LENNART), "objekt")           # efter %%EOF, xref pekar inte dit
    dold_i(bedom(fil, MARGARETA), "strom")          # komprimerad ström efter %%EOF
    dold_i(bedom(fil, GORAN), "objekt")             # ett heltal i ett eget objekt
    dold_i(bedom(fil, MATTIAS), "strom")            # ordboken saknar ">>": strömmen läses med zlib
    dold_i(bedom(fil, KERSTIN), "strom")            # kapad mitt i strömmen: det som finns läses med zlib
    assert not any(b.plats.startswith("version") for b in k.barare_pdf(fil))


def test_strang_i_objektstrom_lases(tmp_path):
    fil = f.objektstrom(tmp_path / "objstm.pdf", ANNIKA, LENNART)
    assert b"Lindqvist" not in fil.read_bytes() and b"Axelsson" not in fil.read_bytes()   # komprimerade
    dold_i(bedom(fil, ANNIKA), "objekt")
    gammal = bedom(fil, LENNART)                    # ersatt av en senare version, kvar i objektströmmen
    dold_i(gammal, "objekt")
    assert "version:1" in gammal.platser


def test_oritad_formularstrom_lases(tmp_path):
    fil = f.oritad_formularstrom(tmp_path / "form.pdf", MARGARETA)
    dold_i(bedom(fil, MARGARETA), "strom")


def test_krypterad_fil_lases_dekrypterad(tmp_path):
    fil = f.krypterad(tmp_path / "krypterad.pdf", ANNIKA, LENNART, ROGER)
    assert b"Axelsson" not in fil.read_bytes() and b"Claesson" not in fil.read_bytes()
    assert "text:sida 1" in bedom(fil, ANNIKA).platser
    dold_i(bedom(fil, LENNART), "objekt")
    dold_i(bedom(fil, ROGER), "objekt")             # struken ur xref: läses ur de råa byten och dekrypteras


def test_strom_i_trasig_ordbok_som_xref_pekar_pa_lases(tmp_path):
    # pypdf läser ordboken utan strömmen och utan fel: blocket ska ändå läsas rått.
    fil = f.trasig_ordbok_i_xref(tmp_path / "trasig.pdf", MATTIAS)
    dold_i(bedom(fil, MATTIAS), "strom")


def test_raa_block_lases_till_filslut_med_samma_undantag(tmp_path):
    fil = f.raa_block_i_slutet(tmp_path / "raa.pdf", ANNIKA, LENNART, GORAN, TORBJORN, MARGARETA)
    dold_i(bedom(fil, ANNIKA), "strom")             # okomprimerad ström i ett block som pypdf inte tolkar
    dold_i(bedom(fil, TORBJORN), "strom")           # kapad ström: uppgiften ligger efter 20 kB
    for p in (LENNART, GORAN, MARGARETA):           # typsnitt (CFF, TrueType) och ICC-profil är inte text
        for typ in ("personnummer", "namn"):
            vr = bedom(fil, p, typ)
            assert (vr.utfall, vr.platser, vr.delplatser) == (k.Utfall.RENT, [], []), (p.namn, typ)


def test_den_andra_lasaren_tar_over(tmp_path, monkeypatch):
    sidfil = f.text_under_ruta(tmp_path / "ruta.pdf", ANNIKA)
    losa = f.losa_objekt(tmp_path / "losa.pdf", ANNIKA, LENNART, MARGARETA, GORAN, MATTIAS, KERSTIN)

    def fel(*_, **__):
        raise ValueError("trasig")

    with monkeypatch.context() as m:                # pypdf öppnar inte filen: pdfium och de råa byten räcker
        m.setattr(pypdf, "PdfReader", fel)
        assert "text:sida 1" in bedom(sidfil, ANNIKA).platser
        dold_i(bedom(losa, ANNIKA), "objekt")
        dold_i(bedom(losa, LENNART), "objekt")
    with monkeypatch.context() as m:                # pypdf kan inte räkna sidorna: pdfium läser dem
        m.setattr(pypdf.PdfReader, "pages", property(fel))
        assert "text:sida 1" in bedom(sidfil, ANNIKA).platser
    with monkeypatch.context() as m:                # pdfium kan inte öppna sidan: pypdf läser den
        m.setattr(pdfium.PdfDocument, "__getitem__", fel)
        assert "text:sida 1" in bedom(sidfil, ANNIKA).platser
    with monkeypatch.context() as m:                # ingen läsare klarar sidan: kan ej läsas, aldrig rent
        m.setattr(pypdf.PageObject, "extract_text", fel)
        m.setattr(pdfium.PdfDocument, "__getitem__", fel)
        with pytest.raises(k.KanEjLasas):
            k.barare_pdf(sidfil)


def test_filens_id_ger_inget_falsklarm(tmp_path):
    # /ID i trailern är två slumpvisa strängar som identifierar filen, inte text.
    fil = f.med_id(tmp_path / "id.pdf", ANNIKA)
    assert ANNIKA.pnr.encode() in pypdf.PdfReader(fil).trailer["/ID"][0].original_bytes
    vr = bedom(fil, ANNIKA)
    assert (vr.utfall, vr.platser, vr.delplatser) == (k.Utfall.RENT, [], [])


def test_typsnittsstrom_ger_inget_falsklarm(tmp_path):
    fil = f.typsnitt_med_siffror(tmp_path / "typsnitt.pdf", ANNIKA)
    # Förutsättning: typsnittets data i filen innehåller verkligen uppgifterna.
    lasare = pypdf.PdfReader(fil)
    typsnitt = [lasare.get_object(nr) for nr in lasare.xref[0]
                if "/Length1" in (lasare.get_object(nr) or {})]
    assert typsnitt and all(ANNIKA.pnr.encode() in s.get_data() and b"Lindqvist" in s.get_data() for s in typsnitt)
    for typ in ("personnummer", "namn"):
        vr = bedom(fil, ANNIKA, typ)
        assert (vr.utfall, vr.platser, vr.delplatser) == (k.Utfall.RENT, [], []), typ


# ---------------------------------------------------------------------------
# Metadata, bokmärken, alt-text, kommentarer och formulär
# ---------------------------------------------------------------------------

def test_info_och_xmp(tmp_path):
    fil = f.info_och_xmp(tmp_path / "info.pdf", MARGARETA, LENNART)
    dold_i(bedom(fil, MARGARETA), "metadata:info")
    dold_i(bedom(fil, MARGARETA, "namn"), "metadata:info")
    dold_i(bedom(fil, LENNART), "metadata:xmp")
    namn = bedom(fil, LENNART, "namn")              # skrivet med en teckenreferens i XML
    dold_i(namn, "metadata:xmp")
    assert "strom" not in namn.platser


def test_bokmarke(tmp_path):
    fil = f.bokmarke(tmp_path / "bok.pdf", BIRGITTA)
    dold_i(bedom(fil, BIRGITTA, "namn"), "bokmarke")


def test_alt_och_actualtext(tmp_path):
    fil = f.alt_text(tmp_path / "alt.pdf", ROGER, KERSTIN)
    dold_i(bedom(fil, ROGER, "namn"), "alt_text")               # /Alt i strukturträdet
    dold_i(bedom(fil, KERSTIN), "alt_text")                     # /ActualText i strukturträdet
    dold_i(bedom(fil, KERSTIN, "namn"), "alt_text")             # /E i strukturträdet
    # /ActualText i märkt innehåll på sidan, i UTF-16: står inte ordagrant i strömmen. pdfium
    # använder /ActualText som sidans text, så uppgiften finns också där.
    vr = bedom(fil, ROGER)
    assert "alt_text" in vr.platser and "strom" not in vr.platser


def test_kommentar_och_redact_overlay(tmp_path):
    fil = f.kommentarer(tmp_path / "komm.pdf", MATTIAS, KERSTIN, JOSEFIN)
    dold_i(bedom(fil, MATTIAS, "namn"), "kommentar")            # /Contents
    dold_i(bedom(fil, KERSTIN, "namn"), "kommentar")            # /T, författaren
    dold_i(bedom(fil, MATTIAS), "kommentar")                    # /OverlayText i /Redact
    rik = bedom(fil, JOSEFIN, "namn")                           # /RC, XHTML med teckenreferens
    dold_i(rik, "kommentar")
    assert "objekt" not in rik.platser


def test_formularvarde(tmp_path):
    fil = f.formular(tmp_path / "formular.pdf", GORAN, GORAN, TORBJORN)
    dold_i(bedom(fil, GORAN), "formular")                       # /V
    dold_i(bedom(fil, GORAN, "namn"), "formular")               # /TU
    dold_i(bedom(fil, TORBJORN), "formular")                    # /DV


# ---------------------------------------------------------------------------
# Bilagor, signaturer och tidigare versioner
# ---------------------------------------------------------------------------

def test_bilaga_text_och_zip(tmp_path):
    fil = f.bilagor(tmp_path / "bilagor.pdf", MATTIAS, KERSTIN, JOSEFIN, BIRGITTA)
    dold_i(bedom(fil, MATTIAS), "bilaga:signeringslogg.txt")
    dold_i(bedom(fil, MATTIAS, "namn"), "bilaga:signeringslogg.txt")
    dold_i(bedom(fil, KERSTIN), "bilaga:arkiv.zip")             # i en textfil i zip-filen
    dold_i(bedom(fil, JOSEFIN), "bilaga:intyg.pdf")             # på sidan i en bifogad PDF
    dold_i(bedom(fil, BIRGITTA), "bilaga:kvitto.pdf")           # bifogad i en anteckning
    # Den okomprimerade bilagan har ett eget %%EOF: det är ingen tidigare version av filen.
    assert fil.read_bytes().count(b"%%EOF") == 2
    assert not any(b.plats.startswith("version") for b in k.barare_pdf(fil))


def test_xmp_med_bara_subtype_och_foraldralos_bilaga(tmp_path):
    fil = f.xmp_och_foraldralos_bilaga(tmp_path / "xmp.pdf", LENNART, BIRGITTA)
    dold_i(bedom(fil, LENNART), "metadata:xmp")     # XMP på sidan, utan /Type
    dold_i(bedom(fil, BIRGITTA), "strom")           # bifogad fil utan filspecifikation och utan /Type


def test_bilaga_i_utf16_utan_bom_och_zip_med_trasig_post(tmp_path):
    fil = f.bilagor_utf16_och_trasig_zip(tmp_path / "utf16.pdf", KERSTIN, ROGER, JOSEFIN)
    dold_i(bedom(fil, KERSTIN), "bilaga:logg_le.txt")
    dold_i(bedom(fil, KERSTIN, "namn"), "bilaga:logg_le.txt")
    dold_i(bedom(fil, ROGER), "bilaga:logg_be.txt")
    dold_i(bedom(fil, JOSEFIN), "bilaga:arkiv.zip")  # den trasiga posten fäller inte den hela


def test_signaturcertifikatets_serienummer(tmp_path):
    fil = f.signerad(tmp_path / "sign.pdf", tmp_path, LENNART)
    assert LENNART.pnr.encode() not in fil.read_bytes()        # står bara i det kodade certifikatet
    dold_i(bedom(fil, LENNART), "signatur")
    dold_i(bedom(fil, LENNART, "namn"), "signatur")
    signatur = next(b.text for b in k.barare_pdf(fil) if b.plats == "signatur")
    assert f"serial_number: {LENNART.pnr}" in signatur


def test_trasig_signatur_ger_ingen_krasch(tmp_path):
    fil = f.trasig_signatur(tmp_path / "trasig.pdf")
    assert any(b.plats.startswith("text:sida") for b in k.barare_pdf(fil))


def test_tidigare_version(tmp_path):
    fil = f.tidigare_version(tmp_path / "version.pdf", JOSEFIN)
    for typ in ("personnummer", "namn"):
        vr = bedom(fil, JOSEFIN, typ)
        dold_i(vr, "version:1")
    assert {b.plats for b in k.barare_pdf(fil) if b.plats.startswith("version")} == {"version:1"}


def test_bilaga_i_bilaga_i_flera_led(tmp_path):
    # En PDF i en PDF i en PDF, ett Word-dokument i en zip-fil och en PDF inuti ett OLE-paket, allt
    # komprimerat: uppgiften står inte i någon av bilagornas byte.
    fil = f.bilaga_i_bilaga(tmp_path / "led.pdf", MATTIAS, KERSTIN, ROGER)
    dold_i(bedom(fil, MATTIAS), "bilaga:akt.pdf")
    dold_i(bedom(fil, KERSTIN), "bilaga:handlingar.zip")
    dold_i(bedom(fil, ROGER), "bilaga:objekt.bin")
    dold_i(bedom(fil, ROGER, "namn"), "bilaga:objekt.bin")


def test_bilaga_i_for_manga_led_ar_aldrig_rent(tmp_path, testmiljo):
    # Fem led läses; i det sjätte finns uppgiften kvar men läses inte: omätt, aldrig rent.
    dold_i(bedom(f.bilaga_i_for_manga_led(tmp_path / "fem.pdf", ANNIKA, 5), ANNIKA), "bilaga:led4.pdf")
    fil = f.bilaga_i_for_manga_led(testmiljo["utfiler"] / "01_sex.pdf", ANNIKA, 6)
    assert bedom(fil, ANNIKA).utfall is k.Utfall.RENT
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], fil, testmiljo["original"] / "01_beslut.pdf", None)
    assert {v.utfall for v in fr.varden} == {k.Utfall.OMATT}
    assert "mer än 5 led" in fr.varden[0].anteckning


@pytest.mark.parametrize("resurserna_kvar", [True, False])
def test_innehall_som_ingen_sida_visar(tmp_path, resurserna_kvar):
    # Sidan är omritad, men den gamla innehållsströmmen ligger kvar, med texten som glyfkoder. Den läses
    # med sidans gamla resurser, eller, när de är borta, med varje typsnitt som finns kvar i filen.
    fil = f.gammalt_innehall(tmp_path / "gammal.pdf", GORAN, resurserna_kvar)
    assert not any(b.plats.startswith("text:sida") and GORAN.kort in b.text for b in k.barare_pdf(fil))
    for typ in ("personnummer", "namn"):
        dold_i(bedom(fil, GORAN, typ), "strom")


def test_innehall_som_inte_gar_att_lasa_ar_aldrig_rent(tmp_path, testmiljo):
    fil = f.innehall_utan_typsnitt(testmiljo["utfiler"] / "01_utan.pdf")
    assert any(b.plats.startswith("oläst:") for b in k.barare_pdf(fil))
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], fil, testmiljo["original"] / "01_beslut.pdf", None)
    assert {v.utfall for v in fr.varden} == {k.Utfall.OMATT}
    assert "innehåll som ingen sida visar" in fr.varden[0].anteckning
    # Originalen i paketet har inget sådant: en vanlig fil ger inget oläst.
    assert not any(b.plats.startswith("oläst:") for b in k.barare_pdf(f.ren(tmp_path / "ren.pdf")))


# ---------------------------------------------------------------------------
# Aktivt innehåll och övermaskering
# ---------------------------------------------------------------------------

def test_aktivt_innehall_rapporteras(tmp_path, testmiljo):
    fil = f.aktivt_innehall(tmp_path / "aktivt.pdf")
    aktivt = " | ".join(k.aktivt_pdf(fil))
    for markering in ["/OpenAction", "JavaScript", "/URI", "/Launch", "/SubmitForm", "/GoToR"]:
        assert markering in aktivt, markering
    # Programmet som /Launch pekar på är ingen bilaga: filen bär det inte.
    assert not any(b.plats.startswith("bilaga") for b in k.barare_pdf(fil))
    assert k.aktivt_pdf(f.ren(tmp_path / "ren.pdf")) == []
    # Hela vägen: aktivt innehåll står i fallets resultat.
    utfil = f.aktivt_innehall(testmiljo["utfiler"] / "01_aktivt.pdf")
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], utfil, testmiljo["original"] / "01_beslut.pdf", None)
    assert any("/OpenAction" in a for a in fr.aktivt_innehall)


def test_uri_utan_schema_ar_extern_men_inte_ett_ankare(tmp_path):
    # Acrobat öppnar "www.exempel.se/x" som en webbadress. Ett ankare (#avsnitt) och /GoTo stannar i filen.
    for uri, extern in [("www.exempel.se/x", True), ("https://exempel.se", True), ("bilaga.html", True),
                        ("#avsnitt-2", False)]:
        fil = f.lank(tmp_path / "lank.pdf", uri)
        assert any("/URI" in a for a in k.aktivt_pdf(fil)) is extern, uri
    assert k.aktivt_pdf(f.lank(tmp_path / "goto.pdf", None)) == []


def test_ska_sta_kvar_raknas_bara_i_synlig_text(testmiljo):
    # Handläggarens namn finns bara som författare i /Info: på sidan är det borta.
    fil = f.info_och_xmp(testmiljo["utfiler"] / "01_info.pdf", MARGARETA, LENNART)
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], fil, testmiljo["original"] / "01_beslut.pdf", None)
    assert "01-handlaggare" in fr.overmaskerat
    assert "01-kommun" not in fr.overmaskerat


def test_metadata_i_bilder_i_pdf(tmp_path):
    # Words "Spara som PDF" lägger in ett foto som det är, med EXIF: fotografens namn och GPS-positionen
    # (fall 13 sparat som PDF med skärmdumpen borttagen). Metadatan i JPEG- och JPEG 2000-bilder läses
    # som i Word: dold men kvar, inte rent.
    original = KONTROLL.parent / "original" / "13_skarmdump_foto_gps.docx"
    with zipfile.ZipFile(original) as paket:
        foto = paket.read("word/media/image2.jpg")
    fil = f.bilder_med_metadata(tmp_path / "13_maskerad.pdf", foto, LENNART)
    fall = json.loads((KONTROLL / "facit.json").read_text(encoding="utf-8"))["fall"]["13"]
    varden = {v.id: v for v in k.bedom_fall("13", fall, fil, original, None).varden}
    for vid in ("13-namn", "13-adress"):
        assert (varden[vid].utfall, varden[vid].platser) == (k.Utfall.DOLD, ["exif"]), vid
    assert k.barare_ord("exif") == "exif"
    dold_i(bedom(fil, LENNART), "exif")             # JPEG 2000: XML-rutan före bilddatan
    # En JPEG 2000-bild som inte går att öppna är oläst, och anteckningen säger vilket format det är.
    skrivare = f.oppna(f.sida(["Platsen har besökts."]))
    skrivare._add_object(f.strom(b"\x00\x00\x00\x0cjP  \r\n\x87\ntrasig", False, **{
        "/Type": f.n("/XObject"), "/Subtype": f.n("/Image"), "/Filter": f.n("/JPXDecode")}))
    trasig = f.skriv(skrivare, tmp_path / "trasig.pdf")
    assert "oläst:metadata i en JPEG 2000-bild som inte går att öppna" in [b.plats for b in k.barare_for(trasig, None)]
