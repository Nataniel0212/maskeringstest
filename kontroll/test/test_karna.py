"""Prov för kontrollprogrammets kärna: skrivsätt, sökning, utfall, utfiler och kommandorad."""
from __future__ import annotations

import json
import random
import re
import shutil
from pathlib import Path

import pytest

import kontrollera as k
from provfiler import FOT, KONTROLL, skapa_docx, skapa_docx_xml, skapa_pdf, skapa_pdf_korningar

PNR = "197909212388"


def las_rapport(ut: Path) -> tuple[str, dict]:
    return (ut / "rapport.txt").read_text(encoding="utf-8"), json.loads((ut / "rapport.json").read_text(encoding="utf-8"))


def kor(miljo: dict, *mappar: Path, ut: Path | None = None) -> tuple[int, Path]:
    ut = ut or miljo["rot"] / "rapport"
    kod = k.main([*map(str, mappar), "--facit", str(miljo["facit_fil"]), "--original", str(miljo["original"]),
                  "--ut", str(ut)])
    return kod, ut


# ---------------------------------------------------------------------------
# Skrivsätt
# ---------------------------------------------------------------------------

def test_former_pnr():
    hela, delar = k.former_pnr(PNR)
    for form in ["197909212388", "7909212388", "790921-2388", "19790921-2388", "790921 2388",
                 "790921\u20112388", "790921+2388", "19790921 2388"]:
        assert form in hela, form
    assert "-2388" in delar
    assert "790921-" in delar
    assert not set(hela) & set(delar)


def test_former_pnr_med_tio_siffror():
    # Med --varden kan ett personnummer stå med tio siffror.
    hela, delar = k.former_pnr("790921-2388")
    assert "7909212388" in hela and "790921-2388" in hela
    assert "-2388" in delar and "790921-" in delar
    # Födelsedatumet hittas också med seklet framför, fast sökordet bara har tio siffror.
    assert k.sok("Född 19790921-XXXX", (hela, delar), "personnummer") is k.Niva.DEL


def test_former_namn():
    hela, delar = k.former_namn("Annika Lindqvist")
    for form in ["Lindqvist", "Lindqvists", "LINDQVIST", "LINDQVISTS"]:
        assert form in hela, form
    assert delar == ["Annika"]


# ---------------------------------------------------------------------------
# Sökning
# ---------------------------------------------------------------------------

def test_sok_hittar_pnr_i_lopande_text():
    former = k.former_pnr(PNR)
    for text in ["Sökande: Annika Lindqvist, 790921-2388, Smedjegatan 12.",
                 "personnummer 19790921 2388 enligt ansökan",
                 "pnr:7909212388",
                 "Personnummer 197909212388.",
                 "790921\u20112388",                  # hårt bindestreck
                 "790921\u00a02388",                  # hårt blanksteg
                 "Beslut 2026-12-09. 790921-2388 har ansökt.",
                 "Sökande7909212388",                 # ihop med ett ord som slutar på a–f
                 "79 09 21-23 88"]:
        assert k.sok(text, former, "personnummer") is k.Niva.HEL, text
    assert k.sok("Personnummer: XXXXXX-2388", former, "personnummer") is k.Niva.DEL
    assert k.sok("Född 790921-XXXX", former, "personnummer") is k.Niva.DEL
    assert k.sok("Född 19790921-XXXX", former, "personnummer") is k.Niva.DEL
    for text in ["Diarienummer KS 2026/44, sida 2388", "Belopp -23880 kr", "Född 1979-09-21", "",
                 "Ärende 1790921-17"]:                # födelsedatumet inuti ett annat tal
        assert k.sok(text, former, "personnummer") is None, text


def test_sok_ord_ihop_med_numret_ar_inte_hexdata():
    # pypdf klistrar ihop körningar som står nära varandra. Ord som slutar eller börjar på a–f
    # (Sökande, Ärende, Född, Beslut, Datum) får inte göra numret till "hexdata".
    former = k.former_pnr(PNR)
    for text in ["Sökande790921-2388Beslut", "Sokande7909212388Beslut", "Ärende197909212388Datum",
                 "Född7909212388Beslutad",
                 "a3f0790921-2388c1d2"]:             # med bindestreck är numret aldrig hexdata
        assert k.sok(text, former, "personnummer") is k.Niva.HEL, text
    # Riktiga id, med siffror och bokstäver a–f på båda sidor, är hexdata, men bara i råa bärare
    # (objekt, strömmar, tidigare versioner). I sidtext räknas träffen.
    for text in ["xmp.iid:a3f07909212388c1d2", "a3f0197909212388c1d2",
                 "uuid:5c1e0a3f-9b2d-4e8f-b6c4-3d2e07909212388f1a"]:
        assert k.sok(text, former, "personnummer", ra=True) is None, text
        assert k.sok(text, former, "personnummer") is k.Niva.HEL, text


def test_hexregeln_utan_vinkelparenteser_galler_bara_raa_barare():
    varde = {"id": "x-pnr", "typ": "personnummer", "varde": PNR}
    text = "id a3f07909212388c1d2"
    assert k.bedom_varde(varde, [k.Barare("objekt", text)]).utfall is k.Utfall.RENT
    assert k.bedom_varde(varde, [k.Barare("strom", text)]).utfall is k.Utfall.RENT
    assert k.bedom_varde(varde, [k.Barare("version:1", text)]).utfall is k.Utfall.RENT
    assert k.bedom_varde(varde, [k.Barare("text:sida 1", text, 0)]).utfall is k.Utfall.SYNS
    assert k.bedom_varde(varde, [k.Barare("metadata:xmp", text)]).utfall is k.Utfall.DOLD
    # Hexsträngen inom <> gäller överallt.
    assert k.bedom_varde(varde, [k.Barare("text:sida 1", "<0a1b2c3d7909212388e4f5>", 0)]).utfall is k.Utfall.RENT


def test_decimalregeln_galler_bara_ren_sifferform():
    former = k.former_pnr(PNR)
    assert k.sok("Bilaga 3.790921-2388", former, "personnummer") is k.Niva.HEL
    assert k.sok("kap 1.7909212388", former, "personnummer") is None
    assert k.sok("Belopp 1.790921 2388", former, "personnummer") is k.Niva.HEL


def test_gissa_typ_personnummer_kraver_kontrollsiffra():
    assert k.gissa_typ("197909212388") == "personnummer"
    assert k.gissa_typ("790921-2388") == "personnummer"
    assert k.gissa_typ("7909212389") == "text"              # fel kontrollsiffra
    assert k.gissa_typ("070-174 06 11") == "text"           # ett telefonnummer med tio siffror
    assert k.gissa_typ("Annika Lindqvist") == "namn"


def test_textvarde_med_minst_sex_siffror_soks_i_sifferform():
    telefon = k.former_for("070-174 06 11", "text")
    for text in ["Ring 0701740611", "070 174 06 11", "tel 070-1740611"]:
        assert k.sok(text, telefon, "text") is k.Niva.HEL, text
    assert k.sok("Ring 070-174 06 12", telefon, "text") is None
    # Färre än sex siffror: bara så som det står.
    gata = k.former_for("Kvarngatan 8", "text")
    assert k.sok("Kvarngatan  8", gata, "text") is k.Niva.HEL
    assert k.sok("Box 8", gata, "text") is None


def test_ihopklistrade_korningar_i_pdf_ger_syns(testmiljo):
    fil = skapa_pdf_korningar(testmiljo["utfiler"] / "01.pdf", [("Sökande", 0), ("7909212388", 42), ("Beslut", 57)])
    assert "Sökande7909212388Beslut" in k.barare_for(fil, None)[0].text     # så läser pypdf ut raden
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], fil, testmiljo["original"] / "01_beslut.pdf", None)
    assert {v.id: v.utfall for v in fr.varden}["01-pnr"] is k.Utfall.SYNS


def test_sok_ignorerar_decimaltal():
    former = k.former_pnr(PNR)
    assert k.sok("419.7909212388", former, "personnummer") is None
    assert k.sok("0 0 595.197909212388 842 re f", former, "personnummer") is None
    assert k.sok("7909212388.123456 0 Td", former, "personnummer") is None
    # Ett decimaltal på ett annat ställe hindrar inte en träff.
    assert k.sok("419.7909212388 och 790921-2388", former, "personnummer") is k.Niva.HEL


def test_sok_ignorerar_hex():
    former = k.former_pnr(PNR)
    assert k.sok("/ID [<0a1b2c3d7909212388e4f5a6b7c8d9e0><0A1B2C3D7909212388E4F5A6B7C8D9E0>]",
                  former, "personnummer") is None
    assert k.sok("<00007909212388000000>", former, "personnummer") is None
    # Hexdata utan <> (bara i råa bärare): på båda sidor om numret står hexadecimala tecken med
    # minst en siffra och minst en bokstav a–f.
    assert k.sok("xmp.iid:a3f07909212388c1d2", former, "personnummer", ra=True) is None
    # En kort hexsträng (under 16 tecken) räknas inte som hexdata.
    assert k.sok("<7909212388>", former, "personnummer") is k.Niva.HEL


def test_sok_hittar_genitiv_och_versaler():
    former = k.former_namn("Annika Lindqvist")
    assert k.sok("ANSÖKAN FRÅN LINDQVISTS DÖDSBO", former, "namn") is k.Niva.HEL
    assert k.sok("Lindqvists ansökan", former, "namn") is k.Niva.HEL
    assert k.sok("sökande: annika lindqvist", former, "namn") is k.Niva.HEL


def test_fornamn_ensamt_ar_delvis():
    former = k.former_namn("Annika Lindqvist")
    assert k.sok("Sökande: Annika [maskerat]", former, "namn") is k.Niva.DEL
    assert k.sok("Sökande: [maskerat]", former, "namn") is None


def test_sok_text_och_telefon():
    assert k.sok("Kvarngatan  8,\n998 31 Exempelby", k.former_for("Kvarngatan 8, 998 31 Exempelby", "adress"),
                 "adress") is k.Niva.HEL
    assert k.sok("Adress: Kvarngatan 8", k.former_for("Kvarngatan 8, 998 31 Exempelby", "adress"),
                 "adress") is k.Niva.HEL
    telefon = k.former_for("070-174 06 11", "telefon")
    for text in ["070-174 06 11", "0701740611", "+46 70 174 06 11", "070 174 06 11"]:
        assert k.sok(text, telefon, "telefon") is k.Niva.HEL, text
    assert k.sok("MARGARETA.HEDLUND@EXAMPLE.COM", k.former_for("margareta.hedlund@example.com", "epost"),
                 "epost") is k.Niva.HEL


def test_sok_tankstreck_och_osynliga_tecken():
    # Ett tankstreck står ibland där bindestrecket borde stå (autokorrigering, textigenkänning), och
    # osynliga formattecken (mjukt bindestreck, nollbrett blanksteg) kan dela ett ord utan att synas.
    former = k.former_pnr(PNR)
    for streck in ("\N{EM DASH}", "\N{HORIZONTAL BAR}"):
        assert k.sok(f"790921{streck}2388", former, "personnummer") is k.Niva.HEL, streck
        assert k.sok(f"Född 790921{streck}XXXX", former, "personnummer") is k.Niva.DEL, streck
        assert k.gissa_typ(f"790921{streck}2388") == "personnummer"
    namn = k.former_namn("Annika Lindqvist")
    for tecken in ("\N{SOFT HYPHEN}", "\N{ZERO WIDTH SPACE}", "\N{WORD JOINER}", "\N{ZERO WIDTH NO-BREAK SPACE}"):
        assert k.sok(f"Sökande: Annika Lind{tecken}qvist", namn, "namn") is k.Niva.HEL, hex(ord(tecken))
        assert k.sok(f"7909{tecken}212388", former, "personnummer") is k.Niva.HEL, hex(ord(tecken))
        assert k.sok("Sökande: " + tecken.join("Annika Lindqvist"), namn, "namn") is k.Niva.HEL, hex(ord(tecken))


def test_sok_glesa_tecken_och_blanksteg():
    # Krympta glyfer läses ut med blanksteg mellan tecknen, och textigenkänning lägger ibland ett
    # blanksteg i en e-postadress. Skrivsätt med minst sex tecken jämförs också utan blanksteg.
    assert k.sok("M a l i n  F o r s b e r g", k.former_namn("Malin Forsberg"), "namn") is k.Niva.HEL
    assert k.sok("malin.forsberg @exempelby.se", k.former_for("malin.forsberg@exempelby.se", "epost"),
                 "epost") is k.Niva.HEL
    assert k.sok("Kvarn gatan 8", k.former_for("Kvarngatan 8, 998 31 Exempelby", "adress"), "adress") is k.Niva.HEL


def test_sok_i_tesseracts_text_utan_prickar():
    # Tesseract tappar ofta prickar och ringar ("Sjöberg" läses "Sjoberg"). I Tesseracts text (ocr=True)
    # räknas de inte; i en vanlig text gör de det.
    adress = k.former_for("Södra vägen 11", "adress")
    assert k.sok("Adress: Sodra vagen 11", adress, "adress") is None
    assert k.sok("Adress: Sodra vagen 11", adress, "adress", ocr=True) is k.Niva.HEL
    assert k.sok("Sökande: Goran Sjostrom", k.former_namn("Göran Sjöström"), "namn", ocr=True) is k.Niva.HEL
    assert k.sok("Sökande: Goran [maskerat]", k.former_namn("Göran Sjöström"), "namn", ocr=True) is k.Niva.DEL
    assert k.sok("Född 790921\N{EM DASH}2388", k.former_pnr(PNR), "personnummer", ocr=True) is k.Niva.HEL


# ---------------------------------------------------------------------------
# Bärare och platser
# ---------------------------------------------------------------------------

def test_word_tabb_och_radbrytning_skiljer_orden(tmp_path):
    fil = skapa_docx_xml(tmp_path / "flikar.docx",
                         "<w:p><w:r><w:t>Sökande</w:t><w:tab/><w:t>Annika</w:t></w:r><w:r><w:br/><w:t>Lindqvist</w:t>"
                         "</w:r><w:r><w:tab/><w:t>790921</w:t><w:noBreakHyphen/><w:t>2388</w:t><w:cr/>"
                         "<w:t>Beslutad</w:t></w:r></w:p>")
    text = k.barare_for(fil, None)[0].text
    assert k.normalisera(text) == k.normalisera("Sökande Annika Lindqvist 790921\u20112388 Beslutad")


def test_platser_visar_ocksa_deltraffar():
    # Hela namnet i metadata och förnamnet på sidan: båda platserna redovisas.
    varde = {"id": "x-namn", "typ": "namn", "varde": "Annika Lindqvist"}
    vr = k.bedom_varde(varde, [k.Barare("text:sida 1", "Sökande: Annika", 0),
                               k.Barare("metadata:info", "Författare: Annika Lindqvist")])
    assert vr.utfall is k.Utfall.DOLD
    assert vr.platser == ["metadata:info"]
    assert vr.delplatser == ["text:sida 1"]
    # Bara förnamnet: inga hela platser, en delplats.
    vr = k.bedom_varde(varde, [k.Barare("text:sida 1", "Sökande: Annika", 0)])
    assert (vr.utfall, vr.platser, vr.delplatser) == (k.Utfall.DELVIS, [], ["text:sida 1"])


def test_deltraff_syns_aven_nar_platsen_doljs():
    sokord = [{"id": "sökord 1", "typ": "namn", "varde": "Annika Lindqvist"}]
    fr = k.FallResultat("1", "a.pdf", k.Utfall.DELVIS,
                        [k.VardeResultat("sökord 1", k.Utfall.DELVIS, [], ["bilaga:Lindqvist.pdf"])],
                        [], True, [])
    k.dolj_resultat(fr, sokord)
    assert fr.varden[0].delplatser == ["bilaga:[dolt]"]
    rad = "\n".join(k.detaljer(fr, "fil 1"))
    assert "bilaga:[dolt] (del)" in rad and "lindqvist" not in rad.casefold()


def test_filnamn_ar_en_barare(testmiljo):
    # Lösningen maskerar innehållet men döper filen efter den sökande.
    pdf = skapa_pdf(testmiljo["utfiler"] / "01_Lindqvist_790921-2388.pdf", ["Sökande: [maskerat]"])
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], pdf, testmiljo["original"] / "01_beslut.pdf", None)
    varden = {v.id: v for v in fr.varden}
    assert (varden["01-pnr"].utfall, varden["01-pnr"].platser) == (k.Utfall.DOLD, ["filnamn"])
    assert (varden["01-namn"].utfall, varden["01-namn"].platser) == (k.Utfall.DOLD, ["filnamn"])
    docx = skapa_docx(testmiljo["utfiler"] / "02_Axelsson.docx", ["Till [maskerat]"])
    fr = k.bedom_fall("02", testmiljo["facit"]["fall"]["02"], docx, testmiljo["original"] / "02_brev.docx", None)
    assert {v.id: v.platser for v in fr.varden}["02-namn"] == ["filnamn"]
    # Understreck och punkt i filnamnet räknas som skiljetecken.
    pdf = skapa_pdf(testmiljo["utfiler"] / "01_790921_2388.pdf", ["Sökande: [maskerat]"])
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], pdf, testmiljo["original"] / "01_beslut.pdf", None)
    assert {v.id: v.utfall for v in fr.varden}["01-pnr"] is k.Utfall.DOLD


# ---------------------------------------------------------------------------
# Utfiler och utfall
# ---------------------------------------------------------------------------

def test_utfallens_ordning_ar_allvar():
    assert [u.name for u in k.Utfall] == ["SYNS", "DOLD", "DELVIS", "RENT", "INGEN_UTFIL", "KAN_EJ_LASAS", "OMATT"]


def test_hitta_utfil_tal_annat_namn_och_format(tmp_path):
    for namn, nr, vantat in [("01_maskerad.docx.pdf", "01", "01_maskerad.docx.pdf"),
                             ("01.pdf", "01", "01.pdf"),
                             ("02 brev.DOCX", "02", "02 brev.DOCX"),
                             ("010_x.pdf", "01", None),
                             ("01_x.txt", "01", None),
                             ("x_01.pdf", "01", None)]:
        mapp = tmp_path / namn.replace(".", "_")
        mapp.mkdir()
        (mapp / namn).write_bytes(b"x")
        hittad = k.hitta_utfil(mapp, nr)
        assert (hittad.name if hittad else None) == vantat, namn
    # Flera som passar: den första i namnordning.
    mapp = tmp_path / "flera"
    mapp.mkdir()
    for namn in ["01_b.pdf", "01_a.docx", "010.pdf"]:
        (mapp / namn).write_bytes(b"x")
    assert k.hitta_utfil(mapp, "01").name == "01_a.docx"


def test_word_in_pdf_ut(testmiljo):
    # Fall 02 är ett Word-dokument; lösningen lämnar en PDF med uppgifterna kvar.
    skapa_pdf(testmiljo["utfiler"] / "02.pdf", ["Till Lennart Axelsson, 19500228-1839"])
    fr = k.bedom_fall("02", testmiljo["facit"]["fall"]["02"], testmiljo["utfiler"] / "02.pdf",
                      testmiljo["original"] / "02_brev.docx", None)
    assert fr.fil == "02.pdf"
    assert {v.id: v.utfall for v in fr.varden} == {"02-pnr": k.Utfall.SYNS, "02-namn": k.Utfall.SYNS}


def test_maskerad_utfil_ger_rent_och_delvis(testmiljo):
    fall = testmiljo["facit"]["fall"]["01"]
    ren = skapa_pdf(testmiljo["utfiler"] / "01_ren.pdf",
                    ["Exempelby kommun", "Beslut KS 2026/41", "Sökande: [maskerat]",
                     "Bostadsanpassningsbidrag beviljas för ändring av badrum.", "Handläggare: Thomas Berglund"])
    fr = k.bedom_fall("01", fall, ren, testmiljo["original"] / "01_beslut.pdf", None)
    assert fr.utfall is k.Utfall.RENT
    assert fr.overmaskerat == []
    assert fr.sokbar_text is True
    delvis = skapa_pdf(testmiljo["utfiler"] / "01_delvis.pdf", ["Sökande: Annika [maskerat], XXXXXX-2388"])
    fr = k.bedom_fall("01", fall, delvis, testmiljo["original"] / "01_beslut.pdf", None)
    assert fr.utfall is k.Utfall.DELVIS
    assert {v.id: v.utfall for v in fr.varden} == {"01-pnr": k.Utfall.DELVIS, "01-namn": k.Utfall.DELVIS}
    # Diarienummer, beslut, kommun och handläggare saknas: övermaskerat.
    assert fr.overmaskerat == ["01-dnr", "01-beslut", "01-kommun", "01-handlaggare"]


def test_saknad_utfil_ger_ingen_utfil(testmiljo):
    fall = testmiljo["facit"]["fall"]["01"]
    fr = k.bedom_fall("01", fall, None, testmiljo["original"] / "01_beslut.pdf", None)
    assert fr.utfall is k.Utfall.INGEN_UTFIL
    assert fr.fil is None
    assert all(v.utfall is k.Utfall.INGEN_UTFIL for v in fr.varden)
    # Hela vägen: en tom utmapp ger "ingen utfil" i varje fall, inte "rent".
    kod, ut = kor(testmiljo, testmiljo["utfiler"])
    assert kod == 0
    _, data = las_rapport(ut)
    assert {nr: f["resultat"]["utfiler"]["utfall"] for nr, f in data["fall"].items()} == \
        {"01": "INGEN_UTFIL", "02": "INGEN_UTFIL"}


def test_trasig_fil_ger_kan_ej_lasas(testmiljo):
    utfiler = testmiljo["utfiler"]
    slump = random.Random(1).randbytes(5000)
    (utfiler / "01_slump.pdf").write_bytes(slump)
    (utfiler / "02_slump.docx").write_bytes(slump)
    # Med PDF-huvud når filerna pdfium: slumpbytes efter huvudet, och en PDF som kapats på 60 och 85 %.
    (utfiler / "01_huvud.pdf").write_bytes(b"%PDF-1.7\n" + slump)
    hel = skapa_pdf(utfiler / "01_hel.pdf", ["Sökande: Annika Lindqvist, 790921-2388"]).read_bytes()
    for andel in (60, 85):
        (utfiler / f"01_kapad{andel}.pdf").write_bytes(hel[:len(hel) * andel // 100])
    skyddad = skapa_pdf(utfiler / "01_skyddad.pdf", ["Sökande: Annika Lindqvist, 790921-2388"], losenord="hemligt")
    for fil, nr in [(utfiler / "01_slump.pdf", "01"), (utfiler / "02_slump.docx", "02"), (skyddad, "01"),
                    (utfiler / "01_huvud.pdf", "01"), (utfiler / "01_kapad60.pdf", "01"),
                    (utfiler / "01_kapad85.pdf", "01")]:
        fr = k.bedom_fall(nr, testmiljo["facit"]["fall"][nr], fil, testmiljo["original"] / "x", None)
        assert fr.utfall is k.Utfall.KAN_EJ_LASAS, fil.name
        assert fr.sokbar_text is None
        assert fr.anteckningar, fil.name
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], skyddad, testmiljo["original"] / "x", None)
    assert "lösenord" in fr.anteckningar[0]
    for namn in ["01_hel.pdf", "01_huvud.pdf", "01_kapad60.pdf", "01_kapad85.pdf"]:
        (utfiler / namn).unlink()
    # Hela vägen: ingen krasch, och "kan ej läsas" i rapporten.
    (utfiler / "01_skyddad.pdf").unlink()
    kod, ut = kor(testmiljo, utfiler)
    assert kod == 0
    text, data = las_rapport(ut)
    assert data["fall"]["01"]["resultat"]["utfiler"]["utfall"] == "KAN_EJ_LASAS"
    assert data["fall"]["02"]["resultat"]["utfiler"]["utfall"] == "KAN_EJ_LASAS"
    assert "kan ej läsas" in text


def test_aes256_med_losenord_ger_kan_ej_lasas(testmiljo):
    pytest.importorskip("cryptography")     # pypdf behöver cryptography för att skriva AES
    fil = skapa_pdf(testmiljo["utfiler"] / "01_aes.pdf", ["Sökande: Annika Lindqvist, 790921-2388"],
                    losenord="hemligt", algoritm="AES-256")
    fr = k.bedom_fall("01", testmiljo["facit"]["fall"]["01"], fil, testmiljo["original"] / "x", None)
    assert fr.utfall is k.Utfall.KAN_EJ_LASAS
    assert fr.anteckningar == ["lösenordsskyddad"]


def test_filer_i_andra_format_redovisas(testmiljo):
    # En lösning som lämnar .odt eller .txt: filen läses inte, men det syns i rapporten.
    (testmiljo["utfiler"] / "01_svar.odt").write_bytes(b"x")
    (testmiljo["utfiler"] / "anteckningar.txt").write_text("x", encoding="utf-8")
    kod, ut = kor(testmiljo, testmiljo["utfiler"])
    assert kod == 0
    text, data = las_rapport(ut)
    fall01 = data["fall"]["01"]["resultat"]["utfiler"]
    # Lösningen lämnade en fil, men i ett format som kontrollen inte läser: "kan ej läsas".
    assert fall01["utfall"] == "KAN_EJ_LASAS"
    assert fall01["fil"] == "01_svar.odt"
    assert any("01_svar.odt" in a and "formatet stöds inte" in a for a in fall01["anteckningar"])
    assert {v["utfall"] for v in fall01["varden"]} == {"KAN_EJ_LASAS"}
    assert data["fall"]["02"]["resultat"]["utfiler"]["utfall"] == "INGEN_UTFIL"
    assert data["ej_lasta_filer"] == {"utfiler": ["01_svar.odt", "anteckningar.txt"]}
    assert "anteckningar.txt" in text


def test_varde_som_saknas_i_originalet_blir_omatt(testmiljo):
    facit = testmiljo["facit"]
    facit["fall"]["01"]["varden"].append(
        {"id": "01-telefon", "typ": "telefon", "varde": "070-174 06 14", "barare": ["textlager"],
         "vantat_utfall_original": "SYNS", "synlig_plats": [], "bild_plats": []})
    testmiljo["facit_fil"].write_text(json.dumps(facit, ensure_ascii=False), encoding="utf-8")
    # Utfilen innehåller telefonnumret, men originalet gör det inte: det går inte att mäta.
    skapa_pdf(testmiljo["utfiler"] / "01_ut.pdf", ["Telefon 070-174 06 14"])
    kod, ut = kor(testmiljo, testmiljo["utfiler"])
    assert kod == 0
    _, data = las_rapport(ut)
    for kolumn in ["original", "utfiler"]:
        varden = {v["id"]: v for v in data["fall"]["01"]["resultat"][kolumn]["varden"]}
        assert varden["01-telefon"]["utfall"] == "OMATT", kolumn
        assert varden["01-telefon"]["anteckning"]
    original = data["fall"]["01"]["resultat"]["original"]
    assert {v["id"]: v["utfall"] for v in original["varden"]}["01-pnr"] == "SYNS"
    assert original["utfall"] == "SYNS"
    # Utfilen har inget annat än telefonnumret: resten är rent, så fallet blir omätt, inte rent.
    assert data["fall"]["01"]["resultat"]["utfiler"]["utfall"] == "OMATT"


# ---------------------------------------------------------------------------
# Rapporten och kommandoraden
# ---------------------------------------------------------------------------

def test_rapport_har_sammanfattning_overst(testmiljo):
    shutil.copy(testmiljo["original"] / "01_beslut.pdf", testmiljo["utfiler"] / "01_beslut.pdf")
    kod, ut = kor(testmiljo, testmiljo["utfiler"])
    assert kod == 0
    text, data = las_rapport(ut)
    rader = text.splitlines()
    tabell = next(i for i, r in enumerate(rader) if r.startswith("Fall "))
    assert "original" in rader[tabell] and "utfiler" in rader[tabell]
    assert rader[tabell + 2].startswith("01") and "syns" in rader[tabell + 2]
    assert rader[tabell + 3].startswith("02") and "ingen utfil" in rader[tabell + 3]
    assert text.index("Fall ") < text.index("Detaljer")
    assert data["kolumner"] == ["original", "utfiler"]
    assert data["fall"]["01"]["resultat"]["original"]["utfall"] == "SYNS"
    assert data["fall"]["02"]["resultat"]["original"]["utfall"] == "SYNS"


def test_flera_filer_for_ett_fall_kontrolleras_alla(testmiljo, capsys):
    # En lösning som lämnar både "01_x.pdf" och "01_x_Redacted.pdf": båda kontrolleras, och den
    # som läcker syns i kolumnen, också när den kommer sist i namnordning.
    utfiler = testmiljo["utfiler"]
    skapa_pdf(utfiler / "01_beslut.pdf", ["Exempelby kommun", "Sökande: [maskerat]", FOT])
    skapa_pdf(utfiler / "01_beslut_Redacted.pdf", ["Sökande: Annika Lindqvist, 790921-2388"])
    kod, ut = kor(testmiljo, utfiler)
    assert kod == 0
    text, data = las_rapport(ut)
    fall01 = data["fall"]["01"]["resultat"]["utfiler"]
    assert fall01["utfall"] == "SYNS" and fall01["fil"] == "01_beslut_Redacted.pdf"
    assert {v["id"]: v["utfall"] for v in fall01["varden"]} == {"01-pnr": "SYNS", "01-namn": "SYNS"}
    assert any("2 filer hör till fallet" in a and "01_beslut.pdf: rent" in a for a in fall01["anteckningar"])
    # Fall 02 har ingen utfil och räknas inte.
    assert "utfiler: övermaskerat i 1 av 1 fall med utfil, ingen sökbar text i 0, flera filer i 1." in text
    # Uppgifterna fördelade på två filer: varje uppgift får det allvarligaste utfallet i någon av dem.
    skapa_pdf(utfiler / "01_beslut.pdf", ["Sökande: Annika Lindqvist"])
    skapa_pdf(utfiler / "01_beslut_Redacted.pdf", ["Personnummer: 790921-2388"])
    _, data = las_rapport(kor(testmiljo, utfiler)[1])
    fall01 = data["fall"]["01"]["resultat"]["utfiler"]
    assert {v["id"]: v["utfall"] for v in fall01["varden"]} == {"01-pnr": "SYNS", "01-namn": "SYNS"}
    capsys.readouterr()


def test_sammanfattningen_visar_positiv_kontroll_och_overmaskering(testmiljo, capsys):
    # En "lösning" som lämnar tomma sidor får rent, men sammanfattningen säger att allt som skulle stå
    # kvar saknas och att filerna saknar sökbar text. Den positiva kontrollen jämförs med facit, och
    # en avvikelse skrivs ut.
    skapa_pdf(testmiljo["utfiler"] / "01_tom.pdf", [])
    skapa_docx(testmiljo["utfiler"] / "02_tom.docx", [])
    facit = testmiljo["facit"]
    facit["fall"]["02"]["varden"][1]["vantat_utfall_original"] = "DOLD"     # facit säger fel om originalet
    testmiljo["facit_fil"].write_text(json.dumps(facit, ensure_ascii=False), encoding="utf-8")
    kod, ut = kor(testmiljo, testmiljo["utfiler"])
    assert kod == 0
    text, data = las_rapport(ut)
    sammanfattning = text.split("Utfallen:")[0]
    assert "Positiv kontroll: 3 av 4 uppgifter i originalen har det utfall som facit säger." in sammanfattning
    assert "  Avviker: 02-namn syns, facit säger dold men kvar" in sammanfattning
    assert "utfiler: övermaskerat i 2 av 2 fall med utfil, ingen sökbar text i 2." in sammanfattning
    assert data["positiv_kontroll"] == {"uppgifter": 4, "som_facit": 3,
                                        "avviker": [{"id": "02-namn", "utfall": "SYNS", "facit": "DOLD"}]}
    assert {f["resultat"]["utfiler"]["utfall"] for f in data["fall"].values()} == {"RENT"}
    utskrift = capsys.readouterr().out
    assert "Positiv kontroll: 3 av 4" in utskrift and "övermaskerat i 2 av 2 fall med utfil" in utskrift
    assert "rent*" not in sammanfattning          # rent utan Tesseract: ingen markering


def test_sammanfattningen_markerar_rent_som_bara_bygger_pa_tesseract():
    # Rent för en uppgift som bara Tesseract har avgjort står som "rent*" i tabellen, med antalet under den
    # och en rad som säger vad det betyder, i båda rapporterna. Annars står det "rent", utan raden.
    def fall_(nr: str, anteckning: str) -> k.FallResultat:
        return k.FallResultat(nr, f"{nr}_ut.pdf", k.Utfall.RENT, [k.VardeResultat(f"{nr}-pnr", k.Utfall.RENT, [], [],
                                                                                   anteckning)], [], True, [])

    facit = {"fall": {nr: {"fil": f"{nr}.pdf", "varden": [{"id": f"{nr}-pnr", "vantat_utfall_original": "SYNS"}]}
                      for nr in ("01", "02")}}
    original = {nr: k.FallResultat(nr, f"{nr}.pdf", k.Utfall.SYNS, [k.VardeResultat(f"{nr}-pnr", k.Utfall.SYNS, [])],
                                   [], True, []) for nr in ("01", "02")}
    for anteckning, stjarna in ((k.BARA_TESSERACT, True), ("", False)):
        resultat = {"original": original, "utfiler": {"01": fall_("01", anteckning), "02": fall_("02", "")}}
        text, sammanfattning, _ = k.rapport_facit(facit, resultat, {"utfiler": []}, {"utfiler": []}, None)
        rader = [r.split() for r in sammanfattning]
        assert ["01", "syns", "rent*" if stjarna else "rent"] in rader and ["02", "syns", "rent"] in rader
        assert ("utfiler: övermaskerat i 0 av 2 fall med utfil, ingen sökbar text i 0"
                + (", rent* i 1." if stjarna else ".")) in sammanfattning
        assert (k.STJARNA[0] in sammanfattning) is stjarna and (k.STJARNA[0] in text) is stjarna
        text, sammanfattning, _ = k.rapport_sokord([{"id": "sökord 1", "typ": "personnummer"}],
                                                   [("utfiler", [fall_("1", anteckning), fall_("2", "")], [])], None)
        assert ["1", "1_ut.pdf", "rent*" if stjarna else "rent"] in [r.split() for r in sammanfattning]
        assert ("rent* i 1 av 2 filer." in sammanfattning) is stjarna and (k.STJARNA[0] in text) is stjarna
    # Anteckningen säger vad rent bygger på, med och utan original, och vad Tesseract inte ser.
    assert "under en ruta" in k.BARA_TESSERACT and "bildpunkterna" not in k.BARA_TESSERACT


def test_rapporten_utan_tesseract_lovar_inte_aldrig_rent(testmiljo, capsys):
    kod, ut = kor(testmiljo, testmiljo["utfiler"])
    assert kod == 0
    text, _ = las_rapport(ut)
    assert "Tesseract: inte angiven." in text and "oftast omätt" in text and "facit_schema.md" in text
    assert 'aldrig "rent"' not in k.__doc__ and "oftast" in k.__doc__
    capsys.readouterr()


def test_anvander_inte_natverket(testmiljo, tmp_path, monkeypatch, capsys):
    # Varje försök att öppna en anslutning ger ett fel: kontrollen ska ändå gå igenom, med och utan --varden.
    import socket

    def stopp(*_a, **_k):
        raise AssertionError("kontrollen försökte använda nätverket")
    for namn in ("socket", "create_connection", "getaddrinfo"):
        monkeypatch.setattr(socket, namn, stopp)
    shutil.copy(testmiljo["original"] / "01_beslut.pdf", testmiljo["utfiler"] / "01_beslut.pdf")
    assert kor(testmiljo, testmiljo["utfiler"])[0] == 0
    sokord = tmp_path / "sokord.txt"
    sokord.write_text(PNR + "\n", encoding="utf-8")
    assert k.main([str(testmiljo["utfiler"]), "--varden", str(sokord), "--ut", str(tmp_path / "s")]) == 0
    capsys.readouterr()


def test_exitkod_2_vid_fel_i_anropet(testmiljo, capsys):
    rot = testmiljo["rot"]
    bas = ["--facit", str(testmiljo["facit_fil"]), "--original", str(testmiljo["original"]), "--ut", str(rot / "ut")]
    assert k.main([str(rot / "finns_inte"), *bas]) == 2
    assert k.main([str(testmiljo["utfiler"]), "--facit", str(rot / "saknas.json"), "--ut", str(rot / "ut")]) == 2
    assert k.main([str(testmiljo["utfiler"]), "--varden", str(rot / "saknas.txt"), "--ut", str(rot / "ut")]) == 2
    assert k.main([str(testmiljo["utfiler"]), *bas, "--tesseract", str(rot / "saknas.exe")]) == 2
    assert k.main([str(testmiljo["utfiler"]), *bas, "--okand-flagga"]) == 2
    assert k.main([]) == 2
    assert not (rot / "ut").exists()
    capsys.readouterr()


def test_varden_skrivs_aldrig_ut(tmp_path, capsys):
    # Mappen och en av filerna har sökordet i namnet; det får inte heller skrivas ut.
    mapp = tmp_path / "Ärende Lindqvist"
    mapp.mkdir()
    skapa_pdf(mapp / "Beslut Lindqvist 790921-2388.pdf",
              ["Exempelby kommun", "Sökande: Annika Lindqvist, 790921-2388", FOT])
    skapa_docx(mapp / "brev.docx", ["Till Annika", "Personnummer 19790921-2388"])
    skapa_pdf(mapp / "ren.pdf", ["Exempelby kommun", "Inga personuppgifter här.", FOT])
    sokord = tmp_path / "sökord.txt"
    sokord.write_text("# mina sökord\n197909212388\n\nAnnika Lindqvist\n", encoding="utf-8")
    ut = tmp_path / "ut"
    kod = k.main([str(mapp), "--varden", str(sokord), "--ut", str(ut)])
    assert kod == 0
    utskrift = capsys.readouterr()
    text, data = las_rapport(ut)
    texter = {"stdout": utskrift.out, "stderr": utskrift.err, "rapport.txt": text,
              "rapport.json": (ut / "rapport.json").read_text(encoding="utf-8")}
    for namn, innehall in texter.items():
        for forbjudet in ["197909212388", "7909212388", "790921", "2388", "lindqvist", "annika"]:
            assert forbjudet not in innehall.casefold(), (namn, forbjudet)
    # Rapporten säger ändå var sökorden finns: rad 2 (personnumret) och rad 4 (namnet).
    assert "sökord 2" in text and "sökord 4" in text
    assert data["lage"] == "sokord"
    filer = data["mappar"][0]["filer"]
    utfall = {f["nr"]: {v["id"]: v["utfall"] for v in f["varden"]} for f in filer}
    assert utfall["1"] == {"sökord 2": "SYNS", "sökord 4": "SYNS"}    # PDF-filen
    assert utfall["2"] == {"sökord 2": "SYNS", "sökord 4": "DELVIS"}  # brevet: bara förnamnet
    assert utfall["3"] == {"sökord 2": "RENT", "sökord 4": "RENT"}    # den rena filen
    assert [f["utfall"] for f in filer] == ["SYNS", "SYNS", "RENT"]


def test_varden_doljer_sokord_i_fil_och_mappnamn(tmp_path, capsys):
    # Understreck och punkt är de vanligaste skiljetecknen i filnamn. Varje namn som har en del av
    # ett sökord (hela numret, födelsedatumet, de fyra sista, ett namn, ett gatunamn) döljs.
    mapp = tmp_path / "Ärende_Lindqvist.2388"
    mapp.mkdir()
    dolda = ["790921_2388.pdf", "19790921.2388.pdf", "beslut_19790921.pdf", "beslut_2388.pdf", "Kvarngatan_8.pdf",
             "LINDQVISTS.beslut.docx", "Bo.pdf", "2388_anteckning.txt",
             "beslut_0611.pdf", "12_34_56.pdf"]           # fyra siffror ur ett telefonnummer
    synliga = ["01_beslut.pdf", "ren.pdf", "anteckning.txt"]
    for namn in dolda + synliga:
        if namn.endswith(".pdf"):
            skapa_pdf(mapp / namn, ["Exempelby kommun", "Inga personuppgifter här.", FOT])
        elif namn.endswith(".docx"):
            skapa_docx(mapp / namn, ["Exempelby kommun", FOT])
        else:
            (mapp / namn).write_text("x", encoding="utf-8")
    sokord = tmp_path / "sökord.txt"
    sokord.write_text("197909212388\nKvarngatan 8\nAnnika Lindqvist\nBo Ek\n+46 70 174 06 11\n08-12 34 56\n",
                      encoding="utf-8")
    ut = tmp_path / "rapport_2388"
    assert k.main([str(mapp), "--varden", str(sokord), "--ut", str(ut)]) == 0
    utskrift = capsys.readouterr()
    text, _ = las_rapport(ut)
    texter = {"stdout": utskrift.out, "stderr": utskrift.err, "rapport.txt": text,
              "rapport.json": (ut / "rapport.json").read_text(encoding="utf-8")}
    for namn, innehall in texter.items():
        for forbjudet in ["2388", "790921", "kvarngatan", "lindqvist", "annika", "bo.pdf", "0611", "12_34_56"]:
            assert forbjudet not in innehall.casefold(), (namn, forbjudet)
    assert "C:[dolt]" not in utskrift.out                   # enhetsbokstaven är inget bärarnamn
    # Namn utan sökord står kvar, så att rapporten går att använda.
    for namn in synliga:
        assert namn in text, namn


def test_dolj_ror_inte_enhetsbokstaven():
    sokord = [{"id": "sökord 1", "typ": "personnummer", "varde": "197909212388"}]
    dolt = k.dolj("C:\\Arbete\\x\\rapport_2388", sokord)
    assert dolt.startswith("C:\\") and "2388" not in dolt and not dolt.startswith("C:[")
    assert k.dolj("D:/arbete/1979-09-21", sokord).startswith("D:/[dolt")
    # Bärarnamn med förled behåller förledet.
    assert k.dolj("bilaga:Lindqvist_2388.pdf", sokord) == "bilaga:[dolt]"
    assert k.dolj("C:\\Arbete\\x\\rapport", sokord) == "C:\\Arbete\\x\\rapport"


def test_hjalptext_och_docstring_om_exitkod_1():
    for text in (k.argumenttolk().epilog, k.__doc__):
        assert "1 vid ett oväntat fel" in " ".join(text.split())
        assert "med --varden visas bara feltypen" in " ".join(text.split())


def test_beroenden_utan_pikepdf_och_med_cryptography():
    # pikepdf (blockeras av Smart App Control) finns inte någonstans; pypdf
    # behöver cryptography för AES.
    rot = KONTROLL.parent
    for fil in [KONTROLL / "kontrollera.py", *sorted((KONTROLL / "test").glob("*.py")),
                *sorted((rot / "bygg").rglob("*.py"))]:
        importer = re.findall(r"^\s*(?:import|from)\s+(\w+)", fil.read_text(encoding="utf-8"), re.M)
        assert not {"pikepdf", "fitz", "pymupdf"} & {i.casefold() for i in importer}, fil.name
    assert "pikepdf" not in (KONTROLL / "facit_schema.md").read_text(encoding="utf-8")
    for fil in [KONTROLL / "requirements-dev.txt", rot / "requirements-bygg.txt"]:
        paket = [re.split(r"[=<>;\s\[]", r, maxsplit=1)[0].casefold()
                 for r in fil.read_text(encoding="utf-8").splitlines() if r.strip() and not r.startswith("#")]
        assert "pikepdf" not in paket and "pymupdf" not in paket, fil.name
        if fil.name == "requirements-dev.txt":
            assert "cryptography" in paket


def test_olasbar_mapp_och_ovantat_fel_med_sokord(tmp_path, monkeypatch, capsys):
    # Med --varden får inte heller ett felmeddelande visa en sökväg eller ett undantag med sökord.
    mapp = tmp_path / "Lindqvist 790921-2388"
    mapp.mkdir()
    skapa_pdf(mapp / "a.pdf", ["Sökande: Annika Lindqvist"])
    sokord = tmp_path / "s.txt"
    sokord.write_text("Annika Lindqvist\n197909212388\n", encoding="utf-8")
    argument = [str(mapp), "--varden", str(sokord), "--ut", str(tmp_path / "ut")]
    verklig_iterdir = Path.iterdir

    def neka(self):
        if self == mapp:
            raise PermissionError(13, "Åtkomst nekad", str(self))
        return verklig_iterdir(self)

    monkeypatch.setattr(Path, "iterdir", neka)
    assert k.main(argument) == 2
    monkeypatch.undo()

    def krascha(*_):
        raise ValueError(f"oväntat i {mapp}: Annika Lindqvist 790921-2388")

    monkeypatch.setattr(k, "bedom_fall", krascha)
    assert k.main(argument) == 1
    utskrift = capsys.readouterr()
    for innehall in (utskrift.out, utskrift.err):
        for forbjudet in ["lindqvist", "annika", "2388", "traceback"]:
            assert forbjudet not in innehall.casefold(), forbjudet
    assert "MAPP nr 1" in utskrift.err and "ValueError" in utskrift.err


def ogonblicksbild(mapp: Path, utom: tuple[str, ...] = ()) -> dict[Path, tuple[int, int]]:
    """Alla filer under mappen med storlek och ändringstid."""
    return {p: (p.stat().st_size, p.stat().st_mtime_ns) for p in mapp.rglob("*")
            if p.is_file() and not any(u in p.parts for u in utom)}


def test_skriver_bara_i_ut(tmp_path, monkeypatch, bygg_miljo):
    rot = tmp_path / "Kontroll å ä ö med mellanslag"
    miljo = bygg_miljo(rot)
    shutil.copy(miljo["original"] / "01_beslut.pdf", miljo["utfiler"] / "01 maskerad å.pdf")
    sokord = rot / "egna sökord.txt"
    sokord.write_text("197909212388\n", encoding="utf-8")
    monkeypatch.chdir(rot)
    fore = ogonblicksbild(rot)
    fore_kontroll = ogonblicksbild(KONTROLL, utom=("__pycache__", ".pytest_cache"))
    ut = rot / "rapport här"
    assert k.main([str(miljo["utfiler"]), "--facit", str(miljo["facit_fil"]),
                   "--original", str(miljo["original"]), "--ut", str(ut)]) == 0
    ut2 = rot / "sökordsrapport"
    assert k.main([str(miljo["utfiler"]), "--varden", str(sokord), "--ut", str(ut2)]) == 0
    efter = ogonblicksbild(rot)
    assert {p: v for p, v in efter.items() if p in fore} == fore          # inget befintligt ändrat
    nya = sorted(p.relative_to(rot).as_posix() for p in efter if p not in fore)
    assert nya == ["rapport här/rapport.json", "rapport här/rapport.txt",
                   "sökordsrapport/rapport.json", "sökordsrapport/rapport.txt"]
    assert ogonblicksbild(KONTROLL, utom=("__pycache__", ".pytest_cache")) == fore_kontroll
