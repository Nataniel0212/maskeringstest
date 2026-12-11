"""De rena filerna för den negativa kontrollen: fem filer i kontroll/test/rena/.

    python bygg/rena_filer.py [--ut MAPP]

Den negativa kontrollen (kontroll/test/test_original.py) söker varje testpersons personnummer och
namn ur bygg/varden.py i de här filerna med --varden och väntar sig att allt är rent. En kontroll
som larmar på filer där uppgifterna inte finns går inte att lita på när den larmar på riktigt.

Filerna liknar testfilerna, med kommunen Exempelby, men har andra påhittade uppgifter: namn,
adresser, telefonnummer (PTS-serien för fiktiv användning, se varden.py) och e-postadresser
(example.com och liknande) som inte står i varden.py, och inga personnummer alls. I stället finns
två tal som liknar ett testnummer, där kontrollen inte ska larma:

* DECIMALTAL, en latitud med tio decimaler, har de tio sista siffrorna i testnumret i fall 04
  (varden.py) i följd. Kontrollen räknar inte siffror som ingår i ett decimaltal. Bilagan i fil 1
  har dessutom hela numret, alla tolv siffror, som decimaler (KVOT). Numret står i skriptet bara
  som decimaler (DECIMALTAL och KVOT nedan), som provet inte räknar som personnummer, så att det kan
  söka efter personnummer i hela skriptet; den som söker på siffrorna hittar dem där.
* ARTAL, datumet 1979-09-21 (och årtalet 1979), är födelsedatumet i samma testnummer.

Uppgifterna står i samma sorts bärare som i testfilerna, så att kontrollen prövas där den kan larma:

1. beslut_parkeringstillstand.pdf  reportlab och pypdf: sidans text, metadata, bokmärke, kommentar,
                                   formulärfält och en bilaga
2. skannat_brev.pdf                en skanning med osynligt textlager (byggd som fall 03): bild och text
3. protokoll_word.pdf              Word 16, Spara som PDF (taggad, med bokmärken och egenskaper)
4. tjansteanteckning.docx          Word 16: sidhuvud, fotnot, spårad borttagning, kommentar, dold
                                   text och en egen egenskap
5. skarmdump_och_foto.docx         Word 16: en skärmdump och ett foto med EXIF (fotografen)

Fil 2 och 5 har bilder: utan Tesseract blir de "omätt", med Tesseract "rent". Word-filerna städas
från Words egna författaruppgifter som testfilerna (word_fall.stada). Varje fil har fotraden FOT.
Alla fem byggs i en tillfällig mapp och kopieras till --ut först när alla har lyckats.

Kräver Windows med Word 16 (fil 3, 4 och 5). Filerna är testfiler som de i original/ (CC0);
skriptet har MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import datetime as dt
import io
import os
import random
import shutil
import sys
import tempfile
import time
from pathlib import Path

import pypdf
from PIL import Image, ImageDraw, ImageFont
from pypdf.generic import BooleanObject, DictionaryObject, NameObject, NumberObject, TextStringObject
from reportlab.pdfgen import canvas

BYGG = Path(__file__).resolve().parent
if str(BYGG) not in sys.path:
    sys.path.insert(0, str(BYGG))

import pdf_fall  # noqa: E402
import skanning  # noqa: E402
import word_com  # noqa: E402
import word_fall  # noqa: E402
from skanning import Text  # noqa: E402
from varden import KOMMUN  # noqa: E402

RENA = BYGG.parent / "kontroll" / "test" / "rena"
FOT = "Testfil – alla uppgifter är påhittade. Filen har inga personnummer."
SKAPARE = "Testfil för maskering (bygg/rena_filer.py)"
HANDLAGGARE = "Patrik Holm"
DECIMALTAL = "63.7909212388"            # de tio sista siffrorna i fall 04:s testnummer, som decimaler
KVOT = "0.197909212388"                 # hela testnumret i fall 04 som decimaler
ARTAL = "1979-09-21"                    # födelsedatumet i samma testnummer
A4 = skanning.A4
VANSTER = pdf_fall.VANSTER


# ---------------------------------------------------------------- 1. beslut: text, metadata, fält, bilaga ...

@pdf_fall.binart
def beslut_parkeringstillstand(fil: Path, arbete: Path) -> None:
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setTitle("Beslut om parkeringstillstånd")
    c.setAuthor(HANDLAGGARE)
    c.setSubject("Parkeringstillstånd för Elin Sandberg")
    c.setCreator(SKAPARE)
    y = A4[1] - 72
    c.setFont("Helvetica-Bold", 14)
    c.drawString(VANSTER, y, KOMMUN)
    c.setFont("Helvetica", 10)
    c.drawString(VANSTER, y - 15, "Samhällsbyggnadsförvaltningen")
    c.drawString(360, y, "Datum: 2026-11-30")
    c.drawString(360, y - 15, "Diarienummer: KS 2026/71")
    c.setFont("Helvetica-Bold", 13)
    c.drawString(VANSTER, y - 58, "Beslut om parkeringstillstånd för rörelsehindrade")
    y -= 90
    falt_y = 0.0
    for text, fet in [("Sökande: Elin Sandberg", False), ("Adress: Björkvägen 3, 998 36 Exempelby", False),
                      ("Telefon: 070-174 06 51, e-post: elin.sandberg@example.com", False), ("", False),
                      ("Beslut", True),
                      ("Parkeringstillstånd beviljas för förare till och med den 30 november 2028.", False),
                      ("Tillståndet gäller på kommunens anvisade platser. Den reserverade platsen vid", False),
                      (f"Björkvägen ligger på latitud {DECIMALTAL} (WGS 84).", False),
                      (f"Fastigheten Exempelby 5:3 bildades {ARTAL}, och huset byggdes 1979.", False),
                      ("Läkarintyget från Ingrid Sjögren finns som bilaga i filen.", False), ("", False),
                      ("Kontaktperson:", False), ("", False), (f"Handläggare: {HANDLAGGARE}", False)]:
        c.setFont("Helvetica-Bold" if fet else "Helvetica", 11)
        c.drawString(VANSTER, y, text)
        if text == "Kontaktperson:":
            falt_y = y
        y -= 17
    # Ett ifyllt formulärfält, som i fall 09.
    c.acroForm.textfield(name="Kontaktperson", tooltip="Kontaktperson", value="Per Engström", x=VANSTER + 95,
                         y=falt_y - 6, width=260, height=20, fontName="Helvetica", fontSize=11, borderWidth=1,
                         borderColor=pdf_fall._gra(0.65), fillColor=pdf_fall._gra(1), textColor=pdf_fall._gra(0),
                         forceBorder=True)
    c.setFont("Helvetica", 8)
    c.drawString(VANSTER, 40, FOT)
    c.showPage()
    c.save()
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(io.BytesIO(buf.getvalue())))
    writer.add_outline_item(title="Beslut – Elin Sandberg", page_number=0)
    intyg = ("Läkarintyg (påhittat exempel för test)\r\n"
             "Patient: Elin Sandberg, Björkvägen 3, 998 36 Exempelby\r\n"
             "Intygande läkare: Ingrid Sjögren, Exempelby vårdcentral\r\n"
             "Gångsträcka utan hjälpmedel: högst 100 meter.\r\n"
             f"Kvot enligt mätningen: {KVOT}\r\n").encode("utf-8")
    writer.add_attachment("Lakarintyg.txt", intyg)
    # En anteckning (/Text) i marginalen, som i fall 09.
    tid = dt.datetime(2026, 11, 30, 9, 40)
    ikon = (b"1 0.85 0.3 rg 0.4 0.3 0.1 RG 0.8 w 0.4 0.4 17.2 17.2 re B "
            b"0.4 0.3 0.1 RG 0.6 w 4 13 m 14 13 l S 4 9.5 m 14 9.5 l S 4 6 m 11 6 l S")
    x, y = 470, falt_y - 2
    writer.add_annotation(0, DictionaryObject({
        NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Text"),
        NameObject("/Rect"): pdf_fall.tal(x, y, x + 18, y + 18), NameObject("/Name"): NameObject("/Comment"),
        NameObject("/Open"): BooleanObject(False), NameObject("/F"): NumberObject(28),
        NameObject("/C"): pdf_fall.tal(1, 0.85, 0.3), NameObject("/T"): TextStringObject(HANDLAGGARE),
        NameObject("/Contents"): TextStringObject("Ring Per Engström om läkarintyget innan tillståndet skickas."),
        NameObject("/NM"): TextStringObject("anteckning-1"), NameObject("/M"): pdf_fall.pdfdatum(tid),
        NameObject("/CreationDate"): pdf_fall.pdfdatum(tid),
        NameObject("/AP"): pdf_fall.utseende(writer, 18, 18, ikon)}))
    pdf_fall.skriv(writer, fil)


# ---------------------------------------------------------------- 2. skannat brev med textlager

@pdf_fall.binart
def skannat_brev(fil: Path, arbete: Path) -> None:
    innehall = [Text([("Till Exempelby kommun", None)], 72, 82, 12, fet=True),
                Text([("Samhällsbyggnadsförvaltningen", None)], 72, 99, 10),
                Text([("Inkom: 2026-11-24", None)], 370, 82, 10),
                Text([("Diarienummer: KS 2026/72", None)], 370, 99, 10),
                Text([("Överklagande av beslut om bygglov", None)], 72, 150, 14, fet=True),
                Text([("Jag överklagar beslutet om bygglov för grannfastigheten Exempelby 5:4.", None)], 72, 190),
                Text([("Tillbyggnaden skymmer ljuset i vårt hus, som byggdes 1979.", None)], 72, 208),
                Text([("Med vänlig hälsning", None)], 72, 250),
                Text([("Tobias Bergkvist", None)], 72, 268),
                Text([("Granvägen 14, 998 37 Exempelby", None)], 72, 286),
                Text([("Telefon: 070-174 06 52", None)], 72, 304),
                Text([("E-post: tobias.bergkvist@example.net", None)], 72, 322)]
    sk = skanning.skanna(innehall, lutning=0.3, fro=72)
    pdf_fall.skannad_pdf(fil, sk, textlager=True, titel="Överklagande (skannat)", fot=FOT)


# ---------------------------------------------------------------- Word

def brevhuvud(dok, forvaltning: str, rubrik: str, diarienummer: str, datum: str) -> None:
    word_com.skriv_stycke(dok, KOMMUN, fet=True, storlek=14)
    word_com.skriv_stycke(dok, forvaltning)
    word_com.skriv_stycke(dok, rubrik, rubrik=True)
    word_com.skriv_stycke(dok, f"Diarienummer: {diarienummer}")
    word_com.skriv_stycke(dok, f"Datum: {datum}")


def egenskaper(dok, titel: str) -> None:
    """Titel, författare (handläggaren) och organisation (kommunen), inte Words standard (datorns)."""
    word_com.egenskaper(dok, titel, HANDLAGGARE)
    dok.BuiltInDocumentProperties("Company").Value = KOMMUN


# ---------------------------------------------------------------- 3. protokoll: Word → PDF

def protokoll_word(fil: Path, arbete: Path) -> None:
    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        brevhuvud(dok, "Socialnämndens arbetsutskott", "Protokoll från sammanträde", "KS 2026/73", "2026-11-26")
        for text, rubrik in [("Närvarande: Ulrika Viklund (ordförande), Johan Westerlund och Lena Åkesson", False),
                             ("§ 41 Budgetuppföljning", True),
                             ("Arbetsutskottet godkänner budgetuppföljningen för oktober 2026.", False),
                             ("§ 42 Lokaler", True),
                             ("Lokalerna på fastigheten Exempelby 5:3, byggda 1979, ska ses över under 2027.", False),
                             ("Justeras: Johan Westerlund", False), (f"Sekreterare: {HANDLAGGARE}", False)]:
            word_com.skriv_stycke(dok, text, rubrik=rubrik)
        word_com.sidfot(dok, FOT)
        egenskaper(dok, "Protokoll, socialnämndens arbetsutskott")
        word_com.spara_pdf(dok, fil, bokmarken=True)
        word_com.stang(dok)
    word_com.kor(i_word)


# ---------------------------------------------------------------- 4. tjänsteanteckning: Words dolda bärare

def tjansteanteckning(fil: Path, arbete: Path) -> None:
    samtal = "Samtal med Sofia Lindberg om stöd i hemmet."
    struken = "Hennes son Anders Nilsson deltog i samtalet."
    dold = "Kontaktperson: Ulrika Viklund, telefon 070-174 06 53."

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        sidhuvud = dok.Sections(1).Headers(1).Range
        sidhuvud.Text = f"{KOMMUN}, Socialförvaltningen\t\tÄrende: Sofia Lindberg"
        sidhuvud.Font.Size = 9
        word_com.sidfot(dok, FOT)
        brevhuvud(dok, "Socialförvaltningen, vuxenenheten", "Tjänsteanteckning", "KS 2026/74", "2026-11-27")
        for text in [f"{samtal} {struken}", dold,
                     f"Familjen har bott i huset sedan {ARTAL}. Huset ligger på latitud {DECIMALTAL}.",
                     "Vid samtalet framkom inget behov av insatser.", f"Handläggare: {HANDLAGGARE}"]:
            word_com.skriv_stycke(dok, text)
        dok.Paragraphs(word_fall.stycke_index(dok, dold)).Range.Font.Hidden = True
        mening = word_fall.hitta(dok, samtal)
        fotnot = dok.Footnotes.Add(Range=dok.Range(mening.End, mening.End))
        fotnot.Range.Text = "Samtalet hölls på Lärkgatan 9, 998 38 Exempelby."
        word_fall.egen_egenskap(dok, "Klient", "Sofia Lindberg")
        stycke = dok.Paragraphs(word_fall.stycke_index(dok, samtal)).Range
        kommentar = dok.Comments.Add(Range=stycke, Text="Fråga Lena Åkesson om uppföljningen.")
        kommentar.Author = HANDLAGGARE
        kommentar.Initial = word_fall.initialer(HANDLAGGARE)
        # Spåra ändringar: meningen om sonen stryks (med blanksteget före) och ligger kvar som w:delText.
        dok.TrackRevisions = True
        mening = word_fall.hitta(dok, struken)
        dok.Range(mening.Start - 1, mening.End).Delete()
        egenskaper(dok, "Tjänsteanteckning")
        word_com.spara_docx(dok, fil)
        word_com.stang(dok)
    word_com.kor(i_word)
    word_fall.stada(fil, HANDLAGGARE)


# ---------------------------------------------------------------- 5. skärmdump och foto med EXIF

def _skarmdump() -> Image.Image:
    """En skärmdump (600 × 290) ur ett påhittat ärendesystem, med 13 bildpunkter hög text."""
    bild = Image.new("RGB", (600, 290), (246, 247, 249))
    rita = ImageDraw.Draw(bild)
    ui, fet = ImageFont.truetype(skanning.typsnitt(), 13), ImageFont.truetype(skanning.typsnitt(True), 13)
    rita.rectangle((0, 0, 600, 26), fill=(38, 56, 84))
    rita.text((10, 6), f"Ärendesystem – {KOMMUN}", font=fet, fill="white")
    rita.text((16, 50), "Ärende KS 2026/75", font=ImageFont.truetype(skanning.typsnitt(True), 15), fill=(20, 20, 20))
    rita.rectangle((16, 88, 584, 274), fill="white", outline=(200, 205, 212))
    for i, (etikett, uppgift) in enumerate([("Ärendetyp:", "Överklagande av bygglov"), ("Inkom:", "2026-11-24"),
                                            ("Klagande:", "Tobias Bergkvist"),
                                            ("Fastighet:", "Exempelby 5:4, byggår 1979"),
                                            ("Status:", "Utredning pågår")]):
        y = 102 + i * 32
        rita.text((30, y), etikett, font=ui, fill=(90, 90, 90))
        rita.text((230, y), uppgift, font=ui, fill=(20, 20, 20))
    return bild


def _foto() -> tuple[Image.Image, Image.Exif]:
    """Ett foto (480 × 360) av ett hus, med EXIF: fotografen (Artist) och tiden."""
    slump = random.Random(75)
    bild = Image.new("RGB", (480, 360))
    rita = ImageDraw.Draw(bild)
    for y in range(360):
        t = y / 360
        rita.line((0, y, 480, y), fill=(int(150 + 60 * t), int(185 + 30 * t), 225) if y < 220 else (90, 125, 62))
    rita.rectangle((150, 130, 330, 250), fill=(176, 58, 46))                            # huset
    rita.polygon([(140, 132), (240, 70), (340, 132)], fill=(60, 60, 64))                # taket
    for x in (175, 275):
        rita.rectangle((x, 160, x + 30, 190), fill=(235, 238, 240))                    # fönster
    rita.rectangle((228, 196, 252, 250), fill=(90, 60, 40))                             # dörren
    for _ in range(40):                                                                 # gräs
        x, y = slump.randint(0, 470), slump.randint(255, 350)
        rita.line((x, y, x + slump.randint(-3, 3), y - slump.randint(4, 9)), fill=(70, 110, 50))
    exif = Image.Exif()
    exif[0x013B] = "Tobias Bergkvist"                                                   # Artist
    exif[0x0132] = "2026:11:20 14:05:00"                                                # DateTime
    return bild, exif


def skarmdump_och_foto(fil: Path, arbete: Path) -> None:
    png, jpg = arbete / "skarmdump.png", arbete / "foto.jpg"
    _skarmdump().save(png)
    foto, exif = _foto()
    foto.save(jpg, "JPEG", quality=88, exif=exif)

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        brevhuvud(dok, "Samhällsbyggnadsförvaltningen", "Tjänsteanteckning om överklagande", "KS 2026/75",
                  "2026-11-28")
        for text, bildfil in (("Överklagandet och ärendets uppgifter, ur ärendesystemet:", png),
                              ("Fotot som klaganden skickade in:", jpg)):
            word_com.skriv_stycke(dok, text)
            form = word_com.bild(dok, bildfil, word_com.skriv_stycke(dok, ""))
            form.LockAspectRatio = True
            form.ScaleWidth, form.ScaleHeight = 100, 100
        word_com.skriv_stycke(dok, "Överklagandet har kommit in i rätt tid och skickas till förvaltningsrätten.")
        word_com.skriv_stycke(dok, f"Handläggare: {HANDLAGGARE}")
        word_com.sidfot(dok, FOT)
        egenskaper(dok, "Tjänsteanteckning om överklagande")
        word_com.spara_docx(dok, fil)
        word_com.stang(dok)
    word_com.kor(i_word)
    word_fall.stada(fil, HANDLAGGARE)


FILER = {"beslut_parkeringstillstand.pdf": beslut_parkeringstillstand, "skannat_brev.pdf": skannat_brev,
         "protokoll_word.pdf": protokoll_word, "tjansteanteckning.docx": tjansteanteckning,
         "skarmdump_och_foto.docx": skarmdump_och_foto}


def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(description="Bygger de rena filerna för den negativa kontrollen.")
    tolk.add_argument("--ut", default=str(RENA), help="mappen för filerna (standard: kontroll/test/rena)")
    arg = tolk.parse_args(argv)
    ut = Path(arg.ut)
    with tempfile.TemporaryDirectory(prefix="maskeringstest-rena-") as tmp:
        arbete = Path(tmp) / "arbete"
        arbete.mkdir()
        for namn, bygg in FILER.items():
            start = time.monotonic()
            bygg(Path(tmp) / namn, arbete)
            print(f"{namn}  ({time.monotonic() - start:.1f} s)")
        ut.mkdir(parents=True, exist_ok=True)
        for namn in FILER:                  # först när alla fem har lyckats
            tillfallig = ut / f".{namn}.ny"
            try:
                shutil.copyfile(Path(tmp) / namn, tillfallig)
                os.replace(tillfallig, ut / namn)
            except BaseException:
                tillfallig.unlink(missing_ok=True)
                raise
    print(f"{len(FILER)} rena filer i {ut}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
