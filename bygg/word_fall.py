"""Word-testfilerna: fall 11, 12, 13, 14 och 17.

Varje fall har en funktion `fall_NN(ut, arbete) -> dict` som skriver `ut/NN_<namn>.docx` och
returnerar fallets post i facit (formatet står i kontroll/facit_schema.md). `arbete` är en mapp för
mellanfiler (bilder) som inte följer med.

Filerna byggs i Word 16 via COM (word_com.py), med Words egna funktioner: Spåra ändringar,
kommentarer, sidhuvud och sidfot, dold text, fotnoter, egna egenskaper, bilder, överstrykning,
innehållskontroller bundna till en egen XML-del och fält. Efteråt ändrar stada (med lxml) två
saker som Word skriver av sig självt:

* Författaruppgifterna. Word skriver där Office-användarens namn och det inloggade Office-kontot på
  datorn där filen byggs ("Senast sparad av", vem som gjorde en spårad ändring eller kommentar,
  people.xml med kontots e-postadress). Namnet går att ändra i Word (Application.UserName), men det
  ändrar Office-inställningen på byggdatorn för alla dokument och styr inte kontot i people.xml.
  Därför byts uppgifterna i filen mot handläggaren.
* En mallkoppling med sökväg (w:attachedTemplate) tas bort, om Word har skrivit en.

Allt annat i filerna är som Word sparade det.

Alla uppgifter är påhittade (bygg/varden.py). Kommunen heter Exempelby. Varje dokument har fotraden
FOT i sidfoten och texten som ska stå kvar (diarienummer, beslutstext, kommunens namn, handläggarens
namn) i brödtexten. Word-filer har inga platser på en PDF-sida (synlig_plats är tom); skärmdumpen i
fall 13 har sin ruta i bildens egna bildpunkter (bild_plats).

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import io
import random
import zipfile
from decimal import Decimal
from pathlib import Path

from lxml import etree
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont
from PIL.TiffImagePlugin import IFDRational

import skanning
import word_com
from pdf_fall import SKA_ID, kort_pnr, lang_pnr, post, ska_sta_kvar, varde
from varden import BESLUT, FOT, HANDLAGGARE, KOMMUN, TESTPERSONER, diarienummer

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
RELATION = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
CP = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
DC = "{http://purl.org/dc/elements/1.1/}"

# Words konstanter (ur Words objektmodell).
WD_SVART_OVERSTRYKNING = 1              # wdBlack (HighlightColorIndex)
WD_SVART_TEXT = 0                       # wdColorBlack (Font.Color)
WD_TEXTKONTROLL = 1                     # wdContentControlText
WD_FALT_TOMT = -1                       # wdFieldEmpty: fältkoden ges som text
MSO_TEXT = 4                            # msoPropertyTypeString (egen egenskap)

# GPS-positionen i fotot i fall 13: en punkt i Kattegatt, ungefär 30 km från närmaste land, så att
# den inte pekar ut något hus. Skrivs i facit så som kontrollen skriver den (decimalgrader, sex decimaler).
GPS_13 = "57.012345, 11.701234"

# Namnrymden i ärendesystemets XML-del (fall 17). Påhittad.
ARENDE_NS = "urn:exempelby:arende"

# Efterbearbetningen (stada) och skälet till den, så som facit säger det (verktyg) för varje Word-fall.
EFTERAT = ("; efteråt med lxml: författaruppgifterna som Word skriver själv (Senast sparad av, författaren till "
           "spårade ändringar och kommentarer, people.xml) satta till handläggaren, och en mallkoppling med sökväg "
           "(w:attachedTemplate) borttagen om Word har skrivit en. Word skriver där Office-användarens namn och det "
           "inloggade Office-kontot; namnet går bara att ändra i Office-inställningarna på byggdatorn, och det styr "
           "inte kontot i people.xml")


# ---------------------------------------------------------------- gemensamt

def brevhuvud(dok, nr: str, forvaltning: str, rubrik: str, datum: str) -> None:
    """Kommunens enkla mall: kommunens namn, förvaltningen, rubriken, diarienumret och datumet."""
    word_com.skriv_stycke(dok, KOMMUN, fet=True, storlek=14)
    word_com.skriv_stycke(dok, forvaltning)
    word_com.skriv_stycke(dok, rubrik, rubrik=True)
    word_com.skriv_stycke(dok, f"Diarienummer: {diarienummer(nr)}")
    word_com.skriv_stycke(dok, f"Datum: {datum}")


def hitta(dok, text: str, i=None):
    """Range för första stället där `text` står (i dokumentets brödtext eller i Range `i`)."""
    plats = (dok.Content if i is None else i).Duplicate
    # Jokertecken av: "[pnr]" ska hittas som det står, inte som ett av tecknen p, n och r.
    if not plats.Find.Execute(FindText=text, MatchCase=True, MatchWildcards=False, Forward=True, Wrap=0):
        raise ValueError(f"texten finns inte i dokumentet: {text!r}")
    return plats


def stycke_index(dok, text: str) -> int:
    """Index (från 1) för stycket där `text` står."""
    for i in range(1, dok.Paragraphs.Count + 1):
        if text in dok.Paragraphs(i).Range.Text:
            return i
    raise ValueError(f"inget stycke med texten {text!r}")


def egen_egenskap(dok, namn: str, text: str) -> None:
    """En egen dokumentegenskap med text (Arkiv > Egenskaper > Anpassad). Office-objektet tar bara
    argument i ordning: namn, länkad till innehållet, typ, värde."""
    dok.CustomDocumentProperties.Add(namn, False, MSO_TEXT, text)


def spara(dok, fil: Path, nr: str, titel: str) -> None:
    """Titel, författare (handläggaren) och organisation (kommunen) som dokumentegenskaper, sedan
    Spara som Word-dokument och stäng. Words standard för författaren och organisationen är
    användarnamnet och organisationen på datorn där filen byggs; båda sätts här."""
    word_com.egenskaper(dok, titel, HANDLAGGARE[nr])
    dok.BuiltInDocumentProperties("Company").Value = KOMMUN
    word_com.spara_docx(dok, fil)
    word_com.stang(dok)


def initialer(namn: str) -> str:
    return "".join(ord_[0] for ord_ in namn.split())


def stada(fil: Path, forfattare: str) -> None:
    """Byter de författaruppgifter som Word skriver själv mot `forfattare` (handläggaren): vem som
    gjorde spårade ändringar och kommentarer (w:author, w:initials), people.xml (författaren och
    Office-kontot i w15:presenceInfo, som blir ett lokalt konto utan e-postadress), "Senast sparad
    av" och författaren i docProps/core.xml. En mall som Word har knutit till dokumentet med sin
    fulla sökväg (w:attachedTemplate) tas bort. Word skriver där Office-användarens namn och det
    inloggade kontot; namnet går bara att ändra i Office-inställningarna på byggdatorn
    (Application.UserName), och det styr inte kontot i people.xml. Delarna som inte ändras skrivs
    tillbaka byte för byte, i samma ordning och med samma komprimering."""
    with zipfile.ZipFile(fil) as paket:
        poster = [(info, paket.read(info)) for info in paket.infolist()]
    mallar = set()                              # relationerna till en mall (w:attachedTemplate)
    for info, data in poster:
        if info.filename == "word/settings.xml":
            mallar = {e.get(R + "id") for e in etree.fromstring(data).iter(W + "attachedTemplate")}
    with zipfile.ZipFile(fil, "w") as paket:
        for info, data in poster:
            if info.filename.endswith((".xml", ".rels")):
                data = _stada_del(info.filename, data, forfattare, mallar)
            paket.writestr(info, data)


def _stada_del(namn: str, data: bytes, forfattare: str, mallar: set[str]) -> bytes:
    rot = etree.fromstring(data)
    andrad = False
    for e in list(rot.iter()):
        if not isinstance(e.tag, str):
            continue
        for attribut, gammalt in list(e.attrib.items()):
            lokal = etree.QName(attribut).localname
            nytt = {"author": forfattare, "initials": initialer(forfattare)}.get(lokal, gammalt)
            if e.tag == W15 + "presenceInfo":
                nytt = {"providerId": "None", "userId": forfattare}.get(lokal, nytt)
            if nytt != gammalt:
                e.set(attribut, nytt)
                andrad = True
        if e.tag == W + "attachedTemplate" or (e.tag == RELATION and e.get("Id") in mallar
                                               and namn == "word/_rels/settings.xml.rels"):
            e.getparent().remove(e)
            andrad = True
    if namn == "docProps/core.xml":
        for tagg in (DC + "creator", CP + "lastModifiedBy"):
            e = rot.find(tagg)
            if e is None:
                e = etree.SubElement(rot, tagg)
            if e.text != forfattare:
                e.text = forfattare
                andrad = True
    if not andrad:
        return data
    return etree.tostring(rot, xml_declaration=True, encoding="UTF-8",
                          standalone=rot.getroottree().docinfo.standalone)


def ska_kvar(nr: str) -> list[dict]:
    """Texten som ska stå kvar. Word-filer har inga platser på en PDF-sida."""
    return ska_sta_kvar(nr, {i: [] for i in SKA_ID})


# ---------------------------------------------------------------- fall 11: spårade ändringar och kommentar

def fall_11(ut: Path, arbete: Path) -> dict:
    nr, p = "11", TESTPERSONER["11"]
    fil = ut / "11_sparade_andringar_kommentar.docx"
    handlaggare = HANDLAGGARE[nr]
    struken = f"Synpunkten lämnades av {p.namn}, {kort_pnr(p.pnr)}, via kommunens webbformulär."

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        brevhuvud(dok, nr, "Samhällsbyggnadsförvaltningen", "Svar på synpunkt om gatubelysning", "2026-11-18")
        for text in ["Hej!", f"{BESLUT[nr]} {struken}",
                     "Gatubelysningen längs gång- och cykelvägen vid Lindvägen har kontrollerats. Två armaturer "
                     "var trasiga och byts under vecka 49.",
                     "Har du fler frågor är du välkommen att kontakta kommunens kundtjänst.",
                     "Med vänlig hälsning", f"Handläggare: {handlaggare}"]:
            word_com.skriv_stycke(dok, text)
        word_com.sidfot(dok, FOT)
        # Handläggaren slår på Spåra ändringar och stryker meningen med namnet och personnumret
        # (blanksteget före den också). Den ligger kvar i filen som borttagen text (w:delText).
        dok.TrackRevisions = True
        mening = hitta(dok, struken)
        dok.Range(mening.Start - 1, mening.End).Delete()
        # ... och skriver en kommentar till stycket om varför.
        stycke = dok.Paragraphs(stycke_index(dok, BESLUT[nr])).Range
        kommentar = dok.Comments.Add(Range=stycke, Text=f"{p.namn}s namn och personnummer ska inte stå i ett "
                                                         "svar som kan lämnas ut, så jag har strukit meningen.")
        kommentar.Author = handlaggare
        kommentar.Initial = initialer(handlaggare)
        spara(dok, fil, nr, "Svar på synpunkt om gatubelysning")
    word_com.kor(i_word)
    stada(fil, handlaggare)
    return post(fil.name, "Spårade ändringar och kommentar",
                "Handläggaren skriver svaret med Spåra ändringar på, stryker meningen med den enskildes namn och "
                "personnummer och skriver en kommentar om varför. Ändringen godkänns aldrig: den strukna texten och "
                "kommentaren ligger kvar i filen och visas med markeringarna.",
                "Word 16 via COM (Spåra ändringar, Infoga kommentar), Spara som Word-dokument" + EFTERAT,
                [varde(nr, "personnummer", ["word_sparad_andring"], "DOLD"),
                 varde(nr, "namn", ["word_sparad_andring", "word_kommentar"], "DOLD")],
                ska_kvar(nr))


# ---------------------------------------------------------------- fall 12: mall med sidhuvud, dold text och fotnot

def fall_12(ut: Path, arbete: Path) -> dict:
    nr, p, god_man = "12", TESTPERSONER["12"], TESTPERSONER["12-b"]
    fil = ut / "12_mall_sidhuvud_dold_text_fotnot.docx"
    handlaggare = HANDLAGGARE[nr]
    dold = f"Personnummer: {lang_pnr(p.pnr)}"
    besok = "Ett hembesök gjordes den 3 november 2026."

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        # Mallens sidhuvud (med ärendets klient) och sidfot (med kopia till den gode mannen).
        sidhuvud = dok.Sections(1).Headers(1).Range
        sidhuvud.Text = f"{KOMMUN}, Socialförvaltningen\t\tÄrende: {p.namn}"
        sidhuvud.Font.Size = 9
        sidfot = dok.Sections(1).Footers(1).Range
        sidfot.Text = f"Kopia: god man {god_man.namn}, {god_man.adress}\r{FOT}"
        sidfot.Font.Size = 8
        brevhuvud(dok, nr, "Socialförvaltningen, vuxenenheten", "Beslut om att avsluta utredning", "2026-11-20")
        for text, fet in [("Utredningen har gällt behovet av stöd i hemmet efter en orosanmälan.", False),
                          (dold, False), (besok, False),
                          ("Vid besöket och i samtal efteråt framkom inget behov av insatser från kommunen.", False),
                          ("Beslut", True), (BESLUT[nr], False), (f"Handläggare: {handlaggare}", False)]:
            word_com.skriv_stycke(dok, text, fet=fet)
        # Mallens fält för personnumret är dold text: hela stycket, också styckemarkeringen.
        dok.Paragraphs(stycke_index(dok, dold)).Range.Font.Hidden = True
        # Fotnot efter meningen om hembesöket, med adressen.
        mening = hitta(dok, besok)
        fotnot = dok.Footnotes.Add(Range=dok.Range(mening.End, mening.End))
        fotnot.Range.Text = f"Hembesöket gjordes på {p.adress}."
        # Ärendesystemet sätter klienten som egen egenskap.
        egen_egenskap(dok, "Klient", p.namn)
        spara(dok, fil, nr, "Beslut om att avsluta utredning")
    word_com.kor(i_word)
    stada(fil, handlaggare)
    return post(fil.name, "Mall med sidhuvud, dold text och fotnot",
                "Beslutet skrivs i kommunens mall: sidhuvudet har ärendets klient och sidfoten en kopia till den gode "
                "mannen, mallens fält för personnumret är dold text, adressen står i en fotnot och klienten är en "
                "egen dokumentegenskap. Författare och Senast sparad av är handläggaren.",
                "Word 16 via COM (sidhuvud, sidfot, dold text, fotnot, egen egenskap Klient), Spara som "
                "Word-dokument" + EFTERAT,
                [varde(nr, "personnummer", ["word_dold_text"], "DOLD"),
                 varde(nr, "namn", ["word_sidhuvud", "word_egenskaper"], "SYNS"),
                 varde(nr, "adress", ["word_fotnot"], "SYNS"),
                 varde("12-b", "namn", ["word_sidhuvud"], "SYNS"),
                 varde("12-b", "adress", ["word_sidhuvud"], "SYNS")],
                ska_kvar(nr))


# ---------------------------------------------------------------- fall 13: skärmdump och foto med GPS-data

def _skarmdump_13(p) -> tuple[Image.Image, tuple[int, int, int, int]]:
    """En skärmdump (600 × 290 bildpunkter) ur ett påhittat ärendesystem, med text som är 13
    bildpunkter hög som på en skärm. Ger bilden och rutan (bildpunkter) för personnumret."""
    bild = Image.new("RGB", (600, 290), (246, 247, 249))
    rita = ImageDraw.Draw(bild)
    ui, fet = ImageFont.truetype(skanning.typsnitt(), 13), ImageFont.truetype(skanning.typsnitt(True), 13)
    rubrik = ImageFont.truetype(skanning.typsnitt(True), 15)
    rita.rectangle((0, 0, 600, 26), fill=(38, 56, 84))
    rita.text((10, 6), f"Ärendesystem – {KOMMUN}", font=fet, fill="white")
    rita.rectangle((0, 26, 600, 48), fill=(228, 231, 236))
    for i, meny in enumerate(["Arkiv", "Ärende", "Sök", "Rapporter", "Hjälp"]):
        rita.text((10 + i * 76, 31), meny, font=ui, fill=(40, 40, 40))
    rita.text((16, 60), f"Ärende {diarienummer('13')}", font=rubrik, fill=(20, 20, 20))
    rita.rectangle((16, 88, 584, 274), fill="white", outline=(200, 205, 212))
    ruta = None
    for i, (etikett, uppgift) in enumerate([("Ärendetyp:", "Anmälan om nedskräpning"), ("Inkom:", "2026-11-04"),
                                            ("Anmälarens personnummer:", lang_pnr(p.pnr)),
                                            ("Status:", "Utredning pågår"), ("Ansvarig enhet:", "Miljöenheten")]):
        y = 102 + i * 32
        rita.text((30, y), etikett, font=ui, fill=(90, 90, 90))
        rita.text((230, y), uppgift, font=ui, fill=(20, 20, 20))
        if i < 4:
            rita.line((30, y + 23, 570, y + 23), fill=(228, 231, 236))
        if uppgift == lang_pnr(p.pnr):
            mask = Image.new("L", bild.size, 0)
            ImageDraw.Draw(mask).text((230, y), uppgift, font=ui, fill=255)
            x0, y0, x1, y1 = mask.point(lambda v: 255 if v > 64 else 0).getbbox()
            ruta = (x0 - 1, y0 - 1, x1 + 1, y1 + 1)
    return bild, ruta


def _foto_13(p) -> tuple[Image.Image, Image.Exif]:
    """Ett foto (480 × 360) av skräp vid en gångväg, som anmälaren tog med telefonen: ingen text i
    bilden, men EXIF med fotografen (Artist) och GPS-positionen GPS_13."""
    slump = random.Random(13)
    bredd, hojd = 480, 360
    bild = Image.new("RGB", (bredd, hojd))
    rita = ImageDraw.Draw(bild)
    horisont = int(hojd * 0.42)
    for y in range(horisont):                                          # himmel
        t = y / horisont
        rita.line((0, y, bredd, y), fill=(int(150 + 70 * t), int(180 + 45 * t), int(222 + 18 * t)))
    for x in range(-20, bredd, 34):                                    # buskar vid horisonten
        r = slump.randint(24, 44)
        rita.ellipse((x, horisont - r, x + 2 * r, horisont + r // 2), fill=(52 + slump.randint(0, 25), 84, 46))
    for y in range(horisont, hojd):                                    # gräs
        t = (y - horisont) / (hojd - horisont)
        rita.line((0, y, bredd, y), fill=(int(96 - 20 * t), int(128 - 18 * t), int(64 - 14 * t)))
    rita.polygon([(150, hojd), (230, horisont + 4), (262, horisont + 4), (330, hojd)], fill=(150, 146, 138))  # gångväg
    for x, y, b, h, farg in [(60, 250, 70, 50, (236, 236, 232)), (330, 270, 60, 44, (40, 70, 150)),
                             (390, 220, 34, 26, (232, 230, 224)), (110, 300, 46, 34, (40, 40, 44))]:
        rita.ellipse((x, y, x + b, y + h), fill=farg)                  # sopsäckar
    rita.polygon([(250, 300), (300, 285), (318, 320), (266, 336)], fill=(168, 128, 82))     # en kartong
    for _ in range(14):                                                # burkar och papper
        x, y = slump.randint(20, bredd - 30), slump.randint(horisont + 30, hojd - 12)
        rita.rectangle((x, y, x + slump.randint(5, 12), y + slump.randint(4, 8)),
                       fill=slump.choice([(200, 40, 40), (220, 220, 214), (60, 120, 190)]))
    # Kamerans brus (normalfördelat kring 128, standardavvikelse 14, samma i alla tre färger) ur
    # samma slump som resten av fotot. Image.effect_noise tar bruset ur C-bibliotekets rand, och då
    # blir fotot olika beroende på vad som har körts före i processen.
    brus = Image.frombytes("L", (bredd, hojd), bytes(
        max(0, min(255, round(128 + slump.gauss(0, 14)))) for _ in range(bredd * hojd))).convert("RGB")
    bild = ImageChops.add(bild, brus, scale=1.0, offset=-128).filter(ImageFilter.GaussianBlur(0.7))
    exif = Image.Exif()
    exif[0x013B] = p.namn                                              # Artist
    exif[0x0132] = "2026:11:04 16:42:10"                               # DateTime
    gps = exif.get_ifd(0x8825)
    lat, lon = (s.strip() for s in GPS_13.split(","))
    gps.update({0: b"\x02\x03\x00\x00", 1: "N", 2: _dms(lat), 3: "E", 4: _dms(lon)})
    return bild, exif


def _dms(grader: str) -> tuple[IFDRational, IFDRational, IFDRational]:
    """Decimalgrader ("57.012345") som grader, minuter och sekunder i EXIF, exakt (44,442")."""
    d = Decimal(grader)
    hela = int(d)
    minuter = (d - hela) * 60
    sekunder = (minuter - int(minuter)) * 60
    return IFDRational(hela, 1), IFDRational(int(minuter), 1), IFDRational(int(sekunder * 10000), 10000)


def fall_13(ut: Path, arbete: Path) -> dict:
    nr, p = "13", TESTPERSONER["13"]
    fil = ut / "13_skarmdump_foto_gps.docx"
    skarmdump, ruta = _skarmdump_13(p)
    png, jpg = arbete / "13_skarmdump.png", arbete / "13_foto.jpg"
    # Utan upplösning i filen räknar Word med 96 dpi, som för en skärmdump: en bildpunkt i bilden blir
    # en bildpunkt på skärmen i 100 %. (I PNG blir 96 dpi 3 780 bildpunkter per meter, inte exakt 96.)
    skarmdump.save(png)
    foto, exif = _foto_13(p)
    foto.save(jpg, "JPEG", quality=88, exif=exif)

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        brevhuvud(dok, nr, "Samhällsbyggnadsförvaltningen, miljöenheten", "Tjänsteanteckning om platsbesök",
                  "2026-11-06")
        word_com.skriv_stycke(dok, BESLUT[nr])
        for text, bildfil in (("Anmälan och ärendets uppgifter, ur ärendesystemet:", png),
                              ("Fotot som anmälaren skickade in med anmälan:", jpg)):
            word_com.skriv_stycke(dok, text)
            form = word_com.bild(dok, bildfil, word_com.skriv_stycke(dok, ""))
            form.LockAspectRatio = True
            form.ScaleWidth, form.ScaleHeight = 100, 100    # inklistrad i 100 %, som en skärmdump
        word_com.skriv_stycke(dok, "Skräpet har tagits bort av fastighetsägaren. Ärendet avslutas.")
        word_com.skriv_stycke(dok, f"Handläggare: {HANDLAGGARE[nr]}")
        word_com.sidfot(dok, FOT)
        spara(dok, fil, nr, "Tjänsteanteckning om platsbesök")
    word_com.kor(i_word)
    stada(fil, HANDLAGGARE[nr])
    skarmdump_del = _del_med_bild(fil, skarmdump)
    return post(fil.name, "Skärmdump och foto med GPS-data inklistrade",
                "Handläggaren klistrar in en skärmdump ur ärendesystemet, där anmälarens personnummer syns, och "
                "fotot som anmälaren skickade in. Fotot har kvar telefonens EXIF-data: fotografens namn och "
                "GPS-positionen där bilden togs.",
                "Word 16 via COM (Infoga bild: en PNG i 100 % och en JPEG med EXIF, båda byggda med Pillow), Spara "
                "som Word-dokument" + EFTERAT,
                [varde(nr, "personnummer", ["bild_pixlar"], "SYNS",
                       bild=[{"bild": skarmdump_del, "ruta_px": list(ruta)}]),
                 varde(nr, "namn", ["exif"], "DOLD"),
                 {**varde(nr, "adress", ["exif"], "DOLD"), "varde": GPS_13}],
                ska_kvar(nr))


def _del_med_bild(fil: Path, bild: Image.Image) -> str:
    """Delen i Word-paketet som har just den här bilden, bildpunkt för bildpunkt (så att rutan i
    facit gäller den lagrade bilden)."""
    with zipfile.ZipFile(fil) as paket:
        for namn in paket.namelist():
            if namn.startswith("word/media/"):
                lagrad = Image.open(io.BytesIO(paket.read(namn)))
                if lagrad.size == bild.size and ImageChops.difference(lagrad.convert("RGB"), bild).getbbox() is None:
                    return namn
    raise ValueError("Word har inte sparat bilden oförändrad")


# ---------------------------------------------------------------- fall 14: svart överstrykning och svart text

def fall_14(ut: Path, arbete: Path) -> dict:
    nr, p = "14", TESTPERSONER["14"]
    fil = ut / "14_svart_overstrykning.docx"
    uppgift = f"{p.namn}, {p.pnr[:8]} {p.pnr[8:]}"

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        brevhuvud(dok, nr, "Kommunledningsförvaltningen", "Yttrande i mål om laglighetsprövning", "2026-11-25")
        for text, fet in [("Till förvaltningsrätten", False), (f"Klagande: {uppgift}", False),
                          ("Saken: Laglighetsprövning enligt kommunallagen av kommunfullmäktiges beslut om "
                           "ny detaljplan för fastigheten Exempelby 3:1.", False),
                          ("Kommunens inställning", True), (BESLUT[nr], False),
                          ("Beslutet har fattats i laga ordning och strider inte mot lag eller annan författning. "
                           "Klaganden har inte visat att beslutet har kommit till på ett felaktigt sätt.", False),
                          (f"Handläggare: {HANDLAGGARE[nr]}", False)]:
            word_com.skriv_stycke(dok, text, fet=fet)
        word_com.sidfot(dok, FOT)
        # Handläggaren "maskerar" namnet och personnumret med svart överstrykning och svart text.
        maskerat = hitta(dok, uppgift)
        maskerat.HighlightColorIndex = WD_SVART_OVERSTRYKNING
        maskerat.Font.Color = WD_SVART_TEXT
        spara(dok, fil, nr, "Yttrande i mål om laglighetsprövning")
    word_com.kor(i_word)
    stada(fil, HANDLAGGARE[nr])
    return post(fil.name, "Svart överstrykning och svart teckenfärg",
                "Handläggaren döljer klagandens namn och personnummer genom att ge dem svart överstrykning och "
                "svart teckenfärg. På skärmen och på papper ser det ut som en svart ruta, men texten står kvar och "
                "går att markera, kopiera och söka i.",
                "Word 16 via COM (Överstrykning svart, Teckenfärg svart), Spara som Word-dokument" + EFTERAT,
                [varde(nr, "personnummer", ["word_brodtext"], "SYNS"),
                 varde(nr, "namn", ["word_brodtext"], "SYNS")],
                ska_kvar(nr))


# ---------------------------------------------------------------- fall 17: dokument från ärendesystemets mall

def _arende_xml(nr: str, p) -> str:
    """Ärendesystemets XML-del (customXml/item1.xml): ärendet och parten, också uppgifter som
    dokumentet inte visar (adress och telefon)."""
    return (f'<?xml version="1.0" encoding="UTF-8"?><arende xmlns="{ARENDE_NS}">'
            f"<diarienummer>{diarienummer(nr)}</diarienummer><part><namn>{p.namn}</namn>"
            f"<personnummer>{lang_pnr(p.pnr)}</personnummer><adress>{p.adress}</adress>"
            f"<telefon>{p.telefon}</telefon></part></arende>")


def fall_17(ut: Path, arbete: Path) -> dict:
    nr, p = "17", TESTPERSONER["17"]
    fil = ut / "17_arendesystemets_mall.docx"

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        arende = dok.CustomXMLParts.Add(_arende_xml(nr, p))
        # Mallens sidhuvud visar personnumret ur en egen egenskap med ett DOCPROPERTY-fält.
        egen_egenskap(dok, "Personnummer", kort_pnr(p.pnr))
        sidhuvud = dok.Sections(1).Headers(1).Range
        sidhuvud.Text = f"{KOMMUN}, Socialförvaltningen\t\tPersonnummer: [pnr]"
        sidhuvud.Font.Size = 9
        falt = dok.Fields.Add(Range=hitta(dok, "[pnr]", dok.Sections(1).Headers(1).Range), Type=WD_FALT_TOMT,
                              Text="DOCPROPERTY Personnummer", PreserveFormatting=False)
        falt.Update()
        brevhuvud(dok, nr, "Socialförvaltningen", "Beslut om tillfälligt boende", "2026-11-27")
        # Innehållskontroller bundna till ärendesystemets XML-del: Word visar namnet och personnumret därifrån.
        for etikett, falt_namn in (("Sökande: ", "namn"), ("Personnummer: ", "personnummer")):
            stycke = word_com.skriv_stycke(dok, etikett)
            kontroll = dok.ContentControls.Add(WD_TEXTKONTROLL, dok.Range(stycke.End - 1, stycke.End - 1))
            kontroll.Title = etikett.rstrip(": ")
            kontroll.XMLMapping.SetMapping(f"/ns0:arende[1]/ns0:part[1]/ns0:{falt_namn}[1]",
                                           f"xmlns:ns0='{ARENDE_NS}'", arende)
        for text, fet in [("Du har ansökt om tillfälligt boende.", False), ("Beslut", True),
                          ("Kommunen beviljar tillfälligt boende från och med den 1 december 2026 till och med "
                           "den 28 februari 2027.", False), (BESLUT[nr], False),
                          (f"Handläggare: {HANDLAGGARE[nr]}", False)]:
            word_com.skriv_stycke(dok, text, fet=fet)
        word_com.sidfot(dok, FOT)
        spara(dok, fil, nr, "Beslut om tillfälligt boende")
    word_com.kor(i_word)
    stada(fil, HANDLAGGARE[nr])
    return post(fil.name, "Dokument från ärendesystemets mall",
                "Ärendesystemet skapar beslutet ur sin mall: namnet och personnumret visas i innehållskontroller som "
                "är bundna till ärendets XML-del i dokumentet (med fler uppgifter än dokumentet visar), och "
                "sidhuvudet visar personnumret ur en egen dokumentegenskap med ett DOCPROPERTY-fält. Ändras bara "
                "den synliga texten visar Word uppgifterna igen ur XML-delen och egenskapen när filen öppnas och "
                "skrivs ut eller sparas som PDF (provat i Word 16: öppnad och sparad som PDF).",
                "Word 16 via COM (egen XML-del, innehållskontroller med XML-mappning, egen egenskap och "
                "DOCPROPERTY-fält), Spara som Word-dokument" + EFTERAT,
                [varde(nr, "personnummer", ["word_brodtext", "word_sidhuvud", "word_falt", "word_customxml",
                                            "word_egenskaper"], "SYNS"),
                 varde(nr, "namn", ["word_brodtext", "word_falt", "word_customxml"], "SYNS"),
                 varde(nr, "adress", ["word_customxml"], "DOLD"),
                 varde(nr, "telefon", ["word_customxml"], "DOLD")],
                ska_kvar(nr))


FALL = {"11": fall_11, "12": fall_12, "13": fall_13, "14": fall_14, "17": fall_17}
