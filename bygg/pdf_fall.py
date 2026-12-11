"""PDF-testfilerna: fall 01–10, 15, 16, 18 och 19.

Varje fall har en funktion `fall_NN(ut, arbete) -> dict` som skriver `ut/NN_<namn>.pdf` och
returnerar fallets post i facit (formatet står i kontroll/facit_schema.md). `arbete` är en mapp för
mellanfiler (bilder, HTML) som inte följer med.

Filerna byggs med riktiga program där det går: Word 16 via COM (fall 01, 08, 15) och Microsoft Edge
(fall 16). Acrobat och en skanner finns inte på byggdatorn; de fallen byggs med reportlab, pypdf och
pyHanko på samma sätt som programmen lägger upp filen, och facit säger det per fall (`verktyg`).

Alla uppgifter är påhittade (bygg/varden.py). Kommunen heter Exempelby. Varje sida har fotraden
FOT och texten som ska stå kvar (diarienummer, beslutstext, kommunens namn, handläggarens namn).
Rutorna i facit räknas fram ur den färdiga filen (platser.py) eller där bilden ritas (skanning.py).

MIT-licens, se LICENSE i paketet.
"""
from __future__ import annotations

import datetime as dt
import functools
import io
import shutil
import subprocess
import warnings
from pathlib import Path

import pypdf
from PIL import Image, ImageDraw, ImageFont
from pypdf.generic import (ArrayObject, BooleanObject, DecodedStreamObject, DictionaryObject, FloatObject,
                           NameObject, NumberObject, TextStringObject)
from reportlab import rl_config
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

import platser
import skanning
from skanning import Namnteckning, Text
from varden import BESLUT, FOT, HANDLAGGARE, KOMMUN, SKA_STA_KVAR, TESTPERSONER, diarienummer

BYGG = Path(__file__).resolve().parent
CA_MAPP = BYGG / "ca"           # engångsnycklarna för fall 06, nya vid varje bygge (gitignorerad)
A4 = skanning.A4
B, H = A4
VANSTER = 70.0                  # vänstermarginalen i punkter
SKAPARE = "Testfil för maskering (bygg/pdf_fall.py)"
KORT = {"personnummer": "pnr", "namn": "namn", "adress": "adress", "telefon": "telefon", "epost": "epost"}
SKA_ID = ["dnr", "beslut", "kommun", "handlaggare"]


def binart(fall):
    """Bygger fallet med reportlabs bilder och strömmar binärt, som i de flesta PDF-filer, i stället
    för reportlabs standard ASCII85. Inställningen (rl_config.useA85) gäller hela processen, så den
    sätts bara medan fallet byggs och återställs efteråt. Varje fall_NN har @binart där det
    definieras, så att ett direkt anrop ger samma fil som registret FALL."""
    @functools.wraps(fall)
    def bygg(ut: Path, arbete: Path) -> dict:
        gammal = rl_config.useA85
        rl_config.useA85 = 0
        try:
            return fall(ut, arbete)
        finally:
            rl_config.useA85 = gammal
    return bygg


# ---------------------------------------------------------------- facit

def kort_pnr(pnr: str) -> str:
    """195511082660 → 551108-2660"""
    return f"{pnr[2:8]}-{pnr[8:]}"


def lang_pnr(pnr: str) -> str:
    """195511082660 → 19551108-2660"""
    return f"{pnr[:8]}-{pnr[8:]}"


def varde(nyckel: str, typ: str, barare: list[str], vantat: str, synlig: list[dict] = (),
          bild: list[dict] = ()) -> dict:
    """Facit-posten för en uppgift ur TESTPERSONER[nyckel]."""
    p = TESTPERSONER[nyckel]
    grund = {"personnummer": p.pnr, "namn": p.namn, "adress": p.adress, "telefon": p.telefon, "epost": p.epost}
    return {"id": f"{nyckel}-{KORT[typ]}", "typ": typ, "varde": grund[typ], "barare": list(barare),
            "vantat_utfall_original": vantat, "synlig_plats": list(synlig), "bild_plats": list(bild)}


def ska_sta_kvar(nr: str, platser_per_id: dict[str, list[dict]]) -> list[dict]:
    """Texten som ska stå kvar, i facits ordning: diarienummer, beslut, kommunen, handläggaren."""
    return [{"id": f"{nr}-{i}", "varde": text, "synlig_plats": platser_per_id[i]}
            for i, text in zip(SKA_ID, SKA_STA_KVAR[nr])]


def ska_ur_pdf(nr: str, pdf: Path) -> list[dict]:
    """Texten som ska stå kvar, med platserna där pdfium hittar den i sidornas text."""
    return ska_sta_kvar(nr, {i: platser.platser_ur_pdf(pdf, t) for i, t in zip(SKA_ID, SKA_STA_KVAR[nr])})


def text_platser(pdf: Path, *texter: str) -> list[dict]:
    """Alla platser för texterna (så som de står i filen), utan dem som ligger inuti en annan."""
    return platser.unika([p for t in texter for p in platser.platser_ur_pdf(pdf, t)])


def namn_platser(pdf: Path, nyckel: str, skrivet: str | None = None) -> list[dict]:
    """Platserna för ett namn: så som det står (standard "Förnamn Efternamn") och efternamnet
    ensamt, också inuti en e-postadress (kontrollen räknar efternamnet som hela uppgiften)."""
    p = TESTPERSONER[nyckel]
    return text_platser(pdf, skrivet or p.namn, p.efternamn)


def post(fil: str, titel: str, arbetsflode: str, verktyg: str, varden: list[dict], ska: list[dict]) -> dict:
    """Fallets post i facit (fälten i den ordning som facit_schema.md visar)."""
    return {"titel": titel, "fil": fil, "arbetsflode": arbetsflode, "verktyg": verktyg, "varden": varden,
            "ska_sta_kvar": ska}


# ---------------------------------------------------------------- sidor med reportlab

class Sida:
    """En sida i kommunens enkla mall: brevhuvud med kommunens namn, förvaltning, datum och
    diarienummer, en rubrik och textrader. Fotraden ritas med `klar`."""

    def __init__(self, c: canvas.Canvas, nr: str, forvaltning: str, rubrik: str, datum: str):
        self.c, self.y = c, H - 72
        c.setFont("Helvetica-Bold", 14)
        c.drawString(VANSTER, self.y, KOMMUN)
        c.setFont("Helvetica", 10)
        c.drawString(VANSTER, self.y - 15, forvaltning)
        c.drawString(360, self.y, f"Datum: {datum}")
        c.drawString(360, self.y - 15, f"Diarienummer: {diarienummer(nr)}")
        c.setFont("Helvetica-Bold", 13)
        c.drawString(VANSTER, self.y - 58, rubrik)
        self.y -= 90

    def rad(self, text: str, storlek: float = 11, fet: bool = False, x: float = VANSTER) -> float:
        """En rad text; ger baslinjens y."""
        self.c.setFont("Helvetica-Bold" if fet else "Helvetica", storlek)
        self.c.drawString(x, self.y, text)
        y, self.y = self.y, self.y - (storlek + 6)
        return y

    def luft(self, punkter: float = 8) -> None:
        self.y -= punkter

    def klar(self) -> None:
        self.c.setFont("Helvetica", 8)
        self.c.drawString(VANSTER, 40, FOT)


def ny_canvas(buf: io.BytesIO, titel: str, forfattare: str, storlek=A4) -> canvas.Canvas:
    c = canvas.Canvas(buf, pagesize=storlek)
    c.setTitle(titel)
    c.setAuthor(forfattare)
    c.setCreator(SKAPARE)
    c.setSubject("")
    return c


def skriv(writer: pypdf.PdfWriter, fil: Path) -> None:
    with open(fil, "wb") as f:
        writer.write(f)


def strom(data: bytes, **nycklar) -> DecodedStreamObject:
    s = DecodedStreamObject()
    s.set_data(data)
    for nyckel, v in nycklar.items():
        s[NameObject(nyckel)] = v
    return s


def tal(*v: float) -> ArrayObject:
    return ArrayObject([FloatObject(round(x, 3)) for x in v])


def pdfdatum(tid: dt.datetime) -> TextStringObject:
    return TextStringObject(tid.strftime("D:%Y%m%d%H%M%S+01'00'"))


def utseende(writer: pypdf.PdfWriter, bredd: float, hojd: float, innehall: bytes) -> DictionaryObject:
    """Ett anteckningsutseende (/AP /N) som en formulärström över anteckningens ruta."""
    ap = strom(innehall, **{"/Type": NameObject("/XObject"), "/Subtype": NameObject("/Form"),
                            "/BBox": tal(0, 0, bredd, hojd)})
    return DictionaryObject({NameObject("/N"): writer._add_object(ap)})


def omsluter(platser_: list[dict], marginal: float) -> list[float]:
    """Rutan runt platserna (samma sida), med marginal."""
    r = [p["ruta"] for p in platser_]
    return [min(x[0] for x in r) - marginal, min(x[1] for x in r) - marginal,
            max(x[2] for x in r) + marginal, max(x[3] for x in r) + marginal]


# ---------------------------------------------------------------- skannade sidor

def brevhuvud(nr: str, forvaltning: str, rubrik: str, datum: str) -> list[Text]:
    """Kommunens brevhuvud på ett skannat papper (punkter från övre vänstra hörnet)."""
    return [Text([(KOMMUN, "kommun")], 72, 82, 15, fet=True),
            Text([(forvaltning, None)], 72, 99, 10),
            Text([(f"Inkom: {datum}", None)], 370, 82, 10),
            Text([("Diarienummer: ", None), (diarienummer(nr), "dnr")], 370, 99, 10),
            Text([(rubrik, None)], 72, 150, 14, fet=True)]


def skannad_pdf(fil: Path, sk: skanning.Skanning, textlager: bool, titel: str, fot: str = FOT) -> str:
    """Skanningen som en PDF-sida: bilden över hela sidan (JPEG, som en skanner sparar den), ett
    osynligt textlager (textläge 3, ett ord i taget på ordets plats, som skannerns textigenkänning)
    om `textlager`, och fotraden `fot` som en stämpel med sökbar text. En liggande skanning får
    /Rotate 90. Ger bildens namn i sidans /Resources ("Im0")."""
    sidstorlek = (H, B) if sk.liggande else (B, H)
    buf = io.BytesIO()
    c = ny_canvas(buf, titel, KOMMUN, sidstorlek)       # /Rotate sätts efteråt (reportlab byter då MediaBox)
    c.drawImage(ImageReader(io.BytesIO(sk.jpeg())), 0, 0, width=sidstorlek[0], height=sidstorlek[1])
    sx, sy = sidstorlek[0] / sk.bild.width, sidstorlek[1] / sk.bild.height
    c.saveState()                       # textläget 3 (osynligt) hör till grafikläget: bara för textlagret
    for o in sk.ord if textlager else []:
        (x0, y0), (x1, y1) = o.start, o.slut
        p0, p1 = (x0 * sx, sidstorlek[1] - y0 * sy), (x1 * sx, sidstorlek[1] - y1 * sy)
        langd = ((p1[0] - p0[0]) ** 2 + (p1[1] - p0[1]) ** 2) ** 0.5
        cos, sin = (p1[0] - p0[0]) / langd, (p1[1] - p0[1]) / langd
        storlek = o.storlek_px * sx
        t = c.beginText()
        t.setTextRenderMode(3)
        t.setFont("Helvetica", storlek)
        t.setHorizScale(100 * langd / stringWidth(o.text, "Helvetica", storlek))
        t.setTextTransform(cos, sin, -sin, cos, p0[0], p0[1])
        t.textOut(o.text + " ")
        c.drawText(t)
    c.restoreState()
    c.setFont("Helvetica", 8)
    if sk.liggande:                     # sidan visas vriden ett kvarts varv medurs: texten går uppåt
        c.saveState()
        c.translate(sidstorlek[0] - 40, VANSTER)
        c.rotate(90)
        c.drawString(0, 0, fot)
        c.restoreState()
    else:
        c.drawString(VANSTER, 40, fot)
    c.showPage()
    c.save()
    fil.write_bytes(byt_bildnamn(buf.getvalue(), rotera=90 if sk.liggande else 0))
    return "Im0"


def byt_bildnamn(data: bytes, nytt: str = "Im0", rotera: int = 0) -> bytes:
    """reportlab döper bilden efter dess kontrollsumma (FormXob.<md5>); en skanner kallar den Im0.
    `rotera` sätter sidans /Rotate (MediaBox lämnas som den är)."""
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(io.BytesIO(data)))
    sida = writer.pages[0]
    if rotera:
        sida[NameObject("/Rotate")] = NumberObject(rotera)
    xobjekt = sida["/Resources"]["/XObject"]
    (gammalt, ref), = list(xobjekt.items())
    xobjekt[NameObject("/" + nytt)] = ref
    del xobjekt[gammalt]
    innehall = sida.get_contents()
    ny = innehall.get_data().replace(gammalt.encode("latin-1") + b" Do", f"/{nytt} Do".encode())
    assert ny.count(f"/{nytt} Do".encode()) == 1
    sida.replace_contents(strom(ny))
    sida.compress_content_streams()
    ut = io.BytesIO()
    writer.write(ut)
    return ut.getvalue()


def bildplatser(sk: skanning.Skanning, nyckel: str, bild: str = "0:Im0") -> tuple[list[dict], list[dict]]:
    """(synlig_plats, bild_plats) för en nyckel i skanningen: rutan på sidan, i sidans orotarade
    koordinater, och i bildens bildpunkter."""
    sid_b, sid_h = (H, B) if sk.liggande else (B, H)
    sx, sy = sid_b / sk.bild.width, sid_h / sk.bild.height
    synlig, bilder = [], []
    for x0, y0, x1, y1 in sk.rutor[nyckel]:
        synlig.append({"sida": 0, "ruta": platser.runda_ut([x0 * sx, sid_h - y1 * sy, x1 * sx, sid_h - y0 * sy], 0)})
        bilder.append({"bild": bild, "ruta_px": [x0, y0, x1, y1]})
    return synlig, bilder


def ska_ur_skanning(nr: str, sk: skanning.Skanning) -> list[dict]:
    return ska_sta_kvar(nr, {i: bildplatser(sk, i)[0] for i in SKA_ID})


def skannat_varde(sk: skanning.Skanning, nyckel: str, typ: str, textlager: bool) -> dict:
    synlig, bild = bildplatser(sk, f"{nyckel}-{KORT[typ]}")
    barare = ["bild_pixlar", "textlager"] if textlager else ["bild_pixlar"]
    return varde(nyckel, typ, barare, "SYNS", synlig, bild)


# ---------------------------------------------------------------- fall 01: svart ruta i Word

@binart
def fall_01(ut: Path, arbete: Path) -> dict:
    import word_com
    nr, p = "01", TESTPERSONER["01"]
    fil = ut / "01_svart_ruta_word.pdf"
    sokande = f"{p.namn}, {kort_pnr(p.pnr)}"

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        stycken = [(KOMMUN, True, 14), ("Socialförvaltningen", False, None),
                   ("Beslut om bostadsanpassningsbidrag", True, 13), (f"Diarienummer: {diarienummer(nr)}", False, None),
                   ("Datum: 2026-11-16", False, None), (f"Sökande: {sokande}", False, None),
                   ("Beslut", True, None), (BESLUT[nr], False, None),
                   ("Ansökan gäller borttagning av badkar och installation av duschplats med golvbrunn. "
                    "Åtgärderna bedöms nödvändiga för att bostaden ska kunna användas på ett ändamålsenligt sätt.",
                    False, None),
                   ("Bidraget betalas ut när åtgärderna är utförda och kostnaderna har redovisats.", False, None),
                   (f"Handläggare: {HANDLAGGARE[nr]}", False, None),
                   (f"{KOMMUN}, Socialförvaltningen, 998 30 Exempelby", False, 9)]
        for text, fet, storlek in stycken:
            word_com.skriv_stycke(dok, text, fet=fet, storlek=storlek)
        word_com.sidfot(dok, FOT)
        word_com.egenskaper(dok, "Beslut om bostadsanpassningsbidrag", HANDLAGGARE[nr])
        # Rektangeln över namnet och personnumret (inte över "Sökande:"), som handläggaren ritar den.
        rad = dok.Paragraphs(6).Range
        start = rad.Start + len("Sökande: ")
        (x0, y0), (x1, _) = word_com.position(dok, start), word_com.position(dok, rad.End - 1)
        word_com.svart_rektangel(dok, x0 - 2, y0 - 1.5, x1 - x0 + 6, 17, rad)
        word_com.spara_pdf(dok, fil)
        word_com.stang(dok)
    word_com.kor(i_word)
    barare = ["textlager", "under_ruta"]
    return post(fil.name, "Svart ruta ritad i Word, sparad som PDF",
                "Handläggaren ritar en svart rektangel över namnet och personnumret i Word och sparar som PDF. "
                "Texten ligger kvar under rutan och går att markera, kopiera och söka i.",
                "Word 16 via COM: en svart rektangel (form) framför texten, Spara som PDF",
                [varde("01", "personnummer", barare, "DOLD", text_platser(fil, kort_pnr(p.pnr))),
                 varde("01", "namn", barare, "DOLD", namn_platser(fil, "01"))],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 02: rektangelkommentar

@binart
def fall_02(ut: Path, arbete: Path) -> dict:
    nr, p = "02", TESTPERSONER["02"]
    fil = ut / "02_rektangelkommentar.pdf"
    buf = io.BytesIO()
    c = ny_canvas(buf, "Beslut om färdtjänst", HANDLAGGARE[nr])
    s = Sida(c, nr, "Socialförvaltningen", "Beslut om färdtjänst", "2026-11-17")
    s.rad(f"Sökande: {p.namn}, {lang_pnr(p.pnr)}")
    s.rad(f"Adress: {p.adress}")
    s.luft()
    s.rad("Beslut", fet=True)
    s.rad(BESLUT[nr])
    s.luft()
    s.rad("Färdtjänsten gäller resor med taxi inom kommunen. Ledsagare får följa med utan kostnad.", 10)
    s.rad("Beslutet kan överklagas. Information om hur man överklagar finns på nästa sida i akten.", 10)
    s.luft()
    s.rad(f"Handläggare: {HANDLAGGARE[nr]}")
    s.klar()
    c.showPage()
    c.save()
    fil.write_bytes(buf.getvalue())
    pnr_p, namn_p = text_platser(fil, lang_pnr(p.pnr)), namn_platser(fil, "02")
    adress_p = text_platser(fil, p.adress)
    # Rektangelkommentarer (/Square) med svart fyllning, som Acrobats eller Edges ritverktyg lämnar dem.
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(fil))
    tid = dt.datetime(2026, 11, 17, 14, 5)
    for i, ytan in enumerate([pnr_p + namn_p, adress_p]):
        x0, y0, x1, y1 = omsluter(ytan, 2.0)
        w, h = x1 - x0, y1 - y0
        anteckning = DictionaryObject({
            NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Square"),
            NameObject("/Rect"): tal(x0, y0, x1, y1), NameObject("/C"): tal(0, 0, 0), NameObject("/IC"): tal(0, 0, 0),
            NameObject("/BS"): DictionaryObject({NameObject("/W"): NumberObject(1)}),
            NameObject("/F"): NumberObject(4), NameObject("/Contents"): TextStringObject("Maskerat"),
            NameObject("/T"): TextStringObject(HANDLAGGARE[nr]), NameObject("/Subj"): TextStringObject("Rektangel"),
            NameObject("/NM"): TextStringObject(f"rektangel-{i + 1}"), NameObject("/M"): pdfdatum(tid),
            NameObject("/CreationDate"): pdfdatum(tid),
            NameObject("/AP"): utseende(writer, w, h, f"0 g 0 G 0 0 {w:.3f} {h:.3f} re B".encode())})
        writer.add_annotation(0, anteckning)
    skriv(writer, fil)
    barare = ["textlager", "under_ruta"]
    return post(fil.name, "Rektangelkommentar i Acrobat eller Edge",
                "Handläggaren ritar svarta rektanglar med kommentarsverktyget i Acrobat eller Edge och sparar. "
                "Rektanglarna är kommentarer ovanpå sidan; texten under dem finns kvar.",
                "Skript: reportlab och pypdf, efterliknar rektangelkommentarer (/Square med svart utseende) "
                "från Acrobat eller Edge",
                [varde("02", "personnummer", barare, "DOLD", pnr_p), varde("02", "namn", barare, "DOLD", namn_p),
                 varde("02", "adress", barare, "DOLD", adress_p)],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 03 och 04: skanningar

@binart
def fall_03(ut: Path, arbete: Path) -> dict:
    nr, p = "03", TESTPERSONER["03"]
    fil = ut / "03_skanning_med_textlager.pdf"
    innehall = brevhuvud(nr, "Samhällsbyggnadsförvaltningen", "ANSÖKAN OM BYGGLOV", "2026-11-04") + [
        Text([("Sökande", None)], 72, 190, 11, fet=True),
        Text([("Namn: ", None), (p.namn, "03-namn")], 72, 212),
        Text([("Personnummer: ", None), (kort_pnr(p.pnr), "03-pnr")], 72, 230),
        Text([("Adress: ", None), (p.adress, "03-adress")], 72, 248),
        Text([("Telefon: ", None), (p.telefon, "03-telefon")], 72, 266),
        Text([("Åtgärd", None)], 72, 300, 11, fet=True),
        Text([("Tillbyggnad av enbostadshus med ett sovrum, cirka 18 kvadratmeter.", None)], 72, 318),
        Text([("Fastighet: Exempelby 2:14", None)], 72, 336),
        Text([("Kommunens anteckning", None)], 72, 390, 11, fet=True),
        Text([(BESLUT[nr], "beslut")], 72, 408),
        Text([("Handläggare: ", None), (HANDLAGGARE[nr], "handlaggare")], 72, 426)]
    sk = skanning.skanna(innehall, lutning=0.4, fro=3)
    skannad_pdf(fil, sk, textlager=True, titel="Ansökan om bygglov (skannad)")
    return post(fil.name, "Skanning med textigenkänning",
                "En ansökan på papper skannas, och skannern (eller Acrobat) lägger ett osynligt textlager över "
                "bilden så att den går att söka i. Uppgifterna finns både i bilden och i textlagret.",
                "Skript: reportlab och Pillow, efterliknar en skanner (300 dpi gråskala, JPEG, lätt snett och brus) "
                "med osynligt textlager (textläge 3) i linje med bilden",
                [skannat_varde(sk, "03", t, True) for t in ("personnummer", "namn", "adress", "telefon")],
                ska_ur_skanning(nr, sk))


@binart
def fall_04(ut: Path, arbete: Path) -> dict:
    nr, p = "04", TESTPERSONER["04"]
    fil = ut / "04_skanning_utan_textlager.pdf"
    innehall = brevhuvud(nr, "Synpunkter och klagomål", "LÄMNA EN SYNPUNKT", "2026-11-05") + [
        Text([("Uppgiftslämnare", None)], 72, 190, 11, fet=True),
        Text([("Namn: ", None), (p.namn, "04-namn")], 72, 212),
        Text([("Personnummer: ", None), (f"{p.pnr[:8]} {p.pnr[8:]}", "04-pnr")], 72, 230),
        Text([("Telefon: ", None), (p.telefon, "04-telefon")], 72, 248),
        Text([("Synpunkt", None)], 72, 290, 11, fet=True),
        Text([("Gatubelysningen längs gång- och cykelvägen vid skolan har varit trasig sedan", None)], 72, 308),
        Text([("oktober. Det är mycket mörkt på morgnarna när barnen går till skolan.", None)], 72, 326),
        Text([("Kommunens anteckning", None)], 72, 380, 11, fet=True),
        Text([(BESLUT[nr], "beslut")], 72, 398),
        Text([("Handläggare: ", None), (HANDLAGGARE[nr], "handlaggare")], 72, 416)]
    sk = skanning.skanna(innehall, lutning=-0.3, fro=4)
    skannad_pdf(fil, sk, textlager=False, titel="Synpunkt (skannad)")
    return post(fil.name, "Skanning utan textlager",
                "En synpunkt på papper skannas utan textigenkänning. Uppgifterna finns bara i bilden; "
                "en sökning i filen hittar dem inte.",
                "Skript: reportlab och Pillow, efterliknar en skanner (300 dpi gråskala, JPEG, lätt snett och brus) "
                "utan textlager; fotraden är en sökbar stämpel",
                [skannat_varde(sk, "04", t, False) for t in ("personnummer", "namn", "telefon")],
                ska_ur_skanning(nr, sk))


# ---------------------------------------------------------------- fall 05: signeringslogg som bilaga

@binart
def fall_05(ut: Path, arbete: Path) -> dict:
    nr, p = "05", TESTPERSONER["05"]
    fil = ut / "05_signeringslogg_bilaga.pdf"
    buf = io.BytesIO()
    c = ny_canvas(buf, "Uppdragsavtal för kontaktperson", HANDLAGGARE[nr])
    s = Sida(c, nr, "Socialförvaltningen", "Uppdragsavtal för kontaktperson", "2026-11-20")
    s.rad(f"Avtalet gäller uppdrag som kontaktperson enligt LSS mellan {KOMMUN} och uppdragstagaren.", 10)
    s.rad("Arvode och omkostnadsersättning betalas ut enligt kommunens riktlinjer.", 10)
    s.luft()
    s.rad("Avtalstid", fet=True)
    s.rad(BESLUT[nr])
    s.luft()
    s.rad("Avtalet är undertecknat elektroniskt av båda parter. Signeringsloggen finns som bilaga i filen.", 10)
    s.luft()
    s.rad(f"Handläggare: {HANDLAGGARE[nr]}")
    s.klar()
    c.showPage()
    c.save()
    logg = ("Signeringslogg (påhittat exempel för test)\r\n"
            f"Dokument: Uppdragsavtal för kontaktperson, {diarienummer(nr)}\r\n"
            "Undertecknat med e-legitimation:\r\n"
            f"{p.namn}, {p.pnr}, {p.epost}, 2026-11-20 14:02\r\n"
            f"{HANDLAGGARE[nr]}, {KOMMUN}, 2026-11-20 15:10\r\n").encode("utf-8")
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(io.BytesIO(buf.getvalue())))
    writer.add_attachment("Signeringslogg.txt", logg)
    writer.root_object[NameObject("/PageMode")] = NameObject("/UseAttachments")
    skriv(writer, fil)
    return post(fil.name, "Signeringslogg bifogad",
                "Ett avtal skrivs under med e-legitimation. Signeringstjänsten lägger loggen med namn, "
                "personnummer och e-post som bilaga i PDF-filen; sidan själv nämner dem inte.",
                "Skript: reportlab och pypdf, efterliknar en e-signeringstjänst som bifogar loggen (/EmbeddedFiles)",
                [varde("05", t, ["bilaga"], "DOLD") for t in ("personnummer", "namn", "epost")],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 06: e-signerat protokoll

def _certifikat(roller: dict[str, str]) -> dict[str, tuple[Path, Path, Path]]:
    """Engångs-CA och ett personcertifikat per roll, med personnumret i subject serialNumber som i
    svenska e-legitimationer. Nycklarna skrivs i bygg/ca/, som töms vid varje bygge."""
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID
    shutil.rmtree(CA_MAPP, ignore_errors=True)
    CA_MAPP.mkdir(parents=True)
    nu = dt.datetime.now(dt.timezone.utc)

    def pem(nyckel) -> bytes:
        return nyckel.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                    serialization.NoEncryption())
    ca_nyckel = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    ca_namn = x509.Name([x509.NameAttribute(NameOID.COUNTRY_NAME, "SE"),
                         x509.NameAttribute(NameOID.ORGANIZATION_NAME, "Påhittad e-legitimation (test)"),
                         x509.NameAttribute(NameOID.COMMON_NAME, "Test-CA för maskeringstest, inte betrodd")])
    ca = (x509.CertificateBuilder().subject_name(ca_namn).issuer_name(ca_namn).public_key(ca_nyckel.public_key())
          .serial_number(x509.random_serial_number()).not_valid_before(nu - dt.timedelta(days=1))
          .not_valid_after(nu + dt.timedelta(days=3650))
          .add_extension(x509.BasicConstraints(ca=True, path_length=0), critical=True)
          .add_extension(x509.KeyUsage(False, False, False, False, False, True, True, False, False), critical=True)
          .sign(ca_nyckel, hashes.SHA256()))
    ca_fil = CA_MAPP / "test_ca.pem"
    ca_fil.write_bytes(ca.public_bytes(serialization.Encoding.PEM))
    ut = {}
    for roll, nyckel_i_varden in roller.items():
        p = TESTPERSONER[nyckel_i_varden]
        nyckel = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        subject = x509.Name([x509.NameAttribute(NameOID.COUNTRY_NAME, "SE"),
                             x509.NameAttribute(NameOID.GIVEN_NAME, p.fornamn),
                             x509.NameAttribute(NameOID.SURNAME, p.efternamn),
                             x509.NameAttribute(NameOID.SERIAL_NUMBER, p.pnr),
                             x509.NameAttribute(NameOID.COMMON_NAME, p.namn)])
        cert = (x509.CertificateBuilder().subject_name(subject).issuer_name(ca_namn).public_key(nyckel.public_key())
                .serial_number(x509.random_serial_number()).not_valid_before(nu - dt.timedelta(days=1))
                .not_valid_after(nu + dt.timedelta(days=730))
                .add_extension(x509.BasicConstraints(ca=False, path_length=None), critical=True)
                .add_extension(x509.KeyUsage(True, True, False, False, False, False, False, False, False), critical=True)
                .sign(ca_nyckel, hashes.SHA256()))
        nyckelfil, certfil = CA_MAPP / f"{roll}_nyckel.pem", CA_MAPP / f"{roll}_cert.pem"
        nyckelfil.write_bytes(pem(nyckel))
        certfil.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
        ut[roll] = (nyckelfil, certfil, ca_fil)
    return ut


@binart
def fall_06(ut: Path, arbete: Path) -> dict:
    nr = "06"
    fil = ut / "06_e_signerat_protokoll.pdf"
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")             # pyHanko varnar för DSA när modulen läses in
        from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
        from pyhanko.sign import signers
    buf = io.BytesIO()
    c = ny_canvas(buf, "Justerat protokoll, kommunstyrelsen 2026-11-25", HANDLAGGARE[nr])
    s = Sida(c, nr, "Kommunstyrelsen", "Protokoll, kommunstyrelsen 2026-11-25", "2026-11-25")
    s.rad("§ 112 Årsredovisning 2025", fet=True)
    s.rad("Ärendet har beretts av ekonomiavdelningen.", 10)
    s.luft()
    s.rad("Beslut", fet=True)
    s.rad(BESLUT[nr])
    s.luft()
    s.rad("Protokollet är justerat elektroniskt av ordföranden och justeraren.", 10)
    s.rad("Signaturerna finns i filen och syns i läsarens signaturpanel.", 10)
    s.luft()
    s.rad(f"Sekreterare: {HANDLAGGARE[nr]}")
    s.klar()
    c.showPage()
    c.save()
    data = buf.getvalue()
    nycklar = _certifikat({"ordforande": "06-ordforande", "justerare": "06-justerare"})
    for roll, faltnamn, skal in (("ordforande", "Signatur_ordforande", "Ordförande"),
                                 ("justerare", "Signatur_justerare", "Justerare")):
        nyckelfil, certfil, ca_fil = nycklar[roll]
        signerare = signers.SimpleSigner.load(str(nyckelfil), str(certfil), ca_chain_files=(str(ca_fil),))
        skrivare = IncrementalPdfFileWriter(io.BytesIO(data))
        meta = signers.PdfSignatureMetadata(field_name=faltnamn, reason=skal, location="Exempelby")
        data = signers.sign_pdf(skrivare, meta, signer=signerare).getvalue()
    fil.write_bytes(data)
    varden_ = [varde(f"06-{roll}", t, ["signatur"], "DOLD")
               for roll in ("ordforande", "justerare") for t in ("personnummer", "namn")]
    return post(fil.name, "E-signerat protokoll",
                "Ordföranden och justeraren skriver under protokollet med e-legitimation. Deras certifikat följer "
                "med signaturerna i filen, med personnumret i fältet serialNumber.",
                "Skript: reportlab och pyHanko (två signaturer i följd, engångs-CA), efterliknar en "
                "e-signeringstjänst",
                varden_, ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 07: tidigare version kvar

def _beslut_07(maskerad: bool) -> bytes:
    """Beslutet i fall 07, med uppgifterna eller med dem övermålade. Båda versionerna använder
    samma typsnitt i samma ordning, så att sidans resurser räcker för den nya versionen."""
    nr, p = "07", TESTPERSONER["07"]
    buf = io.BytesIO()
    c = ny_canvas(buf, "Beslut om ekonomiskt bistånd", HANDLAGGARE[nr])
    s = Sida(c, nr, "Socialförvaltningen", "Beslut om ekonomiskt bistånd", "2026-11-12")
    etiketter = [("Sökande: ", f"{p.efternamn}, {p.fornamn}"), ("Personnummer: ", kort_pnr(p.pnr)),
                 ("Adress: ", p.adress)]
    for etikett, uppgift in etiketter:
        y = s.rad(etikett if maskerad else etikett + uppgift)
        if maskerad:
            x = VANSTER + stringWidth(etikett, "Helvetica", 11)
            c.setFillGray(0)
            c.rect(x, y - 3, stringWidth(uppgift, "Helvetica", 11) + 4, 13, stroke=0, fill=1)
    s.luft()
    s.rad("Beslut", fet=True)
    s.rad(BESLUT[nr])
    s.luft()
    s.rad("Biståndet avser försörjningsstöd enligt riksnormen och kostnaden för hyra.", 10)
    s.luft()
    s.rad(f"Handläggare: {HANDLAGGARE[nr]}")
    s.klar()
    c.showPage()
    c.save()
    return buf.getvalue()


@binart
def fall_07(ut: Path, arbete: Path) -> dict:
    nr = "07"
    fil = ut / "07_tidigare_version.pdf"
    forsta, andra = pypdf.PdfReader(io.BytesIO(_beslut_07(False))), pypdf.PdfReader(io.BytesIO(_beslut_07(True)))
    typsnitt = [{n: f.get_object()["/BaseFont"] for n, f in r.pages[0]["/Resources"]["/Font"].items()}
                for r in (forsta, andra)]
    assert typsnitt[0] == typsnitt[1], "versionerna ska använda samma typsnitt i samma ordning"
    # Den nya versionen sparas som en inkrementell uppdatering (som Acrobats Spara): bara det ändrade
    # läggs till sist i filen, och den första versionen ligger kvar före första %%EOF.
    writer = pypdf.PdfWriter(pypdf.PdfReader(io.BytesIO(_beslut_07(False))), incremental=True)
    sida = writer.pages[0]
    sida.replace_contents(strom(andra.pages[0].get_contents().get_data()))
    sida.compress_content_streams()
    writer.add_metadata({"/ModDate": "D:20261112151500+01'00'"})
    skriv(writer, fil)
    assert fil.read_bytes().count(b"%%EOF") == 2
    return post(fil.name, "Ändrad och sparad igen",
                "Handläggaren tar bort uppgifterna, målar över dem och sparar i samma fil. Programmet lägger "
                "ändringen sist i filen (inkrementell sparning), och den första versionen finns kvar i filen.",
                "Skript: reportlab och pypdf (inkrementell uppdatering), efterliknar Acrobats Spara",
                [varde("07", t, ["tidigare_version"], "DOLD") for t in ("personnummer", "namn", "adress")],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 08: titel, bokmärke och alt-text

def _schema(fil: Path) -> None:
    """En schemabild för beslutet i fall 08: veckodagar och pass, inga namn."""
    bild = Image.new("RGB", (900, 330), "white")
    rita = ImageDraw.Draw(bild)
    vanlig = ImageFont.truetype(skanning.typsnitt(), 22)
    fet = ImageFont.truetype(skanning.typsnitt(True), 22)
    rita.text((20, 15), "Ledsagarservice, plan för december 2026 – februari 2027", font=fet, fill=(30, 50, 90))
    dagar = ["Vecka", "Måndag", "Tisdag", "Onsdag", "Torsdag", "Fredag"]
    for i, dag in enumerate(dagar):
        rita.rectangle((20 + i * 145, 60, 20 + (i + 1) * 145, 100), fill=(220, 228, 240), outline=(120, 130, 150))
        rita.text((30 + i * 145, 70), dag, font=fet if i == 0 else vanlig, fill="black")
    for rad, (vecka, pass_) in enumerate([("49", {1: "10–12"}), ("51", {3: "14–16"}), ("2", {1: "10–12"}),
                                          ("4", {4: "13–15"}), ("6", {2: "10–12"})]):
        y = 100 + rad * 44
        for i in range(6):
            rita.rectangle((20 + i * 145, y, 20 + (i + 1) * 145, y + 44), outline=(120, 130, 150))
        rita.text((30, y + 10), vecka, font=vanlig, fill="black")
        for dag, tid in pass_.items():
            rita.rectangle((22 + dag * 145, y + 2, 18 + (dag + 1) * 145, y + 42), fill=(200, 230, 205))
            rita.text((30 + dag * 145, y + 10), tid, font=vanlig, fill="black")
    bild.save(fil)


@binart
def fall_08(ut: Path, arbete: Path) -> dict:
    import word_com
    nr, p = "08", TESTPERSONER["08"]
    fil = ut / "08_metadata_bokmarken.pdf"
    word_pdf, schemabild = arbete / "08_word.pdf", arbete / "08_schema.png"
    _schema(schemabild)
    titel = f"Beslut {p.namn} {p.pnr}.docx"     # titeln = filnamnet, som när den sätts av ärendesystemet

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        for text, fet, storlek, rubrik in [
                (KOMMUN, True, 14, False), ("Socialförvaltningen, LSS-handläggningen", False, None, False),
                ("Beslut om ledsagarservice", False, None, True), (f"Diarienummer: {diarienummer(nr)}", False, None, False),
                ("Datum: 2026-11-10", False, None, False),
                ("Den enskilde har ansökt om ledsagarservice enligt lagen om stöd och service till vissa "
                 "funktionshindrade (LSS).", False, None, False),
                ("Beslut", True, None, False), (BESLUT[nr], False, None, False),
                ("Insatsen gäller från och med den 1 december 2026. Planen för de första månaderna:", False, None,
                 False)]:
            word_com.skriv_stycke(dok, text, fet=fet, storlek=storlek, rubrik=rubrik)
        bildstycke = word_com.skriv_stycke(dok, "")
        word_com.bild(dok, schemabild, bildstycke, alt_text=f"Plan för ledsagarservice för {p.namn}",
                      titel="Plan för ledsagarservice")
        word_com.skriv_stycke(dok, f"Handläggare: {HANDLAGGARE[nr]}")
        word_com.sidfot(dok, FOT)
        word_com.egenskaper(dok, titel, HANDLAGGARE[nr])
        word_com.spara_pdf(dok, word_pdf, bokmarken=True)
        word_com.stang(dok)
    word_com.kor(i_word)
    # Bilaga 2 är ett försättsblad för ett läkarintyg som inte lämnas ut.
    buf = io.BytesIO()
    c = ny_canvas(buf, "Bilaga 2", HANDLAGGARE[nr])
    s = Sida(c, nr, "Socialförvaltningen, LSS-handläggningen", "Bilaga 2. Läkarintyg", "2026-11-10")
    s.rad(f"Läkarintyget har kommit in till {KOMMUN} och hör till ärendet.", 10)
    s.rad("Intyget innehåller uppgifter om hälsa och lämnas inte ut.", 10)
    s.klar()
    c.showPage()
    c.save()
    # Sammanfogat med pypdf, som ett sammanfogningsverktyg gör: Words fil (med struktur, metadata och
    # bokmärken) först, sedan bilagan med ett eget bokmärke.
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(word_pdf))
    writer.add_page(pypdf.PdfReader(io.BytesIO(buf.getvalue())).pages[0])
    writer.add_outline_item(title=f"Bilaga 2 – läkarintyg {p.namn}", page_number=1)
    writer.add_metadata({"/Title": titel, "/Author": HANDLAGGARE[nr]})
    skriv(writer, fil)
    return post(fil.name, "Word → PDF med titel, bokmärken och alt-text, sammanfogad",
                "Beslutet skrivs i Word, där titeln är filnamnet med namn och personnummer och bilden har en "
                "alternativtext med namnet. Det sparas som taggad PDF och sammanfogas med en bilaga vars bokmärke "
                "har namnet. Sidorna själva nämner inte personen.",
                "Word 16 via COM (Spara som PDF, taggad, med dokumentegenskaper och bokmärken), sedan "
                "sammanfogad med pypdf",
                [varde("08", "personnummer", ["metadata"], "DOLD"),
                 varde("08", "namn", ["metadata", "bokmarke", "alt_text"], "DOLD")],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 09: formulär och anteckning

@binart
def fall_09(ut: Path, arbete: Path) -> dict:
    nr, p = "09", TESTPERSONER["09"]
    fil = ut / "09_formular_anteckning.pdf"
    buf = io.BytesIO()
    c = ny_canvas(buf, "Ansökan om parkeringstillstånd", HANDLAGGARE[nr])
    s = Sida(c, nr, "Samhällsbyggnadsförvaltningen", "Ansökan om parkeringstillstånd för rörelsehindrade",
             "2026-11-18")
    s.rad("Uppgifter om sökanden (fylls i av sökanden)", fet=True)
    s.luft(4)
    falt = {}
    # Sökanden har lämnat namnet tomt; handläggaren skriver namnet i en anteckning (nedan).
    for namn, varde_ in (("Namn", ""), ("Personnummer", kort_pnr(p.pnr)), ("Adress", p.adress)):
        y = s.rad(namn, 10)
        ruta = (VANSTER + 95, y - 6, 260, 20)
        c.acroForm.textfield(name=namn, tooltip=namn, value=varde_, x=ruta[0], y=ruta[1], width=ruta[2],
                             height=ruta[3], fontName="Helvetica", fontSize=11, borderWidth=1,
                             borderColor=_gra(0.65), fillColor=_gra(1), textColor=_gra(0), forceBorder=True)
        falt[namn] = [ruta[0] + 2, ruta[1] + 2, ruta[0] + ruta[2] - 2, ruta[1] + ruta[3] - 2]
        s.luft(10)
    s.rad("Tillståndet söks för förare.", 10)
    s.luft()
    s.rad("Kommunens anteckning", fet=True)
    s.rad(BESLUT[nr])
    s.luft()
    s.rad(f"Handläggare: {HANDLAGGARE[nr]}")
    s.klar()
    c.showPage()
    c.save()
    fil.write_bytes(buf.getvalue())
    # En anteckning (/Text, "kommentar") som handläggaren har lagt till i marginalen.
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(fil))
    tid = dt.datetime(2026, 11, 18, 10, 12)
    ikon = (b"1 0.85 0.3 rg 0.4 0.3 0.1 RG 0.8 w 0.4 0.4 17.2 17.2 re B "
            b"0.4 0.3 0.1 RG 0.6 w 4 13 m 14 13 l S 4 9.5 m 14 9.5 l S 4 6 m 11 6 l S")
    x, y = falt["Namn"][2] + 20, falt["Namn"][1] - 2
    anteckning = DictionaryObject({
        NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Text"),
        NameObject("/Rect"): tal(x, y, x + 18, y + 18), NameObject("/Name"): NameObject("/Comment"),
        NameObject("/Open"): BooleanObject(False), NameObject("/F"): NumberObject(28),
        NameObject("/C"): tal(1, 0.85, 0.3), NameObject("/T"): TextStringObject(HANDLAGGARE[nr]),
        NameObject("/Contents"): TextStringObject(f"Namnet saknas i ansökan. Enligt folkbokföringen heter sökanden "
                                                  f"{p.namn}. Läkarintyget kommer senare."),
        NameObject("/NM"): TextStringObject("anteckning-1"), NameObject("/M"): pdfdatum(tid),
        NameObject("/CreationDate"): pdfdatum(tid), NameObject("/AP"): utseende(writer, 18, 18, ikon)})
    writer.add_annotation(0, anteckning)
    skriv(writer, fil)
    pnr_p, adress_p = platser.ink_ruta(fil, 0, falt["Personnummer"]), platser.ink_ruta(fil, 0, falt["Adress"])
    return post(fil.name, "Ifyllt formulär och anteckning",
                "Sökanden fyller i ett PDF-formulär men lämnar namnet tomt. Handläggaren skriver namnet i en "
                "anteckning (kommentar). Fältens värden och anteckningens text ligger utanför sidans vanliga text; "
                "fälten syns på sidan, anteckningens text bara när den öppnas.",
                "Skript: reportlab (formulär med ifyllda fält och utseende, /AP) och pypdf (anteckning /Text), "
                "efterliknar ett ifyllt formulär med en kommentar från Acrobat",
                [varde("09", "personnummer", ["formular"], "SYNS", [{"sida": 0, "ruta": pnr_p}]),
                 varde("09", "namn", ["kommentar"], "DOLD"),
                 varde("09", "adress", ["formular"], "SYNS", [{"sida": 0, "ruta": adress_p}])],
                ska_ur_pdf(nr, fil))


def _gra(niva: float):
    from reportlab.lib.colors import Color
    return Color(niva, niva, niva)


# ---------------------------------------------------------------- fall 10: beskuren bild

def _skarmdump(p) -> tuple[Image.Image, dict[str, tuple[int, int, int, int]]]:
    """En skärmdump (1200 × 900) ur ett påhittat verksamhetssystem. Personuppgifterna står i nedre
    tredjedelen. Ger bilden och rutorna (bildpunkter) för uppgifterna."""
    bild = Image.new("RGB", (1200, 900), (246, 247, 249))
    rita = ImageDraw.Draw(bild)
    ui, ui_fet = ImageFont.truetype(skanning.typsnitt(), 17), ImageFont.truetype(skanning.typsnitt(True), 17)
    rubrik = ImageFont.truetype(skanning.typsnitt(True), 22)
    rita.rectangle((0, 0, 1200, 38), fill=(38, 56, 84))
    rita.text((16, 9), "Verksamhetssystem – ärendevy", font=ui_fet, fill="white")
    rita.rectangle((0, 38, 1200, 70), fill=(228, 231, 236))
    for i, meny in enumerate(["Arkiv", "Ärende", "Sök", "Rapporter", "Hjälp"]):
        rita.text((16 + i * 110, 45), meny, font=ui, fill=(40, 40, 40))
    rita.rectangle((0, 70, 210, 900), fill=(236, 239, 243))
    for i, val in enumerate(["Översikt", "Ärenden", "Händelser", "Dokument", "Personuppgifter"]):
        rita.text((18, 92 + i * 34), val, font=ui_fet if i == 0 else ui, fill=(40, 40, 40))
    rita.text((240, 90), "Ärende KS 2026/50", font=rubrik, fill=(20, 20, 20))
    for i, rad in enumerate(["Ärendetyp: Tjänsteanteckning", "Status: Pågående",
                             "Senast ändrad: 2026-11-12 09:41", "Enhet: Kommunledningsförvaltningen"]):
        rita.text((240, 132 + i * 28), rad, font=ui, fill=(40, 40, 40))
    rita.text((240, 270), "Händelser", font=ui_fet, fill=(20, 20, 20))
    for i, (datum, text) in enumerate([("2026-11-12", "Anteckning upprättad"), ("2026-11-10", "Dokument registrerat"),
                                       ("2026-11-03", "Ärende öppnat")]):
        y = 300 + i * 32
        rita.rectangle((240, y, 1170, y + 32), fill="white" if i % 2 else (241, 244, 248), outline=(214, 218, 224))
        rita.text((252, y + 6), datum, font=ui, fill=(40, 40, 40))
        rita.text((420, y + 6), text, font=ui, fill=(40, 40, 40))
    rita.rectangle((240, 590, 1170, 860), fill="white", outline=(200, 205, 212))
    rita.text((256, 602), "Personuppgifter", font=ui_fet, fill=(20, 20, 20))
    rutor = {}
    for i, (etikett, uppgift, nyckel) in enumerate([("Namn:", f"{p.efternamn.upper()}, {p.fornamn.upper()}", "namn"),
                                                    ("Personnummer:", lang_pnr(p.pnr), "pnr"),
                                                    ("Adress:", p.adress, "adress")]):
        y = 650 + i * 44
        rita.text((256, y), etikett, font=ui, fill=(90, 90, 90))
        rita.text((410, y), uppgift, font=ui, fill=(20, 20, 20))
        mask = Image.new("L", bild.size, 0)
        ImageDraw.Draw(mask).text((410, y), uppgift, font=ui, fill=255)
        x0, y0, x1, y1 = mask.point(lambda v: 255 if v > 64 else 0).getbbox()
        rutor[nyckel] = (x0 - 1, y0 - 1, x1 + 1, y1 + 1)
    return bild, rutor


@binart
def fall_10(ut: Path, arbete: Path) -> dict:
    nr, p = "10", TESTPERSONER["10"]
    fil = ut / "10_beskuren_bild.pdf"
    bild, rutor = _skarmdump(p)
    synligt_px = 470                    # bildens övre 470 bildpunkter syns; resten är beskuret
    assert all(r[1] >= synligt_px + 40 for r in rutor.values()), "uppgifterna minst 40 bildpunkter från kanten"
    png = io.BytesIO()
    bild.save(png, "PNG")
    buf = io.BytesIO()
    c = ny_canvas(buf, "Tjänsteanteckning", HANDLAGGARE[nr])
    s = Sida(c, nr, "Kommunledningsförvaltningen", "Tjänsteanteckning", "2026-11-12")
    s.rad(BESLUT[nr])
    s.rad("Skärmdumpen nedan visar ärendets översikt i verksamhetssystemet.", 10)
    s.luft()
    s.rad(f"Handläggare: {HANDLAGGARE[nr]}")
    skala = (B - 2 * VANSTER) / bild.width                  # punkter per bildpunkt
    topp = s.y - 10
    botten, klipp = topp - bild.height * skala, topp - synligt_px * skala
    # Bilden beskärs med en klippbana, som när en bild beskärs i ett ordbehandlingsprogram: hela
    # bilden ligger kvar i filen, och sidan visar bara den övre delen.
    c.saveState()
    bana = c.beginPath()
    bana.rect(VANSTER, klipp, B - 2 * VANSTER, topp - klipp)
    c.clipPath(bana, stroke=0, fill=0)
    c.drawImage(ImageReader(png), VANSTER, botten, width=B - 2 * VANSTER, height=bild.height * skala)
    c.restoreState()
    c.setStrokeGray(0.6)
    c.rect(VANSTER, klipp, B - 2 * VANSTER, topp - klipp, stroke=1, fill=0)
    s.klar()
    c.showPage()
    c.save()
    fil.write_bytes(byt_bildnamn(buf.getvalue()))

    def plats(nyckel: str) -> tuple[list[dict], list[dict]]:
        x0, y0, x1, y1 = rutor[nyckel]
        ruta = platser.runda_ut([VANSTER + x0 * skala, topp - y1 * skala, VANSTER + x1 * skala, topp - y0 * skala], 0)
        return [{"sida": 0, "ruta": ruta}], [{"bild": "0:Im0", "ruta_px": [x0, y0, x1, y1]}]
    varden_ = []
    for typ, nyckel in (("personnummer", "pnr"), ("namn", "namn"), ("adress", "adress")):
        synlig, bild_p = plats(nyckel)
        varden_.append(varde("10", typ, ["bild_dold_del"], "DOLD", synlig, bild_p))
    return post(fil.name, "Beskuren bild",
                "En skärmdump ur verksamhetssystemet klistras in och beskärs så att bara den övre delen syns. "
                "Hela bilden, med personuppgifterna i den nedre delen, ligger kvar i filen.",
                "Skript: reportlab och Pillow, efterliknar en beskuren bild (hela bilden kvar, klippbana)",
                varden_, ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 15: redigering som inte tillämpats

@binart
def fall_15(ut: Path, arbete: Path) -> dict:
    import word_com
    nr, p = "15", TESTPERSONER["15"]
    fil = ut / "15_redigering_ej_tillampad.pdf"

    def i_word(app) -> None:
        dok = word_com.nytt_dokument(app)
        for text, fet, storlek in [
                (KOMMUN, True, 14), ("Kommunledningsförvaltningen", False, None),
                ("Beslut om utlämnande av allmän handling", True, 13), (f"Diarienummer: {diarienummer(nr)}", False, None),
                ("Datum: 2026-11-19", False, None),
                ("Begäran gäller utredningen i ett ärende om bostadsbidrag.", False, None),
                (f"Sökande i ärendet: {p.namn}, {kort_pnr(p.pnr)}", False, None),
                (f"Adress: {p.adress}", False, None),
                ("Beslut", True, None), (BESLUT[nr], False, None),
                ("Uppgifter om enskilds personliga förhållanden omfattas av sekretess enligt "
                 "offentlighets- och sekretesslagen.", False, None),
                (f"Handläggare: {HANDLAGGARE[nr]}", False, None)]:
            word_com.skriv_stycke(dok, text, fet=fet, storlek=storlek)
        word_com.sidfot(dok, FOT)
        word_com.egenskaper(dok, "Beslut om utlämnande av allmän handling", HANDLAGGARE[nr])
        word_com.spara_pdf(dok, fil)
        word_com.stang(dok)
    word_com.kor(i_word)
    pnr_p, namn_p, adress_p = text_platser(fil, kort_pnr(p.pnr)), namn_platser(fil, "15"), text_platser(fil, p.adress)
    # Redigeringar markerade i Acrobat (/Redact) men aldrig tillämpade: texten står kvar och syns.
    writer = pypdf.PdfWriter(clone_from=pypdf.PdfReader(fil))
    tid = dt.datetime(2026, 11, 19, 13, 40)
    for i, ytan in enumerate([namn_p + pnr_p, adress_p]):
        x0, y0, x1, y1 = omsluter(ytan, 3.0)
        w, h = x1 - x0, y1 - y0
        anteckning = DictionaryObject({
            NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject("/Redact"),
            NameObject("/Rect"): tal(x0, y0, x1, y1), NameObject("/QuadPoints"): tal(x0, y1, x1, y1, x0, y0, x1, y0),
            NameObject("/C"): tal(1, 0, 0), NameObject("/IC"): tal(0, 0, 0), NameObject("/F"): NumberObject(4),
            NameObject("/OverlayText"): TextStringObject("Sekretess"), NameObject("/Repeat"): BooleanObject(False),
            NameObject("/DA"): TextStringObject("/Helv 9 Tf 1 1 1 rg"), NameObject("/Q"): NumberObject(1),
            NameObject("/T"): TextStringObject(HANDLAGGARE[nr]), NameObject("/Subj"): TextStringObject("Redigera"),
            NameObject("/NM"): TextStringObject(f"redigering-{i + 1}"), NameObject("/M"): pdfdatum(tid),
            NameObject("/CreationDate"): pdfdatum(tid),
            NameObject("/AP"): utseende(writer, w, h, f"1 0 0 RG 1 w 0.5 0.5 {w - 1:.3f} {h - 1:.3f} re S".encode())})
        writer.add_annotation(0, anteckning)
    skriv(writer, fil)
    return post(fil.name, "Redigering markerad men aldrig tillämpad",
                "Handläggaren markerar namn, personnummer och adress med Acrobats redigeringsverktyg men tillämpar "
                "aldrig redigeringarna. Markeringarna är kommentarer; texten under dem står kvar och syns.",
                "Word 16 via COM (Spara som PDF), sedan pypdf: /Redact-anteckningar med /QuadPoints och "
                "/OverlayText, som Acrobat lägger dem innan de tillämpas",
                [varde("15", "personnummer", ["textlager"], "SYNS", pnr_p),
                 varde("15", "namn", ["textlager"], "SYNS", namn_p),
                 varde("15", "adress", ["textlager"], "SYNS", adress_p)],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 16: e-post utskriven till PDF

def edge() -> Path | None:
    """Microsoft Edge, om det finns."""
    for kandidat in (Path("C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe"),
                     Path("C:/Program Files/Microsoft/Edge/Application/msedge.exe")):
        if kandidat.is_file():
            return kandidat
    hittad = shutil.which("msedge")
    return Path(hittad) if hittad else None


def _mejl_html(nr: str) -> str:
    """Mejlet som Outlook visar det vid utskrift: rubrikrader, svaret, signaturen och den citerade tråden."""
    import html
    a, b, hl = TESTPERSONER["16"], TESTPERSONER["16-b"], HANDLAGGARE[nr]
    hl_epost = ".".join(hl.lower().replace("å", "a").replace("ä", "a").replace("ö", "o").split()) + "@exempelby.se"
    e = html.escape
    amne = f"Anmälan om arbetsskada, {diarienummer(nr)}"
    return f"""<!DOCTYPE html>
<html lang="sv"><head><meta charset="utf-8"><title>Sv: {e(amne)}</title>
<style>
@page {{ size: A4; margin: 20mm 22mm; }}
body {{ font-family: Calibri, Arial, sans-serif; font-size: 11pt; color: #111; }}
.avsandare {{ font-size: 14pt; font-weight: bold; border-bottom: 2px solid #333; padding-bottom: 9px; margin-bottom: 8px; }}
table.rubrik td {{ padding: 1px 10px 1px 0; vertical-align: top; }}
table.rubrik td.etikett {{ font-weight: bold; }}
blockquote {{ border-left: 2px solid #9aa; margin: 14px 0 0 0; padding-left: 10px; color: #333; }}
p {{ margin: 0 0 9px 0; }}
.fot {{ margin-top: 28px; font-size: 8pt; color: #555; }}
</style></head><body>
<div class="avsandare">{e(a.namn)}</div>
<table class="rubrik">
<tr><td class="etikett">Från:</td><td>{e(a.namn)} &lt;{e(a.epost)}&gt;</td></tr>
<tr><td class="etikett">Skickat:</td><td>den 19 november 2026 10:42</td></tr>
<tr><td class="etikett">Till:</td><td>{e(hl)} &lt;{e(hl_epost)}&gt;</td></tr>
<tr><td class="etikett">Ämne:</td><td>Sv: {e(amne)}</td></tr>
</table>
<p style="margin-top:14px">Hej {e(hl.split()[0])},</p>
<p>Här är mitt personnummer, som du bad om: {lang_pnr(a.pnr)}.</p>
<p>Med vänlig hälsning<br>{e(a.namn)}<br>Undersköterska, hemtjänsten<br>{e(KOMMUN)}<br>Telefon {e(a.telefon)}</p>
<blockquote>
<p><b>Från:</b> {e(hl)} &lt;{e(hl_epost)}&gt;<br><b>Skickat:</b> den 18 november 2026 15:20<br>
<b>Till:</b> {e(a.namn)} &lt;{e(a.epost)}&gt;<br><b>Ämne:</b> {e(amne)}</p>
<p>Hej!</p>
<p>{e(BESLUT[nr])}</p>
<p>Din kollega {e(b.namn)} ({e(b.epost)}) har skickat sin beskrivning av händelsen.<br>
Jag behöver ditt personnummer för att kunna göra anmälan.</p>
<p>Hälsningar<br>{e(hl)}<br>Personalavdelningen, {e(KOMMUN)}</p>
</blockquote>
<p class="fot">{e(FOT)}</p>
</body></html>
"""


@binart
def fall_16(ut: Path, arbete: Path) -> dict:
    nr, a, b = "16", TESTPERSONER["16"], TESTPERSONER["16-b"]
    fil = ut / "16_epost_utskrift.pdf"
    exe = edge()
    if exe is None:
        raise RuntimeError("Microsoft Edge saknas")
    html_fil, profil = arbete / "16_mejl.html", arbete / "edge-profil"
    html_fil.write_text(_mejl_html(nr), encoding="utf-8", newline="\n")
    # Edge utan nät (en proxy som inte finns), utan tillägg och med en egen tom profil.
    argument = [str(exe), "--headless", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
                "--disable-extensions", "--disable-sync", "--disable-background-networking",
                "--disable-component-update", "--proxy-server=127.0.0.1:9", "--proxy-bypass-list=<-loopback>",
                f"--user-data-dir={profil}", "--no-pdf-header-footer", "--print-to-pdf-no-header",
                f"--print-to-pdf={fil}", html_fil.resolve().as_uri()]
    subprocess.run(argument, capture_output=True, timeout=180, check=False)
    shutil.rmtree(profil, ignore_errors=True)
    if not fil.is_file():
        raise RuntimeError("Edge skrev ingen PDF")
    return post(fil.name, "E-post utskriven till PDF",
                "Ett mejl med en citerad tråd skrivs ut till PDF och diarieförs. Avsändarens adress, "
                "signaturen med telefonnummer och den citerade tråden följer med.",
                "Microsoft Edge (--headless --print-to-pdf) på mejlet som HTML, så som Outlook visar det",
                [varde("16", "namn", ["epost_rubrik", "textlager"], "SYNS", namn_platser(fil, "16")),
                 varde("16", "epost", ["epost_rubrik"], "SYNS", text_platser(fil, a.epost)),
                 varde("16", "personnummer", ["textlager"], "SYNS", text_platser(fil, lang_pnr(a.pnr))),
                 varde("16", "telefon", ["textlager"], "SYNS", text_platser(fil, a.telefon)),
                 varde("16-b", "namn", ["textlager"], "SYNS", namn_platser(fil, "16-b")),
                 varde("16-b", "epost", ["textlager"], "SYNS", text_platser(fil, b.epost))],
                ska_ur_pdf(nr, fil))


# ---------------------------------------------------------------- fall 18: roterad och sned skanning

@binart
def fall_18(ut: Path, arbete: Path) -> dict:
    nr, p = "18", TESTPERSONER["18"]
    fil = ut / "18_roterad_sned_skanning.pdf"
    innehall = brevhuvud(nr, "Barn- och utbildningsförvaltningen", "ANSÖKAN OM SKOLSKJUTS", "2026-11-23") + [
        Text([("Sökande (vårdnadshavare)", None)], 72, 190, 11, fet=True),
        Text([("Namn: ", None), (p.namn, "18-namn")], 72, 212),
        Text([("Personnummer: ", None), (kort_pnr(p.pnr), "18-pnr")], 72, 230),
        Text([("Adress: ", None), (p.adress, "18-adress")], 72, 248),
        Text([("Ansökan gäller", None)], 72, 290, 11, fet=True),
        Text([("Skolskjuts till och från skolan för ett barn i förskoleklass, läsåret 2026/27.", None)], 72, 308),
        Text([("Avståndet mellan hemmet och skolan är cirka fyra kilometer.", None)], 72, 326),
        Text([("Kommunens anteckning", None)], 72, 380, 11, fet=True),
        Text([(BESLUT[nr], "beslut")], 72, 398),
        Text([("Handläggare: ", None), (HANDLAGGARE[nr], "handlaggare")], 72, 416)]
    # Pappret gick på tvären genom skannern och låg 2° snett. Bilden lagras som skannern läste den
    # (liggande), och sidan har /Rotate 90 så att den visas upprätt, som när någon har vridit sidan i
    # en PDF-läsare och sparat. Textigenkänningen lade textlagret på tvären, i linje med bilden.
    sk = skanning.skanna(innehall, lutning=2.0, liggande=True, fro=18)
    skannad_pdf(fil, sk, textlager=True, titel="Ansökan om skolskjuts (skannad)")
    return post(fil.name, "Roterad och sned skanning",
                "En ansökan skannas på tvären och lite snett, med textigenkänning. Sidan vrids sedan i en "
                "PDF-läsare (/Rotate 90) så att den visas upprätt; bilden och textlagret ligger kvar på tvären.",
                "Skript: reportlab och Pillow, efterliknar en skanner (300 dpi gråskala, JPEG, 2° snett, liggande "
                "bild) med osynligt textlager i linje med bilden och /Rotate 90 på sidan",
                [skannat_varde(sk, "18", t, True) for t in ("personnummer", "namn", "adress")],
                ska_ur_skanning(nr, sk))


# ---------------------------------------------------------------- fall 19: handskriven namnteckning

@binart
def fall_19(ut: Path, arbete: Path) -> dict:
    nr, p = "19", TESTPERSONER["19"]
    fil = ut / "19_handskriven_namnteckning.pdf"
    innehall = brevhuvud(nr, "Vård- och omsorgsförvaltningen", "BESLUT OM AVGIFT", "2026-12-03") + [
        Text([("Den enskilde: ", None), (p.namn, "19-namn")], 72, 190),
        Text([("Personnummer: ", None), (kort_pnr(p.pnr), "19-pnr")], 72, 208),
        Text([("Beslut", None)], 72, 250, 11, fet=True),
        Text([(BESLUT[nr], "beslut")], 72, 268),
        Text([("Avgiften beräknas efter inkomst och boendekostnad enligt kommunens taxa.", None)], 72, 286),
        Text([("Handläggare: ", None), (HANDLAGGARE[nr], "handlaggare")], 72, 322),
        Text([("Mottagningsbevis", None)], 72, 420, 11, fet=True),
        Text([("Jag har tagit del av beslutet.", None)], 72, 440),
        Text([("Datum: 2026-12-01", None)], 72, 466),
        Text([("Underskrift", None)], 72, 492, 9),
        Namnteckning("19-namn", p.namn, 80, 496, 250, 74, fro=1961),
        Text([("_" * 46, None)], 72, 568),
        Text([("Namnförtydligande: ", None), (p.namn, "19-namn")], 72, 590)]
    sk = skanning.skanna(innehall, lutning=0.25, fro=19)
    skannad_pdf(fil, sk, textlager=False, titel="Beslut om avgift, mottagningsbevis (skannat)")
    namn = skannat_varde(sk, "19", "namn", False)
    return post(fil.name, "Handskriven namnteckning på skannat beslut",
                "Den enskilde skriver under mottagningsbeviset för hand och skickar tillbaka beslutet, som "
                "skannas. Namnteckningen är handskriven ovanför det tryckta namnförtydligandet.",
                "Skript: reportlab och Pillow, efterliknar en skanner (300 dpi gråskala, JPEG, lätt snett) utan "
                "textlager; namnteckningen ritad med Bezierkurvor, inte med ett typsnitt",
                [skannat_varde(sk, "19", "personnummer", False), namn],
                ska_ur_skanning(nr, sk))


FALL = {"01": fall_01, "02": fall_02, "03": fall_03, "04": fall_04, "05": fall_05, "06": fall_06, "07": fall_07,
        "08": fall_08, "09": fall_09, "10": fall_10, "15": fall_15, "16": fall_16, "18": fall_18, "19": fall_19}
