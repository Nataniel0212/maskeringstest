"""Små byggare av PDF-filer för proven av kontrollens PDF-bärare (test_pdf_barare.py).

En byggare per bärare. Varje fil har en vanlig sida, byggd med reportlab, med kommunens namn och
fotraden, och uppgiften bara där bäraren säger. Resten görs med pypdf. Undantagen är
signaturen, som byggs med cryptography och pyHanko, och objektströmmen, som pyHanko skriver
eftersom pypdf inte gör det.

Allt är påhittat. Personnumren är Skatteverkets testpersonnummer (samma som i bygg/varden.py).
Nycklar och certifikat för signaturen skapas för varje körning och används bara i provet.
"""
from __future__ import annotations

import datetime as dt
import io
import random
import re
import warnings
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path

import reportlab
from pypdf import PdfReader, PdfWriter
from pypdf.generic import (ArrayObject, ByteStringObject, ContentStream, DecodedStreamObject, DictionaryObject,
                           FloatObject, NameObject, NumberObject, StreamObject, TextStringObject)
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from provfiler import FOT


@dataclass(frozen=True)
class Person:
    namn: str
    pnr: str            # 12 siffror

    @property
    def kort(self) -> str:
        """Personnumret som det oftast skrivs: 790921-2388."""
        return f"{self.pnr[2:8]}-{self.pnr[8:]}"

    def varde(self, typ: str) -> dict:
        """Uppgiften som ett värde i facit-formatet."""
        return {"id": f"{self.namn.split()[1].casefold()}-{typ[:4]}", "typ": typ,
                "varde": self.pnr if typ == "personnummer" else self.namn}


ANNIKA = Person("Annika Lindqvist", "197909212388")
LENNART = Person("Lennart Axelsson", "195002281839")
MARGARETA = Person("Margareta Hedlund", "195511082660")
MATTIAS = Person("Mattias Fransson", "198612102395")
KERSTIN = Person("Kerstin Wikström", "196304213389")
JOSEFIN = Person("Josefin Mårtensson", "199412072382")
ROGER = Person("Roger Claesson", "196503143254")
BIRGITTA = Person("Birgitta Lundgren", "195109081868")
GORAN = Person("Göran Isaksson", "195910192631")
TORBJORN = Person("Torbjörn Sjöberg", "196902209292")


def n(namn: str) -> NameObject:
    return NameObject(namn)


def t(text: str) -> TextStringObject:
    return TextStringObject(text)


# ---------------------------------------------------------------------------
# Grunden: en sida med reportlab, och skrivning med pypdf
# ---------------------------------------------------------------------------

def sida(rader: list[str], ruta_over: int | None = None, typsnitt: str = "Helvetica") -> bytes:
    """En A4-sida med kommunens namn, raderna och fotraden. `ruta_over` = index i `rader` för
    en rad som täcks av en svart rektangel (som när någon ritar en ruta i Word)."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setFont(typsnitt, 11)
    alla = ["Exempelby kommun", "Beslut KS 2026/41", *rader, FOT]
    for i, rad in enumerate(alla):
        c.drawString(72, 770 - 18 * i, rad)
    if ruta_over is not None:
        c.setFillColorRGB(0, 0, 0)
        c.rect(68, 770 - 18 * (ruta_over + 2) - 4, 400, 16, stroke=0, fill=1)
    c.showPage()
    c.save()
    return buf.getvalue()


def oppna(data: bytes) -> PdfWriter:
    """En pypdf-skrivare med en kopia av filen."""
    return PdfWriter(clone_from=PdfReader(io.BytesIO(data)))


def skriv(skrivare: PdfWriter, sokvag: Path) -> Path:
    with open(sokvag, "wb") as f:
        skrivare.write(f)
    return sokvag


def strom(data: bytes, komprimera: bool = True, **nycklar) -> StreamObject:
    """En ström med data, komprimerad med Flate om inget annat sägs."""
    s = DecodedStreamObject()
    s.set_data(data)
    s.update({n(k): v for k, v in nycklar.items()})
    return s.flate_encode() if komprimera else s


def utf16(text: str) -> bytes:
    """En PDF-sträng i UTF-16BE med BOM, skriven som hexsträng (<FEFF...>), som många program gör."""
    return b"<" + ("﻿" + text).encode("utf-16-be").hex().upper().encode("ascii") + b">"


# ---------------------------------------------------------------------------
# En byggare per bärare
# ---------------------------------------------------------------------------

def text_under_ruta(sokvag: Path, p: Person) -> Path:
    """Svart rektangel ritad över raden med uppgiften. Texten finns kvar under."""
    sokvag.write_bytes(sida([f"Sökande: {p.namn}, {p.kort}", "Bostadsanpassningsbidrag beviljas."], ruta_over=0))
    return sokvag


def _flate_text(p: Person) -> bytes:
    """En komprimerad innehållsström som skriver ut namnet och personnumret."""
    return zlib.compress(f"BT /F1 11 Tf 72 700 Td ({p.namn} {p.kort}) Tj ET".encode("cp1252"))


def losa_objekt(sokvag: Path, i_xref: Person, efter_eof: Person, strom_efter_eof: Person, heltal: Person,
                trasig_ordbok: Person, kapad_strom: Person) -> Path:
    """Strängar i objekt som ingen läser: ett objekt i xref som inte nås från roten, ett heltal i ett
    eget objekt, och fyra objekt efter %%EOF som xref inte pekar på: en ordbok, en komprimerad
    ström, en ström vars ordbok saknar ">>" (pypdf läser ordboken men tappar strömmen) och sist en
    ström som är kapad mitt i (som när ett program avbryts när det sparar; pypdf ger upp)."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skrivare._add_object(DictionaryObject({n("/Anteckning"): t(f"Sökande {i_xref.namn} {i_xref.kort}")}))
    skrivare._add_object(DictionaryObject({n("/Pnr"): NumberObject(int(heltal.pnr[2:]))}))
    skriv(skrivare, sokvag)
    hel, trasig, kapad = (_flate_text(p) for p in (strom_efter_eof, trasig_ordbok, kapad_strom))
    with open(sokvag, "ab") as f:
        f.write(f"\n90 0 obj\n<< /Notering ({efter_eof.namn} {efter_eof.kort}) >>\nendobj\n".encode("cp1252"))
        f.write(b"91 0 obj\n<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(hel) + hel + b"\nendstream\nendobj\n")
        f.write(b"92 0 obj\n<< /Length %d /Filter /FlateDecode\nstream\n" % len(trasig) + trasig + b"\nendstream\nendobj\n")
        f.write(b"93 0 obj\n<< /Length 999999 /Filter /FlateDecode >>\nstream\n" + kapad)
    return sokvag


def objektstrom(sokvag: Path, i_objstm: Person, gammal_kopia: Person) -> Path:
    """Objekt i en objektström (pyHanko): ett som inte nås från roten, och ett som en senare
    inkrementell uppdatering (pypdf) har ersatt. Den gamla kopian ligger kvar i objektströmmen."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        from pyhanko.pdf_utils import generic as g
        from pyhanko.pdf_utils.writer import PageObject, PdfFileWriter
    w = PdfFileWriter(stream_xrefs=True)
    typsnitt = g.DictionaryObject({g.pdf_name("/Type"): g.pdf_name("/Font"), g.pdf_name("/Subtype"): g.pdf_name("/Type1"),
                                   g.pdf_name("/BaseFont"): g.pdf_name("/Helvetica")})
    resurser = g.DictionaryObject({g.pdf_name("/Font"): g.DictionaryObject({g.pdf_name("/F1"): typsnitt})})
    innehall = g.StreamObject(stream_data=f"BT /F1 11 Tf 72 770 Td (Exempelby kommun) Tj 0 -18 Td ({FOT}) Tj ET"
                              .encode("cp1252"))
    w.insert_page(PageObject(contents=w.add_object(innehall), media_box=[0, 0, 595, 842], resources=resurser))
    objstm = w.prepare_object_stream()
    w.add_object(g.DictionaryObject({g.pdf_name("/Anteckning"): g.TextStringObject(
        f"Sökande {i_objstm.namn} {i_objstm.kort}")}), obj_stream=objstm)
    ref = w.add_object(g.DictionaryObject({g.pdf_name("/Anteckning"): g.TextStringObject(
        f"Sökande {gammal_kopia.namn} {gammal_kopia.kort}")}), obj_stream=objstm)
    w.root[g.pdf_name("/Anteckning")] = ref
    buf = io.BytesIO()
    w.write(buf)
    uppdatering = PdfWriter(PdfReader(io.BytesIO(buf.getvalue())), incremental=True)
    uppdatering.get_object(ref.idnum)[n("/Anteckning")] = t("Sökande [maskerat]")
    return skriv(uppdatering, sokvag)


def oritad_formularstrom(sokvag: Path, p: Person) -> Path:
    """En formulärström (Form XObject) bland sidans resurser som aldrig ritas på sidan."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    form = strom(f"BT /F1 11 Tf 0 0 Td (Sökande: {p.namn} {p.kort}) Tj ET".encode("cp1252"),
                 **{"/Type": n("/XObject"), "/Subtype": n("/Form"),
                    "/BBox": ArrayObject([FloatObject(0), FloatObject(0), FloatObject(300), FloatObject(20)])})
    resurser = skrivare.pages[0]["/Resources"]
    resurser[n("/XObject")] = DictionaryObject({n("/Fm9"): skrivare._add_object(form)})
    return skriv(skrivare, sokvag)


XMP = """<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
 <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
  <rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"
     xmlns:pdf="http://ns.adobe.com/pdf/1.3/" pdf:Keywords="{nyckelord}">
   <dc:creator><rdf:Seq><rdf:li>{skapare}</rdf:li></rdf:Seq></dc:creator>
  </rdf:Description>
 </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>"""


def info_och_xmp(sokvag: Path, i_info: Person, i_xmp: Person) -> Path:
    """Titel = filnamnet med namn och personnummer (/Info). XMP med namnet skrivet med en
    teckenreferens (&#101;) och personnumret i ett attribut, så att det inte står ordagrant i strömmen."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skrivare.add_metadata({"/Title": f"Beslut {i_info.namn} {i_info.kort}.docx", "/Author": "Thomas Berglund"})
    fornamn, efternamn = i_xmp.namn.split()
    skapare = f"{fornamn} {efternamn[:2]}&#{ord(efternamn[2])};{efternamn[3:]}"
    xmp = XMP.format(nyckelord=i_xmp.kort, skapare=skapare).encode("utf-8")
    skrivare.root_object[n("/Metadata")] = skrivare._add_object(
        strom(xmp, komprimera=False, **{"/Type": n("/Metadata"), "/Subtype": n("/XML")}))
    return skriv(skrivare, sokvag)


def bokmarke(sokvag: Path, p: Person) -> Path:
    """Ett bokmärke med namnet, som när en bilaga fogas in med ett bokmärke."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skrivare.add_outline_item(title=f"Bilaga 2 – läkarintyg {p.namn}", page_number=0)
    return skriv(skrivare, sokvag)


def alt_text(sokvag: Path, alt: Person, ersattning: Person) -> Path:
    """Strukturträd med /Alt (namn) och /ActualText (personnummer) och /E, och märkt innehåll på
    sidan (/Span med /ActualText i UTF-16 som hexsträng, så att numret inte står i strömmen)."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas.", "Foto:"]))
    sidan = skrivare.pages[0]
    markt = (b"/Span << /ActualText " + utf16(alt.pnr) + b" >> BDC BT /F1 11 Tf 110 698 Td (Foto) Tj ET EMC")
    sidan[n("/Contents")] = ArrayObject([sidan.raw_get("/Contents"), skrivare._add_object(strom(markt))])
    figur = DictionaryObject({n("/Type"): n("/StructElem"), n("/S"): n("/Figure"), n("/Alt"): t(f"Foto: {alt.namn}")})
    span = DictionaryObject({n("/Type"): n("/StructElem"), n("/S"): n("/Span"),
                             n("/ActualText"): t(ersattning.kort), n("/E"): t(ersattning.namn)})
    rot = DictionaryObject({n("/Type"): n("/StructTreeRoot"),
                            n("/K"): ArrayObject([skrivare._add_object(figur), skrivare._add_object(span)])})
    skrivare.root_object[n("/StructTreeRoot")] = skrivare._add_object(rot)
    return skriv(skrivare, sokvag)


def kommentarer(sokvag: Path, innehall: Person, forfattare: Person, rik_text: Person) -> Path:
    """En anteckning (/Text) med text, författare (/T) och popup, och en /Redact-markering som
    aldrig tillämpats: personnumret i /OverlayText och ett namn i /RC (XHTML med teckenreferens)."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    sidan = skrivare.pages[0]
    rect = ArrayObject([FloatObject(v) for v in (300, 700, 320, 720)])
    anteckning = DictionaryObject({n("/Type"): n("/Annot"), n("/Subtype"): n("/Text"), n("/Rect"): rect,
                                   n("/Contents"): t(f"Ring {innehall.namn} om ansökan"),
                                   n("/T"): t(forfattare.namn)})
    ref = skrivare._add_object(anteckning)
    popup = DictionaryObject({n("/Type"): n("/Annot"), n("/Subtype"): n("/Popup"), n("/Rect"): rect, n("/Parent"): ref})
    anteckning[n("/Popup")] = skrivare._add_object(popup)
    efternamn = rik_text.namn.split()[1]
    rc = (f'<?xml version="1.0"?><body xmlns="http://www.w3.org/1999/xhtml"><p>Sekretess: '
          f'{rik_text.namn.split()[0]} {efternamn[0]}&#{ord(efternamn[1])};{efternamn[2:]}</p></body>')
    redact = DictionaryObject({n("/Type"): n("/Annot"), n("/Subtype"): n("/Redact"), n("/Rect"): rect,
                               n("/QuadPoints"): ArrayObject([FloatObject(v) for v in (300, 720, 320, 720, 300, 700, 320, 700)]),
                               n("/OverlayText"): t(innehall.kort), n("/RC"): t(rc)})
    sidan[n("/Annots")] = ArrayObject([ref, anteckning[n("/Popup")], skrivare._add_object(redact)])
    return skriv(skrivare, sokvag)


def formular(sokvag: Path, varde: Person, tips: Person, standard: Person) -> Path:
    """Ett ifyllt textfält (reportlab): /V = personnumret, /TU = verktygstips med namnet, och
    /DV = ett annat personnummer (lagt till med pypdf)."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.drawString(72, 770, "Exempelby kommun")
    c.drawString(72, 750, "Ansökan om färdtjänst")
    c.acroForm.textfield(name="Personnummer", tooltip=f"Sökande: {tips.namn}", value=varde.kort,
                         x=72, y=700, width=200, height=20)
    c.drawString(72, 60, FOT)
    c.showPage()
    c.save()
    skrivare = oppna(buf.getvalue())
    for falt in skrivare.root_object["/AcroForm"]["/Fields"]:
        falt.get_object()[n("/DV")] = t(standard.kort)
    return skriv(skrivare, sokvag)


def _filspec(skrivare: PdfWriter, namn: str, data: bytes, komprimera: bool) -> DictionaryObject:
    fil = strom(data, komprimera, **{"/Type": n("/EmbeddedFile")})
    return DictionaryObject({n("/Type"): n("/Filespec"), n("/F"): t(namn), n("/UF"): t(namn),
                             n("/EF"): DictionaryObject({n("/F"): skrivare._add_object(fil)})})


def bilagor(sokvag: Path, text: Person, i_zip: Person, i_pdf: Person, i_anteckning: Person) -> Path:
    """Fyra bilagor: en textfil, en zip med en textfil, en PDF (alla tre i /EmbeddedFiles,
    komprimerade) och en okomprimerad PDF i en /FileAttachment-anteckning. Den sista har ett eget
    %%EOF inne i en ström; det får inte tas för en tidigare version."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas.", "Signeringsloggen finns som bilaga."]))
    logg = f"Signeringslogg\r\nSignerat med e-legitimation: {text.namn}, {text.kort}\r\n".encode("utf-8")
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("underlag/intyg.txt", f"Intyg för {i_zip.namn}, personnummer {i_zip.kort}.\n")
    pdf = sida([f"Läkarintyg för {i_pdf.namn}, {i_pdf.kort}"])
    namn_och_filer = ArrayObject()
    for namn, data in [("arkiv.zip", zbuf.getvalue()), ("intyg.pdf", pdf), ("signeringslogg.txt", logg)]:
        namn_och_filer += [t(namn), skrivare._add_object(_filspec(skrivare, namn, data, komprimera=True))]
    skrivare.root_object[n("/Names")] = DictionaryObject(
        {n("/EmbeddedFiles"): skrivare._add_object(DictionaryObject({n("/Names"): namn_och_filer}))})
    kvitto = _filspec(skrivare, "kvitto.pdf", sida([f"Kvitto till {i_anteckning.namn}, {i_anteckning.kort}"]),
                      komprimera=False)
    anteckning = DictionaryObject({n("/Type"): n("/Annot"), n("/Subtype"): n("/FileAttachment"),
                                   n("/Rect"): ArrayObject([FloatObject(v) for v in (72, 600, 90, 620)]),
                                   n("/FS"): kvitto, n("/Contents"): t("Kvitto")})
    skrivare.pages[0][n("/Annots")] = ArrayObject([skrivare._add_object(anteckning)])
    return skriv(skrivare, sokvag)


def signerad(sokvag: Path, nyckelmapp: Path, p: Person) -> Path:
    """Signerad med pyHanko. Certifikatets subject har namnet (CN) och personnumret i
    serialNumber, som i svenska e-legitimationer. Certifikatet är självsignerat och bara för provet."""
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")         # pyHanko varnar för DSA när modulen läses in
        from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
        from pyhanko.sign import signers
    nu = dt.datetime.now(dt.timezone.utc)
    nyckel = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    subject = x509.Name([x509.NameAttribute(NameOID.COUNTRY_NAME, "SE"),
                         x509.NameAttribute(NameOID.SERIAL_NUMBER, p.pnr),
                         x509.NameAttribute(NameOID.COMMON_NAME, p.namn)])
    cert = (x509.CertificateBuilder().subject_name(subject).issuer_name(subject).public_key(nyckel.public_key())
            .serial_number(x509.random_serial_number()).not_valid_before(nu - dt.timedelta(days=1))
            .not_valid_after(nu + dt.timedelta(days=30)).sign(nyckel, hashes.SHA256()))
    nyckelfil, certfil = nyckelmapp / "nyckel.pem", nyckelmapp / "cert.pem"
    nyckelfil.write_bytes(nyckel.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
                                               serialization.NoEncryption()))
    certfil.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
    signerare = signers.SimpleSigner.load(str(nyckelfil), str(certfil))
    skrivare = IncrementalPdfFileWriter(io.BytesIO(sida(["Protokollet är justerat digitalt."])))
    metadata = signers.PdfSignatureMetadata(field_name="Signatur", reason="Justering", location="Exempelby")
    sokvag.write_bytes(signers.sign_pdf(skrivare, metadata, signer=signerare).getvalue())
    return sokvag


def tidigare_version(sokvag: Path, p: Person) -> Path:
    """Första versionen har uppgiften. En inkrementell uppdatering (pypdf) byter sidans innehåll
    mot en maskerad rad; den gamla versionen ligger kvar före det första %%EOF."""
    forsta = sida([f"Sökande: {p.namn}, {p.kort}", "Bostadsanpassningsbidrag beviljas."])
    skrivare = PdfWriter(PdfReader(io.BytesIO(forsta)), incremental=True)
    sidan = skrivare.pages[0]
    rader = ["Exempelby kommun", "Beslut KS 2026/41", "Sökande: [maskerat]", "Bostadsanpassningsbidrag beviljas.", FOT]
    innehall = b"BT /F1 11 Tf 18 TL 72 770 Td " + b" ".join(
        b"(" + r.encode("cp1252") + b") Tj T*" for r in rader) + b" ET"
    sidan[n("/Contents")] = skrivare._add_object(strom(innehall))
    return skriv(skrivare, sokvag)


def typsnitt_med_siffror(sokvag: Path, p: Person) -> Path:
    """Ett inbäddat TrueType-typsnitt (Vera, som följer med reportlab) vars binärdata råkar
    innehålla personnumret och namnet. Sidan själv har inga uppgifter."""
    vera = Path(reportlab.__file__).parent / "fonts" / "Vera.ttf"
    if "Vera" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("Vera", str(vera)))
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."], typsnitt="Vera"))
    for obj in skrivare._objects:
        if isinstance(obj, StreamObject) and "/Length1" in obj:
            data = obj.get_data() + f"\x00{p.pnr}\x00{p.kort}\x00{p.namn}\x00".encode("latin-1")
            obj.set_data(data)
            obj[n("/Length1")] = NumberObject(len(data))
    return skriv(skrivare, sokvag)


def aktivt_innehall(sokvag: Path) -> Path:
    """JavaScript när filen öppnas (/OpenAction) och länkar som startar ett program, skickar
    formulärdata, öppnar en annan fil och går till en extern adress. Programmet anges med en
    filspecifikation utan inbäddad fil (/EF), som pekar utanför filen."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skrivare.root_object[n("/OpenAction")] = skrivare._add_object(DictionaryObject(
        {n("/S"): n("/JavaScript"), n("/JS"): t("app.alert('Hej');")}))
    program = DictionaryObject({n("/Type"): n("/Filespec"), n("/F"): t("program.exe")})
    atgarder = [{n("/S"): n("/URI"), n("/URI"): t("https://example.com/kontroll")},
                {n("/S"): n("/Launch"), n("/F"): program},
                {n("/S"): n("/SubmitForm"), n("/F"): t("https://example.com/ta-emot")},
                {n("/S"): n("/GoToR"), n("/F"): t("annan.pdf"), n("/D"): ArrayObject([NumberObject(0), n("/Fit")])}]
    lankar = ArrayObject()
    for i, atgard in enumerate(atgarder):
        rect = ArrayObject([FloatObject(v) for v in (72, 500 - 30 * i, 200, 520 - 30 * i)])
        lankar.append(skrivare._add_object(DictionaryObject({n("/Type"): n("/Annot"), n("/Subtype"): n("/Link"),
                                                              n("/Rect"): rect, n("/A"): DictionaryObject(atgard)})))
    skrivare.pages[0][n("/Annots")] = lankar
    return skriv(skrivare, sokvag)


def lank(sokvag: Path, uri: str | None) -> Path:
    """En länk med /URI `uri`, eller (uri None) en länk till sidan själv (/GoTo)."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    if uri is None:
        atgard = {n("/S"): n("/GoTo"), n("/D"): ArrayObject([skrivare.pages[0].indirect_reference, n("/Fit")])}
    else:
        atgard = {n("/S"): n("/URI"), n("/URI"): t(uri)}
    skrivare.pages[0][n("/Annots")] = ArrayObject([skrivare._add_object(DictionaryObject({
        n("/Type"): n("/Annot"), n("/Subtype"): n("/Link"),
        n("/Rect"): ArrayObject([FloatObject(v) for v in (72, 500, 200, 520)]), n("/A"): DictionaryObject(atgard)}))])
    return skriv(skrivare, sokvag)


def krypterad(sokvag: Path, pa_sidan: Person, i_objekt: Person, struken: Person) -> Path:
    """AES-256 med bara ägarlösenord: filen öppnas utan lösenord, men strängar och strömmar är
    krypterade i filen. Uppgiften står på sidan, i ett objekt som inte nås från roten och i ett
    objekt som har strukits ur xref (posten märkt fri) men finns kvar i filen."""
    skrivare = oppna(sida([f"Sökande: {pa_sidan.namn}, {pa_sidan.kort}"]))
    skrivare._add_object(DictionaryObject({n("/Anteckning"): t(f"Sökande {i_objekt.namn} {i_objekt.kort}")}))
    nr = skrivare._add_object(DictionaryObject({n("/Anteckning"): t(f"Sökande {struken.namn} {struken.kort}")})).idnum
    skrivare.encrypt(user_password="", owner_password="agare", algorithm="AES-256")
    data = bytearray(skriv(skrivare, sokvag).read_bytes())
    # pypdf skriver en xref-tabell: raderna "xref" och "0 N", sedan 20 byte per objekt.
    xref = int(re.findall(rb"startxref\s+(\d+)", data)[-1])
    post = data.index(b"\n", data.index(b"\n", xref) + 1) + 1 + 20 * nr
    assert data[post:post + 20].endswith(b" n \n")
    data[post + 17:post + 18] = b"f"
    sokvag.write_bytes(bytes(data))
    return sokvag


def trasig_ordbok_i_xref(sokvag: Path, p: Person) -> Path:
    """En komprimerad ström som xref pekar på (men som inte nås från roten), vars ordbok saknar
    ">>". pypdf läser ordboken utan strömmen och utan fel. ">>" byts mot två blanksteg, så att
    alla byteplatser i xref står kvar."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    nr = skrivare._add_object(strom(f"BT /F1 11 Tf 72 700 Td ({p.namn} {p.kort}) Tj ET".encode("cp1252"))).idnum
    data = bytearray(skriv(skrivare, sokvag).read_bytes())
    start = data.index(b"\n%d 0 obj" % nr)
    slut = data.index(b">>", start, data.index(b"stream", start))
    data[slut:slut + 2] = b"  "
    sokvag.write_bytes(bytes(data))
    return sokvag


def xmp_och_foraldralos_bilaga(sokvag: Path, i_xmp: Person, i_bilaga: Person) -> Path:
    """XMP på sidan med bara /Subtype /XML (ingen /Type), och en föräldralös bifogad fil: en ström
    med bara MIME-typen i /Subtype (/text#2Fplain), som ingen filspecifikation pekar på."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    xmp = XMP.format(nyckelord=i_xmp.kort, skapare=i_xmp.namn).encode("utf-8")
    skrivare.pages[0][n("/Metadata")] = skrivare._add_object(strom(xmp, **{"/Subtype": n("/XML")}))
    skrivare._add_object(strom(f"Intyg för {i_bilaga.namn}, {i_bilaga.kort}".encode("utf-8"),
                               **{"/Subtype": n("/text/plain")}))
    return skriv(skrivare, sokvag)


def bilagor_utf16_och_trasig_zip(sokvag: Path, le: Person, be: Person, i_zip: Person) -> Path:
    """Bilagor i UTF-16LE och UTF-16BE utan BOM (som Windows-program ofta skriver), och en zip
    vars första post är trasig. Den andra posten, med uppgiften, ska läsas ändå."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("trasig.txt", "Det här är en post som går sönder. " * 20)
        z.writestr("intyg.txt", f"Intyg för {i_zip.namn}, personnummer {i_zip.kort}.\n")
    arkiv = bytearray(zbuf.getvalue())
    forsta = 30 + len("trasig.txt")                  # den första postens data börjar efter dess huvud
    arkiv[forsta:forsta + 8] = b"\xff" * 8
    filer = [("logg_le.txt", f"Signerat av {le.namn}, {le.kort}".encode("utf-16-le")),
             ("logg_be.txt", f"Signerat av {be.namn}, {be.kort}".encode("utf-16-be")),
             ("arkiv.zip", bytes(arkiv))]
    namn_och_filer = ArrayObject()
    for namn, data in filer:
        namn_och_filer += [t(namn), skrivare._add_object(_filspec(skrivare, namn, data, komprimera=True))]
    skrivare.root_object[n("/Names")] = DictionaryObject(
        {n("/EmbeddedFiles"): skrivare._add_object(DictionaryObject({n("/Names"): namn_och_filer}))})
    return skriv(skrivare, sokvag)


def raa_block_i_slutet(sokvag: Path, okomprimerad: Person, typsnitt: Person, icc: Person, kapad: Person,
                       magi: Person) -> Path:
    """Block efter %%EOF som pypdf inte kan tolka (ordboken saknar ">>"): en okomprimerad
    innehållsström; ett CFF-typsnitt (/Subtype /Type1C), en ICC-profil (/N 3) och ett TrueType-
    typsnitt som bara känns igen på sin början, vars data råkar innehålla uppgifter; och sist en
    kapad ström vars uppgift ligger långt in (efter 20 kB)."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skriv(skrivare, sokvag)
    ren_text = f"BT /F1 11 Tf 72 700 Td ({okomprimerad.namn} {okomprimerad.kort}) Tj ET".encode("cp1252")
    slump = random.Random(7)
    fyllnad = "".join(f"({slump.getrandbits(64):016x}) Tj\n" for _ in range(2000))
    lang = zlib.compress(f"BT /F1 11 Tf {fyllnad}({kapad.namn} {kapad.kort}) Tj {fyllnad[:3000]} ET".encode("cp1252"))
    with open(sokvag, "ab") as f:
        f.write(b"\n95 0 obj\n<< /Length %d\nstream\n" % len(ren_text) + ren_text + b"\nendstream\nendobj\n")
        for nr, extra, p, borjan in [(96, b"/Subtype /Type1C", typsnitt, b""), (97, b"/N 3", icc, b""),
                                     (94, b"", magi, b"\x00\x01\x00\x00")]:
            data = zlib.compress(borjan + f"\x00{p.pnr}\x00{p.namn}\x00".encode("latin-1"))
            f.write(b"%d 0 obj\n<< /Length %d /Filter /FlateDecode %s\nstream\n" % (nr, len(data), extra)
                    + data + b"\nendstream\nendobj\n")
        f.write(b"98 0 obj\n<< /Length 999999 /Filter /FlateDecode >>\nstream\n" + lang[:-200])
    return sokvag


def med_id(sokvag: Path, p: Person) -> Path:
    """Filens id (/ID i trailern) innehåller personnumrets siffror, som ett id ibland råkar göra."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skrivare._file_identifiers = ArrayObject([ByteStringObject(p.pnr.encode() + b"0000")] * 2)
    return skriv(skrivare, sokvag)


def ren(sokvag: Path) -> Path:
    """En vanlig sida utan uppgifter, länkar eller JavaScript."""
    sokvag.write_bytes(sida(["Bostadsanpassningsbidrag beviljas."]))
    return sokvag


def trasig_signatur(sokvag: Path) -> Path:
    """Ett signaturfält vars /Contents inte är någon CMS-struktur, bara skräp."""
    skrivare = oppna(sida(["Bostadsanpassningsbidrag beviljas."]))
    skrivare._add_object(DictionaryObject({n("/Type"): n("/Sig"), n("/Filter"): n("/Adobe.PPKLite"),
                                           n("/ByteRange"): ArrayObject([NumberObject(0)] * 4),
                                           n("/Contents"): ByteStringObject(b"\x30\x82\xff\xff skr\xe4p")}))
    return skriv(skrivare, sokvag)


def som_hex(sida_: bytes) -> PdfWriter:
    """Sidan med texten som hexsträngar (<536f...> Tj), som i filer från Word och webbläsare (där står
    glyfnummer): uppgiften står inte läsbart i innehållets byte."""
    skrivare = oppna(sida_)
    s = skrivare.pages[0]
    innehall = ContentStream(s.get_contents(), skrivare)
    for operander, operator in innehall.operations:
        if operator == b"Tj":
            operander[0] = ByteStringObject(operander[0].get_original_bytes())
    s.replace_contents(innehall)
    return skrivare


def gammalt_innehall(sokvag: Path, p: Person, resurserna_kvar: bool) -> Path:
    """Sidan omritad som en bild (här bara en grå ruta), men den gamla innehållsströmmen med uppgiften
    ligger kvar i filen utan att någon sida pekar på den, som när en lösning byter sidans /Contents
    och /Resources och sparar utan att städa. Med `resurserna_kvar` ligger också sidans gamla
    resurser kvar som ett eget objekt; annars finns bara typsnittet kvar."""
    skrivare = som_hex(sida([f"Sökande: {p.namn}, {p.kort}"]))
    s = skrivare.pages[0]
    gammalt = s[n("/Contents")]
    resurser = s[n("/Resources")]
    ny = DecodedStreamObject()
    ny.set_data(b"q 0.5 g 0 0 595 842 re f Q")
    s[n("/Contents")] = skrivare._add_object(ny)
    s[n("/Resources")] = DictionaryObject()
    skrivare._add_object(gammalt if isinstance(gammalt, StreamObject) else gammalt.get_object())
    if resurserna_kvar:
        skrivare._add_object(DictionaryObject(resurser))
    return skriv(skrivare, sokvag)


def innehall_utan_typsnitt(sokvag: Path) -> Path:
    """En innehållsström som ingen sida visar, med ett typsnittsnamn som inget typsnitt i filen har."""
    skrivare = PdfWriter()
    skrivare.add_blank_page(595, 842)
    skrivare._add_object(strom(b"BT /F9 11 Tf 72 770 Td <536f6b616e6465> Tj ET"))
    return skriv(skrivare, sokvag)


def pdf_med_bilaga(namn: str, data: bytes, rader=("Handlingar i ärendet.",)) -> bytes:
    """En PDF-fil (en sida) med en bifogad fil, komprimerad som de flesta program gör."""
    skrivare = oppna(sida(list(rader)))
    skrivare.add_attachment(namn, data)
    for i, o in enumerate(skrivare._objects):
        if isinstance(o, StreamObject) and o.get("/Type") == "/EmbeddedFile" and "/Filter" not in o:
            komprimerad = o.flate_encode()
            komprimerad.update({k: v for k, v in o.items() if k not in ("/Filter", "/Length")})
            skrivare._objects[i] = komprimerad
    buf = io.BytesIO()
    skrivare.write(buf)
    return buf.getvalue()


def docx_med_text(text: str) -> bytes:
    """Ett litet Word-dokument (zip) med texten i brödtexten."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/'
                                        f'2006/main"><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>')
    return buf.getvalue()


def bilaga_i_bilaga(sokvag: Path, tre_led: Person, zip_docx: Person, ole: Person) -> Path:
    """Bilagor i flera led, alla komprimerade: en PDF i en PDF i en PDF, en zip-fil med ett Word-dokument
    och ett OLE-paket (ett okänt binärt huvud) med en PDF inuti."""
    inre = pdf_med_bilaga("logg.pdf", sida([f"Signerat av {tre_led.namn}, {tre_led.kort}"]))
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("handlingar/yttrande.docx", docx_med_text(f"Personnummer: {zip_docx.kort}"))
    paket = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(2000) + sida([f"Intyg för {ole.namn}, {ole.kort}"])
    skrivare = PdfWriter(clone_from=PdfReader(io.BytesIO(pdf_med_bilaga("akt.pdf", pdf_med_bilaga("handlingar.pdf", inre)))))
    skrivare.add_attachment("handlingar.zip", zbuf.getvalue())
    skrivare.add_attachment("objekt.bin", paket)
    return skriv(skrivare, sokvag)


def bilaga_i_for_manga_led(sokvag: Path, p: Person, led: int) -> Path:
    """En PDF i en PDF i ... `led` steg ner, med uppgiften i den innersta."""
    data = sida([f"Signerat av {p.namn}, {p.kort}"])
    for i in range(led):
        data = pdf_med_bilaga(f"led{i}.pdf", data)
    sokvag.write_bytes(data)
    return sokvag


def bilder_med_metadata(sokvag: Path, foto: bytes, i_jp2: Person) -> Path:
    """En sida med ett foto i JPEG, lagt in som det är (/DCTDecode, med fotots EXIF), som Words "Spara som
    PDF" gör, och en bild i JPEG 2000 (/JPXDecode) vars XML-ruta har personnumret i `i_jp2`."""
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (32, 24), (90, 120, 150)).save(buf, "JPEG2000")
    jp2, xml = buf.getvalue(), f"<x:xmpmeta><dc:creator>{i_jp2.kort}</dc:creator></x:xmpmeta>".encode()
    ruta = (8 + len(xml)).to_bytes(4, "big") + b"xml " + xml
    jp2 = jp2[:jp2.find(b"jp2c") - 4] + ruta + jp2[jp2.find(b"jp2c") - 4:]
    skrivare = oppna(sida(["Platsen har besökts."]))
    bilder = DictionaryObject()
    for namn, data, filter_ in (("/Foto", foto, "/DCTDecode"), ("/Jp2", jp2, "/JPXDecode")):
        bredd, hojd = Image.open(io.BytesIO(data)).size
        bilder[n(namn)] = skrivare._add_object(strom(data, False, **{
            "/Type": n("/XObject"), "/Subtype": n("/Image"), "/Width": NumberObject(bredd),
            "/Height": NumberObject(hojd), "/ColorSpace": n("/DeviceRGB"), "/BitsPerComponent": NumberObject(8),
            "/Filter": n(filter_)}))
    s = skrivare.pages[0]
    s[n("/Resources")][n("/XObject")] = bilder
    tillagg = strom(b"q 200 0 0 150 72 400 cm /Foto Do Q q 64 0 0 48 300 400 cm /Jp2 Do Q", False)
    s[n("/Contents")] = ArrayObject([s.raw_get("/Contents"), skrivare._add_object(tillagg)])
    return skriv(skrivare, sokvag)
