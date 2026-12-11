"""Små Word-dokument för proven av kontrollens Word-bärare (test_docx_barare.py).

Ett dokument per bärare, byggt med zipfile och lxml: varje XML-del skrivs som text och tolkas med
lxml innan den läggs i paketet, så att ett skrivfel i ett prov syns direkt. Varje dokument har
kommunens namn och fotraden i brödtexten, och uppgiften bara där bäraren säger.

Allt är påhittat. Personnumren är Skatteverkets testpersonnummer (samma som i bygg/varden.py).
GPS-positionen ligger i havet, så att den inte pekar ut något hus.
"""
from __future__ import annotations

import base64
import io
import struct
import sys
import zipfile
import zlib
from pathlib import Path
from xml.sax.saxutils import escape

import reportlab
from lxml import etree
from PIL import Image, ImageDraw, ImageFont

from fixturer_pdf import Person
from provfiler import FOT

NAMNRYMDER = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
}
XMLNS = " ".join(f'xmlns:{p}="{u}"' for p, u in NAMNRYMDER.items())
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
VERA = Path(reportlab.__file__).parent / "fonts" / "Vera.ttf"
GPS_TEXT = "57.012345, 11.701234"     # i decimalgrader; i EXIF 57° 0' 44,442" N, 11° 42' 4,4424" E (havet)


# ---------------------------------------------------------------------------
# Grunden
# ---------------------------------------------------------------------------

def k(text: str, rpr: str = "", tagg: str = "w:t") -> str:
    """En körning (w:r) med texten, och körningens egenskaper (w:rPr) om de ges."""
    egenskaper = f"<w:rPr>{rpr}</w:rPr>" if rpr else ""
    return f'<w:r>{egenskaper}<{tagg} xml:space="preserve">{escape(text)}</{tagg}></w:r>'


def p(*korningar: str) -> str:
    """Ett stycke (w:p) med körningarna."""
    return "<w:p>" + "".join(korningar) + "</w:p>"


def del_xml(rot: str, innehall: str) -> str:
    """En XML-del i WordprocessingML: `rot` (t.ex. "w:hdr") med alla namnrymder."""
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><{rot} {XMLNS}>{innehall}</{rot}>'


def rels(*relationer: tuple[str, str, str, bool]) -> str:
    """En .rels-del: (id, typ, mål, extern) per relation."""
    rader = "".join(f'<Relationship Id="{i}" Type="{REL}{typ}" Target="{escape(mal)}"'
                    + (' TargetMode="External"' if extern else "") + "/>" for i, typ, mal, extern in relationer)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rader}</Relationships>')


def docx(sokvag: Path, kropp: str = "", delar: dict[str, str | bytes] | None = None) -> Path:
    """Ett Word-dokument med kommunens namn, `kropp` (stycken) och fotraden i brödtexten, och fler
    delar i paketet. En del som är text är XML och tolkas med lxml först."""
    alla = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8"?><Types '
                               'xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                               '<Default Extension="xml" ContentType="application/xml"/></Types>',
        "_rels/.rels": rels(("rId1", "officeDocument", "word/document.xml", False)),
        "word/document.xml": del_xml("w:document", f"<w:body>{p(k('Exempelby kommun'))}{kropp}{p(k(FOT))}</w:body>"),
        **(delar or {}),
    }
    with zipfile.ZipFile(sokvag, "w", zipfile.ZIP_DEFLATED) as paket:
        for namn, data in alla.items():
            if isinstance(data, str):
                etree.fromstring(data.encode("utf-8"))      # ett skrivfel i provet syns här
                data = data.encode("utf-8")
            paket.writestr(namn, data)
    return sokvag


def png(bild: Image.Image) -> bytes:
    buf = io.BytesIO()
    bild.save(buf, "PNG")
    return buf.getvalue()


def skarmdump(p_: Person) -> Image.Image:
    """En bild med personnumret i 36 punkters text (som en skärmdump ur ett ärendesystem)."""
    bild = Image.new("L", (900, 200), 255)
    ImageDraw.Draw(bild).text((40, 70), f"Sökande: {p_.kort}", font=ImageFont.truetype(str(VERA), 36), fill=0)
    return bild


# ---------------------------------------------------------------------------
# En byggare per bärare
# ---------------------------------------------------------------------------

def delad_pa_korningar(sokvag: Path, brod: Person, fotnot: Person, kommentar: Person) -> Path:
    """Namnet och personnumret delade på tre körningar med olika formatering, i brödtexten, i en
    fotnot och i en kommentar: "Annika Lind" + "qvist, 790921-" + "23" + "88"."""
    def delad(x: Person) -> str:
        namn = x.namn
        return p(k("Sökande: " + namn[:-4]), k(namn[-4:] + ", " + x.kort[:7], "<w:b/>"),
                 '<w:proofErr w:type="spellStart"/>', k(x.kort[7:9], "<w:i/>"), k(x.kort[9:]))
    return docx(sokvag, delad(brod), {
        "word/footnotes.xml": del_xml("w:footnotes", f'<w:footnote w:id="1">{delad(fotnot)}</w:footnote>'),
        "word/comments.xml": del_xml("w:comments", f'<w:comment w:id="0" w:author="Thomas Berglund">'
                                                   f'{delad(kommentar)}</w:comment>'),
    })


def sparad_borttagning(sokvag: Path, borttagen: Person, flyttad: Person) -> Path:
    """En spårad borttagning (w:del med w:delText) och en spårad flytt (w:moveFrom med w:t)."""
    return docx(sokvag, p(k("Sökande: "), f'<w:del w:id="1" w:author="Thomas Berglund">'
                          f'{k(borttagen.namn + ", " + borttagen.kort, tagg="w:delText")}</w:del>')
                + p(f'<w:moveFrom w:id="2" w:author="Thomas Berglund">{k(flyttad.namn + " " + flyttad.kort)}</w:moveFrom>'))


def kommentar(sokvag: Path, i_texten: Person, forfattare: Person) -> Path:
    """En kommentar som nämner en person, och en kommentar vars författare (w:author, people.xml)
    är en annan."""
    return docx(sokvag, p(k("Beslutet gäller badrummet.")), {
        "word/comments.xml": del_xml("w:comments", '<w:comment w:id="0" w:author="Thomas Berglund">'
                                                   f'{p(k("Ring " + i_texten.namn + " om " + i_texten.kort))}</w:comment>'
                                                   f'<w:comment w:id="1" w:author="{forfattare.namn}">'
                                                   f'{p(k("Klart."))}</w:comment>'),
        "word/people.xml": del_xml("w15:people", f'<w15:person w15:author="{forfattare.namn}"/>'),
    })


def sidhuvud_och_fotnot(sokvag: Path, sidhuvud: Person, sidfot: Person, fotnot: Person, slutnot: Person) -> Path:
    return docx(sokvag, p(k("Beslutet gäller badrummet.")), {
        "word/header1.xml": del_xml("w:hdr", p(k("Ärende: " + sidhuvud.namn))),
        "word/footer2.xml": del_xml("w:ftr", p(k("Sökande " + sidfot.kort))),
        "word/footnotes.xml": del_xml("w:footnotes", f'<w:footnote w:id="1">{p(k("Adress hos " + fotnot.namn))}</w:footnote>'),
        "word/endnotes.xml": del_xml("w:endnotes", f'<w:endnote w:id="1">{p(k(slutnot.kort))}</w:endnote>'),
    })


def dold_text(sokvag: Path, dold: Person, inte_dold: Person) -> Path:
    """Personnumret i en körning med w:vanish (dold text, eget stycke), och ett namn i en körning
    med w:vanish w:val="0" (inte dold)."""
    return docx(sokvag, p(k(dold.kort, "<w:vanish/>"))
                + p(k("Sökande: " + inte_dold.namn, '<w:vanish w:val="0"/>')))


def egenskaper_och_custom(sokvag: Path, forfattare: Person, klient: Person) -> Path:
    cp = ('xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
          'xmlns:dc="http://purl.org/dc/elements/1.1/"')
    vt = 'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"'
    return docx(sokvag, p(k("Beslutet gäller badrummet.")), {
        "docProps/core.xml": f"<cp:coreProperties {cp}><dc:creator>{forfattare.namn}</dc:creator>"
                             f"<cp:lastModifiedBy>Thomas Berglund</cp:lastModifiedBy></cp:coreProperties>",
        "docProps/app.xml": '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/'
                            'extended-properties"><Company>Exempelby kommun</Company></Properties>',
        "docProps/custom.xml": f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/'
                               f'custom-properties" {vt}><property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" '
                               f'pid="2" name="Klient"><vt:lpwstr>{klient.namn} {klient.kort}</vt:lpwstr></property>'
                               f'</Properties>',
    })


def customxml_och_falt(sokvag: Path, i_customxml: Person, faltresultat: Person, faltkod: Person,
                       bunden: Person) -> Path:
    """Ett ärendesystems data i customXml/item1.xml; ett DOCPROPERTY-fält vars resultat är ett
    personnummer; en fältkod som själv bär ett personnummer (utan synligt resultat); och en
    innehållskontroll bunden till customXml med ett namn."""
    faltet = (p(k("Personnummer: "), '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
                k(" DOCPROPERTY Personnummer ", tagg="w:instrText"), '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
                k(faltresultat.kort), '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
              + p('<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
                  k(f' QUOTE "{faltkod.kort}" ', tagg="w:instrText"), '<w:r><w:fldChar w:fldCharType="end"/></w:r>'))
    bindning = ('<w:sdt><w:sdtPr><w:alias w:val="Sökande"/><w:dataBinding w:xpath="/arende/sokande" '
                'w:storeItemID="{11111111-2222-3333-4444-555555555555}"/></w:sdtPr>'
                f'<w:sdtContent>{p(k(bunden.namn))}</w:sdtContent></w:sdt>')
    return docx(sokvag, faltet + bindning, {
        "customXml/item1.xml": f"<arende><sokande>{bunden.namn}</sokande><pnr>{i_customxml.pnr}</pnr></arende>",
    })


def alt_text(sokvag: Path, beskrivning: Person, titel: Person) -> Path:
    """En bild i brödtexten vars alternativtext (wp:docPr descr och title) nämner personerna."""
    bild = (f'<w:r><w:drawing><wp:inline><wp:extent cx="900000" cy="600000"/>'
            f'<wp:docPr id="1" name="Bild 1" descr="Foto på {beskrivning.namn}" title="{titel.namn}"/>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="bild.png"/><pic:cNvPicPr/></pic:nvPicPr>'
            '<pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic>'
            "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>")
    return docx(sokvag, p(bild), {
        "word/_rels/document.xml.rels": rels(("rId1", "image", "media/image1.png", False)),
        "word/media/image1.png": png(Image.new("L", (30, 20), 200)),
    })


def exif_gps(sokvag: Path, fotograf: Person, syd_vast: bool = False) -> Path:
    """Ett foto (JPEG) med EXIF: Artist = namnet och en GPS-position (se GPS_TEXT), på norra och
    östra halvklotet eller med `syd_vast` på södra och västra (i havet också där)."""
    exif = Image.Exif()
    exif[0x013B] = fotograf.namn                                   # Artist
    gps = exif.get_ifd(0x8825)
    gps.update({1: "S" if syd_vast else "N", 2: (57.0, 0.0, 44.442), 3: "W" if syd_vast else "E",
                4: (11.0, 42.0, 4.4424)})
    buf = io.BytesIO()
    Image.new("RGB", (60, 40), (90, 120, 160)).save(buf, "JPEG", exif=exif)
    return docx(sokvag, p(k("Foto från hembesöket:")), {"word/media/image1.jpeg": buf.getvalue()})


def inbaddad_arbetsbok(sokvag: Path, i_arbetsbok: Person, i_ole: Person) -> Path:
    """En inbäddad Excel-arbetsbok (en zip med xl/sharedStrings.xml, namnet delat på två körningar)
    och ett inbäddat OLE-objekt (binärt, texten i UTF-16LE)."""
    arbetsbok = io.BytesIO()
    with zipfile.ZipFile(arbetsbok, "w", zipfile.ZIP_DEFLATED) as zip_:
        zip_.writestr("xl/sharedStrings.xml", '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                                              f'<si><r><t>{i_arbetsbok.namn[:5]}</t></r><r><t>{i_arbetsbok.namn[5:]}</t>'
                                              f'</r></si><si><t>{i_arbetsbok.pnr}</t></si></sst>')
    ole = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(200) + f"Sökande {i_ole.kort}".encode("utf-16-le") + bytes(64)
    return docx(sokvag, p(k("Underlag:")), {"word/embeddings/Microsoft_Excel_Worksheet.xlsx": arbetsbok.getvalue(),
                                           "word/embeddings/oleObject1.bin": ole})


def aktivt(sokvag: Path, mall: str | None = None, makro: bool = False, lank: bool = False, dde: bool = False) -> Path:
    """Ett dokument med aktivt innehåll: en mall (attachedTemplate) på `mall`, ett makro
    (word/vbaProject.bin), en extern länk och ett DDE-fält, var för sig."""
    kropp = p(k("Beslutet gäller badrummet."))
    delar: dict[str, str | bytes] = {}
    if mall is not None:
        delar["word/settings.xml"] = del_xml("w:settings", '<w:attachedTemplate r:id="rId1"/>')
        delar["word/_rels/settings.xml.rels"] = rels(("rId1", "attachedTemplate", mall, True))
    if makro:
        delar["word/vbaProject.bin"] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(100)
    if lank:
        kropp += p('<w:hyperlink r:id="rId9">' + k("Mer information") + "</w:hyperlink>")
        delar["word/_rels/document.xml.rels"] = rels(("rId9", "hyperlink", "https://www.example.com/x", True))
    if dde:
        kropp += p('<w:r><w:fldChar w:fldCharType="begin"/></w:r>', k(" DDE", tagg="w:instrText"),
                   k('AUTO c:\\\\windows\\\\system32\\\\cmd.exe "/c calc" ', tagg="w:instrText"),
                   '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    return docx(sokvag, kropp, delar)


def ovriga_delar(sokvag: Path, variabel: Person, epost: str, byggsten: Person, binar: Person) -> Path:
    """Uppgifter i delar utan egen bärare: en dokumentvariabel (word/settings.xml), en e-postlänk
    (målet i word/_rels/document.xml.rels), en byggsten (word/glossary/document.xml, namnet delat
    på två körningar) och en okänd binär del, som varken är XML eller en bild."""
    byggstenen = p(k(byggsten.namn[:4]), k(byggsten.namn[4:]))
    return docx(sokvag, p('<w:hyperlink r:id="rId9">' + k("Skriv till handläggaren") + "</w:hyperlink>"), {
        "word/settings.xml": del_xml("w:settings", f'<w:docVars><w:docVar w:name="Sokande" '
                                                   f'w:val="{variabel.namn} {variabel.kort}"/></w:docVars>'),
        "word/_rels/document.xml.rels": rels(("rId9", "hyperlink", f"mailto:{epost}", True)),
        "word/glossary/document.xml": del_xml("w:glossaryDocument", "<w:docParts><w:docPart><w:docPartBody>"
                                                                    f"{byggstenen}</w:docPartBody></w:docPart></w:docParts>"),
        "word/okand.bin": b"\x00\x01\x02" + f"Sökande {binar.kort}".encode("utf-8") + bytes(16),
    })


def bilder_i_delar(sokvag: Path, delar: dict[str, Person], annat: dict[str, bytes] | None = None) -> Path:
    """En skärmdump med personnumret i varje del (namn → person), som JPEG när namnet slutar på
    .jpeg och annars som PNG: delens namn avgör inte om den är en bild. `annat` är fler delar."""
    bilder = {}
    for namn, person in delar.items():
        buf = io.BytesIO()
        skarmdump(person).save(buf, "JPEG" if namn.endswith(".jpeg") else "PNG")
        bilder[namn] = buf.getvalue()
    return docx(sokvag, p(k("Skärmdump ur ärendesystemet:")), {**bilder, **(annat or {})})


# ---------------------------------------------------------------------------
# Fler ställen i Word där en uppgift kan finnas kvar
# ---------------------------------------------------------------------------

def text_utanfor_korningar(sokvag: Path, formel: Person, dold: Person, borttagen: Person) -> Path:
    """Text som inte står i en vanlig körning, och uppgifter som är delade mellan synlig text och
    dold eller borttagen text i samma stycke: personnumret i en formel (Office Math, m:t), namnet
    synligt till "Lennart Axe" och resten dolt ("lsson"), och personnumret synligt till "551108-"
    med resten som en spårad borttagning ("2660")."""
    return docx(sokvag, p(k("Beräkning: "), f"<m:oMath><m:r><m:t>{formel.kort}</m:t></m:r></m:oMath>")
                + p(k("Sökande: " + dold.namn[:-5]), k(dold.namn[-5:], "<w:vanish/>"))
                + p(k("Personnummer: " + borttagen.kort[:7]),
                    f'<w:del w:id="1" w:author="Thomas Berglund">{k(borttagen.kort[7:], tagg="w:delText")}</w:del>'))


def text_i_bildfiler(sokvag: Path, i_png: Person, efter_jpeg: Person) -> Path:
    """En PNG-bild med ett eget block (prVt, som inget program visar) och en JPEG-bild med text
    efter bildens slut (FFD9). Pillow öppnar båda som bilder, och texten står inte i bildernas
    metadata."""
    data = f"Sökande {i_png.kort}".encode("utf-8")
    block = struct.pack(">I", len(data)) + b"prVt" + data + struct.pack(">I", zlib.crc32(b"prVt" + data))
    bild = png(Image.new("L", (40, 20), 255))
    jpeg = io.BytesIO()
    Image.new("RGB", (40, 20), (200, 200, 200)).save(jpeg, "JPEG")
    return docx(sokvag, p(k("Bilder från hembesöket:")), {
        "word/media/image1.png": bild[:-12] + block + bild[-12:],          # före IEND, de sista 12 byten
        "word/media/image2.jpeg": jpeg.getvalue() + f"Sökande {efter_jpeg.kort}".encode("utf-8")})


def vattenstampel(sokvag: Path, p_: Person) -> Path:
    """En vattenstämpel i sidhuvudet (VML, v:textpath/@string), som Word visar på varje sida."""
    stampel = f'<w:r><w:pict><v:shape><v:textpath string="Utkast {p_.namn}"/></v:shape></w:pict></w:r>'
    return docx(sokvag, p(k("Beslutet gäller badrummet.")), {"word/header1.xml": del_xml("w:hdr", p(stampel))})


def textruta_och_faltkod(sokvag: Path, i_textruta: Person, i_borttagen_kod: Person) -> Path:
    """Ett namn i en textruta (ett stycke i ett stycke: VML v:textbox med w:txbxContent) och ett
    personnummer i en borttagen fältkod (w:del med w:delInstrText)."""
    textruta = (f"<w:r><w:pict><v:shape><v:textbox><w:txbxContent>{p(k(i_textruta.namn))}</w:txbxContent>"
                "</v:textbox></v:shape></w:pict></w:r>")
    faltkod = (f'<w:del w:id="1" w:author="Thomas Berglund"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
               f'{k(" QUOTE " + i_borttagen_kod.kort + " ", tagg="w:delInstrText")}'
               '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>')
    return docx(sokvag, p(k("Sökande: "), textruta, k(" beviljas.")) + p(faltkod))


def emf_med_text(text: str) -> bytes:
    """En EMF-bild (vektorbild) med texten, ritad av Windows (GDI). Bara i Windows."""
    import ctypes
    from ctypes import wintypes
    gdi = ctypes.windll.gdi32
    gdi.CreateEnhMetaFileW.restype = wintypes.HDC
    gdi.CreateEnhMetaFileW.argtypes = [wintypes.HDC, wintypes.LPCWSTR, ctypes.POINTER(wintypes.RECT), wintypes.LPCWSTR]
    gdi.CreateFontW.restype = gdi.CloseEnhMetaFile.restype = wintypes.HANDLE
    gdi.CloseEnhMetaFile.argtypes = [wintypes.HDC]
    gdi.GetEnhMetaFileBits.argtypes = [wintypes.HANDLE, wintypes.UINT, ctypes.c_void_p]
    gdi.DeleteEnhMetaFile.argtypes = gdi.DeleteObject.argtypes = [wintypes.HANDLE]
    gdi.SelectObject.argtypes = [wintypes.HDC, wintypes.HANDLE]
    gdi.TextOutW.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int, wintypes.LPCWSTR, ctypes.c_int]
    ram = wintypes.RECT(0, 0, 24000, 3000)                         # 240 x 30 mm (i 0,01 mm)
    dc = gdi.CreateEnhMetaFileW(None, None, ctypes.byref(ram), None)
    typsnitt = gdi.CreateFontW(-60, 0, 0, 0, 400, 0, 0, 0, 0, 0, 0, 0, 0, "Arial")
    gdi.SelectObject(dc, typsnitt)
    gdi.TextOutW(dc, 20, 30, text, len(text))
    emf = gdi.CloseEnhMetaFile(dc)
    gdi.DeleteObject(typsnitt)
    buf = ctypes.create_string_buffer(gdi.GetEnhMetaFileBits(emf, 0, None))
    gdi.GetEnhMetaFileBits(emf, len(buf), buf)
    gdi.DeleteEnhMetaFile(emf)
    return buf.raw


def emf_utan_text(bredd: int = 400, hojd: int = 60) -> bytes:
    """En tom EMF-bild: bara huvudet (EMR_HEADER) och slutet (EMR_EOF), utan text i byten, som en bild
    där texten är ritad som kurvor. Pillow känner igen den på alla system, men bara Windows kan rita den.
    Ramen är i 0,01 mm (254 dpi)."""
    huvud = struct.pack("<2I4i4i", 1, 88, 0, 0, bredd, hojd, 0, 0, bredd * 10, hojd * 10) + b" EMF"
    huvud += struct.pack("<3I2H3I4I", 0x10000, 108, 2, 1, 0, 0, 0, 0, 1920, 1080, 508, 286)
    return huvud + struct.pack("<5I", 14, 20, 0, 16, 20)


def ar_windows() -> bool:
    return sys.platform == "win32"


def altchunk(sokvag: Path, format_: str, p_: Person, dolt: bool = False, referenser: bool = False) -> Path:
    """Stycket med uppgiften ligger i en altChunk-del, som Word fogar in i dokumentet när det öppnas (så
    gör dokumentgenerering och ärendesystem). `format_`: "docx" (ett eget Word-dokument), "html" (med
    teckenreferenser, &#79;...), "mht" (HTML i base64) eller "rtf" (med hexkoder för å, ä, ö). `dolt`
    (html och mht): uppgiften står bara där Word inte visar den, i ett meta-fält, en mailto-länk, en
    alt-text och en kommentar; med `referenser` skrivna som teckenreferenser (&#75;&#101;...)."""
    rad = f"Klagande: {p_.namn}, {p_.kort}"
    kropp = f"<html><body><p>{rad}</p></body></html>"
    if dolt:
        def kod(s: str) -> str:
            return "".join(f"&#{ord(c)};" for c in s) if referenser else s
        kropp = (f'<html><head><meta name="author" content="{kod(p_.namn)}"></head><body><p><a href="mailto:'
                 f'{kod(p_.kort)}@exempelby.se">Kontakt</a> <img src="x.png" alt="{kod(p_.kort)}"></p>'
                 f'<!-- {kod(rad)} --></body></html>')
    if format_ == "docx":
        buf = io.BytesIO()
        docx(buf, p(k(rad)))
        namn, data = "afchunk1.docx", buf.getvalue()
    elif format_ == "html" and dolt:
        namn, data = "afchunk1.htm", kropp.encode()
    elif format_ == "html":
        namn, data = "afchunk1.htm", ("<html><body><p>" + "".join(f"&#{ord(c)};" for c in rad) + "</p></body></html>").encode()
    elif format_ == "mht":
        html = base64.encodebytes(kropp.encode()).decode()
        namn, data = "afchunk1.mht", ('MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="GRANS"\r\n\r\n'
                                      '--GRANS\r\nContent-Type: text/html; charset="utf-8"\r\nContent-Transfer-Encoding: '
                                      f'base64\r\n\r\n{html}\r\n--GRANS--\r\n').encode("ascii")
    else:
        kodad = "".join(c if ord(c) < 128 else "\\'" + f"{ord(c.encode('cp1252')):02x}" for c in rad)
        namn, data = "afchunk1.rtf", ("{\\rtf1\\ansi\\deff0 {\\fonttbl {\\f0 Arial;}}\\f0\\fs22 " + kodad + "\\par}").encode()
    relationer = rels(("rIdAlt1", "aFChunk", namn, False))
    return docx(sokvag, '<w:altChunk r:id="rIdAlt1"/>', {f"word/{namn}": data, "word/_rels/document.xml.rels": relationer})


def ole_med_pdf(sokvag: Path, pdf: bytes) -> Path:
    """Ett inbäddat objekt (Infoga, Objekt, Skapa från fil): ett OLE-paket med en PDF-fil inuti."""
    return docx(sokvag, p(k("Underlag:")),
                {"word/embeddings/oleObject1.bin": b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(2000) + pdf})
