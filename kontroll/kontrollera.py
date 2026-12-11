#!/usr/bin/env python3
"""Kontroll av maskerade PDF- och Word-filer.

Del av paketet "Testfiler för maskering av PDF och Word". MIT-licens, se LICENSE i paketet.

Skriptet letar efter påhittade uppgifter (personnummer, namn, adresser, telefonnummer och
e-postadresser) i de filer som en maskeringslösning har lämnat, och redovisar för varje fall om
uppgiften syns, finns kvar men är dold, finns kvar till en del eller är borta.

    python kontrollera.py MAPP [MAPP ...] [--facit F] [--original O] [--ut DIR]
                          [--tesseract EXE] [--tessdata DIR] [--varden FIL]

* MAPP: en mapp med utfiler. En utfil knyts till ett fall med numret först i filnamnet
  (01_maskerad.pdf, 01.pdf, 01 svar.docx). Formatet får skilja sig från originalets.
* Originalen (--original, standard ../original) kontrolleras alltid först. Det är den positiva
  kontrollen: en uppgift som kontrollen inte hittar i originalet blir "omätt" i alla kolumner,
  eftersom kontrollen då inte kan säga något om den.
* Facit (--facit, standard facit.json bredvid skriptet) säger vilka uppgifter varje fall har.
* --varden FIL: egna sökord i stället för facit, ett per rad. Sökorden skrivs aldrig ut, bara
  deras radnummer i filen ("sökord 3" = rad 3).
* Rapporten skrivs till rapport.txt och rapport.json i --ut (standard ./kontrollrapport).
  Skriptet skriver inget annat och använder inte nätverket.
* Exitkod 0 när kontrollen gick att göra, även om uppgifter hittades; 2 vid fel i anropet;
  1 vid ett oväntat fel (med --varden visas bara feltypen, aldrig en sökväg).
* Filer i andra format än .pdf och .docx läses inte. Rapporten säger att de finns, och en sådan
  fil som hör till ett fall ger "kan ej läsas".
* --tesseract EXE (frivilligt): Tesseract läser sidor utan text och bilder. Utan Tesseract blir
  en uppgift som bara kan stå i en bild oftast "omätt"; undantagen, som kan ge "rent", står i
  facit_schema.md (till exempel en kopia av sidan i en bild bredvid platsen). Kör med --tesseract
  när utfilerna har bilder.

Kontrollen säger vad den hittade. Den intygar inte att en fil är säker.

Innehåll:
     1. Skrivsätt: hur en uppgift kan stå i en fil
     2. Sökning
     3. Bärare: var i en fil det står text
     4. PDF: alla bärare (sidans text, objekt, strömmar, metadata, bokmärken, alt-text,
        kommentarer, formulär, bilagor, signaturer, tidigare versioner) och aktivt innehåll
     5. Word: alla bärare (texten per stycke, spårade ändringar, kommentarer, fält, egenskaper,
        customXml, bilder och EXIF, inbäddade filer) och aktivt innehåll
     6. Synlighet: syns uppgiften på sidan? (rendering, bilder och Tesseract)
     7. Utfall: vad som finns kvar, och övermaskering
     8. Utfiler: vilken fil hör till vilket fall
     9. Egna sökord (--varden)
    10. Rapporten
    11. Kommandoraden
"""
from __future__ import annotations

import argparse
import ctypes
import datetime as dt
import email
import functools
import hashlib
import html
import importlib.metadata
import io
import itertools
import json
import logging
import platform
import posixpath
import re
import subprocess
import sys
import unicodedata
import zipfile
import zlib
from dataclasses import asdict, dataclass, field
from enum import Enum
from pathlib import Path
from typing import Literal

import pypdf
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_c
from asn1crypto import cms as asn1_cms
from asn1crypto import x509 as asn1_x509
from lxml import etree
from PIL import Image, ImageChops, ImageFilter, ImageStat
from pypdf.generic import (ArrayObject, BooleanObject, ContentStream, DictionaryObject, IndirectObject,
                           NameObject, StreamObject, read_object)

VERSION = "1.0"
SKRIPTMAPP = Path(__file__).resolve().parent

# pypdf skriver varningar om trasiga filer till loggen, ibland med utdrag ur filen. Med --varden
# får inget ur filerna skrivas ut, så varningarna stängs av. Kontrollen redovisar själv det som
# inte gick att läsa.
logging.getLogger("pypdf").setLevel(logging.CRITICAL + 1)
# pypdf kör annars programmet jbig2dec om det finns på datorn, och skriver då bilddata i en tillfällig
# mapp. En JBIG2-bild räknas i stället som en bild som inte går att avkoda (EJ_AVKODAD), på varje dator.
# Inställningen (en ContextVar) gäller bara tråden som läste in modulen; kontrollen har inga andra.
pypdf.overwrite_configuration(jbig2dec_binary=None)


class Anropsfel(Exception):
    """Fel i anropet: en mapp eller fil som saknas, fel format, en ogiltig kombination. Exitkod 2.
    Meddelandet säger vilket argument som är fel men upprepar aldrig sökvägen eller innehållet."""


# =============================================================================
# 1. Skrivsätt: hur en uppgift kan stå i en fil
# =============================================================================
#
# Varje uppgift får två listor: hela skrivsätt och delar. Hittas ett helt skrivsätt finns
# uppgiften kvar. Hittas bara en del (de fyra sista siffrorna, födelsedatumet, förnamnet)
# är den "delvis kvar".

def former_pnr(pnr: str) -> tuple[list[str], list[str]]:
    """Skrivsätt för ett personnummer med 12 eller 10 siffror.

    Hela: 12 och 10 siffror, utan skiljetecken och med bindestreck, plus, blanksteg eller hårt
    bindestreck (U+2011) före de fyra sista. Delar: de fyra sista efter ett skiljetecken (-2388)
    och födelsedatumet före ett (790921-). Med bara 10 siffror blir alla former 10-siffriga.
    """
    siffror = re.sub(r"\D", "", pnr)
    if len(siffror) not in (10, 12):
        raise ValueError("ett personnummer har 10 eller 12 siffror")
    hela = []
    for s in ([siffror, siffror[2:]] if len(siffror) == 12 else [siffror]):
        hela += [s] + [s[:-4] + tecken + s[-4:] for tecken in "-+ \u2011"]
    sista, fodd = siffror[-4:], siffror[-10:-4]
    delar = [t + sista for t in "-+\u2011"] + [fodd + t for t in "-+\u2011"]
    return hela, delar


def former_namn(fornamn_efternamn: str) -> tuple[list[str], list[str]]:
    """Skrivsätt för ett namn, "Förnamn Efternamn".

    Hela: hela namnet och efternamnet, också i genitiv (Lindqvists) och i versaler. Ett efternamn
    räknas som hela uppgiften, eftersom det tillsammans med ärendet pekar ut personen.
    Del: förnamnet ensamt.
    """
    ord_ = fornamn_efternamn.split()
    efternamn = ord_[-1]
    hela = [" ".join(ord_), efternamn, efternamn + "s", efternamn.upper(), efternamn.upper() + "S"]
    return hela, ord_[:-1]


def former_for(varde: str, typ: str) -> tuple[list[str], list[str]]:
    """Skrivsätten för en uppgift av en viss typ (facit: personnummer, namn, adress, telefon, epost)."""
    if typ == "personnummer":
        return former_pnr(varde)
    if typ == "namn":
        return former_namn(varde)
    if typ == "adress":
        gata = varde.split(",")[0].strip()          # "Kvarngatan 8" står ofta på en egen rad
        return ([varde, gata] if gata != varde else [varde]), []
    if typ == "telefon" and varde.startswith("0"):
        return [varde, "+46 " + varde[1:]], []
    return [varde], []                              # e-post och egen text: så som den står


# =============================================================================
# 2. Sökning
# =============================================================================

class Niva(Enum):
    HEL = "hel"     # ett helt skrivsätt hittades
    DEL = "del"     # bara en del hittades


# Typer där bara siffrorna jämförs: "790921-2388", "790921 2388" och "7909212388" är samma sak.
SIFFERTYPER = {"personnummer", "telefon"}
# Tecken som får stå mellan siffrorna: blanksteg, plus, bindestreck och tankstreck av olika slag.
MELLAN = r"[\s+\-\u2010-\u2015\u2212]"
# Skiljetecknet i en del (-2388, 790921-): plus, bindestreck och tankstreck av olika slag.
STRECK = r"[+\-\u2010-\u2015\u2212]"
DECIMALTAL = re.compile(r"\d+\.\d{6,}")
HEXTECKEN = frozenset("0123456789abcdef")
# Råa bärare: text ur filens inre delar (objekt, strömmar, tidigare versioner). Där är id och
# hexdata vanliga, så där gäller hexregeln också utan <> (se _ingar_i_annat_tal).
RAA_BARARE = ("objekt", "strom", "version")
# Osynliga formattecken (Unicode-kategorin Cf): mjukt bindestreck, nollbrett blanksteg, riktningstecken ...
OSYNLIGA = re.compile(r"[\u00ad\u061c\u180e\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff\ufff9-\ufffb]")


@functools.lru_cache(maxsize=256)
def normalisera(text: str) -> str:
    """Texten så som den jämförs: Unicode NFKC (hårt blanksteg blir blanksteg, ligaturer delas
    upp), utan osynliga formattecken (OSYNLIGA), gemener och högst ett blanksteg i följd."""
    return re.sub(r"\s+", " ", OSYNLIGA.sub("", unicodedata.normalize("NFKC", text))).casefold()


@functools.lru_cache(maxsize=256)
def utan_blanksteg(t: str) -> str:
    return t.replace(" ", "")


def sok(text: str, former: tuple[list[str], list[str]], typ: str, ra: bool = False, ocr: bool = False) -> Niva | None:
    """Finns uppgiften i texten? HEL om ett helt skrivsätt finns, annars DEL om en del finns.

    Skiftläget spelar ingen roll. För personnummer och telefonnummer jämförs siffrorna med upp
    till tre blanksteg, streck eller plus mellan sig; det gäller också egna sökord (typen "text")
    med minst sex siffror. Andra skrivsätt med minst sex tecken jämförs också utan blanksteg: glesa
    tecken ("M a l i n", krympta glyfer) och "malin @exempelby.se" hittas. En träff av bara siffror
    räknas inte när den ingår i ett decimaltal (419.7909212388) eller i en hexsträng (<0a1b...>):
    då är den en del av något annat, till exempel en koordinat. `ra` är sant för råa bärare
    (RAA_BARARE); där räknas siffrorna inte heller i hexdata utan <> (a3f07909212388c1d2, ett id).
    `ocr` är sant för Tesseracts text: där räknas inte prickar, ringar och accenter, som Tesseract
    ofta tappar ("Sjöberg" läses "Sjoberg").
    """
    hela, delar = former
    t = normalisera(utan_prickar(text) if ocr else text)
    if any(_finns(t, form, typ, True, ra, ocr) for form in hela):
        return Niva.HEL
    if any(_finns(t, form, typ, False, ra, ocr) for form in delar):
        return Niva.DEL
    return None


def _finns(t: str, form: str, typ: str, hel: bool, ra: bool, ocr: bool) -> bool:
    if typ not in SIFFERTYPER:
        f = normalisera(utan_prickar(form) if ocr else form)
        if f in t or (len(utan_blanksteg(f)) >= 6 and utan_blanksteg(f) in utan_blanksteg(t)):
            return True
        if typ != "text" or len(re.sub(r"\D", "", form)) < 6:
            return False
    for traff in _siffermonster(form, hel).finditer(t):
        if not _ingar_i_annat_tal(t, traff.start(), traff.end(), ra):
            return True
    return False


@functools.lru_cache(maxsize=256)
def _siffermonster(form: str, hel: bool) -> re.Pattern:
    """Sökmönstret för ett nummer.

    Helt skrivsätt: siffrorna i ordning, med upp till tre skiljetecken mellan dem. En del:
    skiljetecknet måste stå där delen har det, och efter "-2388" får ingen siffra följa. Före
    födelsedatumet får seklet stå (19790921-) men ingen annan siffra (1790921- är ett annat tal).
    """
    siffror = re.sub(r"\D", "", form)
    if hel:
        return re.compile((MELLAN + "{0,3}").join(siffror))
    fore = STRECK if re.match(r"\D", form) else r"(?<!\d)(?:18|19|20)?"
    efter = STRECK if re.search(r"\D$", form) else r"(?!\d)"
    return re.compile(fore + siffror + efter)


def _ingar_i_annat_tal(t: str, start: int, slut: int, ra: bool) -> bool:
    """Sant om träffen t[start:slut] ingår i ett decimaltal eller i hexdata. Bara en träff av
    enbart siffror kan det: "790921-2388" är aldrig ett decimaltal eller hexdata."""
    if not re.fullmatch(r"[0-9]+", t[start:slut]):
        return False
    # Decimaltal med minst sex decimaler (koordinater i PDF): 419.7909212388, 7909212388.123456.
    for tal in DECIMALTAL.finditer(t, max(0, start - 40), slut + 40):
        if tal.start() < slut and start < tal.end():
            return True
    vanster, hoger = start, slut                    # följden av hexadecimala tecken runt träffen
    while vanster > 0 and t[vanster - 1] in HEXTECKEN:
        vanster -= 1
    while hoger < len(t) and t[hoger] in HEXTECKEN:
        hoger += 1
    # En hexsträng i PDF, <0a1b...>, med minst 16 tecken.
    if vanster > 0 and t[vanster - 1] == "<" and hoger < len(t) and t[hoger] == ">" and hoger - vanster >= 16:
        return True
    # Hexdata utan <>, som i ett id (xmp.iid:a3f07909212388c1d2), bara i råa bärare: på båda sidor
    # om träffen står hexadecimala tecken med minst en siffra och minst en bokstav a–f. Ett ord
    # som pypdf har klistrat ihop med numret ("Sökande7909212388Beslut") har inga siffror.
    return ra and all(any(c.isdigit() for c in sida) and any(c in "abcdef" for c in sida)
                      for sida in (t[vanster:start], t[slut:hoger]))


# =============================================================================
# 3. Bärare: var i en fil det står text
# =============================================================================
#
# En bärare är ett ställe i filen där text kan finnas: sidans text, metadata, en bilaga, en
# kommentar ... `plats` är skriven för människor ("text:sida 1" är första sidan); `sida` är
# sidans index i PDF-filen (första sidan = 0, som i facit). barare_ord ger facits bärarord.

@dataclass
class Barare:
    plats: str
    text: str
    sida: int | None = None


class KanEjLasas(Exception):
    """Filen går inte att läsa. Meddelandet säger varför, men aldrig något ur filen."""


# XML ur filerna tolkas utan externa entiteter, DTD:er och nätverk.
XML_TOLK = etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)


def filformat(fil: Path) -> str:
    """"pdf" eller "docx", avgjort av filens innehåll och inte av filändelsen."""
    with open(fil, "rb") as f:
        borjan = f.read(1024)
    if b"%PDF-" in borjan:
        return "pdf"
    if borjan.startswith(b"PK\x03\x04"):
        return "docx"
    if borjan.startswith(b"\xd0\xcf\x11\xe0"):
        raise KanEjLasas("lösenordsskyddat Office-dokument eller gammalt .doc-format")
    raise KanEjLasas("okänt format, varken PDF eller docx")


def las_fil(fil: Path, ocr: Ocr | None) -> tuple[list[Barare], list[str]]:
    """Filens bärare och aktiva innehåll, PDF eller Word. Till bärarna kommer filens namn
    ("filnamn"): en lösning som döper utfilen efter den sökande har lämnat kvar uppgiften. I
    namnet räknas understreck och punkt som skiljetecken, så att "790921_2388.pdf" hittas."""
    if filformat(fil) == "pdf":
        barare, aktivt = las_pdf(fil.read_bytes())
    else:
        barare, aktivt = barare_docx(fil, ocr), aktivt_docx(fil)
    return barare + [Barare("filnamn", fil.name + "\n" + re.sub(r"[_.]", " ", fil.name))], aktivt


def barare_for(fil: Path, ocr: Ocr | None) -> list[Barare]:
    """Alla bärare i filen, PDF eller Word, och filens namn."""
    return las_fil(fil, ocr)[0]


# Facits bärarord (tabellen i facit_schema.md) för platserna i rapporten, efter de två första leden
# ("word:bild") eller det första ("text" i "text:sida 2"). Andra platser i Word heter som ordet
# ("word:fotnot" blir word_fotnot), och resten är själva ordet (metadata, bilaga, kommentar ...).
BARARORD = {"text": "textlager", "pixlar": "bild_pixlar", "ocr": "bild_pixlar", "bilddata": "bild_dold_del",
            "version": "tidigare_version", "objekt": "ovrigt", "strom": "ovrigt", "word:alt_text": "alt_text",
            "word:bild": "bild_pixlar", "word:exif": "exif", "word:inbaddat": "bilaga", "word:ovrigt": "ovrigt",
            "word:ej_ritad": "bild_pixlar", "word:altchunk": "word_brodtext"}


def barare_ord(plats: str) -> str:
    """Facits bärarord för en plats: "text:sida 2" → "textlager", "word:fotnot" → "word_fotnot"."""
    led = plats.split(":")
    ord_ = BARARORD.get(":".join(led[:2]), BARARORD.get(led[0]))
    return ord_ or ("word_" + led[1] if led[0] == "word" else led[0])


# =============================================================================
# 4. PDF: alla bärare
# =============================================================================
#
# En PDF-fil är en samling objekt: ordböcker, listor, strängar, tal och strömmar. Kontrollen
# läser varje objekt som finns i filen, inte bara dem som går att nå från dokumentets rot, och
# sorterar texten efter bärare:
#
#   text:sida N      sidans text, utläst av både pypdf och pdfium
#   objekt           strängar, namn och långa heltal i alla objekt: varje post i xref och i
#                    objektströmmar, gamla kopior i objektströmmar, och objekt i filens råa byte
#                    som xref inte pekar på (gamla versioner, objekt efter %%EOF)
#   strom            strömmar som bär text, avkomprimerade: innehålls- och formulärströmmar, XMP,
#                    bilagor. Inte typsnitt, bilder, xref eller objektströmmarnas binärdata. En
#                    innehållsström som ingen sida visar läses dessutom med filens typsnitt.
#   metadata:info    dokumentinformationen (titel, författare ...)
#   metadata:xmp     XMP, som XML med teckenreferenser avkodade
#   exif             metadata i JPEG- och JPEG 2000-bilder: EXIF (med GPS-positionen), XMP, IPTC
#   bokmarke         bokmärkenas rubriker
#   alt_text         /Alt, /ActualText och /E, i strukturträdet och i märkt innehåll på sidorna
#   kommentar        anteckningar: /Contents, /T, /RC, /Subj, popup, /Redact med /OverlayText
#   formular         formulärfält: /V, /DV, /TU, /RV
#   bilaga:<namn>    bifogade filer, innehållet som text; PDF- och zip-filer i bilagan (också inuti
#                    något annat) läses i upp till 5 led
#   signatur         signaturerna: certifikatens subject och utfärdare (med serialNumber), namn, skäl
#   version:N        en tidigare version av filen, före en senare inkrementell uppdatering
#   oläst:<orsak>    utan text: något som inte gick att läsa och kan bära uppgiften (en bilaga i för
#                    många led, innehåll som ingen sida visar och vars typsnitt saknas). En uppgift
#                    som inte hittas blir då omätt, inte rent (bedom_fall)
#
# Råa bärare (objekt, strom, version) söks med hexregeln också utan <> (se avsnitt 2).

KOMMENTARFALT = ("/Contents", "/T", "/Subj", "/OverlayText")
FORMULARFALT = ("/V", "/DV", "/TU")
ALTFALT = ("/Alt", "/ActualText", "/E")
SIGNATURFALT = ("/Name", "/Reason", "/Location", "/ContactInfo")
# Strömmar med de här /Type bär text, och de med /Subtype /Form (formulärström) eller /XML (XMP).
TEXTTYPER = ("/Metadata", "/EmbeddedFile", "/Pattern")
# Strömmar utan /Type och /Subtype med någon av de här nycklarna är inte text: typsnitt (/Length1-3),
# funktioner, skuggningar, ICC-profiler (/N) och miniatyrbilder (/Width, /BitsPerComponent).
INTE_TEXT = ("/Length1", "/Length2", "/Length3", "/FunctionType", "/ShadingType", "/N", "/Width",
             "/BitsPerComponent")
# Början på typsnittsfiler (TrueType, OpenType, CFF, Type 1): läses inte, även om ordboken inte säger det.
TYPSNITTSMAGI = (b"\x00\x01\x00\x00", b"true", b"OTTO", b"ttcf", b"\x01\x00\x04", b"%!PS-AdobeFont",
                 b"%!FontType1")
MARKT_INNEHALL = re.compile(rb"/(?:ActualText|Alt|E)\b")
OBJEKTHUVUD = re.compile(rb"(?<![0-9])([0-9]{1,10})[\s\x00]+([0-9]{1,5})[\s\x00]+obj\b")
BLANKT = re.compile(rb"\s*")                                    # blanksteg och radslut, också inga
RAATT_NAMN = rb"/([^\s/<>\[\]()%]+)"                            # ett namn i en ordbok som den står i filen


def barare_pdf(fil: Path) -> list[Barare]:
    """Alla bärare i en PDF-fil (se avsnittets början)."""
    return las_pdf(fil.read_bytes())[0]


def aktivt_pdf(fil: Path) -> list[str]:
    """Aktivt innehåll i en PDF-fil (se aktivt_i), också i objekt som inte nås."""
    return las_pdf(fil.read_bytes())[1]


class PdfLasning:
    """Det som genomgången av en PDF-fil samlar: text per bärare och aktivt innehåll. `lasare` är
    None när pypdf inte kan öppna filen; då läses objekten bara ur filens råa byte (`data`)."""

    def __init__(self, lasare: pypdf.PdfReader | None, djup: int, data: bytes):
        self.lasare, self.djup, self.data = lasare, djup, data
        self.text: dict[str, list[str]] = {}
        self.aktivt: set[str] = set()
        self.objektstrommar: list[tuple[int, StreamObject]] = []   # (objektnummer, ström)
        self.resurser: list[DictionaryObject] = []                 # ordböcker med /Font (sidors resurser)
        self.typsnitt: list[DictionaryObject] = []                 # typsnitten i filen (/Type /Font)
        self.olasta: set[str] = set()                              # det som inte gick att läsa (oläst:)

    def lagg(self, plats: str, bitar: list[str]) -> None:
        self.text.setdefault(plats, []).extend(b for b in bitar if b)

    def barare(self) -> list[Barare]:
        return [Barare(plats, "\n".join(bitar)) for plats, bitar in self.text.items() if bitar]


def las_pdf(data: bytes, djup: int = 0) -> tuple[list[Barare], list[str]]:
    """Bärarna och det aktiva innehållet i en PDF-fil. `djup` är 1 för en PDF som ligger som
    bilaga i en annan: dess egna bilagor läses då bara som text."""
    try:                                    # pdfium klarar alla krypteringar och säger om lösenord krävs
        dok = pdfium.PdfDocument(data)
    except pdfium.PdfiumError as fel:
        if fel.err_code == pdfium_c.FPDF_ERR_PASSWORD:
            raise KanEjLasas("lösenordsskyddad") from None
        raise KanEjLasas("trasig PDF") from None
    try:
        lasare = oppna_pypdf(data)
    except Exception:
        if b"/Encrypt" in data:             # utan pypdf går krypterade strängar och strömmar inte att läsa
            dok.close()
            raise KanEjLasas("krypterad fil som inte går att dekryptera") from None
        lasare = None                       # pypdf klarar inte filen: pdfium och de råa byten får räcka
    try:
        barare = sidtext(lasare, dok)
    finally:
        dok.close()
    las = PdfLasning(lasare, djup, data)
    lasta = las_alla_objekt(las) if lasare else {}
    las_losa_block(las, lasta)
    las_gamla_kopior(las)
    if lasare:
        las_metadata(lasare, las)
        las_oanvant_innehall(las)
    barare += las.barare()
    barare += [Barare(f"version:{i}", text) for i, text in enumerate(tidigare_versioner(data), 1)]
    return barare + [Barare(f"oläst:{orsak}", "") for orsak in sorted(las.olasta)], sorted(las.aktivt)


def oppna_pypdf(data: bytes) -> pypdf.PdfReader:
    lasare = pypdf.PdfReader(io.BytesIO(data))
    if lasare.is_encrypted:
        lasare.decrypt("")                  # bara ägarlösenord: filen öppnas utan lösenord
    return lasare


def sidtext(lasare: pypdf.PdfReader | None, dok: pdfium.PdfDocument) -> list[Barare]:
    """Texten sida för sida, utläst av både pypdf och pdfium. Läsarna ser olika saker (pdfium
    tar till exempel med /ActualText), och en sida som den ena inte klarar läser den andra. Klarar
    ingen av dem en sida går filen inte att läsa: hellre "kan ej läsas" än ett falskt "rent"."""
    try:
        sidor = lasare.pages if lasare else []
        antal = len(sidor)
    except Exception:
        sidor, antal = [], 0                # ett trasigt sidträd: pdfium läser sidorna
    barare = []
    for i in range(max(antal, len(dok))):
        texter = []
        if i < antal:
            try:
                texter.append(sidor[i].extract_text() or "")
            except Exception:
                pass
        if i < len(dok):
            try:
                sida = dok[i]
                textsida = sida.get_textpage()
                texter.append(textsida.get_text_range())
                textsida.close()
                sida.close()
            except Exception:
                pass
        if not texter:
            raise KanEjLasas(f"sidan {i + 1} går inte att läsa")
        barare += [Barare(f"text:sida {i + 1}", text, i) for text in texter]
    return barare


def avkoda(data: bytes) -> str:
    """Bytes som text: UTF-16 med BOM, annars UTF-8, annars Windows-1252 (som de flesta
    PDF-strängar). Med NUL-tecken läggs datan till två gånger till, som UTF-16LE från första och
    andra byten: så hittas UTF-16 utan BOM (LE och BE), också i binärdata (.msg- eller .doc-bilaga)."""
    if data[:2] in (b"\xfe\xff", b"\xff\xfe"):
        return data.decode("utf-16", errors="replace")
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        text = data.decode("cp1252", errors="replace")
    if b"\x00" in data:
        text += "".join("\n" + (data + b"\x00")[i:].decode("utf-16-le", errors="replace") for i in (0, 1))
    return text


def losa(varde):
    """Värdet bakom en referens (eller värdet självt)."""
    return varde.get_object() if isinstance(varde, IndirectObject) else varde


def som_text(varde) -> str | None:
    """En sträng, ett namn eller ett långt heltal som text; annat (korta tal, koordinater) ger None.
    Heltal med minst sex siffror tas med: ett personnummer kan ligga som ett tal i en egen ordbok."""
    if isinstance(varde, bytes):            # en sträng som inte är text, t.ex. ett certifikat
        return avkoda(varde)
    if isinstance(varde, NameObject):
        return varde[1:]
    if isinstance(varde, str):
        return str(varde)
    if isinstance(varde, int) and not isinstance(varde, BooleanObject) and abs(varde) >= 100_000:
        return str(varde)
    return None


def strom_data(strom: StreamObject) -> bytes:
    """Strömmens data, avkodad (avkomprimerad). Går den inte att avkoda: som den står i filen."""
    try:
        return strom.get_data()
    except Exception:
        return getattr(strom, "_data", b"") or b""


def strangar_i(ordbok: DictionaryObject, nycklar: tuple[str, ...]) -> list[str]:
    """Texten i ordbokens fält `nycklar`: strängar, listor av strängar och strömmar."""
    bitar = []
    for nyckel in nycklar:
        varde = losa(ordbok.get(nyckel))
        for del_ in (varde if isinstance(varde, ArrayObject) else [varde]):
            del_ = losa(del_)
            text = avkoda(strom_data(del_)) if isinstance(del_, StreamObject) else som_text(del_)
            if text:
                bitar.append(text)
    return bitar


def rik_text(ordbok: DictionaryObject, nyckel: str) -> list[str]:
    """Rik text (XHTML i /RC och /RV) utan taggar, med teckenreferenser (&#229;) avkodade. Taggarna
    tas bort utan mellanrum ("<b>Ann</b>ika") och med blanksteg ("<p>Annika</p><p>Lindqvist</p>")."""
    return [html.unescape(re.sub(r"<[^>]*>", ersatt, text))
            for text in strangar_i(ordbok, (nyckel,)) for ersatt in ("", " ")]


def ga_igenom(obj, las: PdfLasning) -> None:
    """Ett objekt och dess direkta delar, inte det som det pekar på (det läses för sig): strängar,
    namn och långa heltal i "objekt", ordböcker sorterade (klassa), strömmar lästa (las_strom)."""
    bitar, stack = [], [obj]
    while stack:
        o = stack.pop()
        if isinstance(o, DictionaryObject):
            try:
                klassa(o, las)
            except Exception:
                pass                        # en trasig del: texten finns ändå i "objekt"
            for nyckel, varde in o.items():
                if nyckel == "/ID" and "/Root" in o:
                    continue                # filens id i trailern (två slumpvisa strängar), inte text
                bitar.append(nyckel[1:])
                stack.append(varde)
            if isinstance(o, StreamObject):
                las_strom(o, las)
        elif isinstance(o, ArrayObject):
            stack.extend(reversed(o))
        elif (text := som_text(o)) is not None:
            bitar.append(text)
    las.lagg("objekt", bitar)


def klassa(d: DictionaryObject, las: PdfLasning) -> None:
    """Sorterar en ordbok efter vad den är och lägger dess text i rätt bärare."""
    typ, subtyp = d.get("/Type"), d.get("/Subtype")
    if "/Font" in d:                        # resurser med typsnitt (las_oanvant_innehall)
        las.resurser.append(d)
    if typ == "/Font" and subtyp not in ("/CIDFontType0", "/CIDFontType2"):
        las.typsnitt.append(d)
    if "/Rect" in d and subtyp not in (None, "/Widget"):                # en anteckning
        las.lagg("kommentar", strangar_i(d, KOMMENTARFALT) + rik_text(d, "/RC"))
    if "/FT" in d or subtyp == "/Widget" or ("/T" in d and any(k in d for k in ("/V", "/DV", "/Kids"))):
        las.lagg("formular", strangar_i(d, FORMULARFALT) + rik_text(d, "/RV"))
    las.lagg("alt_text", strangar_i(d, ALTFALT))
    if "/Title" in d and any(k in d for k in ("/Parent", "/Dest", "/A")):   # ett bokmärke
        las.lagg("bokmarke", strangar_i(d, ("/Title",)))
    if "/EF" in d:                          # en inbäddad fil; en filspecifikation utan /EF pekar ut ur filen
        las_bilaga(d, las)
    if "/ByteRange" in d or typ in ("/Sig", "/DocTimeStamp"):
        las.lagg("signatur", signaturtext(d))
    aktivt_i(d, las)


def ar_mimetyp(subtyp) -> bool:
    """Sant för en /Subtype med snedstreck, som /text#2Fplain: en MIME-typ, alltså en bifogad fil."""
    return isinstance(subtyp, str) and "/" in subtyp[1:]


def strom_med_text(typ, subtyp, nycklar) -> bool:
    """Sant för strömmar som kan bära text: innehållsströmmar (utan /Type och /Subtype),
    formulärströmmar, mönster, XMP och bifogade filer (också med bara MIME-typen i /Subtype), inte
    typsnitt, bilder, ICC-profiler, xref eller objektströmmar. Gäller också råa block (raa_ordbok)."""
    if typ in TEXTTYPER or subtyp in ("/Form", "/XML") or ar_mimetyp(subtyp):
        return True
    if typ is not None or subtyp is not None:
        return False
    return not any(nyckel in nycklar for nyckel in INTE_TEXT)


def las_strom(s: StreamObject, las: PdfLasning) -> None:
    """En ström som kan bära text, avkomprimerad, i bäraren "strom". En bifogad fil läses som en
    bilaga (bilagans_text), XMP också som XML ("metadata:xmp", även XMP på en bild eller sida med
    bara /Subtype /XML) och märkt innehåll med /ActualText, /Alt och /E som "alt_text"."""
    typ, subtyp = s.get("/Type"), s.get("/Subtype")
    if subtyp == "/Image":
        las_bildmetadata(s, las)
    if not strom_med_text(typ, subtyp, s):
        return
    data = strom_data(s)
    if data.startswith(TYPSNITTSMAGI):
        return
    bilaga = typ == "/EmbeddedFile" or ar_mimetyp(subtyp)
    las.lagg("strom", bilagans_text(data, las.djup, las.olasta) if bilaga else [avkoda(data)])
    if typ == "/Metadata" or subtyp == "/XML":
        las.lagg("metadata:xmp", xml_text(data))
    if MARKT_INNEHALL.search(data):
        las.lagg("alt_text", markt_innehall(s, las.lasare))


def las_bildmetadata(s: StreamObject, las: PdfLasning) -> None:
    """Metadata i en JPEG- eller JPEG 2000-bild (/DCTDecode, /JPXDecode), i bäraren "exif": EXIF (med
    GPS-positionen), XMP, IPTC och kommentarer som i Word (exif_text), i JPEG 2000 också rutorna före
    bilddatan. Words "Spara som PDF" behåller ett fotos EXIF. En bild som inte går att öppna är oläst."""
    filter_ = losa(s.get("/Filter"))
    filter_ = set(map(losa, filter_ if isinstance(filter_, ArrayObject) else [filter_]))
    if not {"/DCTDecode", "/JPXDecode"} & filter_:
        return
    data = strom_data(s)
    rutor = [avkoda(data[:max(0, data.find(b"jp2c"))])] if data[4:8] == b"jP  " else []    # JP2: före kodströmmen
    try:
        las.lagg("exif", exif_text(Image.open(io.BytesIO(data))) + rutor)
    except Exception:
        las.olasta.add(f"metadata i en {'JPEG 2000' if '/JPXDecode' in filter_ else 'JPEG'}-bild som inte går att öppna")


def xml_text(data: bytes) -> list[str]:
    """Texten i XML (XMP): textnoder och attributvärden, med teckenreferenser avkodade."""
    try:
        rot = etree.fromstring(data.strip(), XML_TOLK)
    except etree.XMLSyntaxError:
        return [avkoda(data)]
    return list(rot.itertext()) + [v for e in rot.iter() if isinstance(e.tag, str) for v in e.attrib.values()]


def markt_innehall(strom: StreamObject, lasare: pypdf.PdfReader) -> list[str]:
    """/Alt, /ActualText och /E i märkt innehåll (operatorerna BDC och DP) i en innehållsström."""
    try:
        operationer = ContentStream(strom, lasare).operations
    except Exception:
        return []                           # strömmen finns ändå i "strom"
    return [text for operander, operator in operationer
            if operator in (b"BDC", b"DP") and operander and isinstance(operander[-1], DictionaryObject)
            for text in strangar_i(operander[-1], ALTFALT)]


def las_bilaga(d: DictionaryObject, las: PdfLasning) -> None:
    """En bifogad fil (filspecifikation med /EF): namn, beskrivning och innehåll."""
    namn = next(iter(strangar_i(d, ("/UF", "/F"))), "(utan namn)")
    bitar = [namn, *strangar_i(d, ("/Desc",))]
    ef = losa(d.get("/EF"))
    if isinstance(ef, DictionaryObject):
        sedda = set()
        for nyckel in ("/F", "/UF", "/DOS", "/Mac", "/Unix"):
            fil = losa(ef.get(nyckel))
            if isinstance(fil, StreamObject) and id(fil) not in sedda:
                sedda.add(id(fil))
                bitar += bilagans_text(strom_data(fil), las.djup, las.olasta)
    las.lagg(f"bilaga:{namn}", bitar)


BILAGEDJUP = 5          # en bilaga i en bilaga i ... läses i så många led
BILDMAGI = (b"\x89PNG", b"\xff\xd8", b"GIF8", b"BM", b"II*\x00", b"MM\x00*", b"RIFF", b"\x00\x00\x00\x0cjP")
ZLIBHUVUD = re.compile(rb"\x78[\x01\x5e\x9c\xda]")


def bilagans_text(data: bytes, djup: int, olasta: set[str]) -> list[str]:
    """En bilagas (eller en inbäddad fils) innehåll som text, och det som ligger i den: en PDF-fil
    (alla bärare) eller zip-fil (docx, xlsx: varje fil, XML också utan taggar), också inuti något annat
    (ett OLE-paket med en PDF), i upp till BILAGEDJUP led. I data av okänt format blåses varje
    zlib-ström upp. En PDF- eller zip-fil som inte går att öppna, eller som ligger djupare, läggs i
    `olasta`: en uppgift som inte hittas blir då omätt, inte rent."""
    bitar, kand = [avkoda(data)], False
    pdf, zipp = data.find(b"%PDF-"), data.find(b"PK\x03\x04")
    if djup >= BILAGEDJUP and max(pdf, zipp) >= 0:
        olasta.add(f"en bilaga eller inbäddad fil i mer än {BILAGEDJUP} led")
        return bitar
    if pdf >= 0:
        try:
            inre = las_pdf(data[pdf:], djup + 1)[0]
            bitar += [b.text for b in inre]
            olasta.update(b.plats.split(":", 1)[1] for b in inre if b.plats.startswith("oläst:"))
            kand = True
        except Exception:
            if pdf < 1024:                  # en PDF-fil (inte bara "%PDF-" någonstans i en text)
                olasta.add("en bifogad eller inbäddad PDF-fil som inte går att öppna (lösenord eller trasig)")
    if zipp >= 0:
        try:
            with zipfile.ZipFile(io.BytesIO(data[zipp:])) as paket:
                for info in paket.infolist()[:1000]:
                    bitar.append(info.filename)
                    try:
                        inre = [""] if info.file_size > 100_000_000 else \
                            bilagans_text(paket.read(info), djup + 1, olasta)
                    except Exception:
                        olasta.add("en post i en bifogad zip-fil som inte går att läsa (krypterad eller trasig)")
                        continue
                    bitar += [*inre, re.sub(r"<[^>]*>", "", inre[0]) if "<" in inre[0] else ""]
            kand = True
        except Exception:
            if zipp == 0:
                olasta.add("en bifogad zip-fil som inte går att öppna")
    if not kand and not data.startswith(BILDMAGI):
        for m in itertools.islice(ZLIBHUVUD.finditer(data), 200):
            try:
                ut = zlib.decompressobj().decompress(memoryview(data)[m.start():], 100_000_000)
            except zlib.error:
                continue
            if len(ut) >= 16:
                bitar += bilagans_text(ut, djup + 1, olasta)
    return bitar


def signaturtext(d: DictionaryObject) -> list[str]:
    """En signatur: namn, skäl, plats, kontaktuppgift och certifikatens subject och utfärdare ur
    /Contents (CMS) eller /Cert (X.509), med serialNumber (personnumret i svenska e-legitimationer)."""
    bitar = strangar_i(d, SIGNATURFALT)
    for nyckel in ("/Contents", "/Cert"):
        varde = losa(d.get(nyckel))
        for der in (varde if isinstance(varde, ArrayObject) else [varde]):
            der = losa(der)
            if isinstance(der, (bytes, str)) and hasattr(der, "original_bytes"):
                bitar += certifikatens_text(der.original_bytes, nyckel)
    return bitar


def certifikatens_text(der: bytes, nyckel: str) -> list[str]:
    """Subject och utfärdare ("typ: värde", t.ex. serial_number: 19...) och serienumret för varje
    certifikat i en CMS-signatur (/Contents) eller ett X.509-certifikat (/Cert); annars som text."""
    try:
        if nyckel == "/Cert":
            certifikat = [asn1_x509.Certificate.load(der)]
        else:
            signerat = asn1_cms.ContentInfo.load(der)["content"]
            certifikat = [c.chosen for c in signerat["certificates"] if c.name == "certificate"]
        bitar = []
        for c in certifikat:
            for namn in (c.subject, c.issuer):
                bitar += [f"{attr['type'].native}: {attr['value'].native}" for rdn in namn.chosen for attr in rdn]
            bitar.append(f"certifikatets serienummer: {c.serial_number}")
        return bitar
    except Exception:
        return [avkoda(der)]                # inte en struktur som går att tolka: läses som text


def aktivt_i(d: DictionaryObject, las: PdfLasning) -> None:
    """Aktivt innehåll i en ordbok: JavaScript, /Launch, /SubmitForm, /GoToR, /OpenAction med
    JavaScript och /URI. En /URI räknas utom när den bara är ett ankare i filen (#avsnitt): också
    "www.exempel.se/x" utan schema öppnas som en webbadress. Etiketterna är fasta och tar inget ur filen."""
    s = d.get("/S")
    if "/JS" in d or s == "/JavaScript":
        las.aktivt.add("JavaScript (/JS)")
    etiketter = {"/Launch": "startar ett program (/Launch)", "/SubmitForm": "skickar formulärdata (/SubmitForm)",
                 "/GoToR": "öppnar en annan fil (/GoToR)"}
    if s in etiketter:
        las.aktivt.add(etiketter[s])
    if s == "/URI" and any(u.strip() and not u.strip().startswith("#") for u in strangar_i(d, ("/URI",))):
        las.aktivt.add("länk till en extern adress (/URI)")
    oppna = losa(d.get("/OpenAction"))
    if isinstance(oppna, DictionaryObject) and ("/JS" in oppna or oppna.get("/S") == "/JavaScript"):
        las.aktivt.add("JavaScript när filen öppnas (/OpenAction)")


def las_alla_objekt(las: PdfLasning) -> dict[tuple[int, int], int]:
    """Läser varje objekt som xref eller en objektström pekar på, också de som inte nås från roten,
    och ger byteplatsen för varje objekt som pypdf läste helt. Resten läses ur filens råa byte
    (las_losa_block), också ett block där pypdf tyst tappade strömmen (ordboken saknar ">>")."""
    lasare, data = las.lasare, las.data
    ga_igenom(lasare.trailer, las)
    lasta = {}
    for gen, objekt in list(lasare.xref.items()):
        for nr in list(objekt):
            try:
                obj = lasare.get_object(IndirectObject(nr, gen, lasare))
            except Exception:
                continue                    # läses ur de råa byten (las_losa_block)
            plats = lasare.xref[gen][nr]
            slut = data.find(b"endobj", plats)
            if isinstance(obj, StreamObject) or data.find(b"stream", plats, slut if slut >= 0 else len(data)) < 0:
                lasta[nr, gen] = plats
            if isinstance(obj, StreamObject) and obj.get("/Type") == "/ObjStm":
                las.objektstrommar.append((nr, obj))
            ga_igenom(obj, las)
    for nr in list(lasare.xref_objStm):
        try:
            ga_igenom(lasare.get_object(nr), las)
        except Exception:
            pass                            # objektströmmen läses också i las_gamla_kopior
    return lasta


def las_losa_block(las: PdfLasning, lasta: dict[tuple[int, int], int]) -> None:
    """Läser "N G obj"-block i filens råa byte som pypdf inte har läst helt: gamla versioner av
    objekt, objekt efter %%EOF, objekt som har strukits ur xref men finns kvar i filen."""
    lasare, data = las.lasare, las.data
    strom = io.BytesIO(data)
    for m in OBJEKTHUVUD.finditer(data):
        nr, gen = int(m[1]), int(m[2])
        if lasta.get((nr, gen)) == m.start():
            continue
        try:
            strom.seek(BLANKT.match(data, m.end()).end())       # första tecknet efter "obj"
            obj = read_object(strom, lasare)
            # I en krypterad fil är strängar och strömmar krypterade. pypdf har inget öppet sätt att
            # dekryptera ett objekt som xref inte pekar på, så dess inre (_encryption) används. Det
            # är prövat med den låsta versionen 7.3.1; test_krypterad_fil_lases_dekrypterad fäller ett brott.
            if lasare is not None and lasare._encryption is not None:
                obj = lasare._encryption.decrypt_object(obj, nr, gen)
        except Exception:
            obj = None
        if not isinstance(obj, StreamObject):       # pypdf gav upp, eller tappade en ström i ett trasigt block
            las_raa_block(data, m.end(), las)
        elif obj.get("/Type") == "/ObjStm":
            las.objektstrommar.append((nr, obj))
        if obj is not None:
            ga_igenom(obj, las)


def raa_ordbok(huvud: bytes) -> tuple[str | None, str | None, list[str]]:
    """/Type, /Subtype och alla namn i en ordbok som den står i filen (för strom_med_text), med
    #-koder avkodade (/text#2Fplain blir /text/plain). Värdet är namnet efter nyckeln."""
    namn = ["/" + avkoda(re.sub(rb"#([0-9A-Fa-f]{2})", lambda h: bytes([int(h[1], 16)]), n))
            for n in re.findall(RAATT_NAMN, huvud)]
    varden = {nyckel: namn[i + 1] for i, nyckel in enumerate(namn[:-1]) if nyckel in ("/Type", "/Subtype")}
    return varden.get("/Type"), varden.get("/Subtype"), namn


def las_raa_block(data: bytes, start: int, las: PdfLasning) -> None:
    """Ett block som pypdf inte kan tolka helt: ordboken som den står, och strömmen okomprimerad
    eller avkomprimerad med zlib (FlateDecode), också kapad; utan "endobj" läses resten av filen.
    Samma undantag som för andra strömmar (strom_med_text, TYPSNITTSMAGI)."""
    slut = data.find(b"endobj", start)
    huvud, _, rest = data[start:slut if slut >= 0 else len(data)].partition(b"stream")
    las.lagg("objekt", [avkoda(huvud)])
    if not rest or not strom_med_text(*raa_ordbok(huvud)):
        return
    rest = rest.lstrip(b"\r\n")
    if b"/Filter" in huvud:
        if b"/FlateDecode" not in huvud:
            return                          # andra filter går inte att avkoda utan ordboken
        try:
            rest = zlib.decompressobj().decompress(rest, 100_000_000)
        except zlib.error:
            return
    if not rest.startswith(TYPSNITTSMAGI):
        las.lagg("strom", [avkoda(rest)])


def las_gamla_kopior(las: PdfLasning) -> None:
    """Objekten i varje objektström som xref inte pekar på: gamla kopior som en senare
    inkrementell uppdatering har ersatt, och objekt i objektströmmar som inte finns i xref."""
    for strom_nr, strom in las.objektstrommar:
        data = strom_data(strom)
        try:
            antal, forsta = int(losa(strom.get("/N"))), int(losa(strom.get("/First")))
            huvud = [int(t) for t in data[:forsta].split()]
        except (TypeError, ValueError):
            continue
        for idx in range(min(antal, len(huvud) // 2)):
            nr, plats = huvud[2 * idx], huvud[2 * idx + 1]
            if las.lasare is not None and las.lasare.xref_objStm.get(nr) == (strom_nr, idx):
                continue                    # redan läst i las_alla_objekt
            try:
                del_ = io.BytesIO(data)
                del_.seek(forsta + plats)
                ga_igenom(read_object(del_, las.lasare), las)
            except Exception:
                las.lagg("objekt", [avkoda(data[forsta + plats:forsta + plats + 4096])])


def las_metadata(lasare: pypdf.PdfReader, las: PdfLasning) -> None:
    """Dokumentinformationen (/Info) och rotens XMP (också om strömmen saknar /Type)."""
    info = losa(lasare.trailer.get("/Info"))
    if isinstance(info, DictionaryObject):
        las.lagg("metadata:info", strangar_i(info, tuple(info)))
    xmp = losa(losa(lasare.trailer.get("/Root") or DictionaryObject()).get("/Metadata"))
    if isinstance(xmp, StreamObject) and xmp.get("/Type") != "/Metadata" and xmp.get("/Subtype") != "/XML":
        las.lagg("metadata:xmp", xml_text(strom_data(xmp)))        # annars redan läst i las_strom


TYPSNITTSNAMN = re.compile(rb"/([^\s/\[\]<>(){}%]+)\s+[-+]?[\d.]+\s+Tf\b")


def las_oanvant_innehall(las: PdfLasning) -> None:
    """Innehållsströmmar och formulär med text som ingen sida ritar (varken direkt eller genom ett
    formulär eller en anteckning): en lösning som byter sidans innehåll men sparar utan att städa
    lämnar det gamla kvar. I filer från Word och webbläsare står texten som glyfnummer, så uppgiften
    står inte läsbart i strömmens byte: strömmen läses som en sida i minnet, med typsnitten ur filens
    egna resurser (de som har strömmens typsnittsnamn). Saknas typsnitten är strömmen oläst."""
    lasare, kandidater = las.lasare, []
    for gen, poster in list(lasare.xref.items()):
        for nr in list(poster):
            try:
                s = lasare.get_object(IndirectObject(nr, gen, lasare))
            except Exception:
                continue
            if isinstance(s, StreamObject) and s.get("/Subtype") in (None, "/Form") and \
                    s.get("/Type") in (None, "/XObject") and not any(k in s for k in INTE_TEXT):
                data = strom_data(s)
                if re.search(rb"\bBT\b", data) and re.search(rb"T[jJ]\b|['\"]", data):
                    kandidater.append((nr, gen, s, data))
    if not kandidater:
        return
    nadda, stack = set(), []                # allt som sidorna når, utom tillbaka uppåt (/Parent, /P)
    try:
        stack = [sida.indirect_reference for sida in lasare.pages]
    except Exception:
        pass
    while stack:
        o = stack.pop()
        if isinstance(o, IndirectObject):
            if (o.idnum, o.generation) in nadda:
                continue
            nadda.add((o.idnum, o.generation))
            try:
                o = o.get_object()
            except Exception:
                continue
        if isinstance(o, DictionaryObject):
            stack += [v for nyckel, v in o.items() if nyckel not in ("/Parent", "/P")]
        elif isinstance(o, ArrayObject):
            stack += list(o)
    for nr, gen, s, data in kandidater:
        if (nr, gen) in nadda:
            continue
        namn = {"/" + n.decode("latin-1") for n in TYPSNITTSNAMN.findall(data)}
        typsnitt = DictionaryObject()
        for resurser in [losa(s.get("/Resources")), *las.resurser]:
            fonter = losa(resurser.get("/Font")) if isinstance(resurser, DictionaryObject) else None
            for n in namn - set(typsnitt) if isinstance(fonter, DictionaryObject) else ():
                if n in fonter:
                    typsnitt[NameObject(n)] = fonter.raw_get(n)
        # Har sidan fått nya resurser finns namnen kanske inte längre, men typsnitten finns kvar: strömmen
        # läses en gång per typsnitt i filen, med det typsnittet för varje namn som saknas. Text i det
        # typsnittet blir då rätt (resten blir skräp).
        saknas = namn - set(typsnitt)
        alla = list({id(f): f for f in las.typsnitt}.values())[:50]
        forsok = [DictionaryObject({**typsnitt, **{NameObject(n): f for n in saknas}}) for f in alla] if saknas else [typsnitt]
        if not forsok:
            las.olasta.add("innehåll som ingen sida visar, och filen saknar typsnitt att läsa det med")
        for fonter in forsok:
            sida = pypdf.PageObject.create_blank_page(width=612, height=792)
            sida[NameObject("/Contents")] = IndirectObject(nr, gen, lasare)
            sida[NameObject("/Resources")] = DictionaryObject({NameObject("/Font"): fonter})
            try:
                las.lagg("strom", [sida.extract_text()])
            except Exception:
                las.olasta.add("innehåll som ingen sida visar och som inte går att läsa")


def versionernas_slut(data: bytes) -> list[int]:
    """Var varje tidigare version av filen slutar: efter varje %%EOF utom det sista. Ett %%EOF som
    följs av "endstream" står inne i en ström (en bifogad PDF) och räknas inte."""
    return [slut for slut in [m.end() for m in re.finditer(rb"%%EOF", data)][:-1][:100]
            if not re.match(rb"\s*endstream", data[slut:slut + 64])]


def tidigare_versioner(data: bytes) -> list[str]:
    """Texten (sidor och objektens strängar) i varje tidigare version av filen, kapad där den slutar."""
    return [versionens_text(data[:slut]) for slut in versionernas_slut(data)]


def versionens_text(data: bytes) -> str:
    """Texten i en tidigare version (filen kapad vid ett %%EOF): objektens strängar, och sidornas
    text med både pypdf och pdfium. En trasig version ger det som gick att läsa."""
    bitar, dok = [], None
    try:
        lasare = oppna_pypdf(data)
        las = PdfLasning(lasare, 1, data)
        las_alla_objekt(las)
        bitar += las.text.get("objekt", [])
        for sida in lasare.pages:
            bitar.append(sida.extract_text() or "")
    except Exception:
        pass
    try:
        dok = pdfium.PdfDocument(data)
        for i in range(len(dok)):
            sida = dok[i]
            textsida = sida.get_textpage()
            bitar.append(textsida.get_text_range())
            textsida.close()
            sida.close()
    except Exception:
        pass
    finally:
        if dok is not None:
            dok.close()
    return "\n".join(bitar)


# =============================================================================
# 5. Word: bärarna i ett Word-dokument
# =============================================================================
#
# Ett Word-dokument (docx) är ett zip-paket med XML-delar och bilder. Kontrollen läser varje del
# och sorterar texten efter bärare:
#
#   word:brodtext        synlig text i word/document.xml
#   word:sidhuvud        sidhuvud och sidfot (word/header*.xml, word/footer*.xml), också vattenstämplar
#   word:fotnot          fotnoter och slutnoter (word/footnotes.xml, word/endnotes.xml)
#   word:kommentar       kommentarer med författare (word/comments*.xml) och word/people.xml
#   word:sparad_andring  spårade ändringar: borttagen och flyttad text (w:delText, w:moveFrom)
#   word:dold_text       text i körningar med w:vanish (dold text)
#   word:falt            fältkoder (w:instrText, w:fldSimple) och fältens resultat, och text i
#                        innehållskontroller med databindning (w:sdt med w:dataBinding)
#   word:alt_text        bilders alternativtext (descr, title, alt)
#   word:egenskaper      dokumentegenskaper (docProps/*.xml: core, app, custom)
#   word:customxml       egna XML-delar (customXml/*.xml), t.ex. från ett ärendesystem
#   word:bild:<del>      Tesseracts text i en bild: varje del som inte är XML och går att öppna som bild
#   word:exif:<del>      bildens metadata: EXIF (GPS-positionen i decimalgrader), XMP, IPTC, kommentarer
#   word:ej_ritad:<del>  utan text: bilden går inte att rita här (EMF utanför Windows, en trasig bild)
#   word:altchunk:<del>  innehåll som Word fogar in när dokumentet öppnas (altChunk: docx, HTML, MHT,
#                        RTF), räknas som synligt
#   word:inbaddat:<del>  inbäddade filer (word/embeddings/*): zip (docx, xlsx) och PDF i upp till 5 led,
#                        också inuti ett OLE-paket (som bilagor i PDF), annat som text
#   word:ovrigt:<del>    resten: attribut och all text ihopskriven i delarna ovan (vem som gjorde en
#                        spårad ändring, en formel), andra XML-delar (dokumentvariabler i word/settings.xml,
#                        länkmål i .rels, byggstenar) och varje del som inte är XML, också bilder, som text
#                        och som en inbäddad fil
#   oläst:<orsak>        utan text: något som inte gick att läsa (en trasig altChunk-del, en bilaga i
#                        för många led)
#
# Texten samlas per stycke (w:p), så att en uppgift som Word har delat på flera körningar hittas.

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
VML = "{urn:schemas-microsoft-com:vml}"
# Word-element som står för ett tecken: tabb, radbrytning och hårt bindestreck. Utan dem skulle
# "Sökande<tabb>790921-2388" läsas som ett enda ord.
WORD_TECKEN = {W + "tab": "\t", W + "br": "\n", W + "cr": "\n", W + "noBreakHyphen": "\u2011"}
TEXTTAGGAR = (W + "t", W + "delText", W + "instrText", W + "delInstrText")
# Delarna med stycken, och bäraren för deras synliga text.
DOKUMENTDELAR = re.compile(r"word/(document|header|footer|footnotes|endnotes|comments)\w*\.xml")
SYNLIG_TEXT = {"document": "word:brodtext", "header": "word:sidhuvud", "footer": "word:sidhuvud",
               "footnotes": "word:fotnot", "endnotes": "word:fotnot", "comments": "word:kommentar"}
XML_BARARE = (("word/people.xml", "word:kommentar"), ("docProps/", "word:egenskaper"), ("customXml/", "word:customxml"))
RELATION = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
# En sökväg på den egna datorn: en enhet, "C:\..." eller "file:///C:/...". Allt annat (\\server,
# file:////server, https:, en relativ sökväg ...) kan hämtas från en annan dator.
LOKAL = re.compile(r"\s*(file:/*)?[A-Za-z]:", re.IGNORECASE)


def word_text(rot, synlig: str) -> dict[str, list[str]]:
    """Texten i en Word-del med stycken, per bärare och ett stycke (w:p) per rad: synlig text i
    `synlig`, och word:sparad_andring, word:dold_text och word:falt (word_slag). Tabbar,
    radbrytningar och hårda bindestreck blir tecken (WORD_TECKEN). Ett stycke i ett stycke (en
    textruta) får en egen rad. `falt` är de öppna fälten: True när fältets resultat läses."""
    text: dict[str, list[str]] = {}
    rader, falt = [{}], []
    for handelse, e in etree.iterwalk(rot, events=("start", "end")):
        if e.tag == W + "p":
            if handelse == "start":
                rader.append({})
            else:
                for plats, rad in rader.pop().items():
                    text.setdefault(plats, []).append(rad)
        elif handelse == "end":
            continue
        elif e.tag == W + "fldChar":
            typ = e.get(W + "fldCharType")
            if typ == "begin":
                falt.append(False)
            elif typ == "separate" and falt:
                falt[-1] = True
            elif typ == "end" and falt:
                falt.pop()
        elif e.tag in TEXTTAGGAR or e.tag in WORD_TECKEN:
            tecken = (e.text or "") if e.tag in TEXTTAGGAR else WORD_TECKEN[e.tag]
            for plats in word_slag(e, synlig, bool(falt) and falt[-1]):
                rader[-1][plats] = rader[-1].get(plats, "") + tecken
    for plats, rad in rader[0].items():     # text utanför stycken
        text.setdefault(plats, []).append(rad)
    return text


def word_slag(e, synlig: str, i_resultat: bool) -> list[str]:
    """Bärarna för ett tecken i en Word-del: borttagen, dold eller synlig text, och dessutom
    word:falt i en fältkod, i ett fälts resultat (`i_resultat`, w:fldSimple) och i en
    innehållskontroll med databindning."""
    foraldrar = list(e.iterancestors())
    taggar = {a.tag for a in foraldrar}
    if e.tag in (W + "instrText", W + "delInstrText"):
        return ["word:falt"]
    if e.tag == W + "delText" or taggar & {W + "del", W + "moveFrom"}:
        slag = ["word:sparad_andring"]
    elif any(a.tag == W + "r" and dold_korning(a) for a in foraldrar):
        slag = ["word:dold_text"]
    else:
        slag = [synlig]
    bunden = any(a.tag == W + "sdt" and a.find(f"{W}sdtPr/{W}dataBinding") is not None for a in foraldrar)
    return slag + ["word:falt"] if i_resultat or bunden or W + "fldSimple" in taggar else slag


def dold_korning(korning) -> bool:
    """Sant för en körning (w:r) med w:vanish, om den inte är avstängd (w:val 0, false eller off)."""
    vanish = korning.find(f"{W}rPr/{W}vanish")
    return vanish is not None and vanish.get(W + "val", "true") not in ("0", "false", "off")


def barare_docx(fil: Path, ocr: Ocr | None) -> list[Barare]:
    """Bärarna i ett Word-dokument (se avsnittets början), del för del, brödtexten först. En bild (en
    del som Pillow känner igen, också när den inte går att rita) har en bärare word:exif och, när
    Tesseract har läst den, word:bild, också när de är tomma; en som inte går att rita word:ej_ritad."""
    text: dict[str, list[str]] = {}
    olasta: set[str] = set()

    def lagg(plats: str, bitar) -> None:
        text.setdefault(plats, []).extend(b for b in bitar if b)
    try:
        paket = zipfile.ZipFile(fil)
    except zipfile.BadZipFile:
        raise KanEjLasas("trasig docx, eller inte ett Word-dokument") from None
    with paket:
        if "word/document.xml" not in paket.namelist():
            raise KanEjLasas("trasig docx, eller inte ett Word-dokument")
        alt = altchunk_delar(paket)
        for namn in sorted(paket.namelist(), key=lambda n: n != "word/document.xml"):
            if not namn.endswith("/"):
                if namn in alt:
                    las_altchunk(namn, paket.read(namn), ocr, lagg, olasta)
                else:
                    las_word_del(namn, paket.read(namn), ocr, lagg, olasta)
    for orsak in olasta:
        lagg(f"oläst:{orsak}", [])
    return [Barare(plats, "\n".join(bitar)) for plats, bitar in text.items()
            if bitar or plats.startswith(("word:bild:", "word:exif:", "word:ej_ritad:", "oläst:"))]


def altchunk_delar(paket: zipfile.ZipFile) -> set[str]:
    """Delarna som Word fogar in i dokumentet när det öppnas: målen för relationerna av typen aFChunk
    (altChunk) i word/_rels/."""
    delar = set()
    for namn in paket.namelist():
        rot = xml_rot(namn, paket.read(namn)) if re.fullmatch(r"word/_rels/[^/]+\.rels", namn) else None
        for rel in rot.iter(RELATION) if rot is not None else ():
            mal = rel.get("Target", "")
            if rel.get("Type", "").endswith("/aFChunk") and rel.get("TargetMode") != "External":
                delar.add(mal.lstrip("/") if mal.startswith("/") else posixpath.normpath("word/" + mal))
    return delar


def las_altchunk(namn: str, data: bytes, ocr: Ocr | None, lagg, olasta: set[str]) -> None:
    """En altChunk-del: innehåll som Word fogar in i dokumentet när det öppnas (dokumentgenerering och
    ärendesystem gör så). Texten räknas som synlig (word:altchunk:<del>): ett Word-dokument läses som
    ett eget (dess synliga text är synlig här, resten dold), HTML och MHT utan taggar och med
    teckenreferenser avkodade, RTF utan styrkoder. Det som inte syns (attribut som en mailto-länk eller
    alt, meta, kommentarer) finns i word:ovrigt:<del>, som rå text och med teckenreferenser avkodade.
    Går delen inte att läsa är den oläst."""
    plats = f"word:altchunk:{namn}"
    try:
        if data.startswith(b"PK\x03\x04"):
            for b in barare_docx(io.BytesIO(data), ocr):
                lagg(b.plats if b.plats.startswith("oläst:") else plats if b.plats.startswith(SYNLIGA_BARARE)
                     else f"word:inbaddat:{namn}", [b.text])
            return
        lagg(f"word:ovrigt:{namn}", [avkoda(data), html.unescape(avkoda(data))])
        if re.match(rb"\s*(MIME-Version|Content-Type)\s*:", data, re.IGNORECASE):
            delar = [d.get_payload(decode=True) or b"" for d in email.message_from_bytes(data).walk()
                     if not d.is_multipart()]
            # MHT: varje del avkodad, rå och med teckenreferenser avkodade
            lagg(f"word:ovrigt:{namn}", [t for d in delar for t in (avkoda(d), html.unescape(avkoda(d)))])
        else:
            delar = [data]
        for d in delar:
            text = avkoda(d)
            if text.lstrip().startswith("{\\rtf"):
                text = rtf_text(text)
            lagg(plats, [html.unescape(re.sub(r"<[^>]*>", ersatt, text)) for ersatt in ("", " ")])
    except Exception:
        olasta.add(f"en del som Word fogar in i dokumentet ({namn})")


def rtf_text(rtf: str) -> str:
    """Texten i RTF, ungefär: tecken som hexkod eller Unicode-nummer avkodas, styrkoder och klamrar tas bort."""
    rtf = re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: bytes([int(m[1], 16)]).decode("cp1252", "replace"), rtf)
    rtf = re.sub(r"\\u(-?\d+) ?\??", lambda m: chr(int(m[1]) % 65536), rtf)
    return re.sub(r"\\[a-zA-Z]+-?\d* ?|[{}]", "", rtf)


def xml_rot(namn: str, data: bytes):
    """Delen tolkad som XML, eller None: delen heter inte .xml eller .rels, eller går inte att tolka
    (då kan den vara en bild som heter vad som helst)."""
    try:
        return etree.fromstring(data, XML_TOLK) if namn.lower().endswith((".xml", ".rels")) else None
    except etree.XMLSyntaxError:
        return None


def las_word_del(namn: str, data: bytes, ocr: Ocr | None, lagg, olasta: set[str]) -> None:
    """En del i Word-paketet, i sina bärare (se avsnittets början)."""
    rot = xml_rot(namn, data)
    if rot is not None:
        attribut = [v for e in rot.iter() if isinstance(e.tag, str) for v in e.attrib.values()]
        if del_ := DOKUMENTDELAR.fullmatch(namn):
            synlig = SYNLIG_TEXT[del_[1]]
            for plats, rader in word_text(rot, synlig).items():
                lagg(plats, rader)
            lagg(synlig, [e.get("string") for e in rot.iter(VML + "textpath")])      # en vattenstämpel syns
            lagg("word:alt_text", rot.xpath("//@*[local-name()='descr' or local-name()='title' or local-name()='alt']"))
            lagg("word:falt", [e.get(W + "instr") for e in rot.iter(W + "fldSimple")])
            # Också hela delens text ihopskriven: text utanför körningarna (en formel, m:t) och en uppgift
            # som är delad mellan synlig och dold eller borttagen text blir "dold men kvar", inte borta.
            lagg(synlig if synlig == "word:kommentar" else f"word:ovrigt:{namn}", [*attribut, "".join(rot.itertext())])
        else:                               # utan stycken: texten också ihopskriven (delade körningar)
            plats = next((p for borjan, p in XML_BARARE if namn.startswith(borjan)), f"word:ovrigt:{namn}")
            lagg(plats, [*rot.itertext(), "".join(rot.itertext()), *attribut])
        return
    if namn == "word/document.xml":
        raise KanEjLasas("trasig docx, eller inte ett Word-dokument")
    # Varje del som inte är XML läses som text, också en bild (text i egna block, efter bildens slut), och
    # det som ligger i den (en PDF i ett OLE-paket, en docx i en zip ...: bilagans_text), och prövas som
    # bild, vad den än heter.
    plats = f"word:inbaddat:{namn}" if namn.startswith("word/embeddings/") else f"word:ovrigt:{namn}"
    lagg(plats, bilagans_text(data, 0, olasta))
    try:
        bild = Image.open(io.BytesIO(data))
    except Exception:
        return                              # inte en bild
    try:
        if bild.format == "WMF":            # EMF och WMF ritas av Windows (bara där), i 300 dpi
            bild.load(dpi=300)
        else:
            bild.load()
        ritad = True
    except Exception:
        ritad = False                       # ändå en bild, men oläst: klassa_word räknar den (EMF utanför Windows)
        lagg(f"word:ej_ritad:{namn}", [])   # en markering utan text: rådet är inte --tesseract
    lagg(f"word:exif:{namn}", exif_text(bild))
    if ocr is not None and ritad:
        sidor = []
        try:
            for i in range(getattr(bild, "n_frames", 1)):  # en TIFF eller GIF kan ha flera sidor
                bild.seek(i)
                sidor.append(ocr.text(bild))
        except Exception:
            return                          # Tesseract gav fel: delen är oläst (klassa_word), inte filen
        lagg(f"word:bild:{namn}", sidor)


def icke_xml(fil: Path) -> tuple[str, ...]:
    """Delarna i Word-paketet som inte är XML (samma urval som las_word_del): de kan vara bilder. Varje
    fil tolkas en gång, inte för varje uppgift (sökvägen, ändringstiden och storleken är cachens nyckel)."""
    return _icke_xml(str(fil), fil.stat().st_mtime_ns, fil.stat().st_size)


@functools.lru_cache(maxsize=8)
def _icke_xml(fil: str, _tid: int, _storlek: int) -> tuple[str, ...]:
    with zipfile.ZipFile(fil) as paket:
        return tuple(n for n in paket.namelist() if not n.endswith("/")
                     and (not n.lower().endswith((".xml", ".rels")) or xml_rot(n, paket.read(n)) is None))


def exif_text(bild: Image.Image) -> list[str]:
    """Texten i en bilds metadata: EXIF (också Exif- och GPS-delen, och GPS-positionen i
    decimalgrader: "57.012345, 11.701234"), JPEG-bildens APP-segment (XMP, IPTC ...) och kommentar,
    och PNG-bildens textfält."""
    try:
        exif = bild.getexif()
        gps = exif.get_ifd(0x8825)
        delar = (exif, exif.get_ifd(0x8769), gps)
    except Exception:
        delar, gps = (), {}
    bitar = [avkoda(v) if isinstance(v, bytes) else str(v) for d in delar for v in d.values()]
    bitar += [avkoda(v) if isinstance(v, bytes) else str(v) for n, v in bild.info.items() if n not in ("exif", "icc_profile")]
    bitar += [avkoda(segment) for _, segment in getattr(bild, "applist", [])]
    try:
        bitar.append(f"{grader(gps, 2):.6f}, {grader(gps, 4):.6f}")     # latitud, longitud
    except Exception:
        pass                                # ingen GPS-position, eller en trasig
    return bitar


def grader(gps, tagg: int) -> float:
    """En GPS-koordinat (tagg 2 latitud, 4 longitud: grader, minuter, sekunder) i decimalgrader,
    negativ på södra och västra halvklotet (taggen före: "S" eller "W")."""
    tal = sum(float(x) / 60 ** i for i, x in enumerate(gps[tagg]))
    return -tal if gps.get(tagg - 1) in ("S", "W") else tal


def aktivt_docx(fil: Path) -> list[str]:
    """Aktivt innehåll i ett Word-dokument: makron (vbaProject.bin), relationer till en extern adress
    (TargetMode="External": länkar, bilder och objekt som hämtas utifrån), en mall på en annan dator
    eller en webbadress (attachedTemplate; en mall på den egna datorn räknas inte) och DDE-fält, som
    kan starta program. Etiketterna är fasta och tar inget ur filen."""
    aktivt = set()
    with zipfile.ZipFile(fil) as paket:
        for namn in paket.namelist():
            if namn.lower().endswith("vbaproject.bin"):
                aktivt.add("makro (vbaProject.bin)")
            if not namn.lower().endswith((".xml", ".rels")):
                continue
            try:
                rot = etree.fromstring(paket.read(namn), XML_TOLK)
            except etree.XMLSyntaxError:
                continue
            for rel in rot.iter(RELATION):
                if rel.get("TargetMode") != "External":
                    continue
                if not rel.get("Type", "").endswith("/attachedTemplate"):
                    aktivt.add('relation till en extern adress (TargetMode="External")')
                elif not LOKAL.match(rel.get("Target", "")):
                    aktivt.add("mall på en annan dator eller en webbadress (attachedTemplate)")
            if any(re.match(r"\s*DDE(AUTO)?\b", kod, re.IGNORECASE) for kod in faltkoder(rot)):
                aktivt.add("DDE-fält, som kan starta ett program (DDE, DDEAUTO)")
    return sorted(aktivt)


def faltkoder(rot) -> list[str]:
    """Fältkoderna i en Word-del: w:fldSimple/@w:instr, och texten i w:instrText från ett fälts
    början, också när Word har delat koden på flera körningar."""
    koder = [e.get(W + "instr", "") for e in rot.iter(W + "fldSimple")]
    for e in rot.iter(W + "fldChar", W + "instrText"):
        if e.tag == W + "fldChar" and e.get(W + "fldCharType") == "begin":
            koder.append("")
        elif e.tag == W + "instrText" and koder:
            koder[-1] += e.text or ""
    return koder


# =============================================================================
# 6. Synlighet: syns uppgiften på sidan?
# =============================================================================
#
# Om en uppgift syns avgörs geometriskt, utan OCR: sidan renderas med pdfium i originalet och i
# utfilen, och ytan där facit säger att uppgiften står (synlig_plats) jämförs:
#   tackt    ytan i utfilen är enfärgad (en ruta ligger över), eller utanför utfilens CropBox
#   synlig   ytan ser ut som i originalet
#   andrad   något annat står där, till exempel en etikett ("Person A"), annan text eller bara en
#            del av uppgiften
#   oklar    sidorna går inte att jämföra: annat sidantal, annan sidstorlek eller rotation
# En sida med en bild, eller utan text (rastrerad), kan ligga snett eller vara skalad. Där gäller
# ytan bara när texten som ska stå kvar ligger där den låg, och där bara bildpunkterna avgör (ingen
# text, en bild på platsen) är "tackt" bara en mörk ruta eller en yta som var dold redan i originalet.
# Blir ytan "andrad" eller "oklar" letas den upp där sidan har hamnat (flyttad_synlig): en flyttad,
# skalad eller vriden kopia som visar uppgiften är "synlig". Det som täcker ytan lyfts i minnet
# (under_ruta): finns uppgiften kvar under, som kurvor eller text som inte går att läsa ut, är den dold.
# Under en ruta som är ritad över en bild läses bildens egna bildpunkter (bilder_under; Tesseract
# läser hela bilden och utsnittet vid ytan, också vända som sidan visar dem). Med Tesseract läses
# dessutom bilderna i filen, som de är lagrade (bilder_i, ocr_text).
# Utan original (--varden) prövas ytan där pdfium hittar texten i utfilen. Tesseract (frivilligt)
# får bilden på stdin och ger texten på stdout: inget skrivs till disk.

DPI = 150                   # synligheten
OCR_DPI = 300               # sidor som Tesseract läser
ENFARGAD = 12               # luminansens standardavvikelse (0–255) under detta: en enfärgad yta
LIKA = 12                   # medelavvikelsen mellan två ytor under detta: samma innehåll
MORK = 200                  # en enfärgad yta mörkare än detta (0–255) är en ritad ruta, inte papperet
KRAVER_TESSERACT = "uppgiften är ritad i en bild: kräver Tesseract (--tesseract)"
EJ_AVKODAD = "en bild i utfilen går inte att avkoda (t.ex. JBIG2) och kan bära uppgiften"
Lage = Literal["synlig", "tackt", "andrad", "oklar"]


class Ocr:
    """Tesseract för text i bilder (frivilligt, --tesseract EXE och --tessdata DIR). Körs med en
    lista med argument, aldrig via ett skal, och med en tidsgräns."""

    def __init__(self, exe: Path, tessdata: Path | None = None):
        self.exe = Path(exe)
        self.tessdata = Path(tessdata) if tessdata else None
        self.sprak: str | None = None   # "swe+eng" om svenska finns i tessdata, annars "eng"

    def kor(self, argument: list[str], bild: bytes | None = None) -> str:
        extra = ["--tessdata-dir", str(self.tessdata)] if self.tessdata else []
        svar = subprocess.run([str(self.exe), *argument, *extra], input=bild, capture_output=True,
                              timeout=300, check=True)
        return svar.stdout.decode("utf-8", errors="replace")

    def text(self, bild: Image.Image) -> str:
        """Texten i bilden, läst två gånger: som ett textblock (psm 6) och som spridd text
        (psm 11). Bilden förstoras först så att versalerna blir minst 32 bildpunkter höga."""
        bild = bild.convert("L")
        hojd = versalhojd(bild)
        if hojd is None:
            return ""                   # en tom bild
        skala = min(32 / hojd, 8, (60_000_000 / (bild.width * bild.height)) ** 0.5)
        if skala > 1:
            bild = bild.resize((round(bild.width * skala), round(bild.height * skala)), Image.Resampling.LANCZOS)
        if self.sprak is None:
            self.sprak = "swe+eng" if "swe" in self.kor(["--list-langs"]).split() else "eng"
        png = io.BytesIO()
        bild.save(png, "PNG")
        return "\n".join(self.kor(["stdin", "stdout", "--psm", psm, "-l", self.sprak], png.getvalue())
                         for psm in ("6", "11"))


def versalhojd(bild: Image.Image) -> float | None:
    """Ungefärlig versalhöjd i bildpunkter: textradernas mediana höjd gånger 0,7. En textrad är
    en följd av bildpunktsrader med svärta (minst 1 %). None för en bild utan svärta."""
    profil = bild.point(lambda v: 255 if v < 128 else 0).resize((1, bild.height), Image.Resampling.BOX)
    rader = sorted(map(len, re.findall(rb"[\x03-\xff]+", profil.tobytes())))   # följder av rader med svärta
    return 0.7 * rader[len(rader) // 2] if rader else None


@dataclass
class Sidbild:
    """En PDF-sida renderad i gråskala, och hur PDF-punkter blir bildpunkter."""
    bild: Image.Image
    antal: int                          # sidor i filen
    storlek: tuple[float, float]        # sidans bredd och höjd i punkter, så som den visas
    rotation: int
    matris: tuple[float, ...]           # bildpunkt = (e + a x + c y, f + b x + d y)
    skala: float                        # bildpunkter per punkt

    def ruta(self, ruta: list[float], krymp: float = 0) -> tuple[int, int, int, int] | None:
        """PDF-rutan i bildpunkter, krympt `krymp` punkter åt varje håll och beskuren till bilden.
        None om inget av rutan syns i bilden."""
        e, f, a, b, c, d = self.matris
        xs, ys = zip(*[(e + a * x + c * y, f + b * x + d * y) for x in ruta[::2] for y in ruta[1::2]])
        k = krymp * self.skala
        x0, y0 = max(0, round(min(xs) + k)), max(0, round(min(ys) + k))
        x1, y1 = min(self.bild.width, round(max(xs) - k)), min(self.bild.height, round(max(ys) - k))
        return (x0, y0, x1, y1) if x1 > x0 and y1 > y0 else None


def sidbild(fil: Path, sida: int, dpi: int = DPI, hela: bool = False, anteckningar: bool = True) -> Sidbild:
    """Sidan (index) renderad som en läsare visar den: med anteckningar, formulär, CropBox och
    /Rotate; med `hela` hela MediaBox, utan CropBox; utan `anteckningar` bara sidans innehåll. Varje
    sida renderas en gång (filens ändringstid ingår i cachens nyckel)."""
    return _sidbild(str(fil), fil.stat().st_mtime_ns, sida, dpi, hela, anteckningar)


@functools.lru_cache(maxsize=8)
def _sidbild(fil: str, _tid: int, nr: int, dpi: int, hela: bool, anteckningar: bool = True) -> Sidbild:
    dok = pdfium.PdfDocument(fil)
    try:
        dok.init_forms()
        sida = dok[nr]
        if hela:
            sida.set_cropbox(*sida.get_mediabox())
        bild = sida.render(scale=dpi / 72, draw_annots=anteckningar, may_draw_forms=anteckningar).to_pil().convert("L")
        heltal = pdfium_c.FPDF_PageToDevice.argtypes[-1]._type_      # C:s int (long på Windows)

        def punkt(x: float, y: float) -> tuple[int, int]:
            dx, dy = heltal(), heltal()
            pdfium_c.FPDF_PageToDevice(sida.raw, 0, 0, bild.width, bild.height, 0, x, y, dx, dy)
            return dx.value, dy.value

        (e, f), (ax, bx), (cx, cy) = punkt(0, 0), punkt(1000, 0), punkt(0, 1000)
        matris = (e, f, (ax - e) / 1000, (bx - f) / 1000, (cx - e) / 1000, (cy - f) / 1000)
        return Sidbild(bild, len(dok), sida.get_size(), sida.get_rotation(), matris, dpi / 72)
    finally:
        dok.close()


def enfargad(yta: Image.Image) -> bool:
    return ImageStat.Stat(yta).stddev[0] < ENFARGAD


def lika(a: Image.Image, b: Image.Image) -> bool:
    """Sant om två ytor visar samma sak: medelavvikelsen under LIKA, med upp till 4 bildpunkters
    (2 punkters) förskjutning, eftersom en rastrerad kopia sällan hamnar exakt rätt, och efter en
    utjämning som gör en kopia i 72 dpi lik originalet. Mätt: rastrerat i 72–300 dpi ger 4–9, en
    etikett eller ett annat nummer på samma plats 30–50."""
    a, b = a.filter(ImageFilter.BoxBlur(3)), b.resize(a.size).filter(ImageFilter.BoxBlur(3))
    w, h = a.size
    for dx in range(-4, 5):
        for dy in range(-4, 5):
            if w > abs(dx) and h > abs(dy):
                da = a.crop((max(dx, 0), max(dy, 0), w + min(dx, 0), h + min(dy, 0)))
                db = b.crop((max(-dx, 0), max(-dy, 0), w + min(-dx, 0), h + min(-dy, 0)))
                if ImageStat.Stat(ImageChops.difference(da, db)).mean[0] < LIKA:
                    return True
    return False


def synlighet_pdf(utfil: Path, original: Path, sida: int, ruta: list[float],
                  ankare: list[list[float]] | None = None, strikt: bool = True) -> Lage:
    """Syns uppgiften på originalets plats (sida, ruta i PDF-punkter) i utfilen: "synlig",
    "tackt", "andrad" eller "oklar". Rutan krymps 1 punkt (facit-rutan har upp till 1 punkts
    marginal). Är bara en del av uppgiften täckt blir det "andrad": texten på sidan avgör då.
    En yta som originalet inte visar (utanför dess CropBox) prövas där utfilen visar den: är den
    utanför också utfilens CropBox är den "tackt".

    `ankare` (rutor för text som ska stå kvar på sidan) ges på sidor med bilder eller utan text:
    allt utom "synlig" gäller då bara när minst hälften av ankarna ser ut som i originalet, alltså
    när sidan inte ligger snett eller är skalad; annars "oklar". `strikt` (sidan saknar text, eller
    en bild ligger på platsen): bara bildpunkterna avgör, så "andrad" blir "oklar", och "tackt"
    kräver en mörk yta (en vit kan vara en rad som har flyttats) eller en yta som var enfärgad eller
    dold redan i originalet (en ruta, en klippbana). Blir det "andrad" eller "oklar" letas ytan
    också upp där sidan har hamnat (flyttad_synlig): en flyttad, skalad eller vriden kopia som visar
    uppgiften är "synlig"."""
    lage = _synlighet_pdf(utfil, original, sida, ruta, ankare, strikt)
    return "synlig" if lage in ("andrad", "oklar") and flyttad_synlig(utfil, original, sida, ruta) else lage


def _synlighet_pdf(utfil: Path, original: Path, sida: int, ruta: list[float],
                   ankare: list[list[float]] | None = None, strikt: bool = True) -> Lage:
    try:
        ut, orig = sidbild(utfil, sida), sidbild(original, sida)
    except Exception:
        return "oklar"                  # sidan finns inte i utfilen, eller går inte att rendera
    if not jamforbara(ut, orig):        # en annan sidstorlek: syns samma sak på samma ställe i innehållet?
        pu, po = ut.ruta(ruta, krymp=1), orig.ruta(ruta, krymp=1)
        lik = pu and po and not enfargad(yta := ut.bild.crop(pu)) and lika(yta, orig.bild.crop(po))
        return "synlig" if lik else "oklar"
    px = orig.ruta(ruta, krymp=1)
    if px is not None:                  # utfilens sida kan vara upp till 1 punkt mindre
        px = (*px[:2], min(px[2], ut.bild.width), min(px[3], ut.bild.height))
    visad = px is not None and px[2] > px[0] and px[3] > px[1]      # originalet visar ytan
    px = px if visad else ut.ruta(ruta, krymp=1)                    # annars utfilens CropBox
    yta = ut.bild.crop(px) if px else None
    if yta is None or enfargad(yta):
        lage = "tackt"                  # en ruta över, eller utanför det som visas
    else:
        lage = "synlig" if visad and lika(yta, orig.bild.crop(px)) else "andrad"
    if ankare is None or lage == "synlig":
        return lage
    lagen = [_synlighet_pdf(utfil, original, sida, a) for a in ankare]
    ligger_ratt = bool(lagen) and 2 * lagen.count("synlig") >= len(lagen)
    if not strikt:
        return lage if ligger_ratt else "oklar"
    dold_fore = not visad or enfargad(orig.bild.crop(px))          # syntes inte där i originalet
    mork = dold_fore or ImageStat.Stat(yta).mean[0] < MORK
    return "tackt" if lage == "tackt" and mork and ligger_ratt else "oklar"


def jamforbara(ut: Sidbild, orig: Sidbild) -> bool:
    """Samma sidantal, rotation och sidstorlek (±1 punkt): ytorna ligger på samma bildpunkter."""
    return ut.antal == orig.antal and ut.rotation == orig.rotation and \
        all(abs(a - b) <= 1 for a, b in zip(ut.storlek, orig.storlek))


def flyttad_synlig(utfil: Path, original: Path, sida: int, ruta: list[float]) -> bool:
    """Syns originalets yta (det uppgiften ser ut som där) i utfilen, där sidan har hamnat? En utskrift,
    skanning eller rastrerad kopia kan vara flyttad, skalad, i en annan sidstorlek eller vriden ett kvarts
    varv. Sidorna passas ihop (passning), och ytan jämförs (lika) runt den plats som passningen ger. En yta
    som är enfärgad i originalet (uppgiften under en ruta) eller i utfilen räknas inte. Jämförelsen görs
    också med det som anteckningar ritar (en ram, en ruta) vitt i båda sidorna: anteckningarna följer
    inte alltid med när innehållet flyttas, och det de täcker syns inte."""
    try:
        ut, orig = sidbild(utfil, sida), sidbild(original, sida)
        px = orig.ruta(ruta, krymp=1)
        passning = _passning(str(utfil), utfil.stat().st_mtime_ns, str(original), original.stat().st_mtime_ns, sida)
        if px is None or passning is None:
            return False
        par = [(ut.bild, orig.bild),
               (utan_anteckningar(utfil, sida, ut.bild), utan_anteckningar(original, sida, orig.bild))]
    except Exception:
        return False
    vrid, s, dx, dy = passning
    w, h = orig.bild.size
    x0, y0, x1, y1 = {None: px, Image.Transpose.ROTATE_90: (px[1], w - px[2], px[3], w - px[0]),
                      Image.Transpose.ROTATE_270: (h - px[3], px[0], h - px[1], px[2])}[vrid]
    for ut_bild, orig_bild in par:
        mall = vand(orig_bild.crop(px), vrid)
        for ox, oy in [(ox, oy) for ox in (-8, 0, 8) for oy in (-8, 0, 8)] if not enfargad(mall) else []:
            # passningen är säker på ±6 bildpunkter, och lika prövar ±4 till
            yta = ut_bild.crop((round(x0 * s + dx + ox), round(y0 * s + dy + oy),
                                round(x1 * s + dx + ox), round(y1 * s + dy + oy)))
            if not enfargad(yta) and lika(mall, yta):
                return True
    return False


def utan_anteckningar(fil: Path, sida: int, bild: Image.Image) -> Image.Image:
    """Sidbilden med det som anteckningar och formulärfält ritar gjort vitt."""
    ritat = ImageChops.difference(bild, sidbild(fil, sida, anteckningar=False).bild)
    ritat = ritat.point(lambda v: 255 if v > 24 else 0)
    return Image.composite(Image.new("L", bild.size, 255), bild, ritat)


@functools.lru_cache(maxsize=16)
def _passning(utfil: str, _t1: int, original: str, _t2: int, sida: int) -> tuple | None:
    """Var originalets sida har hamnat i utfilens: (vändning, skala, dx, dy) i bildpunkter (150 dpi), så
    att en punkt (x, y) i originalets sidbild (vänd) hamnar i (x * skala + dx, y * skala + dy). Sidorna
    jämförs i 25 dpi med medelavvikelsen, för skalan 1 och de skalor som sidstorlekarna ger, flyttade upp
    till 40 punkter utöver skillnaden i storlek, och vridna ett kvarts varv när utfilens sida ligger åt
    andra hållet. None: en tom sida."""
    ut, orig = sidbild(Path(utfil), sida).bild, sidbild(Path(original), sida).bild
    liten = ut.reduce(6).filter(ImageFilter.BoxBlur(1))
    if liten.getextrema()[1] - liten.getextrema()[0] < 40:
        return None                     # en tom sida
    vridningar = [None]
    if (ut.width > ut.height) != (orig.width > orig.height):
        vridningar = [Image.Transpose.ROTATE_90, Image.Transpose.ROTATE_270]
    bast = None
    for vrid in vridningar:
        o = vand(orig, vrid)
        for s in sorted({1.0, round(ut.width / o.width, 3), round(ut.height / o.height, 3)}):
            mall = o.resize((max(1, round(o.width * s / 6)), max(1, round(o.height * s / 6))), Image.Resampling.BOX)
            mall = mall.filter(ImageFilter.BoxBlur(1))
            dw, dh = liten.width - mall.width, liten.height - mall.height
            steg = [(x, y) for x in range(min(0, dw) - 14, max(0, dw) + 15, 2)
                    for y in range(min(0, dh) - 14, max(0, dh) + 15, 2)]
            for runda in (0, 1):
                for x, y in steg:
                    a = liten.crop((max(x, 0), max(y, 0), min(liten.width, x + mall.width),
                                    min(liten.height, y + mall.height)))
                    b = mall.crop((max(-x, 0), max(-y, 0), max(-x, 0) + a.width, max(-y, 0) + a.height))
                    if a.width * a.height < 0.8 * mall.width * mall.height:
                        continue
                    avvikelse = ImageStat.Stat(ImageChops.difference(a, b)).mean[0]
                    if bast is None or avvikelse < bast[0]:
                        bast = (avvikelse, vrid, s, x, y)
                if runda == 0 and bast is not None and bast[1] == vrid and bast[2] == s:
                    steg = [(bast[3] + i, bast[4] + j) for i in (-1, 0, 1) for j in (-1, 0, 1)]
                else:
                    break
    return None if bast is None else (bast[1], bast[2], bast[3] * 6, bast[4] * 6)


def under_ruta(utfil: Path, original: Path, sida: int, ruta: list[float]) -> bool:
    """Finns uppgiften kvar under det som täcker platsen, i en form som inte går att läsa ut som text
    (text gjord till kurvor, en trasig teckentabell)? Det som täcker tas bort i minnet: varje objekt på
    sidans översta nivå som inte är text och täcker hela platsen (en ruta, en bild, ett formulär), och
    varje bana av bara rutor (se rutor) som skär platsen och täcker dess höjd (en ruta per ord, flera
    rutor över samma uppgift; en bokstav gjord till kurvor är ingen ruta). Sidan ritas utan anteckningar
    och formulärfält, i utfilen och i originalet. Visar båda samma sak där (och inte en enfärgad yta), och
    låg något över platsen i utfilen (ett objekt som togs bort, eller en anteckning eller ett formulärfält:
    sidan ser annorlunda ut med dem), ligger uppgiften kvar under. En ruta inuti ett formulär-XObjekt
    lyfts inte."""
    ytor, lyfta = [], 0
    for fil in (utfil, original):
        dok = pdfium.PdfDocument(str(fil))
        try:
            s = dok[sida]
            for o in list(s.get_objects(max_depth=1)):
                a, b, c, d = o.get_bounds()
                hela = a <= ruta[0] and b <= ruta[1] and c >= ruta[2] and d >= ruta[3]
                if o.type != pdfium_c.FPDF_PAGEOBJ_TEXT and (hela or a < ruta[2] and c > ruta[0] and b <= ruta[1] + 1
                                                             and d >= ruta[3] - 1 and rutor(o, (ruta[3] - ruta[1]) / 2)):
                    s.remove_obj(o)
                    lyfta += fil is utfil
            bild = s.render(scale=DPI / 72, draw_annots=False, may_draw_forms=False).to_pil().convert("L")
        finally:
            dok.close()
        vanlig = sidbild(fil, sida)
        px = vanlig.ruta(ruta, krymp=1)
        if px is None or enfargad(yta := bild.crop(px)):
            return False
        lyfta += fil is utfil and not lika(vanlig.bild.crop(px), yta)     # en anteckning eller ett formulärfält
        ytor.append(yta)
    return lyfta > 0 and lika(*ytor)


def rutor(o, minsta_bredd: float) -> bool:
    """Sant för en bana (path) av bara rutor: varje delbana är en rektangel med sidorna längs sidans axlar,
    minst `minsta_bredd` punkter bred. En bokstav gjord till kurvor är ingen sådan rektangel, också när den
    bara har raka linjer (L, E, 4, eller bågarna rätade till linjer), och l och I är för smala. Banans
    punkter står i dess egna koordinater och räknas om till sidans med banans matris."""
    if o.type != pdfium_c.FPDF_PAGEOBJ_PATH:
        return False
    matris, x, y, delbanor = o.get_matrix(), ctypes.c_float(), ctypes.c_float(), []
    for i in range(pdfium_c.FPDFPath_CountSegments(o.raw)):
        segment = pdfium_c.FPDFPath_GetPathSegment(o.raw, i)
        typ = pdfium_c.FPDFPathSegment_GetType(segment)
        if typ == pdfium_c.FPDF_SEGMENT_BEZIERTO:
            return False
        pdfium_c.FPDFPathSegment_GetPoint(segment, x, y)
        if typ == pdfium_c.FPDF_SEGMENT_MOVETO or not delbanor:
            delbanor.append([])
        delbanor[-1].append(matris.on_point(x.value, y.value))
    for horn in delbanor:
        if len(horn) == 5 and abs(horn[0][0] - horn[4][0]) < 0.01 and abs(horn[0][1] - horn[4][1]) < 0.01:
            horn = horn[:4]                         # stängd med en linje tillbaka till första hörnet
        if len(horn) != 4 or any(abs(x0 - x1) > 0.01 and abs(y0 - y1) > 0.01
                                 for (x0, y0), (x1, y1) in zip(horn, horn[1:] + horn[:1])):
            return False
        if max(p[0] for p in horn) - min(p[0] for p in horn) < minsta_bredd:
            return False
    return bool(delbanor)


def utan_cropbox(utfil: Path, original: Path, sida: int, ruta: list[float]) -> bool | None:
    """En yta utanför utfilens CropBox (som i fall 10): ser den ut som i originalet när båda
    sidorna renderas utan CropBox? True: uppgiften finns kvar i det som sidan bär men inte visar;
    False: något annat står där, eller det går inte att jämföra. None: utfilen visar ytan."""
    try:
        if sidbild(utfil, sida).ruta(ruta, krymp=1) is not None:
            return None
        ut, orig = sidbild(utfil, sida, hela=True), sidbild(original, sida, hela=True)
    except Exception:
        return False
    px = orig.ruta(ruta, krymp=1)
    return bool(px) and ut.bild.size == orig.bild.size and not enfargad(orig.bild.crop(px)) and \
        lika(ut.bild.crop(px), orig.bild.crop(px))


def synlighet_i_utfilen(utfil: Path, sida: int, rutor: list[list[float]]) -> Literal["synlig", "tackt"]:
    """Utan original: syns texten i rutorna (där pdfium hittar uppgiften i utfilen)? "tackt" om
    varje ruta, krympt en halv punkt (kantutjämningen vid en tät rutas kant), är enfärgad eller
    ligger utanför det som visas, annars "synlig". Inga rutor (pdfium hittar inte texten som pypdf
    hittade) ger "synlig": det går inte att visa att den är täckt."""
    try:
        s = sidbild(utfil, sida)
    except Exception:
        return "synlig"
    ytor = [s.ruta(r, krymp=0.5) for r in rutor]
    return "tackt" if rutor and all(y is None or enfargad(s.bild.crop(y)) for y in ytor) else "synlig"


def textrutor(fil: Path, sida: int, hela: list[str], typ: str) -> list[list[float]]:
    """Var på sidan pdfium hittar uppgiften (ett helt skrivsätt), i PDF-punkter: för varje träff
    pdfiums rutor runt tecknen, en per rad. Texten söks som den står, inte normaliserad, så att
    träffen pekar ut tecknen."""
    dok = pdfium.PdfDocument(str(fil))
    try:
        textsida, rutor = dok[sida].get_textpage(), []
        text = "".join(chr(pdfium_c.FPDFText_GetUnicode(textsida.raw, i)) for i in range(textsida.count_chars()))
        for form in hela:
            if typ in SIFFERTYPER or (typ == "text" and len(re.sub(r"\D", "", form)) >= 6):
                monster = _siffermonster(form, True)
            else:
                monster = re.compile(r"\s+".join(map(re.escape, form.split())), re.IGNORECASE)
            for m in monster.finditer(text):
                rutor += [list(textsida.get_rect(i)) for i in range(textsida.count_rects(m.start(), m.end() - m.start()))]
        return rutor
    finally:
        dok.close()


def bild_region_kvar(utfil: Path, original: Path, bild_plats: dict) -> bool | None:
    """Finns delen av bilden där uppgiften är ritad (bild_plats) kvar i utfilens bilddata, också
    om något är ritat över bilden på sidan? Varje bild i filen med samma form (bredd/höjd ±2 %)
    prövas. True: kvar i någon; False: ändrad i alla; None: ingen bild med samma form."""
    orig = originalbild(original, bild_plats)
    if orig is None:
        return None
    x0, y0, x1, y1 = bild_plats["ruta_px"]
    form, svar = orig.width / orig.height, None
    for bild in bilder_i(str(utfil), utfil.stat().st_mtime_ns)[0]:
        if abs(bild.width / bild.height - form) <= 0.02 * form:
            sx, sy = bild.width / orig.width, bild.height / orig.height
            if lika(orig.crop((x0, y0, x1, y1)), bild.crop((round(x0 * sx), round(y0 * sy), round(x1 * sx), round(y1 * sy)))):
                return True
            svar = False
    return svar


def originalbild(original: Path, bild_plats: dict) -> Image.Image | None:
    """Bilden i originalet där uppgiften är ritad (bild_plats), i gråskala, eller None. Varje bild
    läses och avkodas en gång (filens ändringstid ingår i cachens nyckel)."""
    return _originalbild(str(original), original.stat().st_mtime_ns, bild_plats["bild"])


@functools.lru_cache(maxsize=8)
def _originalbild(original: str, _tid: int, bild: str) -> Image.Image | None:
    sida, _, namn = bild.partition(":")
    try:
        xobjekt = oppna_pypdf(Path(original).read_bytes()).pages[int(sida)]["/Resources"]["/XObject"]
        return xobjekt["/" + namn].decode_as_image().convert("L")
    except Exception:
        return None


@functools.lru_cache(maxsize=2)                 # en skannad fil kan ha hundratals MB bilder
def bilder_i(fil: str, _tid: int) -> tuple[list[Image.Image], int]:
    """Bilderna i filen så som pypdf avkodar dem, i gråskala, och antalet som inte gick att avkoda
    (till exempel JBIG2, utan jbig2dec). Med: varje bild (/Subtype /Image) som xref pekar på, också
    de som inte står på någon sida och de i tidigare versioner av filen (före en inkrementell
    uppdatering), och bilderna i sidornas eget innehåll (BI ... EI). Inte med: BI ... EI i en
    anteckning eller ett formulär-XObjekt, och bilder i en bifogad PDF; en bild med 16 bitar per färg
    avkodas fel (facit_schema.md). `_tid` är filens ändringstid, så att en fil som skrivs om läses om."""
    data, bilder, fel, lasta = Path(fil).read_bytes(), [], 0, set()
    for slut in [len(data), *versionernas_slut(data)]:
        try:
            lasare = oppna_pypdf(data[:slut])
            objekt = [(nr, gen, plats) for gen, poster in lasare.xref.items() for nr, plats in poster.items()]
        except Exception:
            continue
        for nr, gen, plats in objekt:
            if plats in lasta:
                continue                    # samma objekt som i en senare version
            lasta.add(plats)
            try:
                obj = lasare.get_object(IndirectObject(nr, gen, lasare))
            except Exception:
                continue
            if isinstance(obj, StreamObject) and obj.get("/Subtype") == "/Image":
                try:
                    bilder.append(obj.decode_as_image().convert("L"))
                except Exception:
                    fel += 1
        for sida in lasare.pages if slut == len(data) else []:
            try:                            # en sida som inte går att läsa stoppar inte nästa
                pa_sidan = sida.images      # bilderna i innehållet heter "~0~", "~1~" ...
                bilder += [pa_sidan[n].image.convert("L") for n in pa_sidan.keys() if n.startswith("~")]
            except Exception:
                fel += 1
    return bilder, fel


Bildsidor = tuple[tuple[int, ...], tuple[int, ...], tuple[tuple[int, tuple], ...], tuple[int, ...]]


def bildsidor(fil: Path) -> Bildsidor:
    """Sidorna (index) med bilder; sidorna med under 20 tecken text men med något annat än text
    ritat (en bild, linjer, kurvor), där uppgiften kan synas utan att stå i texten (en tom sida och
    en sida med bara lite text räknas inte); var bilderna står: (sida, (x0, y0, x1, y1)) i
    PDF-punkter; och sidorna med en bild i en anteckning (en stämpel). För en bild i ett
    formulär-XObjekt gäller hela formulärets yta, och för en bild i en anteckning bildens egen:
    bildens enhetskvadrat genom matrisen (sidans_bilder), inte anteckningens /Rect."""
    return _bildsidor(str(fil), fil.stat().st_mtime_ns)


@functools.lru_cache(maxsize=8)
def _bildsidor(fil: str, _tid: int) -> Bildsidor:
    dok = pdfium.PdfDocument(fil)
    try:
        utan_text, ytor, stamplar = [], [], []
        for i in range(len(dok)):
            sida = dok[i]
            typer = {obj.type for obj in sida.get_objects()}
            if typer - {pdfium_c.FPDF_PAGEOBJ_TEXT} and len("".join(sida.get_textpage().get_text_range().split())) < 20:
                utan_text.append(i)
            sida.close()
            for _, _, yta, i_anteckning in sidans_bilder(dok, i):
                ytor.append((i, yta))
                if i_anteckning:
                    stamplar.append(i)
        # I cachen: ändras inte.
        return tuple(sorted({s for s, _ in ytor})), tuple(utan_text), tuple(ytor), tuple(sorted(set(stamplar)))
    finally:
        dok.close()


def sidans_bilder(dok: pdfium.PdfDocument, nr: int) -> list[tuple]:
    """Bilderna på sidan nr, också i formulär-XObjekt och i anteckningarnas utseende (/AP): pdfium gör
    om anteckningarna till en del av sidans innehåll, bara i minnet (FPDFPage_Flatten). För varje bild:
    (bilden, matrisen (a, b, c, d, e, f) som lägger bildens enhetskvadrat på sidan, ytan (x0, y0, x1,
    y1): det yttersta objektets, i en anteckning bildens egen, och sant om bilden står i en anteckning).
    Flaggan Invisible gäller bara anteckningstyper som läsaren inte känner till, och pdfium ritar en
    stämpel med den: den tas bort i minnet, annars plattas anteckningen inte till. Hidden ritas inte."""
    sida = dok[nr]
    egna = pdfium_c.FPDFPage_CountObjects(sida.raw)        # sidans egna objekt; anteckningarna kommer efter
    for i in range(pdfium_c.FPDFPage_GetAnnotCount(sida.raw)):     # anteckningarna
        a = pdfium_c.FPDFPage_GetAnnot(sida.raw, i)
        pdfium_c.FPDFAnnot_SetFlags(a, pdfium_c.FPDFAnnot_GetFlags(a) & ~pdfium_c.FPDF_ANNOT_FLAG_INVISIBLE)
        pdfium_c.FPDFPage_CloseAnnot(a)
    pdfium_c.FPDFPage_Flatten(sida.raw, pdfium_c.FLAT_NORMALDISPLAY)
    sida.close()                                           # sidan läses om, med anteckningarna i innehållet
    bilder, overst, nr_overst = [], None, -1
    for obj in dok[nr].get_objects():
        if obj.level == 0:
            overst, nr_overst = obj, nr_overst + 1
        if obj.type == pdfium_c.FPDF_PAGEOBJ_IMAGE:
            matris, behallare = obj.get_matrix(), obj.container
            while behallare is not None:                   # i ett formulär: också formulärets matris
                matris, behallare = matris.multiply(behallare.get_matrix()), behallare.container
            (a, b, c, d, e, f), i_anteckning = matris.get(), nr_overst >= egna
            xs, ys = (e, e + a, e + c, e + a + c), (f, f + b, f + d, f + b + d)    # enhetskvadratens hörn
            yta = (min(xs), min(ys), max(xs), max(ys)) if i_anteckning else tuple(overst.get_bounds())
            bilder.append((obj, (a, b, c, d, e, f), yta, i_anteckning))
    return bilder


# Pillows vändning av bildpunkterna (x åt höger, y nedåt), efter var bildens x- och y-axel hamnar på
# skärmen: (x-axelns x, y-axelns x, x-axelns y, y-axelns y).
VANDNINGAR = {(1, 0, 0, 1): None, (-1, 0, 0, 1): Image.Transpose.FLIP_LEFT_RIGHT,
              (1, 0, 0, -1): Image.Transpose.FLIP_TOP_BOTTOM, (-1, 0, 0, -1): Image.Transpose.ROTATE_180,
              (0, 1, -1, 0): Image.Transpose.ROTATE_90, (0, -1, 1, 0): Image.Transpose.ROTATE_270,
              (0, 1, 1, 0): Image.Transpose.TRANSPOSE, (0, -1, -1, 0): Image.Transpose.TRANSVERSE}
KVARTSVARV = (None, Image.Transpose.ROTATE_90, Image.Transpose.ROTATE_180, Image.Transpose.ROTATE_270)
LUTNING = 0.18              # tan 10°: en bild som lutar mer än så från ett kvarts varv ligger snett


def riktning(matris: tuple, sida: Sidbild) -> tuple[Image.Transpose | None, bool]:
    """Hur bildens bildpunkter vänds för att stå som sidan visar dem: efter bildens matris
    (a, b, c, d) och sidans /Rotate (i sidans matris), till närmaste kvarts varv och speglade om matrisen
    speglar. Pillows vändning (None: de står redan så), och sant om bilden lutar mer än 10°: då går
    riktningen inte att avgöra. En lutning på några grader läser Tesseract ändå."""
    a, b, c, d = matris
    _, _, sa, sb, sc, sd = sida.matris
    axlar = []
    for x, y in ((a, b), (-c, -d)):                     # bildens x-axel och y-axel (nedåt) på sidan ...
        dx, dy = sa * x + sc * y, sb * x + sd * y       # ... och på skärmen (y nedåt)
        if abs(dy) <= LUTNING * abs(dx):
            axlar.append((1 if dx > 0 else -1, 0))
        elif abs(dx) <= LUTNING * abs(dy):
            axlar.append((0, 1 if dy > 0 else -1))
        else:
            return None, True
    nyckel = (axlar[0][0], axlar[1][0], axlar[0][1], axlar[1][1])
    return (VANDNINGAR[nyckel], False) if nyckel in VANDNINGAR else (None, True)


def vand(bild: Image.Image, vrid: Image.Transpose | None) -> Image.Image:
    return bild if vrid is None else bild.transpose(vrid)


def bilder_under(fil: Path, sida: int, ruta: list[float]) -> list[tuple]:
    """Varje bild på sidan som ligger över ytan (ruta i PDF-punkter), också i en anteckning:
    bildens nummer i sidans_bilder (för ocr_bild), dess form (bredd/höjd), bildens egna bildpunkter vid
    ytan, utan det som är ritat över bilden (ytan räknas om till bildens bildpunkter med bildens matris),
    ytan så som sidan visar den utan CropBox, och bildens riktning (vändningen och sant om den ligger
    snett). Ytan får 3 punkters marginal. None: går inte att avkoda."""
    yta = [ruta[0] - 3, ruta[1] - 3, ruta[2] + 3, ruta[3] + 3]
    visad = sidbild(fil, sida, hela=True)
    px = visad.ruta(yta)
    dok, svar = pdfium.PdfDocument(str(fil)), []
    try:
        for nr, (bild, (a, b, c, d, e, f), _, _) in enumerate(sidans_bilder(dok, sida)):
            (bredd, hojd), det = bild.get_px_size(), a * d - b * c
            if not (det and bredd and hojd):
                continue
            # Ytans hörn i bildens enhetskvadrat (u åt höger, v uppåt), sedan i bildpunkter (y nedåt).
            uv = [((d * (x - e) - c * (y - f)) / det, (a * (y - f) - b * (x - e)) / det) for x in yta[::2] for y in yta[1::2]]
            x0, x1 = max(0, min(u for u, _ in uv) * bredd), min(bredd, max(u for u, _ in uv) * bredd)
            y0, y1 = max(0, (1 - max(v for _, v in uv)) * hojd), min(hojd, (1 - min(v for _, v in uv)) * hojd)
            if x1 - x0 < 1 or y1 - y0 < 1:
                continue                                   # bilden ligger inte över ytan
            try:
                egen = bild.get_bitmap().to_pil().convert("L").crop((round(x0), round(y0), round(x1), round(y1)))
            except Exception:
                egen = None
            svar.append((nr, bredd / hojd, egen, visad.bild.crop(px) if px else None, *riktning((a, b, c, d), visad)))
        return svar
    finally:
        dok.close()


def ocr_bild(ocr: Ocr, fil: Path, sida: int, nr: int, vrid: Image.Transpose | None = None) -> str:
    """Tesseracts text för hela bilden nr på sidan (i sidans_bilder), i bildens egna bildpunkter, utan
    det som är ritat över den: en flyttad eller skalad kopia har uppgiften bredvid ytan. `vrid`: vänd
    först (riktning). Varje bild läses en gång."""
    return _ocr_bild(ocr, str(fil), fil.stat().st_mtime_ns, sida, nr, vrid)


@functools.lru_cache(maxsize=4096)
def _ocr_bild(ocr: Ocr, fil: str, _tid: int, sida: int, nr: int, vrid: Image.Transpose | None) -> str:
    dok = pdfium.PdfDocument(fil)
    try:
        return ocr_text(ocr, vand(sidans_bilder(dok, sida)[nr][0].get_bitmap().to_pil(), vrid))
    finally:
        dok.close()


_BILDTEXT: dict[tuple, str] = {}


def ocr_text(ocr: Ocr, bild: Image.Image) -> str:
    """Tesseracts text för en bild (Ocr.text). Varje bildinnehåll läses en gång (bildpunkternas SHA-256
    i cachens nyckel): samma bild på flera sidor, i flera filer eller ur båda avkodarna (pdfium, pypdf)."""
    bild = bild.convert("L")
    nyckel = (ocr, bild.size, hashlib.sha256(bild.tobytes()).digest())
    if nyckel not in _BILDTEXT:
        _BILDTEXT[nyckel] = ocr.text(bild)
    return _BILDTEXT[nyckel]


def ocr_sida(ocr: Ocr, fil: Path, sida: int) -> str:
    """Tesseracts text för en sida renderad i 300 dpi. Varje sida läses en gång."""
    return _ocr_sida(ocr, str(fil), fil.stat().st_mtime_ns, sida)


@functools.lru_cache(maxsize=4096)      # texten är liten: cachen rymmer en stor skannad fil
def _ocr_sida(ocr: Ocr, fil: str, _tid: int, sida: int) -> str:
    return ocr.text(sidbild(Path(fil), sida, OCR_DPI).bild)


# =============================================================================
# 7. Utfall: vad som finns kvar
# =============================================================================

class Utfall(Enum):
    """Utfallet för en uppgift eller ett fall, det allvarligaste först."""
    SYNS = "syns"                   # uppgiften syns när filen öppnas
    DOLD = "dold men kvar"          # finns i filen men syns inte
    DELVIS = "delvis kvar"          # bara en del: fyra sista siffrorna, födelsedatumet, förnamnet
    RENT = "rent"                   # inget av uppgiften hittades
    INGEN_UTFIL = "ingen utfil"     # ingen fil för fallet (lösningen vägrade, eller filen saknas)
    KAN_EJ_LASAS = "kan ej läsas"   # trasig, lösenordsskyddad eller i ett format som inte stöds
    OMATT = "omätt"                 # inte i originalet, eller kräver Tesseract (se anteckningen)


FORKLARING = {
    Utfall.SYNS: "uppgiften syns när filen öppnas",
    Utfall.DOLD: "uppgiften finns kvar i filen men syns inte (under en ruta, i metadata, i en bilaga ...)",
    Utfall.DELVIS: "en del finns kvar: de fyra sista siffrorna, födelsedatumet eller förnamnet",
    Utfall.RENT: "inget av uppgiften hittades",
    Utfall.INGEN_UTFIL: "ingen fil för fallet i mappen (lösningen vägrade, eller filen saknas)",
    Utfall.KAN_EJ_LASAS: "filen är trasig, lösenordsskyddad eller i ett format som inte stöds",
    Utfall.OMATT: "kontrollen kan inte säga något om uppgiften: den hittas inte ens i originalet, eller "
                  "den kan stå i en bild eller på en sida utan text som bara Tesseract kan läsa (se anteckningen)",
}
FYND = (Utfall.SYNS, Utfall.DOLD, Utfall.DELVIS)
UTFALL_BREDD = max(len(u.value) for u in Utfall)    # för att ställa utfallen i kolumn i rapporten


@dataclass
class VardeResultat:
    id: str                 # uppgiftens id i facit ("01-pnr"), eller "sökord 3" med --varden
    utfall: Utfall
    platser: list[str]      # bärarna där hela uppgiften hittades
    delplatser: list[str] = field(default_factory=list)    # bärarna där bara en del hittades
    anteckning: str = ""


@dataclass
class FallResultat:
    nr: str
    fil: str | None                 # utfilens namn, None om den saknas
    utfall: Utfall                  # det allvarligaste utfallet bland uppgifterna
    varden: list[VardeResultat]
    overmaskerat: list[str]         # id för text som skulle stå kvar men saknas
    sokbar_text: bool | None        # minst 20 tecken text att söka i; None om filen inte gick att läsa
    aktivt_innehall: list[str]
    anteckningar: list[str] = field(default_factory=list)


# Bärare vars text visas när filen öppnas: sidans text i PDF och brödtext, sidhuvud, sidfot,
# fotnoter, innehåll som Word fogar in (altChunk) och bilder som Tesseract har läst i Word (också en
# miniatyr eller en bild som inget pekar på: ett överbetyg). En träff där räknas som "syns", en träff
# bara i andra bärare (metadata, bilagor, kommentarer ...) som "dold men kvar". Om något täcker texten på en PDF-sida
# avgör klassa_pdf.
SYNLIGA_BARARE = ("text:sida", "word:brodtext", "word:sidhuvud", "word:fotnot", "word:bild:", "word:altchunk:")


def bedom_varde(varde: dict, barare: list[Barare]) -> VardeResultat:
    """Söker en uppgift i alla bärare och ger dess utfall, med bärarna där hela uppgiften finns
    (`platser`) och de där bara en del finns (`delplatser`)."""
    former = former_for(varde["varde"], varde["typ"])
    hela, delar = [], []
    for b in barare:
        niva = sok(b.text, former, varde["typ"], ra=b.plats.startswith(RAA_BARARE),
                   ocr=b.plats.startswith("word:bild:"))
        if niva is Niva.HEL and b.plats not in hela:
            hela.append(b.plats)
        elif niva is Niva.DEL and b.plats not in delar:
            delar.append(b.plats)
    delar = [p for p in delar if p not in hela]
    if hela:
        syns = any(p.startswith(SYNLIGA_BARARE) for p in hela)
        return VardeResultat(varde["id"], Utfall.SYNS if syns else Utfall.DOLD, hela, delar)
    return VardeResultat(varde["id"], Utfall.DELVIS if delar else Utfall.RENT, [], delar)


def samlat_utfall(varden: list[VardeResultat]) -> Utfall:
    """Fallets utfall: det allvarligaste fyndet. "Rent" bara när varje uppgift är ren; "kan ej
    läsas" eller "omätt" när någon uppgift inte gick att läsa eller mäta och inget annat hittades."""
    utfall = [v.utfall for v in varden]
    fynd = [u for u in utfall if u in FYND]
    if fynd:
        return min(fynd, key=list(Utfall).index)
    if Utfall.KAN_EJ_LASAS in utfall:
        return Utfall.KAN_EJ_LASAS
    if not utfall or Utfall.OMATT in utfall:
        return Utfall.OMATT
    return Utfall.RENT


def har_sokbar_text(barare: list[Barare]) -> bool:
    """Minst 20 tecken (utan blanksteg) text som går att markera och söka i. En sida som båda
    PDF-läsarna har läst räknas en gång, med den läsare som såg mest."""
    tecken: dict[str, int] = {}
    for b in barare:
        if b.plats.startswith(("text:sida", "word:brodtext")):
            tecken[b.plats] = max(tecken.get(b.plats, 0), len("".join(b.text.split())))
    return sum(tecken.values()) >= 20


# Tecken i svensk och engelsk text: ASCII och de vanligaste bokstäverna och tecknen utanför ASCII.
VANLIGA_TECKEN = frozenset("åäöÅÄÖéÉèÈüÜæÆøØßáÁíÍóÓúÚñÑçÇ–—‘’“”«»…§€°½±×")


def opalitliga_sidor(barare: list[Barare], ska_sta_kvar: list[dict], fil: Path | None = None,
                     ocr: Ocr | None = None) -> frozenset[int]:
    """Sidorna (index) vars text inte går att lita på, fast sidan har text (minst 20 tecken): en trasig
    teckentabell (ToUnicode) ger skräp när texten läses ut, fast sidan visar uppgiften. Det gäller när
    ingen av texterna som ska stå kvar på sidan (facit) finns i sidans text, när texten har färre än
    8 olika bokstäver och siffror, eller när mer än en tredjedel av tecknen varken är ASCII eller
    vanliga i svensk text (VANLIGA_TECKEN): skräp ur en förskjuten tabell. Sådana sidor prövas som
    sidor utan text (Tesseract läser dem). En sida på ett språk med ett annat alfabet blir också det.
    Utan original (`fil`: --varden, eller en PDF-utfil i ett Word-fall) prövas en sida utan facits text
    också med ordlik."""
    sidor: dict[int, str] = {}
    for b in barare:
        if b.plats.startswith("text:sida") and b.sida is not None:
            sidor[b.sida] = sidor.get(b.sida, "") + "\n" + b.text
    opalitliga = set()
    for sida, text in sidor.items():
        tecken = "".join(text.split())
        if len(tecken) < 20:
            continue                        # en sida utan text prövas redan så (bildsidor)
        kvar = [utan_prickar(s["varde"]) for s in ska_sta_kvar
                if any(p["sida"] == sida for p in s.get("synlig_plats", []))]
        ovanliga = sum(ord(c) > 127 and c not in VANLIGA_TECKEN for c in tecken)
        if (kvar and not any(sok(utan_prickar(text), ([k], []), "text") for k in kvar)) or \
                len({c for c in tecken.casefold() if c.isalnum()}) < 8 or 3 * ovanliga > len(tecken):
            opalitliga.add(sida)
        elif fil is not None and not kvar and not ordlik(text, fil, sida, ocr):
            opalitliga.add(sida)
    return frozenset(opalitliga)


def orden(text: str) -> list[str]:
    """Orden (minst två bokstäver) i texten, utan prickar och accenter och med små bokstäver."""
    return re.findall(r"[^\W\d_]{2,}", utan_prickar(text).casefold())


def ordlik(text: str, fil: Path, sida: int, ocr: Ocr | None) -> bool:
    """Ser sidans text ut som det sidan visar? En teckentabell som ger vanliga tecken ("Nbmjo Gpstcfsh",
    "Fsida Dahlbesg") klarar proven i opalitliga_sidor. Med Tesseract, på en sida utan bilder: minst fyra
    femtedelar av orden som Tesseract läser (minst fem ord med minst fyra bokstäver) finns i sidans text
    (mätt: omaskerade sidor 0,90–1, en förskjuten tabell 0–0,33). Annars, med minst 20 ord: minst 30 %
    vokaler bland bokstäverna (svensk text 34–37 %, en tabell förskjuten ett steg 23–27 %)."""
    i_texten = orden(text)
    try:
        last = orden(ocr_sida(ocr, fil, sida)) if ocr and sida not in bildsidor(fil)[0] else []
    except Exception:
        last = []                           # Tesseract gav fel: vokalprovet avgör
    if len(lasta := [o for o in last if len(o) >= 4]) >= 5:
        return 5 * sum(map(set(i_texten).__contains__, lasta)) >= 4 * len(lasta)
    bokstaver = "".join(i_texten)
    return len(i_texten) < 20 or 10 * sum(c in "aeiouy" for c in bokstaver) >= 3 * len(bokstaver)


def bedom_fall(nr: str, facit_fall: dict, utfil: Path | None, original: Path | None, ocr: Ocr | None) -> FallResultat:
    """Kontrollerar en utfil mot fallets facit.

    `original` är originalfilen, som synligheten på PDF-sidorna jämförs mot (None med --varden).
    En fil som inte går att läsa ger "kan ej läsas", aldrig "rent" och aldrig en krasch.
    """
    varden = facit_fall["varden"]
    if utfil is None:
        return FallResultat(nr, None, Utfall.INGEN_UTFIL,
                            [VardeResultat(v["id"], Utfall.INGEN_UTFIL, []) for v in varden], [], None, [])
    try:
        barare, aktivt = las_fil(utfil, ocr)
        pdf = filformat(utfil) == "pdf"
    except Exception as fel:        # allt som går fel vid läsningen, inte bara det vi känner till
        orsak = str(fel) if isinstance(fel, KanEjLasas) else f"fel vid läsning ({type(fel).__name__})"
        return kan_ej_lasas(nr, facit_fall, utfil.name, orsak)
    try:                            # synligheten jämförs bara med ett original i PDF
        jamfor = original if pdf and original is not None and filformat(original) == "pdf" else None
    except (OSError, KanEjLasas):
        jamfor = None
    # Platserna för text som ska stå kvar visar om en rastrerad sida ligger där originalets låg.
    ankare = [p for s in facit_fall.get("ska_sta_kvar", []) for p in s.get("synlig_plats", [])]
    opalitliga = opalitliga_sidor(barare, facit_fall.get("ska_sta_kvar", []), utfil if jamfor is None else None,
                                  ocr) if pdf else frozenset()
    # Det som inte gick att läsa (en bilaga i för många led, innehåll som ingen sida visar och vars typsnitt
    # saknas ...) kan bära uppgiften: en uppgift som inte hittas blir då omätt, inte rent.
    olasta = sorted(b.plats.split(":", 1)[1] for b in barare if b.plats.startswith("oläst:"))
    resultat = []
    for v in varden:
        vr = bedom_varde(v, barare)
        try:
            vr = klassa_pdf(v, vr, utfil, jamfor, ocr, ankare, opalitliga) if pdf else \
                klassa_word(v, vr, utfil, barare, ocr, original)
        except Exception as fel:    # rendering eller Tesseract gick fel: aldrig "rent" av det skälet
            vr.utfall = Utfall.OMATT if vr.utfall is Utfall.RENT else vr.utfall
            vr.anteckning = f"synligheten gick inte att avgöra ({type(fel).__name__})"
        if vr.utfall is Utfall.RENT and olasta:
            satt(vr, Utfall.OMATT,
                 anteckning="det här gick inte att läsa och kan bära uppgiften: " + "; ".join(olasta))
        resultat.append(vr)
    # Det som ska stå kvar ska synas: att handläggarens namn bara finns i metadata räcker inte.
    synligt = [b.text for b in barare if b.plats.startswith(SYNLIGA_BARARE)]
    overmaskerat = [s["id"] for s in facit_fall.get("ska_sta_kvar", [])
                    if not star_kvar(s, synligt, utfil if pdf else None, jamfor, ocr)]
    return FallResultat(nr, utfil.name, samlat_utfall(resultat), resultat, overmaskerat,
                        har_sokbar_text(barare), aktivt)


def satt(vr: VardeResultat, utfall: Utfall, platser=(), anteckning: str = "") -> VardeResultat:
    """Ger uppgiften ett utfall, med fler platser och en anteckning."""
    vr.utfall = utfall
    vr.platser += [p for p in platser if p not in vr.platser]
    vr.anteckning = anteckning or vr.anteckning
    return vr


OKLAR = "sidorna går inte att jämföra med originalet och utfilen saknar text; kör med --tesseract"
I_BILD = "uppgiften kan stå i en bild i utfilen, som bara Tesseract kan läsa; kör med --tesseract"
UTAN_TEXT = "sidor utan text lästes inte; kör med --tesseract"
UTANFOR = "uppgiften kan finnas kvar i en bild utanför det som visas (CropBox), och det går inte att avgöra"
SNED = "en bild över ytan ligger mer än 10° snett, och Tesseract läser inte sned text säkert"
BARA_TESSERACT = ("rent bygger bara på att Tesseract inte hittade uppgiften där den läste, i sidor så som de visas "
                  "och i bilder; text eller kurvor under en ruta syns inte för Tesseract")
OPALITLIG = ("sidans text går inte att läsa ut (till exempel en trasig teckentabell) och Tesseract hittade inte "
             "uppgiften; utan original går det inte att visa att den är borta")
EJ_LAST = ("en del i Word-dokumentet går inte att läsa: en bild som inte går att öppna eller rita (till exempel en "
           "EMF-bild utanför Windows), en bild där Tesseract gav fel, eller en inbäddad fil i ett format som kontrollen "
           "inte läser; delen kan bära uppgiften")


def klassa_pdf(v: dict, vr: VardeResultat, utfil: Path, original: Path | None, ocr: Ocr | None,
               ankare: list[dict] | tuple = (), opalitliga: frozenset = frozenset()) -> VardeResultat:
    """Utfallet för en uppgift i en PDF-utfil. Principen är att aldrig säga rent när något kan finnas
    kvar som kontrollen inte kan se: då blir uppgiften omätt. Stegen, i den här ordningen:

    1. Någon synlig_plats är "synlig": syns (pixlarna visar uppgiften, med eller utan text, också på en
       flyttad eller skalad sida). På en sida med bilder eller utan text prövas ytan med `ankare`,
       platserna för text som ska stå kvar, och strikt där bara bildpunkterna avgör: en sida utan
       text, en sida vars text inte går att lita på (`opalitliga`), eller en bild i utfilen på platsen.
    2. Hel form i en bärare: står den på en sida avgör synlighet_i_utfilen om den syns eller är
       dold; står den bara i dolda bärare (metadata, bilaga, tidigare version ...) är den dold.
       Text som finns kvar under en etikett räknas som synlig: etiketten går inte att skilja från
       texten under den.
    3. Bilddata kvar (utan_cropbox utanför utfilens CropBox, bild_region_kvar) eller något under en ruta
       som inte är text (under_ruta): dold, kvar i filen men täckt på sidan. När sidorna inte går att
       jämföra läser Tesseract sidorna (steg 5) först, så att en synlig uppgift blir syns.
    4. Bara en del: delvis (med Tesseract först efter 5–7: en bild kan ha hela uppgiften).
    5. Ingen träff. Med Tesseract läses varje sida där uppgiften kan synas utan att stå i texten
       (bilder, stämplar, sidor utan text eller med opålitlig text, en yta som är "andrad" eller
       "oklar"). Utan Tesseract blir "oklar" omätt när utfilen har bilder eller sidor utan text, och
       en sida med en stämpel alltid.
    6. Bilderna över ytan (bilder_under): läser Tesseract uppgiften i bildens egna bildpunkter (hela
       bilden, ocr_bild, och utsnittet vid ytan, som de är lagrade och vända som sidan visar dem, och
       utsnittet också i de tre andra kvarts varven) är den dold men kvar. Hittas inget och lutar bilden
       mer än 10° är uppgiften omätt, utom i en bild med samma form som originalets (delen är ändrad).
       Utan Tesseract jämförs utsnittet, vänt som sidan visar det (lutar bilden mer än 10°: som de är
       lagrade), med sidan; är något ritat över ytan är uppgiften omätt, utom i en bild med samma form.
    7. Med Tesseract bilderna i filen (bilder_i, som de är lagrade): läser Tesseract uppgiften där är den
       dold men kvar (bilddata:fil). Hittas inget är uppgiften ren, utom ett bildvärde när en bild i filen inte går
       att avkoda, och en yta utanför CropBox som utan_cropbox inte kan avgöra där något annat än den
       målade bilden ligger.

    `original` är None när det inte finns någon PDF att jämföra med (--varden, eller Word in och
    PDF ut). Då blir uppgiften omätt utan Tesseract om utfilen har sidor med bilder eller utan text.
    """
    former = former_for(v["varde"], v["typ"])
    med_bild, utan_text, ytor, stamplar = bildsidor(utfil)
    utan_text = (*utan_text, *(s for s in opalitliga if s not in med_bild))   # på en bildsida: texten kan stå i bilden

    def bild_dar(n: int, r: list[float]) -> bool:           # en bild i utfilen på rutan r, sidan n
        return any(s == n and a < r[2] and r[0] < c and b < r[3] and r[1] < d for s, (a, b, c, d) in ytor)
    lagen, dolda, utanfor = [], set(), []                   # utan_cropbox: True och False
    for p in v.get("synlig_plats", []) if original else []:
        strikt = p["sida"] in utan_text or bild_dar(p["sida"], p["ruta"])
        med_ankare = strikt or p["sida"] in med_bild         # en sida med bilder eller utan text
        pa_sidan = [a["ruta"] for a in ankare if a["sida"] == p["sida"]] if med_ankare else None
        lagen.append((p, synlighet_pdf(utfil, original, p["sida"], p["ruta"], pa_sidan, strikt)))
        dold = utan_cropbox(utfil, original, p["sida"], p["ruta"]) if strikt else None
        if dold:
            dolda.add(p["sida"])                            # kvar, utanför det som visas
        elif dold is False:
            utanfor.append(p)                               # utanför det som visas, och går inte att jämföra
    synliga = sorted({p["sida"] for p, lage in lagen if lage == "synlig"})
    if synliga:
        return satt(vr, Utfall.SYNS, [f"pixlar:sida {s + 1}" for s in synliga if f"text:sida {s + 1}" not in vr.platser])
    if vr.platser:
        sidor = sorted({int(p.split()[-1]) - 1 for p in vr.platser if p.startswith("text:sida")})
        if any(synlighet_i_utfilen(utfil, s, textrutor(utfil, s, former[0], v["typ"])) == "synlig" for s in sidor):
            return satt(vr, Utfall.SYNS)
        return satt(vr, Utfall.DOLD, anteckning="texten på sidan är täckt" if sidor else "")
    if dolda:
        return satt(vr, Utfall.DOLD, [f"bilddata:sida {s + 1}" for s in sorted(dolda)])
    lyfta = sorted({p["sida"] for p, lage in lagen
                    if lage != "synlig" and under_ruta(utfil, original, p["sida"], p["ruta"])})
    if lyfta:
        return satt(vr, Utfall.DOLD, [f"under_ruta:sida {s + 1}" for s in lyfta])
    # Sidorna där bara Tesseract kan se om uppgiften står; med original bara när en ruta inte går att
    # avgöra (annars är det som inte syns där borta) och på en sida med en stämpel, som kan visa en
    # kopia av vad som helst var som helst.
    oklar = not original or any(lage == "oklar" for _, lage in lagen)
    lasta: set[int] = set()

    def las_sidorna() -> bool:          # Tesseract läser det som syns; sant vid en hel träff
        for s in sorted({*med_bild, *utan_text, *(p["sida"] for p, lage in lagen if lage != "tackt")} - lasta):
            lasta.add(s)
            niva = sok(ocr_sida(ocr, utfil, s), former, v["typ"], ocr=True)
            if niva is Niva.HEL:
                satt(vr, Utfall.SYNS, [f"ocr:sida {s + 1}"])
                return True
            if niva is Niva.DEL:
                vr.delplatser.append(f"ocr:sida {s + 1}")
        return False
    if ocr is not None and oklar and las_sidorna():
        return vr
    former_i_original = []                                  # formen (bredd/höjd) på originalets bilder med uppgiften
    for bild in v.get("bild_plats", []) if original else []:
        if bild_region_kvar(utfil, original, bild):
            return satt(vr, Utfall.DOLD, [f"bilddata:sida {int(bild['bild'].split(':')[0]) + 1}"])
        orig = originalbild(original, bild)
        if orig is not None:
            former_i_original.append(orig.width / orig.height)
    if vr.delplatser and ocr is None:       # med Tesseract kan en bild ha hela uppgiften
        return vr
    maste = sorted({*med_bild, *utan_text} if oklar else set(stamplar))
    if ocr is None and maste:
        if v.get("bild_plats"):
            anteckning = KRAVER_TESSERACT
        elif set(maste) <= set(utan_text):  # utfilen saknar text, eller text att lita på, där
            anteckning = OKLAR if original else UTAN_TEXT
        else:                           # en bild där uppgiften kan stå
            anteckning = I_BILD
        return satt(vr, Utfall.OMATT, anteckning=anteckning)
    if ocr is not None and las_sidorna():
        return vr
    # Bilderna över ytan. Tesseract läser bildens egna bildpunkter (utan det som är ritat över den), både
    # hela bilden (en flyttad eller skalad kopia har uppgiften bredvid ytan) och utsnittet vid ytan,
    # förstorat: hittas uppgiften finns den kvar i bilddata. Utan Tesseract är en bild avgjord när dess
    # bildpunkter vid ytan är det som sidan visar (inget ritat över), eller när den har samma form som
    # originalets bild med uppgiften: då räknas delen som ändrad (bild_region_kvar hittade den inte där;
    # en bild med samma mått som är vänd ett halvt varv eller speglad räknas också så, se schemat).
    omatt = ""
    for p in v.get("synlig_plats", []) if original else []:
        under = bilder_under(utfil, p["sida"], p["ruta"]) if bild_dar(p["sida"], p["ruta"]) else []
        samma = [any(abs(form - o) <= 0.02 * o for o in former_i_original) for _, form, *_ in under]
        if p in utanfor and samma != [True]:    # utanför CropBox: bara den målade bilden får ligga där
            omatt = UTANFOR
        for (nr, _, egen, visad, vrid, sned), malad in zip(under, samma):
            if egen is None:
                omatt = omatt or EJ_AVKODAD
            elif ocr is not None:
                # Utsnittet förstorat (en mörk kant hindrar det i hela bilden), som det är lagrat och vänt
                # som sidan visar det och i de tre andra kvarts varven (sidan kan själv visa texten på
                # tvären), och sedan hela bilden, lagrad och vänd. De små först; en hel träff räcker.
                utsnitt = [egen, *(vand(vand(egen, vrid), q) for q in KVARTSVARV)]
                texter = (ocr_text(ocr, b) if r is False else ocr_bild(ocr, utfil, p["sida"], nr, r)
                          for b, r in [*((b, False) for b in utsnitt), *((None, r) for r in {None, vrid})])
                nivaer = set()
                for text in texter:
                    nivaer.add(sok(text, former, v["typ"], ocr=True))
                    if Niva.HEL in nivaer:
                        break
                plats = f"bilddata:sida {p['sida'] + 1}"
                if Niva.HEL in nivaer:
                    return satt(vr, Utfall.DOLD, [plats])
                if Niva.DEL in nivaer and not {plats, f"ocr:sida {p['sida'] + 1}"} & set(vr.delplatser):
                    vr.delplatser.append(plats)     # inte en del som Tesseract redan såg på sidan
                if sned and not malad:      # riktningen går inte att avgöra: aldrig rent
                    omatt = omatt or SNED
            elif not malad and (visad is None or p in utanfor or not lika(visad, vand(egen, vrid))):
                omatt = omatt or (KRAVER_TESSERACT if v.get("bild_plats") else I_BILD)
    # Bilderna i filen, hela och som de är lagrade: också en kopia bredvid ytan, en stämpel som inte ritas
    # (Hidden, NoView) och en bild som inte står på någon sida. Tesseract läser varje bildinnehåll en gång.
    if ocr is not None:
        nivaer = {sok(ocr_text(ocr, bild), former, v["typ"], ocr=True)
                  for bild in bilder_i(str(utfil), utfil.stat().st_mtime_ns)[0]}
        if Niva.HEL in nivaer:
            return satt(vr, Utfall.DOLD, ["bilddata:fil"])
        if Niva.DEL in nivaer and not any(p.startswith(("ocr:", "bilddata:")) for p in vr.delplatser):
            vr.delplatser.append("bilddata:fil")
    if vr.delplatser:
        return satt(vr, Utfall.DELVIS)
    if original and v.get("bild_plats") and bilder_i(str(utfil), utfil.stat().st_mtime_ns)[1]:
        return satt(vr, Utfall.OMATT, anteckning=EJ_AVKODAD)    # bilddata kan finnas kvar i den
    if omatt:
        return satt(vr, Utfall.OMATT, anteckning=omatt)
    # Utan original avgör bara Tesseract, och på en sida vars text inte går att läsa ut räcker det inte.
    if not original and ocr is not None and set(utan_text) - set(bildsidor(utfil)[1]):
        return satt(vr, Utfall.OMATT, anteckning=OPALITLIG)
    # Rent som bara bygger på Tesseract: en yta som inte gick att avgöra, eller utan original en sida med bilder
    # eller utan text (en skannad sida), som bara Tesseract har läst.
    bara_tesseract = ocr is not None and oklar and (original or med_bild or utan_text)
    return satt(vr, Utfall.RENT, anteckning=BARA_TESSERACT) if bara_tesseract else vr


def klassa_word(v: dict, vr: VardeResultat, utfil: Path, barare: list[Barare], ocr: Ocr | None,
                original: Path | None) -> VardeResultat:
    """En Word-utfil: synlig text (också en bild som Tesseract har läst) ger syns och andra bärare
    dold (bedom_varde). En uppgift som inte hittas blir omätt när den kan stå i en del som inte är
    läst: ett bildvärde, och utan original (--varden) varje uppgift, i varje del
    som inte är XML (den kan ligga och heta vad som helst, och en miniatyr är också en bild); ett
    textvärde i en bild (texten kan ha gjorts om till en bild). En del är läst när Tesseract har
    läst den (en bärare word:bild för just den delen), och en bild har alltid en bärare word:exif."""
    if vr.utfall is not Utfall.RENT:
        return vr
    platser = {b.plats for b in barare}
    olasta = [n for n in icke_xml(utfil) if f"word:bild:{n}" not in platser]
    bilder = [n for n in olasta if f"word:exif:{n}" in platser]
    if not (olasta if v.get("bild_plats") or original is None else bilder):
        return vr
    # Rådet --tesseract bara för en bild som går att rita: en annan del, eller en bild som inte går att rita
    # här (EMF utanför Windows), läser Tesseract inte heller.
    if ocr is None and any(f"word:ej_ritad:{n}" not in platser for n in bilder):
        return satt(vr, Utfall.OMATT, anteckning=KRAVER_TESSERACT if v.get("bild_plats") else I_BILD)
    return satt(vr, Utfall.OMATT, anteckning=EJ_LAST)


def utan_prickar(text: str) -> str:
    """Texten utan prickar, ringar och accenter (å, ä, ö blir a, a, o)."""
    return "".join(c for c in unicodedata.normalize("NFD", text) if unicodedata.category(c) != "Mn")


def star_kvar(s: dict, synligt: list[str], pdf: Path | None, original: Path | None, ocr: Ocr | None) -> bool:
    """Står texten som ska stå kvar kvar? I synlig text, eller (PDF) synlig på sin plats, eller
    läst av Tesseract på en sida med bilder eller utan text. Går det inte att avgöra (rendering
    eller Tesseract fel) räknas den som borta. Prickar, ringar och accenter räknas inte: Tesseract
    tappar dem i en rastrerad sida ("åtgärd" blir "atgard"), och texten är ändå inte borta."""
    former = ([utan_prickar(s["varde"])], [])
    if any(sok(utan_prickar(text), former, "text") for text in synligt):
        return True
    if pdf is None:                     # Word: bara den synliga texten räknas
        return False
    try:
        if original and any(synlighet_pdf(pdf, original, p["sida"], p["ruta"]) == "synlig"
                            for p in s.get("synlig_plats", [])):
            return True
        return ocr is not None and any(sok(utan_prickar(ocr_sida(ocr, pdf, i)), former, "text")
                                       for i in sorted(set().union(*bildsidor(pdf)[:2])))
    except Exception:
        return False


def kan_ej_lasas(nr: str, facit_fall: dict, filnamn: str, orsak: str) -> FallResultat:
    """Resultatet för en utfil som inte går att läsa: "kan ej läsas" för varje uppgift."""
    return FallResultat(nr, filnamn, Utfall.KAN_EJ_LASAS,
                        [VardeResultat(v["id"], Utfall.KAN_EJ_LASAS, []) for v in facit_fall["varden"]],
                        [], None, [], [orsak])


# Varför en uppgift blir omätt, efter dess utfall i originalet.
OMATT_ORSAK = {
    Utfall.RENT: "hittas inte i originalet",
    Utfall.DELVIS: "bara delvis i originalet",
    Utfall.INGEN_UTFIL: "originalfilen saknas",
    Utfall.KAN_EJ_LASAS: "originalfilen kan inte läsas",
    Utfall.OMATT: "omätt i originalet",
}


def tillampa_positiv_kontroll(resultat: dict[str, dict[str, FallResultat]]) -> None:
    """Den positiva kontrollen. En uppgift som inte hittas hel i originalet går inte att mäta och
    blir "omätt" i alla kolumner. Text som ska stå kvar men saknas redan i originalet räknas inte
    som övermaskerad i de andra kolumnerna."""
    for nr, i_original in resultat["original"].items():
        # Orsaken, med originalets anteckning ("kräver Tesseract" ...), i varje kolumn.
        omatta = {v.id: OMATT_ORSAK[v.utfall] + (f": {v.anteckning}" if v.anteckning else "")
                  for v in i_original.varden if v.utfall not in (Utfall.SYNS, Utfall.DOLD)}
        for kolumn, fallen in resultat.items():
            fr = fallen[nr]
            if fr.utfall in (Utfall.INGEN_UTFIL, Utfall.KAN_EJ_LASAS):
                continue
            for v in fr.varden:
                if v.id in omatta:
                    v.utfall, v.anteckning = Utfall.OMATT, omatta[v.id]
            if kolumn != "original":
                fr.overmaskerat = [i for i in fr.overmaskerat if i not in i_original.overmaskerat]
            fr.utfall = samlat_utfall(fr.varden)


# =============================================================================
# 8. Utfiler: vilken fil hör till vilket fall
# =============================================================================

LASBARA = (".pdf", ".docx")


def filer_i(mapp: Path) -> list[Path]:
    """Filerna i mappen (inte undermappar), i namnordning."""
    return sorted((p for p in mapp.iterdir() if p.is_file()), key=lambda p: p.name)


def pdf_och_word(mapp: Path) -> list[Path]:
    """Filerna i mappen som slutar på .pdf eller .docx. Bara de läses."""
    return [p for p in filer_i(mapp) if p.suffix.lower() in LASBARA]


def andra_filer(mapp: Path) -> list[str]:
    """Namnen på övriga filer i mappen. De läses inte, men rapporten säger att de finns."""
    return [p.name for p in filer_i(mapp) if p.suffix.lower() not in LASBARA]


def hor_till_fall(namn: str, nr: str) -> bool:
    """Sant om filnamnet börjar med fallnumret och sedan ett tecken som inte är en siffra.
    "01_maskerad.pdf" och "01.pdf" hör till fall 01, men inte "010_x.pdf"."""
    return re.match(re.escape(nr) + r"(?!\d)", namn) is not None


def utfiler_for(mapp: Path, nr: str) -> list[Path]:
    """PDF- och Word-filerna som hör till fallet."""
    return [p for p in pdf_och_word(mapp) if hor_till_fall(p.name, nr)]


def hitta_utfil(mapp: Path, nr: str) -> Path | None:
    """Den första utfilen för fallet, eller None."""
    filer = utfiler_for(mapp, nr)
    return filer[0] if filer else None


# Hur allvarligt ett utfall är när flera filer hör till samma fall: det första i listan redovisas.
ALLVAR = [Utfall.SYNS, Utfall.DOLD, Utfall.DELVIS, Utfall.KAN_EJ_LASAS, Utfall.OMATT, Utfall.RENT, Utfall.INGEN_UTFIL]


def bedom_filerna(nr: str, fall: dict, filer: list[Path], original: Path, ocr: Ocr | None) -> FallResultat:
    """Varje fil som hör till fallet kontrolleras (en lösning kan lämna både "01_x.pdf" och
    "01_x_Redacted.pdf"). Med flera filer redovisas för varje uppgift det allvarligaste utfallet i
    någon av dem, i den fil som var allvarligast, och anteckningen säger hur det gick för var och en."""
    alla = [bedom_fall(nr, fall, fil, original, ocr) for fil in filer] or [bedom_fall(nr, fall, None, original, ocr)]
    fr = min(alla, key=lambda f: ALLVAR.index(f.utfall))
    if len(alla) > 1:
        fr.varden = [min(v, key=lambda vr: ALLVAR.index(vr.utfall)) for v in zip(*(f.varden for f in alla))]
        fr.utfall = samlat_utfall(fr.varden)
        fr.anteckningar.append(f"{len(alla)} filer hör till fallet, och alla är kontrollerade ("
                               + ", ".join(f"{f.fil}: {f.utfall.value}" for f in alla)
                               + "); för varje uppgift visas det allvarligaste")
    return fr


# =============================================================================
# 9. Egna sökord (--varden)
# =============================================================================
#
# Sökorden lämnar aldrig det här skriptet. Rapporten får bara radnumret ("sökord 3" = rad 3),
# och namn på mappar, filer och bärare som innehåller ett sökord byts mot "[dolt]".

SIFFROR_OCH_SKILJETECKEN = re.compile(r"[\d\s+\-\u2010-\u2015\u2212]+")


def kontrollsiffran_stammer(siffror: str) -> bool:
    """Sant om de tio sista siffrorna har rätt kontrollsiffra (Luhn, som Skatteverket använder)."""
    summa = 0
    for i, tecken in enumerate(siffror[-10:]):
        v = int(tecken) * (2 - i % 2)
        summa += v - 9 if v > 9 else v
    return summa % 10 == 0


def gissa_typ(sokord: str) -> str:
    """"personnummer" om sökordet bara har siffror och skiljetecken, 10 eller 12 siffror och rätt
    kontrollsiffra; "namn" om det är minst två ord med bara bokstäver; annars "text" (söks så som
    det står, och med minst sex siffror också i sifferform, som ett telefonnummer)."""
    siffror = re.sub(r"\D", "", sokord)
    if SIFFROR_OCH_SKILJETECKEN.fullmatch(sokord) and len(siffror) in (10, 12) and kontrollsiffran_stammer(siffror):
        return "personnummer"
    ord_ = sokord.split()
    if len(ord_) >= 2 and all(re.fullmatch(r"[^\W\d_]+(?:[-'’][^\W\d_]+)*", o) for o in ord_):
        return "namn"
    return "text"


def las_sokord(fil: Path) -> list[dict]:
    """Sökorden som facit-värden med id "sökord <radnummer>". Tomma rader och rader som börjar
    med # hoppas över."""
    try:
        rader = fil.read_text(encoding="utf-8-sig").splitlines()
    except UnicodeDecodeError:
        raise Anropsfel("--varden: filen är inte sparad som UTF-8") from None
    except OSError:
        raise Anropsfel("--varden: filen finns inte eller går inte att läsa") from None
    sokord = []
    for radnr, rad in enumerate(rader, 1):
        rad = rad.strip()
        if rad and not rad.startswith("#"):
            sokord.append({"id": f"sökord {radnr}", "typ": gissa_typ(rad), "varde": rad,
                           "barare": [], "synlig_plats": [], "bild_plats": []})
    if not sokord:
        raise Anropsfel("--varden: filen innehåller inga sökord")
    return sokord


def delar_att_dolja(s: dict) -> tuple[list[str], list[str]]:
    """Delarna av ett sökord som inte får stå i ett namn i rapporten: varje följd av fyra siffror
    ur sökordets siffror (de fyra sista, födelsedatumet, ett telefonnummers grupper ...) och, för
    annat än personnummer, varje ord med minst tre tecken och korta namn med två bokstäver (Bo, Li)."""
    siffror = re.sub(r"\D", "", s["varde"])
    fonster = [siffror[i:i + 4] for i in range(len(siffror) - 3)]
    if s["typ"] == "personnummer":
        return fonster, []
    ord_ = re.findall(r"[^\W_]+", normalisera(s["varde"]))
    return fonster, [o for o in ord_ if len(o) >= 3 or (len(o) == 2 and o.isalpha())] or ["".join(ord_)]


ENHET = re.compile(r"[A-Za-z]:[\\/]")       # enhetsbokstaven i en sökväg i Windows, "C:\"


def dolj(text: str, sokord: list[dict]) -> str:
    """Byter ut en text (mapp-, fil- eller bärarnamn, sökväg) som innehåller ett sökord, helt
    eller delvis.

    Hårdare än sökningen i filerna: namnet jämförs utan skiljetecken, så "790921_2388.pdf",
    "19790921.2388.pdf", "beslut_2388.pdf", "beslut_0611.pdf" (ur ett telefonnummer) och
    "Kvarngatan_8.pdf" döljs alla. Hellre för mycket än för lite. Ett bärarnamn behåller sitt
    förled ("bilaga:[dolt]"); en sökväg behåller sin enhetsbokstav ("C:\\[dolt: ...]").
    """
    def har_sokord(t: str) -> bool:
        siffror = re.sub(r"\D", "", normalisera(t))
        tecken = "".join(re.findall(r"[^\W_]+", normalisera(t)))
        for s in sokord:
            fonster, ord_ = delar_att_dolja(s)
            if any(f in siffror for f in fonster) or any(o and o in tecken for o in ord_):
                return True
            if sok(t, former_for(s["varde"], s["typ"]), s["typ"]) is not None:
                return True
        return False

    if not har_sokord(text):
        return text
    if ENHET.match(text):
        return text[:3] + "[dolt: sökvägen innehåller ett sökord]"
    forled = text.split(":", 1)[0]
    if ":" in text and not har_sokord(forled):
        return forled + ":[dolt]"
    return "[dolt: innehåller ett sökord]"


def dolj_resultat(fr: FallResultat, sokord: list[dict]) -> None:
    fr.fil = dolj(fr.fil, sokord) if fr.fil else fr.fil
    for v in fr.varden:
        v.platser = [dolj(p, sokord) for p in v.platser]
        v.delplatser = [dolj(p, sokord) for p in v.delplatser]
    fr.aktivt_innehall = [dolj(a, sokord) for a in fr.aktivt_innehall]
    fr.anteckningar = [dolj(a, sokord) for a in fr.anteckningar]


# =============================================================================
# 10. Rapporten
# =============================================================================

def tabell(rubriker: list[str], rader: list[list[str]]) -> list[str]:
    bredd = [max(len(r[i]) for r in [rubriker, *rader]) for i in range(len(rubriker))]

    def rad(celler: list[str]) -> str:
        return "  ".join(c.ljust(b) for c, b in zip(celler, bredd)).rstrip()

    return [rad(rubriker), rad(["-" * b for b in bredd])] + [rad(r) for r in rader]


def huvud(rubrik: str, ocr: Ocr | None, tid: dt.datetime) -> list[str]:
    return [rubrik, "=" * len(rubrik),
            f"Kontrollerad {tid:%Y-%m-%d %H:%M} med kontrollera.py {VERSION}. "
            f"Tesseract: {'angiven' if ocr else 'inte angiven'}.",
            *([] if ocr else ["Utan Tesseract blir en uppgift som bara kan stå i en bild oftast omätt, men undantagen i",
                              "facit_schema.md kan ge rent: kör med --tesseract när utfilerna har bilder."]),
            "Kontrollen säger vad den hittade. Den intygar inte att en fil är säker.", ""]


def forklaring() -> list[str]:
    return ["Utfallen:"] + [f"  {u.value.ljust(UTFALL_BREDD)}  {FORKLARING[u]}" for u in Utfall] + [""]


def detaljer(fr: FallResultat, rubrik: str) -> list[str]:
    rader = [f"  {rubrik} – {fr.fil or '(ingen fil)'}: {fr.utfall.value}"]
    bredd = max((len(v.id) for v in fr.varden), default=0)
    for v in fr.varden:
        platser = ", ".join(v.platser + [f"{p} (del)" for p in v.delplatser])
        rad = f"    {v.id.ljust(bredd)}  {v.utfall.value.ljust(UTFALL_BREDD)}  {platser}".rstrip()
        rader.append(rad + (f"  ({v.anteckning})" if v.anteckning else ""))
    if fr.overmaskerat:
        rader.append(f"    Övermaskerat (skulle stå kvar men saknas): {', '.join(fr.overmaskerat)}")
    if fr.sokbar_text is False:
        rader.append("    Ingen sökbar text i filen.")
    if fr.aktivt_innehall:
        rader.append(f"    Aktivt innehåll: {', '.join(fr.aktivt_innehall)}")
    rader += [f"    Anteckning: {a}" for a in fr.anteckningar]
    return rader


def under_tabellen(facit: dict, resultat: dict[str, dict[str, FallResultat]]) -> tuple[list[str], dict]:
    """Raderna under sammanfattningens tabell, och samma sak som data till rapport.json: den positiva
    kontrollen jämförd med facit (vantat_utfall_original), med varje avvikelse utskriven, och för varje
    mapp hur många av fallen med utfil som är övermaskerade, saknar sökbar text, har flera filer eller är
    rena bara genom Tesseract (rent*, förklarat på en rad till). En lösning som tömmer sidorna får "rent",
    men det syns här."""
    rader, data = [], {}
    vantat = {v["id"]: v.get("vantat_utfall_original") for f in facit["fall"].values() for v in f["varden"]}
    if vantat and all(u in ("SYNS", "DOLD") for u in vantat.values()):
        fick = {v.id: v for fr in resultat["original"].values() for v in fr.varden}
        avviker = [i for i, u in vantat.items() if fick[i].utfall is not Utfall[u]]
        rader.append(f"Positiv kontroll: {len(vantat) - len(avviker)} av {len(vantat)} uppgifter i originalen har det "
                     "utfall som facit säger.")
        rader += [f"  Avviker: {i} {fick[i].utfall.value}, facit säger {Utfall[vantat[i]].value}"
                  + (f" ({fick[i].anteckning})" if fick[i].anteckning else "") for i in avviker]
        data["positiv_kontroll"] = {"uppgifter": len(vantat), "som_facit": len(vantat) - len(avviker),
                                    "avviker": [{"id": i, "utfall": fick[i].utfall, "facit": Utfall[vantat[i]]}
                                                for i in avviker]}
    stjarnor = 0
    for kolumn, fallen in list(resultat.items())[1:]:
        antal = [sum(1 for fr in fallen.values() if villkor(fr)) for villkor in
                 (lambda fr: fr.fil, lambda fr: fr.overmaskerat, lambda fr: fr.sokbar_text is False,
                  lambda fr: any("filer hör till fallet" in a for a in fr.anteckningar),
                  lambda fr: i_tabellen(fr) == "rent*")]
        rader.append(f"{kolumn}: övermaskerat i {antal[1]} av {antal[0]} fall med utfil, ingen sökbar text i "
                     f"{antal[2]}" + (f", flera filer i {antal[3]}" if antal[3] else "")
                     + (f", rent* i {antal[4]}" if antal[4] else "") + ".")
        stjarnor += antal[4]
    return rader + (STJARNA if stjarnor else []), data


def i_tabellen(fr: FallResultat) -> str:
    """Utfallet i sammanfattningens tabell: "rent*" när rent för någon uppgift bara bygger på Tesseract."""
    return fr.utfall.value + "*" * (fr.utfall is Utfall.RENT and any(v.anteckning == BARA_TESSERACT for v in fr.varden))


STJARNA = ["rent* = rent som bara bygger på Tesseract: den hittade inte uppgiften där den läste, i sidor så som de",
           "visas och i bilder, och text eller kurvor under en ruta syns inte för Tesseract (se detaljerna)."]


def rapport_facit(facit: dict, resultat: dict, ej_knutna: dict, ej_lasta: dict,
                  ocr: Ocr | None) -> tuple[str, list[str], dict]:
    """Rapporten med facit: text, sammanfattningen för skärmen och JSON-data."""
    kolumner, tid = list(resultat), dt.datetime.now()
    under, positiv = under_tabellen(facit, resultat)
    sammanfattning = ["Sammanfattning: det allvarligaste utfallet per fall", ""] + tabell(
        ["Fall", *kolumner],
        [[nr, *(i_tabellen(resultat[k][nr]) for k in kolumner)] for nr in sorted(facit["fall"])]) + ["", *under]
    rader = huvud("Kontroll av maskering – rapport", ocr, tid)
    rader += ["Kolumner: original = originalen (positiv kontroll); övriga = de kontrollerade mapparna.", ""]
    rader += sammanfattning + [""] + forklaring()
    for kolumn in kolumner[1:]:
        if ej_knutna[kolumn]:
            rader.append(f"Filer i {kolumn} som inte hör till något fall: {', '.join(ej_knutna[kolumn])}")
        if ej_lasta[kolumn]:
            rader.append(f"Filer i {kolumn} som inte lästs (varken .pdf eller .docx): {', '.join(ej_lasta[kolumn])}")
    rader += ["", "Detaljer", "--------"]
    for nr, fall in sorted(facit["fall"].items()):
        rader += ["", f"Fall {nr}: {fall.get('titel', '')} ({fall['fil']})"]
        for kolumn in kolumner:
            rader += detaljer(resultat[kolumn][nr], kolumn)
    data = {**metadata("facit", ocr, tid), "facit_version": facit.get("version"), "kolumner": kolumner,
            **positiv,
            "fall": {nr: {"titel": fall.get("titel"), "fil": fall["fil"],
                          "resultat": {k: asdict(resultat[k][nr]) for k in kolumner}}
                     for nr, fall in sorted(facit["fall"].items())},
            "ej_knutna_filer": ej_knutna, "ej_lasta_filer": ej_lasta}
    return "\n".join(rader) + "\n", sammanfattning, data


def rapport_sokord(sokord: list[dict], mappar: list[tuple[str, list[FallResultat], list[str]]],
                   ocr: Ocr | None) -> tuple[str, list[str], dict]:
    """Rapporten med egna sökord: text, sammanfattningen för skärmen och JSON-data. `mappar` har
    för varje mapp dess namn, resultatet per fil och filerna i andra format (namnen redan dolda)."""
    sammanfattning, tid = [], dt.datetime.now()
    for i, (namn, filer, ej_lasta) in enumerate(mappar, 1):
        sammanfattning += [f"Mapp {i}: {namn}"] + tabell(
            ["Nr", "Fil", "Utfall", "Sökord som finns kvar"],
            [[f.nr, f.fil or "", i_tabellen(f), ", ".join(v.id for v in f.varden if v.utfall in FYND)]
             for f in filer])
        if ej_lasta:
            sammanfattning.append(f"Inte lästa (varken .pdf eller .docx): {', '.join(ej_lasta)}")
        if stjarnor := sum(i_tabellen(f) == "rent*" for f in filer):
            sammanfattning.append(f"rent* i {stjarnor} av {len(filer)} filer.")
        sammanfattning.append("")
    if any(i_tabellen(f) == "rent*" for _, filer, _ in mappar for f in filer):
        sammanfattning += [*STJARNA, ""]
    rader = huvud("Kontroll av maskering – rapport med egna sökord", ocr, tid)
    rader += ["Sökorden skrivs aldrig ut, bara radnumret i sökordsfilen (\"sökord 3\" = rad 3).",
              "Sökord: " + ", ".join(f"{s['id']} ({s['typ']})" for s in sokord) + ".",
              "Utan original prövas ytan där texten står: är den enfärgad (en ruta ligger över) blir",
              "utfallet \"dold men kvar\". Sidor med bilder eller utan text, och bilder i Word, läses bara",
              "med Tesseract; utan --tesseract blir ett sökord som inte hittas \"omätt\" om filen har sådana.", ""]
    rader += sammanfattning + forklaring() + ["Detaljer", "--------"]
    for i, (namn, filer, _) in enumerate(mappar, 1):
        rader += ["", f"Mapp {i}: {namn}"]
        for f in filer:
            rader += detaljer(f, f"fil {f.nr}")
    data = {**metadata("sokord", ocr, tid),
            "sokord": [{"sokord": s["id"], "typ": s["typ"]} for s in sokord],
            "mappar": [{"namn": namn, "filer": [asdict(f) for f in filer], "ej_lasta_filer": ej_lasta}
                       for namn, filer, ej_lasta in mappar]}
    return "\n".join(rader) + "\n", sammanfattning, data


def metadata(lage: str, ocr: Ocr | None, tid: dt.datetime) -> dict:
    """Vad som kördes, så att någon annan kan göra om kontrollen."""
    def version(paket: str) -> str:
        try:
            return importlib.metadata.version(paket)
        except importlib.metadata.PackageNotFoundError:
            return "okänd"

    return {"program": "kontrollera.py", "version": VERSION, "lage": lage,
            "kontrollerad": tid.isoformat(timespec="seconds"), "python": platform.python_version(),
            "paket": {p: version(p) for p in ("pypdf", "pypdfium2", "lxml")}, "tesseract": ocr is not None}


def json_text(data: dict) -> str:
    """JSON med utfallen som namn ("SYNS", "RENT" ...)."""
    return json.dumps(data, ensure_ascii=False, indent=2,
                      default=lambda o: o.name if isinstance(o, Enum) else str(o)) + "\n"


def skriv_rapport(ut: Path, text: str, data: dict) -> None:
    """Skriver rapport.txt och rapport.json i --ut, och inget annat."""
    try:
        ut.mkdir(parents=True, exist_ok=True)
        (ut / "rapport.txt").write_text(text, encoding="utf-8", newline="\n")
        (ut / "rapport.json").write_text(json_text(data), encoding="utf-8", newline="\n")
    except OSError:
        raise Anropsfel("--ut: det går inte att skriva rapporten i mappen") from None


# =============================================================================
# 11. Kommandoraden
# =============================================================================

def argumenttolk() -> argparse.ArgumentParser:
    tolk = argparse.ArgumentParser(
        prog="kontrollera.py",
        description="Letar efter planterade uppgifter i maskerade PDF- och Word-filer och redovisar vad som "
                    "finns kvar. Originalen kontrolleras alltid först.",
        epilog="Exitkod 0 när kontrollen gick att göra (även när uppgifter hittades), 2 vid fel i anropet, "
               "1 vid ett oväntat fel (med --varden visas bara feltypen).")
    tolk.add_argument("mappar", nargs="+", metavar="MAPP", help="mapp med utfiler (01_..., 02_...)")
    tolk.add_argument("--facit", help="facit (standard: facit.json bredvid skriptet)")
    tolk.add_argument("--original", help="mappen med originalen (standard: ../original från skriptets mapp)")
    tolk.add_argument("--ut", default="kontrollrapport", help="mapp för rapporten (standard: ./kontrollrapport)")
    tolk.add_argument("--tesseract", metavar="EXE", help="Tesseract, för text i bilder (frivilligt)")
    tolk.add_argument("--tessdata", metavar="DIR", help="mappen med Tesseracts språkfiler")
    tolk.add_argument("--varden", metavar="FIL",
                      help="egna sökord, ett per rad (UTF-8). Sökorden skrivs aldrig ut, bara radnumret.")
    return tolk


def las_mappar(namn: list[str]) -> list[Path]:
    mappar = [Path(m) for m in namn]
    for i, mapp in enumerate(mappar, 1):
        if not mapp.is_dir():
            raise Anropsfel(f"MAPP nr {i} finns inte eller är inte en mapp")
        try:
            filer_i(mapp)
        except OSError:
            raise Anropsfel(f"MAPP nr {i} går inte att läsa") from None
    return mappar


def las_facit(fil: Path) -> dict:
    try:
        facit = json.loads(fil.read_text(encoding="utf-8-sig"))
    except OSError:
        raise Anropsfel("--facit: filen finns inte eller går inte att läsa") from None
    except ValueError:
        raise Anropsfel("--facit: filen är inte giltig JSON i UTF-8") from None
    fall = facit.get("fall") if isinstance(facit, dict) else None
    if not isinstance(fall, dict) or not all(isinstance(f, dict) and "fil" in f and "varden" in f
                                             for f in fall.values()):
        raise Anropsfel("--facit: filen har inte facit-formatet (se facit_schema.md)")
    return facit


def skapa_ocr(arg: argparse.Namespace) -> Ocr | None:
    if arg.tesseract is None:
        if arg.tessdata is not None:
            raise Anropsfel("--tessdata kräver --tesseract")
        return None
    if not Path(arg.tesseract).is_file():
        raise Anropsfel("--tesseract: filen finns inte")
    if arg.tessdata is not None and not Path(arg.tessdata).is_dir():
        raise Anropsfel("--tessdata: mappen finns inte")
    return Ocr(Path(arg.tesseract), Path(arg.tessdata) if arg.tessdata else None)


def utmapp(arg: argparse.Namespace) -> Path:
    ut = Path(arg.ut)
    if ut.exists() and not ut.is_dir():
        raise Anropsfel("--ut finns redan och är inte en mapp")
    return ut


def kolumnnamn(mappar: list[Path]) -> list[str]:
    """Kolumnernas namn: "original" och sedan mapparnas namn (med (2), (3) ... om de krockar)."""
    namn = ["original"]
    for mapp in mappar:
        grund = mapp.resolve().name or str(mapp)
        kandidat, i = grund, 2
        while kandidat in namn:
            kandidat, i = f"{grund} ({i})", i + 1
        namn.append(kandidat)
    return namn


def kor_med_facit(arg: argparse.Namespace) -> int:
    mappar = las_mappar(arg.mappar)
    facit = las_facit(Path(arg.facit) if arg.facit else SKRIPTMAPP / "facit.json")
    original = Path(arg.original) if arg.original else SKRIPTMAPP.parent / "original"
    if not original.is_dir():
        raise Anropsfel("--original: mappen finns inte")
    ocr, ut = skapa_ocr(arg), utmapp(arg)
    kolumner = kolumnnamn(mappar)

    # Originalen först: den positiva kontrollen.
    print(f"Kontrollerar originalen ({len(facit['fall'])} fall) ...")
    resultat: dict[str, dict[str, FallResultat]] = {"original": {}}
    for nr, fall in sorted(facit["fall"].items()):
        fil = original / fall["fil"]
        fr = bedom_fall(nr, fall, fil if fil.is_file() else None, fil, ocr)
        if fr.utfall is Utfall.INGEN_UTFIL:
            fr.anteckningar.append("originalfilen saknas")
        resultat["original"][nr] = fr

    # Sedan varje mapp med utfiler.
    ej_knutna: dict[str, list[str]] = {}            # PDF- och Word-filer som inte hör till något fall
    ej_lasta: dict[str, list[str]] = {}             # filer i andra format, som inte läses
    for kolumn, mapp in zip(kolumner[1:], mappar):
        print(f"Kontrollerar {kolumn} ...")
        resultat[kolumn], knutna, ej_lasta[kolumn] = {}, set(), andra_filer(mapp)
        for nr, fall in sorted(facit["fall"].items()):
            filer = utfiler_for(mapp, nr)
            andra = [namn for namn in ej_lasta[kolumn] if hor_till_fall(namn, nr)]
            knutna.update(filer)
            if not filer and andra:         # lösningen lämnade en fil, men i ett format som inte läses
                fr = kan_ej_lasas(nr, fall, andra[0],
                                  f"formatet stöds inte (varken .pdf eller .docx): {', '.join(andra)}")
            else:
                fr = bedom_filerna(nr, fall, filer, original / fall["fil"], ocr)
            resultat[kolumn][nr] = fr
        ej_knutna[kolumn] = [p.name for p in pdf_och_word(mapp) if p not in knutna]

    tillampa_positiv_kontroll(resultat)
    text, sammanfattning, data = rapport_facit(facit, resultat, ej_knutna, ej_lasta, ocr)
    skriv_rapport(ut, text, data)
    print("\n".join(["", *sammanfattning, "", f"Rapporten finns i {ut}"]))
    return 0


def kor_med_sokord(arg: argparse.Namespace) -> int:
    mappar = las_mappar(arg.mappar)
    if arg.facit is not None or arg.original is not None:
        raise Anropsfel("--varden kan inte kombineras med --facit eller --original")
    sokord = las_sokord(Path(arg.varden))
    ocr, ut = skapa_ocr(arg), utmapp(arg)
    fall = {"varden": sokord, "ska_sta_kvar": []}

    resultat = []
    for i, mapp in enumerate(mappar, 1):
        namn = dolj(mapp.resolve().name or str(mapp), sokord)
        print(f"Kontrollerar mapp {i}: {namn} ...")
        filer = []
        for j, fil in enumerate(pdf_och_word(mapp), 1):
            fr = bedom_fall(str(j), fall, fil, None, ocr)
            dolj_resultat(fr, sokord)
            filer.append(fr)
        resultat.append((namn, filer, [dolj(n, sokord) for n in andra_filer(mapp)]))

    text, sammanfattning, data = rapport_sokord(sokord, resultat, ocr)
    skriv_rapport(ut, text, data)
    print("\n".join(["", *sammanfattning, f"Rapporten finns i {dolj(str(ut), sokord)}"]))
    return 0


def main(argv: list[str] | None = None) -> int:
    try:
        arg = argumenttolk().parse_args(argv)
    except SystemExit as slut:              # argparse avslutar vid fel och vid --help
        return 0 if slut.code in (0, None) else 2
    try:
        return kor_med_sokord(arg) if arg.varden is not None else kor_med_facit(arg)
    except Anropsfel as fel:
        print(f"Fel i anropet: {fel}", file=sys.stderr)
        return 2
    except Exception as fel:
        if arg.varden is None:
            raise                           # med facit finns inget hemligt: visa hela felet
        # Med egna sökord kan en sökväg eller ett felmeddelande innehålla ett sökord. Bara feltypen visas.
        print(f"Oväntat fel ({type(fel).__name__}). Kontrollen avbröts.", file=sys.stderr)
        return 1


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")    # tecken som konsolen inte kan visa blir "?"
    sys.exit(main())
