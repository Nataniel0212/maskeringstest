"""Söker igenom paketet efter det som inte får finnas där.

    python bygg/sok_igenom.py [KÄLLA ...] [--namn NAMN] [--mina-namn] [--ord FIL] [--historik]

KÄLLA är paketets rot (git-repot eller en uppackad release-mapp) eller en zip-fil. Standard: paketets
rot, och dist/maskeringstest-pdf-word-1.0.zip om den finns. I git-repot söks filerna som git har och
kontroll/wheels/; i en uppackad mapp alla filer (som i bygg/sha256sums.py).

Vad som söks:

(a) Personnummer: varje följd med 10 eller 12 siffror och giltig kontrollsiffra, också med
    bindestreck, plus eller blanksteg före de fyra sista, som inte är ett testnummer. Testnumren är
    de i bygg/verifierade_testpersonnummer.json som Skatteverket har bekräftat (resultCount 1) och
    189001019802 (verifieringens positiva kontroll). Numren i kontroll/facit.json finns bland dem.
(b) Namn: namnen efter --namn, och med --mina-namn namnen på datorn där skriptet körs: den inloggade
    användarens namn och hemmappens namn, datorns namn, namnet och e-postadressen i git och namnet
    som Office har registrerat (också varje del med minst fyra bokstäver). Namn kortare än fyra
    tecken och allmänna kontonamn (user, admin ...) räknas inte. Skiftläget spelar ingen roll.
    bygg/gor_release.py söker alltid efter namnen på datorn som bygger zip-filen, alltså skaparens.
    Utan --mina-namn söks de inte: paketet har vanliga svenska namn (Anna, Karin ...), och på en
    annan dator vore det namnen på den som kör, inte på den som gjorde paketet.
(c) Sökvägar under Users: en enhetsbokstav, kolon och Users med snedstreck åt något håll (också
    dubblerade, i file:-adresser och URL-kodade), Git Bash-formen (snedstreck, enhetsbokstav,
    snedstreck, Users) och WSL-formen (/mnt/, enhetsbokstav, snedstreck, Users).
--ord FIL: egna ord, ett per rad (tomma rader och rader som börjar med # hoppas över). De räknas per
    ord och fil. Orden står bara i filen, inte i paketet.
--historik: också varje version av varje fil i git-historiken som inte är den nuvarande, och
    commitmeddelandena. Commitarnas författare söks inte (det är kontot som publicerar).

Var det söks: i filnamnen och i filernas byte, avkodade som UTF-8, och för filer som inte är text
också som Latin-1 och UTF-16 (båda byteordningarna, båda förskjutningarna). Zip-filer (Word-filer,
wheels) packas upp, också zip i zip, och kommentarerna i zip-filerna söks. I XML söks också texten
utan taggar, så att text som Word har delat på flera körningar hittas. PNG-filernas textblock packas
upp. I PDF-filer:

* varje objekt för sig, med hexsträngar avkodade (signaturernas certifikat, text i UTF-16) och
  literalsträngar avkodade (oktala koder och andra koder efter bakstreck, och UTF-16 med BOM, som i
  dokumentegenskaperna /Author och /Title)
* varje ström, avkodad (Flate, ASCIIHex, ASCII85), utom bilder och typsnitt; en bifogad fil söks
  som en egen fil, och i en JPEG-bild söks det som inte är bildpunkter (Exif, XMP, kommentarer och
  det som står efter bildens slut)
* sidornas text, så som pdfium läser ut den (kräver pypdfium2)

Det som inte söks redovisas: bildpunkter (text i en bild kräver OCR), andra bilder än JPEG i
PDF-filer (också deras metadata), typsnitt i PDF-filer och krypterade PDF-filer.

Tal som hör till filens uppbyggnad räknas inte som personnummer, men redovisas per regel:
xref-rader i PDF ("0000012345 00000 n"), decimaltal (siffror direkt efter eller före en
decimalpunkt), hexdata (siffrorna i en följd av minst 16 hexadecimala tecken med minst en bokstav
a–f: kontrollsummor och id), sista gruppen i en GUID, en tid i ASN.1 (12 siffror och Z, i
certifikat och signaturer), ett numeriskt id-attribut i XML (id="..."), och siffror i en
PDF-hexsträng (<...>), som söks avkodad i stället.

Tredjepartsfiler (kontroll/wheels/): där söks bara namn och sökvägar. Talen i andras paket är inte
våra uppgifter. Ett namn räknas där bara som helt ord (i en licenstext kan någon annan ha ett namn
som börjar likadant), och en sökväg under Users (från paketets bygge hos utgivaren) redovisas men
är inget fel.

Exitkod 0 när inget hittades, 1 vid träffar och 2 vid fel i anropet eller när genomsökningen inte
blev hel: en fil som inte går att läsa, en trasig zip-fil, eller sidornas text i en PDF-fil som inte
gick att läsa (pypdfium2 saknas, eller pdfium kan inte öppna filen). Kräver bara Pythons
standardbibliotek och, för sidornas text, pypdfium2 (finns i kontrollens miljö). MIT-licens, se
LICENSE i paketet.
"""
from __future__ import annotations

import argparse
import base64
import html
import io
import json
import os
import re
import struct
import subprocess
import sys
import zipfile
import zlib
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

import sha256sums

REPO = Path(__file__).resolve().parents[1]
ZIPNAMN = "maskeringstest-pdf-word-1.0.zip"
POSITIV_KONTROLL = "189001019802"
TREDJEPART = "kontroll/wheels/"
MAX_DJUP = 6

# (a) Personnummer: 6 eller 8 siffror, ett skiljetecken eller inget, 4 siffror, inga siffror runt om.
SKILJETECKEN = "-+ \u00a0\u202f\u2010\u2011\u2012\u2013\u2212"
PNR = re.compile(r"(?<!\d)(\d{6}|\d{8})([" + re.escape(SKILJETECKEN) + r"]?)(\d{4})(?!\d)")
HEX = frozenset("0123456789abcdefABCDEF")
GUID_FORE = re.compile(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-$")
XML_ID = re.compile(r"(?:\s|:)id=[\"']$", re.IGNORECASE)
# (c) Sökvägar under Users.
SOKVAG = re.compile(r"(?<![a-z])[a-z](?::|%3a)(?:[\\/]|%5c|%2f)+users(?:[\\/]|%5c|%2f)"
                    r"|(?<![\w.:/])/(?:mnt/)?[a-z]/users/", re.IGNORECASE)
# (b) Namn som inte räknas: för korta eller för allmänna.
MINSTA_NAMN = 4
ALLMANNA_NAMN = {"user", "users", "admin", "administrator", "administratör", "guest", "gäst", "public",
                 "default", "owner", "root", "test", "runner", "runneradmin"}

# PDF
PDF_OBJ = re.compile(rb"(\d+)\s+(\d+)\s+obj\b")
PDF_STROM = re.compile(rb"(?<!end)stream\r?\n")
PDF_HEXSTRANG = re.compile(rb"(?<!<)<([0-9A-Fa-f\s]+)>(?!>)")
PDF_OKTAL = re.compile(r"\\([0-7]{1,3})")
PDF_STRANG_ELLER_KOMMENTAR = re.compile(rb"[(%]")
PDF_I_STRANG = re.compile(rb"[()\\]")
PDF_KOD = re.compile(rb"([0-7]{1,3})|(\r\n?|\n)|(.)", re.DOTALL)     # det som står efter ett bakstreck
PDF_ESCAPE = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f"}
RADSLUT = re.compile(rb"[\r\n]")
PDF_INLINEBILD = re.compile(rb"\bBI\b.*?\bID\s.*?\sEI\b", re.DOTALL)
PNG_SIGNATUR = b"\x89PNG\r\n\x1a\n"


@dataclass
class Traff:
    kalla: str          # filen, och var i den: "original/06_x.pdf > objekt 12 0 (ström)"
    regel: str          # personnummer, namn, sokvag, ord
    traff: str          # det som hittades, så som det står
    utdrag: str         # texten runt omkring
    tredjepart: bool = False
    antal: int = 1
    fil: str = ""       # filen i paketet som träffen står i (i zip-filen: posten)


def luhn(siffror: str) -> bool:
    """Sant om den tionde siffran är rätt kontrollsiffra för de nio första (personnummer)."""
    summa = 0
    for i, c in enumerate(siffror[:9]):
        d = int(c) * (2 - i % 2)
        summa += d - 9 if d > 9 else d
    return (10 - summa % 10) % 10 == int(siffror[9])


def tillatna_nummer(rot: Path) -> set[str]:
    """Testnumren (12 siffror): de som Skatteverket har bekräftat i bygg/verifierade_testpersonnummer.json
    (resultCount 1) och 189001019802. Inget annat: ett nummer i facit är tillåtet för att det finns
    bland de bekräftade, inte för att det står i facit. En fil som saknas bidrar med inget."""
    nummer = {POSITIV_KONTROLL}
    try:
        verifierade = json.loads((rot / "bygg" / "verifierade_testpersonnummer.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        verifierade = {}
    poster = list(verifierade.get("nummer", [])) + [verifierade.get("kontroller", {}).get("positiv", {})]
    nummer |= {p["testpersonnummer"] for p in poster if p.get("resultCount") == 1}
    return {n for n in nummer if re.fullmatch(r"\d{12}", n)}


# ---------------------------------------------------------------------------
# Namnen ur miljön
# ---------------------------------------------------------------------------

def git_namn(rot: Path) -> list[str]:
    """user.name och user.email i git (repots inställning, annars den globala)."""
    ut = []
    for nyckel in ("user.name", "user.email"):
        try:
            ut.append(subprocess.run(["git", "-C", str(rot), "config", nyckel], capture_output=True, text=True,
                                     encoding="utf-8", check=False).stdout.strip())
        except OSError:
            pass
    return [n for n in ut if n]


def office_namn() -> list[str]:
    """Namnet som Office har registrerat (Windows), det som Word skriver som författare."""
    if sys.platform != "win32":
        return []
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\Common\UserInfo") as nyckel:
            return [str(winreg.QueryValueEx(nyckel, "UserName")[0])]
    except OSError:
        return []


def namn_ur_miljon(rot: Path) -> list[str]:
    """Namnen som söks i (b): användarens, hemmappens och datorns namn, git och Office."""
    namn: list[str] = []

    def lagg_till(n: str) -> None:
        n = n.strip()
        if len(n) >= MINSTA_NAMN and n.casefold() not in ALLMANNA_NAMN:
            namn.append(n)

    def delar(n: str) -> None:
        for del_ in re.findall(r"[^\W\d_]+", n):
            lagg_till(del_)

    for n in (Path.home().name, os.environ.get("USERNAME", ""), os.environ.get("USER", ""),
              os.environ.get("COMPUTERNAME", "")):
        lagg_till(n)
    for n in git_namn(rot):
        if "@" in n:
            delar(n.split("@", 1)[0])           # bara det före @: domänen är inget namn
        else:
            lagg_till(n)
            delar(n)
    for n in office_namn():
        lagg_till(n)
        delar(n)
    return list(dict.fromkeys(namn))


# ---------------------------------------------------------------------------
# Sökningen
# ---------------------------------------------------------------------------

def varianter(data: bytes) -> list[str]:
    """Byten som text: UTF-8 om det går, annars Latin-1, UTF-8 (det som går) och UTF-16."""
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        text = None
    if text is not None and "\x00" not in text:        # NUL: UTF-16 eller binärt, inte text
        return [text]
    ut = [data.decode("latin-1"), data.decode("utf-8", "ignore")]
    for start in (0, 1):
        ut += [data[start:].decode("utf-16-le", "ignore"), data[start:].decode("utf-16-be", "ignore")]
    return ut


def utdrag(text: str, start: int, slut: int) -> str:
    bit = text[max(0, start - 30):slut + 30]
    return re.sub(r"\s+", " ", "".join(c if c.isprintable() else "·" for c in bit))


class Sokning:
    """En genomsökning: lägg till källor med sok_kalla, sok_fil eller sok_blob och läs träffarna i
    traffar (alla) och fel() (det som gör att genomsökningen inte går igenom)."""

    def __init__(self, tillatna: set[str], namn: list[str] | tuple = (), ord_: list[str] | tuple = ()):
        self.tillatna = set(tillatna)
        self.tillatna_tio = {t[-10:] for t in self.tillatna}
        namn = [n for n in dict.fromkeys(namn) if n]
        alternativ = "|".join(re.escape(n) for n in sorted(namn, key=len, reverse=True))
        self.namn_re = re.compile(alternativ, re.IGNORECASE) if namn else None
        # Som helt ord (tredjepartsfiler): ingen bokstav före eller efter (ett genitiv-s får stå efter).
        self.namn_ord_re = (re.compile(r"(?<![^\W\d_])(?:" + alternativ + r")s?(?![^\W\d_])", re.IGNORECASE)
                            if namn else None)
        ord_ = [o for o in dict.fromkeys(ord_) if o]
        self.ord_re = (re.compile("|".join(re.escape(o) for o in sorted(ord_, key=len, reverse=True)), re.IGNORECASE)
                       if ord_ else None)
        self.ord = ord_
        self.antal_namn = len(namn)
        self._traffar: dict[tuple[str, str, str], Traff] = {}
        self._ej_raknade: set[tuple[str, str, str]] = set()
        self.ej_lasta: Counter[str] = Counter()
        self.filer = 0
        self.tredjepartsfiler = 0
        self._fil = ""                   # filen som söks just nu (för Traff.fil)

    @property
    def traffar(self) -> list[Traff]:
        return list(self._traffar.values())

    @property
    def ej_raknade(self) -> Counter[str]:
        """Tal som inte räknas som personnummer, per regel (en gång per källa och tal)."""
        return Counter(regel for _, regel, _ in self._ej_raknade)

    def fel(self) -> list[Traff]:
        """Träffarna som gör att genomsökningen inte går igenom: allt i paketets egna filer, och
        namn i tredjepartsfiler."""
        return [t for t in self.traffar if not t.tredjepart or t.regel == "namn"]

    # -- källor -------------------------------------------------------------

    def sok_kalla(self, kalla: Path) -> None:
        """En mapp (paketets rot) eller en fil (till exempel release-zippen)."""
        if kalla.is_dir():
            for rel in kallans_filer(kalla):
                self.sok_fil(kalla / rel, rel)
        elif zipfile.is_zipfile(kalla):
            self.sok_zipfil(kalla, kalla.name)
        else:
            self.sok_fil(kalla, kalla.name)

    def sok_fil(self, fil: Path, rel: str) -> None:
        self.sok_blob(rel, fil.read_bytes())

    def sok_zipfil(self, fil: Path, namn: str) -> None:
        """En zip-fil med paketet (release-zippen): varje post söks och räknas som en fil."""
        self._fil = namn
        self.sok_text(namn, [namn], False)
        with zipfile.ZipFile(fil) as arkiv:
            if arkiv.comment:
                self.sok_text(f"{namn} > kommentar", varianter(arkiv.comment), False)
            for post in arkiv.infolist():
                if post.comment:
                    self.sok_text(f"{namn} > {post.filename} > kommentar", varianter(post.comment), False)
                if post.is_dir():
                    self.sok_text(f"{namn} > {post.filename}", [post.filename], False)
                else:
                    self.sok_blob(f"{namn} > {post.filename}", arkiv.read(post), eget_namn=post.filename)

    def sok_blob(self, kalla: str, data: bytes, tredjepart: bool = False, djup: int = 0,
                 eget_namn: str | None = None) -> None:
        """Söker i en fil (eller en del av en fil) med namnet kalla."""
        tredjepart = tredjepart or TREDJEPART in kalla.replace("\\", "/")
        if djup == 0:
            self._fil = kalla
            self.filer += 1
            self.tredjepartsfiler += tredjepart
        namn = kalla if eget_namn is None else eget_namn
        if namn:
            self.sok_text(kalla, [namn], tredjepart)
        if djup < MAX_DJUP and data[:4] == b"PK\x03\x04" and self._zip(kalla, data, tredjepart, djup):
            return
        if djup < MAX_DJUP and b"%PDF-" in data[:1024]:
            self._pdf(kalla, data, tredjepart, djup)
            return
        texter = varianter(data)
        if data[:8] == PNG_SIGNATUR:
            self._png(kalla, data, tredjepart)
        if kalla.lower().endswith((".xml", ".rels", ".xmp", ".vml")) or texter[0].lstrip().startswith("<?xml"):
            texter += [html.unescape(re.sub(r"<[^>]*>", "", t)) for t in texter[:2]]
        if "\\u" in texter[0]:
            texter.append(re.sub(r"\\u([0-9a-fA-F]{4})", lambda m: chr(int(m[1], 16)), texter[0]))
        self.sok_text(kalla, texter, tredjepart)

    def sok_historik(self, rot: Path) -> None:
        """Varje version av varje fil i git-historiken som inte finns i HEAD, och commitmeddelandena."""
        def git(*argument: str, indata: bytes | None = None) -> bytes:
            return subprocess.run(["git", "-C", str(rot), *argument], input=indata, capture_output=True,
                                  check=True).stdout
        i_head = {rad.split()[2] for rad in git("ls-tree", "-r", "HEAD").decode("utf-8").splitlines()}
        objekt = {}
        for rad in git("rev-list", "--all", "--objects").decode("utf-8").splitlines():
            sha, _, sokvag = rad.partition(" ")
            if sokvag and sha not in i_head:
                objekt.setdefault(sha, sokvag)
        typer = git("cat-file", "--batch-check", indata="\n".join(objekt).encode() + b"\n").decode().splitlines()
        blobbar = [r.split()[0] for r in typer if r.split()[1:2] == ["blob"]]
        for sha in blobbar:
            self.sok_blob(f"git-historik {sha[:12]} {objekt[sha]}", git("cat-file", "blob", sha))
        for post in git("log", "--all", "--format=%H%x00%B%x01").decode("utf-8").split("\x01"):
            sha, _, meddelande = post.strip().partition("\x00")
            if sha:
                self._fil = f"commit {sha[:12]}"
                self.sok_text(f"commit {sha[:12]} (meddelande)", [meddelande], False)

    # -- text ---------------------------------------------------------------

    def sok_text(self, kalla: str, texter: list[str], tredjepart: bool, pdf: bool = False) -> None:
        """Söker i en text. texter är samma text avkodad på olika sätt: en träff som står i flera
        varianter räknas en gång (antal = det högsta antalet i en variant)."""
        hittat: dict[tuple[str, str], list] = {}
        for text in texter:
            per_variant: Counter[tuple[str, str]] = Counter()
            for regel, start, slut in self._traffar_i(kalla, text, tredjepart, pdf):
                nyckel = (regel, text[start:slut])
                per_variant[nyckel] += 1
                if nyckel not in hittat:
                    hittat[nyckel] = [0, utdrag(text, start, slut)]
            for nyckel, n in per_variant.items():
                hittat[nyckel][0] = max(hittat[nyckel][0], n)
        for (regel, traff), (antal, ut) in hittat.items():
            t = self._traffar.get((kalla, regel, traff))
            if t is None:
                self._traffar[(kalla, regel, traff)] = Traff(kalla, regel, traff, ut, tredjepart, antal,
                                                             self._fil or kalla)
            else:
                t.antal += antal

    def _traffar_i(self, kalla: str, text: str, tredjepart: bool, pdf: bool):
        if not tredjepart:
            for m in PNR.finditer(text):
                siffror = m[1] + m[3]
                if not luhn(siffror[-10:]) or siffror in self.tillatna or (
                        len(siffror) == 10 and siffror in self.tillatna_tio):
                    continue
                regel = strukturellt_tal(text, m, pdf)
                if regel:
                    self._ej_raknade.add((kalla, regel, m[0]))
                else:
                    yield "personnummer", m.start(), m.end()
        namn_re = self.namn_ord_re if tredjepart else self.namn_re
        for regel, monster in (("namn", namn_re), ("sokvag", SOKVAG), ("ord", self.ord_re)):
            if monster is not None:
                for m in monster.finditer(text):
                    yield regel, m.start(), m.end()

    # -- format -------------------------------------------------------------

    def _zip(self, kalla: str, data: bytes, tredjepart: bool, djup: int) -> bool:
        try:
            arkiv = zipfile.ZipFile(io.BytesIO(data))
        except (zipfile.BadZipFile, ValueError):
            return False
        with arkiv:
            if arkiv.comment:
                self.sok_text(f"{kalla} > kommentar", varianter(arkiv.comment), tredjepart)
            for post in arkiv.infolist():
                if post.comment:
                    self.sok_text(f"{kalla} > {post.filename} > kommentar", varianter(post.comment), tredjepart)
                if post.is_dir():
                    self.sok_text(f"{kalla} > {post.filename}", [post.filename], tredjepart)
                    continue
                try:
                    inre = arkiv.read(post)
                except (RuntimeError, NotImplementedError, zipfile.BadZipFile, zlib.error, EOFError):
                    self.ej_lasta["zip-post som inte går att packa upp"] += 1
                    continue
                self.sok_blob(f"{kalla} > {post.filename}", inre, tredjepart, djup + 1, eget_namn=post.filename)
        return True

    def _png(self, kalla: str, data: bytes, tredjepart: bool) -> None:
        """PNG-filens komprimerade textblock (zTXt, iTXt); tEXt står okomprimerat i byten."""
        pos = 8
        while pos + 8 <= len(data):
            langd, typ = struct.unpack(">I4s", data[pos:pos + 8])
            innehall = data[pos + 8:pos + 8 + langd]
            pos += 12 + langd
            try:
                if typ == b"zTXt":
                    nyckel, _, rest = innehall.partition(b"\x00")
                    text = nyckel + b" " + zlib.decompress(rest[1:])
                elif typ == b"iTXt":
                    nyckel, _, rest = innehall.partition(b"\x00")
                    komprimerad, rest = rest[0], rest[2:]
                    _, _, rest = rest.partition(b"\x00")          # språk
                    _, _, rest = rest.partition(b"\x00")          # översatt nyckelord
                    text = nyckel + b" " + (zlib.decompress(rest) if komprimerad else rest)
                else:
                    continue
            except (zlib.error, IndexError):
                self.ej_lasta["png-textblock som inte går att packa upp"] += 1
                continue
            self.sok_text(f"{kalla} > {typ.decode()}", varianter(text), tredjepart)

    def _pdf(self, kalla: str, data: bytes, tredjepart: bool, djup: int) -> None:
        if re.search(rb"/Encrypt\b", data):
            self.ej_lasta["krypterad PDF (strängar och strömmar är krypterade)"] += 1
        rest = bytearray(data)                  # filen utan strömmarnas data
        pos = 0
        while (m := PDF_STROM.search(data, pos)) is not None:
            start = m.end()
            obj = None
            for obj in PDF_OBJ.finditer(data, max(0, m.start() - 65536), m.start()):
                pass
            ordbok = data[obj.end() if obj else max(0, m.start() - 4096):m.start()]
            slut = strommens_slut(data, start, ordbok)
            pos = slut
            rest[start:slut] = b" " * (slut - start)
            var = f"{kalla} > objekt {obj[1].decode()} {obj[2].decode()}" if obj else f"{kalla} > ström"
            if re.search(rb"/Subtype\s*/Image\b", ordbok):
                self.ej_lasta["pdf-bild"] += 1
                if re.search(rb"/(?:DCTDecode|DCT)\b", ordbok):
                    bild = avkoda_strom(data[start:slut], ordbok)        # Flate före DCT, om det finns
                    if bild[:2] == b"\xff\xd8":
                        self.sok_blob(f"{var} (bildens metadata)", jpeg_metadata(bild), tredjepart, djup + 1,
                                      eget_namn="")
                continue
            if re.search(rb"/Length[123]\b|/Subtype\s*/(?:Type1C|CIDFontType0C|OpenType)\b", ordbok):
                self.ej_lasta["pdf-typsnitt"] += 1
                continue
            innehall = avkoda_strom(data[start:slut], ordbok)
            if re.search(rb"/Type\s*/EmbeddedFile\b", ordbok):
                self.sok_blob(f"{var} (bilaga)", innehall, tredjepart, djup + 1, eget_namn="")
                continue
            if PDF_INLINEBILD.search(innehall):
                self.ej_lasta["pdf-bild (i innehållet)"] += len(PDF_INLINEBILD.findall(innehall))
                innehall = PDF_INLINEBILD.sub(b" ", innehall)
            self._pdf_text(f"{var} (ström)", innehall, tredjepart)
        # Objekten, utan strömmarna, ett i taget; det som står utanför objekten (xref, trailer) för sig.
        rest = bytes(rest)
        utanfor, pos = [], 0
        for obj in PDF_OBJ.finditer(rest):
            if obj.start() < pos:
                continue
            slut = rest.find(b"endobj", obj.end())
            slut = len(rest) if slut < 0 else slut + 6
            utanfor.append(rest[pos:obj.start()])
            self._pdf_text(f"{kalla} > objekt {obj[1].decode()} {obj[2].decode()}", rest[obj.start():slut], tredjepart)
            pos = slut
        utanfor.append(rest[pos:])
        self._pdf_text(kalla, b"\n".join(utanfor), tredjepart)
        self._pdf_sidtext(kalla, data, tredjepart)

    def _pdf_text(self, kalla: str, data: bytes, tredjepart: bool) -> None:
        """Ett PDF-objekt eller en avkodad ström: texten, med oktala koder avkodade, med varje
        literalsträng avkodad på sin plats (UTF-16 i dokumentegenskaperna), och varje hexsträng
        avkodad för sig."""
        texter = varianter(data)
        if "\\" in texter[0]:
            texter.append(PDF_OKTAL.sub(lambda m: chr(int(m[1], 8) & 0xFF), texter[0]))
        strangar = pdf_strangar(data) if b"(" in data else []
        if strangar:
            delar, pos = [], 0
            for start, slut, byten in strangar:
                delar += [data[pos:start].decode("latin-1"), "(", strangtext(byten), ")"]
                pos = slut
            texter.append("".join(delar) + data[pos:].decode("latin-1"))
        self.sok_text(kalla, texter, tredjepart, pdf=True)
        for hexstrang in PDF_HEXSTRANG.finditer(data):
            siffror = re.sub(rb"\s", b"", hexstrang[1])
            byten = bytes.fromhex((siffror + b"0" * (len(siffror) % 2)).decode("ascii"))
            self.sok_text(kalla, varianter(byten), tredjepart)        # också UTF-16 (titlar med FEFF)

    def _pdf_sidtext(self, kalla: str, data: bytes, tredjepart: bool) -> None:
        try:
            import pypdfium2 as pdfium
        except ImportError:
            self.ej_lasta["sidans text i PDF (pypdfium2 saknas)"] += 1
            return
        try:
            dokument = pdfium.PdfDocument(data)
        except Exception:                       # noqa: BLE001  (pdfium kastar PdfiumError och andra)
            if data.lstrip().startswith(b"%PDF-") and b"/Root" in data:
                self.ej_lasta["sidans text i PDF (pdfium kunde inte öppna filen)"] += 1
            return
        try:
            for i in range(len(dokument)):
                try:
                    sida = dokument[i]
                    textsida = sida.get_textpage()
                    text = textsida.get_text_range()
                    textsida.close()
                    sida.close()
                except Exception:               # noqa: BLE001
                    self.ej_lasta["sidans text i PDF (pdfium kunde inte läsa en sida)"] += 1
                    continue
                if text:
                    self.sok_text(f"{kalla} > sida {i + 1}", [text], tredjepart)
        finally:
            dokument.close()


def pdf_strangar(data: bytes) -> list[tuple[int, int, bytes]]:
    """Literalsträngarna i ett PDF-objekt eller en ström: (start, slut, byten). Parenteser i par hör
    till strängen, och koderna efter ett bakstreck avkodas (oktala koder, \\n, \\(, en radbrytning
    som fortsätter strängen). En kommentar (% till radens slut) utanför en sträng hoppas över."""
    ut, pos = [], 0
    while (m := PDF_STRANG_ELLER_KOMMENTAR.search(data, pos)) is not None:
        if m[0] == b"%":
            radslut = RADSLUT.search(data, m.end())
            pos = radslut.end() if radslut else len(data)
            continue
        start, pos, djup, byten = m.start(), m.end(), 1, bytearray()
        while djup and (t := PDF_I_STRANG.search(data, pos)) is not None:
            byten += data[pos:t.start()]
            pos = t.end()
            if t[0] == b"\\":
                kod = PDF_KOD.match(data, pos)
                if kod is None:                 # bakstreck sist i datan
                    continue
                pos = kod.end()
                if kod[1]:
                    byten.append(int(kod[1], 8) & 0xFF)
                elif kod[3]:
                    byten += PDF_ESCAPE.get(kod[3], kod[3])
            elif t[0] == b"(":
                djup += 1
                byten += b"("
            else:
                djup -= 1
                if djup:
                    byten += b")"
        if djup:                                # strängen slutar aldrig: resten av datan hör till den
            byten += data[pos:]
            pos = len(data)
        ut.append((start, pos, bytes(byten)))
    return ut


def strangtext(byten: bytes) -> str:
    """En PDF-sträng som text: UTF-16 med BOM (så skrivs dokumentegenskaper och bokmärken med
    tecken utanför ASCII), UTF-8 med BOM (PDF 2.0), annars ett tecken per byte."""
    if byten[:2] == b"\xfe\xff":
        return byten[2:].decode("utf-16-be", "replace")
    if byten[:2] == b"\xff\xfe":
        return byten[2:].decode("utf-16-le", "replace")
    if byten[:3] == b"\xef\xbb\xbf":
        return byten[3:].decode("utf-8", "replace")
    return byten.decode("latin-1")


def jpeg_metadata(data: bytes) -> bytes:
    """Det i en JPEG-bild som inte är bildpunkter: segmenten APP0–APP15 (JFIF, Exif, XMP ...) och COM
    före bilddatan, och det som står efter bildens slut."""
    ut, pos = [], 2
    while pos + 4 <= len(data) and data[pos] == 0xFF:
        markor = data[pos + 1]
        if markor == 0xFF:                      # utfyllnad
            pos += 1
            continue
        if markor in (0xDA, 0xD9):              # bilddatan (SOS) eller slutet
            break
        if markor == 0x01 or 0xD0 <= markor <= 0xD7:
            pos += 2
            continue
        langd = int.from_bytes(data[pos + 2:pos + 4], "big")
        if 0xE0 <= markor <= 0xEF or markor == 0xFE:
            ut.append(data[pos + 4:pos + 2 + langd])
        pos += 2 + langd
    slut = data.find(b"\xff\xd9", pos)
    if slut >= 0 and data[slut + 2:].strip(b"\x00\t\r\n "):
        ut.append(data[slut + 2:])
    return b"\n".join(ut)


def strukturellt_tal(text: str, m: re.Match, pdf: bool) -> str | None:
    """Regeln som gör att talet m inte räknas som personnummer, eller None."""
    start, slut = m.start(), m.end()
    bara_siffror = not m[2]
    if bara_siffror and len(m[0]) == 10 and re.match(r" \d{5} [nf]", text[slut:slut + 9]):
        return "xref"
    if re.search(r"\d\.$", text[max(0, start - 2):start]) or re.match(r"\.\d", text[slut:slut + 2]):
        return "decimaltal"
    if pdf:
        vanster = text.rfind("<", max(0, start - 4096), start)
        hoger = text.find(">", slut, slut + 4096)
        if vanster >= 0 and hoger >= 0 and text[vanster - 1:vanster] != "<" and text[hoger + 1:hoger + 2] != ">" \
                and re.fullmatch(r"[0-9A-Fa-f\s]*", text[vanster + 1:hoger]):
            return "pdf-hexsträng"
    if bara_siffror:
        if len(m[0]) == 12 and GUID_FORE.search(text[max(0, start - 24):start]):
            return "guid"
        if len(m[0]) == 12 and text[slut:slut + 1] == "Z":
            return "asn1-tid"                   # UTCTime i certifikat och signaturer: ÅÅMMDDTTMMSSZ
        if XML_ID.search(text[max(0, start - 8):start]) and text[slut:slut + 1] == text[start - 1:start]:
            return "xml-id"                     # id="..." i XML (Word: docPr id)
        a, b = start, slut
        while a > 0 and text[a - 1] in HEX:
            a -= 1
        while b < len(text) and text[b] in HEX:
            b += 1
        if b - a >= 16 and re.search(r"[a-fA-F]", text[a:b]):
            return "hexdata"
    return None


def strommens_slut(data: bytes, start: int, ordbok: bytes) -> int:
    """Var strömmens data slutar: efter /Length om den stämmer, annars före nästa endstream."""
    langd = re.search(rb"/Length\s+(\d+)\b(?!\s+\d+\s+R)", ordbok)
    if langd:
        slut = start + int(langd[1])
        if re.match(rb"\s*endstream", data[slut:slut + 20]):
            return slut
    slut = data.find(b"endstream", start)
    return len(data) if slut < 0 else slut


def avkoda_strom(data: bytes, ordbok: bytes) -> bytes:
    """Strömmens data efter filtren Flate, ASCIIHex och ASCII85 (i ordning). Ett annat filter, eller
    ett fel, lämnar datan som den är från det steget."""
    filter_ = re.search(rb"/Filter\s*(\[[^\]]*\]|/\w+)", ordbok)
    for namn in re.findall(rb"/(\w+)", filter_[1]) if filter_ else []:
        try:
            if namn in (b"FlateDecode", b"Fl"):
                data = zlib.decompressobj().decompress(data)
            elif namn in (b"ASCIIHexDecode", b"AHx"):
                siffror = re.sub(rb"[^0-9A-Fa-f]", b"", data.split(b">", 1)[0])
                data = bytes.fromhex((siffror + b"0" * (len(siffror) % 2)).decode("ascii"))
            elif namn in (b"ASCII85Decode", b"A85"):
                data = base64.a85decode(data.split(b"~>", 1)[0].strip() + b"~>", adobe=True)
            else:
                break
        except (zlib.error, ValueError):
            break
    return data


def kallans_filer(rot: Path) -> list[str]:
    """Filerna i paketets rot: i git-repot git-filerna och kontroll/wheels/, annars alla filer
    (utom .git, .venv, __pycache__ m.fl., se bygg/sha256sums.py), och SHA256SUMS."""
    filer = sha256sums.paketets_filer(rot)
    if (rot / sha256sums.FILNAMN).is_file():
        filer.append(sha256sums.FILNAMN)
    hjul = rot / TREDJEPART
    if sha256sums.git_filer(rot) is not None and hjul.is_dir():
        filer += [TREDJEPART + p.name for p in hjul.iterdir() if p.is_file()]
    return sorted(set(filer))


# ---------------------------------------------------------------------------
# Kommandoraden
# ---------------------------------------------------------------------------

def skriv_rapport(s: Sokning, kallor: list[Path]) -> None:
    print(f"Genomsökning av {', '.join(k.name or str(k) for k in kallor)}: {s.filer} filer "
          f"(varav {s.tredjepartsfiler} tredjepartsfiler), {s.antal_namn} namn, {len(s.ord)} egna ord.")
    if s.ej_lasta:
        print("Lästes inte: " + ", ".join(f"{n} {r}" for r, n in sorted(s.ej_lasta.items())) + ".")
    if s.ej_raknade:
        print("Tal som inte räknas som personnummer (filens uppbyggnad): "
              + ", ".join(f"{r} {n}" for r, n in sorted(s.ej_raknade.items())) + ".")
    fel = s.fel()
    print(f"\nTräffar: {len(fel)}")
    for t in sorted(fel, key=lambda t: (t.regel, t.kalla)):
        print(f"  {t.regel:<12} {t.kalla}: '{t.traff}' ({t.antal} st)  …{t.utdrag}…")
    ovriga = [t for t in s.traffar if t not in fel]
    if ovriga:
        print(f"\nTredjepartsfiler, inget fel ({len(ovriga)}):")
        for t in sorted(ovriga, key=lambda t: (t.regel, t.kalla)):
            print(f"  {t.regel:<12} {t.kalla}: '{t.traff}' ({t.antal} st)  …{t.utdrag}…")
    if s.ord:
        print("\nEgna ord (--ord), per ord och fil:")
        for o in s.ord:
            per_fil = Counter()
            for t in s.traffar:
                if t.regel == "ord" and t.traff.casefold() == o.casefold():
                    per_fil[t.fil + (" (tredjepart)" if t.tredjepart else "")] += t.antal
            print(f"  {o}: {sum(per_fil.values())}" + "".join(f"\n    {n:>5}  {f}" for f, n in sorted(per_fil.items())))


def main(argv: list[str] | None = None) -> int:
    tolk = argparse.ArgumentParser(prog="sok_igenom.py", description="Söker igenom paketet efter personnummer som "
                                   "inte är testnummer, sökvägar under Users och namn (--namn, --mina-namn).")
    tolk.add_argument("kallor", nargs="*", metavar="KÄLLA", help="paketets rot eller en zip-fil (standard: "
                      "paketets rot och dist/" + ZIPNAMN + " om den finns)")
    tolk.add_argument("--namn", action="append", default=[], help="ett namn att söka efter (kan upprepas)")
    tolk.add_argument("--mina-namn", action="store_true", help="sök också efter namnen på den här datorn "
                      "(användaren, hemmappen, datorn, git och Office); gor_release.py gör det alltid")
    tolk.add_argument("--ord", metavar="FIL", help="egna ord att söka efter, ett per rad")
    tolk.add_argument("--historik", action="store_true", help="sök också i git-historiken och commitmeddelandena")
    arg = tolk.parse_args(argv)
    kallor = [Path(k) for k in arg.kallor] or [REPO] + [p for p in [REPO / "dist" / ZIPNAMN] if p.is_file()]
    for kalla in kallor:
        if not kalla.exists():
            print(f"{kalla} finns inte", file=sys.stderr)
            return 2
    ord_ = []
    if arg.ord:
        try:
            rader = Path(arg.ord).read_text(encoding="utf-8-sig").splitlines()
        except OSError:
            print("--ord: filen går inte att läsa", file=sys.stderr)
            return 2
        ord_ = [r.strip() for r in rader if r.strip() and not r.lstrip().startswith("#")]
    namn = (namn_ur_miljon(REPO) if arg.mina_namn else []) + arg.namn
    s = Sokning(tillatna_nummer(REPO), namn=namn, ord_=ord_)
    try:
        for kalla in kallor:
            s.sok_kalla(kalla)
    except OSError as e:
        print(f"Går inte att läsa {e.filename or kalla}: {e.strerror or e}", file=sys.stderr)
        return 2
    except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError) as e:
        print(f"Går inte att läsa {kalla}: zip-filen är trasig eller krypterad ({e})", file=sys.stderr)
        return 2
    if arg.historik:
        s.sok_historik(REPO)
    skriv_rapport(s, kallor)
    if s.fel():
        return 1
    if ofullstandig := sorted(r for r in s.ej_lasta if r.startswith("sidans text i PDF")):
        print("\nGenomsökningen är inte hel: " + ", ".join(ofullstandig) + ". I PDF-filer från Word är "
              "sidornas text den enda vägen till texten. Kör skriptet i kontrollens miljö (med pypdfium2).",
              file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="replace")
    sys.exit(main())
