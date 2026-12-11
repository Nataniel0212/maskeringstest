"""Prov för genomsökningen av paketet (bygg/sok_igenom.py).

* personnummer: varje följd med 10 eller 12 siffror och giltig kontrollsiffra, i alla skrivsätt, som
  inte är ett av testnumren (de som Skatteverket bekräftat i bygg/verifierade_testpersonnummer.json
  och 189001019802; facits nummer finns bland dem men är inte tillåtna för att de står i facit)
* tal som hör till filens uppbyggnad räknas inte men redovisas per regel: xref-rader, decimaltal,
  hexdata (kontrollsummor, id), GUID:er, ASN.1-tider, id-attribut i XML och PDF-hexsträngar (som
  avkodas och söks i stället)
* skaparens namn (skiftläget spelar ingen roll) och sökvägar under Users, i alla skrivsätt
* var det letas: sidans text, komprimerade PDF-strömmar (också objektströmmar), hexsträngar,
  literalsträngar i UTF-16 med oktala koder (dokumentegenskaperna), JPEG-bildernas metadata i
  PDF-filer, Word-delar (också text som Word delat på flera körningar), zip i zip, kommentarer i
  zip-filer, UTF-16, PNG-textblock och filnamnen; bildpunkter och typsnitt i PDF-filer läses inte
  (redovisas)
* tredjepartspaketen (kontroll/wheels/): bara namn och sökvägar; en sökväg där räknas inte som fel,
  ett namn bara som helt ord
* egna ord ur en fil (--ord) räknas per ord och fil
* namnen ur miljön: hemmappens och kontots namn, datorns namn, git och Office; på kommandoraden bara
  med --mina-namn (hos IT vore det deras namn, och testfilerna har vanliga svenska namn)
* en fil som inte går att läsa, en trasig zip-fil och sidornas text i PDF som inte kunde läsas
  (pypdfium2 saknas) ger exitkod 2
* hela repot ger inga träffar

Inga riktiga uppgifter står i provet: personnumren räknas fram med kontrollsiffra när provet körs,
namnet är påhittat och sökvägarna sätts ihop av delar (annars hittade genomsökningen provet självt).
"""
from __future__ import annotations

import io
import json
import struct
import subprocess
import sys
import zipfile
import zlib
from pathlib import Path

import pytest

BYGG = Path(__file__).resolve().parents[1]
REPO = BYGG.parent

import sok_igenom as si  # noqa: E402

NAMN = "Provskapare"
USERS = "Users"                                   # se docstringen
TILLATNA = si.tillatna_nummer(REPO)


def kontrollsiffra(nio: str) -> str:
    """Den tionde siffran (Luhn) för nio siffror."""
    summa = 0
    for i, c in enumerate(nio):
        d = int(c) * (2 if i % 2 == 0 else 1)
        summa += d - 9 if d > 9 else d
    return str((10 - summa % 10) % 10)


def pnr(nio: str = "811218987") -> str:
    """Ett påhittat tiosiffrigt nummer med giltig kontrollsiffra (inte ett testnummer)."""
    tio = nio + kontrollsiffra(nio)
    assert not any(t.endswith(tio) for t in TILLATNA)
    return tio


def sokning(**kw) -> si.Sokning:
    kw.setdefault("namn", [NAMN])
    return si.Sokning(tillatna=TILLATNA, **kw)


def regler(s: si.Sokning) -> list[str]:
    return sorted(t.regel for t in s.traffar)


# ---------------------------------------------------------------------------
# Personnummer
# ---------------------------------------------------------------------------

def test_tillatna_nummer():
    facit = json.loads((REPO / "kontroll" / "facit.json").read_text(encoding="utf-8"))
    i_facit = {v["varde"].replace("-", "") for f in facit["fall"].values() for v in f["varden"]
               if v["typ"] == "personnummer"}
    assert i_facit <= TILLATNA
    assert "189001019802" in TILLATNA
    verifierade = json.loads((BYGG / "verifierade_testpersonnummer.json").read_text(encoding="utf-8"))
    bekraftade = {n["testpersonnummer"] for n in verifierade["nummer"] if n["resultCount"] == 1}
    assert bekraftade <= TILLATNA
    # Facits nummer är tillåtna för att de är Skatteverkets testnummer, inte för att de står i facit:
    # ett nummer i facit som Skatteverket inte har bekräftat ska fälla provet, inte vitlistas.
    assert i_facit <= bekraftade, sorted(i_facit - bekraftade)
    # Den negativa kontrollen i verifieringen (resultCount 0) är inget testnummer.
    assert verifierade["kontroller"]["negativ"]["testpersonnummer"] not in TILLATNA
    assert all(len(t) == 12 and t.isdigit() for t in TILLATNA)


def test_tillatna_ar_bara_de_bekraftade(tmp_path):
    """Tillåtna är numren som Skatteverket har bekräftat (resultCount 1) och verifieringens positiva
    kontroll, inget annat: ett nummer blir inte tillåtet för att det står i facit (provet ovan ser
    till att facits nummer finns bland de bekräftade)."""
    bekraftat, obekraftat, i_facit = ("19" + pnr(n) for n in ("850101123", "850202234", "850303345"))
    (tmp_path / "bygg").mkdir()
    (tmp_path / "kontroll").mkdir()
    (tmp_path / "bygg" / "verifierade_testpersonnummer.json").write_text(json.dumps({"nummer": [
        {"testpersonnummer": bekraftat, "resultCount": 1}, {"testpersonnummer": obekraftat, "resultCount": 0}]}),
        encoding="utf-8")
    (tmp_path / "kontroll" / "facit.json").write_text(json.dumps({"fall": {"01": {"varden": [
        {"id": "01-pnr", "typ": "personnummer", "varde": i_facit}]}}}), encoding="utf-8")
    assert si.tillatna_nummer(tmp_path) == {bekraftat, "189001019802"}


def test_luhn():
    tio = pnr()
    assert si.luhn(tio)
    assert not si.luhn(tio[:9] + str((int(tio[9]) + 1) % 10))


@pytest.mark.parametrize("form", ["{t}", "19{t}", "{d}-{s}", "{d}+{s}", "{d} {s}", "19{d}-{s}", "{d}\u2011{s}",
                                  "19{d}\u00a0{s}"])
def test_hittar_personnummer_i_alla_skrivsatt(form):
    tio = pnr()
    text = "Sökande: " + form.format(t=tio, d=tio[:6], s=tio[6:]) + ", beslut"
    s = sokning()
    s.sok_blob("brev.txt", text.encode("utf-8"))
    assert regler(s) == ["personnummer"]
    assert s.traffar[0].kalla == "brev.txt"


def test_testnummer_och_fel_kontrollsiffra_raknas_inte():
    tio = pnr()
    fel = tio[:9] + str((int(tio[9]) + 1) % 10)
    test12 = sorted(TILLATNA)[0]
    text = f"{fel} 19{fel} {test12} {test12[2:]} {test12[2:8]}-{test12[8:]} {test12[:8]}-{test12[8:]}"
    s = sokning()
    s.sok_blob("brev.txt", text.encode("utf-8"))
    assert s.traffar == []


def test_tal_i_andra_tal_raknas_inte_men_redovisas():
    tio = pnr()
    text = "\n".join([
        f"xref\n0 2\n{tio} 00000 n \n",                          # xref-rad
        f"1 0 0 -1 71.{tio[:6]} {tio[6:]} Tm",                    # decimaltal (koordinat)
        f"{tio}.25 w",                                            # heltalsdelen i ett decimaltal
        f"4f3a38146ebf99b5b1c1e6445cc5dd{tio}e16  fil",           # en kontrollsumma
        f"w14:id=\"{{11111111-2222-3333-4444-19{tio}}}\"",        # sista gruppen i en GUID
        "abc",
    ])
    s = sokning()
    s.sok_blob("data.txt", text.encode("utf-8"))
    assert s.traffar == []
    assert {"xref", "decimaltal", "hexdata", "guid"} <= set(s.ej_raknade)


def test_tidsstampel_och_xml_id_raknas_inte_men_redovisas():
    """En ASN.1-tid i ett certifikat eller en signatur (ÅÅMMDDTTMMSS och Z) och ett numeriskt id i
    XML (Word ger bilder ett slumpat id, docPr id="...") har ibland giltig kontrollsiffra av en slump.
    Båda har hittats i git-historiken (fall 06 och 13 före ombyggnad)."""
    tio = pnr()
    s = sokning()
    s.sok_blob("signatur.der", b"\x17\x0d" + ("26" + tio).encode() + b"Z0-\x06\x09\x2a\x86")
    s.sok_blob("word/document.xml", f'<wp:docPr id="{tio}" name="Bildobjekt 2"/><w:t>Testfil</w:t>'.encode())
    assert s.traffar == []
    assert s.ej_raknade["asn1-tid"] == 1 and s.ej_raknade["xml-id"] == 1
    # Samma tal i vanlig text, eller i ett attribut som inte är ett id, räknas.
    s.sok_blob("brev.xml", f'<w:t>Pnr 26{tio}</w:t><x val="{tio}"/>'.encode())
    assert regler(s) == ["personnummer", "personnummer"]


def test_kort_bokstavsfoljd_fore_numret_raknas():
    """Hexregeln gäller bara långa följder (minst 16 tecken) med en bokstav a–f: 'Dnr' eller 'abc' före
    numret gör det inte till hexdata."""
    tio = pnr()
    s = sokning()
    s.sok_blob("brev.txt", f"Pnr:{tio} abc{tio}".encode("utf-8"))
    assert regler(s) == ["personnummer"] and s.traffar[0].antal == 2


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------

def pdf_med_objekt(*objekt: bytes) -> bytes:
    """En PDF-fil (bara byte, inte nödvändigtvis giltig för en läsare) med objekten i ordning."""
    delar = [b"%PDF-1.7\n"]
    for i, o in enumerate(objekt, 1):
        delar.append(b"%d 0 obj\n" % i + o + b"\nendobj\n")
    delar.append(b"trailer\n<< /Size %d >>\n%%%%EOF\n" % (len(objekt) + 1))
    return b"".join(delar)


def strom(ordbok: bytes, data: bytes, flate: bool = True) -> bytes:
    if flate:
        data = zlib.compress(data)
        ordbok += b" /Filter /FlateDecode"
    return b"<< " + ordbok + b" /Length %d >>\nstream\n" % len(data) + data + b"\nendstream"


def test_pdf_komprimerad_strom_och_bilaga():
    tio = pnr()
    inre = f"Signeringslogg: {tio}".encode("ascii")
    s = sokning()
    s.sok_blob("fall.pdf", pdf_med_objekt(strom(b"", b"BT (" + tio.encode() + b") Tj ET"),
                                          strom(b"/Type /EmbeddedFile", inre)))
    assert regler(s) == ["personnummer", "personnummer"]
    assert any("bilaga" in t.kalla for t in s.traffar)


def test_pdf_bilder_och_typsnitt_lases_inte():
    tio = pnr().encode()
    s = sokning()
    s.sok_blob("fall.pdf", pdf_med_objekt(strom(b"/Type /XObject /Subtype /Image /Width 9", b"\x00" + tio),
                                          strom(b"/Length1 40", b"\x01" + tio, flate=False),
                                          strom(b"/Subtype /Type1C", b"\x02" + tio)))
    assert s.traffar == []
    assert s.ej_lasta["pdf-bild"] == 1 and s.ej_lasta["pdf-typsnitt"] == 2


def test_pdf_hexstrang_avkodas():
    """En hexsträng söks avkodad: UTF-16 (titeln) och byte (signaturens certifikat). Siffrorna i
    själva hexsträngen räknas inte: de är kodade tecken eller glyfnummer."""
    tio = pnr()
    titel = ("\ufeffSökande " + tio).encode("utf-16-be").hex().upper().encode()
    cert = (b"\x30\x82\x01\x0a\x13\x0d" + tio.encode()).hex().encode()
    s = sokning()
    s.sok_blob("fall.pdf", pdf_med_objekt(b"<< /Title <" + titel + b"> >>",
                                          b"<< /Contents <" + cert + b"> >>",
                                          strom(b"", b"BT <" + tio.encode() + b"> Tj ET")))
    assert regler(s) == ["personnummer", "personnummer"]
    assert "pdf-hexsträng" in s.ej_raknade


def pdf_literal(text: str) -> bytes:
    """text som PDF-literalsträng i UTF-16BE med BOM, så som Word och pypdf skriver /Author och
    /Title: varje byte utanför ASCII som oktal kod, parenteser och bakstreck med bakstreck framför."""
    ut = bytearray(b"(")
    for b in b"\xfe\xff" + text.encode("utf-16-be"):
        if b in b"()\\":
            ut += b"\\" + bytes([b])
        elif 32 <= b < 127:
            ut.append(b)
        else:
            ut += b"\\%03o" % b
    return bytes(ut + b")")


def test_pdf_literalstrang_i_utf16_med_oktala_koder():
    """Dokumentegenskaperna (/Author, /Title) i UTF-16 skrivna med oktala koder söks avkodade, både
    i ett vanligt objekt och i en komprimerad objektström."""
    tio = pnr()
    info = (b"<< /Author " + pdf_literal(NAMN) + b" /Title " + pdf_literal(f"Sökande (19{tio[:6]}-{tio[6:]})")
            + b" /Producer (Testfil \\(Exempelby\\)) >>")
    s = sokning()
    s.sok_blob("fall.pdf", pdf_med_objekt(info))
    assert regler(s) == ["namn", "personnummer"]
    s = sokning()
    s.sok_blob("fall.pdf", pdf_med_objekt(strom(b"/Type /ObjStm /N 1 /First 4", b"2 0 " + info)))
    assert regler(s) == ["namn", "personnummer"]
    assert all("objekt 1 0 (ström)" in t.kalla for t in s.traffar)


def test_pdf_jpeg_metadata_soks_men_inte_bildpunkterna():
    """I en JPEG-bild i en PDF-fil (DCTDecode) söks bildens metadata (Exif, XMP och kommentarer står
    före bilddatan), men inte bilddatan."""
    def segment(markor: bytes, data: bytes) -> bytes:
        return b"\xff" + markor + struct.pack(">H", len(data) + 2) + data
    tio = pnr().encode()
    jpeg = (b"\xff\xd8" + segment(b"\xe0", b"JFIF\x00\x01\x02")
            + segment(b"\xe1", b"Exif\x00\x00MM\x00*Artist\x00" + NAMN.encode())
            + segment(b"\xfe", b"Sparad i C:\\" + USERS.encode() + b"\\nagon\\bild.jpg")
            + segment(b"\xda", b"\x01\x01\x00") + b"\x92" + tio + b"\x93\xff\xd9")
    s = sokning()
    s.sok_blob("fall.pdf", pdf_med_objekt(strom(b"/Type /XObject /Subtype /Image /Filter /DCTDecode", jpeg,
                                                flate=False)))
    assert regler(s) == ["namn", "sokvag"]
    assert all("bildens metadata" in t.kalla for t in s.traffar)
    assert s.ej_lasta["pdf-bild"] == 1


def test_pdf_sidans_text(tmp_path):
    from reportlab.pdfgen import canvas
    tio = pnr()
    fil = tmp_path / "brev.pdf"
    c = canvas.Canvas(str(fil))
    c.drawString(72, 720, f"Sökande: {tio[:6]}-{tio[6:]}")
    c.save()
    s = sokning()
    s.sok_blob("brev.pdf", fil.read_bytes())
    assert any(t.regel == "personnummer" and "sida 1" in t.kalla for t in s.traffar)


# ---------------------------------------------------------------------------
# Word, zip, UTF-16, PNG
# ---------------------------------------------------------------------------

def zip_byte(poster: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for namn, data in poster.items():
            z.writestr(namn, data)
    return buf.getvalue()


def test_word_text_delad_pa_korningar():
    tio = pnr()
    xml = (f'<w:document><w:body><w:p><w:r><w:t>Sökande: {tio[:4]}</w:t></w:r><w:r><w:t>{tio[4:]}'
           f'</w:t></w:r></w:p></w:body></w:document>').encode("utf-8")
    s = sokning()
    s.sok_blob("fall.docx", zip_byte({"word/document.xml": xml}))
    assert regler(s) == ["personnummer"]
    assert "word/document.xml" in s.traffar[0].kalla


def test_zip_i_zip_utf16_och_filnamn():
    inre = zip_byte({"data.bin": b"\x00\x01" + ("Sparad av " + NAMN.upper()).encode("utf-16-le") + b"\x00"})
    s = sokning()
    s.sok_blob("paket.zip", zip_byte({"bilaga.zip": inre, f"mapp/{NAMN.lower()}.txt": b"tom"}))
    assert regler(s) == ["namn", "namn"]
    assert any("data.bin" in t.kalla for t in s.traffar)


def test_kommentar_per_post_i_zip(tmp_path):
    """En zip-post kan ha en egen kommentar (utöver arkivets), i en inre zip och i release-zippen."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        info = zipfile.ZipInfo("a.txt")
        info.comment = f"Packad av {NAMN}".encode("utf-8")
        z.writestr(info, b"tom")
    s = sokning()
    s.sok_blob("paket.zip", buf.getvalue())
    assert regler(s) == ["namn"] and "kommentar" in s.traffar[0].kalla
    (tmp_path / "release.zip").write_bytes(buf.getvalue())
    s = sokning()
    s.sok_zipfil(tmp_path / "release.zip", "release.zip")
    assert regler(s) == ["namn"] and "kommentar" in s.traffar[0].kalla


def png_med_ztxt(text: str) -> bytes:
    def block(typ: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + typ + data + struct.pack(">I", zlib.crc32(typ + data))
    return (b"\x89PNG\r\n\x1a\n" + block(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 0, 0, 0, 0))
            + block(b"zTXt", b"Author\x00\x00" + zlib.compress(text.encode("latin-1"))) + block(b"IEND", b""))


def test_png_textblock():
    s = sokning()
    s.sok_blob("bild.png", png_med_ztxt("Fotograf " + NAMN))
    assert regler(s) == ["namn"]


# ---------------------------------------------------------------------------
# Sökvägar och namn
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("sokvag", ["C:\\" + USERS + "\\nagon\\fil.docx", "c:/" + USERS.lower() + "/nagon",
                                    "file:///C:/" + USERS + "/nagon/mall.dotm", "C:\\\\" + USERS + "\\\\nagon",
                                    "/c/" + USERS + "/nagon/repo", "C%3A%5C" + USERS + "%5Cnagon",
                                    "/mnt/c/" + USERS + "/nagon/repo"])
def test_sokvag_under_users(sokvag):
    s = sokning()
    s.sok_blob("mall.json", sokvag.encode("utf-8"))
    s.sok_blob("bin.dat", b"\xff\xfe" + sokvag.encode("utf-16-le"))
    assert regler(s) == ["sokvag", "sokvag"]


def test_andra_sokvagar_ar_inga_traffar():
    s = sokning()
    s.sok_blob("a.txt", b"C:\\Mallar\\beslut.dotx D:/arbete/rapport %LOCALAPPDATA%\\Programs users.noreply")
    assert s.traffar == []


def test_namn_i_text_och_skiftlage():
    s = sokning()
    s.sok_blob("README.md", f"Skapad av {NAMN.lower()}.".encode("utf-8"))
    assert regler(s) == ["namn"]


# ---------------------------------------------------------------------------
# Tredjepartspaketen och egna ord
# ---------------------------------------------------------------------------

def test_tredjepart_bara_namn_och_sokvagar(tmp_path):
    """I kontroll/wheels/ söks inga personnummer (talen där är inte våra uppgifter). En sökväg
    under Users (paketets eget bygge hos utgivaren) redovisas men är inget fel. Ett namn räknas
    bara som helt ord: i en licenstext kan någon annan heta något som börjar likadant."""
    hjul = tmp_path / "kontroll" / "wheels"
    hjul.mkdir(parents=True)
    tio = pnr()
    (hjul / "a-1-py3-none-any.whl").write_bytes(zip_byte({
        "a/x.pyd": b"\x00C:\\" + USERS.encode() + b"\\runneradmin\\build\\x.pdb\x00" + tio.encode(),
        "a/LICENSE": f"Copyright {NAMN}son och {NAMN}a".encode()}))
    s = sokning()
    s.sok_fil(hjul / "a-1-py3-none-any.whl", "kontroll/wheels/a-1-py3-none-any.whl")
    assert regler(s) == ["sokvag"] and s.traffar[0].tredjepart
    assert s.fel() == []
    (hjul / "b-1-py3-none-any.whl").write_bytes(zip_byte({"b/LICENSE": f"Copyright (c) {NAMN}".encode()}))
    s.sok_fil(hjul / "b-1-py3-none-any.whl", "kontroll/wheels/b-1-py3-none-any.whl")
    assert [t.regel for t in s.fel()] == ["namn"]


def test_egna_ord_per_ord_och_fil():
    s = sokning(ord_=["Exempelort", "Annanort"])
    s.sok_blob("a.md", b"Exempelort och EXEMPELORT")
    s.sok_blob("b.py", b"# annanort")
    assert sorted((t.regel, t.traff.casefold(), t.kalla) for t in s.traffar) == [
        ("ord", "annanort", "b.py"), ("ord", "exempelort", "a.md"), ("ord", "exempelort", "a.md")]


# ---------------------------------------------------------------------------
# Namnen ur miljön, kommandoraden och hela repot
# ---------------------------------------------------------------------------

def test_namn_ur_miljon(monkeypatch, tmp_path):
    hem = tmp_path / "provanv"
    hem.mkdir()
    monkeypatch.setattr(Path, "home", classmethod(lambda cls: hem))
    monkeypatch.setenv("USERNAME", "user")                  # för allmänt: räknas inte
    monkeypatch.setenv("COMPUTERNAME", "PROV-DATOR")
    monkeypatch.setattr(si, "git_namn", lambda rot: ["Provperson0212", "123+Provperson0212@users.noreply.example"])
    monkeypatch.setattr(si, "office_namn", lambda: ["Bo Efterprov"])
    namn = si.namn_ur_miljon(REPO)
    for maste in ("provanv", "PROV-DATOR", "Provperson0212", "Provperson", "Bo Efterprov", "Efterprov"):
        assert maste in namn, maste
    for inte in ("user", "Bo", "users", "noreply", "example", "PROV", "DATOR"):
        assert inte not in namn, inte


def test_kommandoraden(tmp_path, capsys):
    ren = tmp_path / "ren"
    ren.mkdir()
    (ren / "a.txt").write_text("Diarienummer 2026-123", encoding="utf-8")
    assert si.main([str(ren), "--namn", NAMN]) == 0
    smutsig = tmp_path / "smutsig"
    smutsig.mkdir()
    (smutsig / "b.txt").write_text(f"Sökande {pnr()}", encoding="utf-8")
    assert si.main([str(smutsig), "--namn", NAMN]) == 1
    assert "b.txt" in capsys.readouterr().out


def test_kommandoraden_namnen_ur_miljon_bara_med_mina_namn(tmp_path, monkeypatch, capsys):
    """Kör IT skriptet söker det inte efter namnen på deras dator: paketet har vanliga svenska namn
    (Anna, Karin ...), och en sökning efter IT-personens eget namn säger inget om paketet. Bara med
    --mina-namn. bygg/gor_release.py söker alltid efter namnen på datorn som bygger zip-filen."""
    monkeypatch.setattr(si, "namn_ur_miljon", lambda rot: [NAMN])
    mapp = tmp_path / "paket"
    mapp.mkdir()
    (mapp / "a.txt").write_text(f"Handläggare: {NAMN}", encoding="utf-8")
    assert si.main([str(mapp)]) == 0
    assert "0 namn" in capsys.readouterr().out
    assert si.main([str(mapp), "--mina-namn"]) == 1
    assert si.main([str(mapp), "--namn", NAMN]) == 1


def test_kommandoraden_fil_som_inte_gar_att_lasa(tmp_path, monkeypatch, capsys):
    """En fil som inte går att läsa är ett fel i körningen (exitkod 2), inte ett rent paket."""
    (tmp_path / "a.txt").write_text("text", encoding="utf-8")

    def las_inte(self, fil, rel):
        raise PermissionError(13, "Åtkomst nekad", str(fil))
    monkeypatch.setattr(si.Sokning, "sok_fil", las_inte)
    assert si.main([str(tmp_path)]) == 2
    assert "a.txt" in capsys.readouterr().err


def test_kommandoraden_trasig_zipfil(tmp_path, capsys):
    """En zip-fil som går att öppna men vars innehåll är trasigt (kontrollsumman stämmer inte) är ett
    fel i körningen (exitkod 2) med en rad som säger vilken fil, inte ett avbrott och inte träffar."""
    data = bytearray(zip_byte({"paket-1.0/README.md": "Testfil, alla uppgifter är påhittade. ".encode() * 20}))
    data[data.index(b"Testfil")] = ord("X")
    zipfil = tmp_path / "paket.zip"
    zipfil.write_bytes(bytes(data))
    assert zipfile.is_zipfile(zipfil)
    assert si.main([str(zipfil)]) == 2
    assert "paket.zip" in capsys.readouterr().err


def test_kommandoraden_utan_pdfium_ar_ingen_hel_genomsokning(tmp_path, monkeypatch, capsys):
    """Utan pypdfium2 söks inte sidornas text i PDF-filerna, och i PDF-filerna från Word är den den
    enda vägen till texten (glyferna står som hexkoder). "Träffar: 0" vore då ett falskt rent:
    exitkod 2 och en rad som säger varför."""
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(tmp_path / "brev.pdf"))
    c.drawString(72, 720, "Testfil")
    c.save()
    assert si.main([str(tmp_path)]) == 0
    monkeypatch.setitem(sys.modules, "pypdfium2", None)        # import pypdfium2 ger ImportError
    capsys.readouterr()
    assert si.main([str(tmp_path)]) == 2
    assert "pypdfium2" in capsys.readouterr().err


def test_zipfil_som_kalla(tmp_path):
    zipfil = tmp_path / "paket.zip"
    zipfil.write_bytes(zip_byte({"paket-1.0/README.md": b"ren", "paket-1.0/kontroll/wheels/x-1-py3-none-any.whl":
                                 zip_byte({"x.pyd": b"C:/" + USERS.encode() + b"/runneradmin/x"})}))
    s = sokning()
    s.sok_kalla(zipfil)
    assert regler(s) == ["sokvag"] and s.traffar[0].tredjepart and s.fel() == []


def test_repot_har_inga_personnummer_eller_sokvagar():
    """Hela repot (git-filerna, och kontroll/wheels/ om den finns): inga personnummer som inte är
    testnummer och inga sökvägar under Users. Namnen prövas av bygg/gor_release.py, med namnen ur
    miljön på den dator som bygger paketet."""
    s = si.Sokning(tillatna=TILLATNA, namn=[])
    s.sok_kalla(REPO)
    assert [(t.kalla, t.regel, t.traff) for t in s.fel()] == []


def test_sokningen_ar_bara_standardbibliotek_och_pdfium():
    """Skriptet går att köra i kontrollens miljö (kontroll/requirements.txt har pypdfium2); det
    använder också bygg/sha256sums.py, som bara använder standardbiblioteket."""
    kod = (BYGG / "sok_igenom.py").read_text(encoding="utf-8")
    importer = {r.split()[1].split(".")[0] for r in kod.splitlines() if r.startswith(("import ", "from "))}
    assert importer <= set(sys.stdlib_module_names) | {"pypdfium2", "__future__", "sha256sums"}, importer
    assert subprocess.run([sys.executable, str(BYGG / "sok_igenom.py"), "--help"], capture_output=True).returncode == 0
