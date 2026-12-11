"""Prov för testpersonerna och texterna i bygg/varden.py.

Proven körs utan nätverk. De läser bygg/verifierade_testpersonnummer.json, som
bygg/verifiera_testpersonnummer.py skriver efter att ha frågat Skatteverkets öppna API.
"""
import json
import re
from pathlib import Path

import varden

BYGG = Path(__file__).resolve().parents[1]
VERIFIERADE = BYGG / "verifierade_testpersonnummer.json"
FALL = [f"{n:02d}" for n in range(1, 20)]

# Ett litet urval svenska ortnamn som inte får användas som för- eller efternamn.
ORTNAMN = {"lund", "falun", "mora", "kiruna", "visby", "borås", "umeå", "luleå", "ystad", "gävle", "kalmar"}

# Ord som står i testfilerna. Ett namn som ingår i något av dem ("Ida" i "sida",
# "Anna" i "annan") skulle ge falska träffar när kontrollen söker efter namnet.
VANLIGA_ORD = [
    "personnummer", "sökande", "handläggare", "beslut", "beslutet", "kommunstyrelsen", "socialnämnden",
    "ordförande", "justerare", "ansökan", "telefon", "adress", "e-post", "datum", "sida", "bilaga",
    "anteckning", "annan", "andra", "januari", "december", "underskrift", "namnförtydligande",
    "protokoll", "paragraf", "sekretess", "maskerat", "kommentar", "ärende", "mottagare", "avsändare",
]


def luhn_ok(siffror: str) -> bool:
    """Luhn-kontroll (modulus 10) som Skatteverket använder för personnummer."""
    summa = 0
    for i, tecken in enumerate(siffror):
        v = int(tecken) * (2 if i % 2 == 0 else 1)
        summa += v - 9 if v > 9 else v
    return summa % 10 == 0


def alla_namndelar() -> list[tuple[str, str]]:
    """(nyckel, namndel) för varje testpersons förnamn och efternamn."""
    delar = []
    for nyckel, p in varden.TESTPERSONER.items():
        delar.append((nyckel, p.fornamn))
        delar.append((nyckel, p.efternamn))
    return delar


def test_luhn_hjalpfunktionen():
    # Skatteverkets positiva kontrollnummer ska klara Luhn, en ändrad siffra inte.
    assert luhn_ok("9001019802")
    assert not luhn_ok("9001019803")


def test_alla_pnr_har_ratt_kontrollsiffra():
    for nyckel, p in varden.TESTPERSONER.items():
        assert re.fullmatch(r"\d{12}", p.pnr), nyckel
        assert luhn_ok(p.pnr[2:]), f"{nyckel}: fel kontrollsiffra"


def test_alla_pnr_ar_verifierade():
    data = json.loads(VERIFIERADE.read_text(encoding="utf-8"))
    assert re.fullmatch(r"\d{4}-\d{2}-\d{2}", data["kontrollerat"])
    assert data["kontroller"]["positiv"] == {"testpersonnummer": "189001019802", "resultCount": 1}
    assert data["kontroller"]["negativ"] == {"testpersonnummer": "197909212389", "resultCount": 0}
    utfall = {rad["testpersonnummer"]: rad["resultCount"] for rad in data["nummer"]}
    for nyckel, p in varden.TESTPERSONER.items():
        assert utfall.get(p.pnr) == 1, f"{nyckel}: {p.pnr} är inte verifierat som testpersonnummer"


def test_inga_dubbletter():
    personer = list(varden.TESTPERSONER.values())
    pnr = [p.pnr for p in personer]
    efternamn = [p.efternamn.lower() for p in personer]
    assert len(set(pnr)) == len(pnr)
    assert len(set(efternamn)) == len(efternamn)


def test_namn_ar_inte_ortnamn():
    for nyckel, del_ in alla_namndelar():
        assert del_.lower() not in ORTNAMN, f"{nyckel}: {del_} är ett ortnamn"
    for namn in varden.HANDLAGGARE.values():
        for del_ in namn.split():
            assert del_.lower() not in ORTNAMN, f"handläggaren {namn}"


def test_varje_fall_har_testperson():
    for nr in FALL:
        assert any(n == nr or n.startswith(nr + "-") for n in varden.TESTPERSONER), nr
    assert {"06-ordforande", "06-justerare"} <= set(varden.TESTPERSONER)
    # Nycklarna är fallnummer, eventuellt med en roll efter bindestreck.
    for nyckel in varden.TESTPERSONER:
        assert re.fullmatch(r"(0[1-9]|1[0-9])(-[a-z]+)?", nyckel), nyckel


def test_varje_fall_har_ska_sta_kvar():
    assert sorted(varden.SKA_STA_KVAR) == FALL
    diarienummer = []
    for nr in FALL:
        texter = varden.SKA_STA_KVAR[nr]
        assert len(texter) == 4, nr
        dnr, beslut, kommun, handlaggare = texter
        assert re.fullmatch(r"KS 2026/\d{2}", dnr), nr
        assert len(beslut) > 20, nr
        assert kommun == "Exempelby kommun"
        assert handlaggare == varden.HANDLAGGARE[nr]
        diarienummer.append(dnr)
    assert len(set(diarienummer)) == len(diarienummer)


def test_texter_som_ska_sta_kvar_saknar_personuppgifter():
    for nr, texter in varden.SKA_STA_KVAR.items():
        for text in texter:
            for nyckel, del_ in alla_namndelar():
                assert del_.lower() not in text.lower(), f"{nr}: {del_} ({nyckel}) i {text!r}"
            for p in varden.TESTPERSONER.values():
                assert p.pnr[2:8] not in re.sub(r"\D", "", text), f"{nr}: personnummer i {text!r}"


def test_namn_krockar_inte():
    """Inget namn får ingå i ett annat namn eller i ord som står i filerna.

    Kontrollen söker namnen som delsträngar ("LINDQVISTS"). Ingår ett förnamn i ett
    annat namn eller i ett vanligt ord blir det falska träffar i fel fall.
    """
    egna = alla_namndelar()
    handlaggardelar = [d for namn in varden.HANDLAGGARE.values() for d in namn.split()]
    for nyckel, del_ in egna:
        andra = [d for n, d in egna if (n, d) != (nyckel, del_)] + handlaggardelar
        for annan in andra:
            assert del_.lower() not in annan.lower(), f"{nyckel}: {del_} ingår i {annan}"
            assert annan.lower() not in del_.lower(), f"{nyckel}: {annan} ingår i {del_}"
        for text in VANLIGA_ORD + [varden.FOT]:
            assert del_.lower() not in text.lower(), f"{nyckel}: {del_} ingår i {text!r}"
    for del_ in handlaggardelar:
        for text in VANLIGA_ORD + [varden.FOT]:
            assert del_.lower() not in text.lower(), f"handläggaren: {del_} ingår i {text!r}"


def test_inget_namn_bestar_bara_av_a_till_f():
    """Inget förnamn eller efternamn (testpersoner och handläggare) består bara av bokstäverna a–f,
    som "Ebba". Kontrollen söker namn som delsträngar, och ett sådant namn kan stå i ett id som ett
    program har slumpat (rsid i Word, uuid i XMP) och ge ett falskt "delvis kvar"."""
    handlaggare = [("handläggare", d) for namn in varden.HANDLAGGARE.values() for d in namn.split()]
    for nyckel, del_ in alla_namndelar() + handlaggare:
        assert not re.fullmatch(r"[a-f]+", del_, re.IGNORECASE), f"{nyckel}: {del_} består bara av a–f"


def test_telefon_och_epost():
    telefon = [p.telefon for p in varden.TESTPERSONER.values()]
    epost = [p.epost for p in varden.TESTPERSONER.values()]
    adresser = [p.adress for p in varden.TESTPERSONER.values()]
    assert len(set(telefon)) == len(telefon)
    assert len(set(epost)) == len(epost)
    assert len(set(adresser)) == len(adresser)
    for nummer in telefon:
        siffror = re.sub(r"\D", "", nummer)
        assert len(siffror) == 10, nummer
        # Siffrorna får inte kunna tas för ett personnummer vid genomsökningen av paketet.
        assert not luhn_ok(siffror), f"{nummer} klarar Luhn"
    for adr in epost:
        assert re.fullmatch(r"[a-z]+\.[a-z]+@[a-z]+\.[a-z]+", adr), adr
    for adr in adresser:
        assert adr.endswith(" Exempelby"), adr


KVINNONAMN = {"Margareta", "Annika", "Kerstin", "Josefin", "Birgitta", "Matilda", "Susanne", "Frida",
              "Malin", "Wilma", "Gunilla"}
MANSNAMN = {"Lennart", "Torbjörn", "Mattias", "Göran", "Roger", "Jörgen", "Kjell", "Henrik", "Oskar",
            "Niklas", "Hampus"}


def test_fornamn_stammer_med_konssiffran():
    """Näst sista siffran är jämn för kvinnor och udda för män. Nya förnamn läggs till ovan."""
    for nyckel, p in varden.TESTPERSONER.items():
        assert p.fornamn in KVINNONAMN | MANSNAMN, f"{nyckel}: lägg till {p.fornamn} i provet"
        ar_kvinna = int(p.pnr[10]) % 2 == 0
        assert ar_kvinna == (p.fornamn in KVINNONAMN), f"{nyckel}: {p.fornamn} och {p.pnr}"


def test_namn_egenskapen():
    p = varden.TESTPERSONER["01"]
    assert p.namn == f"{p.fornamn} {p.efternamn}"


def test_fotrad():
    assert varden.FOT == "Testfil – alla uppgifter är påhittade. Personnumren är Skatteverkets testpersonnummer."
