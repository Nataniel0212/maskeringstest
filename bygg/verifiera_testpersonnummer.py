"""Hämtar och verifierar Skatteverkets testpersonnummer för testfilerna.

Körs när testpersonerna väljs eller ändras (kräver nät):

    python bygg/verifiera_testpersonnummer.py

Skriptet
1. kontrollerar att API:t svarar som väntat: 189001019802 finns (resultCount 1) och
   197909212389 finns inte (resultCount 0),
2. hämtar listor med kandidater ur Skatteverkets datamängd (parametrarna _limit och _offset),
3. väljer en kandidat per lista: född 1940–2005, varannan kvinna och varannan man,
4. lägger till fem nummer från en tidigare demo och alla nummer som används i varden.py,
5. frågar API:t om varje valt nummer (?testpersonnummer=<nummer>) och
6. skriver bygg/verifierade_testpersonnummer.json med dagens datum.

Till Skatteverket skickas bara testpersonnummer och listparametrar, inget annat.
Proven (bygg/test/test_varden.py) läser JSON-filen och behöver inget nät.
"""
from __future__ import annotations

import datetime as dt
import json
import sys
import time
import urllib.parse
import urllib.request
from pathlib import Path

DATAMANGD = "https://skatteverket.entryscape.net/rowstore/dataset/b4de7df7-63c0-4e7e-bb59-1f156a591763"
UTFIL = Path(__file__).resolve().parent / "verifierade_testpersonnummer.json"

POSITIV_KONTROLL = "189001019802"  # finns i datamängden
NEGATIV_KONTROLL = "197909212389"  # samma som ett testnummer men med fel sista siffra; finns inte

# Datamängden är inte sorterad efter födelseår. De här platserna i listan ger
# födelseår från 1950 till 2004 (kartlagt 2026-12-09; numren födda 1945–46 runt
# plats 33000 står på två rader och har resultCount 2). Ändras ordningen hos
# Skatteverket väljs andra kandidater, men varje nummer i varden.py verifieras ändå.
KANDIDATSIDOR = [38650, 38500, 38750, 39000, 39250, 40000, 42000, 25500, 27000, 28500,
                 30000, 31500, 18000, 19500, 21000, 22500, 24000, 10500, 12000, 13500,
                 38550, 38800, 38900, 39050, 39150, 38600, 38700, 38850, 38950, 39100, 39200]
SIDSTORLEK = 50
FODD_FRAN, FODD_TILL = 1940, 2005

# Testpersonnummer från en tidigare demo. Verifieras igen här.
DEMO = ["197909212388", "198612102395", "198612092380", "199011162964", "197909222387"]


def hamta(parametrar: dict[str, str | int]) -> dict:
    """Ett anrop till datamängden. Bara de givna parametrarna skickas."""
    url = DATAMANGD + "?" + urllib.parse.urlencode(parametrar)
    for forsok in range(3):
        try:
            with urllib.request.urlopen(url, timeout=30) as svar:
                return json.loads(svar.read().decode("utf-8"))
        except OSError:
            if forsok == 2:
                raise
            time.sleep(2)
    raise RuntimeError("kan inte nås")  # nås aldrig


def antal_traffar(nummer: str) -> int:
    """resultCount för ett enskilt nummer (1 = finns, 0 = finns inte)."""
    time.sleep(0.2)  # var snäll mot tjänsten
    return int(hamta({"testpersonnummer": nummer})["resultCount"])


def luhn_ok(siffror: str) -> bool:
    """Luhn-kontroll på de tio sista siffrorna (ÅÅMMDDNNNK)."""
    summa = 0
    for i, tecken in enumerate(siffror):
        v = int(tecken) * (2 if i % 2 == 0 else 1)
        summa += v - 9 if v > 9 else v
    return summa % 10 == 0


def ar_kvinna(nummer: str) -> bool:
    """Näst sista siffran är jämn för kvinnor och udda för män."""
    return int(nummer[10]) % 2 == 0


def valj_kandidater() -> dict[str, int]:
    """En kandidat per sida i listan, varannan kvinna och varannan man.

    Varje kandidat verifieras direkt. Bara resultCount 1 godtas: datamängden har
    enstaka nummer på två rader (resultCount 2), och de hoppas över. Returnerar
    alla prövade nummer med sitt resultCount, i den ordning de prövades.
    """
    provade: dict[str, int] = {}
    for i, offset in enumerate(KANDIDATSIDOR):
        time.sleep(0.2)
        rader = hamta({"_limit": SIDSTORLEK, "_offset": offset})["results"]
        vill_ha_kvinna = i % 2 == 0
        for rad in rader:
            nummer = rad["testpersonnummer"]
            if (len(nummer) == 12 and nummer.isdigit()
                    and FODD_FRAN <= int(nummer[:4]) <= FODD_TILL
                    and luhn_ok(nummer[2:])
                    and ar_kvinna(nummer) == vill_ha_kvinna
                    and nummer not in provade and nummer not in DEMO):
                provade[nummer] = antal_traffar(nummer)
                if provade[nummer] == 1:
                    break
        else:
            print(f"Ingen kandidat på plats {offset}", file=sys.stderr)
    return provade


def nummer_i_varden() -> list[str] | None:
    """Alla personnummer som används i varden.py, eller None om varden.py inte går att läsa."""
    try:
        import varden  # skriptets egen mapp (bygg/) ligger först i sys.path
    except ImportError as fel:
        print(f"Kan inte läsa varden.py ({type(fel).__name__}). Inget kontrollerat.", file=sys.stderr)
        return None
    return [p.pnr for p in varden.TESTPERSONER.values()]


def main() -> int:
    # Numren i varden.py måste kunna läsas innan något frågas, annars blir kontrollen ofullständig.
    i_varden = nummer_i_varden()
    if i_varden is None:
        return 1
    idag = dt.date.today().isoformat()
    positiv = antal_traffar(POSITIV_KONTROLL)
    negativ = antal_traffar(NEGATIV_KONTROLL)
    if positiv != 1 or negativ != 0:
        print(f"API:t svarar inte som väntat (positiv {positiv}, negativ {negativ}). Inget skrivet.",
              file=sys.stderr)
        return 1

    rader = []
    for nummer, antal in valj_kandidater().items():
        rader.append({"testpersonnummer": nummer, "resultCount": antal,
                      "ursprung": "kandidat" if antal == 1 else "kandidat, avvisad"})
    sedda = {r["testpersonnummer"] for r in rader}
    # Demonumren och numren i varden.py måste alla finnas (resultCount 1).
    maste_finnas = []
    for ursprung, lista in (("demo", DEMO), ("varden", i_varden)):
        for nummer in lista:
            maste_finnas.append(nummer)
            if nummer not in sedda:
                sedda.add(nummer)
                rader.append({"testpersonnummer": nummer, "resultCount": antal_traffar(nummer),
                              "ursprung": ursprung})

    data = {
        "kalla": DATAMANGD,
        "kontrollerat": idag,
        "beskrivning": ("Skatteverkets testpersonnummer. Varje nummer är kontrollerat mot datamängden "
                        "med ?testpersonnummer=<nummer>; resultCount 1 betyder att numret finns."),
        "kontroller": {
            "positiv": {"testpersonnummer": POSITIV_KONTROLL, "resultCount": positiv},
            "negativ": {"testpersonnummer": NEGATIV_KONTROLL, "resultCount": negativ},
        },
        "nummer": rader,
    }
    UTFIL.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")

    antal = {r["testpersonnummer"]: r["resultCount"] for r in rader}
    godkanda = sum(1 for n in antal.values() if n == 1)
    print(f"{len(rader)} nummer kontrollerade {idag}, {godkanda} med resultCount 1. Skrivet: {UTFIL.name}")
    fel = [n for n in maste_finnas if antal[n] != 1]
    if fel:
        print("Inte resultCount 1 hos Skatteverket: " + ", ".join(fel), file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
