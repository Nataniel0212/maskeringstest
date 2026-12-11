"""Påhittade uppgifter som planteras i testfilerna.

Allt här är påhittat. Kommunen heter Exempelby och finns inte.

* Personnumren är Skatteverkets testpersonnummer. Vart och ett är kontrollerat mot
  Skatteverkets öppna API (resultCount 1); datum och svar står i
  verifierade_testpersonnummer.json. Byts ett nummer: kör verifiera_testpersonnummer.py
  igen (kräver nät) och sedan proven i test/test_varden.py.
* Namnen är vanliga svenska för- och efternamn i påhittade kombinationer. Förnamnet
  stämmer med könssiffran i personnumret (näst sista siffran: jämn = kvinna, udda = man).
  Inget namn är ett ortnamn, och inget ingår i ett annat namn eller i vanliga ord i
  filerna ("Ida" i "sida"), så att kontrollen inte får falska träffar. Proven
  kontrollerar det mot en lista med sådana ord. Inget namn består bara av bokstäverna
  a–f ("Ebba"), som kan stå i ett id som ett program har slumpat (rsid, uuid).
* Telefonnumren är ur PTS-serien 070-174 06 05–070-174 06 99 för fiktiv användning
  (t.ex. i film). Källa: dstny.se/en/blog/phone-numbers-in-movies, som återger PTS
  (andrahandskälla, kontrollerad 2026-12-09). Inget av numren klarar Luhn-kontrollen,
  så de kan inte tas för personnummer när paketet genomsöks.
* E-postadresserna ligger under example.com/.net/.org, som är reserverade för exempel
  (RFC 2606). Fall 16 är ett mejl från en anställd och har en adress hos kommunen.
* Adresserna och postnumren (998 xx) är påhittade, liksom orten.

Nycklarna i TESTPERSONER är fallnumret, med en roll efter bindestreck när ett fall har
fler än en person ("06-ordforande", "06-justerare", "12-b", "16-b").

Handläggarna är kommunens tjänstemän. Deras namn ska stå kvar efter maskeringen och
ligger därför i SKA_STA_KVAR, inte i TESTPERSONER.
"""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Testperson:
    pnr: str        # 12 siffror utan skiljetecken, t.ex. "195511082660"
    fornamn: str
    efternamn: str
    adress: str     # gatuadress, postnummer och ort på en rad
    telefon: str    # som det skrivs i fallen, t.ex. "070-174 06 11"
    epost: str

    @property
    def namn(self) -> str:
        """"Förnamn Efternamn", så som namnet står i facit."""
        return f"{self.fornamn} {self.efternamn}"


TESTPERSONER: dict[str, Testperson] = {
    # 01 Svart ruta ritad i Word, sparad som PDF
    "01": Testperson("195511082660", "Margareta", "Hedlund", "Kvarngatan 8, 998 31 Exempelby",
                     "070-174 06 11", "margareta.hedlund@example.com"),
    # 02 Rektangelkommentar i Acrobat/Edge
    "02": Testperson("195002281839", "Lennart", "Axelsson", "Skolgatan 21, 998 32 Exempelby",
                     "070-174 06 12", "lennart.axelsson@example.net"),
    # 03 Skanning med textigenkänning
    "03": Testperson("196902209292", "Torbjörn", "Sjöberg", "Lönnvägen 5, 998 33 Exempelby",
                     "070-174 06 13", "torbjorn.sjoberg@example.org"),
    # 04 Skanning utan textlager
    "04": Testperson("197909212388", "Annika", "Lindqvist", "Smedjegatan 12, 998 31 Exempelby",
                     "070-174 06 14", "annika.lindqvist@example.com"),
    # 05 Signeringslogg bifogad
    "05": Testperson("198612102395", "Mattias", "Fransson", "Granstigen 3, 998 34 Exempelby",
                     "070-174 06 16", "mattias.fransson@example.net"),
    # 06 E-signerat protokoll (två undertecknare)
    "06-ordforande": Testperson("196304213389", "Kerstin", "Wikström", "Prästgårdsvägen 9, 998 32 Exempelby",
                                "070-174 06 17", "kerstin.wikstrom@example.org"),
    "06-justerare": Testperson("195910192631", "Göran", "Isaksson", "Bruksgatan 17, 998 35 Exempelby",
                               "070-174 06 18", "goran.isaksson@example.com"),
    # 07 Ändrad och sparad igen
    "07": Testperson("199412072382", "Josefin", "Mårtensson", "Ringvägen 44, 998 33 Exempelby",
                     "070-174 06 19", "josefin.martensson@example.net"),
    # 08 Word → PDF med titel = filnamnet, sammanfogad med bokmärken
    "08": Testperson("195109081868", "Birgitta", "Lundgren", "Hantverkargatan 6, 998 34 Exempelby",
                     "070-174 06 20", "birgitta.lundgren@example.org"),
    # 09 Ifyllt formulär och anteckning
    "09": Testperson("196503143254", "Roger", "Claesson", "Sjövägen 2, 998 35 Exempelby",
                     "070-174 06 21", "roger.claesson@example.com"),
    # 10 Beskuren bild
    "10": Testperson("199812222389", "Matilda", "Söderberg", "Tallbacken 15, 998 31 Exempelby",
                     "070-174 06 22", "matilda.soderberg@example.net"),
    # 11 Spårade ändringar och kommentar (Word)
    "11": Testperson("197701172392", "Jörgen", "Blomqvist", "Ängsvägen 30, 998 32 Exempelby",
                     "070-174 06 24", "jorgen.blomqvist@example.org"),
    # 12 Mall med sidhuvud, dold text och fotnot (Word); 12-b är en andra person i ärendet
    "12": Testperson("197501149285", "Susanne", "Hägglund", "Mejerigatan 4, 998 33 Exempelby",
                     "070-174 06 25", "susanne.hagglund@example.com"),
    "12-b": Testperson("195307092691", "Kjell", "Nyström", "Södra vägen 11, 998 34 Exempelby",
                       "070-174 06 26", "kjell.nystrom@example.net"),
    # 13 Skärmdump och foto med GPS-data (Word)
    "13": Testperson("198412132394", "Henrik", "Jakobsson", "Kyrkogatan 19, 998 35 Exempelby",
                     "070-174 06 27", "henrik.jakobsson@example.org"),
    # 14 Svart överstrykning / svart teckenfärg (Word)
    "14": Testperson("200008132391", "Oskar", "Hermansson", "Stationsgatan 7, 998 31 Exempelby",
                     "070-174 06 28", "oskar.hermansson@example.com"),
    # 15 Acrobat-redigering markerad men aldrig tillämpad
    "15": Testperson("199011162964", "Frida", "Dahlberg", "Parkvägen 26, 998 32 Exempelby",
                     "070-174 06 29", "frida.dahlberg@example.net"),
    # 16 E-post utskriven till PDF: avsändaren är anställd i kommunen; 16-b står i den citerade tråden
    "16": Testperson("197109259288", "Malin", "Forsberg", "Fabriksgatan 10, 998 33 Exempelby",
                     "070-174 06 30", "malin.forsberg@exempelby.se"),
    "16-b": Testperson("198012232396", "Niklas", "Strömberg", "Backstigen 1, 998 34 Exempelby",
                       "070-174 06 32", "niklas.stromberg@example.org"),
    # 17 Dokument från ärendesystemets mall (Word)
    "17": Testperson("200409192390", "Hampus", "Nordin", "Torggatan 13, 998 35 Exempelby",
                     "070-174 06 33", "hampus.nordin@example.com"),
    # 18 Roterad och sned skanning
    "18": Testperson("200208302380", "Wilma", "Sundqvist", "Hamngatan 22, 998 31 Exempelby",
                     "070-174 06 34", "wilma.sundqvist@example.net"),
    # 19 Handskriven namnteckning på skannat beslut
    "19": Testperson("196108283166", "Gunilla", "Ekström", "Åkervägen 16, 998 32 Exempelby",
                     "070-174 06 35", "gunilla.ekstrom@example.org"),
}

KOMMUN = "Exempelby kommun"

# Handläggaren (tjänsteman) per fall. Namnet ska stå kvar.
HANDLAGGARE: dict[str, str] = {
    "01": "Thomas Berglund", "02": "Maria Eklund", "03": "Thomas Berglund", "04": "Linda Åberg",
    "05": "Stefan Wallin", "06": "Linda Åberg", "07": "Karin Holmberg", "08": "Karin Holmberg",
    "09": "Maria Eklund", "10": "Karin Holmberg", "11": "Linda Åberg", "12": "Karin Holmberg",
    "13": "Thomas Berglund", "14": "Karin Holmberg", "15": "Maria Eklund", "16": "Stefan Wallin",
    "17": "Maria Eklund", "18": "Thomas Berglund", "19": "Karin Holmberg",
}

# Beslutstext (eller motsvarande) per fall. Ska stå kvar.
BESLUT: dict[str, str] = {
    "01": "Bostadsanpassningsbidrag beviljas för ändring av badrum.",
    "02": "Färdtjänst beviljas för resor inom kommunen till och med den 31 december 2027.",
    "03": "Ansökan om bygglov för tillbyggnad av enbostadshus har kommit in.",
    "04": "Synpunkten har registrerats och lämnats till berörd förvaltning.",
    "05": "Avtalet gäller från och med den 1 februari 2027 och tills vidare.",
    "06": "Kommunstyrelsen godkänner årsredovisningen för 2025.",
    "07": "Ekonomiskt bistånd beviljas för december 2026.",
    "08": "Ledsagarservice enligt LSS beviljas med åtta timmar per månad.",
    "09": "Ansökan om parkeringstillstånd har kommit in och ska utredas.",
    "10": "Tjänsteanteckning om uppgifter ur verksamhetssystemet.",
    "11": "Kommunen tackar för synpunkten och lämnar här sitt svar.",
    "12": "Utredningen avslutas utan vidare åtgärd.",
    "13": "Platsen har besökts och anmälan om nedskräpning har utretts.",
    "14": "Kommunen bestrider bifall till överklagandet.",
    "15": "Handlingen lämnas ut med de uppgifter maskerade som omfattas av sekretess.",
    "16": "Ärendet om arbetsskada har registrerats hos personalavdelningen.",
    "17": "Beslutet är fattat med stöd av kommunstyrelsens delegationsordning.",
    "18": "Ansökan om skolskjuts har kommit in och registrerats.",
    "19": "Avgift för hemtjänst gäller från och med januari 2027.",
}


def diarienummer(nr: str) -> str:
    """Diarienumret för fallet: KS 2026/41 för fall 01 … KS 2026/59 för fall 19.

    Talet är fallnumret plus 40, så att diarienumret inte kan läsas som ett datum.
    """
    return f"KS 2026/{int(nr) + 40}"


# Text som ska stå kvar efter maskeringen, per fall och alltid i den här ordningen:
# [diarienummer, beslutstext, kommunens namn, handläggarens namn].
SKA_STA_KVAR: dict[str, list[str]] = {
    nr: [diarienummer(nr), BESLUT[nr], KOMMUN, HANDLAGGARE[nr]] for nr in sorted(BESLUT)
}

# Fotraden på varje sida och i varje dokument.
FOT = "Testfil – alla uppgifter är påhittade. Personnumren är Skatteverkets testpersonnummer."
