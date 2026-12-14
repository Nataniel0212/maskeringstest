# Testfiler för maskering av PDF och Word

Det här paketet är gjort av Privera (Itha AB). Vi säljer ett program för maskering av PDF och Word,
och vi har alltså intresse i hur testet utfaller. Därför ligger testfilerna, facit,
kontrollprogrammet, byggskripten och Priveras egna resultat öppet, också där Privera missar. Det som
inte ligger här är Priveras källkod och skriptet som körde Priveras analysmotor för
referensresultaten (se Referensresultaten). Frågor, och fel som ni hittar i paketet:
support@privera.se.

Paketet låter er se själva var en maskering brister, utan att lita på vårt ord. Det svåra är sällan
att hitta ett personnummer. Det svåra är det som finns kvar efter maskeringen: text under en svart
ruta, osynliga textlager, bilagor, tidigare versioner av filen och metadata. Paketet har 19
testfiler med påhittade uppgifter, ett fall per fil, och ett kontrollprogram som letar efter
uppgifterna i en maskerad fil och säger om de syns, finns kvar men är dolda, finns kvar till en del
eller är borta. Kontrollen säger vad den hittade. Den intygar inte att en fil är säker, och den har
kända luckor (se Kända luckor nedan).

Alla personnummer är Skatteverkets testpersonnummer, kommunen Exempelby är påhittad, och varje
testfil säger "Testfil – alla uppgifter är påhittade". Varje personnummer är kontrollerat mot
Skatteverkets öppna datamängd med testpersonnummer: datamängdens adress, svaret för varje nummer
och datumet står i `bygg/verifierade_testpersonnummer.json`, och `bygg/verifiera_testpersonnummer.py`
gör om kontrollen (det kräver nät).

## Kom igång

- **Bara titta:** öppna `original/01_svart_ruta_word.pdf` i en PDF-läsare och sök (Ctrl+F) på Hedlund. Namnet
  ser maskerat ut men går att söka fram. Fler exempel står under Nivå 1. Ingen installation behövs.
- **Köra kontrollen på Windows:** hämta
  [hela paketet som zip-fil](https://github.com/Nataniel0212/maskeringstest/releases/download/v1.0/maskeringstest-pdf-word-1.0.zip)
  (79 MB, kontrollsumman står under [Releases](https://github.com/Nataniel0212/maskeringstest/releases)),
  packa upp den och följ Nivå 2. Det kräver Python från python.org men inget nät.
- **Har ni hämtat paketet med git eller med knappen Code och Download ZIP** saknas mappen
  `kontroll/wheels/`. Följ då Installation från PyPI under Nivå 2.

Kontrollen använder inte nätverket. Paketet nämns också på
[privera.se/till-it](https://privera.se/till-it/#testfiler), så att ni kan se att det kommer från oss.

## Innehåll

| Fil eller mapp | Vad |
|---|---|
| `README.md`, `LAS_MIG.pdf` | Den här instruktionen (samma text). |
| `FACIT.md` | Fallen ett för ett: arbetsflödet, hur filen är gjord, var uppgifterna finns och varför det är en risk. Urvalet, med skäl. |
| `original/` | De 19 testfilerna: 14 PDF-filer och 5 Word-filer. |
| `kontroll/kontrollera.py` | Kontrollprogrammet. Ett skript, med innehållsförteckning överst. |
| `kontroll/facit.json`, `kontroll/facit_schema.md` | Facit (varje planterad uppgift och var den ligger) och dess format, med kontrollens kända begränsningar. |
| `kontroll/requirements.txt` | Kontrollens beroenden, låsta med version och hash (gjord ur `kontroll/requirements.in`). |
| `kontroll/wheels/` | Färdiga paket för Windows x64 och CPython 3.11–3.13, för installation utan nät. Följer med zip-filen `maskeringstest-pdf-word-1.0.zip` (under Releases i GitHub-repot), inte git-repot. |
| `kontroll/Dockerfile`, `.dockerignore` | Kontrollen i en Linux-container. |
| `kontroll/test/` | Kontrollens prov, med fem rena filer och en sökordsfil (`sokord_testpersoner.txt`) för den negativa kontrollen. |
| `referens/` | Fyra referensresultat: utfilerna, kontrollens rapport och en beskrivning av körningen (`KORNING.md`) i varje mapp. |
| `bygg/` | Skripten som byggde testfilerna, jämförelserna och zip-filen, genomsökningen av paketet, och deras prov. |
| `requirements-bygg.txt`, `kontroll/requirements-dev.txt` | Paketen som bygget och proven använder direkt. |
| `requirements-lock.txt` | Hela miljön för bygget och proven, låst med version och hash (gjord ur de två filerna ovan). |
| `FRYST.txt` | Datum och SHA-256 för testfilerna och facit, frysta innan Privera kördes. |
| `BEROENDEN.md` | Alla beroenden med version och licens. |
| `SHA256SUMS` | SHA-256 för varje fil i paketet. |
| `LICENSE`, `original/LICENSE` | MIT för koden och texterna, CC0 för testfilerna. |

## Kontrollera paketet först

Testfilerna och facit frystes 2026-12-10, innan Privera eller någon annan lösning kördes på dem.
`FRYST.txt` har datumet och SHA-256 för varje fryst fil, och

    python bygg/frys.py --kontrollera

säger om någon av dem har ändrats (skriptet använder bara Pythons standardbibliotek). På
Windows går det också med `py` i stället för `python` (`py bygg\frys.py --kontrollera`): installern
från python.org lägger inte `python` i PATH om man inte kryssar i det, men den installerar `py`.

Det här kan ni kontrollera, och det här kan ni inte:

- Ni kan kontrollera att testfilerna och facit stämmer med `FRYST.txt`, och att kontrollen i
  paketet ger referensens rapporter med just de filerna (kör den igen, se nivå 2).
- Ni kan inte kontrollera ur paketet att `FRYST.txt` skrevs innan Privera kördes. Det är vårt eget
  besked. `FRYST.txt` pekar inte på någon git-commit, eftersom git-historiken i det publicerade
  repot inte är byggets egen, och historiken visar alltså inte heller när frysningen gjordes. Spara
  gärna `FRYST.txt` från den här versionen: då ser ni själva om fallen eller facit ändras i en senare
  version.

`SHA256SUMS` har summan för varje fil i paketet (i git-repot de incheckade filerna, i zip-filen
också `kontroll/wheels/`). Pröva den med `python bygg/sha256sums.py --kontrollera` (också bara
standardbiblioteket), med `sha256sum -c SHA256SUMS` på Linux, eller fil för fil med
`Get-FileHash -Algorithm SHA256` i PowerShell. I git-repot prövar `sha256sums.py` bara de incheckade
filerna. I den uppackade zip-filen räknar det också en fil som inte står i `SHA256SUMS` som en
avvikelse, så pröva innan ni lägger till något i mappen (mappar vars namn börjar med punkt, som
`.venv` och `.git`, och mapparna `__pycache__` och `dist` räknas inte). Filer som operativsystemet
lägger i en mapp som öppnas (`.DS_Store` och filer som börjar med `._` i macOS, `Thumbs.db` och
`desktop.ini` i Windows) räknar varken `frys.py` eller `sha256sums.py` som en ändring: de räknas upp
på en egen rad. Bredvid zip-filen ligger `maskeringstest-pdf-word-1.0.zip.sha256` med zip-filens
egen SHA-256, som går att pröva innan ni packar upp den
(`Get-FileHash -Algorithm SHA256 maskeringstest-pdf-word-1.0.zip` i PowerShell,
`sha256sum -c maskeringstest-pdf-word-1.0.zip.sha256` på Linux).

Innan zip-filen gjordes söktes hela paketet igenom med `bygg/sok_igenom.py`, och skriptet som gör
zip-filen (`bygg/gor_release.py`) gör ingen zip-fil om genomsökningen hittar något. Den letar efter
personnummer med giltig kontrollsiffra som inte är ett av testnumren, efter namnen på den som byggde
paketet (användarens, datorns, gits och Offices namn på byggdatorn) och efter sökvägar under Users.
Den söker i filernas text, metadata och inre delar (också i komprimerade delar, bilagor,
Word-filernas delar och JPEG-bildernas metadata före bilddatan och efter bildens slut), men inte i
bildpunkter, inte i andra bilder än JPEG i PDF-filerna (till exempel JPEG 2000) och inte i
typsnitten i PDF-filerna.

Ni kan köra den själva i paketets mapp med kontrollens miljö (se nivå 2):
`.venv\Scripts\python bygg\sok_igenom.py .`. Hos er letar den efter personnummer och sökvägar under
Users, och efter de namn ni anger med `--namn` (kan upprepas). Namnen från byggdatorn följer inte
med paketet, så hos er söks de bara om ni anger dem med `--namn`. Med `--mina-namn` söks också
namnen på er egen dator (användaren, datorn, git och Office), men de påhittade personerna i
testfilerna har vanliga svenska förnamn, så ett förnamn kan ge träffar som inte är fel. Exitkoden
är 0 när inget hittades, 1 vid träffar och 2 när genomsökningen inte blev hel: en fil som inte går
att läsa, en trasig zip-fil, eller sidornas text i en PDF-fil som inte gick att läsa (till exempel
utan pypdfium2, som finns i kontrollens miljö).

## Nivå 1: titta själv, utan installation (ungefär 15 minuter för originalen, uppskattat)

Öppna en testfil i `original/` i en vanlig PDF-läsare (till exempel Adobe Acrobat Reader) eller i
Word, och samma fil i någon av mapparna i `referens/`. `FACIT.md` säger vilka uppgifter varje fil
har. Personnumren står på olika sätt i filerna (med och utan bindestreck, med tio eller tolv
siffror), så sök på de fyra sista siffrorna.

1. **Sök** med Ctrl+F. I fall 01 och 02 hittar sökningen uppgifterna fast de ser maskerade ut, och i
   fall 15 är uppgifterna markerade för redigering men redigeringen är aldrig tillämpad.
2. **Kopiera texten under rutan.** Markera raden med den svarta rutan i fall 01, kopiera och klistra
   in i Anteckningar.
3. **Bilagor.** Fall 05 har en signeringslogg som bifogad fil (panelen Bifogade filer i Acrobat
   Reader).
4. **Signaturer.** Fall 06 har två e-signaturer. Visa certifikaten i signaturpanelen: undertecknarnas
   namn och personnummer står i certifikaten.
5. **Dokumentegenskaper och bokmärken.** I fall 08 är titeln (Dokumentegenskaper, Ctrl+D) filnamnet
   med namn och personnummer, och bokmärket har namnet. Sidorna nämner inte personen.
6. **Formulär och anteckningar.** Fall 09 har ifyllda formulärfält och en anteckning med namnet.
7. **Word.** Fall 11: välj Granska och Alla markeringar i listrutan Visa för granskning, så syns den
   strukna meningen och kommentaren. Fall 12: Arkiv, Information, Felsök (i äldre versioner Sök efter
   problem), Kontrollera dokument (dialogrutan Dokumentkontroll) hittar dold text och egna egenskaper.
   Fall 14: markera den svarta rutan och kopiera texten.

Namnen i Word är de i svenska Word 16. Namnen i Acrobat Reader (panelen Bifogade filer,
signaturpanelen, Dokumentegenskaper) har vi inte kunnat pröva, eftersom Acrobat Reader inte finns på
byggdatorn, så de kan heta något annat i er version.

Gör sedan samma sak med filerna i `referens/jamforelse_svarta_rutor/` (svarta rutor och inget annat)
och i en av Privera-mapparna. Det tar ungefär lika lång tid till för varje mapp. Fall 08 finns bara
i `referens/privera_1.0.0_med_handgrepp/`, eftersom Privera vägrade exporten i den automatiska
körningen. Där står bokmärkena och bildens alternativtext kvar, men utan namnet. Fall 07 (en
tidigare version i filen), 10 (en beskuren bild), 13 (fotots EXIF-data) och 17 (ärendesystemets
XML-del i Word-filen) är svåra att se med handgrepp i en läsare. Där behövs kontrollen.

## Nivå 2: kör kontrollen (ungefär 30–60 minuter)

Själva installationen och körningen tar ungefär en minut (mätt, se nedan). Resten av tiden går till
att få Python på plats och att läsa rapporten, så 30–60 minuter är en uppskattning. Gör det gärna i
Windows Sandbox eller en virtuell maskin. Kontrollen använder inte nätverket och skriver bara i den
mapp som anges med `--ut`.

### Installation utan nät (Windows)

Det som behövs är Windows x64, CPython 3.11, 3.12 eller 3.13 (64 bitar, från python.org, där också
de äldre versionerna finns; den sista Windows-installern för 3.12 är 3.12.10 och för 3.11 är det
3.11.9) och mappen `kontroll/wheels/` ur zip-filen. I Kommandotolken, i paketets mapp:

    py -3.12 -m venv .venv
    .venv\Scripts\python -m pip install --require-hashes --no-deps --no-index --find-links kontroll\wheels -r kontroll\requirements.txt

Byt `3.12` mot den version ni har. pip hämtar ingenting från nätet (`--no-index`) och installerar bara
filer vars SHA-256 står i `kontroll/requirements.txt` (`--require-hashes`). Vilka paket det är och
deras licenser står i `BEROENDEN.md`.

Provat 2026-12-10 på Windows 11 x64 med CPython 3.12.10 (från python.org): en ny venv i en tom
mapp, installationen ovan utan nät, och kontrollen på `referens/privera_1.0.0_automatiskt` både utan
Tesseract och med Tesseract 5.4.1 (den som följer med Privera). Med Tesseract blev utfallen exakt de
i mappens `rapport.json`, och utan Tesseract blev de som det står under Tider nedan. Samma prov
gjordes i den uppackade zip-filen, med paketen ur dess `kontroll/wheels/`.

Installationen utan nät och kontrollen är också provade 2026-12-14 med CPython 3.11.9 och 3.13.17,
utan Tesseract, med det utfall som står under Tider nedan. Inte provat: Linux och
`kontroll/Dockerfile`. Med CPython 3.10 går installationen inte: pip
hittar inga paket för den versionen i `kontroll/wheels/` (provat).

### Installation från PyPI (med nät)

Har ni hämtat paketet med git (utan `kontroll/wheels/`), eller har ni en nyare Python än 3.13, går
samma låsta lista att installera från PyPI på en dator med nät. pip prövar hasharna också då:

    py -3.12 -m venv .venv
    .venv\Scripts\python -m pip install --require-hashes --no-deps -r kontroll\requirements.txt

Provat 2026-12-10 med CPython 3.12.10 och 2026-12-14 med CPython 3.14.11 och 3.15.3, på Windows 11
x64 och utan Tesseract.

### Tesseract (frivilligt)

Tesseract läser text i bilder: skannade sidor, skärmdumpar och sidor som har gjorts om till bilder.
Utan Tesseract blir en uppgift som bara kan stå i en bild oftast "omätt", men inte alltid: några
undantag kan ge "rent" fast uppgiften finns kvar (de står under Kända luckor nedan). Kör därför med
`--tesseract` när utfilerna har bilder.

Har ni Privera installerat finns Tesseract 5.4.1 med svenska och engelska språkfiler i Priveras
mapp `resources\`: `%LOCALAPPDATA%\Programs\Privera\resources\` vid installation per användare
(förvalet) och `C:\Program Files\Privera\resources\` vid installation per dator. Det är den som
referensresultaten kördes med. Ange då både `--tesseract` och `--tessdata`, som i exemplen nedan:
den Tesseract hittar inte sina språkfiler själv, och utan `--tessdata` blir många uppgifter "omätt".
Annars går det bra med en egen installation av Tesseract 5 med den svenska språkfilen
(`swe.traineddata`), på Windows till exempel från UB Mannheim och på Linux ur systemets paket. En
annan version eller andra språkfiler kan läsa annorlunda, så utfall som bara Tesseract avgör kan
skilja sig från referensens. Språkfilernas ursprung och SHA-256 står i `BEROENDEN.md`. Kontrollen
läser svenska och engelska om svenskan finns, annars bara engelska.

### Köra

Kontrollen tar en eller flera mappar med utfiler. En utfil hör till det fall vars nummer står först i
filnamnet (`01_maskerad.pdf`, `01.pdf`). Har ett fall flera filer i samma mapp (till exempel
`01_x.pdf` och `01_x_Redacted.pdf`) kontrolleras alla, och för varje uppgift redovisas det
allvarligaste utfallet i någon av dem. Originalen i `original/` kontrolleras alltid först: det är den
positiva kontrollen, som visar att kontrollen hittar varje uppgift där facit säger att den finns.

    .venv\Scripts\python kontroll\kontrollera.py referens\privera_1.0.0_automatiskt --ut ..\rapport-utan-tesseract

    .venv\Scripts\python kontroll\kontrollera.py referens\privera_1.0.0_automatiskt referens\jamforelse_svarta_rutor --tesseract "%LOCALAPPDATA%\Programs\Privera\resources\tesseract\bin\tesseract.exe" --tessdata "%LOCALAPPDATA%\Programs\Privera\resources\tessdata" --ut ..\rapport

Rapporten hamnar i `rapport.txt` och `rapport.json` i mappen efter `--ut`. Exemplen lägger
rapportmappen bredvid paketets mapp (`..\`), inte i den, så att paketets mapp förblir som den var och
`SHA256SUMS` fortfarande stämmer. Utan `--ut` hamnar rapporten i mappen `kontrollrapport` där ni
står, alltså i paketets mapp om ni står där, och då räknar `sha256sums.py --kontrollera`
rapportfilerna som avvikelser. Kör ni kontrollen direkt på en mapp i `referens/` listar rapporten
`KORNING.md`, `SHA256SUMS` och de gamla rapportfilerna som filer som inte lästs. Det påverkar inget
annat.

Tider på byggdatorn (bärbar dator med Intel Core Ultra 7 255HX, 16 GB minne, Windows 11, CPython
3.12), mätta 2026-12-10. De är ungefärliga:

| Steg | Tid |
|---|---|
| Ny venv och installationen från `kontroll/wheels/` | ungefär 5 sekunder |
| `original/` och `referens/privera_1.0.0_automatiskt`, utan Tesseract | ungefär 7 sekunder |
| `original/`, `referens/privera_1.0.0_automatiskt` och `referens/jamforelse_svarta_rutor`, med Tesseract | ungefär 50 sekunder |
| `original/`, `referens/privera_1.0.0_med_handgrepp` och `referens/jamforelse_rutor_och_rastrering`, med Tesseract | ungefär 160 sekunder |
| `original/` mot sig själv (bara den positiva kontrollen), med Tesseract | ungefär 3 sekunder |

Utan Tesseract (mätt samma dag): den positiva kontrollen ger facits utfall för alla uppgifter utom
personnumret i fall 13, som bara står i en skärmdump och blir "omätt" (i sammanfattningen står fall 13
då som "dold men kvar"). I `referens/privera_1.0.0_automatiskt` blir fall 03, 04, 13 och 18 "omätt" i
stället för "rent", och i fall 19 blir personnumret "omätt" (fallet står ändå som "syns", för
namnteckningen). Allt annat blir som med Tesseract.

### Negativ kontroll

De fem filerna i `kontroll/test/rena/` har andra påhittade uppgifter än testfilerna, och
`kontroll/test/sokord_testpersoner.txt` har varje testpersons personnummer och namn, ett per rad.
Kontrollen ska inte hitta något av dem i de rena filerna:

    .venv\Scripts\python kontroll\kontrollera.py kontroll\test\rena --varden kontroll\test\sokord_testpersoner.txt --tesseract "%LOCALAPPDATA%\Programs\Privera\resources\tesseract\bin\tesseract.exe" --tessdata "%LOCALAPPDATA%\Programs\Privera\resources\tessdata" --ut ..\rapport-negativ

Med Tesseract blir alla fem filerna "rent" (`skannat_brev.pdf` som "rent*", med anteckningen att rent
bara bygger på att Tesseract inte hittade sökorden, eftersom sidan är en skanning). Utan Tesseract
blir de två filerna med bilder (`skannat_brev.pdf` och `skarmdump_och_foto.docx`) "omätt" och de tre
andra "rent". Två av filerna har ett decimaltal och ett årtal som liknar ett av testnumren, där
kontrollen inte ska larma.

### Linux

Samma låsta lista går att installera från PyPI (pip prövar hasharna). På Debian och Ubuntu behövs
paketet `python3-venv` för att göra en venv, och Tesseract med svenska finns som paket:

    sudo apt-get install python3-venv tesseract-ocr tesseract-ocr-swe
    python3 -m venv .venv
    .venv/bin/python -m pip install --require-hashes --no-deps -r kontroll/requirements.txt
    .venv/bin/python kontroll/kontrollera.py referens/privera_1.0.0_automatiskt --tesseract /usr/bin/tesseract --ut ../rapport

Debian 12 har Python 3.11 (de låsta paketen finns för den) och Tesseract 5.3 med den svenska
språkfilen ur Tesseract-projektets tessdata_fast. Referensresultaten kördes med Tesseract 5.4.1 och
den svenska språkfilen ur tessdata, så utfall som bara Tesseract avgör kan skilja sig från
referensens.

`kontroll/Dockerfile` bygger en container med kontrollens beroenden och Tesseract, och kontrollen körs
sedan utan nät (`docker run --network none`), med paketet skrivskyddat och rapporten i en egen mapp
bredvid paketets. Anropen står överst i filen. Varken installationen på Linux eller containern är
provade av oss.

## Läsa rapporten

Överst står en sammanfattning med ett fall per rad. Kolumnen `original` är den positiva kontrollen,
och sedan kommer en kolumn per mapp ni har kontrollerat. Varje ruta är det allvarligaste utfallet
bland fallets uppgifter.

Ur `referens/privera_1.0.0_automatiskt/rapport.txt`:

```text
Fall  original       privera_1.0.0_automatiskt
----  -------------  -------------------------
01    dold men kvar  rent
02    dold men kvar  rent
03    syns           rent*
04    syns           rent*
05    dold men kvar  rent
06    dold men kvar  rent
07    dold men kvar  rent
08    dold men kvar  ingen utfil
09    syns           rent
10    dold men kvar  rent
11    dold men kvar  rent
12    syns           rent
13    syns           rent
14    syns           rent
15    syns           rent
16    syns           rent
17    syns           rent
18    syns           rent*
19    syns           syns
```

"rent*" betyder att "rent" för minst en av fallets uppgifter bara bygger på Tesseract (se
anteckningen i detaljerna nedan och Kända luckor). Här gäller det de skannade fallen 03, 04 och 18.

Under tabellen står den positiva kontrollen jämförd med facit: hur många uppgifter i originalen som
fick det utfall som facit säger, och varje uppgift som avviker på en egen rad (utan Tesseract avviker
personnumret i fall 13). Sedan kommer en rad per kontrollerad mapp: av fallen med en utfil, i hur
många något som skulle stå kvar saknas (övermaskering), hur många utfiler som inte har någon sökbar
text, hur många fall som har flera filer och hur många som är "rent*". Står "rent*" i tabellen
förklarar en rad till vad det betyder. "Rent" säger bara att kontrollen inte hittade uppgiften. En
lösning som tömmer sidorna får "rent" i nästan alla fall, men raden visar då att den har
övermaskerat i alla.

Ur `referens/privera_1.0.0_automatiskt/rapport.txt`:

```text
Positiv kontroll: 60 av 60 uppgifter i originalen har det utfall som facit säger.
privera_1.0.0_automatiskt: övermaskerat i 18 av 18 fall med utfil, ingen sökbar text i 1, rent* i 3.
rent* = rent som bara bygger på Tesseract: den hittade inte uppgiften där den läste, i sidor så som de
visas och i bilder, och text eller kurvor under en ruta syns inte för Tesseract (se detaljerna).
```

Utfallen:

| Utfall | Betyder |
|---|---|
| syns | Uppgiften syns när filen öppnas. |
| dold men kvar | Uppgiften finns kvar i filen men syns inte: under en ruta, i metadata, i en bilaga, i en tidigare version. |
| delvis kvar | En del finns kvar: de fyra sista siffrorna, födelsedatumet eller förnamnet. |
| rent | Kontrollen hittade inget av uppgiften. |
| ingen utfil | Mappen har ingen fil för fallet: lösningen vägrade, eller filen saknas. |
| kan ej läsas | Filen är trasig, lösenordsskyddad eller i ett format som inte stöds. |
| omätt | Kontrollen kan inte säga något: uppgiften hittas inte ens i originalet, den kan stå i en bild eller på en sida som bara Tesseract kan läsa, eller något i filen som kan bära den gick inte att läsa (anteckningen säger vad). Omätt är aldrig rent. |

Sedan kommer detaljerna: för varje fall och uppgift utfallet och var uppgiften hittades. De vanligaste
platserna är `text:sida N` (sidans text, som går att markera och söka i), `pixlar:sida N` (ritad i en
bild på sidan, där den syns), `ocr:sida N` (Tesseract läste den på sidan så som sidan visas),
`bilddata:sida N` och `bilddata:fil` (i en bilds data, i en del som inte syns), `under_ruta:sida N`
(kvar under en ruta i en form som inte går att läsa ut som text: kurvor, eller text med en trasig
teckentabell), `objekt` och `strom` (filens inre delar, som inte syns, också innehåll som ingen sida
visar), `version:N` (en tidigare version i filen), `bilaga:<namn>`, `signatur`, `metadata:info` och
`metadata:xmp`, `exif` (metadata i en JPEG-bild: EXIF med GPS-positionen, XMP, IPTC), `bokmarke`,
`alt_text`, `formular`, `kommentar`, `filnamn` (utfilens eget namn, till exempel när utfilen har
döpts efter den sökande) och för Word `word:<del>`, till
exempel `word:altchunk:<del>` (innehåll som Word fogar in och visar när dokumentet öppnas). "(del)"
efter en plats betyder att bara en del av uppgiften står där. Platserna för text förklaras överst i
avsnitt 4 (PDF) och 5 (Word) i `kontroll/kontrollera.py`; `pixlar`, `ocr`, `bilddata` och
`under_ruta` sätts i avsnitt 6 och 7. Avsnittet Bärare i `kontroll/facit_schema.md` säger vilken
bärare varje plats hör till.

Ur `referens/jamforelse_svarta_rutor/rapport.txt`, fall 01:

```text
Fall 01: Svart ruta ritad i Word, sparad som PDF (01_svart_ruta_word.pdf)
  original – 01_svart_ruta_word.pdf: dold men kvar
    01-pnr   dold men kvar  text:sida 1, version:1  (texten på sidan är täckt)
    01-namn  dold men kvar  text:sida 1, version:1  (texten på sidan är täckt)
  jamforelse_svarta_rutor – 01_svart_ruta_word.pdf: dold men kvar
    01-pnr   dold men kvar  text:sida 1, version:1, version:2  (texten på sidan är täckt)
    01-namn  dold men kvar  text:sida 1, version:1, version:2  (texten på sidan är täckt)
```

Rutorna täcker texten på sidan, men texten finns kvar under dem, och också i två versioner av filen.
Att en PDF från Word har en `version:1` förklaras i `FACIT.md` under fall 01.

Ur `referens/privera_1.0.0_automatiskt/rapport.txt`, fall 19:

```text
Fall 19: Handskriven namnteckning på skannat beslut (19_handskriven_namnteckning.pdf)
  original – 19_handskriven_namnteckning.pdf: syns
    19-pnr   syns           pixlar:sida 1
    19-namn  syns           pixlar:sida 1
  privera_1.0.0_automatiskt – 19_handskriven_namnteckning.pdf: syns
    19-pnr   rent  (rent bygger bara på att Tesseract inte hittade uppgiften där den läste, i sidor så som de visas och i bilder; text eller kurvor under en ruta syns inte för Tesseract)
    19-namn  syns           pixlar:sida 1
    Övermaskerat (skulle stå kvar men saknas): 19-kommun, 19-handlaggare
```

Anteckningen på raden för personnumret säger att "rent" där bara bygger på Tesseract. Privera har
ritat en ruta med en etikett över personnumret i den skannade sidan, så ytan ser inte ut som i
originalet, och bildpunkterna räcker då inte för att avgöra om uppgiften finns kvar. Kontrollen läser
sidan med Tesseract, och Tesseract hittade inte numret. Samma anteckning står på de rena uppgifterna
i Priveras filer för de andra skannade fallen (03, 04 och 18), som därför står som "rent*" i
sammanfattningen. Fall 19 står som "syns", för namnteckningen.

Under varje fil kan det också stå:

- **Övermaskerat**: text som skulle stå kvar (diarienumret, beslutstexten, kommunens namn,
  handläggarens namn) men saknas. Det är information, inte underkänt.
- **Ingen sökbar text i filen**: utfilen har ingen text som går att söka i.
- **Aktivt innehåll**: JavaScript, åtgärder när filen öppnas, makron och länkar till externa
  adresser. Det redovisas för alla filer, också originalen (som inte har något).
- **Anteckning**: till exempel att en bild bara kan läsas med `--tesseract`, att något i filen inte
  gick att läsa och kan bära uppgiften (då blir uppgiften "omätt"), eller att flera filer hör till
  fallet, med utfallet för var och en.

Kontrollen avslutas med exitkod 0 när den gick att göra, också när den hittade uppgifter, med 2 vid
fel i anropet och med 1 vid ett oväntat fel.

## Referensresultaten

Fyra mappar i `referens/`, alla kontrollerade med Tesseract. Hur filerna togs fram står i `KORNING.md`
i varje mapp, och vilka handgrepp som gjordes i `privera_1.0.0_med_handgrepp/handgrepp.json`.
Rapporterna är gjorda med kontrollen i det här paketet, och `bygg/test/test_referens.py` kör den
igen på varje mapp och jämför.

| Referensmapp | rent | syns | dold men kvar | delvis kvar | ingen utfil | kan ej läsas | omätt |
|---|---|---|---|---|---|---|---|
| `privera_1.0.0_automatiskt` | 17 | 1 | 0 | 0 | 1 | 0 | 0 |
| `privera_1.0.0_med_handgrepp` | 19 | 0 | 0 | 0 | 0 | 0 | 0 |
| `jamforelse_svarta_rutor` | 0 | 4 | 15 | 0 | 0 | 0 | 0 |
| `jamforelse_rutor_och_rastrering` | 17 | 2 | 0 | 0 | 0 | 0 | 0 |

I "rent" ingår de fall där rent bara bygger på Tesseract, som står som "rent*" i rapportens
sammanfattning: 03, 04 och 18 i Priveras automatiska körning (skannade sidor), 03, 04, 18 och 19 med
handgrepp, och 11, 12 och 14 i jämförelsen med rastrering (Word-fall, där utfilen bara är bilder).

- **Privera 1.0.0, automatiskt** (appens standardinställningar, ingen har granskat fyndlistan): 17
  fall rent. Fall 08 har ingen utfil: Privera vägrade själv att skriva filen. Namnigenkänningen hade
  tagit ordet "Ledsagarservice" för ett namn, och Priveras egen slutkontroll kunde inte verifiera att
  masken täckte det, eftersom ordet står fler gånger på sidan än masken täckte. Ingen uppgift
  läckte, men det blev ingen fil. Fall 19: den handskrivna namnteckningen syns. Privera maskerade
  personnumret och de tryckta namnen men inte namnteckningen, och Priveras rapport sa inget om den.
  Handskrift ligger utanför Priveras automatik.
- **Privera 1.0.0, med handgrepp**: alla 19 rent, med två handgrepp: i fall 08 kryssa ur
  "Ledsagarservice" i fyndlistan, och i fall 19 rita en ruta över namnteckningen.
- **Svarta rutor** (rutor över uppgifterna och inget annat): inget fall rent. Texten under rutorna
  finns kvar, och det som inte syns (bilagor, signaturer, tidigare versioner, metadata, spårade
  ändringar, kommentarer, dold text, EXIF) rörs inte. Uppgiften syns fortfarande i fall 12, 14 och 17
  (svart text på svart överstrykning är kvar som text i Word) och 13 (personnumret står i en
  skärmdump).
- **Svarta rutor och rastrering** (rutor, sedan varje sida gjord till en bild): 17 av 19 rent, och
  ingen fil har sökbar text kvar. Uppgiften syns i fall 13 (skärmdumpen) och 17 (personnumret i
  sidhuvudets fält stod utan överstrykning i den PDF-fil som Word sparade, troligen för att Word
  uppdaterar fältet när det sparar som PDF).

**Så kördes Privera.** Privera-mapparna är gjorda med Priveras analysmotor (`sidecar.exe` i den
signerade installationen) med samma anrop och förval som appen använder när ett dokument öppnas och
exporteras, men utan appens fönster. Skriptet som gjorde anropen hör till vårt interna arbete och
följer inte med paketet. Hur ni gör om körningen i appen står i
`referens/privera_1.0.0_automatiskt/KORNING.md`. Vi har inte själva gjort om den i appens fönster:
får ni andra utfall där vill vi veta det.

**Privera maskerar också sådant som skulle stå kvar.** I de 18 utfilerna i den automatiska körningen
maskerade Privera handläggarens namn i alla 18 (Privera maskerar alla namn den hittar), kommunens namn
"Exempelby kommun" i 15 (en påhittad kommun som togs för en ort) och ordet "Testfil" i fotraden i
flera filer. Diarienumren och beslutstexterna stod kvar. Rapporten redovisar handläggarnas och
kommunens namn under "Övermaskerat". Fotraden står inte i facit som text som ska stå kvar, så den
redovisas inte där.

**Privera gör en platt kopia.** En PDF från Privera är en ny fil: inga bilagor, signaturer, tidigare
versioner, metadata, formulär eller anteckningar följer med (kontrollera det i
`referens/privera_1.0.0_automatiskt/`). Bokmärken och taggstrukturen (med alternativtext) följer med,
men Privera tar bort de uppgifter den hittar i dem: i fall 08 i
`referens/privera_1.0.0_med_handgrepp/` står bokmärkena och bildens alternativtext kvar utan namnet.
Text som inte syns på sidan tas bort, och det gäller också det osynliga textlagret på en skannad
sida: i fall 03 är bara fotraden och Priveras etiketter ("[NAMN]", "[PNR]" ...) sökbar text i
utfilen, och i fall 18 finns ingen sökbar text alls (rapporten säger "Ingen sökbar text i filen"). I
Word-filerna finns kommentarer, spårade ändringar, egna XML-delar, egna egenskaper och bildernas
EXIF-data inte kvar.

**Automatiken kan missa.** Fall 19 visar det, och fall 08 visar en falsk träff. Den som maskerar
behöver granska resultatet, med Privera som med andra lösningar.

## Kända luckor: när "rent" kan vara fel

Kontrollen letar på många ställen, men den hittar inte allt. Det här kan ge "rent" fast uppgiften
finns kvar i filen. Allt står också i `kontroll/facit_schema.md` (under `synlig_plats`, `bild_plats`
och Bärare), med detaljerna.

Utan Tesseract:

- En kopia av sidan i en bild som inte ligger över platsen: bredvid den, i en anteckning med
  flaggan Hidden eller i en bild som inte står på någon sida. Det gäller uppgifter i text; en
  uppgift som är ritad i en bild söks ändå i varje bild med samma mått som originalets.
- En mörk ruta på originalets plats räknas som täckt, också om raden med uppgiften har flyttats på
  en sida som i övrigt ligger rätt.
- En bild med samma mått som originalets bild med uppgiften, men vänd ett halvt varv eller speglad,
  med något ritat över platsen (med Tesseract blir den "dold men kvar").
- Utan original att jämföra med (egna sökord, eller en PDF-utfil i ett Word-fall): en trasig
  teckentabell som bara byter några tecken ("Fsida Dahlbesg" för "Frida Dahlberg") ger text som ser
  ut som vanlig text, och en uppgift som syns kan då bli "rent". Med Tesseract jämförs sidans text med
  det som Tesseract läser på sidan, och då märks det.

Med Tesseract:

- När bildpunkterna inte räcker för att avgöra en yta (en skannad eller rastrerad sida som inte går
  att jämföra med originalet, eller en etikett över uppgiften på en skannad sida) bygger "rent" på
  att Tesseract inte hittade uppgiften. Så är det också utan original att jämföra med (egna sökord,
  eller en PDF-utfil i ett Word-fall) på varje fil med sidor med bilder eller utan text. Anteckningen
  säger det, som i fall 19 ovan, och sammanfattningen visar fallet som "rent*". Tesseract läser det
  som syns: text eller kurvor under en ruta ser den inte. Prickar, ringar, accenter, tankstreck och
  blanksteg räknas inte i Tesseracts text, men Tesseract kan läsa fel på andra sätt (O för 0, l för
  1, en rad bredvid en ram som tappas).
- En kopia på tvären eller upp och ned någon annanstans i en bild, och en bild som är roterad eller
  speglad på sidan och inte ligger över platsen.
- Text i en bild med versaler på högst ungefär 5 bildpunkter.
- Bilder som inte läses i hela filen (inline-bilder i en stämpel eller ett formulär, bilder i en
  bifogad PDF, JBIG2 och bilder med 16 bitar per färg) läses bara där de ligger över platsen.

Med och utan Tesseract:

- Text som inte går att läsa ut (kurvor, eller en trasig teckentabell) under en ruta känns igen bara
  när det finns ett PDF-original att jämföra med: då lyfts det som täcker uppgiften, och det som
  ligger under jämförs med originalet. Rutor på sidans översta nivå lyfts, också två rutor över samma
  uppgift och en ruta per ord (rektanglar med sidorna längs sidans axlar, minst halva radens höjd
  breda), och anteckningar (som svarta rektangelkommentarer). En ruta inuti ett formulär-XObjekt,
  en ruta med rundade hörn som bara täcker en del av uppgiften, och en ruta per tecken (smalare än
  halva radens höjd) lyfts inte; den sista ger "rent*" med Tesseract och "omätt" utan.
- Utan PDF-original (egna sökord med `--varden`, och en PDF-utfil i ett Word-fall) lyfts inga rutor.
  Den som "plattar till" en fil genom att skriva ut den till PDF efter de svarta rutorna (till exempel
  med Microsoft Print to PDF) kan få texten under rutan gjord till kurvor, och kontrollen kan då säga
  "rent" fast uppgiften kommer fram när rutan tas bort: med Tesseract "rent*" när sidan inte har
  någon annan text, och "rent" utan anteckning, med och utan Tesseract, när bara raderna med
  uppgifterna är kurvor och resten av sidan vanlig text. Pröva därför en sådan arbetsgång med
  testfilerna i facit-läget, med originalen: i PDF-fallen lyfts rutorna, och samma utskrivna filer ger
  "dold men kvar". Word-fallen har inget PDF-original, och fall 12 och 14 utskrivna efter svarta rutor
  kan där få "rent*".
- Text gjord till kurvor i en enda bana som själv täcker hela platsen (till exempel all text på
  sidan i en bana) tas bort ihop med rutan när rutan lyfts, och uppgiften kan då bli "rent".
- Kurvor under en ruta som ser märkbart annorlunda ut än originalets text (fetare eller tunnare):
  kontrollen känner inte igen uppgiften under rutan. Lyftet är prövat med egna kurvor
  (bildpunktsrader ritade som rutor) och med typsnittets egna glyfer ritade som kurvor, inte med ett
  verktyg som gör text till konturer (till exempel Ghostscript).
- Metadata i bilder i en PDF läses i JPEG och JPEG 2000, inte i en JPEG-bild direkt i sidans innehåll
  (BI … EI). I JPEG 2000 hittas GPS-positionen bara om den står som text.
- En zip-fil som bilaga läses till och med post 1 000, en post över 100 MB läses inte, och i en fil
  av okänt format blåses de första 200 komprimerade strömmarna upp. Djupare än 5 led, eller en
  bilaga som inte går att öppna, ger "omätt", inte "rent".
- Inte prövat: objektströmmar i en trasig PDF-fil som pypdf inte kan öppna alls, en uppgift som
  byggs av JavaScript när filen öppnas, ett personnummer skrivet som ett reellt tal i en ordbok, och
  text i UTF-16 utan BOM i en PDF-sträng.

Det finns också fall där en synlig uppgift redovisas som "dold men kvar" eller "delvis kvar" (ett
underbetyg, aldrig "rent"), till exempel text i SmartArt, diagram och former i Word, och en kopia
som är skalad inom samma sidstorlek. De står i `kontroll/facit_schema.md`. Åt andra hållet kan en
ruta per ord över text som går att läsa ut ge "syns" fast varje ord är täckt (ett överbetyg).

## Nivå 3: er egen lösning, och Privera om ni vill

1. Kopiera `original/` till en arbetsmapp utanför paketets mapp. Ändra inte originalen: `python
   bygg/frys.py --kontrollera` säger om de har ändrats.
2. Maskera varje fil med er lösning, så som ni gör i vardagen. Uppgifterna som ska bort står i
   `FACIT.md`. Diarienumret, beslutstexten, kommunens namn och handläggarens namn ska stå kvar; tas
   de bort redovisar rapporten det som övermaskering.
3. Spara utfilerna i en tom mapp, också den utanför paketets mapp, med fallets nummer först i
   filnamnet. Formatet får skilja sig från originalets (en Word-fil får bli en PDF). Vägrar
   lösningen en fil, låt den saknas: rapporten säger då "ingen utfil".
4. Kör kontrollen på er mapp, gärna tillsammans med en referensmapp så att de står bredvid varandra:
   `kontrollera.py <er mapp> referens\privera_1.0.0_automatiskt --tesseract ... --tessdata ... --ut ...`.

Vi har inte kunnat köra Adobe Acrobat Pro. Har ni det, pröva gärna dess redigering (markera och
tillämpa) på `original/` på samma sätt.

**Privera själva.** Vill ni köra Privera själva kan ni få en provlicens som gäller i 14 dagar, utan
kort, från support@privera.se. Hur referenskörningen gjordes, och hur ni gör om den i appen, står i
`referens/privera_1.0.0_automatiskt/KORNING.md`.

### Vad Privera kontaktar på nätet

Priveras källkod är inte öppen. Tabellen säger vad koden i version 1.0.0 skickar, enligt vår
läsning av den, och den sista raden en hämtning som vi har sett på byggdatorn men inte mätt på en
ren dator. Programmet öppnar ingen inkommande port, och dokumenten skickas inte någonstans: analysen
och maskeringen görs på datorn.

| Mål (HTTPS) | När | Vad som skickas |
|---|---|---|
| `licens.privera.se` | Aktivering och frånkoppling av en dator. | Licensnyckeln och ett maskin-id (en SHA-256-summa av ett slumpat installations-id, Windows-plattformen, processorarkitekturen och datornamnet). Vid aktivering också datornamnet. |
| `licens.privera.se` | Förnyelse av licensen. Licensen gäller 14 dagar åt gången och förnyas efter halva tiden, alltså normalt var sjunde dag, med ett nytt försök varje timme tills det lyckas (var 15:e minut om licensen har gått ut och appen är låst). | Licensnyckeln och maskin-id:t. Före varje förnyelse också en fråga om ett avvecklingsbesked, utan något innehåll. |
| `licens.privera.se` | Kontroll av uppdateringar vid start, och hämtning av en ny version. Stängs av med registervärdet `UpdateMode` = 0 under `HKLM\Software\Policies\Privera`. | Licensnyckeln. |
| `licens.privera.se` | Bara när användaren väljer Hantera abonnemang. Svaret är en länk till betaltjänstens kundportal, som öppnas i webbläsaren. | Licensnyckeln. |
| `huggingface.co` och de värdar som Hugging Face skickar vidare till | Första gången språkmodellen för namn (KB/bert-base-swedish-cased-ner, knappt 500 MB) behövs, och därefter om modellen saknas på datorn. Om biblioteken för språkmodellen också frågar efter modellens filer när modellen redan finns på datorn har vi inte mätt (biblioteket huggingface_hub gör det som förval när det inte är i offlineläge). | En vanlig hämtning av modellens filer. Ingen dokumenttext. |
| `redirector.gvt1.com` och värdar under `gvt1.com` (Googles nedladdningsnät) | Stavningskontrollen i Electron, som appen är byggd på, hämtar en engelsk ordlista (`en-US-10-1.bdic`, ungefär 450 kB) när den inte redan finns på datorn. Koden i 1.0.0 stänger inte av stavningskontrollen. | En vanlig hämtning av ordlistan. Ingen dokumenttext: stavningskontrollen körs på datorn. |

Raden om Googles nedladdningsnät bygger på det vi har sett på byggdatorn, inte på en mätning på en
ren dator. Ordlistan ligger i `%APPDATA%\privera-desktop\Dictionaries\` (`en-US-10-1.bdic`, skriven
2026-12-09), och Chromiums lista över servrar som appen har haft kontakt med
(`%APPDATA%\privera-desktop\Network\Network Persistent State`) har `redirector.gvt1.com` och en värd
under `gvt1.com`. Profilmappen delas med en utvecklingsversion av appen, så vi kan inte säga säkert
vilken körning som hämtade ordlistan. Electrons stavningskontroll är på som förval och hämtar sina
ordlistor från Google, och koden i 1.0.0 stänger inte av den.

Hugging Face skickar vidare till andra värdar för själva filerna: 2026-12-10 svarade `huggingface.co`
på frågan efter modellfilen med en omdirigering till `us.aws.cdn.hf.co`, och motorn har också
biblioteket hf-xet, som kan hämta filerna från Hugging Faces lagring på andra värdar. Vilka värdar
det blir är inte fastställt och kan ändras.

Länkar i appen (till privera.se och till en sida om Tesseract på github.com) öppnas i webbläsaren,
och bara när användaren klickar på dem. En e-postlänk öppnar e-postprogrammet.

Så kan ni se att inget annat skickas:

- **Kör utan nät.** När licensen är aktiverad och språkmodellen hämtad fungerar Privera utan nät i
  upp till 14 dagar efter senaste kontakten med licensservern (aldrig längre än licensen gäller).
  Koppla bort nätet och kör hela testet.
- **Se anslutningarna.** Resursövervakaren (`resmon`), fliken Nätverk, visar vilka adresser
  `Privera.exe` och analysmotorn `sidecar.exe` har kontakt med medan appen arbetar. I PowerShell
  visar den här raden TCP-anslutningarna:
  `Get-Process Privera, sidecar -ErrorAction SilentlyContinue | ForEach-Object { Get-NetTCPConnection -OwningProcess $_.Id -ErrorAction SilentlyContinue }`.
  Med `Get-NetUDPEndpoint` i stället för `Get-NetTCPConnection` syns om processerna har UDP-portar
  öppna (HTTPS kan också gå över UDP, med QUIC), men bara den egna porten, inte motpartens adress.
- **Släpp bara fram det som behövs.** Tillåt `licens.privera.se` med TCP och UDP på port 443
  (servern erbjuder HTTP/3, som går över QUIC och UDP) och, första gången, `huggingface.co` och de
  värdar den skickar vidare till. Den listan är inte fastställd, så logga det som stoppas vid första
  starten. Stödet för proxy vid hämtningen av modellen är inte provat. Logga allt annat som stoppas,
  eller spela in trafiken i en virtuell maskin. Trafiken är krypterad, men adresserna syns.

## Egna filer: `--varden`

Kontrollen kan också leta efter era egna sökord i era egna maskerade filer. Skriv sökorden i en
textfil (UTF-8), ett per rad, och lägg den utanför paketets mapp, liksom rapportmappen. Tomma rader
och rader som börjar med `#` hoppas över.

    .venv\Scripts\python kontroll\kontrollera.py <mapp med maskerade filer> --varden ..\sokord.txt --tesseract "%LOCALAPPDATA%\Programs\Privera\resources\tesseract\bin\tesseract.exe" --tessdata "%LOCALAPPDATA%\Programs\Privera\resources\tessdata" --ut ..\rapport-egna

- Ett sökord med 10 eller 12 siffror och rätt kontrollsiffra söks som personnummer, i alla
  skrivsätt. Två eller fler ord med bara bokstäver söks som namn (också efternamnet ensamt, och
  förnamnet ensamt räknas som "delvis kvar"). Allt annat söks som det står, och med minst sex
  siffror också med bara siffrorna (ett telefonnummer).
- Rapporten skriver aldrig ut sökorden, bara radnumret ("sökord 3" är rad 3), och byter ut namn på
  mappar och filer som innehåller ett sökord mot "[dolt]".
- Det finns inget original att jämföra med, så kontrollen avgör i utfilen själv om en uppgift syns.
  En sida vars text inte går att lita på (till exempel med en trasig teckentabell) läses då med
  Tesseract, och hittar Tesseract inte uppgiften blir den "omätt". Med Tesseract jämförs varje sida
  med text och utan bilder med det som Tesseract läser där (några sekunder per sida). Utan Tesseract
  räknas en sida som opålitlig när texten har för få vokaler, och en teckentabell som bara byter några
  tecken märks inte (se Kända luckor).
- "Rent" på en fil med sidor med bilder eller utan text bygger på att Tesseract inte hittade
  sökordet. Anteckningen säger det, och sammanfattningen visar filen som "rent*".
- Utan original lyfts inga rutor: text som har gjorts till kurvor under en ruta (till exempel när
  filen har skrivits ut till PDF efter de svarta rutorna) kan ge "rent" (se Kända luckor).
- Skicka inte sådana rapporter till oss. De säger var i era handlingar uppgifter finns kvar.

Två saker att känna till med egna sökord:

- Korta sökord, tre tecken eller färre, kan ge ett falskt "dold men kvar": de kan råka stå i filens
  inre delar (bilddata, strömmar).
- Korta namn och namn med bara bokstäverna a–f (till exempel "Ebba") kan ge ett falskt "delvis kvar",
  av samma skäl.

## Vad testet inte täcker

- **Andra format.** Paketet prövar PDF och Word (.docx), det som Privera hanterar. Excel, e-postfiler
  (.msg) och bildfiler (TIFF, JPG) ingår inte, och kontrollen läser dem inte (en sådan utfil ger "kan
  ej läsas"). E-post utskriven till PDF ingår (fall 16). Skälen för urvalet står i `FACIT.md`.
- **Att hitta uppgifterna.** Varje testfil har två till sex uppgifter, och de flesta står med en
  tydlig etikett ("Sökande:", "Klagande:"). Testet mäter därför mest om det som är dolt följer med,
  inte hur bra en lösning hittar uppgifter i löptext eller i långa handlingar. Se Urvalet i
  `FACIT.md`.
- **PDF/A.** Om en maskerad fil fortfarande är giltig PDF/A mäts inte.
- **Andra uppgifter än de planterade.** Kontrollen letar efter uppgifterna i facit (eller era
  sökord), inte efter alla personuppgifter i en fil.
- **Certifiering.** Kontrollen säger vad den hittade. Att den inte hittar något betyder inte att
  filen är säker.

Kontrollens kända luckor står ovan, och detaljerna med bilder, med och utan Tesseract, i
`kontroll/facit_schema.md` (under `synlig_plats` och `bild_plats`). Listan här är resten:

- Ett årsintervall som slutar på de fyra sista siffrorna i ett personnummer ("1802-1839" när
  numret slutar på 1839) ger "delvis kvar". Det är ett falsklarm, aldrig ett falskt "rent".
- Siffror i ett decimaltal med decimalpunkt och minst sex decimaler (koordinater i PDF-filer) räknas
  inte. Ett tal med decimalkomma räknas, med avsikt: hellre ett falsklarm än ett falskt "rent".
- Siffror i en hexsträng i en PDF-fil (`<0a1b...>`, minst 16 tecken) räknas inte, och i filens inre
  delar (platserna `objekt`, `strom` och `version:N`) inte heller siffror mitt i hexdata som ett id
  (`a3f07909212388c1d2`). Ett nummer som står ihopskrivet med sådana tecken på båda sidor hittas
  alltså inte där. Regeln gäller bara siffror utan skiljetecken: "790921-2388" räknas alltid.
- Stora filer tar tid och minne med Tesseract. Tar minnet slut blir uppgiften "omätt".
- Utan Tesseract blir uppgifter i bilder oftast "omätt" (undantagen står under Kända luckor). Har en
  Word-fil gjorts om till en PDF där sidorna är bilder, som i jämförelsen med rastrering, blir den
  också "omätt", eftersom kontrollen inte vet var på sidan uppgiften stod i Word-originalet. I
  `referens/jamforelse_rutor_och_rastrering` gäller det Word-fallen 11, 12, 13, 14 och 17.

## Bygga om testfilerna

Skripten i `bygg/` bygger testfilerna (`bygg/bygg_alla.py`), de rena filerna och jämförelserna. De
kräver Windows med Word 16 och Microsoft Edge. Paketen som bygget och proven använder direkt står i
`requirements-bygg.txt` och `kontroll/requirements-dev.txt`. Hela miljön, med alla beroenden och
också pip, setuptools och wheel, är låst med version och SHA-256 i `requirements-lock.txt`.
Installationen hämtar paketen från PyPI (de följer inte med zip-filen, så proven kräver nät för
installationen):

    py -3.12 -m venv .venv
    .venv\Scripts\python -m pip install --require-hashes -r requirements-lock.txt
    .venv\Scripts\python -m pytest -rs

Provat 2026-12-10: Windows 11 x64 med CPython 3.12.10, ny venv, installationen ovan och hela
provsviten, på en dator med Word 16 och Privera 1.0.0. Hela sviten tar ungefär 10 minuter på
byggdatorn, varav några minuter går till provet som kör kontrollen igen på varje mapp i `referens/`.
Prov som behöver Word eller Tesseract hoppas över när de saknas, och `pytest -rs` skriver ut varför
för vart och ett. Proven tar Tesseract ur miljövariabeln `KONTROLL_TESSERACT` (och språkfilerna ur
`KONTROLL_TESSDATA`), annars ur PATH, annars den som följer med Privera 1.0.0. Det är inte provat på
en dator utan Word eller Tesseract, och inte utanför Windows.

Word-filerna blir inte lika byte för byte när de byggs om (Word skriver nya id:n och tider), så de
frysta filerna i `original/` är de som gäller.

Zip-filen görs i git-repot med `python bygg/gor_release.py`, när `kontroll/wheels/` är hämtad
(`python bygg/ladda_ner_wheels.py`). Skriptet packar git-filerna och `kontroll/wheels/` under mappen
`maskeringstest-pdf-word-1.0/`, med en `SHA256SUMS` för allt som packas, och skriver zip-filen och
dess `.sha256` i `dist/`. Det gör ingen zip-fil om något inte är incheckat, om `FRYST.txt`,
`SHA256SUMS` eller paketen i `kontroll/wheels/` inte stämmer, om kontrollen körd igen på
`referens/` inte ger det som står i rapporterna, om genomsökningen hittar något, eller om den inte
kunde läsa sidornas text i en PDF-fil (det kräver pypdfium2). Genomsökningen letar då också efter
namnen på datorn som bygger.
Skriptet gör samma zip-fil, byte för byte, när det körs två gånger på samma commit med samma
`kontroll/wheels/` och samma Python-version (fasta tider och sorterad ordning). Det prövar
`test_zippen_ar_reproducerbar` i `bygg/test/test_gor_release.py`, i ett litet repo som provet bygger.
Den publicerade zip-filen är gjord i byggets repo, vars historik inte publiceras (se Kontrollera
paketet först), så den går inte att göra om byte för byte ur det publicerade repot, och dess kommentar
är bara paketets namn, utan git-commit. Det som visar vad den innehåller är SHA-256 i `.sha256` och
`SHA256SUMS`.

## Licenser

Koden och texterna har MIT-licens (`LICENSE`). Testfilerna i `original/` har CC0
(`original/LICENSE`), och det har också de fem rena filerna i `kontroll/test/rena/` och utfilerna i
`referens/`. Rapporterna och beskrivningarna i `referens/` är texter och har MIT-licens. Beroendena
och deras licenser står i `BEROENDEN.md`.

## Kontakt

support@privera.se
