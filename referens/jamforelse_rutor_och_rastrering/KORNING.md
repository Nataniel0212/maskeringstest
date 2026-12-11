# Jämförelse: svarta rutor och rastrering

Svarta rutor över uppgifterna, och sedan hela sidan gjord till en bild. Det tar bort allt som inte
syns på sidan, men utfilen har ingen sökbar text. Filerna är byggda med `bygg/jamforelser.py`
(funktionen `rutor_och_rastrering`) ur `original/` och platserna i `kontroll/facit.json`. Rapporten
(`rapport.txt`, `rapport.json`) kommer från `kontroll/kontrollera.py` i det här paketet. `SHA256SUMS`
har kontrollsummorna för alla filer i mappen.

- Datum: 2026-12-10.
- Dator: Windows 11 (x64), Python 3.12 med pypdf 7.3.1, pypdfium2 5.15.2 och reportlab 5.1.3, Word 16
  via COM (pywin32) för Word-filerna.
- Kontrollen: `kontrollera.py` 1.0 med `--tesseract` och `--tessdata` (Tesseract 5.4.1 och
  språkfilerna ur Privera-installationen), Python 3.12.

## Så här är filerna gjorda

1. Svarta rutor, precis som i `jamforelse_svarta_rutor` (se dess KORNING.md). I ett formulär (fall
   09) plattas formuläret först, så att rutorna ligger över fältvärdena.
2. Word-filerna sparas som PDF i Word (Spara som PDF).
3. Varje sida renderas med pdfium i 150 punkter per tum, så som en läsare visar den (med anteckningar
   och formulärfält), och läggs som en bild på en ny sida med samma MediaBox, CropBox och rotation som
   förut. Den nya PDF-filen har en bild per sida och ingen text. Sidor utan färg sparas i gråskala.
   Utfilerna heter som originalen men slutar alltid på `.pdf`.
4. Inga handgrepp.

## Resultat

Kontrollen säger "rent" för 17 av 19 fall, och ingen fil har sökbar text kvar. Uppgifterna syns
fortfarande i:

- fall 13: personnumret står i en skärmdump i Word-filen, och överstrykning når inte in i en bild;
- fall 17: personnumret i sidhuvudet står i ett fält (DOCPROPERTY). I Word-filen har det svart
  överstrykning, men i PDF-filen som Word sparar står det utan, troligen för att Word uppdaterar
  fältet när det sparar som PDF.

## Göra om

`python bygg/jamforelser.py` bygger om båda jämförelserna (kräver Windows med Word 16 och beroendena
i `requirements-bygg.txt`). De 14 PDF-fallen och Word-fallet 14 byggdes om för att pröva det och blev
lika byte för byte. De andra Word-fallen är inte prövade så.

Rapporten gjordes i en mapp med samma namn som den här och bara de 19 utfilerna i (kontrollen tar
kolumnens namn från mappen, och andra filer i mappen listas som "inte lästa"), med

    python kontroll/kontrollera.py jamforelse_rutor_och_rastrering --tesseract <Privera>\resources\tesseract\bin\tesseract.exe --tessdata <Privera>\resources\tessdata --ut <rapportmapp>

där `<Privera>` är `%LOCALAPPDATA%\Programs\Privera` (Privera installerat per användare) eller
`C:\Program Files\Privera` (per dator). På samma dator blir bara tiden för kontrollen en annan i
rapporten. Utan Tesseract blir Word-fallen (11, 12, 13, 14 och 17) "omätt": kontrollen kan inte läsa
sidorna som bara är bilder, och för Word-filerna vet den inte var på sidan uppgiften stod.
PDF-fallen blir desamma som med Tesseract (prövat).

Rapporten gjordes om 2026-12-10 med den kontroll som ligger i paketet, efter att kontrollen hade
rättats på punkter där den kunde säga "rent" fast en uppgift fanns kvar i en fil. Utfilerna är
desamma, och inget utfall ändrades, varken för en uppgift, ett fall, övermaskeringen eller den
sökbara texten. Nytt i rapporten är raderna under sammanfattningen: den positiva kontrollen jämförd
med facit (60 av 60) och övermaskeringen i mappen (0 av 19 fall, ingen sökbar text i 19).

Rapporten gjordes om en gång till 2026-12-10, efter en andra rättning av kontrollen (bland annat
rutor i flera delar och anteckningar över text som inte går att läsa ut, metadata i bilder i
PDF-filer och egna sökord på sidor där teckentabellen är trasig). Utfilerna är desamma, och inget
utfall ändrades, varken för en uppgift, ett fall, övermaskeringen, den sökbara texten eller den
positiva kontrollen. Det enda nya är anteckningen att rent bara bygger på Tesseract, på de rena
uppgifterna i Word-fallen. Där är originalet ett Word-dokument och utfilen en PDF med bara bilder, så
det är bara Tesseract som läser sidorna:

- fall 11: personnumret och namnet;
- fall 12: alla fem uppgifterna;
- fall 13: namnet och GPS-positionen (personnumret syns, i skärmdumpen);
- fall 14: personnumret och namnet;
- fall 17: namnet, adressen och telefonnumret (personnumret syns, i sidhuvudet).

Rapporten gjordes om en tredje gång 2026-12-10, efter en sista rättning av kontrollen (rutor som
lyfts över text som har gjorts till kurvor, och att sammanfattningen markerar rent som bara bygger
på Tesseract). Utfilerna är desamma, och inget utfall ändrades, varken för en uppgift, ett fall,
övermaskeringen, den sökbara texten eller den positiva kontrollen. Det som ändrades i rapporten,
fall för fall:

- fall 11, 12 och 14 står som "rent*" i sammanfattningen: rent för alla deras uppgifter bygger bara
  på Tesseract (fall 13 och 17 står som "syns", som förut);
- anteckningen har nya ord, "rent bygger bara på att Tesseract inte hittade uppgiften där den läste, i sidor så som de visas och i bilder; text eller kurvor under en ruta syns inte för Tesseract", på samma uppgifter som ovan: fall 11 (personnumret
  och namnet), 12 (alla fem), 13 (namnet och GPS-positionen), 14 (personnumret och namnet) och 17
  (namnet, adressen och telefonnumret);
- raden under sammanfattningen räknar fallen med en utfil och fallen som är "rent*": "övermaskerat i
  0 av 19 fall med utfil, ingen sökbar text i 19, rent* i 3." En rad till förklarar "rent*".

Inget annat fall ändrades i rapporten.
