# Jämförelse: svarta rutor

Svarta rutor över uppgifterna och inget annat, så som många maskerar för hand. Filerna är byggda med
`bygg/jamforelser.py` (funktionen `svarta_rutor`) ur `original/` och platserna i `kontroll/facit.json`.
Rapporten (`rapport.txt`, `rapport.json`) kommer från `kontroll/kontrollera.py` i det här paketet.
`SHA256SUMS` har kontrollsummorna för alla filer i mappen.

- Datum: 2026-12-10.
- Dator: Windows 11 (x64), Python 3.12 med pypdf 7.3.1, Word 16 via COM (pywin32) för Word-filerna.
- Kontrollen: `kontrollera.py` 1.0 med `--tesseract` och `--tessdata` (Tesseract 5.4.1 och
  språkfilerna ur Privera-installationen), Python 3.12.

## Så här är filerna gjorda

- **PDF:** en svart, fylld rektangel över varje plats där facit säger att en uppgift står på sidan,
  1 punkt större åt varje håll. Rutan ritas också där uppgiften redan var dold: under en ruta eller en
  kommentar, och i fall 10 där den dolda delen av bilden skulle ha stått. Rutorna läggs till som en ny
  version sist i filen, som när en läsare sparar en ändring, och inget annat i filen ändras, utom i
  ett formulär (fall 09): läsare visar formulärfälten ovanpå sidans innehåll, så formuläret plattas
  först. Fältens utseende ritas in i sidans innehåll, och fälten tas bort ur den nya versionen.
  Rutorna ligger alltså över fältvärdena. Fältvärdena finns kvar i originalets version i filen.
- **PDF utan uppgifter på sidan** (fall 05, 06, 07 och 08: uppgifterna ligger bara i en bilaga, en
  signatur, en tidigare version eller i metadata): det finns inget att rita över, och filerna är
  oförändrade kopior av originalen.
- **Word:** svart överstrykning och svart teckenfärg på varje ställe där Words Sök hittar uppgiften, i
  något av de skrivsätt som kontrollen letar efter, i alla Words textdelar (brödtext, sidhuvud, sidfot,
  fotnoter, kommentarer). Sedan Spara som Word-dokument. Words egna författaruppgifter är satta till
  handläggaren, som i testfilerna.
- Inga handgrepp.

## Resultat

Kontrollen säger "rent" för inget fall. Rutorna döljer uppgifterna på sidan, men texten under dem
finns kvar ("dold men kvar"), och det som inte syns (bilagor, signaturer, tidigare versioner,
metadata, spårade ändringar, kommentarer, dold text, EXIF) rörs inte. I fall 09 täcker rutorna
fältvärdena på sidan, men värdena finns kvar i filen (i originalets version och som text under
rutorna), och namnet i kommentaren är orört. Uppgifterna syns fortfarande i:

- fall 12, 14 och 17: svart text på svart överstrykning är kvar som text i Word (den går att markera,
  kopiera och söka i);
- fall 13: personnumret står i en skärmdump, och överstrykning når inte in i en bild.

## Göra om

`python bygg/jamforelser.py` bygger om båda jämförelserna (kräver Windows med Word 16 för Word-filerna
och beroendena i `requirements-bygg.txt`). Alla PDF-filerna byggdes om för att pröva det och blev lika
byte för byte. Word-filerna blir det inte (Word skriver nya revisions-id och tider i filen, prövat för
fall 14).

Rapporten gjordes i en mapp med samma namn som den här och bara de 19 utfilerna i (kontrollen tar
kolumnens namn från mappen, och andra filer i mappen listas som "inte lästa"), med

    python kontroll/kontrollera.py jamforelse_svarta_rutor --tesseract <Privera>\resources\tesseract\bin\tesseract.exe --tessdata <Privera>\resources\tessdata --ut <rapportmapp>

där `<Privera>` är `%LOCALAPPDATA%\Programs\Privera` (Privera installerat per användare) eller
`C:\Program Files\Privera` (per dator). På samma dator blir bara tiden för kontrollen en annan i
rapporten.

Rapporten gjordes om 2026-12-10 med den kontroll som ligger i paketet, efter att kontrollen hade
rättats på punkter där den kunde säga "rent" fast en uppgift fanns kvar i en fil. Utfilerna är
desamma, och inget utfall ändrades, varken för en uppgift, ett fall, övermaskeringen eller den
sökbara texten. Nytt i rapporten är raderna under sammanfattningen: den positiva kontrollen jämförd
med facit (60 av 60) och övermaskeringen i mappen (0 av 19 fall, ingen sökbar text i 0).

Rapporten gjordes om en gång till 2026-12-10, efter en sista rättning av kontrollen (rutor som
lyfts över text som har gjorts till kurvor, och att sammanfattningen markerar rent som bara bygger
på Tesseract). Utfilerna är desamma, och inget utfall ändrades, varken för en uppgift, ett fall,
övermaskeringen, den sökbara texten eller den positiva kontrollen. Ingen uppgift i mappen är ren, så
inget fall står som "rent*" och ingen anteckning ändrades. Det enda som ändrades i rapporten är raden
under sammanfattningen, som nu räknar fallen med en utfil: "övermaskerat i 0 av 19 fall med utfil,
ingen sökbar text i 0." Inget fall ändrades i rapporten.
