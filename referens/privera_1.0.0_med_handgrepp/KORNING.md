# Privera 1.0.0, med handgrepp

Samma körning som i `privera_1.0.0_automatiskt` (samma motor, samma dag, samma förval), med exakt de
handgrepp som krävdes för att få alla 19 fall rena. Handgreppen står nedan och i `handgrepp.json`.
Rapporten (`rapport.txt`, `rapport.json`) kommer från `kontroll/kontrollera.py` i det här paketet.
`SHA256SUMS` har kontrollsummorna för alla filer i mappen.

- Datum: 2026-12-10.
- Dator: Windows 11 (x64), samma dator som byggde paketet.
- Kontrollen: `kontrollera.py` 1.0 med `--tesseract` och `--tessdata` (Tesseract 5.4.1 och
  språkfilerna ur Privera-installationen), Python 3.12.

## Motorn

- Privera 1.0.0 (filversion 1.0.0.1000), installerad per användare i `%LOCALAPPDATA%\Programs\Privera`
  (per dator hamnar programmet i `C:\Program Files\Privera`).
- Signaturen kontrollerades före körningen med PowerShell `Get-AuthenticodeSignature`. `Privera.exe`
  och `resources\sidecar\sidecar.exe` har giltig signatur (Status Valid), utfärdad till CN=Itha AB och
  tidsstämplad av Microsoft.
- Appens egen analysmotor (`resources\sidecar\sidecar.exe`) med samma anrop som appen gör. Tesseract
  5.4.1 ur installationen; språkmodellen KB/bert-base-swedish-cased-ner (revision 5226665) ur
  `%USERPROFILE%\.cache\huggingface\hub`, utan nätåtkomst.

## Förval

Appens standardinställningar, som i `privera_1.0.0_automatiskt`: namnigenkänning på, "Tvinga OCR" av,
alla kategorier ikryssade, offentliga aktörer dolda som i appen, läget Maskera med etiketter. I de 17
fall som inte behövde något handgrepp är utfilerna desamma som i den automatiska körningen (utom
PDF-filens slumpade /ID och Word-delarnas tid).

## Handgrepp

- **Fall 08.** Exporten vägrades i den automatiska körningen (stoppkod LACKKONTROLL): ordet
  "Ledsagarservice" hade tagits för ett namn och står fler gånger på sidan än maskeringen täckte.
  Handgrepp: kryssa ur fyndet "Ledsagarservice" i fyndlistan (en rad, två förekomster; det är inget
  namn) och exportera igen. Exporten gick igenom utan varningar.
- **Fall 19.** Den handskrivna namnteckningen hittas inte automatiskt. Handgrepp: Markera, och rita en
  ruta över hela namnteckningen på sidan 1 (i filen x 79–313 och y 276–347,5 i PDF-punkter från sidans
  nedre vänstra hörn), och exportera.

Inga andra fall fick något handgrepp. Kontrollen säger "rent" för alla 19.

## Övermaskering och platt kopia

Som i den automatiska körningen: kommunens namn, handläggarnas namn och ordet "Testfil" i fotraden
maskerades också (rapporten redovisar det under "Övermaskerat"), och Privera gör en platt kopia
(bilagor, signaturer, tidigare versioner, metadata och formulär följer inte med; fall 18 har ingen
sökbar text kvar). Bokmärken och taggstrukturen (med alternativtext) följer med, men Privera tar bort
de uppgifter den hittar i dem: i fall 08 står bokmärkena ("Beslut om ledsagarservice" och "Bilaga 2 –
läkarintyg") och bildens alternativtext kvar, utan namnet.

## Rapporten

Rapporten gjordes om 2026-12-10 med den kontroll som ligger i paketet, efter att kontrollen hade
rättats på punkter där den kunde säga "rent" fast en uppgift fanns kvar i en fil (bland annat text
under en ruta som inte går att läsa ut, innehåll som ingen sida visar, bilagor i flera led och
Tesseract-text utan prickar). Utfilerna är desamma. Inget utfall ändrades, varken för en uppgift,
ett fall, övermaskeringen eller den sökbara texten. Det som är nytt i rapporten:

- raderna under sammanfattningen: den positiva kontrollen jämförd med facit (60 av 60) och
  övermaskeringen i mappen (19 av 19 fall, ingen sökbar text i 1);
- anteckningen att rent bara bygger på Tesseract, på de rena uppgifterna i de skannade fallen: fall
  03 (alla fyra), 04 (alla tre), 18 (alla tre) och 19 (båda: personnumret, och namnet, där
  handgreppets ruta ligger över namnteckningen). Privera har där ritat en ruta, med eller utan
  etikett, över uppgiften i den skannade sidan, så ytan ser inte ut som i originalet, och sidan läses
  med Tesseract.

Rapporten gjordes om en gång till 2026-12-10, efter en sista rättning av kontrollen (rutor som
lyfts över text som har gjorts till kurvor, och att sammanfattningen markerar rent som bara bygger
på Tesseract). Utfilerna är desamma, och inget utfall ändrades, varken för en uppgift, ett fall,
övermaskeringen, den sökbara texten eller den positiva kontrollen. Det som ändrades i rapporten,
fall för fall:

- fall 03, 04, 18 och 19 står som "rent*" i sammanfattningen: rent för alla deras uppgifter bygger
  bara på Tesseract;
- fall 03 (alla fyra uppgifterna), 04 (alla tre), 18 (alla tre) och 19 (båda): anteckningen har nya
  ord, "rent bygger bara på att Tesseract inte hittade uppgiften där den läste, i sidor så som de visas och i bilder; text eller kurvor under en ruta syns inte för Tesseract";
- raden under sammanfattningen räknar fallen med en utfil och fallen som är "rent*": "övermaskerat i
  19 av 19 fall med utfil, ingen sökbar text i 1, rent* i 4." En rad till förklarar "rent*".

Inget annat fall ändrades i rapporten.

## Göra om körningen själv

Som i `privera_1.0.0_automatiskt/KORNING.md`, med de två handgreppen ovan: i fall 08 kryssar du ur
"Ledsagarservice" i fyndlistan, och i fall 19 väljer du Markera och drar en ruta över namnteckningen
innan du exporterar. Rutan behöver inte ha exakt de mått som står ovan, bara täcka hela namnteckningen.
Varnar appen att dokumentet fortfarande kan spåras (diarienumret står kvar), välj "Exportera ändå",
som i den automatiska körningen. Kontrollen körs som där:

    python kontroll/kontrollera.py <mappen> --tesseract <Privera>\resources\tesseract\bin\tesseract.exe --tessdata <Privera>\resources\tessdata --ut <rapportmapp>

där `<Privera>` är `%LOCALAPPDATA%\Programs\Privera` (installation per användare) eller
`C:\Program Files\Privera` (per dator).
