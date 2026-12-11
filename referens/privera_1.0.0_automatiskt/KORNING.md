# Privera 1.0.0, automatiskt (utan handgrepp)

Utfilerna i den här mappen kommer från Privera 1.0.0 med appens standardinställningar. Ingen har
granskat eller ändrat något i fyndlistan. Rapporten (`rapport.txt`, `rapport.json`) kommer från
`kontroll/kontrollera.py` i det här paketet. `SHA256SUMS` har kontrollsummorna för alla filer i mappen.

- Datum: 2026-12-10.
- Dator: Windows 11 (x64), samma dator som byggde paketet. Fallen och facit frystes före körningen
  (`FRYST.txt`).
- Kontrollen: `kontrollera.py` 1.0 med `--tesseract` och `--tessdata` (Tesseract 5.4.1 och
  språkfilerna ur Privera-installationen), Python 3.12.

## Motorn

- Privera 1.0.0 (filversion 1.0.0.1000), installerad med Priveras installationsprogram per
  användare (förvalet), i `%LOCALAPPDATA%\Programs\Privera`. Installeras Privera per dator hamnar
  programmet i `C:\Program Files\Privera`.
- Signaturen kontrollerades före körningen med PowerShell `Get-AuthenticodeSignature`. `Privera.exe`
  och `resources\sidecar\sidecar.exe` har giltig signatur (Status Valid), utfärdad till CN=Itha AB och
  tidsstämplad av Microsoft. `Privera.exe` har filversion 1.0.0.1000.
- Körningen gick genom appens egen analysmotor (`resources\sidecar\sidecar.exe`) med samma anrop som
  appen gör när ett dokument öppnas och exporteras (`analyze_document`, sedan `apply_with_findings`),
  utan appens fönster. Skriptet som gjorde anropen hör till vårt interna arbete och följer inte med
  paketet; hur ni gör om körningen i appen står sist. Vi har inte själva gjort om den i appens
  fönster. Textigenkänningen är Tesseract 5.4.1 med svenska och engelska språkfiler ur
  installationen. Språkmodellen för namn (KB/bert-base-swedish-cased-ner, revision 5226665) lästes ur
  `%USERPROFILE%\.cache\huggingface\hub`, där appen lägger den, utan nätåtkomst.

## Förval (appens standardinställningar)

- Namnigenkänning på. "Tvinga OCR" av. Antal OCR-processer automatiskt.
- Alla kategorier ikryssade (namn, personnummer, adress, telefon, e-post, organisation). Inget fynd
  bortkryssat.
- Fynd som appen döljer som offentliga aktörer (myndighet, ortnamn, brevhuvud, kodnamn, rubrikord)
  maskeras inte, precis som i appen.
- Läget Maskera, med svarta rutor och etiketter ("Visa etiketter" på), standardutseende.
- Utfilerna har samma namn som originalen.

## Handgrepp

Inga.

## Vad Privera rapporterade

Motorns rapport för exporten (dold text kvar, fynd som inte gick att maskera, exportspärrar,
stoppkod) var tom för alla fall utom 08, där exporten stoppades:

- **Fall 08: exporten vägrades.** Ingen utfil. Privera skrev: "Maskeringen kunde inte verifieras och
  filen skrevs inte: L3_omextraktion sida 1: det godkända värdet står kvar 2 gånger på sidan, högst 1
  tillåtet (3 före, 2 maskerade) — masken täckte inte uppgiften" (stoppkod LACKKONTROLL). Ordet
  "Ledsagarservice" hade tagits för ett namn och står fler gånger på sidan än maskeringen täckte.
  Kontrollen redovisar fallet som "ingen utfil". Med handgrepp (kryssa ur "Ledsagarservice") gick
  exporten igenom, se `privera_1.0.0_med_handgrepp`.
- **Fall 19: den handskrivna namnteckningen syns.** Handskrift ligger utanför automatiken. Privera
  hittade och maskerade personnumret och de tryckta namnen, men inte namnteckningen. Motorns rapport
  säger inget om den.
- Övriga 17 fall: kontrollen säger "rent" för alla 17.

## Övermaskering och platt kopia

Privera maskerade också text som skulle stå kvar. Rapporten redovisar det under "Övermaskerat" per
fall. Det gäller kommunens namn "Exempelby kommun" (en påhittad kommun som togs för en ort),
handläggarnas namn (Privera maskerar alla namn den hittar) och ordet "Testfil" i fotraden (togs för
ett namn). Privera gör en platt kopia: bilagor, signaturer, tidigare versioner, metadata och
formulär följer inte med, och skannade sidor kan tappa sitt textlager (fall 18 har ingen sökbar
text kvar). Bokmärken och taggstrukturen (med alternativtext) följer med, men Privera tar bort de
uppgifter den hittar i dem: i fall 08 i `privera_1.0.0_med_handgrepp` står bokmärkena och bildens
alternativtext kvar utan namnet (fall 08 saknas här, eftersom exporten vägrades).

## Rapporten

Rapporten gjordes om 2026-12-10 med den kontroll som ligger i paketet, efter att kontrollen hade
rättats på punkter där den kunde säga "rent" fast en uppgift fanns kvar i en fil (bland annat text
under en ruta som inte går att läsa ut, innehåll som ingen sida visar, bilagor i flera led och
Tesseract-text utan prickar). Utfilerna är desamma. Inget utfall ändrades, varken för en uppgift,
ett fall, övermaskeringen eller den sökbara texten. Det som är nytt i rapporten:

- raderna under sammanfattningen: den positiva kontrollen jämförd med facit (60 av 60) och
  övermaskeringen i mappen (18 av 19 fall, ingen sökbar text i 1);
- anteckningen att rent bara bygger på Tesseract, på de rena uppgifterna i de skannade fallen: fall
  03 (alla fyra), 04 (alla tre), 18 (alla tre) och personnumret i fall 19. Privera har där ritat en
  ruta med en etikett över uppgiften i den skannade sidan, så ytan ser inte ut som i originalet, och
  sidan läses med Tesseract.

Rapporten gjordes om en gång till 2026-12-10, efter en sista rättning av kontrollen (rutor som
lyfts över text som har gjorts till kurvor, och att sammanfattningen markerar rent som bara bygger
på Tesseract). Utfilerna är desamma, och inget utfall ändrades, varken för en uppgift, ett fall,
övermaskeringen, den sökbara texten eller den positiva kontrollen. Det som ändrades i rapporten,
fall för fall:

- fall 03, 04 och 18 står som "rent*" i sammanfattningen: rent för alla deras uppgifter bygger
  bara på Tesseract;
- fall 03 (alla fyra uppgifterna), 04 (alla tre), 18 (alla tre) och personnumret i fall 19:
  anteckningen har nya ord, "rent bygger bara på att Tesseract inte hittade uppgiften där den läste, i sidor så som de visas och i bilder; text eller kurvor under en ruta syns inte för Tesseract";
- raden under sammanfattningen räknar bara fallen med en utfil (fall 08 har ingen) och fallen som är
  "rent*": "övermaskerat i 18 av 18 fall med utfil, ingen sökbar text i 1, rent* i 3." En rad till
  förklarar "rent*".

Inget annat fall ändrades i rapporten.

## Göra om körningen själv

1. Installera Privera 1.0.0 (provlicens) och kontrollera signaturen i PowerShell:
   `Get-AuthenticodeSignature "$env:LOCALAPPDATA\Programs\Privera\Privera.exe"` ska ge Status Valid
   och CN=Itha AB. Vid installation per dator är sökvägen `"$env:ProgramFiles\Privera\Privera.exe"`.
2. Behåll standardinställningarna (se Förval).
3. Öppna varje fil i `original/` i appen, ändra inget i granskningen, välj Exportera och spara filen
   med samma namn (numret först räcker, till exempel `01.pdf`) i en tom mapp. Diarienumret
   ("Diarienummer: KS 2026/…") står kvar i varje fil, och appen kan därför varna före exporten att
   dokumentet fortfarande kan spåras. Välj då "Exportera ändå": diarienumret ska stå kvar i testet,
   och maskerar du det redovisar rapporten det som övermaskering. Körningen här gick utan appens
   fönster och alltså utan varningen; "Exportera ändå" gör samma export som när ingen varning visas.
4. Kör kontrollen på mappen, med Priveras Tesseract och dess språkfiler:

       python kontroll/kontrollera.py <mappen> --tesseract <Privera>\resources\tesseract\bin\tesseract.exe --tessdata <Privera>\resources\tessdata --ut <rapportmapp>

   där `<Privera>` är `%LOCALAPPDATA%\Programs\Privera` (installation per användare) eller
   `C:\Program Files\Privera` (per dator). Utan `--tessdata` hittar Priveras Tesseract inte sina
   språkfiler, och många uppgifter blir "omätt" i stället för referensens utfall.

Filerna blir inte lika byte för byte: Privera slumpar PDF-filens /ID, och Word-filernas delar får
tiden för exporten. Allt annat blev lika i två körningar samma dag (de 17 fall som inte fick något
handgrepp i `privera_1.0.0_med_handgrepp`), och utfallen i rapporten blir desamma.
