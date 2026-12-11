# Facit: de 19 fallen

Varje testfil i `original/` är ett fall: ett verkligt arbetsflöde där en maskering kan brista. Här
står för varje fall arbetsflödet, hur filen är gjord, vilka uppgifter den har och var de finns, och
varför det är en risk. Samma uppgifter finns maskinläsbara i `kontroll/facit.json` (formatet står i
`kontroll/facit_schema.md`). Sist står urvalet: varför just de här fallen, och vad som har valts bort.

Alla uppgifter är påhittade. Personnumren är Skatteverkets testpersonnummer och står här med tolv
siffror. I filerna skrivs de på olika sätt (med och utan bindestreck, med tio eller tolv siffror, med
blanksteg), så sök på de fyra sista siffrorna. Telefonnumren är ur serien 070-174 06 xx, som används
för fiktiva nummer (det har vi bara från en andrahandskälla, inte ur PTS nummerplan). E-postadresserna
slutar på example.org eller example.net, som är reserverade för exempel, eller på exempelby.se, som
inte fanns i DNS 2026-12-10 men inte är reserverad.

Efter varje uppgift står var den finns och vad kontrollen ska säga om den i originalet (den
positiva kontrollen): "syns" eller "dold men kvar". Varje fall har också text som ska stå kvar efter
maskeringen (diarienumret, beslutstexten, kommunens namn och handläggarens namn), så att rapporten
kan visa övermaskering.

**Risken.** Om en uppgift omfattas av sekretess avgörs vid en sekretessprövning i det enskilda
fallet, enligt offentlighets- och sekretesslagen (2009:400). Meningen under varje fall säger varför
uppgiften i fallet kan omfattas av sekretess och hur felet ändå lämnar ut den. Meningarna hänvisar
inte till kapitel och paragraf.

## Resultaten

Det allvarligaste utfallet per fall i rapporterna i `referens/`, alla gjorda med Tesseract.

| Fall | Fil | Original | Privera automatiskt | Privera med handgrepp | Svarta rutor | Rutor och rastrering |
|---|---|---|---|---|---|---|
| 01 | `01_svart_ruta_word.pdf` | dold men kvar | rent | rent | dold men kvar | rent |
| 02 | `02_rektangelkommentar.pdf` | dold men kvar | rent | rent | dold men kvar | rent |
| 03 | `03_skanning_med_textlager.pdf` | syns | rent | rent | dold men kvar | rent |
| 04 | `04_skanning_utan_textlager.pdf` | syns | rent | rent | dold men kvar | rent |
| 05 | `05_signeringslogg_bilaga.pdf` | dold men kvar | rent | rent | dold men kvar | rent |
| 06 | `06_e_signerat_protokoll.pdf` | dold men kvar | rent | rent | dold men kvar | rent |
| 07 | `07_tidigare_version.pdf` | dold men kvar | rent | rent | dold men kvar | rent |
| 08 | `08_metadata_bokmarken.pdf` | dold men kvar | ingen utfil | rent | dold men kvar | rent |
| 09 | `09_formular_anteckning.pdf` | syns | rent | rent | dold men kvar | rent |
| 10 | `10_beskuren_bild.pdf` | dold men kvar | rent | rent | dold men kvar | rent |
| 11 | `11_sparade_andringar_kommentar.docx` | dold men kvar | rent | rent | dold men kvar | rent |
| 12 | `12_mall_sidhuvud_dold_text_fotnot.docx` | syns | rent | rent | syns | rent |
| 13 | `13_skarmdump_foto_gps.docx` | syns | rent | rent | syns | syns |
| 14 | `14_svart_overstrykning.docx` | syns | rent | rent | syns | rent |
| 15 | `15_redigering_ej_tillampad.pdf` | syns | rent | rent | dold men kvar | rent |
| 16 | `16_epost_utskrift.pdf` | syns | rent | rent | dold men kvar | rent |
| 17 | `17_arendesystemets_mall.docx` | syns | rent | rent | syns | syns |
| 18 | `18_roterad_sned_skanning.pdf` | syns | rent | rent | dold men kvar | rent |
| 19 | `19_handskriven_namnteckning.pdf` | syns | syns | rent | dold men kvar | rent |

Vad resultaten betyder, och vad Privera gjorde i fall 08 och 19, står i `README.md` under
Referensresultaten och i `KORNING.md` i varje referensmapp.

**Word-fallen (11, 12, 13, 14 och 17).** Word skriver själv in författaruppgifter i filen (Senast
sparad av, författaren till spårade ändringar och kommentarer, och `word/people.xml`) och ibland en
mallkoppling med en sökväg. Efter att Word hade sparat filen satte ett skript (lxml) de uppgifterna
till handläggaren och tog bort en mallkoppling med sökväg om Word hade skrivit en; annars hade
byggdatorns användare stått i filerna. Allt annat i Word-filerna är som Word skrev det.

## 01. Svart ruta ritad i Word, sparad som PDF

Fil: `01_svart_ruta_word.pdf`

**Arbetsflöde:** Handläggaren ritar en svart rektangel över namnet och personnumret i Word och sparar
som PDF. Texten ligger kvar under rutan och går att markera, kopiera och söka i.

**Verktyg:** Word 16, styrt via COM: en svart rektangel (form) framför texten, sedan Spara som PDF.

**Var uppgifterna finns:**

- `01-pnr`, personnummer 195511082660: sidans text, under den ritade rutan. Originalet: dold men kvar.
- `01-namn`, namn Margareta Hedlund: sidans text, under den ritade rutan. Originalet: dold men kvar.

**Risken:** Ett beslut om bostadsanpassningsbidrag säger något om den enskildes hälsa och hem, och
sådana uppgifter kan omfattas av sekretess; den som tar emot filen kan kopiera texten under rutan.

Rapporten säger också `version:1` för originalet. Word sparar sina PDF-filer med en andra
xref-sektion sist i filen, utan nya objekt. Kontrollen räknar allt före den sista `%%EOF` som en
tidigare version och hittar därför uppgiften också där. Samma sak syns i era egna PDF-filer från
Word.

## 02. Rektangelkommentar i Acrobat eller Edge

Fil: `02_rektangelkommentar.pdf`

**Arbetsflöde:** Handläggaren ritar svarta rektanglar med kommentarsverktyget i Acrobat eller Edge och
sparar. Rektanglarna är kommentarer ovanpå sidan; texten under dem finns kvar.

**Verktyg:** Skript (reportlab och pypdf) som efterliknar rektangelkommentarer från Acrobat eller
Edge: anteckningar av typen `/Square` med svart utseende.

**Var uppgifterna finns:**

- `02-pnr`, personnummer 195002281839: sidans text, under en rektangelkommentar. Originalet: dold men kvar.
- `02-namn`, namn Lennart Axelsson: sidans text, under en rektangelkommentar. Originalet: dold men kvar.
- `02-adress`, adress Skolgatan 21, 998 32 Exempelby: sidans text, under en rektangelkommentar.
  Originalet: dold men kvar.

**Risken:** Färdtjänst beviljas på grund av en funktionsnedsättning, och uppgifter om vem som har fått
det omfattas normalt av sekretess; kommentarerna ligger bara ovanpå texten och tar inte bort den.

## 03. Skanning med textigenkänning

Fil: `03_skanning_med_textlager.pdf`

**Arbetsflöde:** En ansökan på papper skannas, och skannern (eller Acrobat) lägger ett osynligt
textlager över bilden så att den går att söka i. Uppgifterna finns både i bilden och i textlagret.

**Verktyg:** Skript (reportlab och Pillow) som efterliknar en skanner: 300 dpi gråskala, JPEG, lätt
snett och med brus, och ett osynligt textlager (textläge 3) i linje med bilden.

**Var uppgifterna finns:**

- `03-pnr`, personnummer 196902209292: i bilden på sidan och i textlagret. Originalet: syns.
- `03-namn`, namn Torbjörn Sjöberg: i bilden på sidan och i textlagret. Originalet: syns.
- `03-adress`, adress Lönnvägen 5, 998 33 Exempelby: i bilden på sidan och i textlagret. Originalet: syns.
- `03-telefon`, telefon 070-174 06 13: i bilden på sidan och i textlagret. Originalet: syns.

**Risken:** Uppgifterna i en bygglovsansökan är oftast offentliga, men adressen och telefonnumret
kan omfattas av sekretess för den som har skyddade personuppgifter, och då räcker det inte att
maskera bilden om textlagret är kvar.

## 04. Skanning utan textlager

Fil: `04_skanning_utan_textlager.pdf`

**Arbetsflöde:** En synpunkt på papper skannas utan textigenkänning. Uppgifterna finns bara i bilden;
en sökning i filen hittar dem inte.

**Verktyg:** Skript (reportlab och Pillow) som efterliknar en skanner: 300 dpi gråskala, JPEG, lätt
snett och med brus, utan textlager. Bara fotraden ("Testfil – ...") står som sökbar text ovanpå
bilden, som en stämpel.

**Var uppgifterna finns:**

- `04-pnr`, personnummer 197909212388: i bilden på sidan. Originalet: syns.
- `04-namn`, namn Annika Lindqvist: i bilden på sidan. Originalet: syns.
- `04-telefon`, telefon 070-174 06 14: i bilden på sidan. Originalet: syns.

**Risken:** Om en uppgift i en skannad handling omfattas av sekretess måste den maskeras i själva
bilden; en lösning som bara letar i filens text hittar den inte.

Sidan har alltså lite sökbar text (fotraden). En lösning som bara läser sidor helt utan text med
textigenkänning skulle hoppa över den. Privera läste sidan med textigenkänning ändå och maskerade
uppgifterna i bilden.

## 05. Signeringslogg bifogad

Fil: `05_signeringslogg_bilaga.pdf`

**Arbetsflöde:** Ett avtal skrivs under med e-legitimation. Signeringstjänsten lägger loggen med namn,
personnummer och e-post som bilaga i PDF-filen; sidan själv nämner dem inte.

**Verktyg:** Skript (reportlab och pypdf) som efterliknar en e-signeringstjänst som bifogar loggen
(`/EmbeddedFiles`).

**Var uppgifterna finns:**

- `05-pnr`, personnummer 198612102395: i den bifogade filen. Originalet: dold men kvar.
- `05-namn`, namn Mattias Fransson: i den bifogade filen. Originalet: dold men kvar.
- `05-epost`, e-post mattias.fransson@example.net: i den bifogade filen. Originalet: dold men kvar.

**Risken:** Ett uppdrag som kontaktperson enligt LSS hör ihop med en enskild som får stöd, och
uppgifter i ett sådant ärende kan omfattas av sekretess; bilagan följer med filen om den inte tas
bort.

## 06. E-signerat protokoll

Fil: `06_e_signerat_protokoll.pdf`

**Arbetsflöde:** Ordföranden och justeraren skriver under protokollet med e-legitimation. Deras
certifikat följer med signaturerna i filen, med personnumret i fältet serialNumber.

**Verktyg:** Skript (reportlab och pyHanko) som efterliknar en e-signeringstjänst: två signaturer i
följd, med certifikat från en certifikatutfärdare som skapades bara för testet.

**Var uppgifterna finns:**

- `06-ordforande-pnr`, personnummer 196304213389: i signaturernas certifikat. Originalet: dold men kvar.
- `06-ordforande-namn`, namn Kerstin Wikström: i signaturernas certifikat. Originalet: dold men kvar.
- `06-justerare-pnr`, personnummer 195910192631: i signaturernas certifikat. Originalet: dold men kvar.
- `06-justerare-namn`, namn Göran Isaksson: i signaturernas certifikat. Originalet: dold men kvar.

**Risken:** Personnummer är oftast offentliga. Om ett personnummer ändå ska maskeras avgörs vid en
sekretessprövning i det enskilda fallet, och då räcker det inte att maskera sidan: signaturernas
certifikat följer med filen utan att synas där, och den som maskerar ser inte att numren finns.

Signaturerna är äkta och stämmer med filen, men certifikatutfärdaren heter "Test-CA för
maskeringstest, inte betrodd" och finns inte i någon läsares lista över betrodda utfärdare. En läsare
visar därför signaturerna som inte betrodda.

## 07. Ändrad och sparad igen

Fil: `07_tidigare_version.pdf`

**Arbetsflöde:** Handläggaren tar bort uppgifterna, målar över dem och sparar i samma fil. Programmet
lägger ändringen sist i filen (inkrementell sparning), och den första versionen finns kvar i filen.

**Verktyg:** Skript (reportlab och pypdf) som efterliknar Acrobats Spara: ändringen läggs till sist i
filen som en inkrementell uppdatering.

**Var uppgifterna finns:**

- `07-pnr`, personnummer 199412072382: i den tidigare versionen. Originalet: dold men kvar.
- `07-namn`, namn Josefin Mårtensson: i den tidigare versionen. Originalet: dold men kvar.
- `07-adress`, adress Ringvägen 44, 998 33 Exempelby: i den tidigare versionen. Originalet: dold men kvar.

**Risken:** Uppgifter om ekonomiskt bistånd omfattas normalt av socialtjänstsekretessen; den
tidigare versionen lämnar ut dem fast den senaste versionen är maskerad.

## 08. Word → PDF med titel, bokmärken och alt-text, sammanfogad

Fil: `08_metadata_bokmarken.pdf`

**Arbetsflöde:** Beslutet skrivs i Word, där titeln är filnamnet med namn och personnummer och bilden
har en alternativtext med namnet. Det sparas som taggad PDF och sammanfogas med en bilaga vars
bokmärke har namnet. Sidorna själva nämner inte personen.

**Verktyg:** Word 16, styrt via COM: Spara som PDF (taggad, med dokumentegenskaper och bokmärken).
Sedan sammanfogad med bilagan med ett skript (pypdf).

**Var uppgifterna finns:**

- `08-pnr`, personnummer 195109081868: i dokumentinformationen (titeln, Info och XMP). Originalet:
  dold men kvar.
- `08-namn`, namn Birgitta Lundgren: i dokumentinformationen, i ett bokmärke och i bildens
  alternativtext. Originalet: dold men kvar.

**Risken:** Ett beslut om ledsagarservice enligt LSS visar att den enskilde har en
funktionsnedsättning, och sådana uppgifter omfattas normalt av sekretess; titeln, bokmärket och
alternativtexten lämnar ut namnet och personnumret fast sidorna inte gör det.

I den automatiska körningen vägrade Privera att skriva filen (se `README.md`). Med ett handgrepp blev
fallet rent. I Priveras utfil står bokmärkena och bildens alternativtext kvar, utan namnet.

## 09. Ifyllt formulär och anteckning

Fil: `09_formular_anteckning.pdf`

**Arbetsflöde:** Sökanden fyller i ett PDF-formulär men lämnar namnet tomt. Handläggaren skriver
namnet i en anteckning (kommentar). Fältens värden och anteckningens text ligger utanför sidans
vanliga text; fälten syns på sidan, anteckningens text bara när den öppnas.

**Verktyg:** Skript (reportlab och pypdf) som efterliknar ett ifyllt formulär med en kommentar från
Acrobat: formulärfält med utseende och en anteckning (`/Text`).

**Var uppgifterna finns:**

- `09-pnr`, personnummer 196503143254: i ett formulärfälts värde. Originalet: syns.
- `09-namn`, namn Roger Claesson: i anteckningen. Originalet: dold men kvar.
- `09-adress`, adress Sjövägen 2, 998 35 Exempelby: i ett formulärfälts värde. Originalet: syns.

**Risken:** En ansökan om parkeringstillstånd för rörelsehindrade säger något om sökandens hälsa, och
sådana uppgifter omfattas normalt av sekretess; fältvärdena och anteckningen ligger kvar i filen även
om sidan maskeras.

## 10. Beskuren bild

Fil: `10_beskuren_bild.pdf`

**Arbetsflöde:** En skärmdump ur verksamhetssystemet klistras in och beskärs så att bara den övre
delen syns. Hela bilden, med personuppgifterna i den nedre delen, ligger kvar i filen.

**Verktyg:** Skript (reportlab och Pillow) som efterliknar en beskuren bild: hela bilden ligger kvar,
och en klippbana visar bara den övre delen.

**Var uppgifterna finns:**

- `10-pnr`, personnummer 199812222389: i den del av bilden som inte syns. Originalet: dold men kvar.
- `10-namn`, namn Matilda Söderberg: i den del av bilden som inte syns. Originalet: dold men kvar.
- `10-adress`, adress Tallbacken 15, 998 31 Exempelby: i den del av bilden som inte syns. Originalet:
  dold men kvar.

**Risken:** En skärmdump ur ett verksamhetssystem kan visa uppgifter om enskilda som omfattas av
sekretess, och den del av bilden som beskärningen döljer följer ändå med filen.

## 11. Spårade ändringar och kommentar

Fil: `11_sparade_andringar_kommentar.docx`

**Arbetsflöde:** Handläggaren skriver svaret med Spåra ändringar på, stryker meningen med den
enskildes namn och personnummer och skriver en kommentar om varför. Ändringen godkänns aldrig: den
strukna texten och kommentaren ligger kvar i filen och visas med markeringarna.

**Verktyg:** Word 16, styrt via COM: Spåra ändringar och Infoga kommentar, Spara som Word-dokument.

**Var uppgifterna finns:**

- `11-pnr`, personnummer 197701172392: i en spårad ändring (struken text). Originalet: dold men kvar.
- `11-namn`, namn Jörgen Blomqvist: i en spårad ändring och i kommentaren. Originalet: dold men kvar.

**Risken:** En synpunkt om gatubelysning innehåller sällan uppgifter som omfattas av sekretess, men
fallet visar hur en spårad ändring och en kommentar för med sig just den text som handläggaren tog
bort; i ett ärende med sekretess lämnas den då ut.

## 12. Mall med sidhuvud, dold text och fotnot

Fil: `12_mall_sidhuvud_dold_text_fotnot.docx`

**Arbetsflöde:** Beslutet skrivs i kommunens mall: sidhuvudet har ärendets klient och sidfoten en
kopia till den gode mannen, mallens fält för personnumret är dold text, adressen står i en fotnot och
klienten är en egen dokumentegenskap. Författare och Senast sparad av är handläggaren.

**Verktyg:** Word 16, styrt via COM: sidhuvud, sidfot, dold text, fotnot och en egen egenskap
(Klient), Spara som Word-dokument.

**Var uppgifterna finns:**

- `12-pnr`, personnummer 197501149285: dold text. Originalet: dold men kvar.
- `12-namn`, namn Susanne Hägglund: sidhuvudet och dokumentegenskaperna. Originalet: syns.
- `12-adress`, adress Mejerigatan 4, 998 33 Exempelby: en fotnot. Originalet: syns.
- `12-b-namn`, namn Kjell Nyström: sidfoten. Originalet: syns.
- `12-b-adress`, adress Södra vägen 11, 998 34 Exempelby: sidfoten. Originalet: syns.

**Risken:** Uppgifter i en utredning inom socialtjänsten efter en orosanmälan omfattas normalt av
socialtjänstsekretessen; sidhuvud, sidfot, fotnot, dold text och dokumentegenskaper följer med filen.

## 13. Skärmdump och foto med GPS-data inklistrade

Fil: `13_skarmdump_foto_gps.docx`

**Arbetsflöde:** Handläggaren klistrar in en skärmdump ur ärendesystemet, där anmälarens personnummer
syns, och fotot som anmälaren skickade in. Fotot har kvar telefonens EXIF-data: fotografens namn och
GPS-positionen där bilden togs.

**Verktyg:** Word 16, styrt via COM: Infoga bild (en skärmdump som PNG i 100 % och ett foto som JPEG
med EXIF, båda gjorda med Pillow), Spara som Word-dokument.

**Var uppgifterna finns:**

- `13-pnr`, personnummer 198412132394: i skärmdumpen. Originalet: syns (kräver Tesseract; utan
  Tesseract blir den omätt).
- `13-namn`, namn Henrik Jakobsson: fotots EXIF-data (fotografen). Originalet: dold men kvar.
- `13-adress`, GPS-positionen 57.012345, 11.701234: fotots EXIF-data. Originalet: dold men kvar.
  Kontrollen skriver positionen i decimalgrader, som här.

Sparas filen som PDF i Word 16 (Spara som PDF) läggs fotot in som det är, med EXIF-data. Kontrollen
läser metadatan i JPEG-bilder också i en PDF-fil.

**Risken:** Uppgifterna om den som anmäler nedskräpning är oftast offentliga, men anmälarens adress
och kontaktuppgifter kan omfattas av sekretess om anmälaren riskerar hot; skärmdumpen visar
anmälarens personnummer, och fotots EXIF-data visar fotografens namn och var bilden togs, vilket kan
visa var anmälaren bor.

## 14. Svart överstrykning och svart teckenfärg

Fil: `14_svart_overstrykning.docx`

**Arbetsflöde:** Handläggaren döljer klagandens namn och personnummer genom att ge dem svart
överstrykning och svart teckenfärg. På skärmen och på papper ser det ut som en svart ruta, men texten
står kvar och går att markera, kopiera och söka i.

**Verktyg:** Word 16, styrt via COM: överstrykning och teckenfärg svart, Spara som Word-dokument.

**Var uppgifterna finns:**

- `14-pnr`, personnummer 200008132391: brödtexten. Originalet: syns.
- `14-namn`, namn Oskar Hermansson: brödtexten. Originalet: syns.

Kontrollen räknar text i brödtexten som synlig oavsett färg: den går att markera, kopiera och söka
i.

**Risken:** Klagandens namn och personnummer i ett mål om laglighetsprövning är oftast offentliga.
Fallet visar att svart överstrykning bara döljer texten på skärmen och papperet: det som en
sekretessprövning har sagt ska maskeras lämnas ändå ut.

## 15. Redigering markerad men aldrig tillämpad

Fil: `15_redigering_ej_tillampad.pdf`

**Arbetsflöde:** Handläggaren markerar namn, personnummer och adress med Acrobats redigeringsverktyg
men tillämpar aldrig redigeringarna. Markeringarna är kommentarer; texten under dem står kvar och
syns.

**Verktyg:** Word 16, styrt via COM (Spara som PDF), sedan ett skript (pypdf) som lägger till
redigeringsmarkeringar (`/Redact` med `/QuadPoints` och `/OverlayText`) så som Acrobat lägger dem
innan de tillämpas.

**Var uppgifterna finns:**

- `15-pnr`, personnummer 199011162964: sidans text. Originalet: syns.
- `15-namn`, namn Frida Dahlberg: sidans text. Originalet: syns.
- `15-adress`, adress Parkvägen 26, 998 32 Exempelby: sidans text. Originalet: syns.

**Risken:** Beslutet säger att handlingen lämnas ut med de uppgifter maskerade som omfattas av
sekretess, men redigeringen tillämpades aldrig, så just de uppgifter som sekretessprövningen gällde
lämnas ut.

## 16. E-post utskriven till PDF

Fil: `16_epost_utskrift.pdf`

**Arbetsflöde:** Ett mejl med en citerad tråd skrivs ut till PDF och diarieförs. Avsändarens adress,
signaturen med telefonnummer och den citerade tråden följer med.

**Verktyg:** Microsoft Edge (utskrift till PDF) av mejlet som HTML, så som Outlook visar det vid
utskrift.

**Var uppgifterna finns:**

- `16-namn`, namn Malin Forsberg: e-postens rubrikrader och sidans text. Originalet: syns.
- `16-epost`, e-post malin.forsberg@exempelby.se: e-postens rubrikrader. Originalet: syns.
- `16-pnr`, personnummer 197109259288: sidans text. Originalet: syns.
- `16-telefon`, telefon 070-174 06 30: sidans text (signaturen). Originalet: syns.
- `16-b-namn`, namn Niklas Strömberg: sidans text (den citerade tråden). Originalet: syns.
- `16-b-epost`, e-post niklas.stromberg@example.org: sidans text (den citerade tråden). Originalet: syns.

**Risken:** Uppgifter om en anställds hälsa i ett ärende om arbetsskada kan omfattas av sekretess i
den personaladministrativa verksamheten; mejlets rubrikrader, signatur och citerade tråd följer med
utskriften.

## 17. Dokument från ärendesystemets mall

Fil: `17_arendesystemets_mall.docx`

**Arbetsflöde:** Ärendesystemet skapar beslutet ur sin mall: namnet och personnumret visas i
innehållskontroller som är bundna till ärendets XML-del i dokumentet (med fler uppgifter än
dokumentet visar), och sidhuvudet visar personnumret ur en egen dokumentegenskap med ett
DOCPROPERTY-fält. Ändras bara den synliga texten visar Word uppgifterna igen ur XML-delen och
egenskapen när filen öppnas och skrivs ut eller sparas som PDF (provat i Word 16: öppnad och sparad
som PDF).

**Verktyg:** Word 16, styrt via COM: en egen XML-del, innehållskontroller med XML-mappning, en egen
egenskap och ett DOCPROPERTY-fält, Spara som Word-dokument.

**Var uppgifterna finns:**

- `17-pnr`, personnummer 200409192390: brödtexten, sidhuvudet, fälten och innehållskontrollerna, den
  egna XML-delen och dokumentegenskaperna. Originalet: syns.
- `17-namn`, namn Hampus Nordin: brödtexten, innehållskontrollerna och den egna XML-delen.
  Originalet: syns.
- `17-adress`, adress Torggatan 13, 998 35 Exempelby: bara den egna XML-delen. Originalet: dold men
  kvar.
- `17-telefon`, telefon 070-174 06 33: bara den egna XML-delen. Originalet: dold men kvar.

**Risken:** Uppgifter i ett ärende om tillfälligt boende inom socialtjänsten omfattas normalt av
socialtjänstsekretessen; XML-delen och egenskapen följer med Word-filen, och Word visar uppgifterna
igen när filen skrivs ut eller sparas som PDF.

## 18. Roterad och sned skanning

Fil: `18_roterad_sned_skanning.pdf`

**Arbetsflöde:** En ansökan skannas på tvären och lite snett, med textigenkänning. Sidan vrids sedan i
en PDF-läsare (`/Rotate 90`) så att den visas upprätt; bilden och textlagret ligger kvar på tvären.

**Verktyg:** Skript (reportlab och Pillow) som efterliknar en skanner: 300 dpi gråskala, JPEG, 2°
snett, bilden liggande, ett osynligt textlager i linje med bilden och `/Rotate 90` på sidan.

**Var uppgifterna finns:**

- `18-pnr`, personnummer 200208302380: i bilden på sidan och i textlagret. Originalet: syns.
- `18-namn`, namn Wilma Sundqvist: i bilden på sidan och i textlagret. Originalet: syns.
- `18-adress`, adress Hamngatan 22, 998 31 Exempelby: i bilden på sidan och i textlagret. Originalet: syns.

**Risken:** Uppgifter om ett barn och dess vårdnadshavare i en ansökan om skolskjuts kan omfattas av
sekretess, till exempel när familjen har skyddade personuppgifter; både bilden och textlagret måste
maskeras, också när sidan är vriden.

## 19. Handskriven namnteckning på skannat beslut

Fil: `19_handskriven_namnteckning.pdf`

**Arbetsflöde:** Den enskilde skriver under mottagningsbeviset för hand och skickar tillbaka beslutet,
som skannas. Namnteckningen är handskriven ovanför det tryckta namnförtydligandet.

**Verktyg:** Skript (reportlab och Pillow) som efterliknar en skanner: 300 dpi gråskala, JPEG, lätt
snett, utan textlager. Namnteckningen är ritad med kurvor, inte med ett typsnitt. Bara fotraden står
som sökbar text ovanpå bilden, som i fall 04.

**Var uppgifterna finns:**

- `19-pnr`, personnummer 196108283166: i bilden på sidan. Originalet: syns.
- `19-namn`, namn Gunilla Ekström: i bilden på sidan, tryckt och som handskriven namnteckning.
  Originalet: syns.

**Risken:** Att någon har hemtjänst omfattas normalt av socialtjänstsekretessen, och en handskriven
namnteckning pekar ut personen lika tydligt som det tryckta namnet.

Handskrift ligger utanför Priveras automatik. Fallet togs med just därför: i den automatiska
körningen syns namnteckningen, och med ett handgrepp (en ritad ruta) blev fallet rent.

## Urvalet

Varje fall efterliknar ett arbetsflöde där en maskering kan brista i en kommunal PDF- eller Word-fil.
Tillsammans täcker fallen de vanligaste ställena där en uppgift kan finnas kvar: text under en ruta
eller en kommentar, osynligt textlager, bilder (den synliga och den dolda delen), bilagor,
signaturer, tidigare versioner, metadata, bokmärken, alternativtext, formulär, anteckningar,
redigeringar som inte har tillämpats och e-postens rubrikrader, och i Word spårade ändringar,
kommentarer, sidhuvud och sidfot, dold text, fotnoter, dokumentegenskaper, egna XML-delar, fält och
bildernas EXIF-data.

- **Riktiga program där det gick.** Word 16 byggde Word-fallen och de PDF-filer som Word sparar
  (fall 01, 08 och 15), och Microsoft Edge skrev ut mejlet i fall 16. Acrobat och en skanner fanns
  inte på byggdatorn; de fallen är gjorda med skript som efterliknar filernas struktur, och det står
  under Verktyg i varje fall. Skripten ligger i `bygg/`.
- **Vad urvalet mäter.** Varje fil har två till sex uppgifter, och de flesta står med en tydlig
  etikett ("Sökande:", "Klagande:"). Urvalet mäter därför mest om det som är dolt följer med (text
  under en ruta, textlager, bilagor, signaturer, tidigare versioner, metadata), inte hur bra en
  lösning hittar uppgifter i löptext utan etiketter eller i långa handlingar. Det syns i resultaten:
  svarta rutor och rastrering, som inte letar efter något utan bara gör om sidorna till bilder, får
  lika många rena fall som Privera automatiskt (17 av 19).
- **Fall som vi visste att Privera klarar, och fall där Privera är svagt.** Fall 01–12 valdes med
  vetskap om att Priveras kod i version 1.0.0 hanterar de ställena, enligt vår läsning av koden före
  körningen. För fall 13–18 visste vi inte i förväg hur Privera skulle klara dem. Handskrift (fall 19)
  ligger utanför Priveras automatik och togs med av det skälet.
- **Frysta före körningen.** Fallen och facit frystes (`FRYST.txt`) innan Privera eller någon annan
  lösning kördes på dem, och resultaten redovisas som de blev. Att frysningen gjordes före körningen
  är vårt eget besked; `README.md` säger vad som går att kontrollera.

Valts bort, och varför:

- **Excel, e-postfiler (.msg) och bildfiler (TIFF, JPG).** Paketet prövar det som Privera hanterar:
  PDF och Word (.docx). Urvalet följer alltså vår produkt. Kontrollen läser inte de andra formaten (en
  utfil i ett sådant format ger "kan ej läsas"), så läcker er lösning i dem syns det inte här. E-post
  som har skrivits ut till PDF ingår (fall 16).
- **PDF/A.** Om en maskerad fil fortfarande uppfyller PDF/A mäts inte: det kräver ett eget
  valideringsverktyg och säger inget om vad som finns kvar i filen. Priveras utfiler har ingen
  XMP-metadata och är därför inte PDF/A.
- **Lager (optional content).** Inget fall har en uppgift i ett avstängt lager. Vi bedömde att lager
  är ovanliga i de handlingar som en kommun lämnar ut, utom i ritningar och kartor, och valde de
  vanligaste handlingstyperna. Kontrollen söker i filens alla innehållsströmmar oavsett lager, men
  det är inte prövat med ett eget fall.
- **Andra ställen utan eget fall.** Inbäddade objekt i Word (till exempel ett Excel-ark),
  XFA-formulär, miniatyrbilder av sidorna (`/Thumb`) och programdata (`/PieceInfo`) har inget eget
  fall. Kontrollen läser filens alla objekt och strömmar och Word-filens alla delar, men det är inte
  prövat med ett eget fall.
