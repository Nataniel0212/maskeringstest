# Facit-formatet (`kontroll/facit.json`)

`facit.json` säger, för varje testfil i `original/`, vilka påhittade uppgifter som har
planterats, var i filen de ligger och vilken text som ska stå kvar efter en maskering.
Filen skrivs av byggskripten i `bygg/` och läses av `kontrollera.py`. Den är UTF-8 utan BOM.

Facit säger var **byggaren** har lagt varje uppgift. Kontrollen letar ändå överallt och
redovisar var den faktiskt hittar uppgiften, så en uppgift som dyker upp någon annanstans
syns också i rapporten.

## Översikt

```
{
  "version": "1.0",
  "fall": {
    "01": {
      "titel": str,
      "fil": "01_<namn>.pdf" | "01_<namn>.docx",
      "arbetsflode": str,
      "verktyg": str,
      "varden": [
        {
          "id": "01-pnr",
          "typ": "personnummer" | "namn" | "adress" | "telefon" | "epost",
          "varde": str,
          "barare": [str, ...],
          "vantat_utfall_original": "SYNS" | "DOLD",
          "synlig_plats": [{"sida": int, "ruta": [x0, y0, x1, y1]}, ...],
          "bild_plats": [{"bild": str, "ruta_px": [x0, y0, x1, y1]}, ...]
        }
      ],
      "ska_sta_kvar": [
        {"id": str, "varde": str, "synlig_plats": [{"sida": int, "ruta": [x0, y0, x1, y1]}, ...]}
      ]
    },
    "02": { ... }
  }
}
```

## Överst

| Fält | Typ | Betydelse |
|---|---|---|
| `version` | sträng | Facit-formatets och fallens version, `"1.0"`. |
| `fall` | objekt | Ett fält per fall, nycklat på fallnumret med två siffror (`"01"` … `"19"`). |

## Per fall

| Fält | Typ | Betydelse |
|---|---|---|
| `titel` | sträng | Kort rubrik, t.ex. "Svart ruta ritad i Word, sparad som PDF". |
| `fil` | sträng | Filnamnet i `original/`. Börjar med fallnumret och ett understreck (`01_…`). Kontrollen knyter utfiler till fallet med det inledande numret. Har en mapp flera filer för samma fall (`01_x.pdf` och `01_x_Redacted.pdf`) kontrolleras alla, och för varje uppgift redovisas det allvarligaste utfallet i någon av dem. |
| `arbetsflode` | sträng | Det verkliga arbetsflöde som fallet efterliknar, med en eller två meningar. |
| `verktyg` | sträng | Hur filen byggdes. Med ett riktigt program (t.ex. "Word 16 via COM, Spara som PDF") eller med ett skript som efterliknar ett program (t.ex. "Skript: reportlab och pypdf, efterliknar en Acrobat-kommentar"). |
| `varden` | lista | De planterade uppgifterna, se nedan. |
| `ska_sta_kvar` | lista | Text som ska finnas kvar efter maskeringen, se nedan. |

## Per planterad uppgift (`varden`)

| Fält | Typ | Betydelse |
|---|---|---|
| `id` | sträng | Unik i hela facit. Byggs av nyckeln i `bygg/varden.py` (`TESTPERSONER`) och typen: `"01-pnr"`, `"01-namn"`, `"06-ordforande-pnr"`, `"12-b-adress"`. Kortformer för typen: `pnr`, `namn`, `adress`, `telefon`, `epost`. Finns samma uppgift på flera ställen är det ändå ett enda värde, med flera bärare och platser. |
| `typ` | sträng | `personnummer`, `namn`, `adress`, `telefon` eller `epost`. Styr vilka skrivsätt kontrollen söker efter. |
| `varde` | sträng | Uppgiften i grundform. **personnummer:** tolv siffror utan skiljetecken (`"195511082660"`); kontrollen söker också 10 siffror, med bindestreck, plus, blanksteg m.m. **namn:** `"Förnamn Efternamn"` (`"Margareta Hedlund"`); kontrollen söker också efternamnet (med genitiv-s och i versaler) och förnamnet ensamt (räknas som delvis kvar). **adress, telefon, epost:** så som uppgiften står i filen. |
| `barare` | lista med strängar | Var byggaren har lagt uppgiften, ur listan nedan. Minst en. |
| `vantat_utfall_original` | `"SYNS"` eller `"DOLD"` | Det utfall kontrollen ska ge för värdet när den körs på originalfilen (den positiva kontrollen). Se nedan. |
| `synlig_plats` | lista | Var på en PDF-sida uppgiften står, i text eller i en bild, oavsett om den syns i originalet eller täcks av något (fall 01: under den svarta rutan). Tom lista om uppgiften inte har någon plats på en sida (bara i bärare som bilagor, signaturer och metadata) och för Word-filer. |
| `bild_plats` | lista | Var uppgiften är ritad i en bild. Tom lista om uppgiften inte är ritad i en bild. |

### `synlig_plats`

- `sida`: sidans index, **första sidan = 0** (som i pypdf och pypdfium2).
- `ruta`: `[x0, y0, x1, y1]` i PDF-punkter (1/72 tum), med `x0 < x1` och `y0 < y1`. Koordinaterna
  gäller sidans **orotarade** koordinatsystem (före `/Rotate`), med origo nere till vänster, alltså
  samma system som sidans innehåll och MediaBox. Byggskripten ger alla sidor en MediaBox som börjar
  i (0, 0). En sida som är roterad (fall 18) eller beskuren med CropBox (fall 10) har alltså
  koordinater i det orörda MediaBox-systemet, inte i det som visas på skärmen.
- Rutan omsluter uppgiftens glyfer med **högst 1 pt marginal** åt varje håll. Där en form täcker
  uppgiften i filen (fall 01: den svarta rutan) ligger rutan dessutom **helt inuti den täckande
  formen**, så att en täckt uppgift ger en enfärgad yta. Kontrollen renderar just den ytan i
  originalet och i utfilen och avgör geometriskt om uppgiften syns (oförändrad), är täckt
  (enfärgad yta, eller en yta utanför det som visas i utfilen), är ändrad (något annat står där,
  t.ex. en etikett, eller bara en del av uppgiften) eller inte går att avgöra (annat sidantal, annan
  sidstorlek eller rotation).
- En yta utanför originalets CropBox prövas där utfilen visar den. Där kan uppgiften inte bli
  "syns" av jämförelsen, eftersom originalet inte visar något där att jämföra med: visar utfilen
  uppgiften där blir den "dold men kvar" när bilddata finns kvar (också med Tesseract), och annars
  omätt utan Tesseract (med Tesseract läses sidan). Det är ett underbetyg: "dold men kvar" i stället
  för "syns".
- Ligger ytan också utanför utfilens CropBox, och en bild ligger över den eller sidan saknar text,
  renderas båda filerna utan CropBox: ser ytan ut som i originalet är uppgiften dold men kvar, annars
  omätt, också med Tesseract, som bara läser det som visas (och bildpunkterna under ytan, se nästa
  punkt). Undantaget är när bilden med uppgiften finns kvar i utfilen med just den delen ändrad
  (bild_plats) och är den enda bilden över ytan: då är uppgiften borta.
- Där en bild i utfilen ligger över ytan (också i en anteckning) läses bildens egna bildpunkter, så
  att det som är ritat över bilden inte döljer dem. Tesseract läser både hela bilden (där en flyttad
  eller skalad kopia har uppgiften bredvid ytan) och utsnittet vid ytan, förstorat (en mörk kant eller
  ram i bilden hindrar att hela bilden förstoras), båda som bildpunkterna är lagrade och vända så som
  sidan visar dem, och utsnittet också i de tre andra kvarts varven (se begränsningen med Tesseract):
  hittas uppgiften där men inte på sidan är den dold men kvar (`bilddata:sida N`). Utan Tesseract
  jämförs bildens bildpunkter vid ytan, räknade med bildens matris och vända som sidan visar dem (lutar
  bilden mer än 10° jämförs de som de är lagrade), med det som sidan visar där: är de lika avgör
  prövningen av ytan ovan. Är något ritat över bilden, eller visas ytan inte, är bilden avgjord bara
  när den har samma form som originalets bild med uppgiften (bild_plats) och delen är ändrad; annars
  blir uppgiften omätt.
- Med Tesseract läses dessutom bilderna i filen, hela, som de är lagrade och en gång per
  bildinnehåll: varje bildobjekt (`/Subtype /Image`), på alla sidor, i formulär-XObjekt, i
  anteckningarnas utseende oavsett flaggor (också Hidden och NoView, som inte ritas), i tidigare
  versioner och bilder som inte står på någon sida, och inline-bilder (BI … EI) i sidornas eget
  innehåll. Undantagen står under begränsningen med Tesseract. Hittas uppgiften i en bild men inte på
  sidan är den dold men kvar (`bilddata:fil`), också när texten har en del av den. En synlig kopia som
  är kraftigt nedskalad (text runt 2 pt) läser Tesseract inte på sidan, som läses i 300 dpi, men i
  bildens egna bildpunkter: den redovisas då som dold men kvar i stället för syns.
- Begränsning utan Tesseract: en bild som inte ligger över ytan läses inte. En kopia av sidan i en
  bild bredvid platsen (en nedskalad skanning med en ruta över uppgiften, på en sida som i övrigt
  ligger rätt), i en anteckning med flaggan Hidden eller i en bild som inte står på någon sida kan
  därför ge rent för ett textvärde. Ett bildvärde söks ändå i varje bild med samma form (`bild_plats`).
- Begränsning med Tesseract: Tesseract läser text på tvären, upp och ned eller spegelvänd dåligt. En
  bild över ytan läses därför också vänd så som sidan visar den: efter sidans `/Rotate` och bildens
  matris, till närmaste kvarts varv, och speglad om matrisen speglar. Utsnittet vid ytan läses dessutom
  i alla fyra kvarts varv, för en sida som själv visar texten på tvären eller upp och ned; hela bilden
  läses bara som den är lagrad och som sidan visar den, så en kopia på tvären någon annanstans i bilden
  kan ge rent. En lutning på några grader läser Tesseract ändå. Lutar bilden mer än 10° går riktningen
  inte att avgöra, och hittar Tesseract inte uppgiften blir den omätt, utom när bilden har samma form
  som originalets bild med uppgiften (bild_plats): då räknas delen som ändrad, och uppgiften kan bli
  rent.
  Bilderna i filen (läsningen ovan) läses bara som de är lagrade: en bild som är roterad eller speglad
  på sidan, eller som själv har texten på tvären, och inte ligger över ytan kan ge rent också med
  Tesseract. Den läsningen når inte heller inline-bilder (BI … EI) i en anteckning (en stämpel) eller
  i ett formulär-XObjekt, bilder i en bifogad PDF (bilagan läses bara som text) eller bilder som pypdf
  inte avkodar rätt: JBIG2 avkodas inte, och en bild med 16 bitar per färg avkodas fel. En sådan bild
  läses bara där den ligger över ytan (pdfium avkodar den där) eller så som sidan visar den. Text i en
  bild med versaler på högst ungefär 5 bildpunkter (11 pt i 50 dpi) läser Tesseract inte säkert.
- En bild i en anteckning (en stämpel, en knapp i ett formulär) räknas som en bild över sin egen yta:
  bildens enhetskvadrat genom bildens matris på sidan (i anteckningens utseende), inte anteckningens
  `/Rect`. Det gäller också med flaggan Invisible, som läsare inte bryr sig om för kända
  anteckningstyper och som pdfium ritar; en anteckning med flaggan Hidden ritas inte och räknas inte
  som en bild på sidan (med Tesseract läses dess bild ändå, se ovan).
  Sidan läses alltid med Tesseract, för stämpeln kan visa en kopia av vad som helst; utan Tesseract
  blir en uppgift som inte hittas omätt.
- På en sida utan text i utfilen (rastrerad), eller där en bild i utfilen ligger över platsen (också
  på en sida med lite text: en fotrad, en stämpel, ett OCR-lager), avgör bara bildpunkterna, och
  sidan eller bilden kan ligga snett eller vara skalad. Där räknas uppgiften som täckt bara när minst
  hälften av platserna för text som ska stå kvar på samma sida (`ska_sta_kvar`) ser ut som i
  originalet, och ytan är en mörk ruta eller var enfärgad eller dold redan i originalet (under en
  ruta eller kommentar, utanför en klippbana eller CropBox). En vit yta där originalet visade
  uppgiften, en ändrad yta och en sida som inte ligger rätt går inte att avgöra: utan Tesseract blir
  uppgiften omätt.
- På en sida med en bild som inte ligger över platsen (en logga, en nedskalad skanning bredvid)
  gäller en täckt eller ändrad yta bara när platserna för text som ska stå kvar ligger rätt; annars
  blir uppgiften omätt utan Tesseract.
- Facit har därför minst två `ska_sta_kvar`-platser på **varje** sida som har en uppgifts
  `synlig_plats`. Utan dem blir uppgiften omätt utan Tesseract när sidan i utfilen har en bild
  eller saknar text.
- Begränsningar utan Tesseract: en mörk ruta på originalets plats, eller en enfärgad yta där
  originalet hade en ruta, räknas som täckt, också om raden med uppgiften har flyttats på en sida som
  i övrigt ligger rätt. En bild med samma mått som originalets bild med uppgiften (bild_plats), men
  vänd ett halvt varv eller speglad, räknas som ändrad vid ytan när något är ritat över den, och kan
  då ge rent (med Tesseract läses bilden, och uppgiften blir dold men kvar). En bild i ett
  formulär-XObjekt räknas som om den låg över hela formulärets yta: ligger sidans innehåll i ett
  formulär (som vid flera sidor per ark eller vissa skrivare) prövas varje plats strikt. Det kan ge
  omätt, aldrig falskt rent. Med Tesseract läses sidan, och uppgiften hittas där den står.
- Är sidan en utskrift, en skanning eller en rastrerad kopia som är flyttad, skalad till en annan
  sidstorlek eller vriden ett kvarts varv, letas ytan upp där sidan har hamnat: sidorna passas ihop i
  25 dpi (skalan 1 och de skalor som sidstorlekarna ger, flyttade upp till 40 punkter utöver
  skillnaden i storlek, och vridna ett kvarts varv när utfilens sida ligger åt andra hållet), och ser
  ytan ut som originalets där är uppgiften synlig (`pixlar:sida N`). Det som anteckningar ritar
  räknas inte där, eftersom anteckningar inte alltid flyttas med innehållet. Har sidan bara en annan
  storlek och innehållet ligger kvar (en annan MediaBox) jämförs ytan på samma ställe i innehållet.
  Begränsning: en sida som är skalad inom samma sidstorlek (anpassad till sidan, till exempel 97 %),
  sträckt olika mycket på bredden och på höjden, eller i mycket låg upplösning (runt 60 dpi) passas
  inte alltid. Utan Tesseract blir uppgiften då omätt, och med Tesseract läses sidan; en synlig
  uppgift kan då redovisas som dold men kvar eller delvis kvar (ett underbetyg).
- Syns ytan inte, och finns det ett PDF-original, lyfts det som täcker den i minnet: varje objekt på
  sidans översta nivå som inte är text och täcker hela platsen, och varje bana av bara rutor
  (rektanglar med sidorna längs sidans axlar, var och en minst halva platsens höjd bred) som skär
  platsen och täcker dess höjd, tas bort, och sidan ritas utan anteckningar och formulärfält, i
  utfilen och i originalet. Låg något över platsen i utfilen (ett objekt som togs bort, eller en
  anteckning eller ett formulärfält, som en svart rektangelkommentar) och visar båda samma sak där, är
  uppgiften dold men kvar under det (`under_ruta:sida N`), också när den inte går att läsa ut som
  text: text gjord till kurvor, eller text med en trasig teckentabell (ToUnicode). Så lyfts också två
  rutor över samma uppgift och en ruta per ord. En bokstav gjord till kurvor är ingen sådan ruta, också
  när den bara har raka linjer (L, E, 4, eller bågarna rätade till linjer), och lyfts inte.
  Begränsningar: utan PDF-original (egna sökord, och en PDF-utfil i ett Word-fall) lyfts ingenting,
  så text som har gjorts till kurvor under en ruta (till exempel när filen skrivs ut till PDF efter
  de svarta rutorna) kan ge ren: med Tesseract med anteckningen när sidan saknar annan text, och utan
  anteckning när bara raderna med uppgiften är kurvor och resten av sidan vanlig text. Med ett
  PDF-original (facit-läget för PDF-fallen) blir samma fil dold men kvar. En ruta inuti ett
  formulär-XObjekt lyfts inte, och inte heller en ruta med bågar (rundade hörn) som bara täcker en del
  av platsen eller en ruta per tecken (smalare än halva platsens höjd). Text gjord till kurvor i en
  enda bana som själv täcker hela platsen (all text på sidan i en bana) tas bort ihop med rutan, och uppgiften kan då bli ren. Ser det som ligger under inte ut som
  originalet där (kurvor som ritas märkbart fetare eller tunnare än originalets text) är uppgiften inte
  dold men kvar, och den kan bli ren. Lyftet är prövat med egna kurvor (bildpunktsrader ritade som
  rutor) och med typsnittets egna glyfer ritade som kurvor, inte med ett verktyg som gör text till
  konturer. Åt andra hållet kan en ruta per ord över text som går att läsa ut ge syns fast varje ord
  är täckt (ett överbetyg).
- En sida vars text inte går att lita på prövas som en sida utan text: med facit när ingen av
  texterna som ska stå kvar på sidan finns i sidans text, och alltid när texten är skräp (färre än 8
  olika bokstäver och siffror, eller mer än en tredjedel tecken som varken är ASCII eller vanliga i
  svensk text), som med en trasig teckentabell. Utan Tesseract blir en uppgift som inte hittas då
  omätt, och med Tesseract läses sidan; med egna sökord (`--varden`, inget original) blir den omätt
  också när Tesseract inte hittar den. En sida på ett språk med ett annat alfabet räknas också så
  (omätt i stället för rent). En sida med en bild räknas inte: där kan texten stå i bilden, och den
  prövas redan strikt. Utan original (med egna sökord, och med facit när originalet är ett
  Word-dokument och utfilen en PDF) prövas också en sida utan facits text: med Tesseract, på en sida
  utan bilder, är den opålitlig när färre än fyra femtedelar av orden som Tesseract läser där (minst
  fem ord med minst fyra bokstäver) finns i sidans text; annars, och utan Tesseract, när sidan har
  minst 20 ord och färre än 30 % vokaler bland bokstäverna (en tabell förskjuten ett steg ger 23–27 %,
  svensk text 34–37 %). Begränsning utan Tesseract: en trasig teckentabell som bara byter några
  tecken ("Fsida Dahlbesg") ger text med vanliga vokaler, och en uppgift som syns kan då bli ren.
- Räcker bildpunkterna inte för att avgöra ytan (sidan går inte att jämföra med originalet, ligger
  inte rätt, eller visar något annat på en skannad sida, som en etikett) och Tesseract inte hittar
  uppgiften, blir den ren med anteckningen att rent bara bygger på att Tesseract inte hittade den
  (Tesseract läser det som syns: text eller kurvor under en ruta ser den inte), och sammanfattningen
  visar fallet som `rent*`. Utan original (egna sökord, eller en PDF-utfil i ett Word-fall) får rent
  samma anteckning när filen har sidor med bilder eller utan text, som bara Tesseract har läst. I
  Tesseracts text räknas inte prickar, ringar, accenter, tankstreck och blanksteg, men Tesseract kan
  läsa fel på andra sätt (O för 0, l för 1, en rad som tappas bredvid en ram), och då kan en uppgift
  som syns bli ren.
- Text som finns kvar under en etikett (t.ex. "Person A" i en vit ruta) räknas som synlig:
  kontrollen skiljer inte etiketten från texten under den.
- Står uppgiften på flera ställen på sidorna får den en post per ställe.

### `bild_plats`

- `bild`: vilken bild uppgiften är ritad i.
  - **PDF:** `"<sida>:<namn>"`, där `sida` är sidindex (första sidan = 0) och `namn` är bildens
    XObject-namn i sidans `/Resources`, utan snedstreck. Exempel: `"0:Im0"`.
  - **Word:** delens namn i docx-paketet. Exempel: `"word/media/image1.png"`.
- `ruta_px`: `[x0, y0, x1, y1]` i bildens egna bildpunkter, i hela bilden så som den är lagrad i
  filen (före beskärning, klippbana eller skalning på sidan). Origo **uppe** till vänster, x åt höger
  och y nedåt. `x1` och `y1` är exklusiva, så rutan kan ges direkt till Pillows `Image.crop`.

Ett värde som är ritat i en bild som står på en PDF-sida (skannade sidor i fall 03, 04, 18 och 19,
skärmdumpen i fall 10) har **både** `bild_plats` (i bildens bildpunkter) och `synlig_plats` (där
den delen av bilden hamnar på sidan). I fall 10 ligger uppgiften i en del av bilden som inte visas;
dess `synlig_plats` är då där den delen skulle ha stått, utanför CropBox eller klippbanan. Bilder
i Word (fall 13) står inte på någon PDF-sida och har bara `bild_plats`.

Kontrollen klassar bildvärden så här: bilddata kvar i utfilen och rutan på sidan synlig → syns;
bilddata kvar men rutan täckt eller oklar → dold men kvar; bilddata borta och ingen textträff →
rent, utom när rutan inte går att avgöra (se `synlig_plats` ovan) och Tesseract saknas, eller när
en bild i utfilen inte går att avkoda (t.ex. JBIG2; kontrollen kör aldrig programmet jbig2dec),
eller när ytan ligger utanför utfilens CropBox och inte går att avgöra, eller när något är ritat
över en bild på ytan och Tesseract saknas (se ovan): då omätt. Bilddata söks i bilderna i filen,
med samma urval och undantag som läsningen med Tesseract ovan (också i tidigare versioner och i
bilder som står direkt i sidans innehåll). Hela ordningen står i
`klassa_pdf` i `kontrollera.py`.

I Word räknas varje del av paketet som inte är XML (också en del med ett `.xml`-namn som inte går
att tolka) som en möjlig bild, och den läses också som text (`word:ovrigt:<del>`). En uppgift som
inte hittas blir omätt när en del inte är läst av Tesseract: ett bildvärde (och med `--varden` varje
sökord) när någon del inte är läst, ett textvärde när en bild inte är läst (texten kan ha gjorts om
till en bild). Utan Tesseract säger anteckningen `--tesseract` bara när en oläst del är en bild som
går att rita; en del som inte går att öppna som bild (ett inbäddat typsnitt, ett makro) eller en bild där Tesseract
gav fel ger omätt också med Tesseract. En del som Pillow känner igen som bild räknas som en bild
också när den inte går att rita: EMF- och WMF-bilder ritas bara i Windows, och på andra system är de
olästa bilder, så att både bildvärden och textvärden blir omätta, aldrig rena. Det gäller också en
trasig bild. Anteckningen säger då att bilden inte går att rita, inte `--tesseract`.

Varje del som inte är XML läses också som en inbäddad fil, var den än ligger i paketet: en PDF- eller
zip-fil (docx, xlsx), också inuti ett OLE-paket (Infoga, Objekt), i upp till 5 led, som bilagor i PDF.
Innehåll som Word fogar in när dokumentet öppnas (altChunk-delar: ett Word-dokument, HTML, MHT eller
RTF) läses efter sitt format och räknas som synlig text (`word:altchunk:<del>`). Det som Word inte
visar i en sådan del (attribut som en `mailto`-länk eller `alt`, `meta`-fält och kommentarer i HTML och
MHT) läses som rå text och är dolt (`word:ovrigt:<del>`). Går en sådan del,
eller en inbäddad PDF- eller zip-fil, inte att läsa, blir en uppgift som inte hittas omätt.

### `vantat_utfall_original`

Den positiva kontrollen kör `kontrollera.py` på `original/` och jämför med det här fältet; rapportens
sammanfattning säger hur många uppgifter i originalen som har det utfall som facit säger och skriver
ut varje avvikelse (`positiv_kontroll` i `rapport.json`). Det
gäller hela värdet (det allvarligaste utfallet över alla bärare):

- `"SYNS"`: uppgiften syns när filen öppnas, på någon `synlig_plats` på sidan eller i Word i
  synlig brödtext, sidhuvud, sidfot eller fotnot. För Word gäller: texten står i brödtext,
  sidhuvud, sidfot eller fotnot utan `w:del` och utan `w:vanish`, **oavsett teckenfärg och
  överstrykning**. Fall 14 (svart text med svart överstrykning) har därför `"SYNS"`: texten går
  att markera, kopiera och söka i. En vattenstämpel (VML) i sidhuvudet räknas som synlig. Bildvärden
  i Word räknas som synliga när Tesseract läser dem, också i en miniatyr eller en bild som dokumentet
  inte visar (ett överbetyg, aldrig ett falskt rent); utan Tesseract blir de omätta. Underbetyg
  (dold men kvar i stället för syns, aldrig rent): text som bara finns ihopskriven i `word:ovrigt`
  (en formel, eller en uppgift delad mellan synlig och dold eller borttagen text), och text i
  SmartArt (`word/diagrams/`), diagram (`word/charts/`) och former (DrawingML), som syns i Word men
  läses som `word:ovrigt`.
- `"DOLD"`: uppgiften finns i filen men syns inte, t.ex. bara i bilagor, signaturer, tidigare
  versioner, metadata, anteckningar, spårade ändringar, dold text, customXml eller fältkoder, eller
  under en ritad ruta som täcker den.

### Bärare (`barare`)

| Bärare | Var uppgiften ligger |
|---|---|
| `textlager` | Text på en PDF-sida som går att markera och söka i, även ett osynligt textlager från textigenkänning. |
| `under_ruta` | Text som finns kvar på sidan under en ritad ruta eller form. |
| `kommentar` | En anteckning eller kommentar i PDF-filen: texten (`/Contents`, `/RC`), författaren (`/T`), popup, och `/Redact`-markeringar med `/OverlayText`. |
| `bilaga` | En inbäddad fil (`/EmbeddedFiles` eller en `/FileAttachment`-anteckning). En PDF- eller zip-fil i bilagan, också inuti något annat (ett OLE-paket), läses i upp till 5 led; zlib-strömmar i en fil av okänt format blåses upp. En bilaga i fler led, eller en som inte går att öppna (lösenord, trasig), gör att en uppgift som inte hittas blir omätt. |
| `signatur` | En digital signatur: certifikatens innehåll (t.ex. `serialNumber`) i signaturfältets `/Contents`. |
| `tidigare_version` | En tidigare version av filen som finns kvar före en senare inkrementell uppdatering (före sista `%%EOF`). |
| `metadata` | Dokumentinformation (`/Info`: titel, författare, ämne, nyckelord) och XMP. |
| `bokmarke` | Ett bokmärke (`/Outlines`). |
| `alt_text` | Alternativtext: `/Alt`, `/ActualText` och `/E` i PDF; `descr` och `title` på bilder i Word. |
| `formular` | Ett formulärfälts värde, standardvärde eller verktygstips (`/V`, `/DV`, `/TU`). |
| `bild_pixlar` | Uppgiften är ritad i en bild, i den del som syns. |
| `bild_dold_del` | Uppgiften är ritad i en del av en bild som inte syns (utanför CropBox eller klippbana). |
| `word_brodtext` | Synlig text i Word-dokumentets brödtext (`word/document.xml`). |
| `word_sparad_andring` | En spårad ändring: borttagen eller flyttad text (`w:delText`, `w:moveFrom`). |
| `word_kommentar` | En Word-kommentar (`word/comments*.xml`) eller dess författare (`word/people.xml`). |
| `word_sidhuvud` | Sidhuvud eller sidfot (`word/header*.xml`, `word/footer*.xml`). |
| `word_dold_text` | Text formaterad som dold (`w:vanish`). |
| `word_fotnot` | Fotnot eller slutnot (`word/footnotes.xml`, `word/endnotes.xml`). |
| `word_egenskaper` | Dokumentegenskaper (`docProps/core.xml`, `app.xml`, `custom.xml`), t.ex. författare och egna egenskaper. |
| `word_customxml` | Egna XML-delar (`customXml/item*.xml`), t.ex. från ett ärendesystem. |
| `word_falt` | Fältkoder (`w:instrText`, `w:fldSimple`), fältens resultat (t.ex. ett `DOCPROPERTY`-fält som visar en egen egenskap) och innehållskontroller med databindning. |
| `exif` | Metadata i en bild, i Word och i PDF: EXIF (t.ex. `Artist`), GPS-positionen (kontrollen skriver den också i decimalgrader, `"57.012345, 11.701234"`), XMP och IPTC. I PDF läses JPEG-bilder (`/DCTDecode`, som Words "Spara som PDF" lägger in med fotots EXIF) och JPEG 2000-bilder (`/JPXDecode`: rutorna före bilddatan som text, så GPS-positionen hittas där bara om den står som text), inte inline-bilder (BI … EI). En JPEG- eller JPEG 2000-bild som inte går att öppna gör en uppgift som inte hittas omätt. |
| `epost_rubrik` | E-postens rubrikrader (Från, Till, Kopia) i ett mejl som skrivits ut till PDF. |
| `ovrigt` | Det som bara kontrollens breda sökning hittar: i PDF strängar i filens objekt och avkomprimerade strömmar (platserna `objekt` och `strom`; en innehållsström som ingen sida visar läses med filens egna typsnitt, och saknas typsnitten blir en uppgift som inte hittas omätt), i Word attribut, varje dels text ihopskriven, delar utan egen bärare och varje del som inte är XML (också bilder) som text (`word:ovrigt:<del>`, t.ex. dokumentvariabler i `word/settings.xml` och länkmål i `.rels`). Används inte i facit för något fall; kontrollen redovisar det. |
| `filnamn` | Utfilens namn. Används inte i facit; kontrollen redovisar det. |

Kontrollens platser i rapporten översätts till orden ovan med `barare_ord` i `kontrollera.py`:
`text:sida N` → `textlager`, `pixlar:sida N` och `ocr:sida N` → `bild_pixlar`, `bilddata:sida N` och
`bilddata:fil` (en bild någonstans i filen) → `bild_dold_del`, `version:N` → `tidigare_version`,
`metadata:info` och `metadata:xmp` → `metadata`, `bilaga:<namn>` och `word:inbaddat:<del>` → `bilaga`,
`word:bild:<del>` och `word:ej_ritad:<del>` (en markering utan text) → `bild_pixlar`,
`word:exif:<del>` och `exif` (en bild i en PDF) → `exif`, `word:alt_text` → `alt_text`, övriga `word:<x>` → `word_<x>`. `textlager`
täcker också `under_ruta` och `epost_rubrik`: om texten är täckt avgör synligheten, inte platsen.
`under_ruta:sida N` (det som ligger under en ruta när det inte går att läsa ut som text) → `under_ruta`,
och `word:altchunk:<del>` → `word_brodtext`.

## Text som ska stå kvar (`ska_sta_kvar`)

Används för att mäta övermaskering. Per fall finns diarienumret (`KS 2026/<nn>`), beslutstexten,
kommunens namn ("Exempelby kommun") och handläggarens namn, ur `SKA_STA_KVAR` i `bygg/varden.py`.
Prickar, ringar och accenter räknas inte när kontrollen letar efter texten: Tesseract tappar dem
ofta i en rastrerad sida ("åtgärd" blir "atgard"), och texten är ändå inte borta.

| Fält | Typ | Betydelse |
|---|---|---|
| `id` | sträng | Unik i hela facit: `"<fall>-dnr"`, `"<fall>-beslut"`, `"<fall>-kommun"`, `"<fall>-handlaggare"`. |
| `varde` | sträng | Texten så som den står i filen. |
| `synlig_plats` | lista | Som för uppgifterna ovan. Tom för Word-filer. Platserna visar också om en sida med en bild, eller en rastrerad sida, ligger där originalets låg (se `synlig_plats` ovan), så varje sida med en uppgifts `synlig_plats` har minst två platser för text som ska stå kvar. |

## Exempel

Ett förkortat exempel (koordinaterna är påhittade för exemplet; de riktiga står i `facit.json`):

```json
{
  "version": "1.0",
  "fall": {
    "01": {
      "titel": "Svart ruta ritad i Word, sparad som PDF",
      "fil": "01_svart_ruta_word.pdf",
      "arbetsflode": "Handläggaren ritar en svart rektangel över uppgifterna i Word och sparar som PDF.",
      "verktyg": "Word 16 via COM, Spara som PDF",
      "varden": [
        {
          "id": "01-pnr",
          "typ": "personnummer",
          "varde": "195511082660",
          "barare": ["textlager", "under_ruta"],
          "vantat_utfall_original": "DOLD",
          "synlig_plats": [{"sida": 0, "ruta": [180.5, 640.2, 262.0, 652.8]}],
          "bild_plats": []
        }
      ],
      "ska_sta_kvar": [
        {"id": "01-dnr", "varde": "KS 2026/41", "synlig_plats": [{"sida": 0, "ruta": [72.0, 760.1, 131.4, 771.3]}]}
      ]
    }
  }
}
```
