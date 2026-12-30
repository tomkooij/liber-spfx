# Testplan liber-spfx

Doel: aantonen dat de zes SPFx-webonderdelen de geblokkeerde CEWP-scripts van Liber volledig vervangen, vóórdat ze op de 1641 klassieke pagina's (1 root, 37 vakken, 297 domeinen, 1306 modules) worden geplaatst.

Het plan heeft zes lagen. Hoe lager de laag, hoe sneller, veiliger en beter te herhalen de test. De hogere lagen zijn trager en raken de echte omgeving.

| Laag | Wat | Waar | Raakt live Liber? | Automatisch? |
|---|---|---|---|---|
| 1 | Unittests van pure functies | lokaal, Jest | nee | ja (`npm run build`) |
| 2 | Componenttests tegen een **mock-Liber** | lokaal, Jest + jsdom | nee | ja |
| 3 | Leestests in de hosted workbench | echte Liber | alleen lezen | handmatig, deels met Playwright |
| 4 | Schrijftests in een afgeschermd testvak | echte Liber, testvak | ja, alleen het testvak | handmatig |
| 5 | Pakkettest (`.sppkg`) op klassieke pagina's | app-catalogus (dev-tenant of Liber) | nee / alleen testvak | handmatig |
| 6 | Pilot en uitrol | echte Liber | ja | PnP-script |

---

## 0. Stand van zaken (15 december 2026)

| Webonderdeel | Build | Gezien met echte data | Schrijfacties getest |
|---|---|---|---|
| Liber – Compendium / Opdrachten / Toetsen | ✅ | ✅ "de lijsten worden gevuld" (modulepagina) | n.v.t. |
| Liber – Links | ✅ | ❓ niet apart bevestigd | n.v.t. |
| Liber – Editor Tools (module) | ✅ | ❓ | ❌ hernoemen en verwijderen nooit uitgevoerd |
| Liber – Domeinen / Modules | ✅ | ❌ | ❌ domein/module toevoegen, domein hernoemen |
| Liber – Mijn modules / Mijn vakken | ✅ | ❌ | ❌ ontvolgen |
| Liber – Alle vakken | ✅ | ❌ | ❌ volgen, vak toevoegen |

Ook nog nooit getest:
- Het `.sppkg`-pakket zelf: installeren, de webonderdelen op een **klassieke** pagina zetten, en hoe ze daar samengaan met de Liber-stylesheet en de Liber-masterpagina.
- Gedrag voor een **leerling** (alleen leesrechten). Tot nu toe is alles als site-eigenaar bekeken.
- Andere browsers en apparaten (iPad, Mac, telefoon) en de `ms-word:`-links daarop.
- Het PnP-plaatsingsscript tegen SharePoint (de logica is offline getest).

**Laag 1 en 2 zijn gebouwd** (15 december 2026): 80 tests in Jest, die draaien bij `npm test`, `npm run build` en in GitHub Actions.
Daarbij is één echte fout gevonden en opgelost: een `#` of `%` in een bestandsnaam gaf een kapotte link (`encodeURI` codeert `#` niet).
De test met de volledige dump vond verder geen verschillen in de 1306 modules.

---

## 1. Laag 1 – Unittests (offline, Jest)

Jest en `jest-environment-jsdom` zitten al in de SPFx-rig (`@rushstack/heft-jest-plugin`). Er hoeft niets geïnstalleerd te worden. Tests komen in `src/**/*.test.ts` en draaien bij elke `npm run build`.

| Functie | Bestand | Testgevallen |
|---|---|---|
| `naturalCompare` | `common/liberApi.ts` | `C1 < C2 < C10`; `les 9 < les 10`; hoofdletters gelijk; accenten (`één`); lege string |
| `displayName` | `common/liberApi.ts` | `a.docx → a`; `a.b.pdf → a.b`; `.verborgen` blijft; geen extensie |
| `getFileLinks` | `common/fileLinks.ts` | docx/xlsx/pptx → `?web=1` + `ms-word:ofe\|u\|…`; pdf → nieuw tabblad; aspx → één link; spaties en `#`/`%` in namen goed gecodeerd |
| `liberDepthOfUrl` | `common/liberApi.ts` | vak = 1, module = 3; slash aan het eind; ge-encode URL (`%20`); andere sitecollectie → -1; andere hoofdletters |
| `getLiberLevel` | `common/liberApi.ts` | root 0, vak 1, domein 2, module 3 |
| URL-segment van `createSubweb` | `common/liberApi.ts` | `"C1 Dynamica!" → C1Dynamica`; alleen leestekens → fout; accenten worden weggelaten (`Économie → conomie`, gedrag van het origineel – **beslissen of dat zo moet blijven**) |
| `buildTree` | `liberSubsites/components/StudyGuideTree.tsx` | mappen vóór bestanden; geneste mappen; natuurlijke sortering; leeg |

Gedaan: `buildTree`, `toUrlSegment` en `mapLimited` zijn geëxporteerd en hebben eigen tests.

Klaar als: alle gevallen groen zijn en `npm run build` faalt zodra er één rood wordt.

---

## 2. Laag 2 – Componenttests met een mock-Liber (offline)

**Ja, een mock-Liber kan.** De webonderdelen praten alleen via `context.spHttpClient` en `context.pageContext` met SharePoint. Die twee kun je in een test vervangen door een nep-versie die antwoordt uit `../liber-data.json`. Dat is een volledige dump (14 december 2026) van alle 37 vakken met domeinen, modules, bibliotheken, bestanden en links.

De lokale SPFx-workbench bestaat sinds SPFx 1.13 niet meer. Daarom is een mock-Liber in Jest de praktische weg. Je hebt er geen tenant, inlog of netwerk voor nodig.

### 2.1 Bouwstenen

Gebouwd zoals hieronder beschreven; de bestanden staan in `src/test/`.

1. **`src/test/fixtures/liberMini.ts`**: een kleine, met de hand gekozen uitsnede van `liber-data.json`. Bijvoorbeeld 2 vakken, 3 domeinen en 6 modules, met de lastige gevallen:
   - Natuurkunde/Onderbouw/Licht (Documenten en links);
   - Biologie/…/DNARNAeneiwitsynthese (veel Paginas en insluitdocumenten);
   - een domein waarvan de module dezelfde naam heeft (`C1Dynamica/C1Dynamica`);
   - een lege module (`AVaardigheden/Testmodule1`);
   - een vak met Vakinhoud in geneste mappen;
   - "Zoeken" als subsite van de root.
2. **`src/test/mockLiber.ts`**: een nep-`SPHttpClient` die op de URL reageert:
   - `GET …/_api/web/webs` → subsites uit `kids`
   - `POST …/lists/getbytitle('X')/GetItems` → bestanden uit `libs`, gefilterd op `FolderServerRelativeUrl`; 404 als de bibliotheek ontbreekt
   - `GET …/views/getbytitle('Alle koppelingen')` → een `ViewQuery`
   - `GET …/social.following/my/followed(types=4)` → instelbare lijst gevolgde sites
   - `POST …/follow`, `…/stopfollowing`, `…/webinfos/add`, `_api/web` met MERGE/DELETE → schrijft naar een **logboek** in plaats van naar SharePoint, zodat de test kan controleren wát er zou zijn verstuurd
   - instelbare fouten: 404, 403, 429 (throttling), 500, trage antwoorden
3. **`mockContext()` in `src/test/mockLiber.ts`**: een nep-`WebPartContext` met `pageContext.web` en `pageContext.site` voor elk niveau. Daarnaast `permissions.hasPermission` die je per test aan- of uitzet: leerling, docent of beheerder.
4. **React Testing Library** (`@testing-library/react`) als extra dev-dependency, voor renderen en klikken.

### 2.2 Scenario's

**Modulepagina**
- Compendium/Opdrachten/Toetsen tonen precies de bestanden van de fixture, natuurlijk gesorteerd, zonder extensie.
- Met `includePages` uit komen Paginas-items niet mee.
- Een ontbrekende map of bibliotheek geeft de juiste lege tekst ("Geen compendium gevonden").
- Bij 403/500 verschijnt een foutmelding en blijft de pagina heel.
- Links volgen de volgorde en het filter van "Alle koppelingen". Zonder die weergave komen alle links mee.
- Editor Tools: onzichtbaar zonder `editListItems`. Hernoemen stuurt een MERGE met de juiste titel. Verwijderen doet niets als de getypte naam niet klopt.

**Vak- en domeinpagina**
- Automatische modus: vak → "Domeinen", domein → "Modules".
- Meer dan 10 subsites → klasse `liber-columns`.
- Studiewijzers: boom met dichte mappen; een klik klapt open; ook meer dan 100 bestanden.
- Sitemap: doet **geen** verzoeken tot hij openklapt. Daarna maximaal 4 tegelijk (controleren met de mock). Bij dichtklappen en opnieuw openklappen wordt niet opnieuw geladen.
- Editor Tools: alleen met `manageSubwebs`. "Domein toevoegen" stuurt `webinfos/add` met het Domein-sjabloon, taal 1043 en `UseUniquePermissions: false`, en daarna een MERGE met de Liber-masterpagina op de nieuwe URL. Annuleren in de bevestiging verstuurt niets.

**Rootpagina**
- Mijn vakken toont alleen gevolgde sites op diepte 1, Mijn modules alleen op diepte 3. Sites buiten Liber en domeinen (diepte 2) worden genegeerd.
- Ontvolgen haalt het item direct weg en stuurt `stopfollowing` met de juiste `ContentUri`.
- Alle vakken laat "Zoeken" weg, toont een vinkje bij gevolgde vakken en een plusje bij de rest. Volgen → het vinkje verschijnt en Mijn vakken (een tweede component in dezelfde test) werkt zich bij via `liber-followed-changed`.
- Volgresultaat 2 ("limiet bereikt") geeft een begrijpelijke melding.
- "Vak toevoegen" alleen op de root én met `manageSubwebs`.

### 2.3 De mock-Liber in de browser

Wie de webonderdelen ook wil **zien** zonder SharePoint: `npm run mock` opent op `http://127.0.0.1:8765/` een lokale pagina (`mock/`) met de echte webonderdelen tegen dezelfde mock-context, met de dump als die er is (zie README). Handig voor opmaak, voor de rollen en voor screenshots per niveau. Het is geen vervanging van laag 3, want het pakket, de masterpagina en de SharePoint-pagina zelf doen dan niet mee.

Extra: **`src/test/fullDump.test.ts`** laadt de volledige dump in de mock. De test controleert drie dingen. Elke module toont precies de bestanden uit de dump, gesorteerd. Elk bestand geeft een geldige link. De subsites van elk vak en domein kloppen. De test duurt ongeveer 10 seconden en wordt overgeslagen als de dump er niet is.

### 2.4 Continue integratie

Gebouwd: GitHub Actions (`.github/workflows/build.yml`) draait bij elke push `npm ci` en `npm run build`. Daarmee zijn lint, TypeScript, laag 1 en laag 2 altijd gecontroleerd en staat het `.sppkg` als artefact klaar om te downloaden.

---

## 3. Laag 3 – Leestests in de hosted workbench (echte Liber, alleen lezen)

Voorbereiding: `npm run start`, en in de browser waarin je bij `coornhert.sharepoint.com` bent ingelogd `…/{pad}/_layouts/15/workbench.aspx`. **Voer in deze laag geen Editor Tools-acties uit.**

### 3.1 Checklist per pagina

| # | Pad | Webonderdelen | Verwacht |
|---|---|---|---|
| W1 | `/sites/liber/Natuurkunde/Onderbouw/Licht` | Compendium, Opdrachten, Toetsen, Links, Editor Tools | lijsten gelijk aan `liber-data.json` (`~/Natuurkunde/Onderbouw/Licht`); links als tegels |
| W2 | `/sites/liber/Natuurkunde/C1Dynamica/C1Dynamica` | idem | domeinnaam = modulenaam gaat goed |
| W3 | `/sites/liber/Biologie/Geneticaenerfelijkheid/DNARNAeneiwitsynthese` | Compendium e.a. met en zonder "Paginas meenemen" | Paginas-items erbij/eraf; insluitdocumenten niet zichtbaar |
| W4 | `/sites/liber/Natuurkunde/AVaardigheden/Testmodule1` | alle | nette lege teksten, geen fout |
| W5 | `/sites/liber/Natuurkunde` | Domeinen / Modules | studiewijzers (boom), domeinenlijst, sitemap opent en toont modules |
| W6 | `/sites/liber/Natuurkunde/Onderbouw` | Domeinen / Modules | 12 modules, twee kolommen |
| W7 | vak met de **meeste** domeinen (uit `liber-data.json` te halen) | Domeinen / Modules | sitemap laadt zonder 429-fouten |
| W8 | vak **zonder** Vakinhoud | Domeinen / Modules | geen studiewijzerblok of een nette lege tekst |
| W9 | `/sites/liber` | Mijn modules, Mijn vakken, Alle vakken | jouw gevolgde sites kloppen met de ster-knop en met het hamburgermenu (`MenuStructureFollowed.js`); "Zoeken" ontbreekt |

Per pagina controleren:
- de inhoud tegen de dump (aantal en namen);
- de sortering (C2 vóór C10);
- de links: Office opent in de browser (↗) en in de app (W/X/P-icoon); pdf in een nieuw tabblad; Paginas als gewone link;
- dat de console (F12) geen rode fouten toont;
- in het netwerktabblad: geen verzoeken buiten `coornhert.sharepoint.com` en `localhost:4321`, en hoeveel verzoeken er zijn (doel: hooguit 2–3 per webonderdeel bij het laden).

### 3.2 Automatische regressievergelijking (aanrader)

Een Playwright-script (`test/e2e/compare.spec.ts`) dat in een browserprofiel draait waarin je één keer zelf inlogt. Het doet het volgende:
1. Kiest een steekproef uit `liber-data.json`, bijvoorbeeld 40 modules, 10 domeinen en 5 vakken, verspreid over vakken en met de lastige gevallen.
2. Opent voor elk de workbench met de debug-manifesten en voegt de webonderdelen toe.
3. Leest de getoonde namen uit en vergelijkt die met de dump.
4. Schrijft een rapport (`test-results/compare.html`) met de verschillen.

Kanttekening: de dump is van 14 december 2026. Een verschil kan dus ook betekenen dat een docent sindsdien iets heeft gewijzigd. Het rapport toont daarom de verschillen; het laat de test niet hard falen.

Het script typt **nooit** een wachtwoord. Inloggen doe je zelf, één keer, in het profiel van Playwright.

### 3.3 Als leerling

Laat een collega of een leerlingaccount (alleen leesrechten) W1, W5 en W9 openen. De workbench werkt alleen met bewerkrechten. Deze test kan daarom pas in **laag 5**, op een echte pagina.

Verwacht:
- geen Editor Tools;
- wel alle lijsten;
- volgen en ontvolgen werken (dat mag een lezer);
- geen 403-meldingen.

---

## 4. Laag 4 – Schrijftests in een afgeschermd testvak (echte Liber)

De Editor Tools doen echte dingen: subsites aanmaken, hernoemen en verwijderen, en masterpagina's instellen. Daar is een omgeving voor nodig die er precies zo uitziet als Liber, mét de eigen sitesjablonen. Die sjablonen bestaan alleen in de sitecollectie `/sites/liber`. Daarom komt de mock hier **in** Liber, als een afgeschermd testvak.

### 4.1 Testvak opbouwen

1. Maak op de root met het oude sjabloon (of straks met "Vak toevoegen", wat meteen test V1 is) een vak **`ZZTestLiber`**.
2. **Verbreek direct de overname van rechten** van dit vak en geef alleen jezelf (en eventueel een testcollega) toegang. Leerlingen zien het vak dan niet in "Alle vakken" of in het hamburgermenu. De subsites eronder erven deze afscherming, omdat `createSubweb` `UseUniquePermissions: false` gebruikt.
3. Vul het met één domein en twee modules. Kopieer een paar bestanden uit `Natuurkunde/Onderbouw/Licht` (Documenten/Compendium, Paginas, Handige links), zodat er iets te zien is.

Later kan dit worden geautomatiseerd met een PnP PowerShell-script (`scripts/New-MockLiber.ps1`). Dat bouwt de structuur na uit `liber-mini.json`. Hiervoor moet PnP PowerShell met je eigen account kunnen inloggen; dat vraagt soms een eenmalige app-registratie door een beheerder.

### 4.2 Scenario's

| # | Waar | Actie | Verwacht | Controleren |
|---|---|---|---|---|
| V1 | root | Vak toevoegen "ZZ Test Liber" | vak `ZZTestLiber` bestaat, Vaksite-sjabloon, de Liber-masterpagina | site openen; Site-instellingen → Masterpagina |
| D1 | testvak | Domein toevoegen "Test Domein" | `…/ZZTestLiber/TestDomein`, Domein-sjabloon, de Liber-masterpagina | idem; staat in Domeinen en sitemap |
| D2 | testdomein | Domein hernoemen → "Test Domein 2" | titel gewijzigd, URL ongewijzigd | idem |
| M1 | testdomein | Module toevoegen "Test Module 1" | module met bibliotheken Documenten, Paginas, Handige links | sjabloon "incl links" klopt |
| M2 | testmodule | Module hernoemen | titel gewijzigd | |
| M3 | testmodule | Module verwijderen met een **verkeerde** naam getypt | er gebeurt niets | |
| M4 | testmodule | Module verwijderen met de goede naam | module weg, je gaat naar het domein | prullenbak van de sitecollectie |
| M5 | testdomein | Module toevoegen met een bestaande naam | duidelijke foutmelding, niets kapot | |
| M6 | testdomein | Titel met alleen leestekens ("!!!") | melding "moet letters of cijfers bevatten" | |
| M7 | testdomein | Titel met accenten ("Économie") | URL `conomie` (gedrag van het origineel) | beslissen: zo laten of beter maken? |
| F1 | root | Volg `ZZTestLiber` met het plusje | vinkje, staat in Mijn vakken én in het hamburgermenu na herladen | |
| F2 | root | Ontvolg via het kruisje in Mijn vakken | weg uit Mijn vakken, plusje terug in Alle vakken | |
| F3 | testmodule | Volgen met de ster van SharePoint, daarna root openen | module in Mijn modules | |

Belangrijkste risico's om hier te ontdekken:
- **Masterpagina via REST**: zet SharePoint `MasterUrl`/`CustomMasterUrl` via een MERGE op `_api/web`, of weigert NoScript dat? Zo nee, dan blijft een nieuwe subsite zonder Liber-opmaak en is een alternatief nodig.
- **`webinfos/add` met een eigen sjabloon** onder NoScript. Een sjabloon dat met de naam (`{GUID}#Naam`) wordt aangegeven, kan anders reageren dan via CSOM.
- De **vorm van `Uri`** in `social.following`: slash aan het eind, hoofdletters, ge-encode. Dit bepaalt of het vinkje en de filters op diepte kloppen.

Opruimen: verwijder `ZZTestLiber` als laatste en leeg de prullenbak van de sitecollectie (tweede fase). Pas op: dat is definitief.

---

## 5. Laag 5 – Pakkettest (`.sppkg`) op klassieke pagina's

Tot nu toe draaide alles als debug-script vanaf `localhost`. Pas met het geïnstalleerde pakket is te zien hoe de webonderdelen zich gedragen op de echte klassieke `Introductiepagina.aspx`, mét de Liber-masterpagina en de Liber-stylesheet.

### 5.1 Waar installeren? Drie mogelijkheden

| Optie | Wat | Voor | Tegen |
|---|---|---|---|
| **A. Eigen ontwikkeltenant** (Microsoft 365 Developer Program, of een proefabonnement) | een eigen tenant waarin je zelf beheerder bent; daar een nagebouwde mock-Liber uit `liber-data.json` | alles zelf te testen: app-catalogus, klassieke pagina's, NoScript, het PnP-plaatsingsscript, rechten met testleerlingen | de eigen sjablonen en de Liber-masterpagina moeten worden nagebouwd; de toegang tot het Developer Program is beperkt (tegenwoordig vooral voor Visual Studio-abonnees), een proefabonnement verloopt |
| **B. App-catalogus op de sitecollectie Liber** | een SharePoint-beheerder maakt eenmalig een *site collection app catalog* op `/sites/liber` en maakt jou er beheerder van | daarna kun je zelf pakketten installeren, alleen in Liber; echte sjablonen en echte opmaak | eenmalig een beheerder nodig; een test op Liber zelf vraagt discipline (alleen het testvak) |
| **C. Tenant-app-catalogus** | de beheerder installeert elke versie | gebruikelijke route voor productie | voor elke testversie een beheerder nodig |

**Advies:** vraag de beheerder om **optie B**. Je hebt die catalogus straks toch nodig voor de uitrol en voor elke update. Test daarin alleen op `ZZTestLiber`. Gebruik optie A er alleen bij als je het PnP-plaatsingsscript wilt testen zonder enig risico.

Voor optie A staat het stappenplan in [TESTTENANT.md](TESTTENANT.md). Het script `scripts/New-LiberTestSite.ps1` bouwt daar een klein Liber na (vak, domein, twee modules, met de oude CEWP's onder NoScript). Daar kun je de XML-controle (H2) en de masterpagina-test onder NoScript (H1) al doen voordat de beheerder van school iets hoeft te regelen.

`skipFeatureDeployment: true` en `includeClientSideAssets: true` staan al aan. De scripts komen dan mee in het pakket en staan in SharePoint zelf, zonder externe CDN.

### 5.2 Scenario's

| # | Test | Verwacht |
|---|---|---|
| P1 | `.sppkg` uploaden en vertrouwen | geen meldingen over een externe CDN of extra API-rechten |
| P2 | De app toevoegen aan het testvak (Site-inhoud → App toevoegen) | de groep "Liber" verschijnt bij "Webonderdeel invoegen" op een klassieke pagina |
| P3 | Op een **kopie** van `Introductiepagina.aspx` in een testmodule: de CEWP's weg, de SPFx-webonderdelen erop | de pagina ziet er in opmaak hetzelfde uit als vroeger |
| P4 | **Samenspel met de Liber-stylesheet**: dezelfde id's/klassen (`#weblistContent-link`, `.listContentFollowingSocial`, …) | geen dubbele iconen: de Liber-stylesheet zet met `::after` een FontAwesome-kruisje/plusje, en ons SVG-icoon kan daar dubbel naast staan of door `text-indent:-5000px` verdwijnen. Opgelost in `Liber.module.scss`: binnen de webonderdelen staan het oude `::after`-icoon en de `text-indent` uit. Lokaal gecontroleerd met de originele stylesheet; op een echte pagina nog bevestigen. Titelbalken: gewicht 300 en 3px boven, zoals het origineel (33px hoog); vergeleken met de echte rootpagina via `npm run mock` |
| P5 | Het hamburgermenu (`MenuStructureFollowed.js`) werkt nog naast de nieuwe webonderdelen | geen conflict; volgen via de webonderdelen zichtbaar in het menu |
| P6 | Openen als **leerling** | zie 3.3 |
| P7 | Mobiel/iPad (masterpagina in een smal venster) | lijsten leesbaar, twee kolommen vallen terug naar één |
| P8 | Een **nieuwe versie** van het pakket (versie ophogen) | pagina's krijgen de update zonder opnieuw te plaatsen |
| P9 | De moderne weergave (pagina in een nieuwe moderne sitepagina) | werkt ook, voor als Liber later naar moderne pagina's gaat |

---

## 6. Overkoepelende tests

### 6.1 Browsers en apparaten

| Omgeving | Wat extra |
|---|---|
| Edge en Chrome op Windows | basis |
| Safari op iPad (veel leerlingen) | `ms-word:`-links openen Word voor iPad; als Office ontbreekt, een duidelijke melding |
| Safari op Mac | idem met Office voor Mac |
| Chrome op Android / telefoon | 1 kolom, tikdoelen (kruisje/plusje) groot genoeg |
| Firefox | basis |

### 6.2 Prestaties en throttling

- Tel per paginatype de REST-verzoeken bij het laden (netwerktabblad):
  - module: 3–6 verzoeken (2 per categorie plus links plus rechten);
  - vak: 2 plus de sitemap pas bij openklappen.
- Klap de sitemap open op het grootste vak en controleer of er een 429 komt. Zo ja: de gelijktijdigheid van 4 naar 2 verlagen of per vak cachen in `sessionStorage`.
- Laadtijd van de bundel: elk webonderdeel is nu een eigen bundel van ongeveer 270 KB (debug). Meet de grootte in productie. Bij meer dan 100 KB gzip per webonderdeel overwegen om gedeelde code in één bibliotheekcomponent te zetten.

### 6.3 Toegankelijkheid

- Alles met het toetsenbord te bedienen (Tab, Enter): open-/dichtklappen, volgen, Editor Tools.
- Knoppen hebben een `aria-label` (volgen/ontvolgen hebben dat al; mappen in de boom en de sitemap nog controleren).
- Contrast van de witte tekst op de lichtgroene titelbalk Toetsen (`#b4d200`) is te laag (WCAG). Beslissen: zo laten zoals het origineel, of donkerder.

### 6.4 Foutsituaties

- Een netwerkstoring halverwege: elk webonderdeel toont zijn eigen fout, de rest van de pagina werkt.
- De sessie verloopt (een uur stil): na herladen werkt alles weer.
- Een bibliotheek is hernoemd door een docent (bijvoorbeeld "Documenten" → "Docs"): een lege lijst, geen crash. Dit gaat **stil** mis, dus overwegen om voor editors een hint te tonen.

---

## 7. Laag 6 – Pilot en uitrol

1. **PnP-plaatsingsscript** (`scripts/Set-LiberWebParts.ps1`, **gebouwd** op 15 december 2026; offline getest, nog niet tegen SharePoint; zie `scripts/README.md`):
   - per pagina de CEWP's met de bekende `ContentLink` verwijderen en de SPFx-webonderdelen op dezelfde plek zetten;
   - eerst een `-WhatIf`-modus die alleen rapporteert wat er zou veranderen;
   - een back-up van elke pagina vóór de wijziging (de pagina-XML exporteren);
   - logboek per pagina (gelukt/overgeslagen/fout) als CSV;
   - herstartbaar: pagina's die al klaar zijn overslaan.
2. **Droogloop** op alle 1641 pagina's met `-WhatIf`: hoeveel pagina's wijken af van het verwachte patroon (andere CEWP's, handmatig aangepast)?
3. **Pilot**: het testvak, daarna één echt vak (Natuurkunde), een week lang. Vraag 2–3 collega's en een paar leerlingen om feedback.
4. **Uitrol** per vak, in kleine porties (throttling), buiten lestijd.
5. **Terugdraaien**: de back-up-XML terugzetten (script `Restore-LiberPages.ps1`, gebouwd). Sinds eind december 2026 werken de oude CEWP's weer, dus plaatsing vervangt een werkende pagina. Terugzetten moet daarom in het testvak zijn gelukt voordat een echt vak wordt omgezet.

---

## 8. Klaar-criteria

- Laag 1 en 2 groen in GitHub Actions.
- Laag 3: steekproef zonder onverklaarde verschillen; geen consolefouten; als leerling getest.
- Laag 4: alle scenario's V1–F3 uitgevoerd en de masterpagina-vraag beantwoord.
- Laag 5: het pakket is geïnstalleerd en P1–P8 zijn gedaan, met name het samenspel met de Liber-stylesheet (P4).
- Pilot een week zonder blokkerende meldingen.

---

## 9. Beslissingen en vragen

| # | Vraag | Voor wie |
|---|---|---|
| B1 | Wil een beheerder een app-catalogus op `/sites/liber` maken (optie B)? | ICT-beheer |
| B2 | Mag het testvak `ZZTestLiber` in Liber staan (afgeschermd)? | jij / Liber-beheer |
| B3 | Accenten in nieuwe URL's: zoals vroeger weglaten, of omzetten (`é → e`)? | jij |
| B4 | Titelbalken op de rootpagina: tonen of niet (hoe was het origineel)? | jij |
| B5 | Contrast titelbalk Toetsen verbeteren? | jij |
| B6 | Ontwikkeltenant (optie A) nodig, of is het testvak genoeg? | jij |

## 10. Bevindingenlogboek

Vul per gevonden probleem één regel in (of maak een GitHub-issue in `tomkooij/liber-spfx`):

| Datum | Laag/# | Pagina | Wat zag je | Verwacht | Ernst (blokkerend/hinderlijk/cosmetisch) | Status |
|---|---|---|---|---|---|---|
| | | | | | | |
