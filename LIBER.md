# Liber – technische beschrijving

Liber is de digitale lesmethode-omgeving van het Coornhert Gymnasium, gebouwd op SharePoint Online. Dit document beschrijft drie dingen:
- hoe Liber is opgebouwd;
- waarom het niet meer goed werkt;
- wat de code in deze repo vervangt.

Het is bedoeld voor iemand die Liber nog niet kent en wil nagaan of deze code klopt en wat hij doet.

Stand: 15 december 2026. De gegevens over de omgeving zijn opgevraagd in de echte omgeving (REST/CSOM vanuit een ingelogde browser) en uit de originele scriptbestanden gelezen.

**Leeswijzer**

| Deel | Wat |
|---|---|
| [1–4](#1-wat-liber-is) | Liber zoals het op SharePoint staat: omgeving, structuur, pagina's, inhoud |
| [5](#5-het-oude-systeem-scripts-in-de-paginas) | Hoe de oude pagina's werkten |
| [6](#6-waarom-het-nu-stuk-is) | Waarom ze nu stuk zijn |
| [7–8](#7-het-nieuwe-systeem-spfx-webonderdelen) | Het nieuwe systeem met SPFx: wat het doet, wat het vervangt, wat niet |
| [9](#9-de-code-controleren) | Hoe je de code controleert |
| [10–12](#10-uitrol) | Uitrol, betrouwbaarheid, onderhoud |
| [13–14](#13-bekende-problemen-buiten-deze-code) | Bekende problemen en naslag |

Verwante documenten in deze repo:

| Document | Inhoud |
|---|---|
| [README.md](README.md) | ontwikkelen en lokaal testen |
| [DEPLOY.md](DEPLOY.md) | uitrol |
| [scripts/README.md](scripts/README.md) | plaatsingsscripts |
| [TESTPLAN.md](TESTPLAN.md) | testplan |

---

## 1. Wat Liber is

Liber bevat het lesmateriaal per vak, geordend in domeinen en modules. Een leerling opent een module en ziet daar:
- het **compendium** (uitleg);
- de **opdrachten**;
- de **toetsen** (oefentoetsen, uitwerkingen);
- **handige links** (video's, simulaties).

Docenten beheren de inhoud zelf: bestanden uploaden, eigen lespagina's maken, modules aanmaken en hernoemen. Leerlingen kunnen vakken en modules "volgen". Die verschijnen dan op hun startpagina en in het menu.

Het oude systeem dat hieraan voorafging heette "coornhert-online". De inhoud daarvan staat nog in Liber (zie [§4.1](#41-root)).

## 2. Omgeving

| Eigenschap | Waarde |
|---|---|
| Tenant | `https://coornhert.sharepoint.com` |
| Sitecollectie | `/sites/liber` (titel "Liber"), aangemaakt 13-04-2016 |
| Sitesjabloon | `STS` (klassieke teamsite), UI-versie 15, op alle niveaus |
| Taal | 1043 (Nederlands). Lijst- en mapnamen zijn Nederlands (`Documenten`, `Sitepagina's`). |
| Publishing | Actief op de sitecollectie. Op de root staan `Pagina's`, `Stijlbibliotheek` (Style Library), `Afbeeldingen` en `Herbruikbare inhoud`. |
| Masterpagina | Een eigen masterpagina in `/sites/liber/_catalogs/masterpage/`, ingesteld als `MasterUrl` én `CustomMasterUrl`; alle subsites erven hem. In de code heet hij `LIBER_MASTER` ([liberApi.ts](src/common/liberApi.ts)). |
| Eigen scripts en stijl | In de Style Library: `/sites/liber/Style Library/JS/…` en `/CSS/…` |
| Custom script | **Geblokkeerd** (NoScript, zie [§6](#6-waarom-het-nu-stuk-is)) |
| Rechten | Root en vaksites hebben eigen rechten; domeinen en modules erven die van hun vak. |

## 3. Structuur

Elk niveau is een eigen **klassieke subsite** (SPWeb):

```
/sites/liber                                   ROOT    1
└── /sites/liber/{Vak}                         VAK     37 subsites (33 met inhoud)
    └── /{Vak}/{Domein}                        DOMEIN  297
        └── /{Vak}/{Domein}/{Module}           MODULE  1306
```

Voorbeeld: `Natuurkunde` → `Natuurkunde/C1Dynamica` (domein "C1 Dynamica") → `Natuurkunde/C1Dynamica/C1Dynamica` (module "C1 Dynamica").

Er zijn een paar eigenaardigheden waar code rekening mee moet houden:
- **Domein en module met dezelfde naam.** Een domein met één module heeft vaak dezelfde titel als die module. Andere domeinen hebben er veel, bijvoorbeeld `Natuurkunde/Onderbouw` met 12 modules.
- **URL's zijn niet uit titels af te leiden.** Het URL-segment is de titel zonder spaties en leestekens (`B1TrillingenenGolven`), maar niet altijd consequent (`…/B1TrillingenenGolven/B1Trillingenengolven`). Vakken heten in beeld vaak anders dan in de URL:
  - `Biologie` = "Biologie BB"
  - `NederlandsOB` = "Nederlands"
  - `WiskundeBNieuweProgamma` = "Wiskunde B"
  - `Scheikunde20` = "Scheikunde 2.0"

  Gebruik daarom altijd `ServerRelativeUrl` uit de API; de code doet dat ook.
- **`Zoeken` is geen vak.** Het is een subsite onder de root die in "Alle vakken" wordt overgeslagen.
- **Testmodule.** `Natuurkunde/AVaardigheden/Testmodule1` is een lege module die is blijven staan. Hij is handig als testgeval.
- **Uitzondering in de diepte.** Eén subsite zit een niveau dieper dan een module.

### 3.1 Sitesjablonen

Nieuwe vakken, domeinen en modules worden gemaakt met eigen sjablonen (web templates) die in de sitecollectie staan:

| Sjabloon | Gebruikt voor |
|---|---|
| `{D2C23379-BE82-4438-8AE4-C0D19951992A}#Vaksite template` | vak ("Vak toevoegen") |
| `{B1B86738-007B-4F1C-8ECE-D8FE9A394A25}#Domein template` | domein ("Domein toevoegen") |
| `{1DCEB0EE-6C7B-456C-867F-0DB968EB45A1}#Module template incl links` | module ("Module toevoegen"), sinds 9-4-2018 |
| `{B526751D-D8EB-424A-90B3-0B91F1386E04}#Module template` | oudere modules |
| `{A514BA43-5B06-4C02-9617-85A65975A999}#Module template incl paginas` | o.a. Biologie |

Een nieuwe subsite wordt gemaakt met:
- taal 1043;
- dezelfde rechten als de bovenliggende site;
- het sjabloon;
- daarna de eigen masterpagina, ingesteld op de nieuwe subsite.

De sjablonen bevatten een `Introductiepagina.aspx` **met de oude scriptwebonderdelen**. Zie [§12.2](#122-nieuwe-vakken-domeinen-en-modules) voor wat dat betekent na de overstap.

## 4. Pagina's en inhoud per niveau

De startpagina van elke subsite is `SitePages/Introductiepagina.aspx`. Dat is een **klassieke wikipagina**:
- de tekst staat in het veld `WikiField`;
- webonderdelen staan in een verborgen zone (`wpz`);
- de wikitekst verwijst er met hun ID naar (`<div id="div_{id}">`), en op die plek verschijnen ze.

Alle lijsten op de pagina's werden gemaakt door **Inhoudseditor-webonderdelen (Content Editor Web Parts, CEWP)**. Elke CEWP had een `ContentLink` naar een `.js`-bestand in de Style Library, met daarin HTML en JavaScript.

### 4.1 Root

`/sites/liber/sitepages/introductiepagina.aspx`

| CEWP | ContentLink | Toont |
|---|---|---|
| Mijn modules | `/sites/liber/Style Library/JS/FollowedModules.js` | modules die de gebruiker volgt |
| Mijn vakken | `/sites/liber/Style Library/JS/FollowedCourses.js` | vakken die de gebruiker volgt |
| Alle vakken | `/sites/liber/Style Library/JS/SiteStructureAlleVakken.js` | alle vakken, met een plusje om te volgen |

Daarnaast staan er een Inhoudseditor zonder script en de standaard zoekwebonderdelen.

Bibliotheek **`content`** (46.183 items) is de inhoud van het oude "coornhert-online". Er staan mappen in als `files` (per vak), `converted`, `th`, `images` en `backup-pdf`. Lespagina's die nog verwijzen naar `https://liber.coornhert-gymnasium.nl/coornhert-online/content/files/…` kunnen naar `/sites/liber/content/files/…` worden omgezet (zie [§13](#13-bekende-problemen-buiten-deze-code)).

### 4.2 Vak

Bijvoorbeeld `/sites/liber/Natuurkunde`.

| CEWP | ContentLink |
|---|---|
| Domeinen | `/sites/liber/Style Library/JS/SiteStructure.js` |

Bibliotheek **`Vakinhoud`** bevat studiewijzers, leerdoelen en leerlijnen. Ze staan in mappen per jaarlaag (`Leerjaar 1` … `Leerjaar 6`, soms `Klas 6` of `Leerjaar 5 en 6`). Ongeveer 25 vakken gebruiken deze bibliotheek.

### 4.3 Domein

Bijvoorbeeld `/sites/liber/Natuurkunde/C1Dynamica`.

| CEWP | ContentLink |
|---|---|
| Modules | `/sites/liber/Style Library/JS/SiteStructure.js` (hetzelfde script; het gedrag hangt af van de titel) |

Een domein bevat geen lesmateriaal; het is alleen navigatie naar de modules eronder.

### 4.4 Module

Bijvoorbeeld `/sites/liber/Natuurkunde/C1Dynamica/C1Dynamica`.

| CEWP | ContentLink |
|---|---|
| Editor Tools | `/sites/liber/Style Library/JS/EditorTools.js` |
| Compendium | `/sites/liber/Style Library/JS/loadFilesCompendium.js` |
| Opdrachten | `/sites/liber/Style Library/JS/loadFilesOpdrachten.js` |
| Toetsen | `/sites/liber/Style Library/JS/loadFilesToetsen.js` |
| Links | `/sites/liber/style library/js/handigelinks.js` (let op: kleine letters) |

Alle modules hebben deze vijf CEWP's, maar elk met andere webonderdeel-ID's. Zoek ze dus op `ContentLink`, niet op ID.

| Lijst | Type | URL | Inhoud |
|---|---|---|---|
| Documenten | bibliotheek | `/Documenten` | lesmateriaal, in mappen |
| Paginas | wikibibliotheek | `/Paginas` | eigen lespagina's, in mappen |
| Handige links | koppelingenlijst | `/Lists/Handige links` | velden `URL` (adres + beschrijving) en `Comments` |
| Lesplan | bibliotheek | `/Lesplan` | bijna altijd leeg |
| Siteactiva | bibliotheek | `/SiteAssets` | soms pdf's waar Paginas naar verwijzen |

**Mappenconventie.** Liber toont alleen de mappen `Compendium`, `Opdrachten` en `Toetsen` (met hun submappen), zowel uit `Documenten` als uit `Paginas`. De aantallen over heel Liber:

| Map | Documenten | Paginas |
|---|---|---|
| Compendium | 2698 | 873 |
| Opdrachten | 2199 | 531 |
| Toetsen | 670 | 36 |

Andere mappen worden bewust niet getoond. Voorbeelden zijn `Insluitdocumenten ppt` (presentaties die in lespagina's zijn ingesloten), `Oude PowerPoints` en `Extra materiaal`. Een veld `Volgorde` bestaat **niet**, hoewel de oude scripts het probeerden te lezen.

### 4.5 Lespagina's (`Paginas`)

Dit zijn wikipagina's met eigen inhoud van docenten. Er zijn twee soorten opmaak:
1. **Opmaak uit een generator** (o.a. Duits): een inhoudsopgave en `<iframe data-src="…">`, die door een script van de masterpagina wordt geladen.
2. **Handmatige opmaak** (o.a. Biologie): leerdoelen, links en ingesloten Office-bestanden via `Doc.aspx?sourcedoc={GUID}&action=embedview`.

Een scan van alle 1459 Paginas-items gaf dit:

| Bevinding | Pagina's |
|---|---|
| Ingesloten Office-weergave (embedview) | 242 (302 vensters) |
| Verwijzing naar de niet-reagerende server `liber.coornhert-gymnasium.nl` | 25 (37 adressen) |
| Leeg venster | 19 |
| Geen van deze drie | 1176 |

De lespagina's zelf vallen buiten deze code (zie [§8](#8-wat-het-nieuwe-systeem-niet-vervangt)).

## 5. Het oude systeem: scripts in de pagina's

### 5.1 Masterpagina

De eigen masterpagina laadt deze bestanden:

| Bestand | Doet | Werkt nu? |
|---|---|---|
| `Style Library/JS/jquery-1.11.3.min.js` | jQuery | ja |
| `Style Library/JS/MenuStructureFollowed.js` | hamburgermenu: Mijn vakken (gevolgd, uitklapbaar), Alle vakken, zoekveld, feedbackformulier | ja |
| `Style Library/JS/vertalingen.js` | vertaaltooltips bij links met `#clo` | ja |
| `Style Library/JS/loadIframe.js` | `iframe[data-src]` → `src` (lespagina's) | ja |
| `Style Library/js/HoldOn.min.js` | laadscherm bij acties | ja |
| `cdn.emailjs.com/…/email.min.js` | verzenden van het feedbackformulier | nee: certificaatfouten |
| Google Analytics (`UA-…` en `G-…`) | statistieken | UA bestaat niet meer; GA4 onbekend |
| `Style Library/CSS/…` | de eigen stylesheet, plus `HoldOn.min.css` | ja |

### 5.2 Scripts in de CEWP's

Alle CEWP-scripts gebruiken jQuery en de klassieke JavaScript-CSOM (`SP.ClientContext`). Font Awesome wordt geladen van `use.fontawesome.com`.

**`loadFilesCompendium.js` / `loadFilesOpdrachten.js` / `loadFilesToetsen.js`** (module) zijn drie bijna gelijke kopieën:
- Twee queries in de huidige subsite: `Documenten/{X}` en `Paginas/{X}`, recursief.
- Per bestand een regel met:
  - een link om het bestand te openen (nieuw tabblad);
  - een app-link voor Office: `ms-word:ofe|u|https://…` (en `ms-excel`, `ms-powerpoint`);
  - bij een pdf: een pdf-icoon;
  - de bestandsnaam zonder extensie.
- Sorteren op `Title` (meestal leeg) of `Volgorde` (bestaat niet). Daardoor was de volgorde in de praktijk die van de server.
- Lege lijst: "Geen compendium gevonden" enz.

**`HandigeLinks.js`** (module) leest `Handige links` via de weergave "Alle koppelingen". Het haalt eerst de `ViewQuery` op en voert die uit, zodat filter en volgorde van de weergave gelden. Elke link wordt een tegel.

**`EditorTools.js`** (module) toont een inklapbaar blok "Editor Tools", alleen voor wie `editListItems` heeft. Het bevat:
- module hernoemen;
- module verwijderen (alleen een bevestigingsvraag);
- links om Documenten, Paginas, Handige links en Lesplan te beheren.

**`SiteStructure.js`** (vak en domein) kijkt naar de titel van het webonderdeel: "Domeinen" betekent een vakpagina, "Modules" een domeinpagina.
- Op beide: lijst van subsites, natuurlijk gesorteerd (C2 vóór C10), in twee kolommen bij meer dan 10.
- Alleen op een vakpagina:
  - studiewijzers uit `Vakinhoud` als uitklapbare boom, **maximaal 100 items**;
  - een **sitemap** die bij elke paginaweergave recursief alle subsites van het vak ophaalde.
- Voor wie `manageSubwebs` heeft: "Domein toevoegen" of "Module toevoegen", met het sjabloon en daarna de masterpagina, plus hernoemen en verwijderen.

**`FollowedModules.js` / `FollowedCourses.js`** (root):
- Ophalen via `/_api/social.following/my/followed(types=4)`.
- Filter op het aantal `/` in de URL: 5 voor een vak, 7 voor een module.
- Per item een kruisje om te stoppen met volgen (`/_api/social.following/stopfollowing`); daarna herladen.

**`SiteStructureAlleVakken.js`** (root):
- Alle subsites van de root behalve "Zoeken".
- Per vak een plusje om te volgen (`SocialFollowingManager.follow`); daarna herladen.
- Voor beheerders: "Vak toevoegen".

### 5.3 Stijl

De eigen stylesheet geeft de webonderdeel-titels een blauwe balk met ronde hoeken (`#015ca7`) en per categorie een eigen kleur:

| Onderdeel | Kleur |
|---|---|
| Compendium | `#ca006c` |
| Opdrachten | `#005dab` |
| Toetsen | `#b4d200` |
| Links | `#669999` |
| Editor Tools | `teal` |
| Studiewijzers | oranje |

De kleuren hangen aan vaste id's en klassen, zoals `#Results-Compendium-Header` en `.Results-Compendium-List-Item`.

## 6. Waarom het nu stuk is

Microsoft blokkeert sinds 2024 standaard **custom script** op SharePoint-sites (NoScript). Op Liber staat dat aan. Tot vrijdag 11 december 2026 kon de beheerder het steeds tijdelijk (24 uur) uitzetten, zodat Liber bleef werken. Sinds die dag werkt ook dat niet meer, en het komt naar verwachting niet terug.

| Onderdeel | Gevolg van de blokkade |
|---|---|
| CEWP met `ContentLink` naar een `.js`/`.html` | SharePoint toont alleen het HTML-deel; alle `<script>`-blokken worden weggelaten. De lege `<ul>`-lijsten blijven leeg. |
| Scripts in de masterpagina | Werken nog. Het menu, de vertaaltooltips en de iframes van lespagina's werken dus wel. |
| Nieuwe scripts of CEWP's toevoegen | Niet meer mogelijk. |

**Gevolg:** op alle 1641 pagina's zijn de lijsten leeg. Het gaat om:
- de domeinen en modules;
- de studiewijzers en de sitemap;
- het compendium, de opdrachten, de toetsen en de links;
- Mijn modules, Mijn vakken en Alle vakken;
- de Editor Tools.

De bestanden zelf staan er nog. Wie de exacte URL kent, of het menu gebruikt, komt er nog bij.

Als tijdelijke oplossing bestaat een statische noodindex: een HTML-pagina met alle vakken, modules en bestanden, gemaakt uit een export. Die staat in de repo `tomkooij/liber` (GitHub Pages).

## 7. Het nieuwe systeem: SPFx-webonderdelen

### 7.1 Waarom SPFx

Het **SharePoint Framework (SPFx)** is de manier die Microsoft ondersteunt om eigen code in SharePoint te draaien:
- **Geen last van NoScript.** De code wordt niet in de pagina geplakt maar als app-pakket (`.sppkg`) in een app-catalogus geïnstalleerd, en draait daarom ondanks de blokkade.
- **Werkt op klassieke wikipagina's.** De Liber-pagina's hoeven dus niet opnieuw gebouwd te worden.
- **Werkt met de rechten van de gebruiker.** Een leerling kan niets wat hij in SharePoint niet ook zelf mag.

### 7.2 Opbouw van de code

SPFx 1.24.2 met de Heft-buildketen, React 18 en TypeScript.

```
src/
  common/
    liberApi.ts          alle REST-aanroepen naar SharePoint (één plek)
    fileLinks.ts         welke links een bestand krijgt (browser / Office-app / pdf)
    Liber.module.scss    de Liber-stijl, met dezelfde id's/klassen als het origineel
    LiberHeader.tsx, Icons.tsx, FollowIcons.tsx
  webparts/
    liberModuleFiles/    Compendium / Opdrachten / Toetsen
    liberLinks/          Links
    liberEditorTools/    Editor Tools (module)
    liberSubsites/       Domeinen / Modules, studiewijzers, sitemap, Editor Tools (vak/domein)
    liberFollowed/       Mijn modules / Mijn vakken
    liberAllCourses/     Alle vakken, met Editor Tools "Vak toevoegen"
  test/                  mock-Liber en testhulpen (alleen voor tests)
scripts/                 PnP-plaatsingsscripts (uitrol)
```

Ontwerpkeuzes:
- **Eén API-laag.** Alle aanroepen naar SharePoint staan in [liberApi.ts](src/common/liberApi.ts). Ze gebruiken `SPHttpClient` en zijn relatief aan de subsite waarop het webonderdeel staat (`pageContext.web`). Daardoor werkt hetzelfde webonderdeel in elke module, elk domein en elk vak.
- **Geen externe scripts.** jQuery, Font Awesome en de CDN's zijn vervangen door React en inline-SVG. Er gaat geen verzoek naar een andere server dan `coornhert.sharepoint.com`.
- **Dezelfde id's en klassen als het origineel.** Op een Liber-pagina werkt de eigen stylesheet van de masterpagina dus gewoon mee. De stijl zit daarnaast ook in de bundel, omdat de testomgeving (workbench) de stylesheet van Liber niet laadt.
- **Natuurlijke sortering** op naam (`Intl.Collator('nl', {numeric: true})`): C2 vóór C10, Les 9 vóór Les 10.

### 7.3 Wat het vervangt

| Oud (CEWP-script) | Nieuw webonderdeel | Code | Component-ID |
|---|---|---|---|
| `loadFilesCompendium/Opdrachten/Toetsen.js` | Liber – Compendium / Opdrachten / Toetsen | [liberModuleFiles](src/webparts/liberModuleFiles/) | `028e9b77-c55a-469a-89ee-e8d6846c6d57` |
| `HandigeLinks.js` | Liber – Links | [liberLinks](src/webparts/liberLinks/) | `6b8810a1-c068-468c-a0d9-cc65f2bcc209` |
| `EditorTools.js` | Liber – Editor Tools | [liberEditorTools](src/webparts/liberEditorTools/) | `c910b06c-9cbc-4e84-a862-c4c39bd451fa` |
| `SiteStructure.js` | Liber – Domeinen / Modules | [liberSubsites](src/webparts/liberSubsites/) | `d3c1e7a4-5b2f-4f0e-9a61-7c8e2b4d9f13` |
| `FollowedModules.js` / `FollowedCourses.js` | Liber – Mijn modules / Mijn vakken | [liberFollowed](src/webparts/liberFollowed/) | `5a8f2c61-3e4b-4d7a-b9c2-8e1f0a6d3b57` |
| `SiteStructureAlleVakken.js` | Liber – Alle vakken | [liberAllCourses](src/webparts/liberAllCourses/) | `8b4d6e12-7c3a-4f9e-a5d1-2e6b9c0f4a83` |

### 7.4 Per webonderdeel: data en gedrag

**Liber – Compendium / Opdrachten / Toetsen** (`category`, `includePages`, `showSource`)
- **Data:** `POST {web}/_api/web/lists/getbytitle('Documenten')/GetItems`, met CAML `Scope="RecursiveAll"`, filter `FSObjType = 0` en `FolderServerRelativeUrl = {web}/Documenten/{X}`. Hetzelfde voor `Paginas`.
- **Ontbrekende map of bibliotheek** (404): een lege lijst.
- **Links per bestand** ([fileLinks.ts](src/common/fileLinks.ts)):

  | Bestandstype | Links |
  |---|---|
  | Office | ↗ opent in de browser (`?web=1`); het W/X/P-icoon opent de desktop-app (`ms-word:ofe\|u\|…`) |
  | pdf | beide links naar het bestand, in een nieuw tabblad |
  | overig (o.a. `.aspx`-lespagina's) | één gewone link |

  Elk padsegment wordt apart gecodeerd, zodat `#` en `%` in bestandsnamen goed gaan.

**Liber – Links**
- **Data:** `GET …/lists/getbytitle('Handige links')/views/getbytitle('Alle koppelingen')?$select=ViewQuery`, daarna `GetItems` met die query (maximaal 500).
- Zonder die weergave komen alle links mee. Zonder de lijst blijft het leeg.
- Een link zonder beschrijving toont de URL.

**Liber – Editor Tools** (module)
- Alleen zichtbaar met `editListItems`.
- **Hernoemen:** `POST {web}/_api/web` met `X-HTTP-Method: MERGE` en `{Title}`.
- **Verwijderen:** `X-HTTP-Method: DELETE`. Na de bevestigingsvraag moet je ook de modulenaam typen; dat is nieuw. Daarna ga je naar het domein.
- Links naar Documenten, Paginas, Handige links en Lesplan.

**Liber – Domeinen / Modules** (`mode`: auto, Domeinen of Modules; `showStudyGuides`; `showSiteMap`)
- **Modus:** automatisch op basis van het niveau in de URL. Een vak (1 diep) krijgt Domeinen, anders Modules. Het oude script keek naar de titel van het webonderdeel.
- **Data:** `GET {web}/_api/web/webs?$select=Title,ServerRelativeUrl&$top=5000`.
- **Vakpagina:**
  - studiewijzers uit `Vakinhoud` (alle bestanden, **zonder de limiet van 100**), als boom met dichte mappen;
  - een sitemap die pas laadt als je hem **openklapt**, twee niveaus diep (domein → module), maximaal 4 verzoeken tegelijk ([mapLimited](src/common/liberApi.ts)).
- **Editor Tools** (alleen met `manageSubwebs`) ([StructureEditorTools.tsx](src/webparts/liberSubsites/components/StructureEditorTools.tsx)):

  | Pagina | Acties |
  |---|---|
  | vak | "Domein toevoegen", en een link naar Vakinhoud |
  | domein | "Domein hernoemen" en "Module toevoegen" |

  Aanmaken gaat met `POST {web}/_api/web/webinfos/add`: taal 1043, rechten van de bovenliggende site, het sjabloon uit [§3.1](#31-sitesjablonen). Daarna volgt een `MERGE` van `MasterUrl`/`CustomMasterUrl` op de nieuwe subsite ([createSubweb](src/common/liberApi.ts)). De URL is de titel met alleen A–Z en 0–9, net als het origineel.

**Liber – Mijn modules / Mijn vakken** (`kind`, `title`)
- **Data:** `GET {web}/_api/social.following/my/followed(types=4)`.
- **Filter:** op diepte binnen `/sites/liber` ([liberDepthOfUrl](src/common/liberApi.ts)): 1 voor een vak, 3 voor een module. Het oude script telde `/`-tekens. De nieuwe filter gaat ook goed met een slash aan het eind, `%20` of andere hoofdletters.
- **Ontvolgen:** `POST …/social.following/stopfollowing`. Het item verdwijnt zonder dat de pagina herlaadt.

**Liber – Alle vakken** (`title`, `exclude`)
- **Data:** de subsites van de root (ook als het webonderdeel op een subsite staat), behalve "Zoeken".
- **Volgen:** het plusje doet `POST …/social.following/follow`. Een gevolgd vak krijgt een vinkje. "Mijn vakken" op dezelfde pagina werkt zich meteen bij via een browser-event (`liber-followed-changed`). Resultaat 2 ("limiet bereikt") geeft een melding.
- **Editor Tools:** "Vak toevoegen", alleen op de root en met `manageSubwebs`.

**Snelheid: één aanvraag en een cache.** Op de rootpagina vroegen de oude scripts "wat volg ik?" drie keer op
(gemeten 15-12-2026: elk tot 1 s). De webonderdelen delen gelijktijdige aanvragen met dezelfde sleutel
(`shared` in [liberApi.ts](src/common/liberApi.ts)), dus nu één keer. Daarnaast bewaren ze elke lijst (gevolgde
sites, subsites, bestanden, links, studiewijzers) in de `localStorage` van de browser, per gebruiker en hooguit
7 dagen (`withCache`). Bij een volgend bezoek staat de lijst meteen op het scherm; de verse versie uit SharePoint
vervangt hem zodra die binnen is en verschilt. Lukt verversen niet, dan blijft de bewaarde lijst staan (met een
waarschuwing in de console). Volgen en ontvolgen wissen de bewaarde gevolgde sites, de Editor Tools wissen alles.
Gevolg: wat een ander verandert, verschijnt pas na dat verversen, een tel na het laden. De sitemap wordt niet
bewaard. Tests: [src/test/cache.test.tsx](src/test/cache.test.tsx).

### 7.5 Verschillen met het origineel, in het kort

- Sorteren werkt nu echt (natuurlijk, op naam). Vroeger was de volgorde die van de server.
- Geen limiet van 100 studiewijzers meer. De sitemap laadt pas als je hem openklapt, in plaats van bij elke paginaweergave alle subsites op te halen.
- Volgen en ontvolgen zonder herladen.
- Module verwijderen vraagt ook om de naam te typen. Een domein verwijderen kan niet meer vanaf de pagina; dat gaat via de standaard site-instellingen van SharePoint.
- Geen externe scripts of CDN's.

### 7.6 Rechten en beveiliging

- Alle verzoeken gaan met de rechten van de ingelogde gebruiker (gedelegeerd, via `SPHttpClient`). Er zijn geen sleutels, wachtwoorden of extra API-machtigingen nodig; het pakket vraagt er ook geen.
- De rechtencheck in de webonderdelen (`editListItems`, `manageSubwebs`) bepaalt alleen wat er **getoond** wordt. Wat iemand mag **doen**, controleert SharePoint zelf. Een leerling die de knop toch weet te bereiken, krijgt een 403.
- Geen verzoeken naar andere servers. Persoonlijke gegevens blijven binnen SharePoint; alleen de gevolgde sites van de gebruiker worden gelezen.

## 8. Wat het nieuwe systeem niet vervangt

| Onderdeel | Waarom niet | Stand |
|---|---|---|
| Masterpagina en haar scripts (menu, vertalingen, iframes, laadscherm) | werken nog | ongewijzigd |
| Lespagina's in `Paginas` | dit is inhoud, geen script | ongewijzigd; zie [§13](#13-bekende-problemen-buiten-deze-code) |
| Feedbackformulier in het menu (EmailJS) | stuk door certificaatfouten bij de externe dienst | buiten deze code |
| Google Analytics | Universal Analytics bestaat niet meer | buiten deze code |
| Sitesjablonen | bevatten nog de oude CEWP's | zie [§12.2](#122-nieuwe-vakken-domeinen-en-modules) |
| Hulpscripts die op geen pagina meer gebruikt worden (`SiteStructure_new.js`, `FolderNavigation.js`, `TOC.js` enz.) | niet in gebruik | niet nagebouwd |

## 9. De code controleren

Zo controleer je of deze code doet wat hij moet doen.

1. **Lees eerst** [liberApi.ts](src/common/liberApi.ts). Elke aanroep naar SharePoint staat daar. Controleer per webonderdeel of de URL's en velden overeenkomen met [§7.4](#74-per-webonderdeel-data-en-gedrag). Alle schrijfacties staan bij elkaar: `renameCurrentWeb`, `deleteCurrentWeb`, `createSubweb`, `followSite` en `stopFollowingSite`.
2. **Vergelijk het gedrag met het origineel** ([§5.2](#52-scripts-in-de-cewps)). De verschillen staan bewust in [§7.5](#75-verschillen-met-het-origineel-in-het-kort). Elk ander verschil is een fout of moet besproken worden.
3. **Draai de tests:**
   ```powershell
   npm install
   npm test
   ```
   - Er zijn 89 Jest-tests. Ze draaien tegen een **mock-Liber**: een nep-SharePoint ([src/test/mockLiber.ts](src/test/mockLiber.ts)) met echte Liber-namen ([liberMini.ts](src/test/fixtures/liberMini.ts)).
   - De mock legt schrijfacties vast in plaats van ze uit te voeren. Zo controleren de tests precies wat er naar SharePoint zou gaan, per rol: leerling, docent, beheerder.
   - Staan de exports `liber-data.json` en `liber-paginas.json` naast de repo, dan gaan ook alle 1306 echte modules door de mock.
   - De logica van het plaatsingsscript test je met `pwsh -File scripts/test/Test-LiberPlacement.ps1` (94 controles).
   - GitHub Actions draait alles bij elke push ([build.yml](.github/workflows/build.yml)), met ESLint (ook toegankelijkheid en React-hooks) en PSScriptAnalyzer zonder waarschuwingen. Zie [README.md](README.md), "Codestandaarden en linters".
4. **Bekijk het met echte data** in de hosted workbench (alleen lezen, zolang je geen Editor Tools gebruikt). Zie [README.md](README.md), "Testomgeving". Elk pad vóór `/_layouts/15/workbench.aspx` laat het webonderdeel op die subsite zien.
5. **Let bij de review vooral op:**
   - de schrijfacties en hun bevestigingsvragen;
   - de rechtencheck: wat is zichtbaar voor een leerling?;
   - het aantal verzoeken per pagina (throttling).

## 10. Uitrol

De uitrol heeft twee stappen. De details staan in [DEPLOY.md](DEPLOY.md).

1. **Het pakket installeren.** Een beheerder zet `liber-spfx.sppkg` in een app-catalogus. Het advies is een app-catalogus op de sitecollectie `/sites/liber`, zodat updates zonder tussenkomst van de beheerder kunnen.
2. **De webonderdelen op de pagina's zetten** met de PnP-scripts in [scripts/](scripts/README.md):
   - per wikipagina komt elk nieuw webonderdeel op de plek van de oude CEWP;
   - standaard een droogloop, met een back-up en een terugzetscript.

   Hiervoor is een app-registratie voor PnP PowerShell nodig (eenmalig, door een beheerder).

Het pakket bouwen: `npm run build` geeft `sharepoint/solution/liber-spfx.sppkg`. GitHub Actions maakt het ook bij elke push; het staat dan als artefact bij de run.

## 11. Betrouwbaar maken

| Maatregel | Waarom | Stand |
|---|---|---|
| Automatische tests tegen de mock-Liber, ook in CI | fouten vinden vóór ze in Liber staan | ✅ gebouwd (80 + 87 tests) |
| Test met de volledige export van Liber | gedrag op echte namen en aantallen | ✅ gebouwd (lokaal) |
| Afgeschermd testvak `ZZTestLiber` in Liber | schrijfacties (aanmaken, hernoemen, verwijderen, masterpagina) echt testen | ⏳ nog maken |
| Test als leerling (alleen leesrechten) | wat een leerling ziet en mag | ⏳ |
| Pakket op een kopie van een echte pagina, met de eigen stylesheet erbij | dubbele iconen of verkeerde opmaak opsporen | ⏳ |
| Stapsgewijze uitrol: testvak, één pilotvak, dan per vak | problemen klein houden | ⏳ (script kan het al) |
| Back-up per pagina en een terugzetscript | terug kunnen | ✅ gebouwd, nog niet tegen SharePoint getest |
| Code review door een tweede persoon (§9) | vier ogen | ⏳ |
| **Niet van één persoon afhankelijk** | continuïteit | ⏳ zie hieronder |

Het volledige testplan, met de zes lagen van unittest tot pilot, staat in [TESTPLAN.md](TESTPLAN.md).

**Continuïteit.** Liber moet blijven werken als de maker vertrekt.
- Zet de repo onder de GitHub-organisatie van de school (`Coornhert-Gymnasium` bestaat al).
- Zorg dat minstens twee mensen:
  - beheerder zijn van de app-catalogus;
  - eigenaar zijn van Liber;
  - de Client ID en de werkwijze kennen.

## 12. Onderhoud

### 12.1 Terugkerend

| Wanneer | Wat |
|---|---|
| Bij elke wijziging | `npm test` en GitHub Actions groen. Verhoog de versie in [package-solution.json](config/package-solution.json) (`solution.version`, en `features[0].version`). Installeer het nieuwe `.sppkg`, test op het testvak, en pas dan in de rest van Liber. Pagina's hoeven niet opnieuw geplaatst te worden. |
| Elk half jaar | `npm audit` en updates van afhankelijkheden. Controleer of de Node-versie nog wordt ondersteund (`engines` in `package.json`). |
| Jaarlijks | SPFx bijwerken naar de nieuwste versie (Microsoft ondersteunt oude versies beperkt). Na de upgrade alle tests en een ronde in de workbench. |
| Na Microsoft-aankondigingen | Het Message Center van Microsoft 365 volgen op wijzigingen aan klassieke pagina's, NoScript of SPFx. |
| Elk schooljaar | Een droogloop van het plaatsingsscript over heel Liber. Pagina's met status `te-doen` hebben weer oude CEWP's, bijvoorbeeld nieuwe subsites (zie hieronder). |
| Af en toe | Een nieuwe export van Liber voor de volledige test (`liber-data.json`, `liber-paginas.json`). |

### 12.2 Nieuwe vakken, domeinen en modules

De sitesjablonen ([§3.1](#31-sitesjablonen)) maken een startpagina **met de oude CEWP's**. Een vak, domein of module die na de overstap wordt aangemaakt (ook via de nieuwe Editor Tools) heeft dus eerst lege lijsten. Er zijn drie oplossingen:
1. **Na het aanmaken** het plaatsingsscript draaien voor die subsite:
   ```powershell
   .\Set-LiberWebParts.ps1 -ClientId <client-id> -Scope /sites/liber/{Vak}/{Domein}/{Module} -NoRecurse -Apply
   ```
2. **De sjablonen bijwerken**, zodat hun startpagina de nieuwe webonderdelen bevat. Dat is structureel beter. Het vraagt wel om het sjabloon opnieuw op te slaan en te testen.
3. **De Editor Tools uitbreiden**, zodat ze na het aanmaken zelf de webonderdelen plaatsen. Dit kan met dezelfde aanpak als het plaatsingsscript, maar dan vanuit de browser.

Tot een van de drie is ingevoerd, is optie 1 de werkwijze.

### 12.3 Mappen en namen

De webonderdelen tonen alleen de mappen `Compendium`, `Opdrachten` en `Toetsen` en de lijst `Handige links`. Hernoemt een docent een map of lijst, dan verdwijnt de inhoud uit beeld; er komt geen foutmelding. Leg docenten daarom uit dat deze namen vast zijn.

## 13. Bekende problemen buiten deze code

| Probleem | Omvang | Mogelijke oplossing |
|---|---|---|
| Ingesloten Office-weergave (`action=embedview`) bleef wit in een test; een gewone weergave (`?web=1`) werkte wel | 242 pagina's | eerst nagaan in een gewone browser, op school en thuis |
| Verwijzingen naar `liber.coornhert-gymnasium.nl` (server reageert niet) | 25 pagina's, 37 adressen | voorvoegsel `https://liber.coornhert-gymnasium.nl/coornhert-online/content/` vervangen door `/sites/liber/content/`; een steekproef vond alle bestanden terug |
| Lege vensters in lespagina's | 19 pagina's | met de hand bekijken |
| Feedbackformulier (EmailJS) | menu | vervangen door bijvoorbeeld een Forms-link |
| Google Analytics UA | masterpagina | weghalen of vervangen |

## 14. Naslag

**Bestanden buiten de repo** (map erboven):

| Bestand | Inhoud |
|---|---|
| `Liber-structuur-en-scripts.md` | de oorspronkelijke analyse, met de volledige broncode van alle oude scripts en stylesheets |
| `liber-data.json` | export van de subsiteboom met bibliotheken, bestanden en links; `~/` = `/sites/liber/` |
| `liber-paginas.json` | export van de Paginas per subsite |

**Testpagina's**

| Situatie | Pad |
|---|---|
| Module met documenten en links | `/sites/liber/Natuurkunde/Onderbouw/Licht` |
| Domein = module | `/sites/liber/Natuurkunde/C1Dynamica/C1Dynamica` |
| Domein met 12 modules | `/sites/liber/Natuurkunde/Onderbouw` |
| Vak met studiewijzers | `/sites/liber/Natuurkunde` |
| Module met veel Paginas en insluitdocumenten | `/sites/liber/Biologie/Geneticaenerfelijkheid/DNARNAeneiwitsynthese` |
| Lespagina met de oude externe server | `/sites/liber/Duits/GrammatikUnterstufeA1A2/A1Telwoorden/Paginas/Compendium/A1 Telwoorden tot 100.aspx` |
| Lege module | `/sites/liber/Natuurkunde/AVaardigheden/Testmodule1` |

**Begrippen**

| Begrip | Betekenis |
|---|---|
| CEWP | Content Editor Web Part (Inhoudseditor): klassiek webonderdeel dat HTML toont, vroeger ook met scripts |
| NoScript | SharePoint-instelling die eigen scripts in pagina's blokkeert |
| SPFx | SharePoint Framework: de ondersteunde manier om eigen code als app-pakket in SharePoint te draaien |
| `.sppkg` | het app-pakket van SPFx |
| App-catalogus | de SharePoint-bibliotheek waarin app-pakketten worden geïnstalleerd (voor de hele tenant of per sitecollectie) |
| Hosted workbench | `{site}/_layouts/15/workbench.aspx`: testpagina die webonderdelen van een lokale ontwikkelserver laadt, met echte data |
| PnP PowerShell | PowerShell-module van de Microsoft-gemeenschap om SharePoint vanuit scripts te beheren |
| Wikipagina | klassieke SharePoint-pagina met tekst in `WikiField` en webonderdelen in een verborgen zone |
