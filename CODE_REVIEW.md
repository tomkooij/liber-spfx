# Code Review – `liber-spfx`

**Datum:** 15 december 2026  
**Scope:** Volledige review van de repository `liber-spfx` op basis van [`LIBER.md`](LIBER.md), [`DEPLOY.md`](DEPLOY.md), [`TESTPLAN.md`](TESTPLAN.md), alle TypeScript/React-broncode (`src/`), configuratie, CI (`.github/workflows/build.yml`) en de PnP PowerShell-plaatsingsscripts (`scripts/`).

---

## 1. Samenvatting en eindoordeel

**Oordeel: Goed ontworpen, degelijk gebouwd en uitzonderlijk goed gedocumenteerd — maar nog niet rijp voor directe uitrol zonder eerst de kritieke SharePoint/NoScript-aannames te verifiëren en een klein aantal concrete bugs op te lossen.**

### Sterke punten
- **Heldere architectuur:** Alle SharePoint-REST-aanroepen zijn gecentraliseerd in één bestand ([`src/common/liberApi.ts`](src/common/liberApi.ts)). De zes webonderdelen zijn klein, leesbaar en werken relatief aan `pageContext.web`.
- **Beveiliging en privacy:** Geen externe CDN's, geen jQuery/Font Awesome, geen hardcoded secrets en geen extra API-machtigingen. Alles draait met de gedelegeerde rechten van de ingelogde gebruiker (`SPHttpClient`). `npm audit --omit=dev` rapporteert **0 kwetsbaarheden**.
- **Uitstekende testbasis:**
  - `npx heft test`: **80/80 Jest-tests geslaagd**, inclusief `fullDump.test.ts` over alle 1.306 echte Liber-modules.
  - `scripts/test/Test-LiberPlacement.ps1`: **87/87 controles geslaagd** (inclusief syntaxcontrole van alle PowerShell-scripts).
  - Alle zes component-ID's in de `*.manifest.json`-bestanden komen exact overeen met [`scripts/liber-webparts.json`](scripts/liber-webparts.json) en [`LIBER.md`](LIBER.md).
- **Veilige ontwerpkeuzes:** Standaard droogloop in het plaatsingsscript, expliciete bevestiging (`ALLES`/`ja`), back-up per pagina, extra naambevestiging bij *Module verwijderen* en lazy-loading met concurrency-limiet (`mapLimited`) voor de sitemap.
- **Documentatie:** [`LIBER.md`](LIBER.md), [`DEPLOY.md`](DEPLOY.md), [`TESTPLAN.md`](TESTPLAN.md) en [`scripts/README.md`](scripts/README.md) zijn helder, eerlijk over onzekerheden en direct bruikbaar voor overdracht.

### Belangrijkste aandachtspunten
1. **Drie grote SharePoint-onzekerheden (nog niet live getest):** (a) `ClientSideWebPart`-XML op klassieke wikipagina's, (b) `MasterUrl`/`CustomMasterUrl` wijzigen via REST onder NoScript, en (c) CSS-botsingen met de bestaande Liber-stylesheet van `SPEYK.master`.
2. **Concrete codebugs** in foutafhandeling (`readJson` met `odata=verbose`), case-sensitive padvergelijking (`getStudyGuides`), ontbrekende beveiliging in `Restore-LiberPages.ps1` en `LiberEditorTools.tsx`, en dubbele API-aanroepen op de rootpagina.
3. **Operationeel risico bij nieuwe subsites:** Nieuwe vakken/domeinen/modules via Editor Tools krijgen nog de oude, geblokkeerde CEWP's uit de sitesjablonen.

---

## 2. Bevindingen per ernstniveau

### Kritiek / Hoog (oplossen of verifiëren vóór pilot)

#### H1. `createSubweb()` wijzigt `MasterUrl`/`CustomMasterUrl` via REST — grote kans op HTTP 403 onder NoScript
- **Locatie:** [`src/common/liberApi.ts`](src/common/liberApi.ts#L323-L331)
- **Probleem:** Na `webinfos/add` doet `createSubweb` een `MERGE` op `{newWeb}/_api/web` met `{ MasterUrl: LIBER_MASTER, CustomMasterUrl: LIBER_MASTER }`. Onder SharePoint Online **NoScript** staan de rechtenbits `AddAndCustomizePages` en `ApplyThemeAndBorder` op `0`, zelfs voor site-eigenaren. SharePoint weigert dan het instellen van een custom masterpage via REST met HTTP 403.
- **Gevolg:** De subsite wordt wél aangemaakt, maar de functie gooit een foutmelding en laat een subsite achter zonder Liber-opmaak (en zonder nieuwe SPFx-webonderdelen, zie R3).
- **Voorstel:**
  1. Test dit als eerste in `ZZTestLiber` (scenario's V1/D1/M1 uit `TESTPLAN.md`).
  2. Controleer of de Publishing-instelling *"Masterpagina van de bovenliggende site overnemen"* op de sitecollectie de masterpagina automatisch al instelt bij nieuwe subsites.
  3. Behandel een 403 op de masterpage-`MERGE` niet als harde crash, maar toon een duidelijke waarschuwing met directe link naar de nieuwe subsite.

#### H2. `New-LiberWebPartXml` gebruikt mogelijk niet het juiste klassieke `ClientSideWebPart`-XML-formaat
- **Locatie:** [`scripts/LiberPlacement.psm1`](scripts/LiberPlacement.psm1#L54-L102)
- **Probleem:** `New-LiberWebPartXml` stopt een HTML-wrapper (`<div data-sp-webpart="" data-sp-webpartdata="...">` — het *modern canvas*-formaat) in `<property name="ClientSideWebPartData">`. Klassieke SharePoint-pagina's die `Microsoft.SharePoint.WebPartPages.ClientSideWebPart` exporteren gebruiken vaak andere property-namen/formaten (zoals `WebPartId`, `WebPartData` als directe JSON, `PropertiesJson` en `HostProperties`).
- **Gevolg:** `ImportWebPart` kan falen of een leeg/kapot webonderdeel op de pagina plaatsen.
- **Voorstel:** Voer stap 2 uit [`scripts/README.md`](scripts/README.md) (**handmatig één Liber-webonderdeel op een testpagina zetten en exporteren met `Get-LiberPageWebParts.ps1 -ExportFolder`**) uit als verplichte go/no-go-controle vóór de eerste `-Apply`. Pas `New-LiberWebPartXml` en `Get-ClientSideComponentId` exact aan op de geëxporteerde XML.

#### H3. `readJson()` geeft `[object Object]` bij fouten op `odata=verbose`-aanroepen
- **Locatie:** [`src/common/liberApi.ts`](src/common/liberApi.ts#L38-L50) (en aanroepen op r. 366–408)
- **Probleem:** `getFollowedSites`, `followSite` en `stopFollowingSite` gebruiken `VERBOSE`-headers (`application/json;odata=verbose`). SharePoint retourneert foutmeldingen bij `odata=verbose` als:
  ```json
  { "error": { "code": "...", "message": { "lang": "nl-NL", "value": "Foutmelding" } } }
  ```
  In `readJson()` staat echter:
  ```ts
  detail = body?.['odata.error']?.message?.value ?? body?.error?.message ?? '';
  ```
  Omdat `body.error.message` een object is, wordt de foutmelding aan de gebruiker: `HTTP 500: [object Object]`.
- **Voorstel:** Vervang regel 43 door:
  ```ts
  detail =
    body?.['odata.error']?.message?.value ??
    body?.error?.message?.value ??
    (typeof body?.error?.message === 'string' ? body.error.message : '');
  ```
  Verwijder tevens de dubbele lokale `verbose`-constante in `createSubweb` (r. 293–297) en hergebruik de module-brede `VERBOSE` + `readJson` (r. 312–321).

#### H4. Kans op CSS-botsingen en dubbele iconen met de bestaande Liber-stylesheet op klassieke pagina's
- **Locatie:** [`src/common/Liber.module.scss`](src/common/Liber.module.scss), [`src/webparts/liberFollowed/components/LiberFollowed.tsx`](src/webparts/liberFollowed/components/LiberFollowed.tsx#L89-L98), [`src/webparts/liberAllCourses/components/LiberAllCourses.tsx`](src/webparts/liberAllCourses/components/LiberAllCourses.tsx#L112-L127)
- **Probleem:** De webonderdelen hergebruiken bewust de oude globale ID's en klassen (`.listContentFollowingSocial`, `#weblistContent-link`, `#Results-Compendium-Header`, enz.) zodat de stylesheet uit `SPEYK.master` meewerkt. De oude stylesheet zet echter Font Awesome-iconen via `::after` en gebruikt o.a. `text-indent: -5000px`. In combinatie met de nieuwe inline SVG's kan dat leiden tot dubbele iconen of onzichtbare knoppen (ook gesignaleerd in `TESTPLAN.md` P4).
- **Voorstel:** Voeg binnen `.liber :global` defensieve resets toe op `.listContentFollowingSocial` (o.a. `text-indent: 0 !important;` en `&::before, &::after { content: none !important; }`) en verifieer op een kopie van een echte klassieke pagina.

---

### Midden (aanbevolen om op te lossen vóór brede uitrol)

#### M1. `Restore-LiberPages.ps1` mist bevestigingsvraag, `CheckedOut`-controle en veilige rollback
- **Locatie:** [`scripts/Restore-LiberPages.ps1`](scripts/Restore-LiberPages.ps1#L47-L89)
- **Probleem:**
  1. In tegenstelling tot `Set-LiberWebParts.ps1` vraagt `-Apply` **niet** om bevestiging; alle back-upmappen worden direct teruggezet.
  2. Er wordt niet gecontroleerd of een pagina uitgecheckt is (`$page.CheckedOut`).
  3. Bij het falen van `Set-WikiHtml` (r. 83) wordt `Remove-PageWebParts` aangeroepen zonder `try/catch`; als die rollback faalt, gaat de oorspronkelijke foutmelding (`$wikiError`) verloren.
- **Voorstel:** Voeg een bevestigingsprompt (`-Force` om over te slaan), een `CheckedOut`-check en een `try/catch` rond `Remove-PageWebParts` toe (conform `Set-LiberWebParts.ps1`).

#### M2. `Set-WikiHtml` gebruikt `UpdateOverwriteVersion()` — geen SharePoint-versiegeschiedenis als vangnet
- **Locatie:** [`scripts/LiberSharePoint.psm1`](scripts/LiberSharePoint.psm1#L127-L133)
- **Probleem:** `UpdateOverwriteVersion()` overschrijft de huidige versie van `Introductiepagina.aspx` zonder een nieuwe versie aan te maken. Omdat `Restore-LiberPages.ps1` onder NoScript geweigerd kan worden bij het terugplaatsen van CEWP's, is het ontbreken van versiegeschiedenis in SharePoint een onnodig verlies van een tweede vangnet én audittrail.
- **Voorstel:** Gebruik `$Item.Update()` in plaats van `$Item.UpdateOverwriteVersion()`.

#### M3. `LiberEditorTools.tsx`: ontbrekende niveau-guard bij verwijderen, knoppen niet disabled bij `busy`, en rechtenverschil
- **Locatie:** [`src/webparts/liberEditorTools/LiberEditorTools.tsx`](src/webparts/liberEditorTools/LiberEditorTools.tsx#L14-L106)
- **Probleem:**
  1. **Geen niveau-guard:** Als het webonderdeel per ongeluk op de root, een vak of een domein staat, probeert `doDelete()` de huidige subsite te verwijderen. (SharePoint blokkeert het verwijderen van een site met subsites, maar een leeg vak of domein kan wel degelijk verdwijnen.)
  2. **Dubbel klikken:** De knoppen *"Hernoemen"* en *"Module verwijderen"* krijgen geen `disabled={!!busy}` en `doRename`/`doDelete` hebben geen `if (busy) return;` (in tegenstelling tot `StructureEditorTools.tsx`).
  3. **Rechtenverschil:** Zichtbaarheid is gekoppeld aan `SPPermission.editListItems` (Bijdragen), maar hernoemen en verwijderen van een subsite vereist `SPPermission.manageWeb`. Gebruikers met alleen Bijdragen zien knoppen die een 403 opleveren.
- **Voorstel:** Voeg `getLiberLevel(context) >= 3` toe als voorwaarde voor *Module verwijderen*, disable knoppen tijdens `busy`, en overweeg hernoemen/verwijderen te koppelen aan `SPPermission.manageWeb` (terwijl de beheerlinks naar Documenten/Paginas/Links onder `editListItems` blijven).

#### M4. `Set-LiberWebParts.ps1`: dubbele interactieve login en onzuivere `-Scope`-prefixcheck
- **Locatie:** [`scripts/Set-LiberWebParts.ps1`](scripts/Set-LiberWebParts.ps1#L84-L86), [`scripts/Set-LiberWebParts.ps1`](scripts/Set-LiberWebParts.ps1#L146-L158), [`scripts/LiberPlacement.psm1`](scripts/LiberPlacement.psm1#L195-L202)
- **Probleem:**
  1. Zonder `-NoRecurse` roept het script eerst `Connect-LiberSite` (r. 146) én daarna nogmaals `Connect-PnPOnline -Interactive` (r. 155) aan — twee inlogprompts voor de gebruiker.
  2. `$startRel.StartsWith($siteRel, ...)` (r. 84) en `$web.StartsWith($site, ...)` (`LiberPlacement.psm1` r. 200) accepteren ook `/sites/liber2` wanneer `$siteRel` `/sites/liber` is.
  3. `Get-PnPSubWeb -Recurse` over 1.641 subsites gebruikt niet de eigen `Invoke-Query` retry-lus.
- **Voorstel:** Hergebruik één PnP-connectie (of lees subsites recursief via `Get-WebContext` + `Invoke-Query`) en controleer prefixen met `($path -ieq $site) -or $path.StartsWith("$site/", [StringComparison]::OrdinalIgnoreCase)`.

#### M5. `getStudyGuides()` gebruikt hoofdlettergevoelige `startsWith(prefix)`
- **Locatie:** [`src/common/liberApi.ts`](src/common/liberApi.ts#L238-L265)
- **Probleem:** `fileRef.startsWith(prefix)` is hoofdlettergevoelig. SharePoint-URL's zijn hoofdletterongevoelig en `LIBER.md` §3 meldt expliciet inconsistente hoofdletters in Liber-URL's. Als de casing van `FileRef` afwijkt van `web.serverRelativeUrl`, valt de mapstructuur weg en verschijnen alle bestanden plat onderaan de lijst.
- **Voorstel:** Vergelijk met `fileRef.toLowerCase().startsWith(prefix.toLowerCase())`.

#### M6. Dubbele `social.following`-aanroepen en mogelijke race condition op de rootpagina
- **Locatie:** [`src/webparts/liberFollowed/components/LiberFollowed.tsx`](src/webparts/liberFollowed/components/LiberFollowed.tsx#L33-L69), [`src/webparts/liberAllCourses/components/LiberAllCourses.tsx`](src/webparts/liberAllCourses/components/LiberAllCourses.tsx#L61-L90)
- **Probleem:**
  1. Op de rootpagina staan drie webonderdelen (*Mijn modules*, *Mijn vakken*, *Alle vakken*) die alle drie tegelijk `GET /_api/social.following/my/followed(types=4)` uitvoeren bij het laden, én nogmaals alle drie bij elke klik via `notifyFollowedChanged()` (6 requests per klik, inclusief het webonderdeel dat zijn eigen state net optimistisch had bijgewerkt).
  2. In `LiberAllCourses.tsx` (r. 61–74) annuleert een nieuwe `load()`-aanroep de vorige lopende request niet (in tegenstelling tot `LiberFollowed.tsx` r. 44–48). Bij snel achter elkaar klikken kan een trager ouder antwoord een nieuwere state overschrijven.
- **Voorstel:** Maak een kleine gedeelde cache/in-flight deduplicatie op `window` (of geef de bijgewerkte URL/actie mee in `CustomEvent.detail`), en voeg per-call annulering toe in `LiberAllCourses.tsx`.

---

### Laag (kleine bugs, codekwaliteit, UX en toegankelijkheid)

| # | Locatie | Bevinding | Voorstel |
|---|---|---|---|
| L1 | [`LiberModuleFiles.tsx`](src/webparts/liberModuleFiles/components/LiberModuleFiles.tsx#L66) | Tooltip op de tweede link zegt altijd `"Klik hier om te openen in Office app"`, ook bij PDF-bestanden. | Gebruik `links.appKind === 'pdf' ? 'Klik hier om PDF te openen' : 'Klik hier om te openen in Office app'`. |
| L2 | [`StructureEditorTools.tsx`](src/webparts/liberSubsites/components/StructureEditorTools.tsx#L110) | `${web.absoluteUrl}/Vakinhoud` stript geen afsluitende `/` (elders wel gedaan). | Gebruik `${web.absoluteUrl.replace(/\/$/, '')}/Vakinhoud`. |
| L3 | [`SiteMap.tsx`](src/webparts/liberSubsites/components/SiteMap.tsx#L22-L25) | `mounted.current` wordt in cleanup op `false` gezet maar niet op `true` bij mount; dit faalt onder React 18 StrictMode. | Zet `mounted.current = true;` aan het begin van de `useEffect`. |
| L4 | [`LiberLinks.tsx`](src/webparts/liberLinks/LiberLinks.tsx#L37) | `href={link.url}` valideert het URL-protocol niet (SharePoint filtert zelf meestal al, maar defense-in-depth ontbreekt). | Accepteer alleen `http:`, `https:` of relatieve paden (`/`); filter overige protocollen zoals `javascript:`. |
| L5 | [`LiberAllCourses.tsx`](src/webparts/liberAllCourses/components/LiberAllCourses.tsx#L104) | Gebruikt niet-gedefinieerde CSS-klasse `Results-AllCourses-List-Item` voor de lege status. | Gebruik `id="weblistContent-link"` of definieer de klasse in `Liber.module.scss`. |
| L6 | [`fileLinks.ts`](src/common/fileLinks.ts#L15-L22) | Office-bestanden met macro's (`.docm`, `.xlsm`, `.pptm`) staan niet in `OFFICE` en krijgen geen `?web=1`/app-link. | Voeg `docm`, `xlsm`, `pptm` toe als die in Liber voorkomen. |
| L7 | [`liberApi.ts`](src/common/liberApi.ts#L275) | `LIBER_MASTER` is hardcoded op `/sites/liber/_catalogs/masterpage/SPEYK.master`. | Leid het pad af van `context.pageContext.site.serverRelativeUrl`, zodat het ook op een andere sitecollectie/dev-tenant werkt. |
| L8 | [`LiberPlacement.psm1`](scripts/LiberPlacement.psm1#L108) | `Get-WikiWebPartIds` matcht alleen dubbele quotes (`id="div_..."`). | Match zowel enkele als dubbele quotes (`id=["']div_(...)["']`). |
| L9 | [`Liber.module.scss`](src/common/Liber.module.scss#L39) | Witte tekst op `#b4d200` (Toetsen-balk) heeft contrast ~1.8:1 (WCAG AA vereist ≥ 4.5:1). | Overweeg donkere tekst (`#1a1a1a`) of donkerder groen (`#6b7f00`) op de Toetsen-balk (beslissing B5 in `TESTPLAN.md`). |
| L10 | [`LiberSubsites.tsx`](src/webparts/liberSubsites/components/LiberSubsites.tsx#L55) e.a. | Herhaald gebruik van `id="weblistContent-link"` op elk `<li>`-element veroorzaakt dubbele ID's in de DOM. | Bewust overgenomen voor de oude stylesheet; noteer dit zodat het kan worden opgeschoond zodra de oude stylesheet wordt uitgefaseerd. |
| L11 | [`package-solution.json`](config/package-solution.json#L9-L15) | `developer`-velden (`name`, `websiteUrl`, `privacyUrl`) zijn leeg. | Vul gegevens van Coornhert Gymnasium in vóór productie-installatie. |
| L12 | `npm test` (`heft test --clean`) | Tijdens deze review trad één keer een `ENOENT` op in `lib-commonjs` tijdens `heft test --clean` op Windows, terwijl `npx heft test` direct daarna 80/80 slaagde. | Houd in de gaten of `heft test --clean` op Windows een incidentele race/file-lock geeft (bijv. door Defender/indexer). |

---

## 3. Risicomatrix

| ID | Risico | Kans | Impact | Status / Mitigatie |
|---|---|---|---|---|
| **R1** | **Masterpagina instellen via REST faalt onder NoScript (HTTP 403)** | Hoog | Hoog | Nog niet live getest. Direct testen in `ZZTestLiber` (H1). |
| **R2** | **`ClientSideWebPart`-XML wijkt af van SharePoint-export op klassieke pagina's** | Hoog | Hoog | `Get-LiberPageWebParts.ps1 -ExportFolder` uitvoeren op handmatig geplaatst webonderdeel (H2). |
| **R3** | **Nieuwe vakken/domeinen/modules krijgen oude CEWP's uit sitesjablonen** | Zeker | Middel | Structureel oplossen door de 3 sitesjablonen bij te werken (zie `LIBER.md` §12.2) of melding tonen na aanmaken. |
| **R4** | **CSS-conflicten / dubbele iconen met `SPEYK.master`-stylesheet** | Middel | Middel | Defensieve CSS-resets toevoegen (H4) en testen op kopie van klassieke pagina (`TESTPLAN.md` P4). |
| **R5** | **Terugzetten (`Restore-LiberPages.ps1`) wordt geblokkeerd door NoScript** | Hoog | Middel | `$Item.Update()` gebruiken i.p.v. `UpdateOverwriteVersion()` (M2) en terugzetten testen in `ZZTestLiber`. |
| **R6** | **Microsoft faseert klassieke pagina's / custom masterpages verder uit** | Middel | Hoog | SPFx-webonderdelen werken nu al op moderne pagina's (`SharePointWebPart`), wat een toekomstige migratie vergemakkelijkt. |
| **R7** | **Bundelgrootte / laadtijd op modulepagina (5 SPFx-webonderdelen)** | Laag–Middel | Laag | Alle 6 bundels delen `liberApi.ts` en `Liber.module.scss` (wordt nu per bundel meegebundeld). Meten in productie (`TESTPLAN.md` §6.2). |
| **R8** | **Continuïteit / bus factor (1 beheerder)** | Middel | Hoog | Repo onder `Coornhert-Gymnasium` zetten en minstens 2 mensen toegang geven tot app-catalogus, Liber-beheer en Client ID (`LIBER.md` §11). |
| **R9** | **Stille uitval bij hernoemde mappen/lijsten (`Documenten`/`Compendium`)** | Laag | Middel | `404` geeft stil een lege lijst. Overweeg voor editors (`editListItems`) een subtiele hint te tonen wanneer de bibliotheek/map niet bestaat. |

---

## 4. Concrete voorstellen (geprioriteerde roadmap)

### Fase 1 – Direct oplossen vóór de eerste live test (kleine codefixes, ~1–2 uur)
1. **Fix `readJson()`** voor `odata=verbose`-fouten en verwijder de dubbele `verbose`-constante in `liberApi.ts` (H3).
2. **Fix case-insensitive `startsWith`** in `getStudyGuides()` (M5).
3. **Hardening van `LiberEditorTools.tsx`**: niveau-guard (`getLiberLevel >= 3`) op verwijderen, `disabled={!!busy}` op knoppen en `if (busy) return;` in handlers (M3).
4. **Hardening van `Restore-LiberPages.ps1`**: bevestigingsprompt bij `-Apply`, `CheckedOut`-check en `try/catch` rond rollback (M1).
5. **Fix `Set-LiberWebParts.ps1` & `LiberPlacement.psm1`**: dubbele login opruimen, strikte prefixcheck (`/`-grens), en `$Item.Update()` overwegen i.p.v. `UpdateOverwriteVersion()` (M2, M4).
6. **Kleine polish:** PDF-tooltip (L1), trailing slash bij `Vakinhoud` (L2), `SiteMap` `mounted`-ref (L3), URL-protocolcheck in `LiberLinks` (L4), `LIBER_MASTER` dynamisch op basis van `site.serverRelativeUrl` (L7).

### Fase 2 – Verificatie in `ZZTestLiber` (verplichte gates vóór pilot)
1. **App-catalogus op `/sites/liber`** aanvragen bij ICT-beheer + Entra ID app-registratie voor PnP PowerShell.
2. **XML-gate (H2):** Plaats één webonderdeel handmatig op een klassieke testpagina, exporteer de XML met `Get-LiberPageWebParts.ps1`, en lijn `New-LiberWebPartXml` daar 100% op uit.
3. **NoScript-gate (H1):** Test `createSubweb` (vak/domein/module aanmaken) in `ZZTestLiber` en stel vast of `MasterUrl`/`CustomMasterUrl` via REST werkt of een 403 geeft.
4. **CSS-gate (H4):** Controleer op een kopie van een echte klassieke module- en rootpagina of de iconen en kleuren goed samengaan met `SPEYK.master`.
5. **Leerling-test:** Test met een echt account met alleen leesrechten (geen Editor Tools, wel volgen/ontvolgen, geen 403's).

### Fase 3 – Na geslaagde pilot / structurele verbeteringen
1. **Sitesjablonen bijwerken (`LIBER.md` §12.2):** Vervang de oude CEWP's in de drie sitesjablonen (Vak, Domein, Module) door de nieuwe SPFx-webonderdelen, zodat docenten zonder handmatige script-run nieuwe modules kunnen aanmaken.
2. **Rootpagina-requests dedupliceren (M6):** Deel de `getFollowedSites()`-call tussen *Mijn modules*, *Mijn vakken* en *Alle vakken* (en voeg request-annulering toe in `LiberAllCourses.tsx`).
3. **Klikbare bestandsnamen (UX):** In `LiberModuleFiles.tsx` zijn nu alleen de kleine iconen klikbaar; overweeg ook de bestandsnaam klikbaar te maken (opent in nieuw tabblad, gelijk aan het ↗-icoon), wat vooral op iPad/mobiel veel prettiger werkt.
4. **Editor-hint bij ontbrekende map/lijst (R9):** Toon alleen aan gebruikers met `editListItems` een korte hint (*"Map `Documenten/Compendium` niet gevonden"*) wanneer een 404 optreedt.
5. **Toegankelijkheid & continuïteit:** Beslis over contrast van de Toetsen-balk (L9), vul `package-solution.json` aan (L11), en borg overdracht onder de GitHub-organisatie `Coornhert-Gymnasium` (R8).
