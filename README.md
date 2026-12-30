# liber-spfx – SPFx-vervanging voor de Liber-scripts

SPFx 1.24.2 (Heft, React 18, Node 22/24). Vervangt de CEWP-scripts op de **root-, vak-, domein- en modulepagina's**
(`.../SitePages/Introductiepagina.aspx`), die vanaf 11 december 2026 stuk waren doordat SharePoint de scripts niet meer vertrouwde. Eind december heeft het beheer dat hersteld, zonder deze code
(zie [`LIBER.md` §6.2](LIBER.md#62-stand-op-30-december-2026)). Zie `../Liber-structuur-en-scripts.md` voor de achtergrond.

**Nieuw hier?** Lees eerst [`LIBER.md`](LIBER.md): hoe Liber op SharePoint is opgebouwd, waarom het stukging, wat deze code vervangt,
hoe je de code controleert en wat er aan onderhoud nodig is.
Voor de SharePoint-beheerder: [`PLAN-BEHEER.md`](PLAN-BEHEER.md), het voorstel in twee pagina's.

## Webonderdelen (groep "Liber")

| Webonderdeel | Vervangt | Data (REST, relatief aan de huidige subsite) |
|---|---|---|
| Liber – Compendium / Opdrachten / Toetsen (`LiberModuleFiles`, eigenschap `category`) | `loadFilesCompendium.js`, `loadFilesOpdrachten.js`, `loadFilesToetsen.js` | `Documenten/{X}` en `Paginas/{X}`, recursief (CAML `RecursiveAll` + `FolderServerRelativeUrl`) |
| Liber – Links (`LiberLinks`) | `HandigeLinks.js` | `Handige links`, CAML uit weergave "Alle koppelingen" |
| Liber – Editor Tools (`LiberEditorTools`) | `EditorTools.js` | rechtencheck `editListItems`; hernoemen/verwijderen via `_api/web` |
| Liber – Domeinen / Modules (`LiberSubsites`, eigenschap `mode`) | `SiteStructure.js` (vak- en domeinpagina) | `_api/web/webs`; op een vak ook `Vakinhoud` (studiewijzers) en de sitemap |
| Liber – Mijn modules / Mijn vakken (`LiberFollowed`, eigenschap `kind`) | `FollowedModules.js`, `FollowedCourses.js` (root) | `_api/social.following/my/followed(types=4)`; ontvolgen via `stopfollowing` |
| Liber – Alle vakken (`LiberAllCourses`, eigenschap `exclude`) | `SiteStructureAlleVakken.js` (root) | `_api/web/webs` van de root; volgen via `social.following/follow` |

`LiberSubsites` kiest zelf de modus: op een vak (`/sites/liber/{Vak}`) "Domeinen", met studiewijzers en sitemap;
op een domein "Modules". Voor gebruikers met `manageSubwebs` toont het Editor Tools:
op een vak "Domein toevoegen" en een link naar Vakinhoud, op een domein "Domein hernoemen" en "Module toevoegen".
Nieuwe subsites krijgen het Liber-sjabloon (§2.1 van de beschrijving), taal 1043, de rechten van de bovenliggende site en daarna de Liber-masterpagina.

Verschillen met `SiteStructure.js`:
- Studiewijzers: geen limiet van 100 meer. Mappen staan dicht en klappen open bij een klik, net als vroeger.
- Sitemap: wordt pas opgehaald bij het openklappen, twee niveaus diep (domein → module), maximaal 4 verzoeken tegelijk.
  Het origineel crawlde bij elke paginaweergave recursief alle subsites.
- Bij meer dan 10 subsites twee kolommen (vanaf 600px breed).

Rootpagina:
- **Mijn modules / Mijn vakken** tonen de sites die je volgt (de ster "Volgen" van SharePoint) op moduleniveau (3 diep) of vakniveau (1 diep).
  Het kruisje stopt met volgen, zonder de pagina te herladen.
- **Alle vakken** toont alle vakken behalve "Zoeken". Het plusje volgt een vak; een vak dat je al volgt krijgt een groen vinkje.
  "Mijn vakken" op dezelfde pagina werkt zich dan meteen bij (het oude script herlaadde de hele pagina).
- Voor gebruikers met `manageSubwebs` toont "Alle vakken" op de root Editor Tools met "Vak toevoegen" (sjabloon `Vaksite template`).

Gedrag t.o.v. het origineel:
- Zelfde id's/klassen (`Results-Compendium-Header`, `Results-Toetsen-List-Item`, `#HorizontalTiles .tile`, `EditorBlock-…`),
  dus op een klassieke pagina werkt de Liber-stylesheet mee. De stijl zit ook in de bundle (`src/common/Liber.module.scss`), want de workbench laadt de Liber-stylesheet niet.
- Sorteren: natuurlijk op bestandsnaam ("C2" vóór "C10"). Het oude sorteren op `Title`/`Volgorde` werkte niet.
- Office-bestanden: ↗ opent in de browser (`?web=1`), het W/X/P-icoon opent de desktop-app (`ms-word:ofe|u|…`). Pdf opent in een nieuw tabblad.
- Paginas-items die pdf/Office zijn krijgen ook het app-icoon.
- Font Awesome en jQuery zijn vervangen door inline-SVG en React: geen externe scripts.
- Module verwijderen vraagt naast de bevestiging ook om de modulenaam te typen.

## Automatische tests (mock-Liber)

```powershell
npm test
```

Jest draait de unittests en componenttests tegen een **mock-Liber**: een nep-SharePoint (`src/test/mockLiber.ts`)
die de REST-aanroepen beantwoordt uit een kleine boom met echte Liber-namen (`src/test/fixtures/liberMini.ts`).
Schrijfacties (hernoemen, verwijderen, subsites aanmaken, volgen) gaan niet naar SharePoint: de mock legt ze vast,
zodat de tests precies kunnen controleren wat er verstuurd zou worden. Er is geen tenant of inlog nodig.

- Rollen: `mockContext(mock, pad, 'leerling' | 'docent' | 'beheerder')`.
- Fouten nabootsen: `mock.fail(/Vakinhoud/, 500)`; vertraging: `mock.delayMs`.
- Staan `../liber-data.json` en `../liber-paginas.json` naast de repo, dan draait `src/test/fullDump.test.ts`
  ook alle 1306 modules van de echte dump door de mock. Zonder dump (zoals op GitHub) wordt die test overgeslagen.
- `@microsoft/sp-http` en `@microsoft/sp-page-context` laden buiten SharePoint niet; `config/jest.config.json`
  vervangt ze in tests door kleine stand-ins (`src/test/stubs`).

### De mock-Liber in de browser bekijken

```powershell
npm run mock
```

Bouwt het project (`heft build`) en opent op <http://127.0.0.1:8765/> een lokale pagina (`mock/`) met de echte
webonderdelen tegen dezelfde mock-Liber. Bovenin kies je de rol (leerling, docent, beheerder) en ga je naar een
vak, domein of module. Per niveau staan dezelfde webonderdelen als `scripts/liber-webparts.json` plaatst, in de
opbouw van de echte Introductiepagina.aspx (root drie kolommen, verder één), onder een nagebouwde kop van de
masterpagina; "namen webonderdelen" zet hun namen erboven. Links naar Liber-sites
openen de bijbehorende pagina in de mock; voor bestanden en externe links meldt de pagina alleen het adres.

- Data: de echte dump (`../liber-data.json`, `../liber-paginas.json`) als die naast de repo staat, anders de
  fixture `liberMini`. Altijd de fixture: `$env:MOCK_FIXTURE=1; npm run mock`. Andere poort: `$env:PORT=8766`. Zo traag als SharePoint
  (bv. om de cache te zien werken): `http://127.0.0.1:8765/?delay=1500`.
- Volgen, ontvolgen en Editor Tools passen alleen de mock in de browser aan; dat blijft bewaard bij herladen,
  "Mock herstellen" zet alles terug. Er gaat niets naar SharePoint.
- Opmaak: eerst `mock/masterpage.css`, de regels uit corev15.css en de Liber-stylesheet die op een echte pagina
  op de webonderdelen vallen (gemeten 15-12-2026), daarna onze eigen stylesheet, zoals in SharePoint. De rest
  van de masterpagina (navigatie, logo, lettertypen van Microsoft) is nagebouwd of ontbreekt. Voor het pakket
  zelf en de echte pagina: de hosted workbench hieronder.

`npm run build` draait dezelfde tests. GitHub Actions (`.github/workflows/build.yml`) doet dat bij elke push
en zet het `.sppkg` als artefact klaar. Zie `TESTPLAN.md` voor de handmatige testlagen, en [TESTTENANT.md](TESTTENANT.md)
om het pakket en de plaatsingsscripts in een eigen testtenant te testen.

## Codestandaarden en linters

| Wat | Hoe | Waarom |
|---|---|---|
| ESLint, SPFx-profiel | `@microsoft/eslint-config-spfx` (react), in [eslint.config.js](eslint.config.js) | de standaard van Microsoft voor SPFx (Rushstack-regels, o.a. geen zwevende promises) |
| React-hooks | `react-hooks/rules-of-hooks` (fout), `react-hooks/exhaustive-deps` (waarschuwing) | het SPFx-profiel laadt de plug-in wel, maar zet geen regel aan |
| Toegankelijkheid | `eslint-plugin-jsx-a11y`, aanbevolen profiel | alt-teksten, labels, toetsenbord en ARIA (WCAG) |
| TypeScript | `strict` (SPFx-basis) plus `noUnusedLocals`, `noImplicitReturns`, `noFallthroughCasesInSwitch` in [tsconfig.json](tsconfig.json) | dode code en vergeten returns zijn een fout |
| PowerShell | PSScriptAnalyzer met [scripts/PSScriptAnalyzerSettings.psd1](scripts/PSScriptAnalyzerSettings.psd1) | de standaardlinter van Microsoft voor PowerShell; uitgezette regels staan met reden in het bestand |
| Opmaak | [.editorconfig](.editorconfig), [.gitattributes](.gitattributes) | zelfde inspringing, UTF-8 en regeleinden in elke editor |
| Afhankelijkheden | `npm audit --omit=dev --audit-level=high` | alleen wat in de browser terechtkomt; de bouwtools van SPFx hebben meldingen die we niet zelf kunnen oplossen |

```powershell
npm run lint
```

```powershell
Invoke-ScriptAnalyzer -Path scripts -Recurse -Settings scripts/PSScriptAnalyzerSettings.psd1
```

In de build zelf zijn lintwaarschuwingen niet fataal; `npm run lint` (`--max-warnings 0`) en GitHub Actions laten
elke waarschuwing falen. Daar draaien ook PSScriptAnalyzer en `npm audit`.

Controle tegen het officiële SPFx-sjabloon (CLI for Microsoft 365):

```powershell
npx -y -p @pnp/cli-microsoft365@12.1.0 m365 spfx project doctor --output text
```

Op 15 december 2026 gaf dit één melding: `npm i -SE @fluentui/react@^8.106.4` (plus `npm dedupe`). Die negeren we
bewust: het React-sjabloon van SPFx 1.24 zet Fluent UI standaard in `package.json`, maar deze code gebruikt het nergens
(eigen React en SVG-iconen, geen externe UI-bibliotheek). De doctor staat daarom niet in CI.

## Testomgeving: lokaal serveren, testen in de hosted workbench

Eenmalig:

```powershell
npm install
npx heft trust-dev-cert
```

Starten (blijft draaien; bij elke wijziging wordt opnieuw gebouwd):

```powershell
npm run start
```

Open daarna in de browser waarin je bij coornhert.sharepoint.com bent ingelogd:

```
https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Licht/_layouts/15/workbench.aspx
```

Het pad vóór `/_layouts` bepaalt welke module getest wordt (de webonderdelen lezen `pageContext.web`).
Wissel van module door alleen dat pad aan te passen, bv.:

| Test | Workbench-URL (pad vóór `/_layouts/15/workbench.aspx`) |
|---|---|
| Documenten + links (Natuurkunde) | `/sites/liber/Natuurkunde/Onderbouw/Licht` |
| Domein = module | `/sites/liber/Natuurkunde/C1Dynamica/C1Dynamica` |
| Veel Paginas + insluitdocumenten | `/sites/liber/Biologie/Geneticaenerfelijkheid/DNARNAeneiwitsynthese` |
| Lege/spookmodule | `/sites/liber/Natuurkunde/AVaardigheden/Testmodule1` |
| Vakpagina met studiewijzers (`LiberSubsites`) | `/sites/liber/Natuurkunde` |
| Domein met 12 modules (`LiberSubsites`) | `/sites/liber/Natuurkunde/Onderbouw` |
| Rootpagina (`LiberFollowed`, `LiberAllCourses`) | `/sites/liber` |

In de workbench: **+** → groep **Liber** → voeg in deze volgorde toe:
Editor Tools, Compendium, Opdrachten, Toetsen, Links. Zo krijg je de indeling van de oude modulepagina.
Met het potloodje kun je per webonderdeel "Bron tonen" aanzetten om te zien of een item uit Documenten of Paginas komt.

Vergelijk met de verwachte inhoud in `../liber-data.json` / `../liber-paginas.json` (sleutel `~/Natuurkunde/Onderbouw/Licht`).

Op een vak of domein voeg je alleen **Liber – Domeinen / Modules** toe.
Op de root voeg je **Liber – Mijn modules**, **Liber – Mijn vakken** en **Liber – Alle vakken** toe.
Volgen en ontvolgen werken echt (het verandert je eigen lijst met gevolgde sites), maar raken verder niemand.

Let op: Editor Tools werkt in de workbench **echt** (module hernoemen/verwijderen, domein hernoemen, vak/domein/module toevoegen). Test dat alleen op een testmodule of -domein.

### Als de workbench niet laadt
- "Kan geen verbinding maken met localhost": draait `npm run start` nog? Open `https://localhost:4321/temp/build/manifests.js` één keer en accepteer het certificaat.
- Workbench geblokkeerd op deze site: maak in de module een moderne pagina (Sitepagina's → Nieuw → Sitepagina) en open die met
  `?debugManifestsFile=https://localhost:4321/temp/build/manifests.js&loadSPFX=true&noredir=true`. Kies "Foutopsporingsscripts laden"; dan staan de Liber-webonderdelen in de werkset.

## Plaatsen op alle pagina's

Overzicht van de hele uitrol: [`DEPLOY.md`](DEPLOY.md). Technische details: [`scripts/README.md`](scripts/README.md): PnP-scripts die de oude CEWP's op alle 1641 `Introductiepagina.aspx`'s vervangen door deze webonderdelen,
op dezelfde plek. Standaard een droogloop met rapport, en met back-up en terugzetscript.

## Productie

```powershell
npm run build
```

Dat geeft `sharepoint/solution/liber-spfx.sppkg`. Die moet een SharePoint-beheerder in de tenant- of sitecollectie-app-catalogus zetten.
Daarna kunnen de webonderdelen op de klassieke `Introductiepagina.aspx` worden geplaatst in plaats van de CEWP's (zie §7.2 van de beschrijving).
