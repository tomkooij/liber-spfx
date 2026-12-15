# Liber: geblokkeerde CEWP-scripts vervangen door SPFx

*Voorstel voor de SharePoint-beheerder, Coornhert Gymnasium, december 2026.*
*Code en documentatie: <https://github.com/tomkooij/liber-spfx> (openbaar).*

## 1. Aanleiding

Liber (`https://coornhert.sharepoint.com/sites/liber`) is de lesmateriaalomgeving van de school. Het is een klassieke sitecollectie:
- sitesjabloon `STS`, met publishing aan en een eigen masterpagina;
- 1641 subsites: root → 37 vakken → 297 domeinen → 1306 modules;
- per subsite een klassieke wikipagina `SitePages/Introductiepagina.aspx` als startpagina.

Alle lijsten op die pagina's komen uit **Content Editor-webonderdelen (CEWP)**, met een `ContentLink` naar jQuery/JSOM-scripts in de Style Library. Het gaat om de lijsten met domeinen en modules; compendium, opdrachten, toetsen en links; gevolgde vakken en modules; en de Editor Tools.

Sinds Microsoft custom script standaard blokkeert (`DenyAddAndCustomizePages`, NoScript), verwijdert SharePoint de `<script>`-blokken uit die CEWP's. Alle lijsten zijn daardoor leeg.

**Sinds vrijdag 11 december 2026 is er geen noodoplossing meer.** Tot dan konden we custom script steeds tijdelijk (24 uur) weer toestaan, zodat Liber bleef werken. Dat werkt sinds die dag niet meer, en we gaan ervan uit dat het ook niet meer terugkomt. Microsoft bouwt custom script al sinds 2024 af. De pagina's van Liber tonen nu geen lesmateriaal meer; het is alleen nog via het menu of met een directe link te bereiken. Een structurele oplossing is dus nodig, en snel.

Wat nog werkt: de scripts in de masterpagina (menu, vertaaltooltips, het laden van iframes). Op de achtergrond is ook alle inhoud intact. Een technische beschrijving van het oude en het nieuwe systeem staat in [LIBER.md](LIBER.md).

## 2. Voorstel

De negen CEWP-scripts vervangen door één **SPFx-oplossing** (SharePoint Framework 1.24.2, React 18, TypeScript) met zes webonderdelen. Die worden op de bestaande klassieke wikipagina's gezet, op de plek van de CEWP's. Het opnieuw bouwen van de pagina's als moderne pagina's is bewust een apart, later traject (zie §6).

| Webonderdeel | Vervangt | Niveau |
|---|---|---|
| Liber – Compendium / Opdrachten / Toetsen | `loadFiles*.js` | module |
| Liber – Links | `HandigeLinks.js` | module |
| Liber – Editor Tools | `EditorTools.js` | module |
| Liber – Domeinen / Modules (studiewijzers, sitemap) | `SiteStructure.js` | vak, domein |
| Liber – Mijn vakken / Mijn modules | `FollowedCourses.js`, `FollowedModules.js` | root |
| Liber – Alle vakken | `SiteStructureAlleVakken.js` | root |

**Technische kenmerken van het pakket** (`liber-spfx.sppkg`):
- **Hosting van de bestanden:** `includeClientSideAssets: true`. De bestanden zitten in het pakket, er is geen externe CDN of server, en jQuery en Font Awesome zijn verdwenen.
- **Inzetbaarheid:** `skipFeatureDeployment: true`, dus de webonderdelen zijn bruikbaar zonder per site een app toe te voegen.
- **Rechten:** geen `webApiPermissionRequests` en geen domain isolation. Alle aanroepen gaan via `SPHttpClient` (REST) naar de eigen sitecollectie, gedelegeerd met de rechten van de gebruiker. Er zijn geen secrets.
- **REST-aanroepen:** `web/webs`; `lists/getbytitle(…)/GetItems` (CAML, `RecursiveAll`); `social.following` (follow, stopfollowing, followed); `webinfos/add`; `MERGE`/`DELETE` op `_api/web`.
  Alleen de Editor Tools schrijven. Die zijn alleen zichtbaar met `EditListItems` (module) of `ManageSubwebs` (vak, domein), en SharePoint dwingt de rechten zelf af.
- **Belasting:** maximaal 2–3 verzoeken per webonderdeel bij het laden. De sitemap wordt pas geladen als iemand hem openklapt, met maximaal 4 verzoeken tegelijk.
- **Kwaliteit:** 80 Jest-tests tegen een mock van Liber, en een test op een volledige export (1306 modules); 87 offline tests van het plaatsingsscript; GitHub Actions bouwt en test bij elke push.

## 3. Plaatsing op 1641 pagina's

Het pakket installeren verandert de pagina's niet. Daarvoor is een PnP PowerShell-script ([scripts/](scripts/README.md)) dat per `Introductiepagina.aspx` het volgende doet:

1. **Oude webonderdelen vinden.** Via `LimitedWebPartManager` de CEWP's zoeken op `ContentLink` (niet op ID, want die verschillen per site).
2. **Back-up maken** van `WikiField`, de geëxporteerde webonderdelen (`ExportWebPart`) en de pagina-eigenschappen.
3. **Nieuwe webonderdelen importeren.** Per CEWP een `ClientSideWebPart` (component-ID en eigenschappen) via `ImportWebPart`/`AddWebPart` in zone `wpz`.
4. **Wikitekst bijwerken.** De markers `div_{guid}`/`vid_{guid}` in `WikiField` omzetten naar de nieuwe ID's, met `UpdateOverwriteVersion`. Er komt dus geen nieuwe paginaversie bij en de pagina wordt niet uitgecheckt. Daarna de CEWP's verwijderen.

**Veiligheid:**
- Standaard een droogloop, met een CSV-rapport per pagina.
- Pagina's die uitgecheckt of afwijkend zijn, of al omgezet, worden overgeslagen.
- Mislukt de stap met de wikitekst, dan worden de nieuwe webonderdelen teruggedraaid.
- Het script herhaalt aanroepen bij 429/503 en wacht instelbaar tussen pagina's.
- Het is idempotent: opnieuw draaien slaat klare pagina's over.
- Er is een apart terugzetscript.

## 4. Wat we van u vragen

1. **Risico-inschatting: zelf doen of laten doen.** Graag uw oordeel over twee varianten:
   - **zelf:** een docent onderhoudt deze code en voert de plaatsing uit, met uw review en de rechten uit punt 3 en 4;
   - **extern:** een externe partij (als die beschikbaar is) neemt de bouw, de plaatsing en/of het beheer over, eventueel op basis van deze code.

   Vergelijk ze op: kans op verstoring van Liber, beveiliging en rechten, continuïteit en onderhoud, doorlooptijd (Liber werkt nu niet) en kosten.
2. **Review** van deze aanpak en van de code, in het bijzonder:
   - [liberApi.ts](src/common/liberApi.ts): alle SharePoint-aanroepen;
   - [scripts/](scripts/README.md): de plaatsing.
3. **App-catalogus.** Onze voorkeur is een site collection app catalog op `/sites/liber`, met een docent als beheerder ervan. Updates blijven dan binnen Liber en vragen geen tussenkomst. Het alternatief is installatie via de tenant-app-catalogus door u.
4. **App-registratie in Entra ID voor PnP PowerShell.** Gedelegeerd `SharePoint › AllSites.FullControl`, met admin consent, bijvoorbeeld via `Register-PnPEntraIDAppForInteractiveLogin`. Het script draait interactief onder het eigen account van de uitvoerder. Wilt u liever zelf de plaatsing draaien, dan kan dat ook.
5. **Afstemming over het moment.** De bulkplaatsing gebeurt per vak, buiten lestijd.

## 5. Uitrol met beslismomenten

| Fase | Inhoud | Gereed als |
|---|---|---|
| 0. Review | Dit plan, de code, de risico-inschatting (§4) en de vragen in §6 | akkoord en keuze zelf/extern |
| 1. Installatie | `.sppkg` in de app-catalogus; controle in de workbench en op één pagina met de hand | webonderdelen tonen echte data |
| 2. Testvak | Afgeschermd vak `ZZTestLiber` met domein en module. Plaatsing, Editor Tools (aanmaken, hernoemen, verwijderen, masterpagina op nieuwe subsite) en terugzetten testen | alle punten uit [TESTPLAN.md](TESTPLAN.md) laag 5 groen |
| 3. Pilot | Eén echt vak (Natuurkunde), een week in gebruik door een leerling- en docentengroep | geen blokkerende meldingen |
| 4. Uitrol | Overige vakken per batch, dan de root; elke batch eerst als droogloop | rapport zonder fouten |
| 5. Nazorg | Sitesjablonen bijwerken (§6); de CEWP-scripts in de Style Library archiveren | nieuwe subsites krijgen de nieuwe webonderdelen |

## 6. Risico's en open vragen

| Onderwerp | Inschatting | Maatregel |
|---|---|---|
| `ImportWebPart` van een `ClientSideWebPart` op een klassieke wikipagina in een NoScript-site | verwacht toegestaan (SPFx valt niet onder NoScript), nog niet bewezen | als eerste testen in fase 1–2; de XML vergelijken met een handmatig geplaatst exemplaar |
| Werkt een site collection app catalog op een NoScript-site? | graag uw ervaring | anders de tenant-app-catalogus |
| Terugzetten van CEWP's onder NoScript | `ImportWebPart` van een CEWP kan worden geweigerd | de CEWP's werken toch niet meer, ook niet tijdelijk; terugzetten is alleen nodig als een nieuwe pagina slechter is dan de huidige. De back-up van `WikiField` blijft bewaard |
| Sitesjablonen (`Vaksite`/`Domein`/`Module template`) bevatten nog CEWP's | nieuwe subsites krijgen eerst lege lijsten | tot aanpassing: het script per nieuwe subsite draaien; daarna de sjablonen bijwerken |
| Afhankelijkheid van de eigen masterpagina en klassieke publishing | werkt nu nog; langetermijnrisico bij verdere uitfasering van klassieke functies door Microsoft | apart traject: migratie naar moderne pagina's en een hubsite; de webonderdelen zijn daar herbruikbaar |
| Throttling bij de bulkplaatsing | meerdere CSOM-aanroepen per pagina, over 1641 pagina's | wachten tussen pagina's, opnieuw proberen bij 429, per vak draaien |
| Continuïteit (één ontwikkelaar) | reëel | repo onder de GitHub-organisatie van de school; minstens twee beheerders van de app-catalogus; documentatie in de repo |

Buiten de scope vallen:
- de lespagina's in `Paginas`, met o.a. 242 pagina's met `action=embedview` en 25 met verwijzingen naar een uitgezette server;
- het feedbackformulier (EmailJS) en Google Analytics UA in de masterpagina.

Die worden apart opgepakt.

## 7. Documentatie

[LIBER.md](LIBER.md) (technische beschrijving van het oude en het nieuwe systeem) · [DEPLOY.md](DEPLOY.md) (uitrol in stappen) · [scripts/README.md](scripts/README.md) (plaatsingsscript) · [TESTPLAN.md](TESTPLAN.md) (testaanpak en status)
