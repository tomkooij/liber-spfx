# Liber: geblokkeerde CEWP-scripts vervangen door SPFx

*Voorstel voor de SharePoint-beheerder, Coornhert Gymnasium, december 2026.*
*Code en documentatie: <https://github.com/tomkooij/liber-spfx> (openbaar).*
*Bijgewerkt op 30 december 2026.*

> **Stand op 30 december 2026: Liber werkt weer, met de oude scripts.** Het beheer heeft ze op 28 en 29 december naar elke subsite gekopieerd, zodat SharePoint ze weer vertrouwt. Dat is geen noodgreep van 24 uur: het blijft werken zolang niemand de scripts opnieuw opslaat zonder de juiste rechten. Alleen de vakpagina's van **KCV en Latijn** zijn nog stuk (zie §1).
>
> De haast is er daarmee af. Dit plan is nu vooral een vangnet, en een keuze voor de periode tot 1 oktober 2028, als Microsoft klassieke pagina's alleen-lezen maakt. Er is ook een nieuwe moderne site, `/sites/liber-portal`. Voordat we verdergaan, horen we graag het antwoord op punt 1 in §4.

## 1. Aanleiding

Liber (`https://coornhert.sharepoint.com/sites/liber`) is de lesmateriaalomgeving van de school. Het is een klassieke sitecollectie:
- sitesjabloon `STS`, met publishing aan en een eigen masterpagina;
- 1641 subsites: root → 37 vakken → 297 domeinen → 1306 modules;
- per subsite een klassieke wikipagina `SitePages/Introductiepagina.aspx` als startpagina.

Alle lijsten op die pagina's komen uit **Content Editor-webonderdelen (CEWP)**, met een `ContentLink` naar jQuery/JSOM-scripts in de Style Library. Het gaat om de lijsten met domeinen en modules; compendium, opdrachten, toetsen en links; gevolgde vakken en modules; en de Editor Tools.

**Vanaf vrijdag 11 december 2026 waren alle lijsten leeg.** De scripts in de masterpagina (menu, vertaaltooltips, het laden van iframes) bleven werken en alle inhoud bleef intact. De oorzaak past bij Microsoft-bericht [MC1594320](https://admin.microsoft.com/#/MessageCenter/:/messages/MC1594320) ([openbare uitleg](https://techcommunity.microsoft.com/blog/microsoftmissioncriticalblog/did-your-classic-content-editor-web-part-stop-working-what-mc1594320-means-for-s/4583444)): SharePoint haalt scripts weg uit bestanden die een CEWP via `ContentLink` laadt, tenzij het bestand in **dezelfde subsite** staat als de pagina én is opgeslagen terwijl custom script was toegestaan, door iemand met het recht *Add and Customize Pages*. Bijna alle pagina's gebruikten scripts uit de Style Library van de root, en dat is een andere subsite.

**Op 28 en 29 december is dat hersteld** door de scripts naar `SiteAssets` van elke subsite te kopiëren en de koppelingen aan te passen. Op 30 december zijn alle startpagina's nagekeken (de root, 37 vakken, 297 domeinen en 1307 modules): SharePoint stuurt de scripts overal weer mee, behalve op de vakpagina's van KCV en Latijn. Daar haalt SharePoint de code nog uit `SiteStructure.js`; waarschijnlijk is het bestand opgeslagen toen custom script niet was toegestaan. Opnieuw uploaden met custom script toegestaan zou het moeten oplossen.

**Wat kwetsbaar blijft:**
- Een script dat opnieuw wordt opgeslagen met de blokkade aan, of zonder het juiste recht, wordt weer geblokkeerd.
- Een aanpassing moet in elke subsite apart.
- Nieuwe subsites krijgen waarschijnlijk nog de oude koppelingen uit het sjabloon, en dus lege lijsten.
- Vanaf 1 oktober 2028 worden bestaande klassieke pagina's alleen-lezen ([Microsoft Learn](https://learn.microsoft.com/en-us/sharepoint/classic-user-created-page-deprecation)).

Een technische beschrijving van het oude en het nieuwe systeem staat in [LIBER.md](LIBER.md).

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

## 4. Wat we van u vragen

1. **Eerst: de huidige stand.**
   - Klopt onze lezing van de reparatie (§1), en wilt u `SiteStructure.js` opnieuw uploaden naar `/sites/liber/KCV/SiteAssets/` en `/sites/liber/Latijn/SiteAssets/`, met custom script tijdelijk toegestaan?
   - Zijn de sitesjablonen ook aangepast, zodat nieuwe vakken, domeinen en modules meteen werken?
   - Gaat `/sites/liber-portal` Liber vervangen, en zo ja wanneer? Dan is de plaatsing op 1641 pagina's misschien niet meer nodig, of alleen als vangnet.
2. **Risico-inschatting: zelf doen of laten doen.** Graag uw oordeel over twee varianten:
   - **zelf:** een medewerker van de school onderhoudt deze code en voert de plaatsing uit, met de rechten uit punt 3 en 4;
   - **extern:** een externe partij (als die beschikbaar is) neemt de bouw, de plaatsing en/of het beheer over, eventueel op basis van deze code.

   Vergelijk ze op: kans op verstoring van Liber, beveiliging en rechten, continuïteit en onderhoud, doorlooptijd (Liber werkt nu, dus er is tijd) en kosten.
3. **App-catalogus.** Onze voorkeur is een site collection app catalog op `/sites/liber`, met een medewerker van de school als beheerder ervan. Updates blijven dan binnen Liber en vragen geen tussenkomst. Het alternatief is installatie via de tenant-app-catalogus door u.
4. **App-registratie in Entra ID voor PnP PowerShell.** Gedelegeerd `SharePoint › AllSites.FullControl`, met admin consent, bijvoorbeeld via `Register-PnPEntraIDAppForInteractiveLogin`. Het script draait interactief onder het eigen account van de uitvoerder. Wilt u liever zelf de plaatsing draaien, dan kan dat ook.
5. **Afstemming over het moment.** De bulkplaatsing gebeurt per vak, buiten lestijd.

**Optioneel: review.** Wilt u de aanpak of de code beoordelen, dan zijn de belangrijkste bestanden [liberApi.ts](src/common/liberApi.ts) (alle SharePoint-aanroepen) en [scripts/](scripts/README.md) (de plaatsing).

## 5. Uitrol met beslismomenten

| Fase | Inhoud | Gereed als |
|---|---|---|
| 0. Beoordeling | De huidige stand en `liber-portal` (§4, punt 1), dit plan, de risico-inschatting (§4) en de vragen in §6; optioneel een review van de code | akkoord en keuze zelf/extern |
| 1. Installatie | `.sppkg` in de app-catalogus; controle in de workbench en op één pagina met de hand | webonderdelen tonen echte data |
| 2. Testvak | Afgeschermd vak `ZZTestLiber` met domein en module. Plaatsing, Editor Tools (aanmaken, hernoemen, verwijderen, masterpagina op nieuwe subsite) en terugzetten testen | alle punten uit [TESTPLAN.md](TESTPLAN.md) laag 5 groen |
| 3. Pilot | Eén echt vak (Natuurkunde), een week in gebruik door een groep leerlingen en medewerkers | geen blokkerende meldingen |
| 4. Uitrol | Overige vakken per batch, dan de root; elke batch eerst als droogloop | rapport zonder fouten |
| 5. Nazorg | Sitesjablonen bijwerken (§6); de CEWP-scripts in de Style Library en in `SiteAssets` pas archiveren als terugzetten niet meer nodig is | nieuwe subsites krijgen de nieuwe webonderdelen |

## 6. Risico's en open vragen

| Onderwerp | Inschatting | Maatregel |
|---|---|---|
| Werkt een site collection app catalog op een NoScript-site? | graag uw ervaring; `/sites/liber-portal` heeft er al een, maar dat is een moderne site | anders de tenant-app-catalogus |
| Terugzetten van CEWP's onder NoScript | `ImportWebPart` van een CEWP kan worden geweigerd | **zwaarder zolang de oude CEWP's werken:** plaatsing vervangt dan een werkende pagina. Eerst op het testvak bewijzen dat terugzetten lukt, en pas daarna echte vakken omzetten. Laat de scripts in `SiteAssets` staan: een teruggezette CEWP heeft ze nodig. De back-up van `WikiField` blijft bewaard |
| De oude scripts vallen opnieuw uit | per pagina mogelijk, als een script verkeerd wordt opgeslagen; overal tegelijk als Microsoft de regels verder aanscherpt | scripts in `SiteAssets` niet bewerken; het pakket alvast installeren en op het testvak testen, zodat de plaatsing snel kan beginnen |
| Dubbel werk met `/sites/liber-portal` | reëel: beide oplossingen tonen dezelfde inhoud uit Liber | eerst afstemmen (§4, punt 1) |
| Sitesjablonen (`Vaksite`/`Domein`/`Module template`) bevatten nog CEWP's | nieuwe subsites krijgen eerst lege lijsten, nu waarschijnlijk ook al | tot aanpassing: het script per nieuwe subsite draaien; daarna de sjablonen bijwerken |
| Afhankelijkheid van de eigen masterpagina en klassieke publishing | werkt nu nog; klassieke pagina's worden alleen-lezen vanaf 1 oktober 2028, ook met de webonderdelen uit dit plan | apart traject: migratie naar moderne pagina's en een hubsite; de webonderdelen zijn daar herbruikbaar |
| Throttling bij de bulkplaatsing | meerdere CSOM-aanroepen per pagina, over 1641 pagina's | wachten tussen pagina's, opnieuw proberen bij 429, per vak draaien |
| Continuïteit (één ontwikkelaar) | reëel | repo onder de GitHub-organisatie van de school; minstens twee beheerders van de app-catalogus; documentatie in de repo |

Buiten de scope vallen:
- de lespagina's in `Paginas`, met o.a. 242 pagina's met `action=embedview` en 25 met verwijzingen naar een uitgezette server;
- het feedbackformulier: de knop staat nog in het menu, maar EmailJS is uit de masterpagina gehaald (Google Analytics ook).

Die worden apart opgepakt.

## 7. Documentatie

[LIBER.md](LIBER.md) (technische beschrijving van het oude en het nieuwe systeem) · [DEPLOY.md](DEPLOY.md) (uitrol in stappen) · [scripts/README.md](scripts/README.md) (plaatsingsscript) · [TESTPLAN.md](TESTPLAN.md) (testaanpak en status)
