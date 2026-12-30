# Uitrol van liber-spfx

> **Stand op 30 december 2026: begin nog niet met plaatsen.** De oude pagina's werken weer: het beheer heeft de scripts naar `SiteAssets` van elke subsite gekopieerd, zodat SharePoint ze weer vertrouwt ([LIBER.md §6.2](LIBER.md#62-stand-op-30-december-2026)). De plaatsing vervangt dus werkende pagina's.
>
> Stem eerst af of deze uitrol nog nodig is ([PLAN-BEHEER.md](PLAN-BEHEER.md), §4, punt 1). Er is een nieuwe moderne site, `/sites/liber-portal`, en klassieke pagina's worden vanaf 1 oktober 2028 alleen-lezen ([Microsoft Learn](https://learn.microsoft.com/en-us/sharepoint/classic-user-created-page-deprecation)), ook met deze webonderdelen.

Hoe de Liber-webonderdelen van deze repo op de echte Liber-pagina's komen. In het kort:

1. **Het pakket installeren.** Een beheerder zet `liber-spfx.sppkg` in een app-catalogus.
2. **De webonderdelen op de pagina's zetten.** Een PnP-script vervangt op alle 1641 pagina's de oude Inhoudseditor-webonderdelen (CEWP's) door de nieuwe.

Pas na stap 2 ziet een leerling of docent iets veranderen. Technische details staan in [scripts/README.md](scripts/README.md); de tests staan in [TESTPLAN.md](TESTPLAN.md).

## Waarom twee stappen

Installeert een beheerder het pakket, dan staan de webonderdelen alleen in de lijst "Webonderdeel invoegen". Op de pagina's zelf verandert niets. Elke `Introductiepagina.aspx` heeft nog de oude CEWP's die naar de oude scripts verwijzen. Met de hand 1641 pagina's aanpassen is ondoenlijk:

| Niveau | Aantal |
|---|---|
| root | 1 |
| vak | 37 |
| domein | 297 |
| module | 1306 |

Daarom doet het plaatsingsscript het. Het gebruikt PnP PowerShell, een gratis PowerShell-module waarmee je SharePoint vanuit scripts beheert.

## Wat er eerst van een beheerder nodig is

Vraag dit in één keer aan de ICT-beheerder van Microsoft 365:

1. **Een app-catalogus op de sitecollectie Liber** (*site collection app catalog* op `/sites/liber`), met jou als beheerder ervan. Daarna kun je zelf nieuwe versies van het pakket installeren, alleen binnen Liber. Een installatie in de tenant-app-catalogus door de beheerder kan ook, maar dan is voor elke update de beheerder nodig.
2. **Een app-registratie voor PnP PowerShell** in Entra ID, met de gedelegeerde SharePoint-machtiging `AllSites.FullControl`, goedgekeurd door een beheerder. Sinds september 2024 heeft PnP PowerShell zo'n eigen registratie nodig. Jij krijgt een **Client ID**. Je logt in met je eigen account, dus het script kan niet meer dan jij zelf mag.

Zelf installeer je PnP PowerShell (PowerShell 7.4 of nieuwer):

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser
```

## Het plaatsingsscript

| Script | Doet | Wijzigt iets? |
|---|---|---|
| `scripts/Set-LiberWebParts.ps1` | de plaatsing; standaard een droogloop met rapport | alleen met `-Apply` |
| `scripts/Restore-LiberPages.ps1` | omgezette pagina's terugzetten uit de back-up | alleen met `-Apply` |
| `scripts/Get-LiberPageWebParts.ps1` | laat zien wat er op één pagina staat | nee |
| `scripts/liber-webparts.json` | welke oude CEWP door welk nieuw webonderdeel wordt vervangen, met welke instellingen | – |

Per pagina gebeurt dit:
1. Het script zoekt de oude CEWP's aan de hand van de bestandsnaam van het script waar ze naar verwijzen. De map maakt niet uit, dus ook de koppelingen naar `SiteAssets` worden herkend:

   | Oud script | Nieuw webonderdeel |
   |---|---|
   | `loadFilesCompendium.js` / `Opdrachten` / `Toetsen` | Liber – Compendium / Opdrachten / Toetsen |
   | `HandigeLinks.js` | Liber – Links |
   | `EditorTools.js` | Liber – Editor Tools |
   | `SiteStructure.js` | Liber – Domeinen / Modules |
   | `FollowedModules.js` / `FollowedCourses.js` | Liber – Mijn modules / Mijn vakken |
   | `SiteStructureAlleVakken.js` | Liber – Alle vakken |

2. Het maakt een **back-up** van de pagina.
3. Het zet de nieuwe webonderdelen **op dezelfde plek** als de oude. Eigen tekst van docenten op de pagina blijft staan.
4. Het haalt de oude CEWP's weg.

### Zo blijft het veilig

- **Droogloop eerst.** Zonder `-Apply` verandert er niets. Je krijgt een rapport (CSV, opent in Excel) met per site wat er zou gebeuren en wat afwijkt.
- **Back-up per pagina** voordat er iets verandert, met een terugzetscript erbij.
- **Geen halve pagina's.** Mislukt een stap halverwege, dan haalt het script de nieuwe webonderdelen weer weg en blijft de pagina zoals hij was.
- **Afwijkende pagina's blijven onaangeroerd.** Dat zijn pagina's die anders zijn opgebouwd, uitgecheckt zijn of al zijn omgezet. Het rapport noemt ze.
- **Opnieuw draaien kan altijd.** Pagina's die al klaar zijn worden overgeslagen.
- **Bevestiging.** `-Apply` vraagt eerst om bevestiging; voor heel Liber moet je `ALLES` typen.

## Stappenplan

1. **Droogloop van heel Liber.** Er verandert niets. Lees het rapport.
   ```powershell
   cd scripts
   .\Set-LiberWebParts.ps1 -ClientId <client-id>
   ```
2. **Testvak maken.** Maak het testvak `ZZTestLiber` aan, met eigen rechten zodat leerlingen het niet zien, en daarin een domein en een module.
3. **De XML controleren.** Zet in het testvak met de hand één Liber-webonderdeel op een pagina en vergelijk de XML met wat het script maakt (zie [scripts/README.md](scripts/README.md), stap 2).
4. **Eén testmodule omzetten, en het terugzetten proberen.** Ga pas door naar een echt vak als het terugzetten lukt.
   ```powershell
   .\Set-LiberWebParts.ps1 -ClientId <client-id> -Scope /sites/liber/ZZTestLiber/TestDomein/TestModule -NoRecurse -Apply
   .\Restore-LiberPages.ps1 -ClientId <client-id> -BackupFolder .\output\backup-<tijd>
   ```
5. **Het testvak**, daarna **één echt vak** als pilot, bijvoorbeeld Natuurkunde, een week lang.
6. **De rest per vak**, buiten lestijd. Als laatste de root: `-Scope /sites/liber -NoRecurse`.

## Nog onzeker

- **Nog niet tegen SharePoint gedraaid.** De logica is offline getest (118 controles, ook in GitHub Actions). Of SharePoint de aanroepen accepteert, blijkt pas in het testvak.
- **De XML van de nieuwe webonderdelen** is opgebouwd zoals SharePoint die voor klassieke pagina's exporteert, maar nog niet tegen een echte pagina gecontroleerd. Daarom stap 3.
- **Terugzetten kan worden geweigerd.** De scriptblokkade kan het opnieuw plaatsen van de oude CEWP's tegenhouden. Het rapport meldt dat dan. Zolang de oude CEWP's werken is dat een echt risico: lukt terugzetten niet, dan kun je een werkende pagina niet herstellen. Zet daarom geen echt vak om voordat terugzetten in het testvak is gelukt (stap 4). Laat ook de scripts in `SiteAssets` staan, en sla ze niet opnieuw op: een teruggezette CEWP werkt alleen met een vertrouwd bestand.
- **Titelbalken.** De nieuwe webonderdelen tekenen hun eigen titelbalk. SharePoint zet er dus geen titel boven, ook niet op de rootpagina.
