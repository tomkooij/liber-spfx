# Plaatsingsscripts (PnP PowerShell)

Deze scripts vervangen op alle `Introductiepagina.aspx`-pagina's van Liber de oude Inhoudseditor-webonderdelen (CEWP's) door de Liber-SPFx-webonderdelen, **op dezelfde plek**.

| Script | Wat het doet | Wijzigt iets? |
|---|---|---|
| `Get-LiberPageWebParts.ps1` | toont welke webonderdelen er op één pagina staan, wat het plan is, en kan hun XML opslaan | nee |
| `Set-LiberWebParts.ps1` | de plaatsing zelf; zonder `-Apply` een droogloop met een rapport | alleen met `-Apply` |
| `Restore-LiberPages.ps1` | zet omgezette pagina's terug uit de back-up | alleen met `-Apply` |
| `liber-webparts.json` | welke CEWP (scriptnaam in `ContentLink`) door welk webonderdeel wordt vervangen, met welke instellingen | – |
| `LiberPlacement.psm1` | de logica zonder SharePoint (plan, XML, wikitekst) | – |
| `LiberSharePoint.psm1` | de SharePoint-aanroepen (CSOM via PnP) | – |
| `New-LiberTestSite.ps1` | bouwt een klein Liber in je **eigen testtenant** (nooit op school), zie [TESTTENANT.md](../TESTTENANT.md) | alleen in de testtenant |
| `LiberTestTenant.psm1` | testinhoud en opbouw voor `New-LiberTestSite.ps1` | – |
| `test/Test-LiberPlacement.ps1` | offline test van de logica en syntaxcontrole van alle scripts (draait ook in GitHub Actions) | nee |

## Hoe het werkt

De Liber-pagina's zijn klassieke **wikipagina's**. De webonderdelen staan in een verborgen zone (`wpz`), en de wikitekst verwijst met hun ID naar ze (`<div id="div_{id}">`). Daar verschijnen ze op de pagina.

Per pagina doet het script dit:
1. Het leest de webonderdelen en de wikitekst. Met `liber-webparts.json` bepaalt het welke CEWP's worden vervangen. Ze worden herkend aan de **bestandsnaam** in `ContentLink`, ongeacht hoofdletters, `%20` of een absolute URL.
2. Het slaat een **back-up** op in `output/backup-{tijd}/{site}/`: de wikitekst, de XML van alle webonderdelen en `result.json` (welke oude ID door welke nieuwe is vervangen).
3. Het voegt de SPFx-webonderdelen toe aan de verborgen zone.
4. In de wikitekst vervangt het de ID van elk oud webonderdeel door die van het nieuwe. De rest van de tekst (bijvoorbeeld eigen tekst van een docent) blijft ongewijzigd.

   Mislukt deze stap, dan haalt het script de nieuwe webonderdelen weer weg. De pagina is dan niet veranderd.
5. Het verwijdert de oude CEWP's.

Een pagina wordt **niet** aangeraakt als:
- een te vervangen CEWP niet in de wikitekst staat (status `afwijkend`);
- de pagina is uitgecheckt (`uitgecheckt`);
- hij al is omgezet (`al-omgezet`).

Daardoor kun je het script altijd opnieuw draaien, bijvoorbeeld na een fout of na throttling.

CEWP's met een onbekend script worden gemeld maar blijven staan. Hetzelfde geldt voor een aantal dat afwijkt van wat er op dat niveau hoort (root 3, vak/domein 1, module 5).

### Rapport (CSV, puntkomma's, opent in Excel)

Het rapport komt in `output/plaatsing-{tijd}-{droogloop|toepassen}.csv`, met één regel per site: niveau, status, vervangen scripts, onbekende scripts, nieuwe ID's en meldingen.

| Status | Betekenis |
|---|---|
| `te-doen` | droogloop: deze pagina zou worden omgezet |
| `gereed` | omgezet |
| `al-omgezet` | heeft al Liber-webonderdelen en geen oude CEWP's meer |
| `niets` | geen oude CEWP's en geen Liber-webonderdelen |
| `afwijkend` | een CEWP staat niet in de wikitekst; met de hand bekijken |
| `uitgecheckt` | pagina eerst inchecken |
| `geen-pagina` | site heeft geen `SitePages/Introductiepagina.aspx` |
| `fout` | zie de melding; de pagina is in principe ongewijzigd |

## Voorbereiding (eenmalig)

1. **PowerShell 7.4 of nieuwer** en de PnP-module:
   ```powershell
   Install-Module PnP.PowerShell -Scope CurrentUser
   ```
2. **App-registratie in Entra ID.** Sinds september 2024 heeft PnP PowerShell een eigen app-registratie nodig. Een beheerder maakt die aan, met de gedelegeerde SharePoint-machtiging `AllSites.FullControl`, en keurt hem goed. Jij krijgt de **Client ID**. Je logt daarna in met je eigen account; het script kan niet meer dan jij zelf mag.

   Een beheerder kan de registratie aanmaken met `Register-PnPEntraIDAppForInteractiveLogin`.
3. **Het pakket installeren.** Zet `liber-spfx.sppkg` in de app-catalogus en maak de app beschikbaar in Liber. Voor een droogloop is dat niet nodig.

## Stappenplan

```powershell
cd scripts
```

1. **Droogloop van heel Liber.** Er verandert niets. Bekijk in het rapport vooral `afwijkend`, `fout` en de meldingen.
   ```powershell
   .\Set-LiberWebParts.ps1 -ClientId <client-id>
   ```
2. **Controleer de XML op één testpagina.** Plaats in het testvak met de hand één Liber-webonderdeel op een pagina en vergelijk de XML met wat het script maakt. Wijkt die af, pas dan `New-LiberWebPartXml` in `LiberPlacement.psm1` aan.
   ```powershell
   .\Get-LiberPageWebParts.ps1 -ClientId <client-id> -WebUrl https://coornhert.sharepoint.com/sites/liber/ZZTestLiber/... -ExportFolder .\output\xml -ShowTemplate loadFilesToetsen.js
   ```
3. **Eén module in het testvak.**
   ```powershell
   .\Set-LiberWebParts.ps1 -ClientId <client-id> -Scope /sites/liber/ZZTestLiber/TestDomein/TestModule -NoRecurse -Apply
   ```
   Open de pagina: staan de webonderdelen op de plek van de oude, en werken ze? Probeer ook het terugzetten:
   ```powershell
   .\Restore-LiberPages.ps1 -ClientId <client-id> -BackupFolder .\output\backup-<tijd>
   ```
4. **Het hele testvak**, daarna **één echt vak**, bijvoorbeeld `-Scope /sites/liber/Natuurkunde`.
5. **De rest, per vak.** Daarna als laatste de root: `-Scope /sites/liber -NoRecurse`.

Zonder `-Scope` vraagt `-Apply` om `ALLES` te typen. Met `-Scope` om `ja`. `Restore-LiberPages.ps1 -Apply` vraagt ook om `ja`. `-Force` slaat die vraag over. Een uitgecheckte pagina slaan beide scripts over. `-MaxPages 10` stopt na 10 omgezette pagina's.

## Beperkingen en wat nog getest moet worden

- **Nog niet tegen SharePoint gedraaid.** De logica is offline getest (`test/Test-LiberPlacement.ps1`). De SharePoint-aanroepen worden pas op het testvak echt gecontroleerd.
- **De XML voor de SPFx-webonderdelen** (`ClientSideWebPart` met `ClientSideWebPartData`) is opgebouwd zoals SharePoint die voor klassieke pagina's exporteert. Controleer hem eerst met stap 2.
- **De scriptblokkade (NoScript):** SPFx-webonderdelen toevoegen hoort te mogen. Oude CEWP's **terugzetten** kan wel worden geweigerd; het rapport van `Restore-LiberPages.ps1` meldt dat dan.
- **Titelbalken:** de nieuwe webonderdelen krijgen `ChromeType None`, omdat ze hun eigen titelbalk tekenen. Dat gaat ook op de rootpagina zo, waar de oude CEWP's een SharePoint-titel hadden; zo komt er geen dubbele titel.
- **Versies:** de wikitekst wordt bijgewerkt met `UpdateOverwriteVersion`, dus zonder extra paginaversie. Daarom is de back-up de enige weg terug.
