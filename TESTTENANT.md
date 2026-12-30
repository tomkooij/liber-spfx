# Testen in een eigen tenant

Met een eigen Microsoft 365-omgeving (tenant) kun je het `.sppkg` en de plaatsingsscripts van begin tot eind testen, zonder de beheerder van school. Je bouwt er een klein Liber na en test daar wat in Liber zelf nog niet kan. Het gaat vooral om de twee open punten uit [CODE_REVIEW.md](CODE_REVIEW.md):

- **H2:** maakt het plaatsingsscript dezelfde XML als SharePoint zelf, als je een webonderdeel met de hand plaatst?
- **H1:** mag je onder NoScript via REST een masterpagina instellen?

## Wat je wel en niet test

| Wel | Niet |
|---|---|
| Uitrol: een app-catalogus op de sitecollectie, het pakket uploaden | De echte Liber-data, de sitesjablonen en `SPEYK.master` |
| De webonderdelen op klassieke wikipagina's, onder NoScript, zoals op Liber | De stylesheet van Liber (dubbele iconen, kleuren: H4) |
| Het plaatsingsscript, het terugzetscript en de XML-controle | Vak, domein of module **toevoegen** (de Liber-sjablonen ontbreken, dus dat geeft een fout) |
| Rechten: leerling, docent, eigenaar, met testaccounts | Throttling bij 1641 pagina's |

> **Geen schooldata.** Zet geen bestanden, namen of andere gegevens van leerlingen in je eigen tenant. Het script vult de site met verzonnen testbestanden.

## 1. Een tenant aanvragen

Met alleen een persoonlijk Microsoft-account (Hotmail) heb je geen SharePoint. Je hebt een eigen tenant nodig, waarin jij globale beheerder bent.

- **Microsoft 365 Business Basic, proefperiode (aanbevolen).** Een maand gratis, met SharePoint Online.
  1. Meld je aan op de pagina van Microsoft 365 Business Basic met "Gratis proberen". Je Hotmail-adres is alleen het contactadres.
  2. Kies een tenantnaam, bijvoorbeeld `liber-test`. Je krijgt `https://liber-test.sharepoint.com` en een beheerdersaccount `admin@liber-test.onmicrosoft.com`.
  3. Er is een creditcard of debetkaart nodig. **Zet direct in het beheercentrum (Facturering → Uw producten) terugkerende facturering uit.** De proef stopt dan na 30 dagen zonder kosten.
- **Microsoft 365 Developer Program (E5-sandbox).** Gratis, maar je moet in aanmerking komen (in de praktijk met een Visual Studio-abonnement). Met alleen een Hotmail-account lukt dat meestal niet.

## 2. Voorbereiden (eenmalig)

1. **PowerShell 7.4 of nieuwer en PnP PowerShell:**
   ```powershell
   Install-Module PnP.PowerShell -Scope CurrentUser
   ```
2. **Een app-registratie voor PnP** in je testtenant. Als globale beheerder maak je die zelf aan en keur je hem goed:
   ```powershell
   Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP Liber test" -Tenant liber-test.onmicrosoft.com -SharePointDelegatePermissions AllSites.FullControl -Interactive
   ```
   Noteer de **Client ID** uit de uitvoer. Dit is dezelfde stap die de beheerder van school moet doen ([DEPLOY.md](DEPLOY.md)).

## 3. Een klein Liber bouwen

```powershell
cd scripts
.\New-LiberTestSite.ps1 -SiteUrl https://liber-test.sharepoint.com/sites/liber -ClientId <client-id> -Owner admin@liber-test.onmicrosoft.com
```

[New-LiberTestSite.ps1](scripts/New-LiberTestSite.ps1) maakt een klassieke teamsite (`STS#0`, Nederlands) die is opgebouwd als Liber:

```
/sites/liber                         root    Mijn modules, Mijn vakken, Alle vakken
├── Natuurkunde                      vak     Domeinen; bibliotheek Vakinhoud met studiewijzers
│   └── Onderbouw                    domein  Modules
│       ├── Licht                    module  Editor Tools, Compendium, Opdrachten, Toetsen, Links
│       └── Geluid                   module  idem
├── Biologie                         vak     zonder domeinen
└── Zoeken                           geen vak, geen pagina (wordt overgeslagen)
```

- Elke subsite krijgt `SitePages/Introductiepagina.aspx` als klassieke wikipagina, met de **oude CEWP's** in de verborgen zone. Dat is precies de vorm die het plaatsingsscript verwacht. De CEWP's verwijzen naar scripts in de Style Library die niet bestaan, en geven dus een fout. Zo ziet Liber er nu ook uit.
- In de modules staan `Documenten` en `Paginas` met de mappen `Compendium`, `Opdrachten` en `Toetsen` (met submappen) en echte testbestanden (Word en PDF). Er is ook een lespagina, een lijst `Handige links` met twee links, en `Lesplan`. De map `Extra materiaal` hoort in Liber niet zichtbaar te zijn.
- Voor de CEWP's is custom script nodig. Het script zet dat tijdens het bouwen aan voor deze site, en daarna weer uit (NoScript, zoals op Liber). Microsoft zet custom script ook zelf na 24 uur weer uit.
- Je kunt het script altijd opnieuw draaien. Wat al bestaat, slaat het over. De opbouw staat in `Get-LiberTestStructure` in [LiberTestTenant.psm1](scripts/LiberTestTenant.psm1).

## 4. Het pakket installeren

Dit is dezelfde route als de aanvraag bij de beheerder van school: een app-catalogus alleen op de sitecollectie Liber.

1. **Het pakket bouwen:**
   ```powershell
   npm run build
   ```
   Het pakket komt in `sharepoint/solution/liber-spfx.sppkg`.
2. **Een app-catalogus op de testsite.** Hiervoor moet de tenant-app-catalogus al bestaan. Krijg je een melding dat die er niet is, open dan in het SharePoint-beheercentrum **Meer functies → Apps → Openen**. Dan wordt hij aangemaakt.
   ```powershell
   Connect-PnPOnline -Url https://liber-test-admin.sharepoint.com -ClientId <client-id> -Interactive
   Add-PnPSiteCollectionAppCatalog -Site https://liber-test.sharepoint.com/sites/liber
   ```
   Het kan een paar minuten duren voor de catalogus klaar is.
3. **Het pakket uploaden en beschikbaar maken:**
   ```powershell
   Connect-PnPOnline -Url https://liber-test.sharepoint.com/sites/liber -ClientId <client-id> -Interactive
   Add-PnPApp -Path ..\sharepoint\solution\liber-spfx.sppkg -Scope Site -Publish -Overwrite
   ```
   Controleer op een pagina via **Bewerken → Invoegen → Webonderdeel** of de categorie "Liber" er is, ook op een subsite. Ontbreekt hij op een subsite, installeer de app dan daar met `Install-PnPApp -Identity <app-id> -Scope Site` (verbonden met die subsite).

## 5. Testen, in deze volgorde

Voer de PowerShell-opdrachten uit in de map `scripts`. Geef bij elk Liber-script `-SiteUrl https://liber-test.sharepoint.com/sites/liber` mee, anders gaat het script naar de school.

### 5.1 De XML (H2, eerst doen)

1. Open de module **Geluid** en kies **Bewerken**. Zet met de hand **Liber – Toetsen** op de pagina en sla op.
2. Exporteer de XML en laat zien wat het plaatsingsscript zou maken:
   ```powershell
   .\Get-LiberPageWebParts.ps1 -ClientId <client-id> -WebUrl https://liber-test.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Geluid -ExportFolder .\output\xml -ShowTemplate loadFilesToetsen.js
   ```
3. Vergelijk de geëxporteerde XML met de getoonde. Kijk vooral naar het type, de property-namen en hoe de eigenschappen (`category` enz.) erin staan. Wijkt het af, pas dan `New-LiberWebPartXml` in [LiberPlacement.psm1](scripts/LiberPlacement.psm1) aan en draai de offline test opnieuw.
4. Haal het handmatig geplaatste webonderdeel weer weg.

### 5.2 Plaatsen en terugzetten

```powershell
.\Set-LiberWebParts.ps1 -SiteUrl https://liber-test.sharepoint.com/sites/liber -ClientId <client-id>
```
Dit is de droogloop. Verwacht: zes pagina's `te-doen` (root, Natuurkunde, Onderbouw, Licht, Geluid, Biologie) en voor Zoeken `geen-pagina`.

```powershell
.\Set-LiberWebParts.ps1 -SiteUrl https://liber-test.sharepoint.com/sites/liber -ClientId <client-id> -Scope /sites/liber/Natuurkunde/Onderbouw/Licht -NoRecurse -Apply
```
Open Licht. Staan de vijf webonderdelen op de plek van de oude, en tonen ze de bestanden en links? Zet de pagina daarna terug:

```powershell
.\Restore-LiberPages.ps1 -SiteUrl https://liber-test.sharepoint.com/sites/liber -ClientId <client-id> -BackupFolder .\output\backup-<tijd> -Apply
```
Onder NoScript kan SharePoint het terugzetten van CEWP's weigeren. Het rapport meldt dan `fout`, en de pagina blijft ongewijzigd. Ook dat is een uitkomst: dan weet je dat terugzetten op Liber zonder custom script niet werkt (risico R5).

Daarna de hele site:
```powershell
.\Set-LiberWebParts.ps1 -SiteUrl https://liber-test.sharepoint.com/sites/liber -ClientId <client-id> -Apply
```

### 5.3 Masterpagina onder NoScript (H1)

Bij "Vak/Domein/Module toevoegen" stelt het webonderdeel na het aanmaken de masterpagina in met een `MERGE` op `/_api/web`. Je test die stap los, in de browser en met jouw rechten, net als het webonderdeel:

1. Open de module **Licht** en daarna de console van de ontwikkelhulpmiddelen (F12).
2. Plak dit erin:
   ```js
   const web = _spPageContextInfo.webAbsoluteUrl;
   const master = _spPageContextInfo.siteServerRelativeUrl.replace(/\/$/, '') + '/_catalogs/masterpage/seattle.master';
   const digest = (await (await fetch(web + '/_api/contextinfo', { method: 'POST', headers: { Accept: 'application/json;odata=nometadata' } })).json()).FormDigestValue;
   const res = await fetch(web + '/_api/web', {
     method: 'POST',
     headers: { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata', 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*', 'X-RequestDigest': digest },
     body: JSON.stringify({ MasterUrl: master, CustomMasterUrl: master })
   });
   console.log(res.status, await res.text());
   ```
3. Lees de uitkomst:
   - **204**: het mag. `createSubweb` werkt dan ook op Liber.
   - **403** (toegang geweigerd): NoScript blokkeert het. Dan moet `createSubweb` die fout netjes afhandelen, zoals voorgesteld in H1 van de review.

Zet `seattle.master` gerust op deze manier: dat is al de standaard.

### 5.4 Rechten

Maak in het Microsoft 365-beheercentrum twee testgebruikers aan (de proef heeft licenties genoeg). Voeg ze in de site toe via **Site-instellingen → Siterechten**:

| Testgebruiker | Groep | Verwacht |
|---|---|---|
| leerling | Bezoekers van Liber (lezen) | geen Editor Tools; volgen en ontvolgen werkt; geen foutmeldingen |
| docent | Leden van Liber (bewerken) | Editor Tools met de beheerlinks, zonder "Module hernoemen" en "Module verwijderen" |
| jij | Eigenaars van Liber | alles, ook hernoemen en verwijderen |

Test hernoemen en verwijderen op **Geluid**. Na het verwijderen bouw je hem terug met `New-LiberTestSite.ps1`. Vak, domein of module toevoegen geeft hier een fout over het sjabloon. Dat klopt: de Liber-sjablonen bestaan alleen in Liber.

### 5.5 De workbench (optioneel)

`npm run start` opent de workbench van Liber op school ([config/serve.json](config/serve.json)). Ga in de browser zelf naar de workbench van je testsite, bijvoorbeeld:
`https://liber-test.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Licht/_layouts/15/workbench.aspx`

## 6. Opruimen

```powershell
Connect-PnPOnline -Url https://liber-test-admin.sharepoint.com -ClientId <client-id> -Interactive
Remove-PnPTenantSite -Url https://liber-test.sharepoint.com/sites/liber -Force
```

De site gaat naar de prullenbak van het beheercentrum. Wil je opnieuw beginnen, verwijder hem daar dan ook (`Clear-PnPTenantRecycleBinItem`) en draai `New-LiberTestSite.ps1` opnieuw. Stop de proef op tijd als je terugkerende facturering niet al hebt uitgezet.

## Wat je terugmeldt

Noteer per stap de uitkomst in [TESTPLAN.md](TESTPLAN.md), vooral:
- of de XML van 5.1 overeenkwam, of wat er is aangepast;
- de statuscode van 5.3;
- of terugzetten onder NoScript werkte (5.2).

Met die drie uitkomsten kan de beheerder van school beslissen, en ben je op Liber zelf voorbereid.
