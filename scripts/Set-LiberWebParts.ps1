<#
.SYNOPSIS
    Replaces the old CEWPs (the blocked Liber scripts) on every Introductiepagina.aspx
    with the Liber SPFx web parts, in the same place.

.DESCRIPTION
    Dry run by default: the script reads every page and reports what it would do, without changing anything.
    Only with -Apply does it change pages. Per page:
      1. It reads the web parts and the wiki text, and decides with the mapping
         (liber-webparts.json) which CEWPs are replaced.
      2. It saves a backup: the wiki text and the XML of every web part (output\backup-...).
      3. It adds the SPFx web parts to the hidden web part zone of the wiki page.
      4. It replaces the id of each old CEWP in the wiki text with the id of the new web part,
         so that each new web part appears where the old one was.
      5. It removes the old CEWPs.
    If step 4 fails, the new web parts are removed again and the page stays unchanged.

    Pages that have already been converted are skipped, so the script can always be run again
    (for example after a crash or throttling).

    Requirements:
      - PowerShell 7.4 or newer and the PnP.PowerShell module (Install-Module PnP.PowerShell -Scope CurrentUser)
      - an Entra ID app registration for PnP PowerShell (-ClientId), approved by an administrator
      - the liber-spfx app installed and available on the sites concerned (not needed for a dry run)

.EXAMPLE
    # Dry run for the whole of Liber: changes nothing, writes a report (CSV)
    .\Set-LiberWebParts.ps1 -ClientId <app-id>

.EXAMPLE
    # Dry run, then apply, only for the test vak and everything below it
    .\Set-LiberWebParts.ps1 -ClientId <app-id> -Scope /sites/liber/ZZTestLiber
    .\Set-LiberWebParts.ps1 -ClientId <app-id> -Scope /sites/liber/ZZTestLiber -Apply

.EXAMPLE
    # Apply one module
    .\Set-LiberWebParts.ps1 -ClientId <app-id> -Scope /sites/liber/Natuurkunde/Onderbouw/Licht -NoRecurse -Apply
#>
[CmdletBinding()]
param(
    [string]$SiteUrl = 'https://coornhert.sharepoint.com/sites/liber',

    [Parameter(Mandatory)]
    [string]$ClientId,

    # Server-relative path of the subsite to start from (that site and everything below it). Empty = the whole of Liber.
    [string]$Scope,

    # Only the site from -Scope itself, not its subsites.
    [switch]$NoRecurse,

    # Actually change the pages. Without it: dry run.
    [switch]$Apply,

    # Skip the confirmation question for -Apply.
    [switch]$Force,

    # Stop after this many pages that were (or would be) changed. 0 = no limit.
    [int]$MaxPages = 0,

    # Pause between pages, against throttling.
    [int]$DelayMs = 300,

    [string]$PageName = 'SitePages/Introductiepagina.aspx',

    [string]$OutputFolder = (Join-Path $PSScriptRoot 'output')
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'LiberPlacement.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'LiberSharePoint.psm1') -Force

if (-not (Get-Module -ListAvailable PnP.PowerShell)) {
    throw 'PnP.PowerShell is not installed. Run: Install-Module PnP.PowerShell -Scope CurrentUser'
}
Import-Module PnP.PowerShell

$mapping = Get-LiberMapping
$siteUri = [uri]$SiteUrl
$origin = "$($siteUri.Scheme)://$($siteUri.Host)"
$siteRel = $siteUri.AbsolutePath.TrimEnd('/')
$startRel = if ($Scope) { '/' + $Scope.Trim('/') } else { $siteRel }
if (-not $startRel.StartsWith($siteRel, [StringComparison]::OrdinalIgnoreCase)) {
    throw "-Scope $Scope does not lie within $siteRel"
}

$runId = Get-Date -Format 'yyyyMMdd-HHmmss'
$mode = if ($Apply) { 'toepassen' } else { 'droogloop' }
New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null
$logPath = Join-Path $OutputFolder "plaatsing-$runId-$mode.csv"
$backupRoot = Join-Path $OutputFolder "backup-$runId"

# ---------- SharePoint ----------

function Save-PageBackup {
    param([string]$Folder, $Page, [string]$WebUrl, [string]$PageUrl, [int]$Level)
    New-Item -ItemType Directory -Force -Path $Folder | Out-Null
    Set-Content -LiteralPath (Join-Path $Folder 'wiki.html') -Value $Page.WikiHtml -Encoding utf8 -NoNewline
    $Page.WebParts | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $Folder 'webparts.json') -Encoding utf8
    [ordered]@{ WebUrl = $WebUrl; PageUrl = $PageUrl; Level = $Level; SavedAt = (Get-Date).ToString('o') } |
        ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Folder 'page.json') -Encoding utf8
}

function Convert-LiberPage {
    <# Performs the replacement on one page. Returns a hashtable old id -> new id. #>
    param($Context, $Page, $Plan)
    $replace = @($Plan.Replace)

    # 3. Add the new web parts to the hidden zone of the wiki page
    $xml = @($replace | ForEach-Object { New-LiberWebPartXml -Replacement $_.Replacement })
    $newIds = Add-WebPartsToWikiZone -Context $Context -Manager $Page.Manager -Xml $xml
    $map = @{}
    for ($i = 0; $i -lt $replace.Count; $i++) { $map[$replace[$i].OldId] = $newIds[$i] }

    # 4. Point the wiki text at the new web parts; on failure, roll back
    try {
        Set-WikiHtml -Context $Context -Item $Page.Item -Html (Update-WikiWebPartIds -WikiHtml $Page.WikiHtml -Map $map)
    } catch {
        $wikiError = $_.Exception.Message
        try { Remove-PageWebParts -Context $Context -Manager $Page.Manager -Ids $newIds }
        catch { Write-Warning "Removing the newly added web parts failed as well: $($_.Exception.Message)" }
        throw "Updating the wiki text failed, the page is unchanged: $wikiError"
    }

    # 5. Remove the old CEWPs
    try {
        Remove-PageWebParts -Context $Context -Manager $Page.Manager -Ids @($map.Keys)
    } catch {
        throw "NEW web parts placed, but removing the old CEWPs failed (they are no longer visible): $($_.Exception.Message)"
    }
    $map
}

function Write-LogRow {
    param([System.Collections.IDictionary]$Row)
    [pscustomobject]$Row | Export-Csv -LiteralPath $logPath -Append -NoTypeInformation -Encoding utf8BOM -Delimiter ';'
}

# ---------- start ----------

Write-Host "Liber placement script - $mode" -ForegroundColor Cyan
Write-Host "Start: $origin$startRel$(if ($NoRecurse) { ' (subsites skipped)' })"
Write-Host "Log:   $logPath"

Connect-LiberSite -SiteUrl $SiteUrl -ClientId $ClientId

$startContext = Get-WebContext ($origin + $startRel)
$startWeb = $startContext.Web
$startContext.Load($startWeb)
Invoke-Query $startContext
$webs = @([pscustomobject]@{ ServerRelativeUrl = $startWeb.ServerRelativeUrl; Title = $startWeb.Title })
if (-not $NoRecurse) {
    Write-Host 'Collecting subsites (this can take a minute)...'
    $connection = Connect-PnPOnline -Url ($origin + $startRel) -ClientId $ClientId -Interactive -ReturnConnection
    $webs += @(Get-PnPSubWeb -Recurse -Connection $connection -Includes ServerRelativeUrl, Title |
        ForEach-Object { [pscustomobject]@{ ServerRelativeUrl = $_.ServerRelativeUrl; Title = $_.Title } })
}
$webs = @($webs | Sort-Object ServerRelativeUrl)
Write-Host "$($webs.Count) site(s) found."

if ($Apply -and -not $Force) {
    $what = if ($Scope) { "$($webs.Count) site(s) from $startRel" } else { "the WHOLE of Liber ($($webs.Count) sites)" }
    $expectedAnswer = if ($Scope) { 'ja' } else { 'ALLES' }
    $answer = Read-Host "Pages are really being changed in $what. Type '$expectedAnswer' to continue"
    if ($answer -cne $expectedAnswer) { Write-Host 'Stopped, nothing changed.'; return }
}

$counts = [ordered]@{}
$changed = 0
$index = 0
foreach ($web in $webs) {
    $index++
    $webRel = $web.ServerRelativeUrl.TrimEnd('/')
    $pageUrl = "$webRel/$PageName"
    $level = Get-LiberLevel -SiteServerRelativeUrl $siteRel -WebServerRelativeUrl $webRel
    $row = [ordered]@{
        Tijd = (Get-Date).ToString('s'); Modus = $mode; Niveau = $level; Site = $webRel; Titel = $web.Title
        Status = ''; Vervangen = ''; Onbekend = ''; NieuweIds = ''; Melding = ''
    }
    Write-Progress -Activity "Liber $mode" -Status $webRel -PercentComplete (100 * $index / $webs.Count)

    try {
        $context = Get-WebContext ($origin + $webRel)
        $page = Read-LiberPage -Context $context -PageUrl $pageUrl
        if (-not $page) {
            $row.Status = 'geen-pagina'
        } else {
            $plan = Get-LiberPagePlan -Mapping $mapping -Level $level -WebParts $page.WebParts -WikiHtml $page.WikiHtml
            $row.Vervangen = ($plan.Replace | ForEach-Object { $_.Script }) -join ', '
            $row.Onbekend = $plan.Unknown -join ', '
            $row.Melding = $plan.Warnings -join ' | '
            $row.Status = $plan.Status

            if ($plan.Status -eq 'te-doen' -and $page.CheckedOut) {
                $row.Status = 'uitgecheckt'
                $row.Melding = ("page is checked out; check it in first | " + $row.Melding).TrimEnd(' |')
            } elseif ($plan.Status -eq 'te-doen' -and $Apply) {
                Save-PageBackup -Folder (Join-Path $backupRoot (Get-SafeFolderName $webRel)) -Page $page `
                    -WebUrl ($origin + $webRel) -PageUrl $pageUrl -Level $level
                $map = Convert-LiberPage -Context $context -Page $page -Plan $plan
                $row.NieuweIds = ($map.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" }) -join ' '
                $map | ConvertTo-Json | Set-Content -LiteralPath (Join-Path (Join-Path $backupRoot (Get-SafeFolderName $webRel)) 'result.json') -Encoding utf8
                $row.Status = 'gereed'
            }
        }
    } catch {
        $row.Status = 'fout'
        $row.Melding = ($_.Exception.Message -replace '\s+', ' ')
        Write-Warning "$webRel - $($row.Melding)"
    }

    Write-LogRow $row
    $counts[$row.Status] = 1 + ($(if ($counts.Contains($row.Status)) { $counts[$row.Status] } else { 0 }))
    if ($row.Status -in 'gereed', 'te-doen') { $changed++ }
    if ($MaxPages -gt 0 -and $changed -ge $MaxPages) {
        Write-Host "Limit of $MaxPages page(s) reached, stopping."
        break
    }
    if ($DelayMs -gt 0) { Start-Sleep -Milliseconds $DelayMs }
}
Write-Progress -Activity "Liber $mode" -Completed

Write-Host ''
Write-Host "Done ($mode). Pages per status:" -ForegroundColor Cyan
$counts.GetEnumerator() | ForEach-Object { Write-Host ("  {0,-12} {1}" -f $_.Key, $_.Value) }
Write-Host "Report: $logPath"
if ($Apply) { Write-Host "Backup: $backupRoot (restore with Restore-LiberPages.ps1)" }
if (-not $Apply) { Write-Host "Nothing has been changed. Check the report, then run again with -Apply (start with -Scope on a test vak)." }
