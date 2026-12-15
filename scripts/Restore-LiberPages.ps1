<#
.SYNOPSIS
    Restores pages converted by Set-LiberWebParts.ps1 to their old state, using the backup.

.DESCRIPTION
    Dry run by default. With -Apply, for each backed-up page:
      1. It imports the old CEWPs again from webparts.json.
      2. It writes back the old wiki text (with the ids of the re-imported CEWPs).
      3. It removes the Liber SPFx web parts that the placement script added (result.json).

    Caution: the blocked custom script setting (NoScript) can refuse importing CEWPs.
    In that case the page is not changed and the report says so.
    The old CEWPs do not work anyway (that is why the new web parts exist); restoring is
    only useful if the new page is worse than the old broken one.

.EXAMPLE
    .\Restore-LiberPages.ps1 -ClientId <app-id> -BackupFolder .\output\backup-20261215-201500
    .\Restore-LiberPages.ps1 -ClientId <app-id> -BackupFolder .\output\backup-20261215-201500 -Filter Natuurkunde__Onderbouw__Licht -Apply
#>
[CmdletBinding()]
param(
    [string]$SiteUrl = 'https://coornhert.sharepoint.com/sites/liber',
    [Parameter(Mandatory)][string]$ClientId,
    # A backup-<time> folder created by Set-LiberWebParts.ps1
    [Parameter(Mandatory)][string]$BackupFolder,
    # Only page folders whose name contains this text (e.g. "Natuurkunde__Onderbouw")
    [string]$Filter,
    [switch]$Apply,
    # Skip the confirmation question for -Apply.
    [switch]$Force,
    [string]$OutputFolder = (Join-Path $PSScriptRoot 'output')
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'LiberPlacement.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'LiberSharePoint.psm1') -Force
Import-Module PnP.PowerShell

$mode = if ($Apply) { 'terugzetten' } else { 'droogloop' }
New-Item -ItemType Directory -Force -Path $OutputFolder | Out-Null
$logPath = Join-Path $OutputFolder "terugzetten-$(Get-Date -Format 'yyyyMMdd-HHmmss')-$mode.csv"

$folders = @(Get-ChildItem -LiteralPath $BackupFolder -Directory |
    Where-Object { (Test-Path (Join-Path $_.FullName 'result.json')) -and (-not $Filter -or $_.Name -like "*$Filter*") })
Write-Host "Restore - $mode - $($folders.Count) page(s) in $BackupFolder" -ForegroundColor Cyan
if (-not $folders) { return }

if ($Apply -and -not $Force) {
    $answer = Read-Host "$($folders.Count) page(s) are really being restored. Type 'ja' to continue"
    if ($answer -cne 'ja') { Write-Host 'Stopped, nothing changed.'; return }
}

Connect-LiberSite -SiteUrl $SiteUrl -ClientId $ClientId

foreach ($folder in $folders) {
    $meta = Get-Content -LiteralPath (Join-Path $folder.FullName 'page.json') -Raw | ConvertFrom-Json
    $oldWebParts = @(Get-Content -LiteralPath (Join-Path $folder.FullName 'webparts.json') -Raw | ConvertFrom-Json)
    $result = Get-Content -LiteralPath (Join-Path $folder.FullName 'result.json') -Raw | ConvertFrom-Json
    $wiki = Get-Content -LiteralPath (Join-Path $folder.FullName 'wiki.html') -Raw
    $row = [ordered]@{ Tijd = (Get-Date).ToString('s'); Modus = $mode; Pagina = $meta.PageUrl; Status = ''; Melding = '' }

    try {
        $oldToNew = @{}
        foreach ($p in $result.PSObject.Properties) { $oldToNew[$p.Name] = [string]$p.Value }
        $toRestore = @($oldWebParts | Where-Object { $oldToNew.ContainsKey($_.Id) })
        if (@($toRestore | Where-Object { -not $_.Xml }).Count -gt 0) {
            throw 'No XML in the backup for one or more old web parts; cannot restore automatically.'
        }

        $context = Get-WebContext $meta.WebUrl
        $page = Read-LiberPage -Context $context -PageUrl $meta.PageUrl
        if (-not $page) { throw 'Page no longer exists.' }
        if ($page.CheckedOut) { throw 'Page is checked out; check it in first.' }
        $present = @($page.WebParts | ForEach-Object { $_.Id })
        $spfxStillThere = @($oldToNew.Values | Where-Object { $present -contains $_ })

        if (-not $Apply) {
            $row.Status = 'zou-terugzetten'
            $row.Melding = "$($toRestore.Count) CEWP('s) terug, $($spfxStillThere.Count) SPFx-webonderdeel/-delen weg"
        } else {
            # 1. Import the old CEWPs again (new ids)
            $reimportedIds = Add-WebPartsToWikiZone -Context $context -Manager $page.Manager -Xml @($toRestore | ForEach-Object { $_.Xml })
            $backMap = @{}
            for ($i = 0; $i -lt $toRestore.Count; $i++) { $backMap[$toRestore[$i].Id] = $reimportedIds[$i] }
            # 2. Old wiki text, pointing to the re-imported CEWPs
            try {
                Set-WikiHtml -Context $context -Item $page.Item -Html (Update-WikiWebPartIds -WikiHtml $wiki -Map $backMap)
            } catch {
                $wikiError = $_.Exception.Message
                try { Remove-PageWebParts -Context $context -Manager $page.Manager -Ids $reimportedIds }
                catch { Write-Warning "Removing the re-imported CEWPs failed as well: $($_.Exception.Message)" }
                throw "Writing back the wiki text failed, page unchanged: $wikiError"
            }
            # 3. Remove the SPFx web parts
            Remove-PageWebParts -Context $context -Manager $page.Manager -Ids $spfxStillThere
            $row.Status = 'teruggezet'
        }
    } catch {
        $row.Status = 'fout'
        $row.Melding = $_.Exception.Message -replace '\s+', ' '
        Write-Warning "$($meta.PageUrl) - $($row.Melding)"
    }
    [pscustomobject]$row | Export-Csv -LiteralPath $logPath -Append -NoTypeInformation -Encoding utf8BOM -Delimiter ';'
}
Write-Host "Report: $logPath"
