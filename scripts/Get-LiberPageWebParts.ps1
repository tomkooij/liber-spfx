<#
.SYNOPSIS
    Shows which web parts are on a Liber page (read only), and optionally saves their XML.

.DESCRIPTION
    Use it for:
      - checking what Set-LiberWebParts.ps1 will see on one page;
      - the first check of the generated SPFx XML: place one Liber web part BY HAND on a test page
        (Edit page -> Insert -> Web part -> Liber), export its XML with -ExportFolder and compare it with
        the XML this script generates for it (-ShowTemplate). If they differ, adjust
        New-LiberWebPartXml in LiberPlacement.psm1 to match.

.EXAMPLE
    .\Get-LiberPageWebParts.ps1 -ClientId <app-id> -WebUrl https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Licht
    .\Get-LiberPageWebParts.ps1 -ClientId <app-id> -WebUrl <url> -ExportFolder .\output\xml -ShowTemplate loadFilesToetsen.js
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ClientId,
    [Parameter(Mandatory)][string]$WebUrl,
    [string]$PageName = 'SitePages/Introductiepagina.aspx',
    [string]$ExportFolder,
    # Script name from liber-webparts.json: also show the XML that the placement script would generate for it.
    [string]$ShowTemplate
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'LiberPlacement.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'LiberSharePoint.psm1') -Force
Import-Module PnP.PowerShell

$uri = [uri]$WebUrl
$webRel = $uri.AbsolutePath.TrimEnd('/')
$siteRel = '/' + (($webRel.Trim('/') -split '/')[0..1] -join '/')
$mapping = Get-LiberMapping

Connect-LiberSite -SiteUrl $WebUrl -ClientId $ClientId
$context = Get-WebContext $WebUrl
$page = Read-LiberPage -Context $context -PageUrl "$webRel/$PageName"
if (-not $page) { throw "Page $webRel/$PageName not found." }

$level = Get-LiberLevel -SiteServerRelativeUrl $siteRel -WebServerRelativeUrl $webRel
$wikiIds = Get-WikiWebPartIds $page.WikiHtml
$page.WebParts | ForEach-Object {
    [pscustomobject]@{
        Id          = $_.Id
        Titel       = $_.Title
        Script      = Get-ContentLinkScript $_.Xml
        SpfxId      = Get-ClientSideComponentId $_.Xml
        InWikitekst = $wikiIds -contains $_.Id
        XmlGelezen  = [bool]$_.Xml
    }
} | Format-Table -AutoSize

$plan = Get-LiberPagePlan -Mapping $mapping -Level $level -WebParts $page.WebParts -WikiHtml $page.WikiHtml
Write-Host "Level $level - plan: $($plan.Status)" -ForegroundColor Cyan
$plan.Warnings | ForEach-Object { Write-Host "  let op: $_" -ForegroundColor Yellow }
if ($page.CheckedOut) { Write-Host '  the page is checked out' -ForegroundColor Yellow }

if ($ExportFolder) {
    New-Item -ItemType Directory -Force -Path $ExportFolder | Out-Null
    Set-Content -LiteralPath (Join-Path $ExportFolder 'wiki.html') -Value $page.WikiHtml -Encoding utf8
    foreach ($wp in $page.WebParts) {
        if ($wp.Xml) { Set-Content -LiteralPath (Join-Path $ExportFolder "$($wp.Id).xml") -Value $wp.Xml -Encoding utf8 }
    }
    Write-Host "XML saved in $ExportFolder"
}

if ($ShowTemplate) {
    $r = $mapping.ByScript[$ShowTemplate.ToLowerInvariant()]
    if (-not $r) { throw "Unknown script name $ShowTemplate (see liber-webparts.json)." }
    Write-Host "`nGenerated XML for ${ShowTemplate}:" -ForegroundColor Cyan
    New-LiberWebPartXml -Replacement $r
}
