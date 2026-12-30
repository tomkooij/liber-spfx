<#
.SYNOPSIS
    Builds a small copy of Liber in your OWN test tenant, to test liber-spfx.sppkg and the placement scripts.
    Never for the school tenant: the script refuses coornhert.sharepoint.com.

.DESCRIPTION
    Creates (or completes) a classic team site (STS#0, Dutch) that is built like Liber:

      <site>                              root:   Introductiepagina with the 3 root CEWPs
      <site>/Natuurkunde                  vak:    library Vakinhoud (study guides), SiteStructure CEWP
      <site>/Natuurkunde/Onderbouw        domein: SiteStructure CEWP
      <site>/Natuurkunde/Onderbouw/Licht  module: Documenten and Paginas with Compendium/Opdrachten/Toetsen,
      <site>/Natuurkunde/Onderbouw/Geluid         Handige links, Lesplan, and the 5 module CEWPs
      <site>/Biologie                     vak without domains
      <site>/Zoeken                       not a vak, no page (skipped by "Alle vakken")

    Every subsite gets SitePages/Introductiepagina.aspx as a classic wiki page, with the old CEWPs in the hidden
    zone and markers in the wiki text, exactly the form Set-LiberWebParts.ps1 expects. The CEWPs point to
    Style Library scripts that do not exist; only the file name in ContentLink matters to the placement script.

    Adding CEWPs needs custom script, so the script allows it on this site while building and blocks it again
    at the end (NoScript, as on Liber). Run it again at any time: what already exists is skipped.

    Requirements: you are SharePoint or global administrator of the test tenant, PnP.PowerShell, and an
    Entra ID app registration for PnP (see TESTTENANT.md).

.EXAMPLE
    .\New-LiberTestSite.ps1 -SiteUrl https://contoso.sharepoint.com/sites/liber -ClientId <app-id> -Owner admin@contoso.onmicrosoft.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SiteUrl,
    [Parameter(Mandatory)][string]$ClientId,
    # Owner of the new site collection: your own admin account in the test tenant.
    [Parameter(Mandatory)][string]$Owner,
    # Leave custom script allowed at the end (default: blocked again, like Liber).
    [switch]$KeepCustomScript
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
Import-Module (Join-Path $PSScriptRoot 'LiberPlacement.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'LiberSharePoint.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'LiberTestTenant.psm1') -Force
Import-Module PnP.PowerShell

$SiteUrl = $SiteUrl.TrimEnd('/')
$siteUri = [uri]$SiteUrl
if ($siteUri.Host -notmatch '^([a-z0-9-]+)\.sharepoint\.com$') {
    throw "Expected https://<tenant>.sharepoint.com/sites/<name>, got $SiteUrl"
}
if ($Matches[1] -like 'coornhert*') {
    throw 'This script is only for your own test tenant, never for the school tenant.'
}
$adminUrl = "https://$($Matches[1])-admin.sharepoint.com"
$siteRel = $siteUri.AbsolutePath.TrimEnd('/')
$structure = Get-LiberTestStructure

# ---------- helpers (CSOM, with the login of Connect-LiberSite) ----------

function Test-FileExist {
    param($Context, [string]$ServerRelativeUrl)
    $file = $Context.Web.GetFileByServerRelativeUrl($ServerRelativeUrl)
    $Context.Load($file)
    try { Invoke-Query $Context; return $true }
    catch {
        if ($_.Exception.ToString() -match 'File Not Found|-2147024894|-2130575338|\(404\)') { return $false }
        throw
    }
}

function Initialize-SubWeb {
    <# Creates the subsite (Dutch, classic team site, permissions of the parent) if it does not exist. #>
    param([string]$ParentUrl, [string]$Segment, [string]$Title)
    $context = Get-WebContext $ParentUrl
    $webs = $context.Web.Webs
    $context.Load($webs)
    Invoke-Query $context
    $wanted = ([uri]"$ParentUrl/$Segment").AbsolutePath
    if (-not ($webs | Where-Object { $_.ServerRelativeUrl -ieq $wanted })) {
        $info = [Microsoft.SharePoint.Client.WebCreationInformation]::new()
        $info.Url = $Segment
        $info.Title = $Title
        $info.Language = 1043
        $info.WebTemplate = 'STS#0'
        $info.UseSamePermissionsAsParentSite = $true
        [void]$context.Web.Webs.Add($info)
        Invoke-Query $context
        Write-Host "  + subsite $wanted" -ForegroundColor Green
    }
}

function Initialize-List {
    <#
    Returns the list with this title and URL, creating it if needed. A list with the same title but another URL
    (the standard library "Documenten" lives at Shared Documents) is renamed out of the way, because the
    Liber web parts look lists up by title and the folders by URL.
    #>
    param($Context, [string]$Title, [string]$Url, [Microsoft.SharePoint.Client.ListTemplateType]$Template)
    $lists = $Context.Web.Lists
    $Context.Load($lists)
    Invoke-Query $Context
    $list = $lists | Where-Object { $_.Title -eq $Title } | Select-Object -First 1
    if ($list) {
        $Context.Load($list.RootFolder)
        Invoke-Query $Context
        if ($list.RootFolder.ServerRelativeUrl -like "*/$Url") { return $list }
        $list.Title = "$Title (standaard)"
        $list.Update()
        Invoke-Query $Context
        Write-Host "  ~ list '$Title' at $($list.RootFolder.ServerRelativeUrl) renamed to '$Title (standaard)'"
    }
    $info = [Microsoft.SharePoint.Client.ListCreationInformation]::new()
    $info.Title = $Title
    $info.Url = $Url
    $info.TemplateType = [int]$Template
    $list = $Context.Web.Lists.Add($info)
    $Context.Load($list)
    Invoke-Query $Context
    Write-Host "  + list $Title" -ForegroundColor Green
    $list
}

function Initialize-Folder {
    <# Folder path below the root of a list, e.g. "Compendium/Hoofdstuk 1"; existing folders are reused. #>
    param($Context, $List, [string]$Path)
    $folder = $List.RootFolder
    foreach ($name in ($Path -split '/' | Where-Object { $_ })) { $folder = $folder.Folders.Add($name) }
    $Context.Load($folder)
    Invoke-Query $Context
    $folder
}

function Add-TestContent {
    <# Uploads a test file (.docx or .pdf, overwritten on each run) or creates a wiki page (.aspx, only once). #>
    param($Context, $Folder, [string]$Name, [string]$WebTitle)
    $url = "$($Folder.ServerRelativeUrl)/$Name"
    $text = "$WebTitle - $([System.IO.Path]::GetFileNameWithoutExtension($Name))"
    switch ([System.IO.Path]::GetExtension($Name).ToLowerInvariant()) {
        '.aspx' {
            if (Test-FileExist -Context $Context -ServerRelativeUrl $url) { return }
            $page = $Folder.Files.AddTemplateFile($url, [Microsoft.SharePoint.Client.TemplateFileType]::WikiPage)
            $item = $page.ListItemAllFields
            $Context.Load($item)
            Invoke-Query $Context
            Set-WikiHtml -Context $Context -Item $item -Html "<h2>$text</h2><p>Een lespagina in de wikibibliotheek Paginas.</p>"
        }
        '.pdf' { $content = New-TestPdf $text }
        default { $content = New-TestDocx $text }
    }
    if ($Name -like '*.aspx') { return }
    $info = [Microsoft.SharePoint.Client.FileCreationInformation]::new()
    $info.Url = $Name
    $info.Content = $content
    $info.Overwrite = $true
    [void]$Folder.Files.Add($info)
    Invoke-Query $Context
}

function Initialize-IntroPage {
    <# SitePages/Introductiepagina.aspx as the home page, with the old CEWPs (only if the page has no web parts yet). #>
    param($Context, [string]$WebRel, [string]$Title, [string[]]$Scripts)
    $pageUrl = "$WebRel/SitePages/Introductiepagina.aspx"
    $page = Read-LiberPage -Context $Context -PageUrl $pageUrl
    if (-not $page) {
        $sitePages = $Context.Web.Lists.EnsureSitePagesLibrary()
        [void]$sitePages.RootFolder.Files.AddTemplateFile($pageUrl, [Microsoft.SharePoint.Client.TemplateFileType]::WikiPage)
        $Context.Web.RootFolder.WelcomePage = 'SitePages/Introductiepagina.aspx'
        $Context.Web.RootFolder.Update()
        Invoke-Query $Context
        $page = Read-LiberPage -Context $Context -PageUrl $pageUrl
    }
    if (@($page.WebParts).Count -gt 0) {
        Write-Host "  = $pageUrl already has web parts"
        return
    }
    # Same form as on Liber: absolute-path ContentLink, handigelinks.js in lower case (lower-case path too)
    $xml = @(foreach ($script in $Scripts) {
            $folder = if ($script -ceq $script.ToLowerInvariant()) { "$siteRel/style library/js" } else { "$siteRel/Style Library/JS" }
            New-TestCewpXml -ContentLink "$folder/$script" -Title ([System.IO.Path]::GetFileNameWithoutExtension($script))
        })
    $ids = Add-WebPartsToWikiZone -Context $Context -Manager $page.Manager -Xml $xml
    $html = "<h1>$Title</h1>" + (($ids | ForEach-Object { New-TestWikiBox $_ }) -join '<p></p>')
    Set-WikiHtml -Context $Context -Item $page.Item -Html $html
    Write-Host "  + $pageUrl with $($ids.Count) CEWP(s)" -ForegroundColor Green
}

function Initialize-ModuleList {
    <# Libraries and lists of a module or vak, with folders, files and links from the structure. #>
    param($Context, $Web)
    $libraries = @{
        Documenten  = [Microsoft.SharePoint.Client.ListTemplateType]::DocumentLibrary
        Paginas     = [Microsoft.SharePoint.Client.ListTemplateType]::WebPageLibrary
        Vakinhoud   = [Microsoft.SharePoint.Client.ListTemplateType]::DocumentLibrary
    }
    if ($Web.Contains('Files')) {
        foreach ($path in $Web.Files.Keys) {
            $libraryName = ($path -split '/')[0]
            $list = Initialize-List -Context $Context -Title $libraryName -Url $libraryName -Template $libraries[$libraryName]
            $folder = Initialize-Folder -Context $Context -List $list -Path ($path.Substring($libraryName.Length).Trim('/'))
            foreach ($name in $Web.Files[$path]) { Add-TestContent -Context $Context -Folder $folder -Name $name -WebTitle $Web.Title }
        }
    }
    if ($Web.Contains('Links')) {
        [void](Initialize-List -Context $Context -Title 'Lesplan' -Url 'Lesplan' -Template DocumentLibrary)
        $links = Initialize-List -Context $Context -Title 'Handige links' -Url 'Lists/Handige links' -Template Links
        if ($links.ItemCount -eq 0) {
            foreach ($link in $Web.Links) {
                $item = $links.AddItem([Microsoft.SharePoint.Client.ListItemCreationInformation]::new())
                $value = [Microsoft.SharePoint.Client.FieldUrlValue]::new()
                $value.Url = $link.Url
                $value.Description = $link.Description
                $item['URL'] = $value
                $item.Update()
            }
            Invoke-Query $Context
            Write-Host "  + $(@($Web.Links).Count) link(s)" -ForegroundColor Green
        }
    }
}

# ---------- site collection and custom script (admin center) ----------

Write-Host "Liber test site: $SiteUrl" -ForegroundColor Cyan
Write-Host "Signing in to $adminUrl ..."
$admin = Connect-PnPOnline -Url $adminUrl -ClientId $ClientId -Interactive -ReturnConnection

$tenantSite = $null
try { $tenantSite = Get-PnPTenantSite -Identity $SiteUrl -Connection $admin } catch { $tenantSite = $null }
if (-not $tenantSite) {
    Write-Host 'Creating the classic team site (STS#0, Dutch); this can take a few minutes...'
    New-PnPTenantSite -Url $SiteUrl -Title $structure.Root.Title -Owner $Owner -Template 'STS#0' -Lcid 1043 -TimeZone 4 -Wait -Connection $admin
}

Write-Host 'Allowing custom script on this site while building (needed to add CEWPs)...'
Set-PnPTenantSite -Identity $SiteUrl -DenyAddAndCustomizePages:$false -Connection $admin
for ($i = 0; $i -lt 20; $i++) {
    if ([string](Get-PnPTenantSite -Identity $SiteUrl -Connection $admin).DenyAddAndCustomizePages -eq 'Disabled') { break }
    Start-Sleep -Seconds 15
}

try {
    # ---------- content (site itself) ----------
    Connect-LiberSite -SiteUrl $SiteUrl -ClientId $ClientId

    Write-Host "Root ($siteRel)" -ForegroundColor Cyan
    Initialize-IntroPage -Context (Get-WebContext $SiteUrl) -WebRel $siteRel -Title $structure.Root.Title -Scripts $structure.Root.Scripts

    foreach ($web in $structure.Webs) {
        $segments = @($web.Path -split '/')
        $parentUrl = if ($segments.Count -gt 1) { "$SiteUrl/$($segments[0..($segments.Count - 2)] -join '/')" } else { $SiteUrl }
        $webUrl = "$SiteUrl/$($web.Path)"
        Write-Host "$($web.Title) ($siteRel/$($web.Path))" -ForegroundColor Cyan
        Initialize-SubWeb -ParentUrl $parentUrl -Segment $segments[-1] -Title $web.Title
        $context = Get-WebContext $webUrl
        Initialize-ModuleList -Context $context -Web $web
        if (@($web.Scripts).Count -gt 0) {
            Initialize-IntroPage -Context $context -WebRel "$siteRel/$($web.Path)" -Title $web.Title -Scripts $web.Scripts
        }
    }
} finally {
    if (-not $KeepCustomScript) {
        Write-Host 'Blocking custom script again (NoScript, as on Liber)...'
        Set-PnPTenantSite -Identity $SiteUrl -DenyAddAndCustomizePages:$true -Connection $admin
    }
}

Write-Host ''
Write-Host 'Done. Next: install the .sppkg and run the placement script against this site (see TESTTENANT.md):' -ForegroundColor Cyan
Write-Host "  .\Set-LiberWebParts.ps1 -SiteUrl $SiteUrl -ClientId $ClientId"
Write-Host "Old-style pages show errors in the CEWPs (the Style Library scripts do not exist): that is expected, as on Liber now."
