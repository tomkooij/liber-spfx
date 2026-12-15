# Pure functions for the placement scripts. They do not talk to SharePoint,
# so they can be tested offline (scripts/test/Test-LiberPlacement.ps1).

Set-StrictMode -Version Latest

$script:GuidPattern = '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'

function Get-LiberMapping {
    <# Reads scripts/liber-webparts.json. Keys of the returned table are script file names in lowercase. #>
    param([string]$Path = (Join-Path $PSScriptRoot 'liber-webparts.json'))
    $config = Get-Content -LiteralPath $Path -Raw -Encoding utf8 | ConvertFrom-Json
    $byScript = @{}
    foreach ($r in $config.replacements) { $byScript[$r.script.ToLowerInvariant()] = $r }
    $expected = @{}
    foreach ($p in $config.expectedPerLevel.PSObject.Properties) {
        $expected[[int]$p.Name] = @($p.Value | ForEach-Object { $_.ToLowerInvariant() })
    }
    [pscustomobject]@{ ByScript = $byScript; ExpectedPerLevel = $expected }
}

function Get-ContentLinkScript {
    <#
    The script file name from the ContentLink of a CEWP (lowercase), or $null.
    Works for both v2 (.dwp) and v3 (.webpart) XML, and for encoded or relative links.
    #>
    param([string]$WebPartXml)
    if (-not $WebPartXml) { return $null }
    $m = [regex]::Match($WebPartXml, '<ContentLink\b[^>]*>\s*([^<]*?)\s*</ContentLink>', 'IgnoreCase')
    if (-not $m.Success) {
        $m = [regex]::Match($WebPartXml, '<property\s+name="ContentLink"[^>]*>\s*([^<]*?)\s*</property>', 'IgnoreCase')
    }
    if (-not $m.Success -or -not $m.Groups[1].Value) { return $null }
    $link = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value)
    # Ongeldige %-codes: de link blijft dan zoals hij is
    try { $link = [uri]::UnescapeDataString($link) } catch { Write-Verbose "Could not unescape $link" }
    $link = ($link -split '[?#]')[0]
    $leaf = ($link -split '/')[-1]
    if (-not $leaf) { return $null }
    $leaf.ToLowerInvariant()
}

function Get-ClientSideComponentId {
    <# The SPFx component id of an already placed SPFx web part (ClientSideWebPart), or $null. #>
    param([string]$WebPartXml)
    if (-not $WebPartXml) { return $null }
    $m = [regex]::Match($WebPartXml, '<property\s+name="ClientSideWebPartId"[^>]*>\s*(' + $script:GuidPattern + ')\s*</property>', 'IgnoreCase')
    if ($m.Success) { $m.Groups[1].Value.ToLowerInvariant() } else { $null }
}

function ConvertTo-XmlText {
    param([string]$Text)
    [System.Security.SecurityElement]::Escape($Text)
}

function New-LiberWebPartXml {
    <#
    Web part XML (v3) for an SPFx web part on a classic page:
    type ClientSideWebPart, with the component id and the properties as JSON in ClientSideWebPartData.
    ChromeType None: the Liber web parts draw their own title bar.
    #>
    param(
        [Parameter(Mandatory)] $Replacement,
        [string]$InstanceId = ([guid]::NewGuid().ToString())
    )
    $componentId = $Replacement.componentId.ToLowerInvariant()
    $data = [ordered]@{
        id                     = $componentId
        instanceId             = $InstanceId
        title                  = $Replacement.title
        description            = $Replacement.title
        serverProcessedContent = [ordered]@{ htmlStrings = @{}; searchablePlainTexts = @{}; imageSources = @{}; links = @{} }
        dataVersion            = '1.0'
        properties             = $Replacement.properties
    }
    $json = $data | ConvertTo-Json -Depth 10 -Compress
    $attribute = [System.Net.WebUtility]::HtmlEncode($json)
    $html = '<div data-sp-webpart="" data-sp-webpartdataversion="1.0" data-sp-webpartdata="' + $attribute + '">' +
        '<div data-sp-componentid="">' + $componentId + '</div>' +
        '<div data-sp-htmlproperties=""></div></div>'

    $title = ConvertTo-XmlText $Replacement.title
    @"
<webParts>
  <webPart xmlns="http://schemas.microsoft.com/WebPart/v3">
    <metaData>
      <type name="Microsoft.SharePoint.WebPartPages.ClientSideWebPart, Microsoft.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" />
      <importErrorMessage>Dit webonderdeel kan niet worden geïmporteerd.</importErrorMessage>
    </metaData>
    <data>
      <properties>
        <property name="Title" type="string">$title</property>
        <property name="Description" type="string">$title</property>
        <property name="ChromeType" type="chrometype">None</property>
        <property name="AllowClose" type="bool">False</property>
        <property name="AllowHide" type="bool">False</property>
        <property name="ClientSideWebPartId" type="System.Guid, mscorlib, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089">$componentId</property>
        <property name="ClientSideWebPartData" type="string">$(ConvertTo-XmlText $html)</property>
      </properties>
    </data>
  </webPart>
</webParts>
"@
}

function Get-WikiWebPartIds {
    <# All web part ids that the wiki text refers to (div_<id> markers), in lowercase. #>
    param([string]$WikiHtml)
    if (-not $WikiHtml) { return @() }
    @([regex]::Matches($WikiHtml, 'id=["'']div_(' + $script:GuidPattern + ')["'']', 'IgnoreCase') |
        ForEach-Object { $_.Groups[1].Value.ToLowerInvariant() } | Select-Object -Unique)
}

function Update-WikiWebPartIds {
    <#
    Replaces the old web part ids in the wiki text with the new ones
    (div_<id>, vid_<id> and the id as a class), so that every new web part appears where the old one was.
    $Map: hashtable old id -> new id.
    #>
    param([string]$WikiHtml, [hashtable]$Map)
    $result = $WikiHtml
    foreach ($old in $Map.Keys) {
        $result = [regex]::Replace($result, [regex]::Escape($old), $Map[$old].ToLowerInvariant(), 'IgnoreCase')
    }
    $result
}

function Get-LiberPagePlan {
    <#
    Decides what happens to a page, without changing anything.
    $WebParts: objects with Id, Title, Xml (export of each web part on the page).
    Returns Status:
      te-doen      CEWPs found that get replaced
      al-omgezet   no old CEWPs, but Liber SPFx web parts are present
      niets        no old CEWPs and no Liber web parts
      afwijkend    a CEWP to replace is not referenced in the wiki text (would be invisible): leave the page alone
    Warnings: unknown script CEWPs and differences from what is expected for this level.
    #>
    param(
        [Parameter(Mandatory)] $Mapping,
        [Parameter(Mandatory)] [int]$Level,
        [object[]]$WebParts = @(),
        [string]$WikiHtml
    )
    $liberComponentIds = @($Mapping.ByScript.Values | ForEach-Object { $_.componentId.ToLowerInvariant() })
    $wikiIds = Get-WikiWebPartIds $WikiHtml
    $replace = @()
    $unknown = @()
    $spfx = @()
    foreach ($wp in $WebParts) {
        $scriptName = Get-ContentLinkScript $wp.Xml
        $componentId = Get-ClientSideComponentId $wp.Xml
        if ($scriptName -and $Mapping.ByScript.ContainsKey($scriptName)) {
            $replace += [pscustomobject]@{
                OldId       = ([string]$wp.Id).ToLowerInvariant()
                OldTitle    = $wp.Title
                Script      = $scriptName
                Replacement = $Mapping.ByScript[$scriptName]
                InWiki      = $wikiIds -contains ([string]$wp.Id).ToLowerInvariant()
            }
        } elseif ($scriptName -and $scriptName -like '*.js') {
            $unknown += $scriptName
        } elseif ($componentId -and $liberComponentIds -contains $componentId) {
            $spfx += $componentId
        }
    }

    $warnings = @()
    if ($unknown) { $warnings += "onbekende script-CEWP's: $($unknown -join ', ')" }
    $expected = if ($Mapping.ExpectedPerLevel.ContainsKey($Level)) { $Mapping.ExpectedPerLevel[$Level] } else { @() }
    $found = @($replace | ForEach-Object { $_.Script })
    if ($replace) {
        $missing = @($expected | Where-Object { $found -notcontains $_ })
        $extra = @($found | Where-Object { $expected -notcontains $_ })
        if ($missing) { $warnings += "verwacht maar niet gevonden: $($missing -join ', ')" }
        if ($extra) { $warnings += "niet verwacht op niveau ${Level}: $($extra -join ', ')" }
        $dupes = @($found | Group-Object | Where-Object Count -gt 1 | ForEach-Object Name)
        if ($dupes) { $warnings += "dubbel: $($dupes -join ', ')" }
    }

    $status = if (@($replace | Where-Object { -not $_.InWiki }).Count -gt 0) { 'afwijkend' }
        elseif ($replace) { 'te-doen' }
        elseif ($spfx) { 'al-omgezet' }
        else { 'niets' }
    if ($status -eq 'afwijkend') {
        $warnings += "niet in de wikitekst: $((@($replace | Where-Object { -not $_.InWiki } | ForEach-Object Script)) -join ', ')"
    }

    [pscustomobject]@{
        Status   = $status
        Replace  = $replace
        Unknown  = $unknown
        Warnings = $warnings
    }
}

function Test-UnderPath {
    <# True if $Path is $Parent itself or lies below it (case-insensitive; /sites/liber2 is not below /sites/liber). #>
    param([string]$Parent, [string]$Path)
    $p = $Parent.TrimEnd('/')
    $x = $Path.TrimEnd('/')
    ($x -ieq $p) -or $x.StartsWith("$p/", [StringComparison]::OrdinalIgnoreCase)
}

function Get-LiberLevel {
    <# 0 = root, 1 = vak, 2 = domein, 3 = module (number of segments after the site collection). #>
    param([string]$SiteServerRelativeUrl, [string]$WebServerRelativeUrl)
    $site = $SiteServerRelativeUrl.TrimEnd('/')
    $web = $WebServerRelativeUrl.TrimEnd('/')
    if (-not (Test-UnderPath -Parent $site -Path $web)) { return -1 }
    @($web.Substring($site.Length).Split('/') | Where-Object { $_ }).Count
}

function Get-SafeFolderName {
    <# Folder name for the backup of a page: the web path with '/' replaced by '__'. #>
    param([string]$WebServerRelativeUrl)
    ($WebServerRelativeUrl.Trim('/') -replace '[\\/]', '__') -replace '[:*?"<>|]', '_'
}

Export-ModuleMember -Function Get-LiberMapping, Get-ContentLinkScript, Get-ClientSideComponentId, New-LiberWebPartXml,
    Get-WikiWebPartIds, Update-WikiWebPartIds, Get-LiberPagePlan, Test-UnderPath, Get-LiberLevel, Get-SafeFolderName
