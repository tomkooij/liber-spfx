<#
    Offline test of the placement logic (LiberPlacement.psm1), without SharePoint or PnP.
    Run it with:  pwsh -File scripts/test/Test-LiberPlacement.ps1
    It also checks that all scripts in scripts/ parse without syntax errors.
#>
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$scripts = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $scripts 'LiberPlacement.psm1') -Force

$script:failures = 0
$script:passes = 0
function Assert-Equal($Actual, $Expected, [string]$Name) {
    $a = ($Actual | ConvertTo-Json -Compress -Depth 5)
    $e = ($Expected | ConvertTo-Json -Compress -Depth 5)
    if ($a -ceq $e) { $script:passes++; Write-Host "  ok   $Name" -ForegroundColor Green }
    else { $script:failures++; Write-Host "  FOUT $Name`n       verwacht: $e`n       kreeg:    $a" -ForegroundColor Red }
}
function Assert-True([bool]$Condition, [string]$Name) { Assert-Equal $Condition $true $Name }

# --- test data: as SharePoint exports it ---
function New-CewpXml([string]$ContentLink, [string]$Title = 'CEWP') {
    @"
<?xml version="1.0" encoding="utf-8"?>
<WebPart xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns="http://schemas.microsoft.com/WebPart/v2">
  <Title>$Title</Title>
  <FrameType>None</FrameType>
  <Assembly>Microsoft.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c</Assembly>
  <TypeName>Microsoft.SharePoint.WebPartPages.ContentEditorWebPart</TypeName>
  <ContentLink xmlns="http://schemas.microsoft.com/WebPart/v2/ContentEditor">$ContentLink</ContentLink>
  <Content xmlns="http://schemas.microsoft.com/WebPart/v2/ContentEditor" />
</WebPart>
"@
}
function New-WikiBox([string]$Id) {
    "<div class=`"ms-rtestate-read ms-rte-wpbox`" contenteditable=`"false`"><div class=`"ms-rtestate-notify  ms-rtestate-read $Id`" id=`"div_$Id`" unselectable=`"on`"></div><div id=`"vid_$Id`" unselectable=`"on`" style=`"display&#58;none;`"></div></div>"
}

$ids = @{
    editor = '7dc9032f-e3d5-4fc1-822c-4293491f6d70'
    comp   = 'cde03884-d63d-45dc-9db7-d559e33fe12a'
    opdr   = 'e7a6eda6-00a6-45ef-86fe-d683eaa98e2c'
    toets  = '7a3d06f9-5a07-42a2-9a63-bf5a8db4fd24'
    links  = '1296a5c5-640b-467c-b3d3-1d3c460d18cc'
}
$moduleWebParts = @(
    [pscustomobject]@{ Id = $ids.editor; Title = 'Editor Tools'; Xml = New-CewpXml '/sites/liber/Style Library/JS/EditorTools.js' }
    [pscustomobject]@{ Id = $ids.comp; Title = 'Compendium'; Xml = New-CewpXml '/sites/liber/Style%20Library/JS/loadFilesCompendium.js' }
    [pscustomobject]@{ Id = $ids.opdr; Title = 'Opdrachten'; Xml = New-CewpXml 'https://coornhert.sharepoint.com/sites/liber/Style Library/JS/loadFilesOpdrachten.js?v=2' }
    [pscustomobject]@{ Id = $ids.toets; Title = 'Toetsen'; Xml = New-CewpXml '/sites/liber/Style Library/JS/loadFilesToetsen.js' }
    [pscustomobject]@{ Id = $ids.links; Title = 'Links'; Xml = New-CewpXml '/sites/liber/style library/js/handigelinks.js' }
)
$moduleWiki = '<div class="ExternalClass"><table id="layoutsTable"><tbody><tr><td><div class="ms-rte-layoutszone-outer"><div class="ms-rte-layoutszone-inner">' +
    ((($ids.editor, $ids.comp, $ids.opdr, $ids.toets) | ForEach-Object { New-WikiBox $_ }) -join '') +
    '</div></div></td><td><div class="ms-rte-layoutszone-inner">' + (New-WikiBox $ids.links) + '<p>Eigen tekst van de docent</p></div></td></tr></tbody></table></div>'

$mapping = Get-LiberMapping

Write-Host 'Get-ContentLinkScript' -ForegroundColor Cyan
Assert-Equal (Get-ContentLinkScript $moduleWebParts[0].Xml) 'editortools.js' 'gewone link'
Assert-Equal (Get-ContentLinkScript $moduleWebParts[1].Xml) 'loadfilescompendium.js' 'met %20'
Assert-Equal (Get-ContentLinkScript $moduleWebParts[2].Xml) 'loadfilesopdrachten.js' 'absoluut met querystring'
Assert-Equal (Get-ContentLinkScript $moduleWebParts[4].Xml) 'handigelinks.js' 'kleine letters'
Assert-Equal (Get-ContentLinkScript '<WebPart><Title>Zoeken</Title></WebPart>') $null 'geen ContentLink'
Assert-Equal (Get-ContentLinkScript '<webPart><property name="ContentLink" type="string">/x/SiteStructure.js</property></webPart>') 'sitestructure.js' 'v3-formaat'

Write-Host 'Get-LiberLevel' -ForegroundColor Cyan
Assert-Equal (Get-LiberLevel '/sites/liber' '/sites/liber') 0 'root'
Assert-Equal (Get-LiberLevel '/sites/liber' '/sites/liber/Natuurkunde') 1 'vak'
Assert-Equal (Get-LiberLevel '/sites/liber' '/sites/liber/Natuurkunde/Onderbouw/Licht/') 3 'module'
Assert-Equal (Get-LiberLevel '/sites/liber' '/sites/andere/X') (-1) 'buiten Liber'
Assert-Equal (Get-LiberLevel '/sites/liber' '/sites/liber2/X') (-1) 'andere site met hetzelfde begin'
Assert-Equal (Get-LiberLevel '/sites/liber' '/SITES/LIBER/Natuurkunde') 1 'hoofdletters'

Write-Host 'Test-UnderPath' -ForegroundColor Cyan
Assert-True (Test-UnderPath '/sites/liber' '/sites/liber') 'zelfde pad'
Assert-True (Test-UnderPath '/sites/liber/' '/sites/liber/ZZTestLiber') 'eronder'
Assert-True (-not (Test-UnderPath '/sites/liber' '/sites/liber2/ZZTestLiber')) 'niet /sites/liber2'

Write-Host 'Get-LiberPagePlan: modulepagina' -ForegroundColor Cyan
$plan = Get-LiberPagePlan -Mapping $mapping -Level 3 -WebParts $moduleWebParts -WikiHtml $moduleWiki
Assert-Equal $plan.Status 'te-doen' 'status'
Assert-Equal @($plan.Replace | ForEach-Object Script) @('editortools.js', 'loadfilescompendium.js', 'loadfilesopdrachten.js', 'loadfilestoetsen.js', 'handigelinks.js') 'vijf CEWPs'
Assert-Equal @($plan.Warnings) @() 'geen waarschuwingen'
Assert-Equal ($plan.Replace | Where-Object Script -eq 'loadfilestoetsen.js').Replacement.properties.category 'Toetsen' 'categorie Toetsen'

Write-Host 'Get-LiberPagePlan: afwijkingen' -ForegroundColor Cyan
$plan = Get-LiberPagePlan -Mapping $mapping -Level 3 -WebParts $moduleWebParts -WikiHtml ($moduleWiki -replace "div_$($ids.links)", 'div_weg')
Assert-Equal $plan.Status 'afwijkend' 'CEWP niet in wikitekst: pagina niet aanraken'
$plan = Get-LiberPagePlan -Mapping $mapping -Level 3 -WebParts @($moduleWebParts[1], $moduleWebParts[2]) -WikiHtml $moduleWiki
Assert-Equal $plan.Status 'te-doen' 'deel van de CEWPs: wel doen'
Assert-True ($plan.Warnings -join ' ' -match 'verwacht maar niet gevonden: editortools.js, loadfilestoetsen.js, handigelinks.js') 'meldt ontbrekende'
$other = [pscustomobject]@{ Id = '11111111-1111-1111-1111-111111111111'; Title = 'Eigen'; Xml = New-CewpXml '/sites/liber/Style Library/JS/Eigen.js' }
$plan = Get-LiberPagePlan -Mapping $mapping -Level 3 -WebParts ($moduleWebParts + $other) -WikiHtml $moduleWiki
Assert-Equal @($plan.Unknown) @('eigen.js') 'onbekende script-CEWP gemeld, niet vervangen'
$plan = Get-LiberPagePlan -Mapping $mapping -Level 1 -WebParts @($moduleWebParts[1]) -WikiHtml $moduleWiki
Assert-True ($plan.Warnings -join ' ' -match 'niet verwacht op niveau 1') 'verkeerd niveau gemeld'

Write-Host 'Get-LiberPagePlan: al omgezet / niets' -ForegroundColor Cyan
$spfx = [pscustomobject]@{ Id = '22222222-2222-2222-2222-222222222222'; Title = 'Liber'; Xml = New-LiberWebPartXml -Replacement $mapping.ByScript['sitestructure.js'] }
Assert-Equal (Get-LiberPagePlan -Mapping $mapping -Level 1 -WebParts @($spfx) -WikiHtml '').Status 'al-omgezet' 'al omgezet'
Assert-Equal (Get-LiberPagePlan -Mapping $mapping -Level 1 -WebParts @() -WikiHtml '').Status 'niets' 'lege pagina'

Write-Host 'Update-WikiWebPartIds' -ForegroundColor Cyan
$map = @{}
$i = 0
foreach ($k in $ids.Keys) { $map[$ids[$k]] = ('aaaaaaaa-0000-0000-0000-00000000000' + $i++) }
$newWiki = Update-WikiWebPartIds -WikiHtml $moduleWiki -Map $map
Assert-Equal @(Get-WikiWebPartIds $newWiki | Sort-Object) @($map.Values | Sort-Object) 'alle markeringen wijzen naar de nieuwe ids'
$quoteId = '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0'
Assert-Equal @(Get-WikiWebPartIds "<div id='div_$quoteId'></div>") @($quoteId) 'enkele aanhalingstekens'
Assert-True ($newWiki -notmatch $ids.comp) 'geen oude id meer in de tekst'
Assert-True ($newWiki -match '<p>Eigen tekst van de docent</p>') 'eigen tekst blijft staan'
Assert-Equal ($newWiki.Length - $moduleWiki.Length) 0 'verder niets veranderd (zelfde lengte)'
Assert-True ($newWiki.IndexOf($map[$ids.editor]) -lt $newWiki.IndexOf($map[$ids.comp])) 'volgorde op de pagina blijft gelijk'

Write-Host 'New-LiberWebPartXml' -ForegroundColor Cyan
foreach ($r in $mapping.ByScript.Values) {
    $xmlText = New-LiberWebPartXml -Replacement $r -InstanceId '33333333-3333-3333-3333-333333333333'
    try { $doc = [xml]$xmlText } catch { $doc = $null }
    Assert-True ($null -ne $doc) "$($r.script): geldige XML"
    if (-not $doc) { continue }
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('w', 'http://schemas.microsoft.com/WebPart/v3')
    $prop = { param($n) $doc.SelectSingleNode("//w:property[@name='$n']", $ns).InnerText }
    Assert-Equal (& $prop 'ClientSideWebPartId') $r.componentId "$($r.script): component-id"
    Assert-Equal (& $prop 'ChromeType') 'None' "$($r.script): geen SharePoint-titelbalk"
    $html = & $prop 'ClientSideWebPartData'
    $attr = [regex]::Match($html, 'data-sp-webpartdata="([^"]*)"').Groups[1].Value
    $data = [System.Net.WebUtility]::HtmlDecode($attr) | ConvertFrom-Json
    Assert-Equal $data.id $r.componentId "$($r.script): id in webpartdata"
    Assert-Equal ($data.properties | ConvertTo-Json -Compress) ($r.properties | ConvertTo-Json -Compress) "$($r.script): eigenschappen"
    Assert-Equal (Get-ClientSideComponentId $xmlText) $r.componentId "$($r.script): herkend als Liber-webonderdeel"
}
$tricky = [pscustomobject]@{ script = 'x.js'; title = 'A & B <"test">'; componentId = '028e9b77-c55a-469a-89ee-e8d6846c6d57'; properties = [pscustomobject]@{ title = 'Tom''s "vakken" & <meer>' } }
$doc = [xml](New-LiberWebPartXml -Replacement $tricky)
Assert-True ($null -ne $doc) 'lastige tekens blijven geldige XML'

Write-Host 'Get-SafeFolderName' -ForegroundColor Cyan
Assert-Equal (Get-SafeFolderName '/sites/liber/Natuurkunde/Onderbouw/Licht') 'sites__liber__Natuurkunde__Onderbouw__Licht' 'mapnaam'

Write-Host 'Testtenant (LiberTestTenant.psm1)' -ForegroundColor Cyan
Import-Module (Join-Path $scripts 'LiberTestTenant.psm1') -Force
$structure = Get-LiberTestStructure
$pages = @([pscustomobject]@{ Path = ''; Scripts = $structure.Root.Scripts }) +
    @($structure.Webs | Where-Object { @($_.Scripts).Count -gt 0 } | ForEach-Object { [pscustomobject]@{ Path = $_.Path; Scripts = $_.Scripts } })
foreach ($p in $pages) {
    $level = Get-LiberLevel '/sites/liber' "/sites/liber/$($p.Path)".TrimEnd('/')
    $parts = @($p.Scripts | ForEach-Object {
            [pscustomobject]@{ Id = [guid]::NewGuid().ToString(); Title = $_; Xml = New-TestCewpXml -ContentLink "/sites/liber/Style Library/JS/$_" }
        })
    $wiki = ($parts | ForEach-Object { New-TestWikiBox $_.Id }) -join '<p></p>'
    $plan = Get-LiberPagePlan -Mapping $mapping -Level $level -WebParts $parts -WikiHtml $wiki
    $name = if ($p.Path) { $p.Path } else { 'root' }
    Assert-Equal $plan.Status 'te-doen' "$($name): het plaatsingsscript herkent de nagebouwde pagina"
    Assert-Equal @($plan.Replace).Count @($p.Scripts).Count "$($name): alle CEWP's worden vervangen"
    Assert-Equal @($plan.Warnings) @() "$($name): geen waarschuwingen"
}
Add-Type -AssemblyName System.IO.Compression
$docx = [System.IO.Compression.ZipArchive]::new([System.IO.MemoryStream]::new((New-TestDocx 'Les 1 & <test>')))
Assert-Equal @($docx.Entries | ForEach-Object FullName) @('[Content_Types].xml', '_rels/.rels', 'word/document.xml') 'docx: de drie vereiste onderdelen'
$reader = [System.IO.StreamReader]::new($docx.GetEntry('word/document.xml').Open())
Assert-Equal ([xml]$reader.ReadToEnd()).document.body.p.r.t 'Les 1 & <test>' 'docx: tekst als geldige XML'
$reader.Dispose(); $docx.Dispose()
$pdf = [System.Text.Encoding]::ASCII.GetString((New-TestPdf 'Samenvatting (h1)'))
$startxref = [int](($pdf -split "startxref`n")[1] -split "`n")[0]
Assert-Equal $pdf.Substring($startxref, 4) 'xref' 'pdf: startxref wijst naar de xref-tabel'
$offsets = @([regex]::Matches($pdf, '(\d{10}) 00000 n') | ForEach-Object { $pdf.Substring([int]$_.Groups[1].Value, 7) })
Assert-Equal $offsets @('1 0 obj', '2 0 obj', '3 0 obj', '4 0 obj', '5 0 obj') 'pdf: xref-posities kloppen'

Write-Host 'Syntaxcontrole van alle scripts' -ForegroundColor Cyan
foreach ($file in Get-ChildItem -LiteralPath $scripts -Filter '*.ps*1' -File) {
    $errors = $null
    [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$errors) | Out-Null
    Assert-Equal @($errors | ForEach-Object { "$($_.Extent.StartLineNumber): $($_.Message)" }) @() $file.Name
}

Write-Host ''
Write-Host "$script:passes geslaagd, $script:failures mislukt" -ForegroundColor $(if ($script:failures) { 'Red' } else { 'Green' })
if ($script:failures) { exit 1 }
