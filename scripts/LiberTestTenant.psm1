# Helpers for New-LiberTestSite.ps1: test content and old-style Liber page parts, without SharePoint.
# Tested offline by test/Test-LiberPlacement.ps1.

Set-StrictMode -Version Latest

function New-TestCewpXml {
    <# XML of a Content Editor web part (v2), as SharePoint exports the old Liber CEWPs. #>
    param([Parameter(Mandatory)][string]$ContentLink, [string]$Title = 'Inhoudseditor')
    $link = [System.Security.SecurityElement]::Escape($ContentLink)
    $safeTitle = [System.Security.SecurityElement]::Escape($Title)
    @"
<?xml version="1.0" encoding="utf-8"?>
<WebPart xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns="http://schemas.microsoft.com/WebPart/v2">
  <Title>$safeTitle</Title>
  <FrameType>None</FrameType>
  <Assembly>Microsoft.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c</Assembly>
  <TypeName>Microsoft.SharePoint.WebPartPages.ContentEditorWebPart</TypeName>
  <ContentLink xmlns="http://schemas.microsoft.com/WebPart/v2/ContentEditor">$link</ContentLink>
  <Content xmlns="http://schemas.microsoft.com/WebPart/v2/ContentEditor" />
</WebPart>
"@
}

function New-TestWikiBox {
    <# The marker in the wiki text where a web part from the hidden zone appears (as SharePoint writes it). #>
    param([Parameter(Mandatory)][string]$Id)
    $i = $Id.ToLowerInvariant()
    "<div class=`"ms-rtestate-read ms-rte-wpbox`" contenteditable=`"false`"><div class=`"ms-rtestate-notify  ms-rtestate-read $i`" id=`"div_$i`" unselectable=`"on`"></div><div id=`"vid_$i`" unselectable=`"on`" style=`"display&#58;none;`"></div></div>"
}

function New-TestDocx {
    <# A minimal valid Word document (.docx) with one paragraph. #>
    param([Parameter(Mandatory)][string]$Text)
    $parts = [ordered]@{
        '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
        '_rels/.rels'         = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
        'word/document.xml'   = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>' +
            [System.Security.SecurityElement]::Escape($Text) + '</w:t></w:r></w:p></w:body></w:document>'
    }
    $stream = [System.IO.MemoryStream]::new()
    $zip = [System.IO.Compression.ZipArchive]::new($stream, [System.IO.Compression.ZipArchiveMode]::Create, $true)
    try {
        foreach ($name in $parts.Keys) {
            $writer = [System.IO.StreamWriter]::new($zip.CreateEntry($name).Open(), [System.Text.UTF8Encoding]::new($false))
            try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
        }
    } finally {
        $zip.Dispose()
    }
    , $stream.ToArray()
}

function New-TestPdf {
    <# A minimal valid one-page PDF with one line of text (ASCII), with a correct cross-reference table. #>
    param([Parameter(Mandatory)][string]$Text)
    $safe = ($Text -replace '[^\x20-\x7E]', '?') -replace '([\\()])', '\$1'
    $stream = "BT /F1 24 Tf 72 760 Td ($safe) Tj ET"
    $objects = @(
        '<< /Type /Catalog /Pages 2 0 R >>',
        '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
        "<< /Length $($stream.Length) >>`nstream`n$stream`nendstream",
        '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'
    )
    $sb = [System.Text.StringBuilder]::new("%PDF-1.4`n")
    $offsets = @()
    for ($i = 0; $i -lt $objects.Count; $i++) {
        $offsets += $sb.Length
        [void]$sb.Append("$($i + 1) 0 obj`n$($objects[$i])`nendobj`n")
    }
    $xref = $sb.Length
    [void]$sb.Append("xref`n0 $($objects.Count + 1)`n0000000000 65535 f `n")
    foreach ($o in $offsets) { [void]$sb.Append(('{0:D10} 00000 n ' -f $o) + "`n") }
    [void]$sb.Append("trailer`n<< /Size $($objects.Count + 1) /Root 1 0 R >>`nstartxref`n$xref`n%%EOF`n")
    , [System.Text.Encoding]::ASCII.GetBytes($sb.ToString())
}

function Get-LiberTestStructure {
    <#
    The small Liber that New-LiberTestSite.ps1 builds. Scripts are the old CEWP scripts per page
    (as in liber-webparts.json, expectedPerLevel), including the lower-case quirk of handigelinks.js.
    #>
    $moduleScripts = @('EditorTools.js', 'loadFilesCompendium.js', 'loadFilesOpdrachten.js', 'loadFilesToetsen.js', 'handigelinks.js')
    $module = {
        param([string]$Path, [string]$Name)
        [ordered]@{
            Path    = $Path
            Title   = $Name
            Scripts = $moduleScripts
            Files   = [ordered]@{
                'Documenten/Compendium/Hoofdstuk 1'  = @("$Name - Les 1.docx", "$Name - Les 2.docx", "$Name - Samenvatting.pdf")
                'Documenten/Compendium/Hoofdstuk 10' = @("$Name - Les 10.docx")
                'Documenten/Opdrachten'              = @("$Name - Opdracht 1.docx", "$Name - Antwoorden.pdf")
                'Documenten/Toetsen'                 = @("$Name - Oefentoets.pdf")
                'Documenten/Extra materiaal'         = @('Niet zichtbaar in Liber.docx')
                'Paginas/Compendium'                 = @('Lespagina 1.aspx')
            }
            Links   = @(
                @{ Url = 'https://phet.colorado.edu/nl/'; Description = 'PhET-simulaties' },
                @{ Url = 'https://www.binasonline.nl/'; Description = '' }
            )
        }
    }
    [ordered]@{
        Root    = @{ Title = 'Liber'; Scripts = @('FollowedModules.js', 'FollowedCourses.js', 'SiteStructureAlleVakken.js') }
        Webs    = @(
            [ordered]@{ Path = 'Natuurkunde'; Title = 'Natuurkunde'; Scripts = @('SiteStructure.js')
                Files = [ordered]@{ 'Vakinhoud' = @('Leerlijn natuurkunde.pdf'); 'Vakinhoud/Leerjaar 1' = @('Studiewijzer periode 1.docx', 'Studiewijzer periode 2.docx') }
            },
            [ordered]@{ Path = 'Natuurkunde/Onderbouw'; Title = 'Onderbouw'; Scripts = @('SiteStructure.js') },
            (& $module 'Natuurkunde/Onderbouw/Licht' 'Licht'),
            (& $module 'Natuurkunde/Onderbouw/Geluid' 'Geluid'),
            [ordered]@{ Path = 'Biologie'; Title = 'Biologie BB'; Scripts = @('SiteStructure.js') },
            [ordered]@{ Path = 'Zoeken'; Title = 'Zoeken'; Scripts = @() }
        )
    }
}

Export-ModuleMember -Function New-TestCewpXml, New-TestWikiBox, New-TestDocx, New-TestPdf, Get-LiberTestStructure
