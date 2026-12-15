# SharePoint functions (CSOM via PnP.PowerShell) shared by the placement scripts.

Set-StrictMode -Version Latest

$script:RootContext = $null
$script:ClientId = $null

function Connect-LiberSite {
    <# Signs in once (interactively); other subsites reuse this login. #>
    param([Parameter(Mandatory)][string]$SiteUrl, [Parameter(Mandatory)][string]$ClientId)
    Connect-PnPOnline -Url $SiteUrl -ClientId $ClientId -Interactive
    $script:RootContext = Get-PnPContext
    $script:ClientId = $ClientId
}

function Invoke-Query {
    <# ExecuteQuery with retries on throttling (429/503). #>
    param([Parameter(Mandatory)]$Context)
    $wait = 5
    for ($attempt = 1; ; $attempt++) {
        try {
            $Context.ExecuteQuery()
            return
        } catch {
            $msg = $_.Exception.ToString()
            if ($attempt -lt 8 -and $msg -match '\(429\)|\(503\)|throttl|Too many requests') {
                Write-Warning "SharePoint is slowing down (attempt $attempt), waiting $wait seconds..."
                Start-Sleep -Seconds $wait
                $wait = [Math]::Min($wait * 2, 120)
            } else {
                throw
            }
        }
    }
}

function Get-WebContext {
    <# CSOM context for a subsite, cloned from the login (no new login per site). #>
    param([Parameter(Mandatory)][string]$WebUrl)
    if (-not $script:RootContext) { throw 'Call Connect-LiberSite first.' }
    try {
        return [PnP.Framework.ClientContextExtensions]::Clone($script:RootContext, [string]$WebUrl)
    } catch {
        $connection = Connect-PnPOnline -Url $WebUrl -ClientId $script:ClientId -Interactive -ReturnConnection
        return $connection.Context
    }
}

function Get-LiberSubWebs {
    <#
    All subsites below a web (recursively), with the login of Connect-LiberSite and the retries of Invoke-Query.
    Returns objects with ServerRelativeUrl and Title, parents before children.
    #>
    param([Parameter(Mandatory)][string]$WebServerRelativeUrl)
    if (-not $script:RootContext) { throw 'Call Connect-LiberSite first.' }
    $context = $script:RootContext
    $result = [System.Collections.Generic.List[object]]::new()
    $queue = [System.Collections.Generic.Queue[string]]::new()
    $queue.Enqueue($WebServerRelativeUrl)
    while ($queue.Count -gt 0) {
        $webs = $context.Site.OpenWeb($queue.Dequeue()).Webs
        $context.Load($webs)
        Invoke-Query $context
        foreach ($w in $webs) {
            $result.Add([pscustomobject]@{ ServerRelativeUrl = $w.ServerRelativeUrl; Title = $w.Title })
            $queue.Enqueue($w.ServerRelativeUrl)
        }
        Write-Progress -Activity 'Collecting subsites' -Status "$($result.Count) found"
    }
    Write-Progress -Activity 'Collecting subsites' -Completed
    $result
}

function Read-LiberPage {
    <#
    Reads a wiki page: wiki text, list item, web part manager and all web parts with their XML.
    Returns $null if the page does not exist.
    #>
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)][string]$PageUrl)
    $file = $Context.Web.GetFileByServerRelativeUrl($PageUrl)
    $item = $file.ListItemAllFields
    $manager = $file.GetLimitedWebPartManager([Microsoft.SharePoint.Client.WebParts.PersonalizationScope]::Shared)
    $definitions = $manager.WebParts
    $Context.Load($file)
    $Context.Load($item)
    $Context.Load($definitions)
    try {
        Invoke-Query $Context
    } catch {
        if ($_.Exception.ToString() -match 'File Not Found|-2147024894|-2130575338|\(404\)') { return $null }
        throw
    }
    foreach ($d in $definitions) { $Context.Load($d.WebPart) }
    Invoke-Query $Context

    # Export all web parts in one go; if that fails (a web part that cannot be exported), one by one.
    $exports = @{}
    try {
        foreach ($d in $definitions) { $exports[$d.Id.ToString()] = $manager.ExportWebPart($d.Id) }
        Invoke-Query $Context
    } catch {
        $exports = @{}
        foreach ($d in $definitions) {
            try {
                $result = $manager.ExportWebPart($d.Id)
                Invoke-Query $Context
                $exports[$d.Id.ToString()] = $result
            } catch {
                $exports[$d.Id.ToString()] = $null
            }
        }
    }
    $webParts = @(foreach ($d in $definitions) {
            $export = $exports[$d.Id.ToString()]
            [pscustomobject]@{
                Id    = $d.Id.ToString().ToLowerInvariant()
                Title = $d.WebPart.Title
                Xml   = if ($export) { $export.Value } else { $null }
            }
        })

    [pscustomobject]@{
        File       = $file
        Item       = $item
        Manager    = $manager
        WikiHtml   = [string]$item['WikiField']
        WebParts   = $webParts
        CheckedOut = ($file.CheckOutType -ne [Microsoft.SharePoint.Client.CheckOutType]::None)
    }
}

function Add-WebPartsToWikiZone {
    <# Imports web part XML into the hidden zone (wpz) of a wiki page. Returns the new ids (lowercase), in the same order. #>
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)]$Manager, [Parameter(Mandatory)][string[]]$Xml)
    $definitions = @(foreach ($x in $Xml) {
            $imported = $Manager.ImportWebPart($x)
            $definition = $Manager.AddWebPart($imported.WebPart, 'wpz', 0)
            $Context.Load($definition)
            $definition
        })
    Invoke-Query $Context
    @($definitions | ForEach-Object { $_.Id.ToString().ToLowerInvariant() })
}

function Remove-PageWebParts {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)]$Manager, [string[]]$Ids)
    if (-not $Ids) { return }
    foreach ($id in $Ids) { $Manager.WebParts.GetById([guid]$id).DeleteWebPart() }
    Invoke-Query $Context
}

function Set-WikiHtml {
    <# Writes the wiki text without creating an extra version. #>
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)]$Item, [Parameter(Mandatory)][string]$Html)
    $Item['WikiField'] = $Html
    $Item.UpdateOverwriteVersion()
    Invoke-Query $Context
}

Export-ModuleMember -Function Connect-LiberSite, Invoke-Query, Get-WebContext, Get-LiberSubWebs, Read-LiberPage,
    Add-WebPartsToWikiZone, Remove-PageWebParts, Set-WikiHtml
