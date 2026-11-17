#requires -Version 7.4
<#
.SYNOPSIS
Exports list/library metadata only. Makes GET requests; never reads items or files.
.DESCRIPTION
Requires PnP.PowerShell and either an authenticated PnP connection or an Entra
application client ID for interactive login. Collects all sources before writing
any exports, so a missing source cannot silently produce a partial snapshot.
#>
[CmdletBinding()]
param(
    [string] $ConfigPath = (Join-Path $PSScriptRoot 'sources.json'),
    [string] $OutputDirectory = (Join-Path $PSScriptRoot '../../docs/sharepoint/schema/mwc'),
    [string] $ClientId,
    [object] $Connection
)

$ErrorActionPreference = 'Stop'
$config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
$siteUri = [uri]$config.siteUrl
if ($siteUri.Scheme -ne 'https') { throw 'The configured site must use HTTPS.' }
$sources = @($config.sources)
if ($sources.Count -eq 0) { throw 'No sources configured.' }
$seenFiles = @{}
foreach ($source in $sources) {
    if ([string]::IsNullOrWhiteSpace($source.title) -or
        $source.file -notmatch '^[a-z0-9]+(-[a-z0-9]+)*\.json$' -or
        $source.file -eq 'manifest.json' -or $seenFiles.ContainsKey($source.file)) {
        throw 'Each source needs a title and a unique, safe JSON filename.'
    }
    $seenFiles[$source.file] = $true
}

if (-not (Get-Command Invoke-PnPSPRestMethod -ErrorAction SilentlyContinue)) {
    Import-Module PnP.PowerShell -ErrorAction Stop
}
if (-not $Connection) {
    if ([string]::IsNullOrWhiteSpace($ClientId)) {
        throw 'Supply -ClientId for interactive login, or -Connection with an authenticated PnP connection.'
    }
    $Connection = Connect-PnPOnline -Url $config.siteUrl -ClientId $ClientId -Interactive -ReturnConnection
}

function Read-Metadata([string] $Url) {
    # Reject pagination links outside the configured web before using credentials.
    if ([uri]::IsWellFormedUriString($Url, [UriKind]::Absolute)) {
        $target = [uri]$Url
        $apiPrefix = $siteUri.AbsolutePath.TrimEnd('/') + '/_api/'
        if ($target.Authority -ne $siteUri.Authority -or
            -not $target.AbsolutePath.StartsWith($apiPrefix, [StringComparison]::OrdinalIgnoreCase)) {
            throw 'The metadata response supplied a pagination link outside the configured site.'
        }
    }
    $result = Invoke-PnPSPRestMethod -Url $Url -Method Get -Connection $Connection
    if ($result.PSObject.Properties.Name -contains 'd') { return $result.d }
    return $result
}

function Read-Collection([string] $Url) {
    $visited = @{}
    while ($Url) {
        if ($visited.ContainsKey($Url)) { throw 'Repeated metadata pagination link.' }
        $visited[$Url] = $true
        $page = Read-Metadata $Url
        if ($page.PSObject.Properties.Name -contains 'value') { $page.value }
        elseif ($page.PSObject.Properties.Name -contains 'results') { $page.results }
        else { throw "Expected a metadata collection from $Url" }
        $next = $null
        foreach ($name in @('odata.nextLink', '@odata.nextLink', '__next')) {
            if ($page.PSObject.Properties.Name -contains $name) { $next = $page.$name; break }
        }
        $Url = $next
    }
}

function Remove-TransportMetadata($Value) {
    if ($null -eq $Value) { return $null }
    if ($Value -is [System.Collections.IDictionary]) {
        $clean = [ordered]@{}
        foreach ($key in ($Value.Keys | Sort-Object)) {
            if ($key -notmatch '^(@?odata[.@]|__metadata$|__deferred$)') {
                $clean[$key] = Remove-TransportMetadata $Value[$key]
            }
        }
        return $clean
    }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        return ,@($Value | ForEach-Object { Remove-TransportMetadata $_ })
    }
    return $Value
}

# Validate the connection points at the requested web before exporting.
$web = Read-Metadata '/_api/web?$select=Id,Title,Url'
if ($web.Url.TrimEnd('/') -ne $config.siteUrl.TrimEnd('/')) {
    throw "The connection targets '$($web.Url)', not the configured site."
}
$exports = [ordered]@{}
$inventory = @()
foreach ($source in $sources) {
    Write-Host "Reading schema: $($source.title)"
    $escapedTitle = [uri]::EscapeDataString($source.title.Replace("'", "''"))
    $byTitle = "/_api/web/lists/getbytitle('$escapedTitle')"
    try {
        $list = Read-Metadata ($byTitle + '?$select=Id,Title,Description,BaseTemplate,BaseType,Hidden,ContentTypesEnabled,EnableAttachments,EnableVersioning,EnableMinorVersions,ForceCheckout,HasUniqueRoleAssignments,RootFolder/ServerRelativeUrl&$expand=RootFolder')
        $endpoint = "/_api/web/lists(guid'$($list.Id)')"
        $fields = @(Read-Collection ($endpoint + '/fields') | Sort-Object InternalName)
        $views = @(Read-Collection ($endpoint + '/views') | Sort-Object Title, Id)
        $viewSchemas = @(
            foreach ($view in $views) {
                $viewFields = Read-Metadata ($endpoint + "/views(guid'$($view.Id)')/viewfields")
                [ordered]@{ properties = $view; fields = $viewFields }
            }
        )
        $contentTypes = @(Read-Collection ($endpoint + '/contenttypes') | Sort-Object StringId)
        $contentTypeSchemas = @(
            foreach ($contentType in $contentTypes) {
                $id = $contentType.StringId
                if (-not $id) { $id = $contentType.Id.StringValue }
                if ($id -notmatch '^0x[0-9a-fA-F]+$') { throw 'Invalid content type ID returned.' }
                $links = @(Read-Collection ($endpoint + "/contenttypes('$id')/fieldlinks") | Sort-Object Name)
                [ordered]@{ properties = $contentType; fieldLinks = $links }
            }
        )
        $snapshot = [ordered]@{
            schemaVersion = 1
            siteUrl = $config.siteUrl.TrimEnd('/')
            list = $list
            fields = $fields
            contentTypes = $contentTypeSchemas
            views = $viewSchemas
        }
        # Round-trip to plain maps so all transport annotations can be removed.
        $plain = $snapshot | ConvertTo-Json -Depth 100 | ConvertFrom-Json -AsHashtable
        $exports[$source.file] = (Remove-TransportMetadata $plain | ConvertTo-Json -Depth 100) + "`n"
        $inventory += [ordered]@{ title = $list.Title; id = $list.Id; file = $source.file; fieldCount = $fields.Count }
    }
    catch {
        throw "Schema export failed for '$($source.title)'. No new exports were written. $($_.Exception.Message)"
    }
}

$manifest = [ordered]@{
    schemaVersion = 1
    exportedAtUtc = [DateTime]::UtcNow.ToString('o')
    site = $web
    sources = $inventory
}
$null = New-Item -ItemType Directory -Path $OutputDirectory -Force
foreach ($file in $exports.Keys) {
    Set-Content -LiteralPath (Join-Path $OutputDirectory $file) -Value $exports[$file] -Encoding utf8NoBOM -NoNewline
}
$manifest | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath (Join-Path $OutputDirectory 'manifest.json') -Encoding utf8NoBOM
Write-Host "Exported $($exports.Count) schemas to $([IO.Path]::GetFullPath($OutputDirectory))."
