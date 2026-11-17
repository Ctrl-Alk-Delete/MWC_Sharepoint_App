#requires -Version 7.4
# Offline behavior checks; no PnP installation or SharePoint connection required.
$ErrorActionPreference = 'Stop'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('mwc-schema-test-' + [guid]::NewGuid())
$null = New-Item -ItemType Directory -Path $testRoot
$failFields = $false
$wrongSite = $false
$requests = [Collections.Generic.List[string]]::new()
function Assert($Condition, [string] $Message) {
    if (-not $Condition) { throw $Message }
}
function Invoke-PnPSPRestMethod {
    param($Url, $Method, $Connection)
    Assert ($Method -eq 'Get') 'Exporter attempted a write request.'
    $requests.Add($Url)
    switch -Regex ($Url) {
        '^/_api/web\?' {
            $urlValue = if ($wrongSite) { 'https://example.com' } else { 'https://midwestwc.sharepoint.com/sites/MWC' }
            return [pscustomobject]@{ Id = 'web-id'; Title = 'MWC'; Url = $urlValue }
        }
        'getbytitle' {
            return [pscustomobject]@{ Id = '11111111-1111-1111-1111-111111111111'; Title = 'Test'; BaseTemplate = 100 }
        }
        '/fields\?page=2$' {
            return [pscustomobject]@{ value = @([pscustomobject]@{ InternalName = 'Alpha'; SchemaXml = '<Field />' }) }
        }
        '/fields$' {
            if ($failFields) { throw 'Simulated access denied' }
            return [pscustomobject]@{
                value = @([pscustomobject]@{ InternalName = 'Zulu'; '__metadata' = @{ uri = 'transport' } })
                'odata.nextLink' = '/_api/web/lists/fields?page=2'
            }
        }
        '/viewfields$' { return [pscustomobject]@{ Items = @('Zulu', 'Alpha') } }
        '/views$' {
            return [pscustomobject]@{ value = @([pscustomobject]@{ Id = '22222222-2222-2222-2222-222222222222'; Title = 'All Items' }) }
        }
        '/fieldlinks$' {
            return [pscustomobject]@{ value = @([pscustomobject]@{ Name = 'Alpha'; Required = $true }) }
        }
        '/contenttypes$' { return [pscustomobject]@{ value = @([pscustomobject]@{ StringId = '0x01' }) } }
        default { throw "Unexpected URL: $Url" }
    }
}

$configPath = Join-Path $testRoot 'sources.json'
@{ siteUrl = 'https://midwestwc.sharepoint.com/sites/MWC'; sources = @(@{title = "Test's List"; file = 'test.json'}) } |
    ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $configPath
$outputPath = Join-Path $testRoot 'output'
$exporter = Join-Path $PSScriptRoot 'Export-SiteSchema.ps1'
& $exporter -ConfigPath $configPath -OutputDirectory $outputPath -Connection ([pscustomobject]@{test = $true})
$snapshotPath = Join-Path $outputPath 'test.json'
$first = Get-Content -LiteralPath $snapshotPath -Raw
$snapshot = $first | ConvertFrom-Json
Assert ($snapshot.fields.Count -eq 2) 'Pagination lost fields.'
Assert ($snapshot.fields[0].InternalName -eq 'Alpha') 'Fields were not sorted.'
Assert ($first -notmatch '__metadata') 'Transport metadata was retained.'
Assert ($snapshot.views[0].fields.Items[0] -eq 'Zulu') 'View field order changed.'
Assert ($snapshot.contentTypes[0].fieldLinks[0].Required) 'Content type requirements were lost.'
Assert (($requests | Where-Object { $_ -match 'Test%27%27s%20List' }).Count -eq 1) 'List title was not escaped.'
Assert (Test-Path -LiteralPath (Join-Path $outputPath 'manifest.json')) 'Manifest missing.'
& $exporter -ConfigPath $configPath -OutputDirectory $outputPath -Connection ([pscustomobject]@{test = $true})
Assert ((Get-Content -LiteralPath $snapshotPath -Raw) -ceq $first) 'Unchanged metadata produced an unstable snapshot.'
$failFields = $true
$caught = $false
try { & $exporter -ConfigPath $configPath -OutputDirectory $outputPath -Connection ([pscustomobject]@{test = $true}) }
catch { $caught = $_.Exception.Message -match 'Simulated access denied' }
Assert $caught 'An API failure was not reported.'
Assert ((Get-Content -LiteralPath $snapshotPath -Raw) -ceq $first) 'API failure modified an existing snapshot.'
$wrongSite = $true
$caught = $false
try { & $exporter -ConfigPath $configPath -OutputDirectory $outputPath -Connection ([pscustomobject]@{test = $true}) }
catch { $caught = $_.Exception.Message -match 'not the configured site' }
Assert $caught 'A connection to the wrong site was accepted.'
Write-Host 'PASS: pagination, escaping, schema fidelity, stable snapshots, failure preservation, and site validation.'
Write-Host "Test fixtures: $testRoot"
