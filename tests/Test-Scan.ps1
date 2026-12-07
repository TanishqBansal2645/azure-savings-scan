<#
    Offline test for Invoke-AzureSavingsScan.ps1.

    It replaces Search-AzGraph and Get-AzContext with mock functions that return
    made-up resources, so no Azure sign-in is used and no real tenant is read.
    Price lookups are real calls to the public Azure Retail Prices API.

    Run it in both Windows PowerShell 5.1 and PowerShell 7 (the version in Azure Cloud Shell):
      powershell -NoProfile -File tests\Test-Scan.ps1
      pwsh -NoProfile -File tests\Test-Scan.ps1
#>
$ErrorActionPreference = 'Stop'
$scan = Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-AzureSavingsScan.ps1'
$out  = Join-Path ([System.IO.Path]::GetTempPath()) ('scan-test-' + [guid]::NewGuid().ToString('N'))
$failures = New-Object System.Collections.Generic.List[string]
function Assert-That { param([bool] $Condition, [string] $Message) if (-not $Condition) { $failures.Add($Message); Write-Host ('  FAIL ' + $Message) -ForegroundColor Red } else { Write-Host ('  ok   ' + $Message) } }

# 1. The script must parse with no syntax errors.
$tokens = $null; $errors = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($scan, [ref]$tokens, [ref]$errors)
Assert-That ($errors.Count -eq 0) ('script parses with no syntax errors (' + $errors.Count + ' found)')

# 2. The script must contain no command that can change Azure.
$text = Get-Content -LiteralPath $scan -Raw
$writeVerbs = [regex]::Matches($text, '(?im)^\s*(New|Set|Remove|Update|Stop|Start|Restart|Invoke-AzRest|Invoke-AzResourceAction|Move|Add|Clear|Disable|Enable|Publish|Register|Unregister|Grant|Revoke|Restore|Save)-Az\w*')
Assert-That ($writeVerbs.Count -eq 0) 'script calls no Az cmdlet that changes resources'
Assert-That ($text -notmatch '(?im)^\s*az\s') 'script calls no az CLI command'
$hosts = [regex]::Matches($text, 'https?://[A-Za-z0-9\.\-]+') | ForEach-Object { $_.Value } | Sort-Object -Unique
$callHosts = @($hosts | Where-Object { $_ -notmatch 'github\.com|azureoptimize\.pro' })
Assert-That (($callHosts -join ',') -eq 'https://prices.azure.com') ('only network host called is prices.azure.com (found: ' + ($callHosts -join ', ') + ')')
Assert-That (-not ($text -match '[^\x00-\x7F]')) 'script is plain ASCII'

# 3. Mock Azure.
$global:ScanTestGraphCalls = 0
function Get-AzContext { [pscustomobject]@{ Account = [pscustomobject]@{ Id = 'tester@example.com' }; Tenant = [pscustomobject]@{ Id = '00000000-0000-0000-0000-000000000000' } } }
function New-Row { param([hashtable] $H) $H.subscriptionId = 'sub-1'; if (-not $H.resourceGroup) { $H.resourceGroup = 'rg-test' }; $H.id = '/subscriptions/sub-1/resourceGroups/' + $H.resourceGroup + '/providers/x/' + $H.name; [pscustomobject]$H }
function Search-AzGraph {
    param([string] $Query, [int] $First, [switch] $UseTenantScope, [string[]] $Subscription, [string] $SkipToken)
    $global:ScanTestGraphCalls++
    $rows = @()
    if ($Query -match 'microsoft\.resources/subscriptions') {
        $rows = @([pscustomobject]@{ id = '/subscriptions/sub-1'; subscriptionId = 'sub-1'; name = 'Test Subscription' })
    } elseif ($Query -match 'microsoft\.compute/disks') {
        # Two pages, to prove paging works.
        if (-not $SkipToken) {
            return [pscustomobject]@{ SkipToken = 'page2'; Data = @(
                (New-Row @{ name = 'disk-premium-128';  location = 'eastus';     sku = 'Premium_LRS';     sizeGb = 128;  created = '2026-01-01' }),
                (New-Row @{ name = 'disk-stdssd-1024';  location = 'westeurope'; sku = 'StandardSSD_LRS'; sizeGb = 1024; created = '2026-01-01' })
            ) }
        }
        $rows = @(
            (New-Row @{ name = 'disk-hdd-20';       location = 'eastus'; sku = 'Standard_LRS';  sizeGb = 20;  created = '2026-01-01' }),
            (New-Row @{ name = 'disk-premv2-100';   location = 'eastus'; sku = 'PremiumV2_LRS'; sizeGb = 100; created = '2026-01-01' }),
            (New-Row @{ name = 'disk-premzrs-128';  location = 'eastus'; sku = 'Premium_ZRS';   sizeGb = 128; created = '2026-01-01' })
        )
    } elseif ($Query -match "PowerState/stopped'") {
        $rows = @(
            (New-Row @{ name = 'vm-win-stopped';   location = 'eastus';     vmSize = 'Standard_D4s_v5'; osType = 'Windows' }),
            (New-Row @{ name = 'vm-linux-stopped'; location = 'westeurope'; vmSize = 'Standard_B2s';    osType = 'Linux' })
        )
    } elseif ($Query -match 'publicipaddresses') {
        $rows = @((New-Row @{ name = 'pip-unused'; location = 'eastus'; sku = 'Standard'; ipAddress = '203.0.113.10' }),
            (New-Row @{ name = 'pip-formula'; resourceGroup = '=HYPERLINK("http://example.invalid","x")'; location = 'eastus'; sku = 'Standard'; ipAddress = '203.0.113.11' }))
    } elseif ($Query -match 'serverfarms') {
        $rows = @(
            (New-Row @{ name = 'plan-p1v3-win';   location = 'eastus'; sku = 'P1v3'; tier = 'PremiumV3'; workers = 2; planKind = 'app'; reserved = $false }),
            (New-Row @{ name = 'plan-p0v3-linux'; location = 'eastus'; sku = 'P0v3'; tier = 'Premium0V3'; workers = 1; planKind = 'linux'; reserved = $true }),
            (New-Row @{ name = 'plan-s1-win';     location = 'eastus'; sku = 'S1';   tier = 'Standard';  workers = 1; planKind = 'app'; reserved = $false })
        )
    } elseif ($Query -match 'virtualnetworkgateways') {
        $rows = @(
            (New-Row @{ name = 'vpngw-idle';  location = 'eastus'; sku = 'VpnGw1' }),
            (New-Row @{ name = 'vpngw-basic'; location = 'eastus'; sku = 'Basic' })
        )
    } elseif ($Query -match 'licenseType') {
        $rows = @((New-Row @{ name = 'vm-win-no-ahb'; location = 'eastus'; vmSize = 'Standard_D4s_v5' }))
    } elseif ($Query -match 'microsoft\.compute/snapshots') {
        $rows = @((New-Row @{ name = 'snap-old <b>x</b>'; location = 'eastus'; ageDays = 200; sizeGb = 128; sku = 'Standard_LRS' }))
    }
    return [pscustomobject]@{ SkipToken = $null; Data = $rows }
}

# 4. Run the scan against the mocks.
& $scan -OutputPath $out -NoOpen

$csv  = Get-ChildItem -LiteralPath $out -Filter *.csv  | Select-Object -First 1
$html = Get-ChildItem -LiteralPath $out -Filter *.html | Select-Object -First 1
Assert-That ($null -ne $csv)  'CSV report was written'
Assert-That ($null -ne $html) 'HTML report was written'

$rows = @(Import-Csv -LiteralPath $csv.FullName)
$byName = @{}; foreach ($r in $rows) { $byName[$r.Name] = $r }
function Cost { param([string] $Name) $v = $byName[$Name].MonthlyCost; if ([string]::IsNullOrEmpty($v)) { return $null } return [double]::Parse($v, [System.Globalization.CultureInfo]::InvariantCulture) }

Assert-That ($rows.Count -eq 16) ('16 findings in total (got ' + $rows.Count + ')')
Assert-That ($byName['pip-formula'].ResourceGroup.StartsWith("'=")) ('a name that starts with = is neutralised in the CSV: ' + $byName['pip-formula'].ResourceGroup)
Assert-That ($byName['disk-premium-128'].Subscription -eq 'Test Subscription') 'subscription name is shown, not the ID'
Assert-That ((Cost 'disk-premium-128') -gt 0)  ('Premium 128 GB disk is priced: ' + (Cost 'disk-premium-128'))
Assert-That ((Cost 'disk-stdssd-1024') -gt (Cost 'disk-premium-128')) ('Standard SSD 1,024 GB costs more than Premium 128 GB: ' + (Cost 'disk-stdssd-1024'))
Assert-That ((Cost 'disk-hdd-20') -gt 0) ('Standard HDD 20 GB is priced as S4: ' + (Cost 'disk-hdd-20'))
Assert-That ($null -eq (Cost 'disk-premv2-100')) 'Premium SSD v2 disk is listed as not priced'
Assert-That ((Cost 'disk-premzrs-128') -gt (Cost 'disk-premium-128')) ('ZRS disk costs more than LRS: ' + (Cost 'disk-premzrs-128'))
Assert-That ((Cost 'vm-win-stopped') -gt 100) ('stopped Windows D4s_v5 is priced: ' + (Cost 'vm-win-stopped'))
Assert-That ((Cost 'vm-linux-stopped') -gt 0) ('stopped Linux B2s is priced: ' + (Cost 'vm-linux-stopped'))
Assert-That ((Cost 'pip-unused') -gt 0) ('public IP is priced: ' + (Cost 'pip-unused'))
Assert-That ((Cost 'plan-p1v3-win') -gt (Cost 'plan-s1-win')) ('P1v3 x2 costs more than S1: ' + (Cost 'plan-p1v3-win') + ' vs ' + (Cost 'plan-s1-win'))
Assert-That ((Cost 'plan-p0v3-linux') -gt 0) ('P0v3 Linux plan is priced: ' + (Cost 'plan-p0v3-linux'))
Assert-That ((Cost 'vpngw-idle') -gt (Cost 'vpngw-basic')) ('VpnGw1 costs more than Basic: ' + (Cost 'vpngw-idle') + ' vs ' + (Cost 'vpngw-basic'))
Assert-That ((Cost 'vpngw-basic') -gt 0) 'Basic VPN gateway is priced'
Assert-That ($byName['vm-win-no-ahb'].Group -eq 'Review') 'Hybrid Benefit finding is in the review group'
Assert-That ((Cost 'vm-win-no-ahb') -gt 0) ('Hybrid Benefit saving is the Windows minus Linux price: ' + (Cost 'vm-win-no-ahb'))
Assert-That ($byName['snap-old <b>x</b>'].Group -eq 'Review' -and $null -eq (Cost 'snap-old <b>x</b>')) 'old snapshot is in review with no price'

$page = Get-Content -LiteralPath $html.FullName -Raw
$expected = 0.0
foreach ($r in $rows) { if ($r.Group -eq 'Total' -and -not [string]::IsNullOrEmpty($r.MonthlyCost)) { $expected += [double]::Parse($r.MonthlyCost, [System.Globalization.CultureInfo]::InvariantCulture) } }
$expectedText = ([math]::Round($expected, 2)).ToString('N2', [System.Globalization.CultureInfo]::InvariantCulture) + ' USD per month'
Assert-That ($page.Contains($expectedText)) ('HTML total equals the sum of priced rows: ' + $expectedText)
Assert-That ($page.Contains('snap-old &lt;b&gt;x&lt;/b&gt;')) 'resource names are HTML-escaped in the report'
Assert-That (-not $page.Contains('<b>x</b>')) 'no raw HTML from resource names reaches the report'
Assert-That ($global:ScanTestGraphCalls -eq 9) ('9 Resource Graph calls made, including the second disk page (got ' + $global:ScanTestGraphCalls + ')')

# 5. A run that looks like Azure Cloud Shell sends the HTML report to the browser through Export-File.
$global:ScanTestExported = @()
function global:Export-File { param([string[]] $Path) $global:ScanTestExported += $Path }
$env:ACC_CLOUD = 'test'
try {
    $cloudOut = Join-Path $out 'cloud'
    $printed = & $scan -OutputPath $cloudOut 6>&1 | Out-String
    $cloudHtml = Get-ChildItem -LiteralPath $cloudOut -Filter *.html | Select-Object -First 1
    Assert-That ($global:ScanTestExported.Count -eq 1 -and $null -ne $cloudHtml -and $global:ScanTestExported[0] -eq $cloudHtml.FullName) ('Cloud Shell run downloads the HTML report (got: ' + ($global:ScanTestExported -join ', ') + ')')
    Assert-That ($printed -match 'Manage files, then Download') 'Cloud Shell run prints the steps to download the report again'
    $global:ScanTestExported = @()
    & $scan -OutputPath (Join-Path $out 'cloud2') -NoOpen 6>&1 | Out-Null
    Assert-That ($global:ScanTestExported.Count -eq 0) '-NoOpen stops the download'
} finally {
    Remove-Item Env:ACC_CLOUD -ErrorAction SilentlyContinue
    Remove-Item Function:\Export-File -ErrorAction SilentlyContinue
}

Remove-Item -LiteralPath $out -Recurse -Force
Write-Host ''
if ($failures.Count -gt 0) { Write-Host ($failures.Count.ToString() + ' test(s) failed') -ForegroundColor Red; exit 1 }
Write-Host 'All tests passed' -ForegroundColor Green
