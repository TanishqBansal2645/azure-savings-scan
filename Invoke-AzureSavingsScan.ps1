<#PSScriptInfo

.VERSION 1.0.5

.GUID 465f32b9-3a05-4d31-a669-0c7dedc48542

.AUTHOR AzureOptimize

.COMPANYNAME AzureOptimize

.COPYRIGHT (c) 2026 AzureOptimize. MIT License.

.TAGS Azure FinOps CostOptimization ResourceGraph CloudShell Savings

.LICENSEURI https://github.com/TanishqBansal2645/azure-savings-scan/blob/main/LICENSE

.PROJECTURI https://github.com/TanishqBansal2645/azure-savings-scan

.RELEASENOTES
1.0.5 - Runs every check in PowerShell 7 (Azure Cloud Shell): the Hybrid Benefit, stopped VM and empty plan checks no longer stop on the read-only IsWindows and IsLinux variables. In Cloud Shell the report shows the signed-in account, not the shell's managed identity.
1.0.4 - In Azure Cloud Shell the HTML report downloads to your computer by itself. On a desktop it opens in your browser. The end of the run says how to download the report again. -NoOpen turns this off.
1.0.3 - Names that start with = + - or @ get a leading apostrophe in the CSV, so a spreadsheet does not run them as formulas.
1.0.2 - A plan is listed as empty only if no web app or function app points to it. Resource Graph can report 0 sites for a plan that has an app.
1.0.1 - Fixed the App Service plan query, which Azure Resource Graph rejected. Tested against a live subscription.
1.0.0 - First release.

#>

<#
.SYNOPSIS
    Azure Savings Scan - finds Azure resources that cost money and do no work.

.DESCRIPTION
    A read-only scan. It runs Azure Resource Graph queries with your own sign-in,
    looks up pay-as-you-go list prices from Microsoft's public Azure Retail Prices
    API, and writes a report to the folder you run it from.

    It does NOT change, stop or delete anything.
    It does NOT send your data anywhere. The only network calls are:
      1. Azure Resource Graph (read queries, through the Az PowerShell module)
      2. https://prices.azure.com (public price list, no sign-in, no resource names sent)

    Checks that go into the monthly total (each has an exact list price):
      - Unattached managed disks
      - Virtual machines that are stopped but not deallocated
      - Standard public IP addresses that are not attached to anything
      - Paid App Service plans with no apps
      - VPN gateways with no connections

    Checks listed for review, outside the total:
      - Windows VMs without Azure Hybrid Benefit (saves money only if you own the licences)
      - Snapshots older than a set number of days

    Needs: the Reader role on the subscriptions you want scanned. Nothing more.
    Works in Azure Cloud Shell (PowerShell) and on any machine with the
    Az.Accounts and Az.ResourceGraph modules.

.PARAMETER SubscriptionId
    One or more subscription IDs. Default: every subscription your sign-in can read
    in the current tenant.

.PARAMETER OutputPath
    Folder for the HTML and CSV report. Default: the current folder.

.PARAMETER SnapshotAgeDays
    Snapshots older than this many days are listed for review. Default: 90.

.PARAMETER Currency
    Currency code for prices (USD, EUR, GBP, INR and others the price API supports). Default: USD.

.PARAMETER NoReport
    Print the summary only. Do not write the HTML and CSV files.

.PARAMETER NoOpen
    Do not download the report (Azure Cloud Shell) or open it (your own computer) when the scan ends.

.EXAMPLE
    ./Invoke-AzureSavingsScan.ps1

.EXAMPLE
    ./Invoke-AzureSavingsScan.ps1 -SubscriptionId 00000000-0000-0000-0000-000000000000 -Currency EUR

.LINK
    https://azureoptimize.pro/scan

.NOTES
    MIT License. Source: https://github.com/TanishqBansal2645/azure-savings-scan
#>
[CmdletBinding()]
param(
    [string[]] $SubscriptionId,
    [string]   $OutputPath = (Get-Location).Path,
    [ValidateRange(1, 3650)]
    [int]      $SnapshotAgeDays = 90,
    [ValidatePattern('^[A-Za-z]{3}$')]
    [string]   $Currency = 'USD',
    [switch]   $NoReport,
    [switch]   $NoOpen
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'

$ScanVersion   = '1.0.5'
$HoursPerMonth = 730
$Currency      = $Currency.ToUpperInvariant()
$Invariant     = [System.Globalization.CultureInfo]::InvariantCulture

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

function Format-Money {
    param($Value)
    if ($null -eq $Value) { return 'not priced' }
    return ([double]$Value).ToString('N2', $Invariant) + ' ' + $Currency
}

# A spreadsheet treats a cell that starts with = + - or @ as a formula. Resource and
# subscription names are free text, so such a value gets a leading apostrophe in the CSV.
function ConvertTo-SafeCsvText {
    param($Text)
    $value = [string]$Text
    if ($value -match '^[=+-@	]') { return "'" + $value }
    return $value
}

function ConvertTo-HtmlText {
    param($Text)
    return [System.Net.WebUtility]::HtmlEncode([string]$Text)
}

# Runs one Resource Graph query and returns every row (handles paging).
function Invoke-GraphQuery {
    param([Parameter(Mandatory = $true)][string] $Query)

    $rows      = @()
    $skipToken = $null
    $command   = Get-Command Search-AzGraph
    do {
        $p = @{ Query = $Query; First = 1000 }
        if ($SubscriptionId) {
            $p.Subscription = $SubscriptionId
        } elseif ($command.Parameters.ContainsKey('UseTenantScope')) {
            $p.UseTenantScope = $true
        }
        if ($skipToken) { $p.SkipToken = $skipToken }

        $response = Search-AzGraph @p
        if ($null -eq $response) { break }

        # Newer Az.ResourceGraph versions return an object with Data and SkipToken.
        # Older versions return the rows directly.
        $hasData = $false
        try { $hasData = ($null -ne $response.PSObject.Properties['Data']) } catch { $hasData = $false }
        if ($hasData) {
            $rows     += @($response.Data)
            $skipToken = $response.SkipToken
        } else {
            $rows     += @($response)
            $skipToken = $null
        }
    } while ($skipToken)

    return $rows
}

$script:PriceCache  = @{}
$script:PriceErrors = 0

# Returns the price list items for one filter from the public Azure Retail Prices API.
function Get-RetailPrice {
    param([Parameter(Mandatory = $true)][string] $Filter)

    if ($script:PriceCache.ContainsKey($Filter)) { return $script:PriceCache[$Filter] }

    $items = @()
    $url   = 'https://prices.azure.com/api/retail/prices?api-version=2023-01-01-preview' +
             "&currencyCode='" + $Currency + "'" +
             '&$filter=' + [uri]::EscapeDataString($Filter)
    # The price API sometimes answers with a short-lived error. Try up to 3 times.
    $firstUrl = $url
    $ok       = $false
    for ($attempt = 1; $attempt -le 3 -and -not $ok; $attempt++) {
        $items = @()
        $url   = $firstUrl
        try {
            $pages = 0
            while ($url -and $pages -lt 5) {
                $r = Invoke-RestMethod -Uri $url -Method Get -TimeoutSec 30
                if ($r.Items) { $items += @($r.Items) }
                $url = $r.NextPageLink
                $pages++
            }
            $ok = $true
        } catch {
            if ($attempt -lt 3) { Start-Sleep -Seconds (2 * $attempt) }
        }
    }
    if (-not $ok) {
        # Do not cache a failure, so a later resource with the same price can try again.
        $script:PriceErrors++
        return @()
    }
    $script:PriceCache[$Filter] = $items
    return $items
}

function Get-VmMonthlyPrice {
    # $WindowsOs, not $IsWindows: PowerShell 7 has a read-only automatic variable $IsWindows.
    param([string] $Size, [string] $Region, [bool] $WindowsOs)
    if (-not $Size -or -not $Region) { return $null }
    $filter = "serviceName eq 'Virtual Machines' and armRegionName eq '$Region' and armSkuName eq '$Size' and priceType eq 'Consumption'"
    $items  = @(Get-RetailPrice -Filter $filter) | Where-Object {
        $_.unitOfMeasure -eq '1 Hour' -and $_.skuName -notmatch 'Spot|Low Priority' -and [double]$_.retailPrice -gt 0
    }
    if ($WindowsOs) { $items = @($items | Where-Object { $_.productName -match 'Windows' }) }
    else            { $items = @($items | Where-Object { $_.productName -notmatch 'Windows|Cloud Services' }) }
    $best = $items | Sort-Object { [double]$_.retailPrice } | Select-Object -First 1
    if ($best) { return [math]::Round([double]$best.retailPrice * $HoursPerMonth, 2) }
    return $null
}

function Get-DiskTierNumber {
    param([int] $SizeGb, [string] $Letter)
    $steps = @(
        @(4, 1), @(8, 2), @(16, 3), @(32, 4), @(64, 6), @(128, 10), @(256, 15), @(512, 20),
        @(1024, 30), @(2048, 40), @(4096, 50), @(8192, 60), @(16384, 70), @(32767, 80)
    )
    $n = 80
    foreach ($s in $steps) { if ($SizeGb -le $s[0]) { $n = $s[1]; break } }
    # Standard HDD starts at S4.
    if ($Letter -eq 'S' -and $n -lt 4) { $n = 4 }
    return $n
}

function Get-DiskMonthlyPrice {
    param([string] $SkuName, [int] $SizeGb, [string] $Region)
    $map = @{
        'Premium_LRS'     = @('Premium SSD Managed Disks',  'P', 'LRS')
        'Premium_ZRS'     = @('Premium SSD Managed Disks',  'P', 'ZRS')
        'StandardSSD_LRS' = @('Standard SSD Managed Disks', 'E', 'LRS')
        'StandardSSD_ZRS' = @('Standard SSD Managed Disks', 'E', 'ZRS')
        'Standard_LRS'    = @('Standard HDD Managed Disks', 'S', 'LRS')
    }
    if (-not $SkuName -or -not $map.ContainsKey($SkuName) -or $SizeGb -le 0) { return $null }
    $product    = $map[$SkuName][0]
    $letter     = $map[$SkuName][1]
    $redundancy = $map[$SkuName][2]
    $meter      = '{0}{1} {2} Disk' -f $letter, (Get-DiskTierNumber -SizeGb $SizeGb -Letter $letter), $redundancy
    $filter = "serviceName eq 'Storage' and armRegionName eq '$Region' and productName eq '$product' and meterName eq '$meter' and priceType eq 'Consumption'"
    $best = @(Get-RetailPrice -Filter $filter) |
        Where-Object { $_.unitOfMeasure -eq '1/Month' -and [double]$_.retailPrice -gt 0 } |
        Sort-Object { [double]$_.retailPrice } | Select-Object -First 1
    if ($best) { return [math]::Round([double]$best.retailPrice, 2) }
    return $null
}

function Get-PublicIpMonthlyPrice {
    param([string] $Region)
    $filter = "serviceName eq 'Virtual Network' and armRegionName eq '$Region' and meterName eq 'Standard IPv4 Static Public IP' and priceType eq 'Consumption'"
    $best = @(Get-RetailPrice -Filter $filter) |
        Where-Object { $_.unitOfMeasure -eq '1 Hour' -and [double]$_.retailPrice -gt 0 } |
        Sort-Object { [double]$_.retailPrice } | Select-Object -First 1
    if ($best) { return [math]::Round([double]$best.retailPrice * $HoursPerMonth, 2) }
    return $null
}

function Get-AppServicePlanMonthlyPrice {
    # $LinuxOs, not $IsLinux: PowerShell 7 has a read-only automatic variable $IsLinux.
    param([string] $Sku, [string] $Region, [bool] $LinuxOs, [int] $Workers)
    if (-not $Sku) { return $null }
    # Resource Graph says "P1v3"; the price list says "P1 v3" for some tiers and "P0v3" for others.
    $candidates = @($Sku, ($Sku -replace '^([A-Za-z]+\d+)(v\d+)$', '$1 $2')) | Select-Object -Unique
    foreach ($candidate in $candidates) {
        $filter = "serviceName eq 'Azure App Service' and armRegionName eq '$Region' and skuName eq '$candidate' and priceType eq 'Consumption'"
        $items  = @(Get-RetailPrice -Filter $filter) | Where-Object { $_.unitOfMeasure -eq '1 Hour' -and [double]$_.retailPrice -gt 0 }
        if ($LinuxOs) { $items = @($items | Where-Object { $_.productName -match 'Linux' }) }
        else          { $items = @($items | Where-Object { $_.productName -notmatch 'Linux' }) }
        $best = $items | Sort-Object { [double]$_.retailPrice } | Select-Object -First 1
        if ($best) {
            $count = [math]::Max(1, $Workers)
            return [math]::Round([double]$best.retailPrice * $HoursPerMonth * $count, 2)
        }
    }
    return $null
}

function Get-VpnGatewayMonthlyPrice {
    param([string] $Sku, [string] $Region)
    if (-not $Sku) { return $null }
    $meter = $Sku
    if ($Sku -eq 'Basic') { $meter = 'Basic Gateway' }
    $filter = "serviceName eq 'VPN Gateway' and armRegionName eq '$Region' and meterName eq '$meter' and priceType eq 'Consumption'"
    $best = @(Get-RetailPrice -Filter $filter) |
        Where-Object { $_.unitOfMeasure -eq '1 Hour' -and [double]$_.retailPrice -gt 0 } |
        Sort-Object { [double]$_.retailPrice } | Select-Object -First 1
    if ($best) { return [math]::Round([double]$best.retailPrice * $HoursPerMonth, 2) }
    return $null
}

$script:Findings = New-Object System.Collections.Generic.List[object]
$script:Checks   = New-Object System.Collections.Generic.List[object]
$script:SubNames = @{}

function Add-Finding {
    param(
        [string] $Category, [string] $Group, $Row, [string] $Detail, $MonthlyCost
    )
    $subId   = [string]$Row.subscriptionId
    $subName = $subId
    if ($script:SubNames.ContainsKey($subId)) { $subName = $script:SubNames[$subId] }
    $script:Findings.Add([pscustomobject]@{
        Group         = $Group            # 'Total' or 'Review'
        Category      = $Category
        Name          = [string]$Row.name
        ResourceGroup = [string]$Row.resourceGroup
        Subscription  = $subName
        Location      = [string]$Row.location
        Detail        = $Detail
        MonthlyCost   = $MonthlyCost
        ResourceId    = [string]$Row.id
    })
}

# Runs one check. A failed check is recorded and the scan carries on.
function Invoke-Check {
    param([string] $Name, [scriptblock] $Body)
    Write-Host ('  Checking: ' + $Name + ' ...') -NoNewline
    $before = $script:Findings.Count
    try {
        & $Body
        $found = $script:Findings.Count - $before
        Write-Host (' ' + $found + ' found')
        $script:Checks.Add([pscustomobject]@{ Name = $Name; Status = 'OK'; Found = $found; Error = '' })
    } catch {
        Write-Host ' could not run' -ForegroundColor Yellow
        $script:Checks.Add([pscustomobject]@{ Name = $Name; Status = 'Failed'; Found = 0; Error = $_.Exception.Message })
    }
}

# ---------------------------------------------------------------------------
# Start
# ---------------------------------------------------------------------------

Write-Host ''
Write-Host ('Azure Savings Scan ' + $ScanVersion + ' - read-only, nothing is changed') -ForegroundColor Cyan
Write-Host ''

if (-not (Get-Command Search-AzGraph -ErrorAction SilentlyContinue)) {
    Write-Host 'The Az.ResourceGraph PowerShell module is needed.' -ForegroundColor Yellow
    Write-Host 'Azure Cloud Shell has it already. On your own machine run:'
    Write-Host '  Install-Module Az.Accounts, Az.ResourceGraph -Scope CurrentUser'
    return
}

$context = $null
try { $context = Get-AzContext } catch { $context = $null }
if (-not $context) {
    Write-Host 'You are not signed in to Azure. Run Connect-AzAccount first, then run the scan again.' -ForegroundColor Yellow
    return
}

# In Azure Cloud Shell the Az context account is the shell's managed identity (MSI@<port>);
# the Azure CLI there knows the person who is signed in.
$signedInAs = [string]$context.Account.Id
if ($signedInAs -match '^MSI@' -and (Get-Command az -ErrorAction SilentlyContinue)) {
    try {
        $azUser = & az account show --query 'user.name' -o tsv 2>$null
        if ($LASTEXITCODE -eq 0 -and $azUser) { $signedInAs = ([string]$azUser).Trim() }
    } catch { }
}
Write-Host ('Signed in as : ' + $signedInAs)
Write-Host ('Tenant       : ' + $context.Tenant.Id)
if ($SubscriptionId) { Write-Host ('Scope        : ' + ($SubscriptionId -join ', ')) }
else                 { Write-Host 'Scope        : every subscription this sign-in can read in the tenant' }
Write-Host ''

# Subscription names, so the report shows names and not only IDs.
try {
    $subs = Invoke-GraphQuery -Query "resourcecontainers | where type =~ 'microsoft.resources/subscriptions' | project id, subscriptionId, name"
    foreach ($s in $subs) { $script:SubNames[[string]$s.subscriptionId] = [string]$s.name }
} catch {
    Write-Host 'Could not read subscription names. The report will show subscription IDs.' -ForegroundColor Yellow
}

# ---------------------------------------------------------------------------
# Checks that go into the monthly total
# ---------------------------------------------------------------------------

Invoke-Check -Name 'Unattached managed disks' -Body {
    $query = @"
resources
| where type =~ 'microsoft.compute/disks'
| where properties.diskState =~ 'Unattached'
| where not(name endswith '-ASRReplica' or name startswith 'ms-asr-' or name startswith 'asrseeddisk-')
| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), sizeGb = toint(properties.diskSizeGB), created = tostring(properties.timeCreated)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        $price  = Get-DiskMonthlyPrice -SkuName ([string]$row.sku) -SizeGb ([int]$row.sizeGb) -Region ([string]$row.location)
        $detail = '{0}, {1} GB' -f $row.sku, $row.sizeGb
        Add-Finding -Category 'Unattached disk' -Group 'Total' -Row $row -Detail $detail -MonthlyCost $price
    }
}

Invoke-Check -Name 'VMs stopped but not deallocated' -Body {
    $query = @"
resources
| where type =~ 'microsoft.compute/virtualmachines'
| extend powerState = tostring(properties.extended.instanceView.powerState.code)
| where powerState =~ 'PowerState/stopped'
| project id, name, resourceGroup, subscriptionId, location, vmSize = tostring(properties.hardwareProfile.vmSize), osType = tostring(properties.storageProfile.osDisk.osType)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        $windowsOs = ([string]$row.osType -eq 'Windows')
        $price     = Get-VmMonthlyPrice -Size ([string]$row.vmSize) -Region ([string]$row.location) -WindowsOs $windowsOs
        $detail    = '{0}, {1}, stopped inside the OS so compute is still billed' -f $row.vmSize, $row.osType
        Add-Finding -Category 'VM stopped, not deallocated' -Group 'Total' -Row $row -Detail $detail -MonthlyCost $price
    }
}

Invoke-Check -Name 'Unattached Standard public IP addresses' -Body {
    $query = @"
resources
| where type =~ 'microsoft.network/publicipaddresses'
| where isnull(properties.ipConfiguration) and isnull(properties.natGateway) and isnull(properties.publicIPPrefix)
| where tostring(sku.name) =~ 'Standard'
| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), ipAddress = tostring(properties.ipAddress)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        $price  = Get-PublicIpMonthlyPrice -Region ([string]$row.location)
        $detail = 'Standard static IP {0}, attached to nothing' -f $row.ipAddress
        Add-Finding -Category 'Unattached public IP' -Group 'Total' -Row $row -Detail $detail -MonthlyCost $price
    }
}

Invoke-Check -Name 'Paid App Service plans with no apps' -Body {
    # properties.numberOfSites alone is not enough: Resource Graph can still show 0 for a plan
    # that has an app. A plan counts as empty only if no web app or function app points to it.
    $query = @"
resources
| where type =~ 'microsoft.web/serverfarms'
| where tostring(sku.tier) !in~ ('Free', 'Shared', 'Dynamic')
| extend planId = tolower(id)
| join kind=leftouter (
    resources
    | where type =~ 'microsoft.web/sites'
    | extend planRef = tolower(tostring(properties.serverFarmId))
    | summarize siteCount = count() by planRef
  ) on `$left.planId == `$right.planRef
| where toint(properties.numberOfSites) == 0 and (isnull(siteCount) or siteCount == 0)
| project id, name, resourceGroup, subscriptionId, location, sku = tostring(sku.name), tier = tostring(sku.tier), workers = toint(sku.capacity), planKind = tostring(kind), reserved = tobool(properties.reserved)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        # A Linux plan has kind 'linux' and properties.reserved = true.
        $linuxOs = (([string]$row.planKind -match 'linux') -or ($row.reserved -eq $true))
        $workers = 1
        if ($row.workers) { $workers = [int]$row.workers }
        $price   = Get-AppServicePlanMonthlyPrice -Sku ([string]$row.sku) -Region ([string]$row.location) -LinuxOs $linuxOs -Workers $workers
        $os      = 'Windows'
        if ($linuxOs) { $os = 'Linux' }
        $detail  = '{0} ({1}), {2} instance(s), {3}, no apps' -f $row.sku, $row.tier, $workers, $os
        Add-Finding -Category 'Empty App Service plan' -Group 'Total' -Row $row -Detail $detail -MonthlyCost $price
    }
}

Invoke-Check -Name 'VPN gateways with no connections' -Body {
    $query = @"
resources
| where type =~ 'microsoft.network/virtualnetworkgateways'
| where properties.gatewayType =~ 'Vpn'
| extend gwId = tolower(id)
| extend vpnClientPools = properties.vpnClientConfiguration.vpnClientAddressPool.addressPrefixes
| extend hasP2S = isnotnull(vpnClientPools) and array_length(vpnClientPools) > 0
| join kind=leftouter (
    resources
    | where type =~ 'microsoft.network/connections'
    | extend gwRef = tolower(tostring(properties.virtualNetworkGateway1.id))
    | summarize totalConnections = count() by gwRef
  ) on `$left.gwId == `$right.gwRef
| where not(hasP2S) and (isnull(totalConnections) or totalConnections == 0)
| project id, name, resourceGroup, subscriptionId, location, sku = tostring(properties.sku.name)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        $price  = Get-VpnGatewayMonthlyPrice -Sku ([string]$row.sku) -Region ([string]$row.location)
        $detail = '{0}, no connections and no point-to-site clients configured' -f $row.sku
        Add-Finding -Category 'VPN gateway with no connections' -Group 'Total' -Row $row -Detail $detail -MonthlyCost $price
    }
}

# ---------------------------------------------------------------------------
# Checks listed for review (not added to the total)
# ---------------------------------------------------------------------------

Invoke-Check -Name 'Windows VMs without Azure Hybrid Benefit' -Body {
    $query = @"
resources
| where type =~ 'microsoft.compute/virtualmachines'
| where tostring(properties.storageProfile.osDisk.osType) =~ 'Windows'
| where tostring(properties.licenseType) !in~ ('Windows_Server', 'Windows_Client')
| where tostring(properties.extended.instanceView.powerState.code) !~ 'PowerState/deallocated'
| project id, name, resourceGroup, subscriptionId, location, vmSize = tostring(properties.hardwareProfile.vmSize)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        $windows = Get-VmMonthlyPrice -Size ([string]$row.vmSize) -Region ([string]$row.location) -WindowsOs $true
        $linux   = Get-VmMonthlyPrice -Size ([string]$row.vmSize) -Region ([string]$row.location) -WindowsOs $false
        $saving  = $null
        if ($null -ne $windows -and $null -ne $linux -and $windows -gt $linux) { $saving = [math]::Round($windows - $linux, 2) }
        $detail  = '{0}, Windows licence billed by Azure. Saves money only if you own Windows Server licences with Software Assurance or a subscription' -f $row.vmSize
        Add-Finding -Category 'Windows VM without Hybrid Benefit' -Group 'Review' -Row $row -Detail $detail -MonthlyCost $saving
    }
}

Invoke-Check -Name ('Snapshots older than ' + $SnapshotAgeDays + ' days') -Body {
    $query = @"
resources
| where type =~ 'microsoft.compute/snapshots'
| extend ageDays = datetime_diff('day', now(), todatetime(properties.timeCreated))
| where ageDays > $SnapshotAgeDays
| project id, name, resourceGroup, subscriptionId, location, ageDays, sizeGb = toint(properties.diskSizeGB), sku = tostring(sku.name)
"@
    foreach ($row in (Invoke-GraphQuery -Query $query)) {
        $detail = '{0} days old, source disk size {1} GB, {2}. Billed on used size, so no price is shown' -f $row.ageDays, $row.sizeGb, $row.sku
        Add-Finding -Category 'Old snapshot' -Group 'Review' -Row $row -Detail $detail -MonthlyCost $null
    }
}

# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------

$totalRows   = @($script:Findings | Where-Object { $_.Group -eq 'Total' })
$reviewRows  = @($script:Findings | Where-Object { $_.Group -eq 'Review' })
$pricedRows  = @($totalRows | Where-Object { $null -ne $_.MonthlyCost })
$notPriced   = @($totalRows | Where-Object { $null -eq $_.MonthlyCost })
$monthly     = 0.0
foreach ($r in $pricedRows) { $monthly += [double]$r.MonthlyCost }
$monthly     = [math]::Round($monthly, 2)
$yearly      = [math]::Round($monthly * 12, 2)
$ahbRows     = @($reviewRows | Where-Object { $_.Category -eq 'Windows VM without Hybrid Benefit' -and $null -ne $_.MonthlyCost })
$ahbMonthly  = 0.0
foreach ($r in $ahbRows) { $ahbMonthly += [double]$r.MonthlyCost }
$ahbMonthly  = [math]::Round($ahbMonthly, 2)
$failed      = @($script:Checks | Where-Object { $_.Status -eq 'Failed' })
$scanTime    = (Get-Date).ToUniversalTime().ToString('yyyy-MM-dd HH:mm', $Invariant) + ' UTC'

$byCategory = @($totalRows | Group-Object Category | ForEach-Object {
    $sum = 0.0
    foreach ($g in $_.Group) { if ($null -ne $g.MonthlyCost) { $sum += [double]$g.MonthlyCost } }
    [pscustomobject]@{ Category = $_.Name; Count = $_.Count; Monthly = [math]::Round($sum, 2) }
} | Sort-Object Monthly -Descending)

Write-Host ''
Write-Host '--------------------------------------------------------------' -ForegroundColor DarkGray
Write-Host ('Estimated waste: ' + (Format-Money $monthly) + ' per month (' + (Format-Money $yearly) + ' per year)') -ForegroundColor Green
Write-Host 'Estimate at pay-as-you-go list prices from the Azure Retail Prices API.'
Write-Host 'Your real bill differs if you have discounts, reservations or savings plans.'
Write-Host '--------------------------------------------------------------' -ForegroundColor DarkGray
foreach ($c in $byCategory) {
    Write-Host ('  {0,-34} {1,4}   {2,16}' -f $c.Category, $c.Count, (Format-Money $c.Monthly))
}
if ($notPriced.Count -gt 0) {
    Write-Host ('  ' + $notPriced.Count + ' item(s) found with no list price match. They are in the report and not in the total.') -ForegroundColor Yellow
}
if ($reviewRows.Count -gt 0) {
    Write-Host ''
    Write-Host 'For review (not in the total):'
    foreach ($g in ($reviewRows | Group-Object Category)) {
        Write-Host ('  {0,-34} {1,4}' -f $g.Name, $g.Count)
    }
    if ($ahbMonthly -gt 0) {
        Write-Host ('  Azure Hybrid Benefit could save up to ' + (Format-Money $ahbMonthly) + ' per month, only if you own the licences.')
    }
}
if ($failed.Count -gt 0) {
    Write-Host ''
    Write-Host 'Checks that could not run:' -ForegroundColor Yellow
    foreach ($f in $failed) { Write-Host ('  ' + $f.Name + ': ' + $f.Error) -ForegroundColor Yellow }
}
if ($script:PriceErrors -gt 0) {
    Write-Host ''
    Write-Host ($script:PriceErrors.ToString() + ' price lookup(s) failed. Those items show as not priced.') -ForegroundColor Yellow
}

# ---------------------------------------------------------------------------
# Report files
# ---------------------------------------------------------------------------

if (-not $NoReport) {
    if (-not (Test-Path -LiteralPath $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }
    $stamp    = (Get-Date).ToString('yyyy-MM-dd-HHmm', $Invariant)
    $csvFile  = Join-Path $OutputPath ('azure-savings-scan-' + $stamp + '.csv')
    $htmlFile = Join-Path $OutputPath ('azure-savings-scan-' + $stamp + '.html')

    # Windows PowerShell 5.1 writes a type line into the CSV unless told not to; PowerShell 7
    # never does and newer versions warn that the switch is obsolete.
    $csvTypeInfoOff = @{}
    if ($PSVersionTable.PSVersion.Major -lt 6) { $csvTypeInfoOff['NoTypeInformation'] = $true }

    $script:Findings |
        Select-Object Group, Category,
            @{ Name = 'Name';          Expression = { ConvertTo-SafeCsvText $_.Name } },
            @{ Name = 'ResourceGroup'; Expression = { ConvertTo-SafeCsvText $_.ResourceGroup } },
            @{ Name = 'Subscription';  Expression = { ConvertTo-SafeCsvText $_.Subscription } },
            Location,
            @{ Name = 'Detail';        Expression = { ConvertTo-SafeCsvText $_.Detail } },
            MonthlyCost, ResourceId |
        Export-Csv -LiteralPath $csvFile -Encoding UTF8 @csvTypeInfoOff

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">')
    [void]$sb.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$sb.AppendLine('<title>Azure Savings Scan - ' + (ConvertTo-HtmlText $scanTime) + '</title>')
    [void]$sb.AppendLine('<style>')
    [void]$sb.AppendLine('body{font-family:Calibri,"Segoe UI",Arial,sans-serif;color:#0f1f3d;margin:0;background:#f4f8fc}')
    [void]$sb.AppendLine('.wrap{max-width:1100px;margin:0 auto;padding:32px 24px}')
    [void]$sb.AppendLine('h1{font-size:28px;margin:0 0 4px}h2{font-size:20px;margin:32px 0 10px}')
    [void]$sb.AppendLine('.meta{color:#5a7a96;font-size:14px}')
    [void]$sb.AppendLine('.total{background:#fff;border:1px solid #cddbe8;border-left:6px solid #107c10;border-radius:8px;padding:20px 24px;margin:24px 0}')
    [void]$sb.AppendLine('.total .num{font-size:34px;font-weight:700;color:#107c10}')
    [void]$sb.AppendLine('.note{background:#fff9e6;border:1px solid #e6d28a;border-radius:8px;padding:12px 16px;font-size:14px;margin:12px 0}')
    [void]$sb.AppendLine('table{width:100%;border-collapse:collapse;background:#fff;font-size:14px}')
    [void]$sb.AppendLine('th,td{border:1px solid #cddbe8;padding:8px 10px;text-align:left;vertical-align:top}')
    [void]$sb.AppendLine('th{background:#e6f2fb}td.money,th.money{text-align:right;white-space:nowrap}')
    [void]$sb.AppendLine('.foot{color:#5a7a96;font-size:13px;margin-top:32px;border-top:1px solid #cddbe8;padding-top:14px}')
    [void]$sb.AppendLine('a{color:#0078d4}')
    [void]$sb.AppendLine('</style></head><body><div class="wrap">')
    [void]$sb.AppendLine('<h1>Azure Savings Scan</h1>')
    [void]$sb.AppendLine('<div class="meta">Run on ' + (ConvertTo-HtmlText $scanTime) + ' by ' + (ConvertTo-HtmlText $signedInAs) +' - tenant ' + (ConvertTo-HtmlText $context.Tenant.Id) + ' - scan version ' + $ScanVersion + '</div>')
    [void]$sb.AppendLine('<div class="total"><div>Estimated waste</div><div class="num">' + (ConvertTo-HtmlText (Format-Money $monthly)) + ' per month</div><div>' + (ConvertTo-HtmlText (Format-Money $yearly)) + ' per year, from ' + $pricedRows.Count + ' resource(s)</div></div>')
    [void]$sb.AppendLine('<div class="note">This is an estimate at pay-as-you-go list prices from the Azure Retail Prices API. Your real bill differs if you have discounts, reservations or savings plans. The scan read your resource list only. It changed nothing.</div>')

    [void]$sb.AppendLine('<h2>Summary</h2><table><tr><th>Finding</th><th class="money">Count</th><th class="money">Estimated cost per month</th></tr>')
    foreach ($c in $byCategory) {
        [void]$sb.AppendLine('<tr><td>' + (ConvertTo-HtmlText $c.Category) + '</td><td class="money">' + $c.Count + '</td><td class="money">' + (ConvertTo-HtmlText (Format-Money $c.Monthly)) + '</td></tr>')
    }
    if ($byCategory.Count -eq 0) { [void]$sb.AppendLine('<tr><td colspan="3">Nothing found in the checks that go into the total.</td></tr>') }
    [void]$sb.AppendLine('</table>')

    [void]$sb.AppendLine('<h2>Resources in the total</h2><table><tr><th>Finding</th><th>Name</th><th>Resource group</th><th>Subscription</th><th>Region</th><th>Detail</th><th class="money">Per month</th></tr>')
    foreach ($r in ($totalRows | Sort-Object @{ Expression = { if ($null -eq $_.MonthlyCost) { -1 } else { [double]$_.MonthlyCost } }; Descending = $true })) {
        [void]$sb.AppendLine('<tr><td>' + (ConvertTo-HtmlText $r.Category) + '</td><td>' + (ConvertTo-HtmlText $r.Name) + '</td><td>' + (ConvertTo-HtmlText $r.ResourceGroup) + '</td><td>' + (ConvertTo-HtmlText $r.Subscription) + '</td><td>' + (ConvertTo-HtmlText $r.Location) + '</td><td>' + (ConvertTo-HtmlText $r.Detail) + '</td><td class="money">' + (ConvertTo-HtmlText (Format-Money $r.MonthlyCost)) + '</td></tr>')
    }
    if ($totalRows.Count -eq 0) { [void]$sb.AppendLine('<tr><td colspan="7">None.</td></tr>') }
    [void]$sb.AppendLine('</table>')

    [void]$sb.AppendLine('<h2>For review (not in the total)</h2>')
    if ($ahbMonthly -gt 0) {
        [void]$sb.AppendLine('<div class="note">Azure Hybrid Benefit could save up to ' + (ConvertTo-HtmlText (Format-Money $ahbMonthly)) + ' per month across the Windows VMs below. This applies only if you own Windows Server licences with Software Assurance or a subscription licence.</div>')
    }
    [void]$sb.AppendLine('<table><tr><th>Finding</th><th>Name</th><th>Resource group</th><th>Subscription</th><th>Region</th><th>Detail</th><th class="money">Possible saving per month</th></tr>')
    foreach ($r in $reviewRows) {
        $cell = ''
        if ($null -ne $r.MonthlyCost) { $cell = Format-Money $r.MonthlyCost }
        [void]$sb.AppendLine('<tr><td>' + (ConvertTo-HtmlText $r.Category) + '</td><td>' + (ConvertTo-HtmlText $r.Name) + '</td><td>' + (ConvertTo-HtmlText $r.ResourceGroup) + '</td><td>' + (ConvertTo-HtmlText $r.Subscription) + '</td><td>' + (ConvertTo-HtmlText $r.Location) + '</td><td>' + (ConvertTo-HtmlText $r.Detail) + '</td><td class="money">' + (ConvertTo-HtmlText $cell) + '</td></tr>')
    }
    if ($reviewRows.Count -eq 0) { [void]$sb.AppendLine('<tr><td colspan="7">None.</td></tr>') }
    [void]$sb.AppendLine('</table>')

    [void]$sb.AppendLine('<h2>Checks run</h2><table><tr><th>Check</th><th>Status</th><th class="money">Found</th><th>Note</th></tr>')
    foreach ($c in $script:Checks) {
        [void]$sb.AppendLine('<tr><td>' + (ConvertTo-HtmlText $c.Name) + '</td><td>' + (ConvertTo-HtmlText $c.Status) + '</td><td class="money">' + $c.Found + '</td><td>' + (ConvertTo-HtmlText $c.Error) + '</td></tr>')
    }
    [void]$sb.AppendLine('</table>')
    [void]$sb.AppendLine('<div class="foot">Before you delete anything, confirm with the resource owner. A disk or IP address can be kept on purpose. Azure Savings Scan is free and open source (MIT): <a href="https://github.com/TanishqBansal2645/azure-savings-scan">github.com/TanishqBansal2645/azure-savings-scan</a>. It covers 7 checks. The AzureOptimize dashboard checks seven cost areas, including VM rightsizing, licences, reservations, storage and databases, and applies the fixes you approve: <a href="https://azureoptimize.pro/?utm_source=scan-report&amp;utm_medium=referral">azureoptimize.pro</a>.</div>')
    [void]$sb.AppendLine('</div></body></html>')

    [System.IO.File]::WriteAllText($htmlFile, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))

    Write-Host ''
    Write-Host 'Report written:'
    Write-Host ('  ' + $htmlFile)
    Write-Host ('  ' + $csvFile)

    $inCloudShell = [bool]($env:ACC_CLOUD -or ($env:AZUREPS_HOST_ENVIRONMENT -match 'cloud-shell'))
    if ($inCloudShell) {
        # Cloud Shell: send the HTML report to the browser. Export-File (Cloud Shell's own
        # PowerShell module) and the download command work for files under the home folder.
        $started = $false
        if (-not $NoOpen) {
            try {
                if (Get-Command -Name 'Export-File' -ErrorAction SilentlyContinue) {
                    Export-File -Path $htmlFile | Out-Null
                    $started = $true
                } elseif (Get-Command -Name 'download' -CommandType Application -ErrorAction SilentlyContinue) {
                    & download $htmlFile | Out-Null
                    $started = $true
                }
            } catch { $started = $false }
        }
        Write-Host ''
        if ($started) {
            Write-Host 'The HTML report is downloading to your computer. Look for it in your browser downloads.' -ForegroundColor Green
            Write-Host 'To download it again, or if it did not arrive:'
        } else {
            Write-Host 'To download the report to your computer:'
        }
        Write-Host '  1. In the Cloud Shell toolbar, select Manage files, then Download.'
        Write-Host ('  2. Enter this path and select Download: ' + $htmlFile)
        Write-Host ('     For the spreadsheet version, enter: ' + $csvFile)
        Write-Host '  3. Select the link that appears to save the file.'
        Write-Host 'A Cloud Shell session with no storage account deletes these files when it ends.'
    } elseif (-not $NoOpen -and [Environment]::UserInteractive) {
        # Your own computer: open the HTML report in the default browser.
        $opened = $false
        try {
            if ($IsMacOS) { & open $htmlFile; $opened = $true }
            elseif ($IsLinux) { if ($env:DISPLAY -or $env:WAYLAND_DISPLAY) { & xdg-open $htmlFile 2>$null; $opened = $true } }
            else { Invoke-Item -LiteralPath $htmlFile; $opened = $true }
        } catch { $opened = $false }
        if ($opened) { Write-Host 'The HTML report is open in your browser.' }
    }
}

Write-Host ''
Write-Host 'Nothing was changed. Confirm with the resource owner before you delete anything.'
Write-Host 'Seven checks ran. The AzureOptimize dashboard checks seven cost areas and applies the fixes you approve: https://azureoptimize.pro'
Write-Host ''
