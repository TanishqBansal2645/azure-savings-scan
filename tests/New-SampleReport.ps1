<#
    Writes a sample report from made-up resources, for screenshots and documentation.
    No Azure sign-in is used. Prices are real lookups to the public Azure Retail Prices API.

    Run:  powershell -NoProfile -File tests\New-SampleReport.ps1 -OutputPath .\sample
#>
param([string] $OutputPath = (Join-Path (Get-Location).Path 'sample'))
$ErrorActionPreference = 'Stop'
$scan = Join-Path (Split-Path $PSScriptRoot -Parent) 'Invoke-AzureSavingsScan.ps1'

function Get-AzContext { [pscustomobject]@{ Account = [pscustomobject]@{ Id = 'admin@contoso.com' }; Tenant = [pscustomobject]@{ Id = '11111111-2222-3333-4444-555555555555' } } }
function New-Row {
    param([hashtable] $H)
    if (-not $H.subscriptionId) { $H.subscriptionId = 'sub-prod' }
    $H.id = '/subscriptions/' + $H.subscriptionId + '/resourceGroups/' + $H.resourceGroup + '/providers/sample/' + $H.name
    [pscustomobject]$H
}
function Search-AzGraph {
    param([string] $Query, [int] $First, [switch] $UseTenantScope, [string[]] $Subscription, [string] $SkipToken)
    $rows = @()
    if ($Query -match 'microsoft\.resources/subscriptions') {
        $rows = @(
            [pscustomobject]@{ id = '/subscriptions/sub-prod'; subscriptionId = 'sub-prod'; name = 'Contoso Production' },
            [pscustomobject]@{ id = '/subscriptions/sub-dev';  subscriptionId = 'sub-dev';  name = 'Contoso Dev-Test' }
        )
    } elseif ($Query -match 'microsoft\.compute/disks') {
        $rows = @(
            (New-Row @{ name = 'sql01-data-old';        resourceGroup = 'rg-data';     location = 'eastus';     sku = 'Premium_LRS';     sizeGb = 1024; created = '2026-03-02' }),
            (New-Row @{ name = 'web02_OsDisk_1_a41c';   resourceGroup = 'rg-web';      location = 'eastus';     sku = 'Premium_LRS';     sizeGb = 128;  created = '2026-05-19' }),
            (New-Row @{ name = 'migration-staging-01';  resourceGroup = 'rg-migrate';  location = 'westeurope'; sku = 'StandardSSD_LRS'; sizeGb = 512;  created = '2026-01-11' }),
            (New-Row @{ name = 'build-cache';           resourceGroup = 'rg-devtools'; location = 'eastus';     sku = 'Standard_LRS';    sizeGb = 256;  created = '2025-11-30'; subscriptionId = 'sub-dev' })
        )
    } elseif ($Query -match "PowerState/stopped'") {
        $rows = @((New-Row @{ name = 'vm-reporting-02'; resourceGroup = 'rg-reporting'; location = 'eastus'; vmSize = 'Standard_D4s_v5'; osType = 'Windows' }))
    } elseif ($Query -match 'publicipaddresses') {
        $rows = @(
            (New-Row @{ name = 'pip-old-appgw';   resourceGroup = 'rg-web';     location = 'eastus';     sku = 'Standard'; ipAddress = '203.0.113.24' }),
            (New-Row @{ name = 'pip-jumpbox-dev'; resourceGroup = 'rg-devtools'; location = 'eastus';    sku = 'Standard'; ipAddress = '203.0.113.87'; subscriptionId = 'sub-dev' }),
            (New-Row @{ name = 'pip-vpn-test';    resourceGroup = 'rg-network'; location = 'westeurope'; sku = 'Standard'; ipAddress = '198.51.100.12' })
        )
    } elseif ($Query -match 'serverfarms') {
        $rows = @(
            (New-Row @{ name = 'plan-campaign-2025'; resourceGroup = 'rg-web';      location = 'eastus'; sku = 'P1v3'; tier = 'PremiumV3'; workers = 2; planKind = 'app'; reserved = $false }),
            (New-Row @{ name = 'plan-api-poc';       resourceGroup = 'rg-devtools'; location = 'eastus'; sku = 'S1';   tier = 'Standard';  workers = 1; kind = 'app'; subscriptionId = 'sub-dev' })
        )
    } elseif ($Query -match 'virtualnetworkgateways') {
        $rows = @((New-Row @{ name = 'vpngw-branch-old'; resourceGroup = 'rg-network'; location = 'eastus'; sku = 'VpnGw1' }))
    } elseif ($Query -match 'licenseType') {
        $rows = @(
            (New-Row @{ name = 'vm-app-01'; resourceGroup = 'rg-app'; location = 'eastus'; vmSize = 'Standard_D4s_v5' }),
            (New-Row @{ name = 'vm-app-02'; resourceGroup = 'rg-app'; location = 'eastus'; vmSize = 'Standard_D4s_v5' })
        )
    } elseif ($Query -match 'microsoft\.compute/snapshots') {
        $rows = @((New-Row @{ name = 'sql01-before-upgrade'; resourceGroup = 'rg-data'; location = 'eastus'; ageDays = 214; sizeGb = 1024; sku = 'Standard_LRS' }))
    }
    return [pscustomobject]@{ SkipToken = $null; Data = $rows }
}

& $scan -OutputPath $OutputPath -NoOpen
