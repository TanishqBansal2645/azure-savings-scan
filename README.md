# Azure Savings Scan

A free, read-only PowerShell scan that finds Azure resources that cost money and do no work. It gives you one number: the estimated waste per month.

- It changes nothing. It only reads your resource list.
- It sends your data nowhere. The report is written to the folder you run it from.
- It needs the Reader role only.
- It is one script of 660 lines. Read it before you run it.
- The checks were run against a live Azure subscription on 6 December 2026: 23 resources across 3 regions, with every price compared to a separate lookup of the Azure Retail Prices API.

## Run it in Azure

1. Sign in to the [Azure portal](https://portal.azure.com) with an account that has the Reader role on the subscriptions you want scanned.
2. Select the Cloud Shell icon in the bar at the top of the portal and choose PowerShell. If it asks about storage, choose "No storage account required", pick a subscription and select Apply.
3. Paste these two lines and press Enter.

```powershell
irm https://azureoptimize.pro/scan.ps1 -OutFile scan.ps1
./scan.ps1
```

4. Read the total. Each check prints as it runs, and the estimated waste per month is shown at the end.
5. The HTML report downloads to your computer by itself. To download it again, select Manage files, then Download, and enter the path of the `.html` file the scan printed.

The first line downloads the script from this repository (azureoptimize.pro/scan.ps1 redirects to the file here). The second line runs it. To read the script first, open it in the Cloud Shell editor with `code scan.ps1`.

## Run it on your own computer

The scan also runs in Windows PowerShell 5.1 and in PowerShell 7.

```powershell
Install-Module Az.Accounts, Az.ResourceGraph -Scope CurrentUser
Connect-AzAccount
irm https://azureoptimize.pro/scan.ps1 -OutFile scan.ps1
./scan.ps1
```

Line 1 installs the two Azure PowerShell modules the scan uses, and is needed once. Line 2 opens the Azure sign-in. Line 3 downloads the script. Line 4 runs it.

The same script is in the [PowerShell Gallery](https://www.powershellgallery.com/packages/Invoke-AzureSavingsScan). Use these two lines in place of lines 3 and 4:

```powershell
Save-Script -Name Invoke-AzureSavingsScan -Path .
./Invoke-AzureSavingsScan.ps1
```

If Windows says that running scripts is disabled on this system, use this line in place of line 4:

```powershell
powershell -ExecutionPolicy Bypass -File .\scan.ps1
```

## What it checks

These 5 checks go into the monthly total. Each one has an exact list price.

| Check | Why it costs money |
| --- | --- |
| Unattached managed disks | A disk is billed for its full size whether a VM uses it or not. |
| VMs stopped but not deallocated | A VM shut down from inside the operating system still holds its hardware, so compute is billed. |
| Unattached Standard public IP addresses | A Standard static IP is billed per hour even when nothing uses it. |
| Paid App Service plans with no apps | The plan is billed per instance per hour, with or without apps. |
| VPN gateways with no connections | The gateway is billed per hour even with no tunnel. |

These 2 checks are listed for review and stay outside the total.

| Check | Why it is outside the total |
| --- | --- |
| Windows VMs without Azure Hybrid Benefit | It saves money only if you own Windows Server licences with Software Assurance or a subscription licence. The report shows the possible saving. |
| Snapshots older than 90 days | Snapshots are billed on used size, which the resource list does not show. |

## What you get

- A summary in the terminal.
- `azure-savings-scan-<date>.html`, a report you can open or send. In Azure Cloud Shell it downloads to your computer by itself; on your own computer it opens in your browser.
- `azure-savings-scan-<date>.csv`, one row per resource.

## How the price is worked out

Prices come from Microsoft's public [Azure Retail Prices API](https://learn.microsoft.com/rest/api/cost-management/retail-prices/azure-retail-prices). They are pay-as-you-go list prices for the region of each resource. Hourly prices are multiplied by 730 hours per month.

The total is an estimate. Your real bill differs if you have a discount, a reservation or a savings plan. A resource with no list price match is shown as "not priced" and is left out of the total.

## Options

| Option | What it does |
| --- | --- |
| `-SubscriptionId <id>,<id>` | Scan these subscriptions only. Default: every subscription your sign-in can read in the tenant. |
| `-Currency EUR` | Show prices in another currency the price API supports. Default: USD. |
| `-SnapshotAgeDays 180` | Change the snapshot age for review. Default: 90. |
| `-OutputPath <folder>` | Write the report to another folder. |
| `-NoReport` | Print the summary only. |
| `-NoOpen` | Do not download the report (Cloud Shell) or open it (your own computer) at the end. |

## What it connects to

1. Azure Resource Graph, through the `Search-AzGraph` cmdlet, with your own sign-in. Read queries only.
2. `https://prices.azure.com`, the public price list. No sign-in. The request holds a region and a product size, never a resource name or ID.

There is no telemetry.

## Before you delete anything

A disk, an IP address or a gateway can be kept on purpose. Confirm with the resource owner first. For a disk, take a snapshot before you delete it.

## Tests

`tests/Test-Scan.ps1` runs the scan against mock resources, with real price lookups, and checks the totals. It uses no Azure sign-in. A mock cannot check that Azure Resource Graph accepts a query, so each release is also run once against a real subscription.

```powershell
powershell -NoProfile -File tests\Test-Scan.ps1
```

## More checks, on a schedule

This scan covers 7 checks and runs when you run it. The [AzureOptimize](https://azureoptimize.pro) dashboard adds VM rightsizing, reservations, storage tiers and databases, and re-checks on a schedule. It is self-hosted in your own tenant.

## License

MIT. See [LICENSE](LICENSE).
