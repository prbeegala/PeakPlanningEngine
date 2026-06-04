# `peak-capacity` — extraction script

`Get-PeakCapacity.ps1` produces the workbook your cloud-provider capacity
team needs to pre-reserve compute for a known peak window (Black Friday,
Christmas / Golden Quarter, ticket onsales, etc.). It replaces the manual
copy-paste-from-portal extraction that most teams do once a year in the
four weeks before peak.

## What it does

For every subscription in `subs.txt` the script collects:

| Resource type                       | What it reads                                            |
| ----------------------------------- | -------------------------------------------------------- |
| App Service Plans                   | SKU, capacity (current/max), worker count, zones         |
| AKS clusters + node pools           | VM size, min/max/current node count, autoscale, zones    |
| VMs and VM Scale Sets               | SKU, vCPU, power state, capacity (VMSS), zones           |

It then tries to resolve a **historical peak** for the window in
`manifest.json -> peakWindow` using:

1. **Azure Monitor Activity Log** (scale/resize events, 90-day retention).
2. **Log Analytics workspaces** discovered in each subscription
   *(roadmap — see [`../../ROADMAP.md`](../../ROADMAP.md))*.

If neither source has data, the row lands on the **Historical gaps** sheet
with a concrete reason. By far the most common reason is
`monitor-retention-expired` because **Azure Monitor only retains platform
metrics for 93 days**.

Finally a `-UpliftPercent` (default 20%) is applied to
`max(peakSeen, currentCapacity)` and the workbook is written.

## Output workbook

`output\<outputFileNameTemplate>` — sheets:

1. **Summary** — totals, scope, assumptions, run timestamp.
2. **App Service Plans** — full row per plan.
3. **AKS** — clusters + node pools.
4. **VMs** — standalone VMs and VMSS.
5. **Critical apps** — App Service Plans matching `critical-apps.txt`
   patterns.
6. **SKU pivot** — count of plans by SKU size.
7. **Prod Instance** — list of distinct SKU sizes (back-compat with the
   shape some capacity teams use).
8. **SKU vCPU reference** — the SKU → vCPU lookup the script used.
9. **Historical gaps** — every resource for which historical data could
   not be retrieved, with reason and remediation note.

Per-subscription raw JSON dumps are written to `output\raw\` for re-runs
or audit.

## Prerequisites

| Tool / module           | Tested version | Install                                          |
| ----------------------- | -------------- | ------------------------------------------------ |
| PowerShell              | 7.4+           | <https://aka.ms/powershell>                      |
| Azure CLI               | 2.60+          | <https://aka.ms/installazcli>                    |
| `resource-graph` ext.   | latest         | `az extension add -n resource-graph`             |
| `aks-preview` ext.      | latest         | `az extension add -n aks-preview`                |
| `ImportExcel` PS module | 7.8+           | `Install-Module ImportExcel -Scope CurrentUser`  |

The operator needs:

- `az login` against the target tenant.
- **Reader** on every subscription in `subs.txt`.
- **Log Analytics Reader** on any Log Analytics workspace the script
  discovers (only required for the historical-peak fallback).

## Configuring for your tenant

```pwsh
cd tools\peak-capacity

Copy-Item manifest.example.json manifest.json
Copy-Item subs.example.txt subs.txt
Copy-Item smoke-subs.example.txt smoke-subs.txt
Copy-Item critical-apps.example.txt critical-apps.txt
```

Then edit:

| File                  | Edit                                                      |
| --------------------- | --------------------------------------------------------- |
| `manifest.json`       | Set `customer`, `customerDisplayName`, `expectedTenantId`, `peakWindow`, `defaultUpliftPercent`. |
| `subs.txt`            | One subscription GUID per line.                           |
| `smoke-subs.txt`      | One non-production sub GUID for end-to-end smoke tests.   |
| `critical-apps.txt`   | One App Service Plan name fragment per line.              |
| `sku-vcpu-lookup.json`| Only edit if you need an offline entry for an exotic SKU. |

All four non-example files are `.gitignore`-d so they never land in a
public repo.

## Running it

```pwsh
# Smoke test against a single non-critical sub, skipping historical resolution
.\Get-PeakCapacity.ps1 `
    -SubsFile .\smoke-subs.txt `
    -SkipHistorical `
    -ExpectedTenantId '<your-tenant-guid>'

# Full production run
.\Get-PeakCapacity.ps1 `
    -ExpectedTenantId '<your-tenant-guid>' `
    -UpliftPercent 20
```

Parameter reference: see the `.PARAMETER` blocks at the top of
`Get-PeakCapacity.ps1`.

### Tenant safety

The script enforces `az account show --subscription <id>` matches
`ExpectedTenantId` **per subscription** before any data calls — `subs.txt`
cannot accidentally pull from another customer's tenant.

## ⚠ Known limitation — 93-day historical retention

See [`../../README.md#-known-limitation--93-day-historical-retention`](../../README.md#-known-limitation--93-day-historical-retention).

## Phase 2 backlog

| Item | Reason / note |
| --- | --- |
| Azure Synapse, Cosmos DB, SQL DB / MI, Redis, Container Apps, Function Apps, Storage | Scope decision — Phase 1 covers App Services + AKS + VMs only. See [`../../ROADMAP.md`](../../ROADMAP.md). |
| Per-application uplift overrides | Single uplift % for now; CSV override on the roadmap. |
| Multi-customer mode | Script is already config-driven — promote to `customers/<name>/manifest.json` and add a driver script. |
| LAW auto-discovery for true historical peak | Pick up workspaces tagged `purpose=peak-capacity-history`. |
