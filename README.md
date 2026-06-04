# Peak Planning Engine

> **An open, opinionated capacity-planning toolkit for Azure peak events.**
> Inventories App Service Plans, AKS clusters, VMs and VM Scale Sets across
> any number of subscriptions; resolves a historical peak for a configurable
> window; applies a forecast uplift; and emits a single Excel workbook in
> the shape your cloud-provider capacity team needs to pre-reserve compute
> for the next peak.
>
> Built for *Black Friday / Christmas / Golden Quarter* and equivalent
> seasonal peaks. Config-driven — no customer literal in any code path.
> Read-only — only invokes `Microsoft.*/read` and Log Analytics query APIs.

---

## Why this exists

Retail, travel, and ticketing tenants all face the same recurring problem
in the run-up to a known peak window:

1. Microsoft's regional **Azure Capacity team** asks for a forward-looking
   compute reservation so SKUs you intend to scale into are guaranteed
   available.
2. The capacity team needs the request in a **specific workbook shape** —
   App Service Plans + AKS node pools + VMs/VMSS, with current capacity,
   historical peak, and a proposed uplifted number per resource.
3. Most teams produce this **by hand**, every year, copy-pasting from the
   portal across several subscriptions, in the four weeks before peak.

This engine replaces that manual extraction with a single PowerShell
script driven by three text files (subscriptions, critical-apps,
SKU lookup) and one JSON manifest. A typical 5–10 subscription tenant
runs in a few minutes against `az login` with `Reader`.

### What you get on a typical run

The absolute numbers vary wildly between tenants. The *shape* is
consistent. On a tenant of any size you should expect:

- **One Excel workbook** with the sheets the capacity team consumes
  (`Summary`, `App Service Plans`, `AKS`, `VMs`, `Critical apps`,
  `SKU pivot`, `Prod Instance`, `SKU vCPU reference`, `Historical gaps`).
- **A `proposedCapacity` per resource** computed as
  `ceil(max(peakSeen, currentCapacity) × (1 + uplift%))`. The uplift %
  is the single forecast assumption the engine exposes — defaults to
  20% in the sample manifest.
- **A `Historical gaps` sheet** listing every resource for which the
  historical peak could not be resolved, with the *reason*. By far the
  most common reason is `monitor-retention-expired` — Azure Monitor only
  retains platform metrics for **93 days**, so anything outside that
  window needs Diagnostic Settings ➜ Log Analytics with ≥ 13-month
  retention to be recoverable next year. The sheet doubles as a
  remediation checklist.
- **Per-subscription raw JSON dumps** under `output/raw/` for audit and
  for cheap re-runs of just the workbook writer without re-querying
  Azure.

---

## Quick start

```pwsh
git clone https://github.com/<owner>/PeakPlanningEngine.git
cd PeakPlanningEngine\tools\peak-capacity

# 1. Authenticate to your tenant (Reader is enough)
az login --tenant <your-tenant-guid>

# 2. Copy the example config and edit for your tenant
Copy-Item manifest.example.json manifest.json
Copy-Item subs.example.txt subs.txt
Copy-Item critical-apps.example.txt critical-apps.txt
notepad manifest.json     # set customer, tenant id, peak window, uplift %
notepad subs.txt          # one subscription GUID per line

# 3. Smoke test against a single non-critical sub, skipping historical
.\Get-PeakCapacity.ps1 `
    -SubsFile .\smoke-subs.txt `
    -SkipHistorical `
    -ExpectedTenantId '<your-tenant-guid>'

# 4. Full production run
.\Get-PeakCapacity.ps1 `
    -ExpectedTenantId '<your-tenant-guid>' `
    -UpliftPercent 20
```

> **Tip.** Run the smoke test first. The tenant-safety guard refuses to
> call any data API until the active `az account` matches your
> `ExpectedTenantId`, both at the active-account level **and per
> subscription** — `subs.txt` cannot accidentally pull from another
> tenant.

The workbook lands at `output\<outputFileNameTemplate>` (default
`PeakCapacity-{Customer}-{Year}.xlsx`). Raw per-subscription JSON dumps
land under `output\raw\`.

---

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

The engine never writes to Azure — only `GET` and Resource Graph /
Log Analytics query calls.

---

## Architecture at a glance

```
                    ┌───────────────────────────────────┐
                    │  Azure (your tenant)              │
                    │  • Resource Graph                 │
                    │  • Azure Monitor Activity Log     │
                    │  • Azure Monitor platform metrics │
                    │  • Log Analytics workspaces       │
                    └───────────────┬───────────────────┘
                                    │ az CLI (read-only)
                                    ▼
                    ┌───────────────────────────────────┐
                    │  Get-PeakCapacity.ps1             │
                    │                                   │
                    │  Phase 1: inventory               │
                    │    ARG: ASP / AKS / VM / VMSS     │
                    │    + per-region VM size cache     │
                    │                                   │
                    │  Phase 2: historical peak         │
                    │    93-day retention pre-check     │
                    │    Activity Log scale events      │
                    │    (LAW fallback — roadmap)       │
                    │                                   │
                    │  Phase 3: vCPU + uplift           │
                    │    SKU lookup ➜ vCPU per inst.    │
                    │    ceil(baseline × (1 + uplift%)) │
                    │                                   │
                    │  Phase 4: write                   │
                    │    per-sub raw JSON               │
                    │    atomic Excel workbook          │
                    └───────────────┬───────────────────┘
                                    │
                                    ▼
                ┌──────────────────────────────────────┐
                │  output/                             │
                │   ├── PeakCapacity-<cust>-<yr>.xlsx  │
                │   └── raw/<subscriptionId>.json      │
                └──────────────────────────────────────┘
```

## Repository layout

```
PeakPlanningEngine/
├── tools/
│   └── peak-capacity/
│       ├── Get-PeakCapacity.ps1        Engine entry point
│       ├── README.md                   Engine-specific docs
│       ├── manifest.example.json       Customer / tenant / window config
│       ├── subs.example.txt            One subscription GUID per line
│       ├── smoke-subs.example.txt      Single-sub smoke-test list
│       ├── critical-apps.example.txt   Critical App Service Plan patterns
│       └── sku-vcpu-lookup.json        SKU ➜ vCPU map
├── docs/
│   ├── methodology.md                  How the peak / uplift / historical
│   │                                   resolution actually work
│   └── troubleshooting.md              Common failure modes + fixes
├── samples/                            Example outputs (synthetic)
├── CHANGELOG.md
├── ROADMAP.md
├── LICENSE                             MIT
└── README.md                           (this file)
```

---

## Configuration files

All customer-specific values live in sibling files of the script. No
customer name appears in any code path — promoting to a multi-customer
asset is a folder move (`tools/peak-capacity/customers/<name>/manifest.json`
+ a thin driver), not a code rewrite. See [ROADMAP.md](./ROADMAP.md).

| File                    | What it does                                              |
| ----------------------- | --------------------------------------------------------- |
| `manifest.json`         | Customer name, tenant id, peak window, default uplift, output filename template, file pointers |
| `subs.txt`              | One subscription GUID per line. `# comments` allowed.     |
| `smoke-subs.txt`        | Subset of `subs.txt` for end-to-end smoke tests.          |
| `critical-apps.txt`     | One App Service Plan name pattern (substring) per line.   |
| `sku-vcpu-lookup.json`  | SKU ➜ vCPU map for App Service Plan SKUs and a curated VM cache. Live `az vm list-sizes` fills gaps per region. |

`*.example.*` files ship in the repo; copy each to its non-example name
and edit locally. The non-example files are `.gitignore`-d so a tenant's
real subscription list never lands in source control.

---

## ⚠ Known limitation — 93-day historical retention

Azure Monitor retains platform metrics for **93 days**. By the time a
typical "Plan for next year's peak" run kicks off in May/June, the
previous year's November/December data has aged out. The script:

- Pre-checks the window age and short-circuits Monitor for windows older
  than 90 days.
- Falls back to **Activity Log scale/resize event counts** (90-day
  retention) as a proxy for *"this thing was actively scaled N times
  during peak"*.
- Marks any resource it can't resolve as `monitor-retention-expired` on
  the `Historical gaps` sheet.

### Recommendation: enable long-retention LAW before the next peak

Documented in the workbook's `Historical gaps` and `Summary` sheets:

1. **Enable Diagnostic Settings** on every in-scope App Service Plan,
   AKS cluster and VM/VMSS to forward `AllMetrics` (and AKS `Insights`,
   `kube-controller-manager`, `cluster-autoscaler` logs) to a
   Log Analytics workspace with **≥ 13-month retention**.
2. **Tag that workspace** with `purpose=peak-capacity-history` so this
   script can auto-discover it on the next run (roadmap item).
3. **Enforce step 1 via Azure Policy** (`deployIfNotExists`) at the
   management-group scope so new App Services, AKS clusters and VMs/VMSS
   are covered automatically.
4. Keep each year's workbook in source control or SharePoint so you have
   a year-on-year trend even if telemetry retention later changes.

---

## Contributing

Issues and PRs welcome. Please:

- Keep the script **read-only** and **stdlib + Azure CLI + ImportExcel**
  only — no Az PowerShell, no third-party SDKs.
- Match the existing logging style (`Write-Log STEP|INFO|OK|WARN|ERR`).
- Add a row to `CHANGELOG.md` under `[Unreleased]` for any user-visible
  change.

See [ROADMAP.md](./ROADMAP.md) for items that are already on the
backlog — pick one if you'd like a focused first contribution.

## License

[MIT](./LICENSE).
