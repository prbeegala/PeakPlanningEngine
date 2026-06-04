# Methodology

This document explains *how* the `peak-capacity` engine produces the
numbers it puts in the workbook, so you can defend the request to a
capacity team that asks "where did this come from?".

---

## The capacity question

For a known peak window (Black Friday, Christmas, ticket onsale,
sporting event), a cloud-provider capacity team needs to know:

1. **What are you running today** — current SKU and instance count for
   every workload that participates in the peak path.
2. **What was your peak last time** — instance count at the historical
   high-water mark.
3. **What do you want for the next peak** — a forward-looking number
   they can pre-reserve compute against.

The engine answers all three in one workbook with explicit, auditable
sources for each number.

## Scope (Phase 1)

Three resource families are in scope today:

| Family            | Why it matters for peak                                      |
| ----------------- | ------------------------------------------------------------ |
| App Service Plans | The dominant compute pattern for web/API workloads. Scaling is per *plan*, not per *app*, so a plan's `numberOfWorkers` is the capacity unit. |
| AKS node pools    | Underlying compute for containerised workloads. Node pool's `count` (and `maxCount` if autoscale is on) is the capacity unit. |
| VMs / VMSS        | Long-tail standalone VMs and stateful scale sets. VMSS `sku.capacity` is the capacity unit; a standalone VM is always 1. |

Cosmos DB, SQL, Redis, Container Apps, Functions, Storage, Synapse are
out of scope today. See [`../ROADMAP.md`](../ROADMAP.md).

## How `currentCapacity` is read

A single Azure Resource Graph query per resource family, paged at 1000
rows. The fields the engine projects map directly to the public ARM
schema:

| Family            | Field projected                                              |
| ----------------- | ------------------------------------------------------------ |
| App Service Plans | `sku.capacity` (current), `properties.numberOfWorkers`, `properties.maximumNumberOfWorkers`, `properties.maximumElasticWorkerCount` |
| AKS node pools    | `az aks nodepool list -> count, minCount, maxCount, enableAutoScaling` (the ARM-projected pool is shallow, so the engine hits the AKS data plane for the full pool object) |
| VMSS              | `sku.capacity`                                               |
| Standalone VMs    | Hard-coded `1`                                               |

`currentVCpu` is `vCpu × currentCapacity`, where `vCpu` comes from the
SKU lookup or the live `az vm list-sizes` cache for the resource's
region. App Service `Y1` / `FC1` (Consumption / Flex Consumption) are
treated as `0` vCPU because they don't pre-reserve cores.

## How `peakSeen` is resolved

The historical peak is the engine's hardest job. The available signals
fall into three tiers:

### Tier 1 — Azure Monitor platform metrics (preferred)

- App Service Plans, AKS, VMSS all expose an `InstanceCount` /
  `NodeCount` platform metric.
- **Retention is 93 days.** This is a hard Azure-platform limit on the
  metrics-data-plane TSDB.
- The engine pre-checks the window age. If the window's `end` date is
  older than 90 days, it short-circuits and marks the row
  `monitor-retention-expired` — Tier 1 is unrecoverable past that point.

### Tier 2 — Azure Activity Log (current fallback)

- Activity Log retains all `Microsoft.*/write` events for **90 days**.
- The engine queries `az monitor activity-log list --resource-id <id>`
  in the peak window and counts `write` / `scale` events on the
  resource.
- This is a **proxy, not a true instance count**: it tells you "this
  resource was actively scaled N times during the window", not "it ran
  at N instances at peak". The row's `peakSeenSource` is set to
  `activity-log-event-count` and `peakSeenReason` makes the proxy
  nature explicit, so a downstream reviewer doesn't mistake it for a
  true peak.

### Tier 3 — Log Analytics workspaces (roadmap)

- If `AllMetrics` is forwarded via Diagnostic Settings to a Log
  Analytics workspace with ≥ 13-month retention, true historical peak
  is recoverable indefinitely via:
  - `AzureMetrics` (ASP `InstanceCount`, VMSS `Percentage CPU` per
    instance ➜ instance count).
  - `KubeNodeInventory` (AKS node count, via Container Insights).
- This is the only path that gives **year-on-year** comparability.
  It's on the roadmap: workspaces tagged
  `purpose=peak-capacity-history` will be auto-discovered.

### Why this matters

Most tenants doing a peak-planning exercise *for the first time*
discover that Tier 1 has aged out and Tier 3 was never set up, leaving
only Tier 2's proxy data. The engine surfaces this as a **`Historical
gaps` sheet with a remediation note** so the next year's exercise has
real data to work with — the gap itself becomes the action item.

## How `proposedCapacity` is computed

```
baseline           = max(currentCapacity, peakSeenInstances)
proposedCapacity   = ceil(baseline × (1 + upliftPercent / 100))
proposedVCpu       = vCpu × proposedCapacity
```

- `upliftPercent` is the **single forecast assumption** the engine
  exposes. It defaults to 20 % in the sample manifest.
- `baseline` is `max(..., ...)` because either source could be the
  binding constraint:
  - If `currentCapacity > peakSeen`, you've already scaled up since
    last peak (e.g. business growth) and the new baseline is current.
  - If `peakSeen > currentCapacity`, last peak required scaling above
    today's baseline and the proposal must at least match it.
- `ceil` because Azure capacity reservations are integer-instance.

If you want a different uplift for a specific tier of apps (e.g. 30 %
for checkout, 10 % for back-office), the current workaround is to run
the engine twice with different `-UpliftPercent` against different
`-SubsFile` scopes and join the workbooks. A native per-app override is
on the roadmap.

## Why a single uplift %, not per-app

Per-app uplifts require **per-app demand forecasts**, which only the
customer's BI / merchandising / forecasting team can produce. The engine
deliberately does *not* invent a demand model — it gives you a
deterministic, defensible "current + uplift" number that any reviewer
can recompute by hand. A per-app override (CSV-driven) is a Phase 2
addition for tenants that *do* have a demand forecast.

## Read-only by design

Every Azure call the engine makes is a `GET` (Resource Graph,
`az account show`, `az aks nodepool list`, `az vm list-sizes`,
`az monitor activity-log list`) or a Log Analytics query (`POST /query`,
roadmap). Nothing the engine does can change a single Azure resource.
Remediation is always a human decision; the engine's output is just
the input to that decision.

## Tenant safety

Before any data call the engine asserts that:

1. `az account show` succeeds (the operator is logged in).
2. `az account show.tenantId == manifest.expectedTenantId`.
3. *For every subscription in `subs.txt`*,
   `az account show --subscription <id>.tenantId == expectedTenantId`.

If any of these fails the engine aborts with a precise error. There is
no `-Force` flag to override; mixed-tenant runs are a bug, not a feature.
