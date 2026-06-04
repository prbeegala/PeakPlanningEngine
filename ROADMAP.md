# Peak Planning Engine — Roadmap

This is the public backlog. It captures known gaps and extensions, grouped
by theme. **Nothing here is committed to a release** — items move into a
milestone only when scoped and prioritised.

If you'd like an item bumped, are willing to pick one up, or think we're
missing something obvious, please open an Issue or a PR.

The engine is **deliberately small and read-only**. PRs that add a runtime
SDK dependency beyond the Azure CLI + `ImportExcel` will be asked to
justify the dependency.

---

## Legend

| Badge | Meaning |
|---|---|
| 🟢 | Quick win — small, high-leverage, low risk |
| 🟡 | Medium — non-trivial change but well-scoped |
| 🔴 | Large — needs design discussion before code |
| 🛡 | Trust / safety — should land before scaling adoption |

---

## Coverage gaps (new resource types)

These are resource types the engine doesn't currently inventory. They are
direct extensions of the existing collectors.

- 🟡 **Azure Container Apps** — environments + apps, current replica count,
  min/max replicas, scale rules, vCPU per replica.
- 🟡 **Azure Function Apps (dedicated / Premium / Flex Consumption)** —
  plan SKU, always-on, pre-warmed instance count.
- 🟡 **Azure SQL Database / Managed Instance** — service tier, vCores,
  DTU, auto-scale settings.
- 🟡 **Azure Cosmos DB** — provisioned RU/s vs autoscale max RU/s, per
  database / per container.
- 🟡 **Azure Cache for Redis / Azure Managed Redis** — SKU, shard count.
- 🟡 **Azure Storage accounts** — IOPS / throughput limits, redundancy.
- 🟡 **Azure Synapse / Databricks pools** — DWU / cluster size, paused
  state.

## Historical peak — better signals

The current engine intentionally falls back to **Activity Log scale/resize
event counts** because Azure Monitor platform metrics are retained for
only 93 days and most tenants don't yet forward `AllMetrics` to a Log
Analytics workspace with ≥ 13-month retention.

- 🟢 **Auto-discover LAW by tag** — pick up any Log Analytics workspace
  tagged `purpose=peak-capacity-history` in the in-scope subscriptions
  and prefer its `AzureMetrics` / `Perf` / `ContainerInventory` tables
  over Activity Log.
- 🟡 **App Insights peak instance count** — for App Service Plans wired to
  App Insights, derive peak from `requests` rate × per-instance capacity.
- 🟡 **AKS Container Insights** — derive peak node count from
  `KubeNodeInventory` if Container Insights is enabled.

## Multi-customer / multi-tenant

- 🟢 **`customers/<name>/manifest.json` layout** — a thin driver script
  that iterates `customers/*/manifest.json` and writes one workbook per
  customer. The script is already config-driven; this is a folder layout
  + a wrapper, not a code rewrite.
- 🟡 **Per-application uplift overrides** — allow a CSV of
  `(planName, uplift%)` pairs to override the single default
  `defaultUpliftPercent` for known critical apps.
- 🛡 **Tenant safety in multi-customer mode** — assert
  `manifest.expectedTenantId` per customer before processing, not once
  per run.

## Output / reporting

- 🟢 **Year-over-year diff sheet** — given last year's workbook, surface
  newly added / removed resources and capacity deltas per SKU.
- 🟡 **HTML report** — emit a static HTML sibling of the Excel workbook
  (mirrors `FinOpsEngine`'s `html_sink` pattern) for review without
  Excel.
- 🟡 **Capacity team intake format** — emit a CSV in whatever shape your
  cloud-provider capacity team requires for pre-reservation.

## Automation

- 🟡 **GitHub Actions wrapper** — scheduled monthly run via
  `azure/login@v2` against a federated identity, publishing the
  workbook as an artifact and (optionally) opening a tracking Issue.
- 🟡 **Azure Policy starter pack** — `deployIfNotExists` policies that
  forward `AllMetrics` from App Service Plans, AKS, and VMs/VMSS to a
  tagged Log Analytics workspace so that next year's peak resolver has
  full history.

## Quality / safety

- 🛡 **Pester test suite** — golden-file tests for the row-shaping
  functions and the historical-peak fallback decision tree.
- 🛡 **CI lint** — `Invoke-ScriptAnalyzer` + JSON schema validation for
  `manifest.json`, `sku-vcpu-lookup.json`.
- 🛡 **`-WhatIf` mode** — print the resources the script would query
  without making any data calls (audit dry-run).
