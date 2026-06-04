# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog 1.1.0](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- Initial public release of the **`peak-capacity`** engine.
  - Cross-subscription inventory of **App Service Plans**, **AKS clusters
    + node pools**, **standalone VMs**, and **VM Scale Sets** via Azure
    Resource Graph.
  - Per-region VM size cache from `az vm list-sizes` plus a curated
    `sku-vcpu-lookup.json` for App Service Plan SKUs.
  - **Historical peak resolver** with explicit handling of Azure Monitor's
    93-day platform-metrics retention window — resources that fall outside
    retention are surfaced in a dedicated **Historical gaps** sheet with a
    concrete remediation note (enable Diagnostic Settings ➜ Log Analytics
    with ≥ 13-month retention).
  - Forecast **uplift %** applied to `max(peakSeen, currentCapacity)` to
    produce a `proposedCapacity` per resource.
  - **Tenant safety guard** — the script aborts before any data call if the
    active `az account` tenant does not match the configured
    `expectedTenantId`, both at the active-account level and per
    subscription (mixed-tenant safety).
  - Atomic Excel write (staging path ➜ rename) so a half-written workbook
    can never replace a good prior run.
  - Per-subscription raw JSON dumps under `output/raw/` for audit and
    re-runs without re-querying Azure.
  - Config-driven: customer identity, tenant id, peak window, default
    uplift %, output filename template, subscription list and
    critical-apps filter all live in sibling files
    (`manifest.json`, `subs.txt`, `critical-apps.txt`,
    `sku-vcpu-lookup.json`). No customer literal lives in the script.
