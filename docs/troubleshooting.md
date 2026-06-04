# Troubleshooting

Common failure modes when running `Get-PeakCapacity.ps1`, in rough
order of frequency.

---

## "ExpectedTenantId must be supplied ... before running"

The tenant-safety guard refused to start. Pass `-ExpectedTenantId
<guid>` on the command line, or set `expectedTenantId` in
`manifest.json` (the script-line flag wins if both are present).

You can read the current tenant id from `az account show --query tenantId -o tsv`.

## "Active tenant ... does not match expected tenant ..."

Your `az login` is against a different tenant than the one in
`expectedTenantId`. Run:

```pwsh
az login --tenant <expected-tenant-guid>
```

Then re-run the script.

## "Subscription <guid> belongs to tenant ... but expected tenant is ..."

A subscription listed in `subs.txt` belongs to a different tenant. The
script aborts to prevent mixed-tenant data being written to one
workbook. Remove the foreign subscription from `subs.txt` (or
re-`az login` to the correct tenant).

## "az failed (exit N) on: az graph query ..."

The most common causes:

| Cause | Symptom in stderr | Fix |
| --- | --- | --- |
| Missing `resource-graph` extension | `'graph' is not in the 'az' command group` | `az extension add -n resource-graph` |
| Missing `aks-preview` extension | `'nodepool' is misspelled` or similar | `az extension add -n aks-preview` |
| Throttling (429 / TooManyRequests) | The script already retries with backoff (10s, 20s, 30s, 45s). If you exhaust the retries, lower `-ThrottleLimit` or run a smaller `subs.txt`. |
| Reader role missing | `AuthorizationFailed` / `does not have permission` | Grant `Reader` on the affected subscription. |

## "ImportExcel module not found"

```pwsh
Install-Module ImportExcel -Scope CurrentUser
```

If installation fails behind a corporate proxy, `Install-Module
ImportExcel -Scope CurrentUser -Repository PSGallery -Force` usually
clears it.

## The workbook didn't appear / a stale workbook is in place

The script writes to a `.staging` path first and only renames over the
final path **if every sheet succeeded**. If you see a `*.xlsx.staging`
file but no `*.xlsx`, an Excel write failed mid-flight — check the
last log line for the failing sheet name.

A common cause is **the previous workbook being open in Excel** (Excel
takes an exclusive file lock). Close it and re-run.

## Most rows are `monitor-retention-expired`

Expected, and the whole point of the `Historical gaps` sheet. Azure
Monitor only retains platform metrics for 93 days, so any window whose
end date is older than ~90 days cannot be resolved from Monitor.

The fix is **before** the next peak: enable Diagnostic Settings ➜ Log
Analytics with ≥ 13-month retention on every in-scope ASP / AKS /
VM-VMSS, tag the workspace `purpose=peak-capacity-history`, and
enforce it via Azure Policy. See
[`../README.md#-known-limitation--93-day-historical-retention`](../README.md#-known-limitation--93-day-historical-retention).

## "ARG pagination exceeded 50 pages, stopping"

You have more than 50 000 resources of a single type in scope. Either
restrict `subs.txt` to a smaller list, or open an issue — the page cap
is a safety belt, not a hard architectural limit, and we can lift it.

## "no scale events in window" for everything

Activity Log retains 90 days. If your peak window ended more than 90
days ago this is expected (the row will say `monitor-retention-expired`
*before* it tries Activity Log).

If your peak window is recent and you still see this, the resources
genuinely didn't autoscale during the window — they ran at a steady
state. `currentCapacity` is then the right baseline; the proposal
ignores the missing peak (`max(...)` with `null` is `currentCapacity`).

## My output workbook differs run-to-run

Two known reasons:

1. **Throttling**: under load the engine retries with backoff. If a
   retry exhausts, that row's data may be missing on this run. Re-run.
2. **Activity Log ordering**: event counts include any new events
   landed since the last run. The number can go *up*, never down.

If you need byte-identical re-runs, use the per-subscription JSON
dumps under `output/raw/` as the input to a custom writer instead of
re-querying.
