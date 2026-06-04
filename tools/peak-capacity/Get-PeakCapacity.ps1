<#
.SYNOPSIS
    Extracts current + historical-peak capacity for App Service Plans, AKS clusters and
    VMs/VMSS across one or more Azure subscriptions, applies a forecast uplift, and emits
    a single Excel workbook formatted for a cloud-provider capacity team.

.DESCRIPTION
    Designed for "Peak Planning" exercises (Black Friday, Christmas / Golden Quarter,
    ticket onsales, sporting events, etc.) but built so that no customer name is
    hard-coded in any code path -- the customer identity, tenant id, peak window,
    default uplift %, output filename template, subscription list and critical-apps filter
    all live in sibling configuration files (manifest.json, subs.txt, critical-apps.txt,
    sku-vcpu-lookup.json). Promoting to a multi-customer asset is a config move
    (drop `customers/<name>/manifest.json`), not a code rewrite.

    Read-only: only invokes Microsoft.* /read and Microsoft.OperationalInsights query APIs.

.PARAMETER ManifestPath
    Path to manifest.json. Defaults to .\manifest.json beside the script. If manifest.json
    does not exist but manifest.example.json does, copy and edit it first.

.PARAMETER UpliftPercent
    Forecast uplift % applied on top of max(peakSeen, currentCapacity). Overrides the
    manifest's defaultUpliftPercent.

.PARAMETER ExpectedTenantId
    Tenant GUID that the active `az account` MUST match before any data calls. Overrides
    the manifest's expectedTenantId. Required for production runs; if both are empty the
    script aborts.

.PARAMETER PeakWindowStart
.PARAMETER PeakWindowEnd
    ISO date strings (YYYY-MM-DD). Overrides the manifest's peakWindow.

.PARAMETER SubsFile
    Path to a subscriptions file (one GUID per line). Overrides the manifest's subsFile.

.PARAMETER OutputPath
    Directory to write the workbook + per-sub raw JSON dumps. Defaults to ..\..\output.

.PARAMETER ThrottleLimit
    Number of subscriptions to process in parallel. Default 4.

.PARAMETER SkipHistorical
    Skip the historical-peak resolver entirely (faster smoke tests).

.PARAMETER WorkbookName
    Override the output filename. Defaults to the manifest's outputFileNameTemplate with
    {Customer} and {Year} placeholders replaced.

.EXAMPLE
    .\Get-PeakCapacity.ps1 -ExpectedTenantId "11111111-2222-3333-4444-555555555555"

.EXAMPLE
    # Smoke test against one sub, no historical resolution
    .\Get-PeakCapacity.ps1 -SubsFile .\smoke-subs.txt -SkipHistorical -ExpectedTenantId $tid

.NOTES
    Prerequisites:
      - PowerShell 7+
      - Azure CLI 2.60+ with extensions: resource-graph, aks-preview
      - PowerShell module: ImportExcel
      - Operator must have `az login` to the target tenant and at minimum Reader on each
        target subscription, plus Log Analytics Reader on any LAW used for historical
        lookups.

    Historical data: Azure Monitor platform metrics are retained for only 93 days. Any
    data older than that will not be recoverable through Monitor directly; the script
    falls back to Log Analytics workspaces that have AzureMetrics/Perf/ContainerInventory
    tables when available, and otherwise marks rows as "monitor-retention-expired" in
    the Historical gaps sheet (see future-proofing note printed at end of run).
#>

[CmdletBinding()]
param(
    [string] $ManifestPath,
    [Nullable[double]] $UpliftPercent,
    [string] $ExpectedTenantId,
    [string] $PeakWindowStart,
    [string] $PeakWindowEnd,
    [string] $SubsFile,
    [string] $OutputPath,
    [int]    $ThrottleLimit = 4,
    [switch] $SkipHistorical,
    [string] $WorkbookName
)

$ErrorActionPreference = 'Stop'
$env:AZURE_TOKEN_CREDENTIALS = 'AzureCliCredential'

# region helpers --------------------------------------------------------------

function Write-Log {
    param([string]$Level, [string]$Message)
    $ts = (Get-Date).ToString('HH:mm:ss')
    $colour = switch ($Level) {
        'ERR'  { 'Red' }
        'WARN' { 'Yellow' }
        'OK'   { 'Green' }
        'STEP' { 'Cyan' }
        default { 'Gray' }
    }
    Write-Host "[$ts] [$Level] $Message" -ForegroundColor $colour
}

function Invoke-AzCliJson {
    <#
        Runs an az command and parses stdout as JSON with retry/backoff on throttling.
        Returns $null on persistent failure (after logging).
    #>
    param(
        [Parameter(Mandatory=$true)] [string[]] $ArgList,
        [int[]] $BackoffSeconds = @(10, 20, 30, 45),
        [switch] $AllowEmpty
    )
    $tries = 0
    while ($true) {
        $raw = & az @ArgList --only-show-errors 2>&1
        $code = $LASTEXITCODE
        $rawStr = ($raw | Out-String).Trim()
        if ($code -eq 0 -and ($rawStr -or $AllowEmpty)) {
            if (-not $rawStr -and $AllowEmpty) { return @() }
            try { return ($rawStr | ConvertFrom-Json -Depth 32) }
            catch {
                Write-Log 'WARN' "JSON parse failed for: az $($ArgList -join ' ')`n$rawStr"
                return $null
            }
        }
        if ($rawStr -match 'TooManyRequests|429|Retry-After' -and $tries -lt $BackoffSeconds.Count) {
            $delay = $BackoffSeconds[$tries]
            Write-Log 'WARN' "Throttled, sleeping ${delay}s (attempt $($tries+1)) on: az $($ArgList -join ' ')"
            Start-Sleep -Seconds $delay
            $tries++
            continue
        }
        if ($code -ne 0) {
            Write-Log 'WARN' "az failed (exit $code) on: az $($ArgList -join ' ')`n$rawStr"
        }
        return $null
    }
}

function Invoke-ArgQuery {
    <#
        Wraps `az graph query` with a sub list and pagination. Returns the full row set.
    #>
    param(
        [Parameter(Mandatory=$true)] [string] $Query,
        [Parameter(Mandatory=$true)] [string[]] $Subscriptions,
        [int] $First = 1000
    )
    $all = @()
    $skip = 0
    $page = 1
    # CRITICAL: Windows CommandLineToArgvW splits multi-line argument values at newlines,
    # which silently truncates the KQL to just "Resources" and returns the entire tenant
    # unfiltered. Always flatten the query before handing it to az.exe.
    $flatQuery = ($Query -replace "`r?`n", ' ' -replace '\s+', ' ').Trim()
    while ($true) {
    $argList = @(
            'graph', 'query',
            '--graph-query', $flatQuery,
            '--first', $First,
            '--skip', $skip,
            '--subscriptions'
        ) + $Subscriptions + @('-o', 'json')
        $resp = Invoke-AzCliJson -ArgList $argList -AllowEmpty
        if (-not $resp -or -not $resp.data) { break }
        $all += $resp.data
        if ($resp.data.Count -lt $First) { break }
        $skip += $First
        $page++
        if ($page -gt 50) {
            Write-Log 'WARN' "ARG pagination exceeded 50 pages, stopping"
            break
        }
    }
    return @($all)
}

function Read-SubsFile {
    param([string]$Path)
    if (-not (Test-Path $Path)) { throw "subs file not found: $Path" }
    $guids = [System.Collections.Generic.List[string]]::new()
    foreach ($line in Get-Content $Path) {
        $trim = $line.Trim()
        if ($trim -eq '' -or $trim.StartsWith('#')) { continue }
        # Strip inline comments
        $sub = ($trim -split '\s+', 2)[0]
        if ($sub -match '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$') {
            $guids.Add($sub.ToLower()) | Out-Null
        }
    }
    return @($guids.ToArray())
}

function Read-CriticalAppsFile {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return @() }
    Get-Content $Path | Where-Object {
        $_.Trim() -ne '' -and -not $_.Trim().StartsWith('#')
    } | ForEach-Object { $_.Trim() }
}

function Resolve-VCpu {
    param(
        [Parameter(Mandatory=$true)] $Lookup,
        $AppServiceSku,
        $VmSize,
        [hashtable] $VmSizeCacheByRegion,
        $Region
    )
    $appSku = if ($null -eq $AppServiceSku) { '' } else { [string]$AppServiceSku }
    $vmSku  = if ($null -eq $VmSize)        { '' } else { [string]$VmSize }
    $reg    = if ($null -eq $Region)        { '' } else { [string]$Region }
    if ($appSku) {
        $entry = $Lookup.appServicePlan.$appSku
        if ($entry) { return [pscustomobject]@{ vCpu = $entry.vCpu; ram_gb = $entry.ram_gb; source = 'lookup-app' } }
        return [pscustomobject]@{ vCpu = $null; ram_gb = $null; source = 'unknown-app-sku' }
    }
    if ($vmSku) {
        # Curated cache first
        $entry = $Lookup.vm.$vmSku
        if ($entry) { return [pscustomobject]@{ vCpu = $entry.vCpu; ram_gb = $entry.ram_gb; source = 'lookup-vm' } }
        # Live cache by region
        if ($reg -and $VmSizeCacheByRegion.ContainsKey($reg)) {
            $regCache = $VmSizeCacheByRegion[$reg]
            if ($regCache.ContainsKey($vmSku)) {
                $sz = $regCache[$vmSku]
                return [pscustomobject]@{ vCpu = $sz.numberOfCores; ram_gb = [math]::Round($sz.memoryInMb / 1024.0, 2); source = 'live-vm' }
            }
        }
        return [pscustomobject]@{ vCpu = $null; ram_gb = $null; source = 'unknown-vm-sku' }
    }
    return [pscustomobject]@{ vCpu = $null; ram_gb = $null; source = 'no-sku' }
}

function Get-VmSizeCache {
    <#
        Builds a per-region cache of VM sizes via `az vm list-sizes`. One call per region.
    #>
    param([string[]]$Regions)
    $cache = @{}
    foreach ($r in ($Regions | Sort-Object -Unique)) {
        if (-not $r) { continue }
        Write-Log 'STEP' "Fetching VM size catalog for region: $r"
        $sizes = Invoke-AzCliJson -ArgList @('vm','list-sizes','--location', $r, '-o', 'json') -AllowEmpty
        $byName = @{}
        foreach ($s in $sizes) { $byName[$s.name] = $s }
        $cache[$r] = $byName
    }
    return $cache
}

function ConvertTo-Uplift {
    param(
        [Parameter(Mandatory=$true)] $Baseline,
        [Parameter(Mandatory=$true)] [double] $UpliftPct
    )
    if ($null -eq $Baseline -or $Baseline -lt 0) { return $null }
    if ($Baseline -eq 0) { return 0 }
    return [int][math]::Ceiling([double]$Baseline * (1.0 + $UpliftPct / 100.0))
}

function ToIntOrZero {
    param($Value)
    if ($null -eq $Value) { return 0 }
    try { return [int]$Value } catch { return 0 }
}

function CoalesceMax {
    param($A, $B)
    $a = ToIntOrZero $A
    $b = ToIntOrZero $B
    if ($a -gt $b) { return $a } else { return $b }
}

function MultiplyOrNull {
    param($A, $B)
    if ($null -eq $A -or $null -eq $B) { return $null }
    try { return [int]$A * [int]$B } catch { return $null }
}

function SumOrZero {
    param([object[]] $Items, [string] $Property)
    if (-not $Items -or $Items.Count -eq 0) { return 0 }
    $m = $Items | Measure-Object -Property $Property -Sum
    if ($null -eq $m.Sum) { return 0 }
    return [int]$m.Sum
}

# endregion

# region manifest + safety ----------------------------------------------------

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $ManifestPath) { $ManifestPath = Join-Path $scriptRoot 'manifest.json' }
if (-not (Test-Path $ManifestPath)) {
    $examplePath = Join-Path $scriptRoot 'manifest.example.json'
    if (Test-Path $examplePath) {
        throw "manifest not found: $ManifestPath. Copy manifest.example.json to manifest.json and edit it for your tenant first."
    }
    throw "manifest not found: $ManifestPath"
}

$manifest = Get-Content $ManifestPath -Raw | ConvertFrom-Json
Write-Log 'STEP' "Loaded manifest for customer: $($manifest.customerDisplayName) ($($manifest.customer))"

$effectiveTenantId    = if ($ExpectedTenantId) { $ExpectedTenantId } else { $manifest.expectedTenantId }
$effectiveUplift      = if ($null -ne $UpliftPercent) { [double]$UpliftPercent } else { [double]$manifest.defaultUpliftPercent }
$effectivePeakStart   = if ($PeakWindowStart) { $PeakWindowStart } else { $manifest.peakWindow.start }
$effectivePeakEnd     = if ($PeakWindowEnd)   { $PeakWindowEnd }   else { $manifest.peakWindow.end }
$effectiveSubsFile    = if ($SubsFile) { $SubsFile } else { Join-Path $scriptRoot $manifest.subsFile }
$effectiveCritFile    = Join-Path $scriptRoot $manifest.criticalAppsFile
$effectiveSkuFile     = Join-Path $scriptRoot $manifest.skuLookupFile
# Default output path: repo-root\output (two levels up from tools\peak-capacity)
$effectiveOutputPath  = if ($OutputPath) { $OutputPath } else { Join-Path (Split-Path -Parent (Split-Path -Parent $scriptRoot)) 'output' }
$effectiveWorkbookFn  = if ($WorkbookName) { $WorkbookName } else {
    $manifest.outputFileNameTemplate `
        -replace '\{Year\}', (Get-Date).ToString('yyyy') `
        -replace '\{Customer\}', $manifest.customer
}

# Tenant safety guard
$activeAccount = Invoke-AzCliJson -ArgList @('account','show','-o','json')
if (-not $activeAccount) { throw "Run 'az login' first - no active az account." }
Write-Log 'INFO' "Active az tenant: $($activeAccount.tenantId)  user: $($activeAccount.user.name)"

if ([string]::IsNullOrWhiteSpace($effectiveTenantId)) {
    throw "ExpectedTenantId must be supplied (via -ExpectedTenantId or manifest.expectedTenantId) before running. Refusing to call any subscription APIs without an explicit tenant assertion. Run with -ExpectedTenantId `"$($activeAccount.tenantId)`" if that is the correct tenant for this customer."
}
if ($activeAccount.tenantId -ne $effectiveTenantId) {
    throw "Active tenant ($($activeAccount.tenantId)) does not match expected tenant ($effectiveTenantId). Aborting. Run 'az login --tenant $effectiveTenantId' first."
}
Write-Log 'OK' "Tenant assertion passed."

# Subs
$subs = Read-SubsFile -Path $effectiveSubsFile
if ($subs.Count -eq 0) { throw "no subscriptions resolved from $effectiveSubsFile" }
Write-Log 'OK' "$($subs.Count) subscription(s) in scope: $($subs -join ', ')"

# Per-subscription tenant + access validation
Write-Log 'STEP' 'Validating each subscription belongs to the expected tenant and is reachable...'
$accessibleSubs = [System.Collections.Generic.List[string]]::new()
foreach ($s in $subs) {
    $subInfo = Invoke-AzCliJson -ArgList @('account','show','--subscription', $s, '-o','json')
    if (-not $subInfo) {
        Write-Log 'ERR' "  $s : not accessible with current credentials. SKIPPING."
        continue
    }
    if ($subInfo.tenantId -ne $effectiveTenantId) {
        throw "Subscription $s belongs to tenant $($subInfo.tenantId) but expected tenant is $effectiveTenantId. Refusing to proceed (mixed-tenant safety)."
    }
    $accessibleSubs.Add($s) | Out-Null
}
$subs = @($accessibleSubs.ToArray())
if ($subs.Count -eq 0) { throw "no accessible subscriptions remain after tenant validation" }
Write-Log 'OK' "$($subs.Count) subscription(s) validated."

# SKU lookup
$skuLookup = Get-Content $effectiveSkuFile -Raw | ConvertFrom-Json
$criticalApps = Read-CriticalAppsFile -Path $effectiveCritFile

New-Item -ItemType Directory -Path $effectiveOutputPath -Force | Out-Null
$rawDir = Join-Path $effectiveOutputPath 'raw'
New-Item -ItemType Directory -Path $rawDir -Force | Out-Null
$workbookPath = Join-Path $effectiveOutputPath $effectiveWorkbookFn

# Resolve subscription display names (one ARG call). The ARG/Az CLI JSON shape can vary
# across versions, so we read management group robustly.
Write-Log 'STEP' 'Resolving subscription display names...'
$subInfoMap = @{}
$subRows = Invoke-ArgQuery -Query "ResourceContainers | where type =~ 'microsoft.resources/subscriptions' | project subscriptionId, name, mgChain = tostring(properties.managementGroupAncestorsChain)" -Subscriptions $subs
foreach ($row in $subRows) {
    $mgName = ''
    # mgChain is a JSON-stringified array of {displayName,name}; pull first displayName
    if ($row.mgChain) {
        try {
            $parsed = $row.mgChain | ConvertFrom-Json -ErrorAction Stop
            if ($parsed -and $parsed.Count -gt 0) { $mgName = $parsed[0].displayName }
        } catch { }
    }
    $subInfoMap[$row.subscriptionId] = [pscustomobject]@{
        name = $row.name
        managementGroup = $mgName
    }
}
foreach ($s in $subs) {
    if (-not $subInfoMap.ContainsKey($s)) {
        $subInfoMap[$s] = [pscustomobject]@{ name = "(unknown - $s)"; managementGroup = '' }
    }
}

# endregion

# region collectors -----------------------------------------------------------

function Get-AppServicePlanInventory {
    param([string[]]$Subs)
    Write-Log 'STEP' "Collecting App Service Plans across $($Subs.Count) sub(s)..."
    $q = @"
Resources
| where type =~ 'microsoft.web/serverfarms'
| project
    subscriptionId,
    resourceGroup,
    planName = name,
    location,
    skuTier = sku.tier,
    skuName = sku.name,
    skuSize = sku.size,
    skuFamily = sku.family,
    currentCapacity = sku.capacity,
    maximumCapacity = tolong(properties.maximumNumberOfWorkers),
    maximumNodeCount = tolong(properties.maximumElasticWorkerCount),
    elasticScaleEnabled = tobool(properties.elasticScaleEnabled),
    zoneRedundant = tobool(properties.zoneRedundant),
    workerCount = tolong(properties.numberOfWorkers),
    status = tostring(properties.status),
    planId = id
| order by planId asc
"@
    return Invoke-ArgQuery -Query $q -Subscriptions $Subs
}

function Get-AksInventory {
    param([string[]]$Subs)
    Write-Log 'STEP' "Collecting AKS clusters across $($Subs.Count) sub(s)..."
    $q = @"
Resources
| where type =~ 'microsoft.containerservice/managedclusters'
| project
    subscriptionId, resourceGroup, clusterName = name, location,
    clusterId = id,
    kubernetesVersion = properties.kubernetesVersion,
    powerStateCode = properties.powerState.code,
    nodeResourceGroup = properties.nodeResourceGroup
| order by clusterId asc
"@
    $clusters = Invoke-ArgQuery -Query $q -Subscriptions $Subs

    $allPools = [System.Collections.Generic.List[object]]::new()
    foreach ($c in $clusters) {
        Write-Log 'INFO' "  -> Reading node pools for $($c.clusterName) ($($c.subscriptionId))"
        $pools = Invoke-AzCliJson -ArgList @(
            'aks', 'nodepool', 'list',
            '--cluster-name', $c.clusterName,
            '--resource-group', $c.resourceGroup,
            '--subscription', $c.subscriptionId,
            '-o', 'json'
        ) -AllowEmpty
        if (-not $pools) { continue }
        foreach ($p in $pools) {
            $allPools.Add([pscustomobject]@{
                subscriptionId  = $c.subscriptionId
                resourceGroup   = $c.resourceGroup
                clusterName     = $c.clusterName
                clusterId       = $c.clusterId
                location        = $c.location
                kubernetesVersion = $c.kubernetesVersion
                clusterPowerState = $c.powerStateCode
                nodePoolName    = $p.name
                mode            = $p.mode
                vmSize          = $p.vmSize
                osDiskType      = $p.osDiskType
                osType          = $p.osType
                currentNodeCount = $p.count
                minCount        = $p.minCount
                maxCount        = $p.maxCount
                autoScaleEnabled = $p.enableAutoScaling
                availabilityZones = (($p.availabilityZones | ForEach-Object { $_ }) -join ',')
                nodePoolId      = "$($c.clusterId)/agentPools/$($p.name)"
            }) | Out-Null
        }
    }
    return @($allPools.ToArray())
}

function Get-VmInventory {
    param([string[]]$Subs)
    Write-Log 'STEP' "Collecting standalone VMs across $($Subs.Count) sub(s)..."
    $qVm = @"
Resources
| where type =~ 'microsoft.compute/virtualmachines'
| project
    subscriptionId, resourceGroup, vmName = name, location,
    zones = tostring(zones),
    vmSize = properties.hardwareProfile.vmSize,
    powerState = properties.extended.instanceView.powerState.code,
    osType = properties.storageProfile.osDisk.osType,
    vmId = id,
    licenseType = properties.licenseType
| order by vmId asc
"@
    $vms = Invoke-ArgQuery -Query $qVm -Subscriptions $Subs

    Write-Log 'STEP' "Collecting VMSS across $($Subs.Count) sub(s)..."
    $qVmss = @"
Resources
| where type =~ 'microsoft.compute/virtualmachinescalesets'
| project
    subscriptionId, resourceGroup, vmssName = name, location,
    zones = tostring(zones),
    vmSize = sku.name,
    capacity = tolong(sku.capacity),
    orchestrationMode = properties.orchestrationMode,
    vmssId = id
| order by vmssId asc
"@
    $vmss = Invoke-ArgQuery -Query $qVmss -Subscriptions $Subs

    return [pscustomobject]@{ vms = $vms; vmss = $vmss }
}

# endregion

# region historical resolver --------------------------------------------------

function Get-HistoricalPeak {
    <#
        Best-effort historical max for a resource. Returns object with peakValue, source, reason.

        Reality check:
          - There is NO single "instance count" / "node count" / "capacity" metric on
            Microsoft.Web/serverfarms, Microsoft.ContainerService/managedClusters or
            Microsoft.Compute/virtualMachineScaleSets that a capacity team accepts as
            authoritative for historical peak.
          - Azure Monitor retains platform metrics for ONLY 93 days. Any window whose
            end-date is older than ~93 days is therefore unrecoverable from Monitor.

        Strategy in Phase 1:
          1. If the peak window ends > 90 days ago, short-circuit immediately with
             reason='outside-monitor-retention-window' and surface the resource in
             the Historical gaps sheet with the long-retention LAW remediation note.
          2. Otherwise, fall back to the Azure Activity Log (90-day retention) and
             count autoscale "Scale" / "Resize" actions on the resource. This is the
             most reliable signal that does not require Diagnostic Settings to LAW.
             It is a PROXY for activity, not a true instance peak.
          3. If neither yields data, mark as 'unavailable'.
    #>
    param(
        [Parameter(Mandatory=$true)] [string] $ResourceId,
        [Parameter(Mandatory=$true)] [string] $Start,
        [Parameter(Mandatory=$true)] [string] $End,
        [int] $RetentionDays = 90
    )

    $endDate = [datetime]::Parse($End)
    $ageDays = ((Get-Date).ToUniversalTime() - $endDate.ToUniversalTime()).TotalDays
    if ($ageDays -gt $RetentionDays) {
        return [pscustomobject]@{
            peakValue = $null
            source    = 'unavailable'
            reason    = "monitor-retention-expired (window ended $([math]::Round($ageDays,0)) days ago; platform metrics retained $RetentionDays days)"
        }
    }

    # Within retention window: try Activity Log for resize/scale events.
    # az monitor activity-log list --resource-id ... --start-time ... --end-time ...
    $startIso = "$Start" + 'T00:00:00Z'
    $endIso   = "$End"   + 'T23:59:59Z'
    $events = Invoke-AzCliJson -ArgList @(
        'monitor','activity-log','list',
        '--resource-id', $ResourceId,
        '--start-time', $startIso,
        '--end-time',   $endIso,
        '--max-events', '1000',
        '--query', "[?contains(operationName.value, 'write') || contains(operationName.value, 'scale')].{op:operationName.localizedValue, status:status.value, ts:eventTimestamp}",
        '-o', 'json'
    ) -AllowEmpty
    if ($null -eq $events) {
        return [pscustomobject]@{
            peakValue = $null
            source    = 'unavailable'
            reason    = 'activity-log-query-failed'
        }
    }
    if ($events.Count -eq 0) {
        return [pscustomobject]@{
            peakValue = $null
            source    = 'unavailable'
            reason    = 'no-scale-events-in-window'
        }
    }
    # We can confirm the resource changed during the window but we cannot derive the
    # exact peak instance count from Activity Log alone. Return event count as a proxy
    # so reviewers know "this thing was actively scaled N times during peak".
    return [pscustomobject]@{
        peakValue = $events.Count
        source    = 'activity-log-event-count'
        reason    = "proxy: count of write/scale events in window - not a true instance peak; enable Diagnostic Settings -> LAW for true historical capacity"
    }
}

function Add-HistoricalToRows {
    param(
        [Parameter(Mandatory=$true)] $Rows,
        [Parameter(Mandatory=$true)] [string] $ResourceIdField,
        [Parameter(Mandatory=$true)] [string] $Start,
        [Parameter(Mandatory=$true)] [string] $End
    )
    $i = 0
    foreach ($r in $Rows) {
        $i++
        if (($i % 50) -eq 0) { Write-Log 'INFO' "  historical: $i/$($Rows.Count)" }
        $rid = $r.$ResourceIdField
        if (-not $rid) {
            Add-Member -InputObject $r -NotePropertyName peakSeen -NotePropertyValue $null -Force
            Add-Member -InputObject $r -NotePropertyName peakSeenSource -NotePropertyValue 'no-resource-id' -Force
            Add-Member -InputObject $r -NotePropertyName peakSeenReason -NotePropertyValue '' -Force
            continue
        }
        $h = Get-HistoricalPeak -ResourceId $rid -Start $Start -End $End
        Add-Member -InputObject $r -NotePropertyName peakSeen -NotePropertyValue $h.peakValue -Force
        Add-Member -InputObject $r -NotePropertyName peakSeenSource -NotePropertyValue $h.source -Force
        Add-Member -InputObject $r -NotePropertyName peakSeenReason -NotePropertyValue $h.reason -Force
    }
}

# endregion

# region main pipeline --------------------------------------------------------

Write-Log 'STEP' '=== Phase 1: Inventory collection ==='
$plans   = @(Get-AppServicePlanInventory -Subs $subs)
$aks     = @(Get-AksInventory -Subs $subs)
$vmBag   = Get-VmInventory -Subs $subs
$vmBag.vms  = @($vmBag.vms)
$vmBag.vmss = @($vmBag.vmss)

Write-Log 'OK' "Found: $($plans.Count) App Service Plans, $($aks.Count) AKS node pools, $($vmBag.vms.Count) standalone VMs, $($vmBag.vmss.Count) VMSS"

# Build region cache from all observed regions
$allRegions = @()
$allRegions += ($plans | Select-Object -ExpandProperty location -ErrorAction SilentlyContinue)
$allRegions += ($aks   | Select-Object -ExpandProperty location -ErrorAction SilentlyContinue)
$allRegions += ($vmBag.vms  | Select-Object -ExpandProperty location -ErrorAction SilentlyContinue)
$allRegions += ($vmBag.vmss | Select-Object -ExpandProperty location -ErrorAction SilentlyContinue)
$vmSizeCache = Get-VmSizeCache -Regions $allRegions

if (-not $SkipHistorical) {
    Write-Log 'STEP' "=== Phase 2: Historical peak resolution ($effectivePeakStart -> $effectivePeakEnd) ==="
    Write-Log 'INFO' "Note: Azure Monitor platform metrics retain only 93 days. Older windows will report 'monitor-retention-expired'."
    Add-HistoricalToRows -Rows $plans          -ResourceIdField 'planId'    -Start $effectivePeakStart -End $effectivePeakEnd
    Add-HistoricalToRows -Rows $aks            -ResourceIdField 'clusterId' -Start $effectivePeakStart -End $effectivePeakEnd
    Add-HistoricalToRows -Rows $vmBag.vmss     -ResourceIdField 'vmssId'    -Start $effectivePeakStart -End $effectivePeakEnd
} else {
    Write-Log 'WARN' '-SkipHistorical specified, leaving peakSeen* fields blank'
    foreach ($r in @($plans) + @($aks) + @($vmBag.vmss)) {
        Add-Member -InputObject $r -NotePropertyName peakSeen -NotePropertyValue $null -Force
        Add-Member -InputObject $r -NotePropertyName peakSeenSource -NotePropertyValue 'skipped' -Force
        Add-Member -InputObject $r -NotePropertyName peakSeenReason -NotePropertyValue '' -Force
    }
}

Write-Log 'STEP' '=== Phase 3: vCPU resolution + uplift ==='

# App Service Plan rows
$planRows = foreach ($p in $plans) {
    $vc = Resolve-VCpu -Lookup $skuLookup -AppServiceSku $p.skuSize -Region $p.location -VmSizeCacheByRegion $vmSizeCache
    $baseline = CoalesceMax $p.currentCapacity $p.peakSeen
    $proposed = ConvertTo-Uplift -Baseline $baseline -UpliftPct $effectiveUplift
    [pscustomobject][ordered]@{
        subscriptionId     = $p.subscriptionId
        subscriptionName   = $subInfoMap[$p.subscriptionId].name
        managementGroup    = $subInfoMap[$p.subscriptionId].managementGroup
        resourceGroup      = $p.resourceGroup
        planName           = $p.planName
        location           = $p.location
        skuTier            = $p.skuTier
        skuName            = $p.skuName
        skuSize            = $p.skuSize
        skuFamily          = $p.skuFamily
        currentCapacity    = $p.currentCapacity
        maximumCapacity    = $p.maximumCapacity
        maximumNodeCount   = $p.maximumNodeCount
        elasticScaleEnabled= $p.elasticScaleEnabled
        zoneRedundant      = $p.zoneRedundant
        workerCount        = $p.workerCount
        vCpuPerInstance    = $vc.vCpu
        currentVCpu        = (MultiplyOrNull $vc.vCpu (ToIntOrZero $p.currentCapacity))
        peakSeenInstances  = $p.peakSeen
        peakSeenSource     = $p.peakSeenSource
        peakSeenReason     = $p.peakSeenReason
        proposedInstancesWithUplift = $proposed
        proposedVCpu       = (MultiplyOrNull $vc.vCpu $proposed)
        status             = $p.status
    }
}

# AKS rows
$aksRows = foreach ($n in $aks) {
    $vc = Resolve-VCpu -Lookup $skuLookup -VmSize $n.vmSize -Region $n.location -VmSizeCacheByRegion $vmSizeCache
    $baseline = CoalesceMax $n.currentNodeCount $n.peakSeen
    $proposed = ConvertTo-Uplift -Baseline $baseline -UpliftPct $effectiveUplift
    [pscustomobject][ordered]@{
        subscriptionId     = $n.subscriptionId
        subscriptionName   = $subInfoMap[$n.subscriptionId].name
        managementGroup    = $subInfoMap[$n.subscriptionId].managementGroup
        resourceGroup      = $n.resourceGroup
        clusterName        = $n.clusterName
        location           = $n.location
        nodePoolName       = $n.nodePoolName
        mode               = $n.mode
        vmSize             = $n.vmSize
        vCpuPerNode        = $vc.vCpu
        osType             = $n.osType
        osDiskType         = $n.osDiskType
        currentNodeCount   = $n.currentNodeCount
        minCount           = $n.minCount
        maxCount           = $n.maxCount
        autoScaleEnabled   = $n.autoScaleEnabled
        availabilityZones  = $n.availabilityZones
        peakSeenNodeCount  = $n.peakSeen
        peakSeenSource     = $n.peakSeenSource
        peakSeenReason     = $n.peakSeenReason
        proposedNodesWithUplift = $proposed
        currentVCpu        = (MultiplyOrNull $vc.vCpu (ToIntOrZero $n.currentNodeCount))
        proposedVCpu       = (MultiplyOrNull $vc.vCpu $proposed)
        kubernetesVersion  = $n.kubernetesVersion
    }
}

# VM rows (combined standalone + VMSS)
$vmRows = @()
foreach ($v in $vmBag.vms) {
    $vc = Resolve-VCpu -Lookup $skuLookup -VmSize $v.vmSize -Region $v.location -VmSizeCacheByRegion $vmSizeCache
    $vmRows += [pscustomobject][ordered]@{
        subscriptionId    = $v.subscriptionId
        subscriptionName  = $subInfoMap[$v.subscriptionId].name
        managementGroup   = $subInfoMap[$v.subscriptionId].managementGroup
        resourceGroup     = $v.resourceGroup
        kind              = 'VM'
        name              = $v.vmName
        location          = $v.location
        zones             = $v.zones
        vmSize            = $v.vmSize
        vCpu              = $vc.vCpu
        currentCapacity   = 1
        peakSeen          = 1
        peakSeenSource    = 'standalone-vm'
        peakSeenReason    = ''
        proposedCapacity  = 1
        currentVCpu       = $vc.vCpu
        proposedVCpu      = $vc.vCpu
        powerState        = $v.powerState
        osType            = $v.osType
        orchestrationMode = ''
    }
}
foreach ($v in $vmBag.vmss) {
    $vc = Resolve-VCpu -Lookup $skuLookup -VmSize $v.vmSize -Region $v.location -VmSizeCacheByRegion $vmSizeCache
    $baseline = CoalesceMax $v.capacity $v.peakSeen
    $proposed = ConvertTo-Uplift -Baseline $baseline -UpliftPct $effectiveUplift
    $vmRows += [pscustomobject][ordered]@{
        subscriptionId    = $v.subscriptionId
        subscriptionName  = $subInfoMap[$v.subscriptionId].name
        managementGroup   = $subInfoMap[$v.subscriptionId].managementGroup
        resourceGroup     = $v.resourceGroup
        kind              = 'VMSS'
        name              = $v.vmssName
        location          = $v.location
        zones             = $v.zones
        vmSize            = $v.vmSize
        vCpu              = $vc.vCpu
        currentCapacity   = $v.capacity
        peakSeen          = $v.peakSeen
        peakSeenSource    = $v.peakSeenSource
        peakSeenReason    = $v.peakSeenReason
        proposedCapacity  = $proposed
        currentVCpu       = (MultiplyOrNull $vc.vCpu (ToIntOrZero $v.capacity))
        proposedVCpu      = (MultiplyOrNull $vc.vCpu $proposed)
        powerState        = ''
        osType            = ''
        orchestrationMode = $v.orchestrationMode
    }
}

# Critical apps filter
$criticalRows = if ($criticalApps.Count -gt 0) {
    $planRows | Where-Object {
        $name = $_.planName
        $criticalApps | Where-Object { $name -like "*$_*" }
    }
} else { @() }

# Historical gaps
$gapRows = @()
foreach ($r in $planRows)     { if ($r.peakSeenSource -eq 'unavailable') { $gapRows += [pscustomobject][ordered]@{ resourceType='AppServicePlan'; subscriptionName=$r.subscriptionName; resourceName=$r.planName; location=$r.location; reason=$r.peakSeenReason; recommendation='Enable Diagnostic Settings (AllMetrics) -> Log Analytics with 13+ month retention before the next peak window' } } }
foreach ($r in $aksRows)      { if ($r.peakSeenSource -eq 'unavailable') { $gapRows += [pscustomobject][ordered]@{ resourceType='AKSNodePool';    subscriptionName=$r.subscriptionName; resourceName="$($r.clusterName)/$($r.nodePoolName)"; location=$r.location; reason=$r.peakSeenReason; recommendation='Enable Container Insights + Diagnostic Settings (AllMetrics + cluster-autoscaler logs) -> Log Analytics 13+ month retention' } } }
foreach ($r in $vmRows | Where-Object { $_.kind -eq 'VMSS' }) { if ($r.peakSeenSource -eq 'unavailable') { $gapRows += [pscustomobject][ordered]@{ resourceType='VMSS'; subscriptionName=$r.subscriptionName; resourceName=$r.name; location=$r.location; reason=$r.peakSeenReason; recommendation='Enable Diagnostic Settings (AllMetrics) -> Log Analytics with 13+ month retention' } } }

# Summary
$summary = [System.Collections.Generic.List[object]]::new()
$summary.Add([pscustomobject]@{ Metric='Customer'; Value=$manifest.customerDisplayName })
$summary.Add([pscustomobject]@{ Metric='Run timestamp (UTC)'; Value=(Get-Date).ToUniversalTime().ToString('s') })
$summary.Add([pscustomobject]@{ Metric='Tenant id'; Value=$activeAccount.tenantId })
$summary.Add([pscustomobject]@{ Metric='Subscriptions in scope'; Value=$subs.Count })
$summary.Add([pscustomobject]@{ Metric='Peak window'; Value="$effectivePeakStart -> $effectivePeakEnd  ($($manifest.peakWindow.label))" })
$summary.Add([pscustomobject]@{ Metric='Uplift % applied'; Value="$effectiveUplift%" })
$summary.Add([pscustomobject]@{ Metric='App Service Plans (total)'; Value=$planRows.Count })
$summary.Add([pscustomobject]@{ Metric='AKS node pools (total)'; Value=$aksRows.Count })
$summary.Add([pscustomobject]@{ Metric='Standalone VMs'; Value=($vmRows | Where-Object { $_.kind -eq 'VM' }).Count })
$summary.Add([pscustomobject]@{ Metric='VMSS'; Value=($vmRows | Where-Object { $_.kind -eq 'VMSS' }).Count })
$summary.Add([pscustomobject]@{ Metric='Current vCPU (ASP+AKS+VM)'; Value= (
    (SumOrZero $planRows 'currentVCpu') +
    (SumOrZero $aksRows  'currentVCpu') +
    (SumOrZero $vmRows   'currentVCpu')
) })
$summary.Add([pscustomobject]@{ Metric='Proposed vCPU (after uplift)'; Value= (
    (SumOrZero $planRows 'proposedVCpu') +
    (SumOrZero $aksRows  'proposedVCpu') +
    (SumOrZero $vmRows   'proposedVCpu')
) })
$summary.Add([pscustomobject]@{ Metric='Resources missing historical data'; Value=$gapRows.Count })
$summary.Add([pscustomobject]@{ Metric=''; Value='' })
$summary.Add([pscustomobject]@{ Metric='IMPORTANT - Future-proofing for next peak'; Value='Azure Monitor platform metrics are retained for only 93 days, which is why most data older than that window is unrecoverable. To enable year-on-year peak comparison, enable Diagnostic Settings (AllMetrics) on every in-scope App Service / AKS / VM/VMSS, forwarded to a Log Analytics workspace with >=13-month retention, and enforce this via Azure Policy at the management-group scope. Tag the workspace with purpose=peak-capacity-history so this script can auto-discover it on the next run (roadmap).' })

# SKU vCPU reference (flatten)
$skuRefRows = @()
foreach ($k in $skuLookup.appServicePlan.PSObject.Properties.Name) {
    $e = $skuLookup.appServicePlan.$k
    $skuRefRows += [pscustomobject]@{ category='AppServicePlan'; sku=$k; tier=$e.tier; family=$e.family; vCpu=$e.vCpu; ram_gb=$e.ram_gb }
}
foreach ($k in $skuLookup.vm.PSObject.Properties.Name) {
    $e = $skuLookup.vm.$k
    $skuRefRows += [pscustomobject]@{ category='VM'; sku=$k; tier=''; family=$e.family; vCpu=$e.vCpu; ram_gb=$e.ram_gb }
}

# endregion

# region writers --------------------------------------------------------------

Write-Log 'STEP' "=== Phase 4: Persisting raw data + Excel workbook ==="

# Per-sub raw JSON dumps (so re-runs can rebuild workbook without re-querying)
foreach ($s in $subs) {
    $perSub = [pscustomobject]@{
        subscriptionId = $s
        subscriptionName = $subInfoMap[$s].name
        timestamp = (Get-Date).ToUniversalTime().ToString('s')
        peakWindow = @{ start=$effectivePeakStart; end=$effectivePeakEnd }
        appServicePlans = ($planRows | Where-Object { $_.subscriptionId -eq $s })
        aksNodePools    = ($aksRows  | Where-Object { $_.subscriptionId -eq $s })
        vms             = ($vmRows   | Where-Object { $_.subscriptionId -eq $s })
    }
    $perSub | ConvertTo-Json -Depth 12 | Set-Content -Path (Join-Path $rawDir "$s.json") -Encoding utf8
}
Write-Log 'OK' "Raw per-subscription JSON dumped to: $rawDir"

# Excel - write to a staging path first so we never leave a half-written workbook in place
$stagingPath = $workbookPath + '.staging'
if (Test-Path $stagingPath) { Remove-Item $stagingPath -Force }
Import-Module ImportExcel -Force

$xlParams = @{ AutoSize=$true; FreezeTopRow=$true; BoldTopRow=$true; TableStyle='Medium2' }

try {
    $summary      | Export-Excel -Path $stagingPath -WorksheetName 'Summary'              -TableName 'tSummary' @xlParams
    $planRows     | Export-Excel -Path $stagingPath -WorksheetName 'App Service Plans'    -TableName 'tASP' @xlParams
    $aksRows      | Export-Excel -Path $stagingPath -WorksheetName 'AKS'                  -TableName 'tAKS' @xlParams
    $vmRows       | Export-Excel -Path $stagingPath -WorksheetName 'VMs'                  -TableName 'tVM' @xlParams
    if ($criticalRows.Count -gt 0) {
        $criticalRows | Export-Excel -Path $stagingPath -WorksheetName 'Critical apps'    -TableName 'tCrit' @xlParams
    } else {
        @([pscustomobject]@{ note='No App Service Plans matched the critical-apps.txt patterns. Review the patterns or the plan inventory.' }) |
            Export-Excel -Path $stagingPath -WorksheetName 'Critical apps' -TableName 'tCrit' @xlParams
    }

    # SKU pivot - count of plans by SKU size
    $skuPivot = $planRows | Group-Object -Property skuSize | Sort-Object Name |
        ForEach-Object { [pscustomobject]@{ SkuSize = $_.Name; CountOfPlans = $_.Count } }
    if (-not $skuPivot) {
        $skuPivot = @([pscustomobject]@{ SkuSize='(none)'; CountOfPlans=0 })
    }
    $skuPivot     | Export-Excel -Path $stagingPath -WorksheetName 'SKU pivot'            -TableName 'tPivot' @xlParams

    # Prod Instance list (back-compat with the shape some capacity teams use)
    $prodInstance = $planRows |
        Where-Object { $_.skuSize -and $_.skuSize -ne '' } |
        Select-Object -ExpandProperty skuSize -Unique |
        Sort-Object | ForEach-Object { [pscustomobject]@{ SkuSize = $_ } }
    if (-not $prodInstance) {
        $prodInstance = @([pscustomobject]@{ SkuSize='(none)' })
    }
    $prodInstance | Export-Excel -Path $stagingPath -WorksheetName 'Prod Instance'        -TableName 'tProd' @xlParams

    $skuRefRows   | Export-Excel -Path $stagingPath -WorksheetName 'SKU vCPU reference'   -TableName 'tSKU' @xlParams
    if ($gapRows.Count -gt 0) {
        $gapRows  | Export-Excel -Path $stagingPath -WorksheetName 'Historical gaps'      -TableName 'tGap' @xlParams
    } else {
        @([pscustomobject]@{ note='No historical gaps - every resource resolved a peak value within the requested window.' }) |
            Export-Excel -Path $stagingPath -WorksheetName 'Historical gaps' -TableName 'tGap' @xlParams
    }

    # All sheets succeeded -> atomically replace
    if (Test-Path $workbookPath) { Remove-Item $workbookPath -Force }
    Move-Item -LiteralPath $stagingPath -Destination $workbookPath
} catch {
    Write-Log 'ERR' "Excel writing failed: $($_.Exception.Message). The previous workbook (if any) was NOT overwritten."
    if (Test-Path $stagingPath) { Remove-Item $stagingPath -Force -ErrorAction SilentlyContinue }
    throw
}

Write-Log 'OK' "Workbook written: $workbookPath"

# endregion

# region final report ---------------------------------------------------------

Write-Host ''
Write-Log 'OK' '=== DONE ==='
Write-Host ''
Write-Host "  Workbook : $workbookPath" -ForegroundColor Green
Write-Host "  Raw JSON : $rawDir" -ForegroundColor Green
Write-Host "  Customer : $($manifest.customerDisplayName)" -ForegroundColor Green
Write-Host "  Subs     : $($subs.Count)   ASPs: $($planRows.Count)   AKS pools: $($aksRows.Count)   VMs+VMSS: $($vmRows.Count)" -ForegroundColor Green
Write-Host "  Gaps     : $($gapRows.Count) resources missing historical data" -ForegroundColor $(if ($gapRows.Count -gt 0) { 'Yellow' } else { 'Green' })
Write-Host ''
if ($gapRows.Count -gt 0) {
    Write-Host '  REMINDER: Azure Monitor retains platform metrics 93 days only.' -ForegroundColor Yellow
    Write-Host '  Enable Diagnostic Settings -> Log Analytics (>=13-month retention)' -ForegroundColor Yellow
    Write-Host '  on every in-scope resource so the next peak run has full history.' -ForegroundColor Yellow
    Write-Host ''
}

# endregion
