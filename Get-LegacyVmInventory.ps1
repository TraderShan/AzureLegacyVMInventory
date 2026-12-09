<#
.SYNOPSIS
    Takes a CSV of subscriptions, regions and v1/v2/v3 VM families and queries
    Azure to find every VM (and, optionally, scale set) that matches, returning the exact SKU for
    each one, such as Standard_DS5_v2. It produces two CSV files: a per-VM inventory with location,
    zone, family, SKU and power state, and a summary showing which SKUs and VMs are running today in
    each scope from the input file.

.DESCRIPTION
    - Reads subscription IDs (and the region / family scope) from a CSV such as
      field-account-exposure.csv, or from -SubscriptionId.
    - Queries Azure Resource Graph once per batch of subscriptions (fast, no per-VM calls).
    - Classifies each VM size into one of 20 affected families:
        v1: B, D, Ds, F, Fs, G, Gs, Ls, NP, HC   (B = the original B-series, also called Bv1)
        v2: Av2, Amv2, Dv2, Dsv2, Fsv2, Lsv2
        v3: Dv3, Dsv3, Ev3, Esv3
    - Reports each VM's availability zone as Azure shows it (the zone seen in the portal).
    - Writes two CSVs:
        1) <OutputPath>             one row per VM with its full SKU
        2) <OutputPath>_ByScope     each subscription/region/family from the CSV + the VMs/SKUs
                                    found there today

.REQUIREMENTS
    PowerShell 5.1 or 7+, modules Az.Accounts and Az.ResourceGraph
        Install-Module Az.Accounts, Az.ResourceGraph -Scope CurrentUser
    Reader access on the target subscriptions.

.EXAMPLE
    Connect-AzAccount
    .\Get-LegacyVmInventory.ps1 -InputCsv .\field-account-exposure.csv

.EXAMPLE
    # Only VMs that line up with a row in the CSV (same subscription + region + family)
    .\Get-LegacyVmInventory.ps1 -InputCsv .\field-account-exposure.csv -OnlyCsvScope -IncludeScaleSets

.EXAMPLE
    # No CSV: explicit subscriptions, all v1/v2/v3 families known to the script
    .\Get-LegacyVmInventory.ps1 -SubscriptionId 'sub-guid-1','sub-guid-2' -Generation V1,V2,V3
#>
[CmdletBinding()]
param(
    # CSV with columns: Subscription, Region, Legacy, SKU (family)
    # (Customer and TPID optional). Extra columns are ignored.
    [string]   $InputCsv,

    # Use instead of (or in addition to) the CSV
    [string[]] $SubscriptionId,

    # Restrict to these families (e.g. Dsv2,Fsv2). Default: every affected family in $FamilyMap
    # (v1: B, D, Ds, F, Fs, G, Gs, Ls, NP, HC; v2: Av2, Amv2, Dv2, Dsv2, Fsv2, Lsv2;
    #  v3: Dv3, Dsv3, Ev3, Esv3), searched across every subscription in scope.
    [string[]] $Family,

    # Restrict to these generations
    [ValidateSet('V1','V2','V3')]
    [string[]] $Generation = @('V1','V2','V3'),

    # Also report Uniform VM Scale Sets (incl. AKS node pools) whose SKU is in scope
    [switch]   $IncludeScaleSets,

    # Keep only VMs that match a CSV row on subscription + region + family
    [switch]   $OnlyCsvScope,

    # Where to write the per-VM CSV. The scope summary is written beside it with "_ByScope" added
    # to the name. Default: the current folder, with a date/time stamp so runs never overwrite.
    [string]   $OutputPath = (Join-Path (Get-Location) ("LegacyVmInventory_{0:yyyyMMdd_HHmm}.csv" -f (Get-Date)))
)

# Stop on the first error instead of continuing with partial data.
$ErrorActionPreference = 'Stop'

# =============================================================================================
# SECTION 1 - FAMILY DEFINITIONS
# Each affected family is defined once here: its generation (V1/V2/V3) and a regular expression
# that recognises its VM size names. Every other part of the script reads from this table, so
# adding or removing a family is a one-line change.
#   - Patterns are matched against the lower-case VM size (e.g. "standard_ds5_v2").
#   - ^ and $ anchor the whole name, so newer versions (e.g. _v4, _v5) are never caught.
#   - \d+ is the size number; (-\d+)? allows constrained-core sizes such as DS13-4_v2;
#     i? allows isolated sizes such as E64i_v3; (_promo)? allows legacy promo sizes.
#   - Each pattern is written so a size can only ever match one family.
# =============================================================================================

#region ---- Family map (lower-case regex against the VM size) -----------------------------
# Add rows here to cover more families. Order matters only for readability; patterns are exclusive.
$FamilyMap = [ordered]@{
    # ---- v1 ----
    'B'    = @{ Gen = 'V1'; Regex = '^standard_b\d+(ls|s|ms)$' }                      # Standard_B1ls, B1s, B2ms (B-series v1; Bv2 sizes end in _v2 and are excluded)
    'D'    = @{ Gen = 'V1'; Regex = '^standard_d\d+$' }                               # Standard_D4, D13
    'Ds'   = @{ Gen = 'V1'; Regex = '^standard_ds\d+$' }                              # Standard_DS3
    'F'    = @{ Gen = 'V1'; Regex = '^standard_f\d+$' }                               # Standard_F8
    'Fs'   = @{ Gen = 'V1'; Regex = '^standard_f\d+s$' }                              # Standard_F8s
    'G'    = @{ Gen = 'V1'; Regex = '^standard_g\d+$' }                               # Standard_G3
    'Gs'   = @{ Gen = 'V1'; Regex = '^standard_gs\d+(-\d+)?$' }                       # Standard_GS4, GS4-8
    'Ls'   = @{ Gen = 'V1'; Regex = '^standard_l\d+s$' }                              # Standard_L8s
    'NP'   = @{ Gen = 'V1'; Regex = '^standard_np\d+s$' }                             # Standard_NP10s
    'HC'   = @{ Gen = 'V1'; Regex = '^standard_hc\d+(-\d+)?rs$' }                     # Standard_HC44rs, HC44-16rs
    # ---- v2 ----
    'Av2'  = @{ Gen = 'V2'; Regex = '^standard_a\d+_v2$' }                            # Standard_A4_v2
    'Amv2' = @{ Gen = 'V2'; Regex = '^standard_a\d+m_v2$' }                           # Standard_A4m_v2
    'Dv2'  = @{ Gen = 'V2'; Regex = '^standard_d\d+i?_v2(_promo)?$' }                 # Standard_D3_v2, D15i_v2
    'Dsv2' = @{ Gen = 'V2'; Regex = '^standard_ds\d+(-\d+)?i?_v2(_promo)?$' }         # Standard_DS5_v2, DS13-4_v2
    'Fsv2' = @{ Gen = 'V2'; Regex = '^standard_f\d+s_v2$' }                           # Standard_F16s_v2
    'Lsv2' = @{ Gen = 'V2'; Regex = '^standard_l\d+s_v2$' }                           # Standard_L16s_v2
    # ---- v3 ----
    'Dv3'  = @{ Gen = 'V3'; Regex = '^standard_d\d+_v3$' }                            # Standard_D8_v3
    'Dsv3' = @{ Gen = 'V3'; Regex = '^standard_d\d+s_v3$' }                           # Standard_D8s_v3
    'Ev3'  = @{ Gen = 'V3'; Regex = '^standard_e\d+i?_v3$' }                          # Standard_E16_v3, E64i_v3
    'Esv3' = @{ Gen = 'V3'; Regex = '^standard_e\d+(-\d+)?i?s_v3$' }                  # Standard_E16s_v3, E32-8s_v3
}
#endregion

# Alternate names accepted in the CSV SKU column or -Family, mapped to the name used above.
$FamilyAlias = @{ 'bv1' = 'B' }

# =============================================================================================
# SECTION 2 - HELPER FUNCTIONS
# Small converter so CSV region names and Azure location names can be compared like for like.
# =============================================================================================

# Converts a display region name from the CSV to Azure's internal location name.
function ConvertTo-LocationName([string]$Region) { ($Region -replace '\s', '').ToLower() }   # "East US" -> "eastus"
#region ---- Inputs --------------------------------------------------------------------------
# =============================================================================================
# SECTION 3 - READ AND VALIDATE INPUTS
# Loads the CSV (if supplied), works out which subscriptions and families to search, and checks
# the input for problems before any Azure calls are made.
# =============================================================================================

# 3a. Load the CSV and confirm the required columns are present.
$csvRows = @()
if ($InputCsv) {
    $csvRows = @(Import-Csv -Path $InputCsv)
    if (-not $csvRows) { throw "No rows found in $InputCsv" }
    foreach ($col in 'Subscription','Region','Legacy','SKU') {
        if ($csvRows[0].PSObject.Properties.Name -notcontains $col) { throw "Column '$col' not found in $InputCsv" }
    }
}

# 3b. Build the subscription list: CSV subscriptions plus any passed with -SubscriptionId,
#     lower-cased and de-duplicated.
$subs = @($SubscriptionId) + @($csvRows | ForEach-Object { $_.Subscription }) |
        Where-Object { $_ } | ForEach-Object { $_.Trim().ToLower() } | Sort-Object -Unique
if (-not $subs) { throw 'Supply -InputCsv and/or -SubscriptionId.' }

# 3c. Decide which families to search. Default is all families in Section 1. Alternate names
#     (e.g. Bv1 -> B) are converted first. Stop if the CSV or
#     -Family names a family that has no pattern, so nothing is silently skipped.
foreach ($row in $csvRows) { $k = $row.SKU.Trim().ToLower(); if ($FamilyAlias.ContainsKey($k)) { $row.SKU = $FamilyAlias[$k] } }
$Family = @($Family | Where-Object { $_ } | ForEach-Object { $k = $_.Trim().ToLower(); if ($FamilyAlias.ContainsKey($k)) { $FamilyAlias[$k] } else { $_.Trim() } })
if (-not $Family) { $Family = @($FamilyMap.Keys) }
$unknown = @($Family) + @($csvRows | ForEach-Object { $_.SKU.Trim() }) | Sort-Object -Unique |
           Where-Object { $_ -and -not $FamilyMap.Contains($_) }
if ($unknown) { throw "No size pattern defined for family: $($unknown -join ', '). Add it to `$FamilyMap." }
$Family = @($FamilyMap.Keys | Where-Object { $Family -contains $_ })   # canonical names, map order
# 3d. Sanity check: the CSV's Legacy (vintage) value should agree with the family's generation.
#     A mismatch is only a warning; it usually means a typo in the source file.
if ($csvRows) {
    $mismatch = $csvRows | Where-Object { $_.Legacy -and $FamilyMap.Contains($_.SKU.Trim()) -and
                                          $_.Legacy.Trim() -ne $FamilyMap[$_.SKU.Trim()].Gen } |
                Select-Object -ExpandProperty SKU -Unique
    if ($mismatch) { Write-Warning ("Legacy value in the CSV does not match the expected generation for: {0}" -f ($mismatch -join ', ')) }
}
# 3e. Apply the -Generation filter (V1, V2, V3).
$Family = @($Family | Where-Object { $Generation -contains $FamilyMap[$_].Gen })
if (-not $Family) { throw 'No families left after the -Generation filter.' }

Write-Host ("Subscriptions: {0}   Families: {1}" -f $subs.Count, ($Family -join ', ')) -ForegroundColor Cyan

# 3f. Sign in to Azure if there is no active session.
if (-not (Get-AzContext)) { Connect-AzAccount | Out-Null }
#endregion

#region ---- Resource Graph query -----------------------------------------------------------
# =============================================================================================
# SECTION 4 - FIND THE VMs (AZURE RESOURCE GRAPH)
# Azure Resource Graph searches many subscriptions in one query, so the script never has to
# visit VMs one by one. The family patterns from Section 1 are turned into a KQL case()
# expression that labels each VM with its family; anything that matches no pattern is dropped.
# =============================================================================================

# 4a. Build the case() arguments: one "size matches pattern -> family name" pair per family.
#     Backslashes are doubled so the regex survives inside the KQL string.
$caseArgs = ($Family | ForEach-Object { "sizeLc matches regex '{0}', '{1}'" -f $FamilyMap[$_].Regex.Replace('\', '\\'), $_ }) -join ",`n        "

# 4b. Query for individual VMs. Returns size, family, availability zone, power state, OS and (for VMs that
#     belong to a Flexible scale set) the parent scale set name.
$vmQuery = @"
Resources
| where type =~ 'microsoft.compute/virtualmachines'
| extend vmSize = tostring(properties.hardwareProfile.vmSize)
| extend sizeLc = tolower(vmSize)
| extend family = case(
        $caseArgs,
        '')
| where isnotempty(family)
| extend zone        = tostring(zones[0]),
         powerState  = tostring(properties.extended.instanceView.powerState.code),
         osType      = tostring(properties.storageProfile.osDisk.osType),
         parentVmss  = tostring(split(tostring(properties.virtualMachineScaleSet.id), '/')[8]),
         resourceKind = 'VirtualMachine', instanceCount = 1
| project subscriptionId, resourceGroup, name, location, zone, vmSize, family,
          powerState, osType, parentVmss, resourceKind, instanceCount, id
"@

# 4c. Query for scale sets (used only with -IncludeScaleSets). Uniform scale sets, including AKS
#     node pools, do not appear as individual VMs, so they are reported as one row each with
#     the instance count. A scale set can span several zones, so all its zones are listed.
$vmssQuery = @"
Resources
| where type =~ 'microsoft.compute/virtualmachinescalesets'
| extend vmSize = tostring(sku.name)
| extend sizeLc = tolower(vmSize)
| extend family = case(
        $caseArgs,
        '')
| where isnotempty(family)
| extend zone        = strcat_array(zones, ','),
         powerState  = '',
         osType      = tostring(properties.virtualMachineProfile.storageProfile.osDisk.osType),
         parentVmss  = '',
         resourceKind = strcat('ScaleSet-', tostring(properties.orchestrationMode)),
         instanceCount = toint(sku.capacity)
| project subscriptionId, resourceGroup, name, location, zone, vmSize, family,
          powerState, osType, parentVmss, resourceKind, instanceCount, id
"@

# 4d. Runs a Resource Graph query across all subscriptions. Subscriptions are sent in batches of
#     100 (the per-call limit) and results are paged 1,000 rows at a time until none are left.
function Invoke-ArgQuery([string]$Query, [string[]]$Subscriptions) {
    $out = New-Object System.Collections.Generic.List[object]
    $batchSize = 100
    for ($i = 0; $i -lt $Subscriptions.Count; $i += $batchSize) {
        $batch = $Subscriptions[$i..([Math]::Min($i + $batchSize, $Subscriptions.Count) - 1)]
        $skip = $null
        do {
            $p = @{ Query = $Query; Subscription = $batch; First = 1000 }
            if ($skip) { $p.SkipToken = $skip }
            $page = Search-AzGraph @p
            if ($page) { $page | ForEach-Object { $out.Add($_) } }
            $skip = $page.SkipToken
        } while ($skip)
    }
    return $out
}

# 4e. Run the queries.
Write-Host 'Querying Azure Resource Graph...' -ForegroundColor Cyan
$results = @(Invoke-ArgQuery -Query $vmQuery -Subscriptions $subs)
if ($IncludeScaleSets) { $results += @(Invoke-ArgQuery -Query $vmssQuery -Subscriptions $subs) }

# 4f. Look up subscription display names for the output. Any subscription that does not come back
#     is one the signed-in account cannot see; warn so the results are not mistaken as complete.
$subNames = @{}
Invoke-ArgQuery -Query "ResourceContainers | where type =~ 'microsoft.resources/subscriptions' | project subscriptionId, name" -Subscriptions $subs |
    ForEach-Object { $subNames[$_.subscriptionId.ToLower()] = $_.name }

$missing = $subs | Where-Object { -not $subNames.ContainsKey($_) }
if ($missing) { Write-Warning ("No access / not found ({0}): {1}" -f $missing.Count, ($missing -join ', ')) }
#endregion

#region ---- Shape output & match to CSV -----------------------------------------------------
# =============================================================================================
# SECTION 5 - BUILD THE PER-VM INVENTORY (OUTPUT FILE 1)
# Turns each Resource Graph result into one tidy output row and flags whether it falls inside a
# scope listed in the CSV. A "scope" is the combination subscription + region + family, and the
# same key format is used everywhere so CSV rows and VMs can be compared directly.
# =============================================================================================

# 5a. Index every CSV scope for fast lookup.
$csvKeys = @{}
foreach ($row in $csvRows) {
    $k = '{0}|{1}|{2}' -f $row.Subscription.Trim().ToLower(), (ConvertTo-LocationName $row.Region),
                         $row.SKU.Trim().ToLower()
    $csvKeys[$k] = $true
}

# 5b. Build one output row per VM / scale set.
$inventory = foreach ($v in $results) {
    $sub = $v.subscriptionId.ToLower()
    $key = '{0}|{1}|{2}' -f $sub, $v.location, $v.family.ToLower()

    [pscustomobject]@{
        SubscriptionId   = $sub
        SubscriptionName = $subNames[$sub]
        ResourceGroup    = $v.resourceGroup
        Name             = $v.name
        ResourceKind     = $v.resourceKind
        InstanceCount    = $v.instanceCount
        ParentScaleSet   = $v.parentVmss
        Location         = $v.location
        Zone             = $v.zone                 # availability zone as shown in the portal (blank = none)
        Generation       = $FamilyMap[$v.family].Gen
        Family           = $v.family
        VmSize           = $v.vmSize               # the full SKU, e.g. Standard_DS5_v2
        PowerState       = ($v.powerState -replace '^PowerState/', '')
        OsType           = $v.osType
        MatchesCsvRow    = $(if ($csvRows) { [bool]$csvKeys[$key] } else { $null })
        ResourceId       = $v.id
    }
}
$inventory = @($inventory)

# 5c. With -OnlyCsvScope, keep only VMs inside a CSV scope; otherwise keep everything found.
if ($OnlyCsvScope -and $csvRows) { $inventory = @($inventory | Where-Object MatchesCsvRow) }

# 5d. Write output file 1, sorted so related VMs sit together.
$inventory | Sort-Object SubscriptionId, Location, Family, VmSize, Name |
    Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
Write-Host ("VM inventory  : {0} rows -> {1}" -f $inventory.Count, $OutputPath) -ForegroundColor Green

# =============================================================================================
# SECTION 6 - BUILD THE SCOPE SUMMARY (OUTPUT FILE 2, only when a CSV is supplied)
# For each unique subscription + region + family in the CSV, list how many matching VMs exist
# today, which exact SKUs they use (e.g. "Standard_DS5_v2 x3"), which zones they sit in and their
# names. Only the
# scope columns from the CSV are carried through; any other columns are ignored. A VmCount of 0
# means nothing in that family is running in that scope today.
# =============================================================================================
if ($csvRows) {
    # 6a. Group the inventory by scope key so each CSV row can pick up its VMs in one lookup.
    $byKey = $inventory | Group-Object { '{0}|{1}|{2}' -f $_.SubscriptionId, $_.Location, $_.Family.ToLower() } -AsHashTable -AsString
    # 6b. Keep only the scope columns that exist in this CSV, and remove duplicate scope rows.
    $scopeCols = @('Customer','TPID','Subscription','Region','Legacy','SKU') |
                 Where-Object { $csvRows[0].PSObject.Properties.Name -contains $_ }
    $scopeRows = $csvRows | Select-Object $scopeCols |
                 Sort-Object Subscription, Region, Legacy, SKU -Unique
    # 6c. For each scope, attach the VM count, SKU breakdown, zones and VM names.
    $recon = foreach ($row in $scopeRows) {
        $k = '{0}|{1}|{2}' -f $row.Subscription.Trim().ToLower(), (ConvertTo-LocationName $row.Region),
                             $row.SKU.Trim().ToLower()
        $hits = @(); if ($byKey -and $byKey.ContainsKey($k)) { $hits = @($byKey[$k]) }
        $o = [ordered]@{}
        foreach ($c in $scopeCols) { $o[$c] = $row.$c }
        $o['SubscriptionName'] = $subNames[$row.Subscription.Trim().ToLower()]
        $o['VmCount']          = [int](($hits | Measure-Object InstanceCount -Sum).Sum)
        $o['SkusFound']        = ($hits | Group-Object VmSize | Sort-Object Name |
                                  ForEach-Object { '{0} x{1}' -f $_.Name, ($_.Group | Measure-Object InstanceCount -Sum).Sum }) -join '; '
        $o['Zones']            = ($hits | ForEach-Object { $_.Zone -split ',' } | Where-Object { $_ } |
                                  Sort-Object -Unique) -join ', '
        $o['VmNames']          = ($hits.Name | Sort-Object) -join '; '
        [pscustomobject]$o
    }
    # 6d. Write output file 2 next to file 1 and report how many scopes are empty today.
    $reconPath = [IO.Path]::ChangeExtension($OutputPath, $null).TrimEnd('.') + '_ByScope.csv'
    $recon | Export-Csv -Path $reconPath -NoTypeInformation -Encoding UTF8
    $empty = @($recon | Where-Object { $_.VmCount -eq 0 }).Count
    Write-Host ("Scope reconcile: {0} scope rows ({1} with no VMs found today) -> {2}" -f @($recon).Count, $empty, $reconPath) -ForegroundColor Green
}

# =============================================================================================
# SECTION 7 - ON-SCREEN SUMMARY
# Prints instance counts by generation, family and exact SKU so the run can be sanity-checked
# without opening the files. Nothing here is saved.
# =============================================================================================
$inventory | Group-Object Generation, Family, VmSize | Sort-Object Name |
    Select-Object @{n='Generation';e={$_.Group[0].Generation}}, @{n='Family';e={$_.Group[0].Family}},
                  @{n='VmSize';e={$_.Group[0].VmSize}},
                  @{n='Instances';e={($_.Group | Measure-Object InstanceCount -Sum).Sum}} |
    Format-Table -AutoSize
#endregion
