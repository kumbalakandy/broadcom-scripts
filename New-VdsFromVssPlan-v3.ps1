<#
.SYNOPSIS
  Creates one vDS per standard switch (vSS) and re-creates every vSS port group as a distributed port group,
  cluster by cluster, from the "Proposed vDS" sheets of the RVTools Report Builder workbook.

.DESCRIPTION
  Names come from the plan workbook (sheets "Proposed vDS Summary" and "Proposed vDS Port Groups").
  Port group settings are read LIVE from vCenter - the effective (computed) policy of each vSS port group
  on the cluster's hosts - and copied to the new distributed port group:
     - VLAN ID (VLAN 4095 becomes a VLAN trunk 0-4094)
     - Security: Promiscuous mode, MAC address changes, Forged transmits
     - Teaming and failover: load balancing, network failure detection, notify switches, failback,
       active / standby / unused uplink order (vmnic order mapped to the vDS uplink names)
     - Traffic shaping (vSS shaping = outbound shaping on the dvPG)
  vDS settings taken from the vSS: MTU, number of uplinks (one per vmnic of the vSS), CDP mode.

  NOT done by this script (manual work): adding hosts' physical uplinks, migrating VMkernels or VMs.
  Hosts are added to the vDS only with -AddHostsWithoutUplinks (no physical adapters are touched).

  Safe to run again: an existing vDS or dvPG with the planned name is reused/skipped (use -UpdateExisting
  to re-apply settings to existing dvPGs).

  INTERACTIVE FLOW (one login for the whole session):
    0. PREREQUISITES (shown in bold red) must each be confirmed with Y, once at the start - vCenter backup,
       trunk ports, DRS Manual, critical VM backups, network team available, out-of-band host access,
       SSH enabled, root passwords validated. Any N ends the script before anything is checked or changed.
    1. pick a cluster from the menu
    2. pick the standard switch(es) for the dry-run: 1,3  or  1-3,5  or  A for all
       switches already migrated (vDS + all planned dvPGs exist) are shown as MIGRATED and skipped
       (A = all not yet migrated; -UpdateExisting includes them again to re-apply settings)
    3. the DRY-RUN runs for those switches only (nothing is changed) and ends with a findings summary + CSV
    4. pick what to build: Enter = all dry-run switches, or a subset of them
    5. you acknowledge the findings by typing ACK
    6. only then can you choose [C] Create - only the chosen switches are built, exactly as in the dry-run
    7. back to the cluster menu for the next cluster, or Q to quit

  PORT GROUP NAMES
    - The dvPG name is the "Proposed dvPG" column of the plan. Edit it in Excel to rename.
    - Several vSS port groups with the same "Proposed dvPG" (same vSS) become ONE dvPG, e.g.
         esx1-mgmtpg, esx2-mgmtpg, esx3-mgmtpg  ->  cluster1-mgmtpg
      Settings come from the first one found; differences (VLAN, security, teaming) are listed as findings.
    - All vDS are created directly under the datacenter. After picking a cluster you are asked for a dvPG name
      SUFFIX (default: the cluster name, e.g. "VM Network-cluster02") and where to use it:
         [1] only on CONFLICTING names - default. A name is conflicting when the plan uses it on more than one
             vDS in the same datacenter (e.g. "VM Network" on every cluster): it is suffixed on EVERY one of
             those vDS, the first one built included. A name already used in vCenter by a vDS outside the
             plan is suffixed too.
         [2] on all dvPGs of the cluster

.PARAMETER VCenter          vCenter Server FQDN or IP. Omit if you are already connected (Connect-VIServer).
.PARAMETER Credential       Optional PSCredential for Connect-VIServer.
.PARAMETER PlanPath         The Report Builder Excel (.xlsx). Needs the ImportExcel module (Install-Module ImportExcel).
.PARAMETER SummaryCsv       Instead of PlanPath: the "Proposed vDS Summary" sheet saved as CSV (header row only, title rows removed).
.PARAMETER PortGroupCsv     Instead of PlanPath: the "Proposed vDS Port Groups" sheet saved as CSV (header row only).
.PARAMETER VdsVersion       vDS version for switches whose plan row has no version, or that are not in the Summary sheet (default 8.0.3).
.PARAMETER Cluster          Optional: cluster to open first. Otherwise pick from the menu.
.PARAMETER ListClusters     Only list the clusters / vDS / port group counts in the plan and exit.
.PARAMETER SkipVMkernelPortGroups  Do not create dvPGs for VMkernel port groups (created by default, for the later manual vmk migration).
.PARAMETER EphemeralPortGroup      dvPG names to create with ephemeral port binding. The vCenter Server port group
                                   (marked "(vCenter)" in the plan) is ephemeral automatically unless -NoEphemeralForVCenter.
.PARAMETER UplinkNaming     'Generic' (Uplink 1, Uplink 2 ... - default) or 'Vmnic' (uplink names = vmnic names of the vSS, e.g. vmnic0).
.PARAMETER AddHostsWithoutUplinks  Also add the cluster's hosts to each new vDS, without any physical adapter.
.PARAMETER KeepCase         Keep the upper/lower case of the plan names. By default every dvPG name is created in lower case
                   (e.g. "VM Network-cluster01" -> "vm network-cluster01").
.PARAMETER UpdateExisting   Re-apply the vSS settings to dvPGs that already exist with the planned name.
.PARAMETER IncludeUnplanned  Also create dvPGs for port groups that exist on the vSS but are not in the plan sheet
                   (added after the RVTools export). Without it they are only reported as "Not in plan".
.PARAMETER PgSuffix         Default dvPG name suffix offered at the prompt (default: the cluster name). "-" is added automatically: <name>-<suffix>.
.PARAMETER SuffixMode       Default answer at the prompt: Conflict (suffix only names already used by another vDS) or All (suffix every dvPG).
.PARAMETER UnplannedDvPgName  dvPG name for those port groups: {pg} {vss} {vds} {cluster}. Default {pg}.
.PARAMETER ReportPath       Folder for the CSV report and transcript (default: current folder).

.EXAMPLE
  .\New-VdsFromVssPlan.ps1 -PlanPath .\RVTools_Report.xlsx -ListClusters
.EXAMPLE
  .\New-VdsFromVssPlan.ps1 -VCenter vc01.corp.local -PlanPath .\RVTools_Report.xlsx
.EXAMPLE
  .\New-VdsFromVssPlan.ps1 -VCenter vc01.corp.local -PlanPath .\RVTools_Report.xlsx -Cluster 'Cluster01' -AddHostsWithoutUplinks
.NOTES
  Requires VMware PowerCLI (VMware.VimAutomation.Core + VMware.VimAutomation.Vds) 12.x or later / VCF.PowerCLI.
  Every cluster gets a dry-run and an acknowledgement before anything is created.
#>
[CmdletBinding(DefaultParameterSetName = 'Xlsx')]
param(
    [string]$VCenter,
    [System.Management.Automation.PSCredential]$Credential,
    [Parameter(ParameterSetName = 'Xlsx', Mandatory = $true)][string]$PlanPath,
    [Parameter(ParameterSetName = 'Csv')][string]$SummaryCsv,
    [Parameter(ParameterSetName = 'Csv', Mandatory = $true)][string]$PortGroupCsv,
    [string[]]$Cluster,
    [string]$VdsVersion = '8.0.3',
    [switch]$ListClusters,
    [switch]$SkipVMkernelPortGroups,
    [string[]]$EphemeralPortGroup = @(),
    [switch]$NoEphemeralForVCenter,
    [ValidateSet('Generic', 'Vmnic')][string]$UplinkNaming = 'Generic',
    [switch]$AddHostsWithoutUplinks,
    [switch]$UpdateExisting,
    [switch]$KeepCase,
    [switch]$IncludeUnplanned,
    [string]$UnplannedDvPgName = '{pg}',
    [Alias('PgPrefix')][string]$PgSuffix,
    [Alias('PrefixMode')][ValidateSet('Conflict', 'All')][string]$SuffixMode,
    [string]$ReportPath = (Get-Location).Path
)

$ErrorActionPreference = 'Stop'
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$report = New-Object System.Collections.Generic.List[object]

function Write-Step([string]$msg, [string]$color = 'Cyan') { Write-Host ("[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $msg) -ForegroundColor $color }
function Add-Report($clusterName, $vds, $object, $action, $status, $detail) {
    $report.Add([pscustomobject]@{ Time = (Get-Date -Format 's'); Cluster = $clusterName; vDS = $vds; Object = $object; Action = $action; Status = $status; Detail = $detail })
}
$script:DryRun = $true
$script:Findings = New-Object System.Collections.Generic.List[object]
# gate for every change: in a dry-run it only prints what would happen
function Confirm-Action([string]$target, [string]$action) {
    if ($script:DryRun) { Write-Step "  [DRY-RUN] would $action : $target" 'DarkGray'; return $false }
    return $true
}
function Add-Finding($clusterName, $vds, $object, [string]$msg) {
    Write-Warning $msg
    $script:Findings.Add([pscustomobject]@{ Cluster = $clusterName; vDS = $vds; Object = $object; Finding = $msg.Trim() })
}
# header names compared without case, line breaks (Alt+Enter), non-breaking or repeated spaces
function ConvertTo-HeaderKey([string]$s) { return ([regex]::Replace([string]$s, '[\s\u00A0]+', ' ')).Trim().ToLowerInvariant() }
function Get-Col($row, [string[]]$names) {
    $keys = @($names | ForEach-Object { ConvertTo-HeaderKey $_ })
    foreach ($k in $keys) { $p = $row.PSObject.Properties | Where-Object { (ConvertTo-HeaderKey $_.Name) -eq $k } | Select-Object -First 1; if ($p) { return [string]$p.Value } }
    return ''
}
# natural sort for vmnic0, vmnic2, vmnic10
function Sort-Natural([string[]]$list) { $list | Sort-Object { [regex]::Replace($_, '\d+', { param($m) $m.Value.PadLeft(8, '0') }) } }

# ------------------------------------------------------------------ plan
function Read-Plan {
    # column name variants accepted in the plan (first match wins)
    $C = @{
        Site = @('Site'); Cluster = @('Cluster', 'Cluster name')
        Vss = @('Source vSS', 'vSS', 'Standard switch', 'Source switch', 'vSwitch')
        Vds = @('Proposed vDS', 'Target vDS', 'vDS', 'vDS name', 'Distributed switch')
        Ver = @('vDS version', 'Version'); Mtu = @('MTU'); Upl = @('Uplinks (vmnics)', 'Uplinks')
        Type = @('Type'); Pg = @('Source port group', 'vSS port group', 'Standard port group', 'Port group')
        DvPg = @('Proposed dvPG', 'Target dvPG', 'dvPG', 'Distributed port group', 'dvPortgroup'); Vlan = @('VLAN', 'VLAN ID')
    }
    $sum = @(); $pgs = @()
    if ($PSCmdlet.ParameterSetName -eq 'Csv') {
        # CSV saved with the title rows still on top: start at the first line that holds the key column names
        $readCsv = {
            param([string]$path, [string[][]]$keys)
            $lines = @(Get-Content -Path $path -Encoding UTF8)
            for ($i = 0; $i -lt [Math]::Min(25, $lines.Count); $i++) {
                $cells = @(($lines[$i] | ConvertFrom-Csv -Header (1..100 | ForEach-Object { "c$_" })).PSObject.Properties.Value | ForEach-Object { ConvertTo-HeaderKey $_ } | Where-Object { $_ })
                if (@($keys | Where-Object { $alt = @($_ | ForEach-Object { ConvertTo-HeaderKey $_ }); @($cells | Where-Object { $alt -contains $_ }).Count }).Count -eq $keys.Count) {
                    return @($lines[$i..($lines.Count - 1)] | ConvertFrom-Csv)
                }
            }
            return @(Import-Csv -Path $path)
        }
        if ($SummaryCsv) { $sum = & $readCsv $SummaryCsv (@(, $C.Vss) + @(, $C.Vds)) }
        $pgs = & $readCsv $PortGroupCsv (@(, $C.Pg) + @(, $C.DvPg))
    } else {
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            throw "The ImportExcel module is needed to read $PlanPath. Install it (Install-Module ImportExcel -Scope CurrentUser), or save the 'Proposed vDS' sheets as CSV and use -SummaryCsv / -PortGroupCsv."
        }
        Import-Module ImportExcel
        $pkg = Open-ExcelPackage -Path (Resolve-Path $PlanPath).Path
        try {
            $names = @($pkg.Workbook.Worksheets | ForEach-Object { $_.Name })
            $findWs = { param([string[]]$want) foreach ($w in $want) { $hit = $names | Where-Object { $_.Trim() -ieq $w } | Select-Object -First 1; if ($hit) { return $hit } }; return $null }
            $wsSum = & $findWs @('Proposed vDS Summary', 'vDS Summary', 'Summary')
            $wsPg = & $findWs @('Proposed vDS Port Groups', 'Proposed vDS Port Group', 'vDS Port Groups', 'Port Groups', 'Port Group Mapping')
            if (-not $wsPg) { throw "Sheet 'Proposed vDS Port Groups' not found in $PlanPath. Sheets in the workbook: $($names -join ', ')" }
            # header row = first row (of the first 25) that has the key column names; merged cells expanded in memory only
            $prep = {
                param([string]$wsName, [string[][]]$keys)
                $ws = $pkg.Workbook.Worksheets[$wsName]
                if (-not $ws.Dimension) { return 0 }
                $merges = @($ws.MergedCells | Where-Object { $_ })
                foreach ($addr in $merges) {
                    $rng = $ws.Cells[$addr]; $r0 = $rng.Start.Row; $c0 = $rng.Start.Column; $val = $ws.Cells[$r0, $c0].Value
                    $rng.Merge = $false
                    for ($rr = $r0; $rr -le $rng.End.Row; $rr++) { for ($cc = $c0; $cc -le $rng.End.Column; $cc++) { $ws.Cells[$rr, $cc].Value = $val } }
                }
                if ($merges.Count) { Write-Step "  '$wsName': $($merges.Count) merged cell range(s) expanded - each row gets the merged value" 'DarkCyan' }
                $maxC = [Math]::Min(80, [Math]::Max(1, $ws.Dimension.End.Column)); $hdr = 0
                for ($r = 1; $r -le [Math]::Min(25, $ws.Dimension.End.Row); $r++) {
                    $cells = @(1..$maxC | ForEach-Object { ConvertTo-HeaderKey $ws.Cells[$r, $_].Value } | Where-Object { $_ })
                    if (@($keys | Where-Object { $alt = @($_ | ForEach-Object { ConvertTo-HeaderKey $_ }); @($cells | Where-Object { $alt -contains $_ }).Count }).Count -eq $keys.Count) { $hdr = $r; break }
                }
                if (-not $hdr) {
                    Write-Step "  plan: no header found in '$wsName'. Rows 1-5 contain:" 'DarkYellow'
                    for ($r = 1; $r -le [Math]::Min(5, $ws.Dimension.End.Row); $r++) {
                        Write-Host ("     row {0}: {1}" -f $r, ((@(1..[Math]::Min(14, $maxC) | ForEach-Object { [string]$ws.Cells[$r, $_].Value }) | ForEach-Object { if ($_) { "'$($_ -replace '\r?\n', '\n')'" } else { '-' } }) -join ' | ')) -ForegroundColor DarkYellow
                    }
                }
                return $hdr
            }
            $hPg = & $prep $wsPg (@(, $C.Pg) + @(, $C.DvPg))
            if (-not $hPg) { throw "In sheet '$wsPg' no header row with a source port group column ($($C.Pg -join ' / ')) and a dvPG column ($($C.DvPg -join ' / ')) was found in the first 25 rows." }
            $pgs = @(Import-Excel -ExcelPackage $pkg -WorksheetName $wsPg -StartRow $hPg)
            if ($wsSum) {
                $hSum = & $prep $wsSum (@(, $C.Vss) + @(, $C.Vds))
                if ($hSum) { $sum = @(Import-Excel -ExcelPackage $pkg -WorksheetName $wsSum -StartRow $hSum) }
                else { Write-Step "  plan: sheet '$wsSum' has no recognisable header - the switch list is taken from '$wsPg'" 'DarkYellow' }
            } else { Write-Step "  plan: no 'Proposed vDS Summary' sheet - the switch list is taken from '$wsPg'" 'DarkYellow' }
        } finally { Close-ExcelPackage $pkg -NoSave }
    }
    # ---- port groups (a row with a source port group but empty cells takes them from the row above - merged cells / CSV)
    $prev = $null; $filled = 0
    $P = foreach ($r in $pgs) {
        $src = (Get-Col $r $C.Pg).Trim(); if (-not $src) { continue }
        $cur = @{ Site = (Get-Col $r $C.Site).Trim(); Cluster = (Get-Col $r $C.Cluster).Trim(); SourceVss = (Get-Col $r $C.Vss).Trim(); Vds = (Get-Col $r $C.Vds).Trim(); DvPg = (Get-Col $r $C.DvPg).Trim(); Type = (Get-Col $r $C.Type).Trim() }
        if ($prev) { foreach ($k in 'Site', 'Cluster', 'SourceVss', 'Vds', 'DvPg') { if (-not $cur[$k]) { $cur[$k] = $prev[$k]; $filled++ } } }
        if (-not $cur.DvPg) { continue }
        $prev = $cur
        $dv = $cur.DvPg; $isVc = $dv -match '\s*\(vCenter\)\s*$'; $dv = ($dv -replace '\s*\(vCenter\)\s*$', '').Trim()
        if (-not $cur.Type) { $cur.Type = 'VM' }
        [pscustomobject]@{ Site = $cur.Site; Cluster = $cur.Cluster; SourceVss = $cur.SourceVss; Vds = $cur.Vds
            Type = $cur.Type; SourcePg = $src; DvPg = $dv; PlanVlan = (Get-Col $r $C.Vlan).Trim(); VCenter = $isVc }
    }
    if ($filled) { Write-Step "  plan: $filled empty cell(s) in the port group sheet taken from the row above (merged cells)" 'DarkCyan' }
    if (-not $P) { throw 'No port group rows found - the port group sheet needs at least the columns Cluster, Source vSS, Proposed vDS, Source port group and Proposed dvPG.' }
    $bad = @($P | Where-Object { -not $_.Cluster -or -not $_.SourceVss -or -not $_.Vds })
    if ($bad.Count) { throw "$($bad.Count) port group row(s) have no Cluster, Source vSS or Proposed vDS (first: '$($bad[0].SourcePg)'). Fill those columns in the plan." }
    # ---- switches: from the Summary sheet, or built from the port group rows
    $lastCl = ''
    $S = @(foreach ($r in $sum) {
        $vds = (Get-Col $r $C.Vds).Trim(); if (-not $vds) { continue }
        $clv = (Get-Col $r $C.Cluster).Trim(); if (-not $clv) { $clv = $lastCl }; $lastCl = $clv
        [pscustomobject]@{ Site = Get-Col $r $C.Site; Cluster = $clv; SourceVss = (Get-Col $r $C.Vss).Trim(); Vds = $vds
            Version = (Get-Col $r $C.Ver).Trim(); Mtu = (Get-Col $r $C.Mtu).Trim(); Uplinks = Get-Col $r $C.Upl }
    })
    # every (cluster, vSS) that has port group rows but no Summary row is added from the port group sheet
    $added = 0
    foreach ($g in @($P | Group-Object Cluster, SourceVss)) {
        $f = $g.Group[0]
        if (-not @($S | Where-Object { $_.Cluster -eq $f.Cluster -and $_.SourceVss -eq $f.SourceVss }).Count) {
            $S += [pscustomobject]@{ Site = $f.Site; Cluster = $f.Cluster; SourceVss = $f.SourceVss; Vds = $f.Vds; Version = ''; Mtu = ''; Uplinks = '' }; $added++
        }
    }
    if ($added) { Write-Step "  plan: $added switch(es) taken from the port group sheet (not in the Summary sheet) - vDS version $VdsVersion" 'DarkYellow' }
    $S | Where-Object { -not $_.Version } | ForEach-Object { $_.Version = $VdsVersion }
    return @{ Summary = @($S); PortGroups = @($P) }
}

# ------------------------------------------------------------------ vSphere API helpers
function New-BoolPolicy([bool]$v) { $p = New-Object VMware.Vim.BoolPolicy; $p.Inherited = $false; $p.Value = $v; $p }
function New-StringPolicy([string]$v) { $p = New-Object VMware.Vim.StringPolicy; $p.Inherited = $false; $p.Value = $v; $p }
function New-LongPolicy([long]$v) { $p = New-Object VMware.Vim.LongPolicy; $p.Inherited = $false; $p.Value = $v; $p }
function New-IntPolicy([int]$v) { $p = New-Object VMware.Vim.IntPolicy; $p.Inherited = $false; $p.Value = $v; $p }

# effective settings of one vSS port group on one host (HostPortGroup.ComputedPolicy = port group overrides + vSwitch defaults)
function Get-VssPortGroupSetting($vmhost, [string]$vssName, [string]$pgName) {
    $ns = Get-View -Id $vmhost.ExtensionData.ConfigManager.NetworkSystem -Property NetworkInfo
    $pg = $ns.NetworkInfo.Portgroup | Where-Object { $_.Spec.Name -eq $pgName -and $_.Spec.VswitchName -eq $vssName } | Select-Object -First 1
    if (-not $pg) { return $null }
    $vsw = $ns.NetworkInfo.Vswitch | Where-Object { $_.Name -eq $vssName } | Select-Object -First 1
    $cp = $pg.ComputedPolicy
    $team = $cp.NicTeaming
    $vswNics = @(); if ($vsw -and $vsw.Spec.Bridge -and $vsw.Spec.Bridge.NicDevice) { $vswNics = @($vsw.Spec.Bridge.NicDevice) }
    [pscustomobject]@{
        Host = $vmhost.Name; Pg = $pgName; VlanId = [int]$pg.Spec.VlanId
        AllowPromiscuous = [bool]$cp.Security.AllowPromiscuous; MacChanges = [bool]$cp.Security.MacChanges; ForgedTransmits = [bool]$cp.Security.ForgedTransmits
        LoadBalancing = [string]$team.Policy; NotifySwitches = [bool]$team.NotifySwitches; RollingOrder = [bool]$team.RollingOrder
        CheckBeacon = [bool]($team.FailureCriteria -and $team.FailureCriteria.CheckBeacon)
        ActiveNic = @($(if ($team.NicOrder) { $team.NicOrder.ActiveNic }) | Where-Object { $_ }); StandbyNic = @($(if ($team.NicOrder) { $team.NicOrder.StandbyNic }) | Where-Object { $_ })
        ShapingEnabled = [bool]($cp.ShapingPolicy -and $cp.ShapingPolicy.Enabled)
        AvgBandwidth = [long]$(if ($cp.ShapingPolicy) { $cp.ShapingPolicy.AverageBandwidth } else { 0 })
        PeakBandwidth = [long]$(if ($cp.ShapingPolicy) { $cp.ShapingPolicy.PeakBandwidth } else { 0 })
        BurstSize = [long]$(if ($cp.ShapingPolicy) { $cp.ShapingPolicy.BurstSize } else { 0 })
        VswitchNics = @(Sort-Natural $vswNics); VswitchMtu = [int]$(if ($vsw) { $vsw.Mtu } else { 1500 })
        Cdp = [string]$(if ($vsw -and $vsw.Spec.Bridge -and $vsw.Spec.Bridge.LinkDiscoveryProtocolConfig) { $vsw.Spec.Bridge.LinkDiscoveryProtocolConfig.Operation } else { '' })
    }
}
function Compare-Setting($list) {
    # returns text describing settings that differ between hosts
    $keys = 'VlanId', 'AllowPromiscuous', 'MacChanges', 'ForgedTransmits', 'LoadBalancing', 'NotifySwitches', 'RollingOrder', 'CheckBeacon', 'ShapingEnabled', 'AvgBandwidth', 'PeakBandwidth', 'BurstSize'
    $diff = foreach ($k in $keys) { $vals = @($list | ForEach-Object { [string]$_.$k } | Select-Object -Unique); if ($vals.Count -gt 1) { "$k differs ($($vals -join ' / '))" } }
    $ord = @($list | ForEach-Object { ($_.ActiveNic -join ',') + '|' + ($_.StandbyNic -join ',') } | Select-Object -Unique)
    if ($ord.Count -gt 1) { $diff += "active/standby order differs ($($ord -join ' ; '))" }
    return ($diff -join '; ')
}

function New-DvPortgroupSpec([string]$name, $set, [hashtable]$nicToUplink, [bool]$ephemeral, [int]$configVersion = -1) {
    $spec = New-Object VMware.Vim.DVPortgroupConfigSpec
    if ($configVersion -ge 0) { $spec.ConfigVersion = [string]$configVersion }
    $spec.Name = $name
    if ($ephemeral) { $spec.Type = 'ephemeral' } else { $spec.Type = 'earlyBinding'; $spec.NumPorts = 8; $spec.AutoExpand = $true }
    $ps = New-Object VMware.Vim.VMwareDVSPortSetting
    # VLAN
    if ($set.VlanId -eq 4095) {
        $v = New-Object VMware.Vim.VmwareDistributedVirtualSwitchTrunkVlanSpec; $r = New-Object VMware.Vim.NumericRange; $r.Start = 0; $r.End = 4094; $v.VlanId = @($r)
    } else { $v = New-Object VMware.Vim.VmwareDistributedVirtualSwitchVlanIdSpec; $v.VlanId = $set.VlanId }
    $v.Inherited = $false; $ps.Vlan = $v
    # security
    $sec = New-Object VMware.Vim.DVSSecurityPolicy; $sec.Inherited = $false
    $sec.AllowPromiscuous = New-BoolPolicy $set.AllowPromiscuous; $sec.MacChanges = New-BoolPolicy $set.MacChanges; $sec.ForgedTransmits = New-BoolPolicy $set.ForgedTransmits
    $ps.SecurityPolicy = $sec
    # teaming and failover
    $tp = New-Object VMware.Vim.VmwareUplinkPortTeamingPolicy; $tp.Inherited = $false
    $tp.Policy = New-StringPolicy $(if ($set.LoadBalancing) { $set.LoadBalancing } else { 'loadbalance_srcid' })
    $tp.ReversePolicy = New-BoolPolicy $true
    $tp.NotifySwitches = New-BoolPolicy $set.NotifySwitches
    $tp.RollingOrder = New-BoolPolicy $set.RollingOrder          # RollingOrder true = Failback "No" (same meaning on vSS and vDS)
    $fc = New-Object VMware.Vim.DVSFailureCriteria; $fc.Inherited = $false
    $fc.CheckBeacon = New-BoolPolicy $set.CheckBeacon; $fc.CheckSpeed = New-StringPolicy 'minimum'; $fc.Speed = New-IntPolicy 10
    $fc.CheckDuplex = New-BoolPolicy $false; $fc.FullDuplex = New-BoolPolicy $false; $fc.CheckErrorPercent = New-BoolPolicy $false; $fc.Percentage = New-IntPolicy 0
    $tp.FailureCriteria = $fc
    $po = New-Object VMware.Vim.VMwareUplinkPortOrderPolicy; $po.Inherited = $false
    $act = @($set.ActiveNic | Where-Object { $_ -and $nicToUplink.ContainsKey($_) } | ForEach-Object { $nicToUplink[$_] })
    $sby = @($set.StandbyNic | Where-Object { $_ -and $nicToUplink.ContainsKey($_) } | ForEach-Object { $nicToUplink[$_] })
    if (-not $act.Count -and -not $sby.Count) { $act = @($nicToUplink.Values | Sort-Object) }   # vSS without explicit order: all uplinks active
    $po.ActiveUplinkPort = [string[]]$act; $po.StandbyUplinkPort = [string[]]$sby
    $tp.UplinkPortOrder = $po
    $ps.UplinkTeamingPolicy = $tp
    # traffic shaping (vSS shaping applies to outbound traffic)
    $sh = New-Object VMware.Vim.DVSTrafficShapingPolicy; $sh.Inherited = $false
    $sh.Enabled = New-BoolPolicy $set.ShapingEnabled
    if ($set.ShapingEnabled) { $sh.AverageBandwidth = New-LongPolicy $set.AvgBandwidth; $sh.PeakBandwidth = New-LongPolicy $set.PeakBandwidth; $sh.BurstSize = New-LongPolicy $set.BurstSize }
    $ps.OutShapingPolicy = $sh
    $spec.DefaultPortConfig = $ps
    return $spec
}
function Format-Setting($set, [hashtable]$nicToUplink, [bool]$eph) {
    $map = { param($n) if ($n -and $nicToUplink.ContainsKey($n)) { "$n>$($nicToUplink[$n])" } elseif ($n) { "$n>(not on vSS)" } }
    $act = (@($set.ActiveNic) | Where-Object { $_ } | ForEach-Object { & $map $_ }) -join ','; $sby = (@($set.StandbyNic) | Where-Object { $_ } | ForEach-Object { & $map $_ }) -join ','
    $vl = if ($set.VlanId -eq 4095) { 'trunk 0-4094' } else { $set.VlanId }
    $yn = { param($b) if ($b) { 'Accept' } else { 'Reject' } }
    "VLAN $vl; Promiscuous $(& $yn $set.AllowPromiscuous); MAC changes $(& $yn $set.MacChanges); Forged $(& $yn $set.ForgedTransmits); LB $($set.LoadBalancing); " +
    "Detection $(if ($set.CheckBeacon) { 'beacon' } else { 'link status' }); Notify $($set.NotifySwitches); Failback $(-not $set.RollingOrder); Active [$act]; Standby [$sby]; " +
    "Shaping $(if ($set.ShapingEnabled) { "on avg $($set.AvgBandwidth) peak $($set.PeakBandwidth) burst $($set.BurstSize)" } else { 'off' }); Binding $(if ($eph) { 'ephemeral' } else { 'static' })"
}

# ------------------------------------------------------------------ one cluster
function Invoke-Cluster([string]$clusterName, $plan, [string[]]$onlyVss = @()) {
    Write-Step "=== Cluster $clusterName ===" 'Yellow'
    $cl = Get-Cluster -Name $clusterName -ErrorAction SilentlyContinue
    if (-not $cl) { Add-Finding $clusterName '' $clusterName "Cluster '$clusterName' not found in $($global:DefaultVIServer.Name) - skipped."; Add-Report $clusterName '' '' 'Find cluster' 'Skipped' 'not found'; return }
    $dc = Get-Datacenter -Cluster $cl
    $netRootVal = $dc.ExtensionData.NetworkFolder.Value          # new vDS go directly under the datacenter's network folder
    $hosts = @(Get-VMHost -Location $cl | Where-Object { $_.ConnectionState -in 'Connected', 'Maintenance' } | Sort-Object Name)
    if (-not $hosts.Count) { Add-Finding $clusterName '' $clusterName "No connected hosts in $clusterName - skipped."; Add-Report $clusterName '' '' 'Hosts' 'Skipped' 'no connected hosts'; return }
    $switches = @($plan.Summary | Where-Object { $_.Cluster -eq $clusterName })
    if ($onlyVss.Count) { $switches = @($switches | Where-Object { $onlyVss -contains $_.SourceVss }) }
    Write-Step ("  datacenter {0}; {1} host(s); {2} vDS: {3}" -f $dc.Name, $hosts.Count, $switches.Count, (($switches | ForEach-Object { "$($_.SourceVss) -> $($_.Vds)" }) -join ', '))
    if ($script:DryRun) {
        # standard switches on the hosts that the plan does not cover
        $liveVss = @($hosts | ForEach-Object { Get-VirtualSwitch -VMHost $_ -Standard } | Select-Object -ExpandProperty Name -Unique | Sort-Object)
        foreach ($x in @($liveVss | Where-Object { @($plan.Summary | Where-Object { $_.Cluster -eq $clusterName } | Select-Object -ExpandProperty SourceVss) -notcontains $_ })) {
            Add-Finding $clusterName '' $x "  vSS '$x' exists on the hosts but is not in the plan - no vDS is built for it. Re-export the plan if it should be migrated."
            Add-Report $clusterName '' $x 'Not in plan' 'Not created' 'standard switch not in the plan sheet'
        }
    }
    $plannedNames = @{}   # dvPG names this run will create in the datacenter root folder -> vDS (catches clashes inside a dry-run)

    foreach ($sw in $switches) {
        $pgRows = @($plan.PortGroups | Where-Object { $_.Cluster -eq $clusterName -and $_.SourceVss -eq $sw.SourceVss })
        if ($SkipVMkernelPortGroups) { $pgRows = @($pgRows | Where-Object { $_.Type -ne 'VMkernel' }) }
        Write-Step "vSS $($sw.SourceVss) -> vDS $($sw.Vds)  ($($pgRows.Count) plan row(s), $(@($pgRows | Select-Object -ExpandProperty DvPg -Unique).Count) dvPG(s))"

        # read vSS settings on every host
        $vssHosts = @($hosts | Where-Object { Get-VirtualSwitch -VMHost $_ -Standard -Name $sw.SourceVss -ErrorAction SilentlyContinue })
        if (-not $vssHosts.Count) { Add-Finding $clusterName $sw.Vds $sw.SourceVss "  vSS $($sw.SourceVss) not found on any host of $clusterName - skipped."; Add-Report $clusterName $sw.Vds $sw.SourceVss 'Read vSS' 'Skipped' 'vSS not found'; continue }
        $nicSets = @($vssHosts | ForEach-Object { (Sort-Natural @((Get-VirtualSwitch -VMHost $_ -Standard -Name $sw.SourceVss).Nic)) -join ',' } | Select-Object -Unique)
        # all vmnics used by this vSS on any host (union), so every host's teaming order can be mapped
        $nics = @(Sort-Natural @($nicSets | ForEach-Object { $_ -split ',' } | Where-Object { $_ } | Select-Object -Unique))
        if ($nicSets.Count -gt 1) { Add-Finding $clusterName $sw.Vds $sw.SourceVss "  vmnics of $($sw.SourceVss) differ between hosts ($($nicSets -join ' ; ')) - the vDS gets one uplink per vmnic used on any host: $($nics -join ', ')." }
        $mtu = [int](($vssHosts | ForEach-Object { (Get-VirtualSwitch -VMHost $_ -Standard -Name $sw.SourceVss).Mtu } | Measure-Object -Maximum).Maximum)
        $nUp = [Math]::Max(1, $nics.Count)
        $uplinkNames = @(if ($UplinkNaming -eq 'Vmnic' -and $nics.Count) { $nics } else { 1..$nUp | ForEach-Object { "Uplink $_" } })
        $nicToUplink = @{}; for ($i = 0; $i -lt $nics.Count; $i++) { $nicToUplink[$nics[$i]] = $uplinkNames[$i] }
        if ($nics.Count) { Write-Step ("  uplink mapping: " + (($nics | ForEach-Object { "$_ -> $($nicToUplink[$_])" }) -join ', ')) 'DarkCyan' }
        else { Write-Step "  vSS has no uplinks - vDS created with 1 uplink port and no physical adapters" 'DarkCyan' }

        # port groups on the vSS today (per host) vs. the plan
        $live = @{}; $vmkPgs = @{}
        foreach ($vh in $vssHosts) {
            $vsx = Get-VirtualSwitch -VMHost $vh -Standard -Name $sw.SourceVss
            foreach ($pg in @(Get-VirtualPortGroup -VirtualSwitch $vsx -Standard)) { if (-not $live.ContainsKey($pg.Name)) { $live[$pg.Name] = New-Object System.Collections.Generic.List[string] }; $live[$pg.Name].Add($vh.Name) }
            foreach ($k in @(Get-VMHostNetworkAdapter -VMHost $vh -VMKernel | Where-Object { $_.PortGroupName })) { $vmkPgs[$k.PortGroupName] = $true }
        }
        $plannedAll = @($plan.PortGroups | Where-Object { $_.Cluster -eq $clusterName -and $_.SourceVss -eq $sw.SourceVss } | Select-Object -ExpandProperty SourcePg)
        foreach ($u in @($live.Keys | Where-Object { $plannedAll -notcontains $_ } | Sort-Object)) {
            $isVmk = $vmkPgs.ContainsKey($u); $where = "on $($live[$u].Count) of $($vssHosts.Count) host(s)"
            if ($IncludeUnplanned -and -not ($isVmk -and $SkipVMkernelPortGroups)) {
                $dvName = $UnplannedDvPgName -replace '\{pg\}', $u -replace '\{vss\}', $sw.SourceVss -replace '\{vds\}', $sw.Vds -replace '\{cluster\}', $clusterName
                Add-Finding $clusterName $sw.Vds $u "  '$u' is on $($sw.SourceVss) ($where) but not in the plan - will be created as dvPG '$dvName' (-IncludeUnplanned)."
                $pgRows += [pscustomobject]@{ Cluster = $clusterName; SourceVss = $sw.SourceVss; Vds = $sw.Vds; Type = $(if ($isVmk) { 'VMkernel' } else { 'VM' }); SourcePg = $u; DvPg = $dvName; PlanVlan = ''; VCenter = $false; Unplanned = $true }
            } else {
                Add-Finding $clusterName $sw.Vds $u "  '$u' is on $($sw.SourceVss) ($where) but not in the plan - NOT created. Re-export the plan, or use -IncludeUnplanned."
                Add-Report $clusterName $sw.Vds $u 'Not in plan' 'Not created' "$(if ($isVmk) { 'VMkernel' } else { 'VM' }) port group $where; add it to the plan or run with -IncludeUnplanned"
            }
        }

        # ---- vDS (directly under the datacenter)
        $vds = Get-VDSwitch -Name $sw.Vds -Location $dc -ErrorAction SilentlyContinue
        if ($vds) {
            Write-Step "  vDS $($sw.Vds) already exists (version $($vds.Version), MTU $($vds.Mtu)) - reused" 'DarkYellow'
            Add-Report $clusterName $sw.Vds $sw.Vds 'Create vDS' 'Exists' "version $($vds.Version); MTU $($vds.Mtu)"
        } elseif (Confirm-Action "vDS $($sw.Vds) in datacenter $($dc.Name)" "create it (version $($sw.Version), MTU $mtu, $nUp uplink(s))") {
            $p = @{ Name = $sw.Vds; Location = $dc; Mtu = $mtu; NumUplinkPorts = $nUp }
            if ($sw.Version) { $p.Version = $sw.Version }
            $ns0 = Get-View -Id $vssHosts[0].ExtensionData.ConfigManager.NetworkSystem -Property NetworkInfo
            $v0 = $ns0.NetworkInfo.Vswitch | Where-Object { $_.Name -eq $sw.SourceVss } | Select-Object -First 1
            $op = if ($v0 -and $v0.Spec.Bridge -and $v0.Spec.Bridge.LinkDiscoveryProtocolConfig) { [string]$v0.Spec.Bridge.LinkDiscoveryProtocolConfig.Operation } else { '' }
            if ($op -and $op -notin 'none', 'down') { $p.LinkDiscoveryProtocol = 'CDP'; $p.LinkDiscoveryProtocolOperation = ($op.Substring(0, 1).ToUpper() + $op.Substring(1)) }
            $vds = New-VDSwitch @p
            $cs = New-Object VMware.Vim.DVSConfigSpec; $cs.ConfigVersion = $vds.ExtensionData.Config.ConfigVersion
            $un = New-Object VMware.Vim.DVSNameArrayUplinkPortPolicy; $un.UplinkPortName = [string[]]$uplinkNames; $cs.UplinkPortPolicy = $un
            $vds.ExtensionData.ReconfigureDvs($cs)
            $vds = Get-VDSwitch -Name $sw.Vds -Location $dc
            Write-Step "  created vDS $($sw.Vds) (version $($vds.Version), MTU $mtu, uplinks $($uplinkNames -join ', '))" 'Green'
            Add-Report $clusterName $sw.Vds $sw.Vds 'Create vDS' 'Created' "version $($vds.Version); MTU $mtu; uplinks $($uplinkNames -join ', '); CDP $(if ($op) { $op } else { 'off' })"
        } else {
            Add-Report $clusterName $sw.Vds $sw.Vds 'Create vDS' 'Planned' "version $($sw.Version); MTU $mtu; uplinks $($uplinkNames -join ', ')"
        }
        $tgtParent = if ($vds) { $vds.ExtensionData.Parent.Value } else { $netRootVal }
        if ($vds) {
            # reuse the uplink names the vDS already has; add uplink ports if the vSS uses more vmnics than the vDS has uplinks
            $have = @($vds.ExtensionData.Config.UplinkPortPolicy.UplinkPortName)
            if ($have.Count -lt $nUp) {
                $add = @(($have.Count + 1)..$nUp | ForEach-Object { $c = "Uplink $_"; if ($UplinkNaming -eq 'Vmnic') { $nics[$_ - 1] } else { $c } })
                $new = @($have + $add)
                if (Confirm-Action "vDS $($vds.Name)" "add uplink port(s) $($add -join ', ') ($($have.Count) -> $nUp, no physical adapters)") {
                    $cs2 = New-Object VMware.Vim.DVSConfigSpec; $cs2.ConfigVersion = $vds.ExtensionData.Config.ConfigVersion
                    $un2 = New-Object VMware.Vim.DVSNameArrayUplinkPortPolicy; $un2.UplinkPortName = [string[]]$new; $cs2.UplinkPortPolicy = $un2
                    $vds.ExtensionData.ReconfigureDvs($cs2); $vds = Get-VDSwitch -Name $sw.Vds -Location $dc
                    Write-Step "  vDS $($vds.Name): uplinks now $($new -join ', ')" 'Green'; Add-Report $clusterName $sw.Vds $sw.Vds 'Add uplink ports' 'Done' ($new -join ', ')
                } else { Add-Report $clusterName $sw.Vds $sw.Vds 'Add uplink ports' 'Planned' "$($have.Count) -> $nUp" }
                $have = $new
            }
            $uplinkNames = @($have)
            $nicToUplink = @{}; for ($i = 0; $i -lt $nics.Count; $i++) { if ($i -lt $uplinkNames.Count) { $nicToUplink[$nics[$i]] = $uplinkNames[$i] } }
            Write-Step ("  uplink mapping on the existing vDS: " + (($nics | ForEach-Object { "$_ -> $($nicToUplink[$_])" }) -join ', ')) 'DarkCyan'
        }

        # name check: 'Exists' = already on this vDS; 'Clash' = same name on another vDS in the same network folder (or planned for one in this run)
        $nameState = {
            param([string]$n)
            $same = @(Get-VDPortgroup -Name $n -ErrorAction SilentlyContinue)
            $ex = if ($vds) { $same | Where-Object { $_.VDSwitch.Id -eq $vds.Id } | Select-Object -First 1 } else { $null }
            $cl2 = $same | Where-Object { $_.ExtensionData.Parent.Value -eq $tgtParent -and (-not $vds -or $_.VDSwitch.Id -ne $vds.Id) } | Select-Object -First 1
            $by = if ($cl2) { $cl2.VDSwitch.Name } elseif ($plannedNames.ContainsKey($n.ToLower()) -and $plannedNames[$n.ToLower()] -ne $sw.Vds) { "$($plannedNames[$n.ToLower()]) (planned in this run)" } else { '' }
            [pscustomobject]@{ Exist = $ex; ClashWith = $by }
        }

        # ---- distributed port groups: plan rows grouped by dvPG name (several vSS port groups -> ONE dvPG)
        foreach ($g in @($pgRows | Group-Object -Property DvPg | Sort-Object Name)) {
            $rows = @($g.Group); $planName = [string]$g.Name
            $srcs = @($rows | Select-Object -ExpandProperty SourcePg -Unique)
            $srcTxt = $srcs -join ', '
            $sets = @(@(foreach ($src in $srcs) { foreach ($vh in $vssHosts) { Get-VssPortGroupSetting $vh $sw.SourceVss $src } }) | Where-Object { $_ })
            foreach ($gone in @($srcs | Where-Object { $s0 = $_; -not @($sets | Where-Object { $_.Pg -eq $s0 }).Count })) {
                Add-Finding $clusterName $sw.Vds $gone "  port group '$gone' is in the plan (for dvPG '$planName') but no longer on $($sw.SourceVss) of any host (deleted?)."
            }
            if (-not $sets.Count) { Add-Report $clusterName $sw.Vds $planName 'Create dvPG' 'Skipped' "source port group(s) $srcTxt not found on any host (deleted from the vSS?)"; continue }
            $set = $sets[0]; $notes = @()
            if ($srcs.Count -gt 1) {
                Write-Step "  merging $($srcs.Count) vSS port groups into dvPG '$planName': $srcTxt" 'DarkCyan'
                Add-Finding $clusterName $sw.Vds $planName "  $($srcs.Count) vSS port groups ($srcTxt) map to ONE dvPG '$planName' - created once."
                $notes += "merged from $srcTxt"
            }
            $diff = Compare-Setting $sets
            if ($diff) { Add-Finding $clusterName $sw.Vds $planName "  dvPG '$planName' ($srcTxt): $diff - using the settings of '$($set.Pg)' on $($set.Host)."; $notes += $diff }
            $covered = @($sets | Select-Object -ExpandProperty Host -Unique)
            if ($covered.Count -lt $vssHosts.Count) {
                $miss = @($vssHosts | Where-Object { $covered -notcontains $_.Name } | Select-Object -ExpandProperty Name)
                $pm = "source port group(s) found on $($covered.Count) of $($vssHosts.Count) host(s) - none on $($miss -join ', ')"
                Add-Finding $clusterName $sw.Vds $planName "  dvPG '$planName': $pm (deleted there?)."
                $notes += $pm
            }
            if (@($rows | Where-Object { (Get-Member -InputObject $_ -Name Unplanned) -and $_.Unplanned }).Count) { $notes += 'not in plan (-IncludeUnplanned)' }

            # final name per the suffix choice: All = always suffixed; Conflict = suffixed only when the name is used by another vDS
            $sfx = $script:Naming.Suffix; $mode = $script:Naming.Mode
            $withSfx = if ($sfx -and -not $planName.EndsWith($sfx)) { "$planName$sfx" } else { $planName }
            if ($mode -eq 'All') {
                $final = $withSfx; $st = & $nameState $final
                if ($final -ne $planName) { $notes += "suffixed: '$planName' -> '$final'" }
                if ($st.ClashWith) {
                    Add-Finding $clusterName $sw.Vds $planName "  dvPG '$final' is already used by $($st.ClashWith) - skipped. Choose another suffix or rename it in the plan."
                    Add-Report $clusterName $sw.Vds $final 'Create dvPG' 'Skipped' "name used by $($st.ClashWith)"; continue
                }
            } elseif ($script:PlanConflicts.ContainsKey("$($dc.Id)|$($planName.ToLower())")) {
                # the plan uses this name on more than one vDS in this datacenter -> suffix it on ALL of them (this one included)
                $others = @($script:PlanConflicts["$($dc.Id)|$($planName.ToLower())"] | Where-Object { $_ -ne $sw.Vds })
                $st0 = & $nameState $planName
                if ($st0.Exist -and -not (& $nameState $withSfx).Exist) {
                    # built earlier without the suffix on THIS vDS - keep it, do not add a second (suffixed) copy
                    Add-Finding $clusterName $sw.Vds $planName "  dvPG '$planName' already exists on $($sw.Vds) without the suffix (built earlier) - left as is, no suffixed copy created. Rename it in vCenter to '$withSfx' if you want the suffix."
                    Add-Report $clusterName $sw.Vds $planName 'Create dvPG' 'Exists' "exists without suffix; planned on several vDS"; continue
                }
                $final = $withSfx; $st = & $nameState $final
                Add-Finding $clusterName $sw.Vds $planName "  dvPG name '$planName' is planned on $($others.Count + 1) vDS ($($sw.Vds), $($others -join ', ')) - suffixed on every one; here: '$final'."
                if ($final -ne $planName) { $notes += "suffixed: '$planName' -> '$final' (name planned on several vDS)" }
                if ($st.ClashWith) {
                    Add-Finding $clusterName $sw.Vds $planName "  dvPG '$final' is already used by $($st.ClashWith) - skipped. Choose another suffix or rename it in the plan."
                    Add-Report $clusterName $sw.Vds $final 'Create dvPG' 'Skipped' "name used by $($st.ClashWith)"; continue
                }
            } else {
                $final = $planName; $st = & $nameState $final
                if ($st.ClashWith) {
                    $alt = if ($withSfx -ne $planName) { $withSfx } else { $null }
                    $st2 = if ($alt) { & $nameState $alt } else { $null }
                    if (-not $alt -or $st2.ClashWith) {
                        Add-Finding $clusterName $sw.Vds $planName "  dvPG '$planName' is already used by $($st.ClashWith)$(if ($alt) { " and so is '$alt'" }) - skipped. rename it in the plan or choose another suffix."
                        Add-Report $clusterName $sw.Vds $planName 'Create dvPG' 'Skipped' "name used by $($st.ClashWith)"; continue
                    }
                    Add-Finding $clusterName $sw.Vds $planName "  dvPG name '$planName' is already used by $($st.ClashWith) - this one is created as '$alt' (cluster suffix)."
                    $notes += "renamed from '$planName' (name used by $($st.ClashWith))"
                    $final = $alt; $st = $st2
                }
            }
            # all dvPG names in lower case (unless -KeepCase); vCenter name checks are not case-sensitive, so the checks above still hold
            if (-not $KeepCase -and $final -cne $final.ToLower()) { $notes += "lower case: '$final' -> '$($final.ToLower())'"; $final = $final.ToLower() }
            $plannedNames[$final.ToLower()] = $sw.Vds
            $exist = $st.Exist
            $eph = ($EphemeralPortGroup -contains $planName) -or ($EphemeralPortGroup -contains $final) -or (@($rows | Where-Object { $_.VCenter }).Count -and -not $NoEphemeralForVCenter)
            $kind = if (@($rows | Where-Object { $_.Type -eq 'VMkernel' }).Count) { 'VMkernel' } else { 'VM' }
            $txt = Format-Setting $set $nicToUplink $eph
            $detail = "$kind; from $srcTxt; $txt$(if ($notes.Count) { '; NOTE ' + ($notes -join '; ') })"
            if ($exist -and -not $UpdateExisting) {
                Write-Step "  dvPG $final exists - left as is (use -UpdateExisting to re-apply settings)" 'DarkYellow'
                Add-Report $clusterName $sw.Vds $final 'Create dvPG' 'Exists' $detail; continue
            }
            $act = if ($exist) { 'Update dvPG' } else { 'Create dvPG' }
            if (-not $vds) { Add-Report $clusterName $sw.Vds $final $act 'Planned' $detail; Write-Step "  [DRY-RUN] would $($act.ToLower()) $final <- $srcTxt : $txt" 'DarkGray'; continue }
            if (Confirm-Action "dvPG $final on $($vds.Name)" "$($act.ToLower()) from vSS port group(s) $srcTxt ($txt)") {
                try {
                    if ($exist) {
                        $spec = New-DvPortgroupSpec $final $set $nicToUplink $eph ([int]$exist.ExtensionData.Config.ConfigVersion)
                        $exist.ExtensionData.ReconfigureDVPortgroup($spec)
                    } else {
                        $spec = New-DvPortgroupSpec $final $set $nicToUplink $eph
                        $vds.ExtensionData.AddDVPortgroup(@($spec))
                    }
                    Write-Step "  $($act.ToLower()) $final  <- $srcTxt : $txt" 'Green'
                    Add-Report $clusterName $sw.Vds $final $act 'Done' $detail
                } catch { Add-Finding $clusterName $sw.Vds $final "  $act $final failed: $($_.Exception.Message)"; Add-Report $clusterName $sw.Vds $final $act 'Failed' $_.Exception.Message }
            } else { Add-Report $clusterName $sw.Vds $final $act 'Planned' $detail }
        }

        # ---- optional: hosts without uplinks
        if ($AddHostsWithoutUplinks -and $vds) {
            foreach ($h in $hosts) {
                if (Get-VDSwitch -VMHost $h -Name $vds.Name -ErrorAction SilentlyContinue) { continue }
                if (Confirm-Action "host $($h.Name)" "add it to $($vds.Name) without physical adapters") {
                    try { Add-VDSwitchVMHost -VDSwitch $vds -VMHost $h | Out-Null; Add-Report $clusterName $vds.Name $h.Name 'Add host (no uplinks)' 'Done' '' }
                    catch { Add-Finding $clusterName $vds.Name $h.Name "  add $($h.Name) failed: $($_.Exception.Message)"; Add-Report $clusterName $vds.Name $h.Name 'Add host (no uplinks)' 'Failed' $_.Exception.Message }
                }
            }
        }
    }
}

# ------------------------------------------------------------------ main
$plan = Read-Plan
$planClusters = @($plan.Summary | Select-Object -ExpandProperty Cluster -Unique | Sort-Object)
if ($ListClusters) {
    foreach ($c in $planClusters) {
        $s = @($plan.Summary | Where-Object { $_.Cluster -eq $c })
        Write-Host "`n$c" -ForegroundColor Yellow
        foreach ($x in $s) { $n = @($plan.PortGroups | Where-Object { $_.Cluster -eq $c -and $_.SourceVss -eq $x.SourceVss }).Count; Write-Host ("   {0,-14} -> {1}   (v{2}, {3} port group(s))" -f $x.SourceVss, $x.Vds, $x.Version, $n) }
    }
    return
}
if (-not (Get-Module -Name VMware.VimAutomation.Vds)) { Import-Module VMware.VimAutomation.Vds -ErrorAction Stop }
if ($VCenter) {
    $c = @{ Server = $VCenter }; if ($Credential) { $c.Credential = $Credential }
    Connect-VIServer @c | Out-Null
} elseif (-not $global:DefaultVIServer) { throw 'Not connected to vCenter. Use -VCenter or Connect-VIServer first.' }
Write-Step "Connected to $($global:DefaultVIServer.Name) - one login for the whole session"
try { Start-Transcript -Path (Join-Path $ReportPath "vDS_session_$stamp.log") | Out-Null } catch {}

$vcClusters = @(Get-Cluster | Select-Object -ExpandProperty Name)
$state = @{}   # cluster -> 'dry-run done' / 'built' / 'build had failures'

function Save-Report([string]$clusterName, [string]$kind, [int]$from) {
    $rows = @(); if ($report.Count -gt $from) { $rows = @($report.GetRange($from, $report.Count - $from)) }
    $f = Join-Path $ReportPath ("vDS_{0}_{1}_{2}.csv" -f $kind, ($clusterName -replace '[^\w\-]', '_'), (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $rows | Export-Csv -Path $f -NoTypeInformation -Encoding UTF8
    return @{ File = $f; Rows = $rows }
}
function Show-Summary([string]$clusterName, $rows, $findings, [bool]$dry) {
    $cnt = { param($a, $s) @($rows | Where-Object { $_.Action -eq $a -and $_.Status -eq $s }).Count }
    $done = if ($dry) { 'Planned' } else { 'Done' }
    $sk = @($rows | Where-Object { $_.Status -eq 'Skipped' }); $np = @($rows | Where-Object { $_.Action -eq 'Not in plan' }); $fl = @($rows | Where-Object { $_.Status -eq 'Failed' })
    Write-Host ''
    Write-Host ("==================== {0}: {1} ====================" -f $(if ($dry) { 'DRY-RUN FINDINGS' } else { 'BUILD RESULT' }), $clusterName) -ForegroundColor Yellow
    Write-Host ("  vDS             : {0} {1}, {2} already exist" -f (& $cnt 'Create vDS' $(if ($dry) { 'Planned' } else { 'Created' })), $(if ($dry) { 'to create' } else { 'created' }), (& $cnt 'Create vDS' 'Exists'))
    Write-Host ("  dvPGs           : {0} {1}, {2} {3}, {4} already exist (left as is)" -f (& $cnt 'Create dvPG' $done), $(if ($dry) { 'to create' } else { 'created' }), (& $cnt 'Update dvPG' $done), $(if ($dry) { 'to update' } else { 'updated' }), (& $cnt 'Create dvPG' 'Exists'))
    $mg = @($findings | Where-Object { $_.Finding -match 'map to ONE dvPG' }).Count; $rn = @($findings | Where-Object { $_.Finding -match 'cluster suffix' }).Count
    if ($mg) { Write-Host ("  Merged          : {0} dvPG(s) built from several vSS port groups (created once)" -f $mg) -ForegroundColor DarkCyan }
    if ($rn) { Write-Host ("  Renamed         : {0} dvPG(s) get the suffix - the plan name is used by another vDS" -f $rn) -ForegroundColor DarkCyan }
    $px = @($rows | Where-Object { $_.Detail -match 'suffixed:' }).Count
    $lc = @($rows | Where-Object { $_.Action -in 'Create dvPG', 'Update dvPG' -and $_.Detail -match 'lower case:' }).Count
    if ($lc) { Write-Host ("  Lower case      : {0} dvPG name(s) changed to lower case" -f $lc) -ForegroundColor DarkCyan }
    if ($px) { Write-Host ("  Suffixed        : {0} dvPG(s) named '<name>{1}' (suffix for all port groups)" -f $px, $script:Naming.Suffix) -ForegroundColor DarkCyan }
    if ($AddHostsWithoutUplinks) { Write-Host ("  Hosts added     : {0} (without uplinks)" -f @($rows | Where-Object { $_.Action -eq 'Add host (no uplinks)' -and $_.Status -in 'Done', 'Planned' }).Count) }
    Write-Host ("  Skipped         : {0}" -f $sk.Count) -ForegroundColor $(if ($sk.Count) { 'DarkYellow' } else { 'Gray' })
    Write-Host ("  Not in plan     : {0}  (on the vSS but not in the Excel - {1})" -f $np.Count, $(if ($IncludeUnplanned) { 'will be created' } else { 'NOT created' })) -ForegroundColor $(if ($np.Count) { 'DarkYellow' } else { 'Gray' })
    if (-not $dry) { Write-Host ("  Failed          : {0}" -f $fl.Count) -ForegroundColor $(if ($fl.Count) { 'Red' } else { 'Gray' }) }
    Write-Host ("  Findings        : {0}" -f @($findings).Count) -ForegroundColor $(if (@($findings).Count) { 'DarkYellow' } else { 'Green' })
    $n = 0
    foreach ($f in $findings) { $n++; if ($n -gt 40) { Write-Host "    ... $(@($findings).Count - 40) more - see the CSV" -ForegroundColor DarkYellow; break }; Write-Host ("    {0,3}. {1}" -f $n, $f.Finding) -ForegroundColor DarkYellow }
    Write-Host '  No uplinks, VMkernels or VMs are moved by this script.' -ForegroundColor Gray
}

# is a vSS already migrated? = its vDS exists and every planned dvPG (or its "<cluster>-" variant) is on it
function Get-SwitchStatus([string]$clusterName, $sw) {
    $dc = Get-Datacenter -Cluster (Get-Cluster -Name $clusterName)
    $rows = @($plan.PortGroups | Where-Object { $_.Cluster -eq $clusterName -and $_.SourceVss -eq $sw.SourceVss })
    if ($SkipVMkernelPortGroups) { $rows = @($rows | Where-Object { $_.Type -ne 'VMkernel' }) }
    $names = @($rows | Select-Object -ExpandProperty DvPg -Unique)
    $vds = Get-VDSwitch -Name $sw.Vds -Location $dc -ErrorAction SilentlyContinue
    if (-not $vds) { return [pscustomobject]@{ State = 'new'; Have = 0; Total = $names.Count; Missing = $names; Text = 'not migrated (no vDS yet)' } }
    $have = @(Get-VDPortgroup -VDSwitch $vds -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name)
    # accept the plan name, "<name>-<cluster>" / "<name><current suffix>", and the older "<cluster>-<name>" form
    $sf = @("-$clusterName"); if ($script:Naming -and $script:Naming.Suffix) { $sf += $script:Naming.Suffix }
    $missing = @($names | Where-Object { $n0 = $_; $have -notcontains $n0 -and $have -notcontains "$clusterName-$n0" -and -not @($sf | Where-Object { $have -contains "$n0$_" }).Count })
    $ok = $names.Count - $missing.Count
    if (-not $missing.Count) { return [pscustomobject]@{ State = 'done'; Have = $ok; Total = $names.Count; Missing = @(); Text = "MIGRATED - vDS and all $($names.Count) dvPG(s) exist" } }
    return [pscustomobject]@{ State = 'partial'; Have = $ok; Total = $names.Count; Missing = $missing; Text = "partly migrated - vDS exists, $ok of $($names.Count) dvPG(s)" }
}

# ---- prerequisites, confirmed one by one before every build (printed in bold red)
$ESC = [char]27
function Write-RedBold([string]$text) {
    if ($Host.UI.SupportsVirtualTerminal) { Write-Host "$ESC[1;91m$text$ESC[0m" } else { Write-Host $text -ForegroundColor Red }
}
function Confirm-Prerequisites([string[]]$clusterNames) {
    # live state of the plan clusters in this vCenter: DRS level and hosts without SSH running
    $drsBad = @(); $drsAll = @(); $noSsh = @()
    foreach ($cn in $clusterNames) {
        $cl = Get-Cluster -Name $cn -ErrorAction SilentlyContinue; if (-not $cl) { continue }
        $lvl = if ($cl.DrsEnabled) { [string]$cl.DrsAutomationLevel } else { 'DRS disabled' }
        $drsAll += "${cn}: $lvl"; if ($lvl -notmatch '^Manual') { $drsBad += "${cn}: $lvl" }
        $noSsh += @(Get-VMHost -Location $cl | Where-Object { $_.ConnectionState -in 'Connected', 'Maintenance' } | Where-Object {
            -not (Get-VMHostService -VMHost $_ -ErrorAction SilentlyContinue | Where-Object { $_.Key -eq 'TSM-SSH' -and $_.Running }) } | Select-Object -ExpandProperty Name)
    }
    $clusterName = '(session)'
    $items = @(
        @{ T = 'vCenter backup is taken (file-based or image) and verified'; H = '' },
        @{ T = 'Trunk ports are configured on the physical switches for the new vDS uplinks (all required VLANs)'; H = '' },
        @{ T = 'DRS is set to Manual on the cluster(s) to be changed'; H = $(if ($drsBad.Count) { "NOT Manual - $($drsBad -join '; ')" } else { "current: $($drsAll -join '; ')" }) },
        @{ T = 'Critical VMs are backed up'; H = '' },
        @{ T = 'Network team is available during the change'; H = '' },
        @{ T = 'Out-of-band access to all hosts works (CIMC / iLO / iDRAC / BMC)'; H = '' },
        @{ T = 'SSH is enabled on the hosts'; H = $(if ($noSsh.Count) { "SSH not running on: $(($noSsh | Sort-Object -Unique) -join ', ')" } else { 'SSH running on all connected hosts of the plan clusters' }) },
        @{ T = 'Root password is available and validated for all hosts and vCenter'; H = '' }
    )
    Write-Host ''
    Write-RedBold "==================== PREREQUISITES - confirm before you continue ===================="
    Write-RedBold 'Confirm each item with Y. Any N ends the script. Nothing has been changed.'
    $ans = @()
    for ($i = 0; $i -lt $items.Count; $i++) {
        Write-Host ''
        Write-RedBold ("  {0}. {1}" -f ($i + 1), $items[$i].T)
        if ($items[$i].H) { Write-Host ("     ({0})" -f $items[$i].H) -ForegroundColor $(if ($items[$i].H -match 'NOT|not running') { 'Yellow' } else { 'DarkGray' }) }
        $a = ([string](Read-Host '     Confirmed? (Y/N)')).Trim()
        $ok = $a -match '^(y|yes)$'
        $ans += [pscustomobject]@{ Item = $items[$i].T; Answer = $(if ($ok) { 'Yes' } else { 'No' }); Check = $items[$i].H }
        if (-not $ok) {
            Write-RedBold "  NOT confirmed: $($items[$i].T) - the script stops here, nothing was changed."
            Add-Report $clusterName '' 'Prerequisites' 'Confirm prerequisites' 'Not confirmed' "$($items[$i].T)$(if ($items[$i].H) { " ($($items[$i].H))" })"
            return $false
        }
    }
    Add-Report $clusterName '' 'Prerequisites' 'Confirm prerequisites' 'Confirmed' (($ans | ForEach-Object { "$($_.Item): $($_.Answer)$(if ($_.Check) { " [$($_.Check)]" })" }) -join ' | ')
    Write-Host ''; Write-Step 'All prerequisites confirmed.' 'Green'
    return $true
}

# parse "1,3" / "1-3,5" / "A" into 0-based indexes; $null = invalid
function Read-Selection([string]$text, [int]$count) {
    if ($text -match '^(a|all)$') { return @(0..($count - 1)) }
    $idx = @()
    foreach ($part in ($text -split '[,; ]+' | Where-Object { $_ })) {
        if ($part -match '^(\d+)\s*-\s*(\d+)$') { $a = [int]$matches[1]; $b = [int]$matches[2]; if ($a -gt $b) { $a, $b = $b, $a }; $idx += ($a - 1)..($b - 1) }
        elseif ($part -match '^\d+$') { $idx += ([int]$part - 1) }
        else { return $null }
    }
    $idx = @($idx | Sort-Object -Unique)
    if (-not $idx.Count -or @($idx | Where-Object { $_ -lt 0 -or $_ -ge $count }).Count) { return $null }
    return $idx
}

# ---------------- prerequisites: once, at the start, before any dry-run option
$pcl = @($planClusters | Where-Object { $vcClusters -contains $_ })
$r0 = $report.Count
$okPre = Confirm-Prerequisites $pcl
$null = Save-Report 'session' 'prerequisites' $r0
if (-not $okPre) {
    try { Stop-Transcript | Out-Null } catch {}
    Write-Step "Session ended - prerequisites not confirmed. Log: $(Join-Path $ReportPath "vDS_session_$stamp.log")" 'Yellow'
    return
}

# ---------------- conflicting dvPG names across the WHOLE plan (per datacenter): suffixed on every vDS that uses them
$script:PlanConflicts = @{}
$seen = @{}
foreach ($cn in $pcl) {
    $dcx = Get-Datacenter -Cluster (Get-Cluster -Name $cn)
    $rowsC = @($plan.PortGroups | Where-Object { $_.Cluster -eq $cn }); if ($SkipVMkernelPortGroups) { $rowsC = @($rowsC | Where-Object { $_.Type -ne 'VMkernel' }) }
    foreach ($r in $rowsC) { $k = "$($dcx.Id)|$($r.DvPg.ToLower())"; if (-not $seen.ContainsKey($k)) { $seen[$k] = New-Object System.Collections.Generic.List[string] }; if (-not $seen[$k].Contains($r.Vds)) { $seen[$k].Add($r.Vds) } }
}
foreach ($k in @($seen.Keys)) { if ($seen[$k].Count -gt 1) { $script:PlanConflicts[$k] = @($seen[$k]) } }
if ($script:PlanConflicts.Count) {
    Write-Host "`nPort group names used on more than one vDS in the plan (same datacenter) - with suffix mode [1] they get the cluster suffix on EVERY vDS:" -ForegroundColor Yellow
    foreach ($k in @($script:PlanConflicts.Keys | Sort-Object)) {
        $nm = @($plan.PortGroups | Where-Object { $_.DvPg.ToLower() -eq $k.Split('|', 2)[1] } | Select-Object -First 1).DvPg
        Write-Host ("  {0,-34} on {1}" -f $nm, ($script:PlanConflicts[$k] -join ', ')) -ForegroundColor DarkYellow
    }
} else { Write-Step 'No port group name is planned on more than one vDS.' 'DarkCyan' }

# migration progress per cluster (from vCenter) for the menu; refreshed after a build
$progress = @{}
function Update-Progress([string]$cn) {
    $sw = @($plan.Summary | Where-Object { $_.Cluster -eq $cn }); if (-not $sw.Count -or $vcClusters -notcontains $cn) { return }
    $d = @($sw | Where-Object { (Get-SwitchStatus $cn $_).State -eq 'done' }).Count
    $progress[$cn] = if ($d -eq $sw.Count) { 'all vSS migrated' } elseif ($d) { "$d of $($sw.Count) vSS migrated" } else { '' }
}
Write-Step 'checking migration progress of the plan clusters...' 'DarkCyan'
foreach ($cn in $planClusters) { Update-Progress $cn }

$namingBy = @{}
$script:Naming = @{ Suffix = ''; Mode = 'Conflict' }
$pre = $Cluster
while ($true) {
    # ---------------- cluster menu
    if ($pre) { $sel = @($pre)[0]; $pre = $null }
    else {
        Write-Host "`nClusters in the plan  (vCenter $($global:DefaultVIServer.Name))" -ForegroundColor Yellow
        for ($i = 0; $i -lt $planClusters.Count; $i++) {
            $cn = $planClusters[$i]; $nv = @($plan.Summary | Where-Object { $_.Cluster -eq $cn }).Count
            $st = if ($vcClusters -notcontains $cn) { 'not in this vCenter' } else { (@($progress[$cn], $state[$cn]) | Where-Object { $_ }) -join '; ' }
            Write-Host ("  [{0}] {1,-30} {2} vDS  {3}" -f ($i + 1), $cn, $nv, $(if ($st) { "($st)" } else { '' }))
        }
        $ans = ([string](Read-Host "Select a cluster number, or Q to quit")).Trim()
        if ($ans -match '^(q|quit|exit)$') { break }
        if ($ans -notmatch '^\d+$' -or [int]$ans -lt 1 -or [int]$ans -gt $planClusters.Count) { Write-Host 'Not a valid choice.' -ForegroundColor Red; continue }
        $sel = $planClusters[[int]$ans - 1]
    }
    if ($planClusters -notcontains $sel) { Write-Host "Cluster '$sel' is not in the plan." -ForegroundColor Red; continue }
    if ($vcClusters -notcontains $sel) { Write-Host "Cluster '$sel' is not in vCenter $($global:DefaultVIServer.Name)." -ForegroundColor Red; continue }

    # ---------------- dvPG name suffix for this cluster (used by the dry-run AND the build)
    $prevN = $namingBy[$sel]
    $defP = if ($prevN) { $prevN.Raw } elseif ($PgSuffix) { $PgSuffix } else { $sel }
    $defM = if ($prevN) { $prevN.Mode } elseif ($SuffixMode) { $SuffixMode } else { 'Conflict' }
    Write-Host "`ndvPG name suffix for $sel" -ForegroundColor Yellow
    $pIn = ([string](Read-Host "  Suffix [$defP]  ('-' is added automatically, e.g. VM Network-$defP)")).Trim()
    $raw = if (-not $pIn) { $defP } else { $pIn }
    $raw = $raw.Trim('-', '_', ' '); if (-not $raw) { $raw = $sel }
    $mNum = @{ Conflict = '1'; All = '2' }[$defM]
    $mIn = ([string](Read-Host "  Use it for: [1] only CONFLICTING names (planned on more than one vDS, or already used in vCenter) - on every vDS  [2] ALL port groups  [$mNum]")).Trim()
    if (-not $mIn) { $mIn = $mNum }
    $mode = switch ($mIn) { '1' { 'Conflict' } '2' { 'All' } default { $null } }
    if (-not $mode) { Write-Host "Invalid choice '$mIn' - enter 1 or 2." -ForegroundColor Red; continue }
    $pref = "-$raw"
    $script:Naming = @{ Suffix = $pref; Mode = $mode }; $namingBy[$sel] = @{ Raw = $raw; Mode = $mode }
    Write-Step ("  naming: {0}{1}" -f $(if ($KeepCase) { '' } else { 'all dvPG names in lower case; ' }), $(switch ($mode) { 'All' { "every dvPG becomes '<name>${pref}'" } 'Conflict' { "'<name>${pref}' only where the name is planned on more than one vDS or already used" } })) 'DarkCyan'

    # ---------------- choose the standard switches for the dry-run
    $swAll = @($plan.Summary | Where-Object { $_.Cluster -eq $sel })
    Write-Step "checking which standard switches of $sel are already migrated..." 'DarkCyan'
    $stat = @{}; foreach ($x in $swAll) { $stat[$x.SourceVss] = Get-SwitchStatus $sel $x }
    Write-Host "`nStandard switches of $sel in the plan:" -ForegroundColor Yellow
    for ($i = 0; $i -lt $swAll.Count; $i++) {
        $x = $swAll[$i]; $s1 = $stat[$x.SourceVss]; $pr = @($plan.PortGroups | Where-Object { $_.Cluster -eq $sel -and $_.SourceVss -eq $x.SourceVss })
        $col = switch ($s1.State) { 'done' { 'Green' } 'partial' { 'DarkYellow' } default { 'Gray' } }
        Write-Host ("  [{0}] {1,-12} -> {2,-34} {3} port group(s) -> {4} dvPG(s)   {5}" -f ($i + 1), $x.SourceVss, $x.Vds, $pr.Count, @($pr | Select-Object -ExpandProperty DvPg -Unique).Count, $s1.Text) -ForegroundColor $col
    }
    $open = @(0..($swAll.Count - 1) | Where-Object { $UpdateExisting -or $stat[$swAll[$_].SourceVss].State -ne 'done' })
    if (-not $open.Count) { Write-Step "All standard switches of $sel are already migrated - nothing to dry-run or build. (Use -UpdateExisting to re-apply settings.)" 'Green'; $state[$sel] = 'all switches migrated'; continue }
    $pick = ([string](Read-Host "Select switch(es) for the DRY-RUN - e.g. 1,3 or 1-3,5 or A for all not yet migrated; Enter = back")).Trim()
    if (-not $pick) { continue }
    $idx = if ($pick -match '^(a|all)$') { $open } else { Read-Selection $pick $swAll.Count }
    if ($null -eq $idx) { Write-Host "Invalid selection '$pick' - use numbers from the list, e.g. 1,3 or 1-3,5." -ForegroundColor Red; continue }
    $skipDone = @($idx | Where-Object { $open -notcontains $_ })
    foreach ($k in $skipDone) { Write-Step "  $($swAll[$k].SourceVss) is already migrated ($($swAll[$k].Vds) with all dvPGs) - skipped" 'Green' }
    $idx = @($idx | Where-Object { $open -contains $_ })
    if (-not $idx.Count) { Write-Step 'Nothing left to do for the selection - back to the cluster list.' 'Green'; continue }
    $dryVss = @($idx | ForEach-Object { $swAll[$_].SourceVss })

    # ---------------- mandatory dry-run (selected switches only)
    Write-Step "DRY-RUN for $sel ($($dryVss -join ', ')) - nothing will be changed" 'Yellow'
    $script:DryRun = $true; $fFrom = $script:Findings.Count; $rFrom = $report.Count
    try { Invoke-Cluster $sel $plan $dryVss } catch { Add-Finding $sel '' $sel "Dry-run stopped: $($_.Exception.Message)" }
    $fd = @(); if ($script:Findings.Count -gt $fFrom) { $fd = @($script:Findings.GetRange($fFrom, $script:Findings.Count - $fFrom)) }
    $saved = Save-Report $sel 'dryrun' $rFrom
    Show-Summary $sel $saved.Rows $fd $true
    Write-Step "Dry-run details: $($saved.File)" 'Yellow'
    $state[$sel] = 'dry-run done'
    if (@($fd | Where-Object { $_.Finding -match '^Dry-run stopped' }).Count) { Write-Host 'The dry-run did not finish - fix the problem above and run it again.' -ForegroundColor Red; continue }

    # ---------------- build selection: all dry-run switches, or a subset of them
    $swList = @($swAll | Where-Object { $dryVss -contains $_.SourceVss })
    Write-Host "`nDry-run switches of ${sel}:" -ForegroundColor Yellow
    for ($i = 0; $i -lt $swList.Count; $i++) {
        $x = $swList[$i]; $rr = @($saved.Rows | Where-Object { $_.vDS -eq $x.Vds })
        $nc = @($rr | Where-Object { $_.Action -in 'Create dvPG', 'Update dvPG' -and $_.Status -eq 'Planned' }).Count
        $ne = @($rr | Where-Object { $_.Status -eq 'Exists' -and $_.Action -eq 'Create dvPG' }).Count
        $vx = if (@($rr | Where-Object { $_.Action -eq 'Create vDS' -and $_.Status -eq 'Exists' }).Count) { 'vDS exists' } else { 'new vDS' }
        $nf = @($fd | Where-Object { $_.vDS -eq $x.Vds }).Count
        Write-Host ("  [{0}] {1,-12} -> {2,-34} {3}; {4} dvPG to create, {5} exist; {6} finding(s)" -f ($i + 1), $x.SourceVss, $x.Vds, $vx, $nc, $ne, $nf)
    }
    $pick = ([string](Read-Host "Switch(es) to BUILD - Enter = all $($swList.Count) above, or a subset e.g. 1,3 or 1-2; B = back")).Trim()
    if ($pick -match '^(b|back)$') { continue }
    if (-not $pick) { $idx = @(0..($swList.Count - 1)) }
    else { $idx = Read-Selection $pick $swList.Count; if ($null -eq $idx) { Write-Host "Invalid selection '$pick' - use numbers from the dry-run list." -ForegroundColor Red; continue } }
    $chosen = @($idx | ForEach-Object { $swList[$_].SourceVss })
    $chosenVds = @($idx | ForEach-Object { $swList[$_].Vds })
    $fdSel = @($fd | Where-Object { -not $_.vDS -or $chosenVds -contains $_.vDS })
    Write-Host ("`nSelected: {0}" -f (($idx | ForEach-Object { "$($swList[$_].SourceVss) -> $($swList[$_].Vds)" }) -join ', ')) -ForegroundColor Yellow
    Write-Host ("Findings for the selection: {0}" -f $fdSel.Count) -ForegroundColor $(if ($fdSel.Count) { 'DarkYellow' } else { 'Green' })
    $n = 0; foreach ($f in $fdSel) { $n++; if ($n -gt 30) { Write-Host "  ... $($fdSel.Count - 30) more - see the CSV" -ForegroundColor DarkYellow; break }; Write-Host ("  {0,3}. {1}" -f $n, $f.Finding) -ForegroundColor DarkYellow }

    # ---------------- acknowledgement
    $ack = [string](Read-Host "`nReview the findings above (and the CSV). Type ACK to acknowledge them, or press Enter to go back")
    if ($ack.Trim() -ne 'ACK') { Write-Step 'Not acknowledged - nothing created. Back to the cluster list.' 'DarkYellow'; continue }

    # ---------------- build option (only after a dry-run + ACK)
    $choice = ([string](Read-Host "[C] Create $($chosen.Count) vDS ($($chosen -join ', ')) and their port groups for '$sel' now   [B] Back   [Q] Quit")).Trim()
    if ($choice -match '^(q|quit)$') { break }
    if ($choice -notmatch '^(c|create)$') { continue }
    $script:DryRun = $false; $fFrom = $script:Findings.Count; $rFrom = $report.Count
    Write-Step "BUILD for $sel" 'Yellow'
    try { Invoke-Cluster $sel $plan $chosen } catch { Add-Finding $sel '' $sel "Build stopped: $($_.Exception.Message)" }
    finally { $script:DryRun = $true }
    $fd = @(); if ($script:Findings.Count -gt $fFrom) { $fd = @($script:Findings.GetRange($fFrom, $script:Findings.Count - $fFrom)) }
    $saved = Save-Report $sel 'build' $rFrom
    Show-Summary $sel $saved.Rows $fd $false
    Write-Step "Build details: $($saved.File)" 'Yellow'
    Update-Progress $sel
    $state[$sel] = if (@($saved.Rows | Where-Object { $_.Status -eq 'Failed' }).Count -or @($fd | Where-Object { $_.Finding -match '^Build stopped' }).Count) { "build had failures: $($chosen -join ', ')" } else { "built: $($chosen -join ', ')" }
}
try { Stop-Transcript | Out-Null } catch {}
Write-Step "Session ended. Log: $(Join-Path $ReportPath "vDS_session_$stamp.log")" 'Yellow'
Write-Step 'No uplinks, VMkernels or VMs were moved - migrate them manually per cluster.' 'Yellow'
