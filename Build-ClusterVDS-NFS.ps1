<#
.SYNOPSIS
    Builds a vSphere cluster end to end with PowerCLI:
      1. Creates (or reuses) a Datacenter and Cluster (DRS, optional HA)
      2. Adds ESXi hosts to the cluster
      3. Creates 2 x vDS with distributed port groups
      4. Adds hosts to both vDS and migrates uplinks
      5. Migrates VMkernel adapters (vmk0 etc.) from vSS to distributed port groups
      6. Creates a dedicated NFS dvPortGroup and a VMkernel adapter per host with a static IP
      7. Mounts an NFS datastore on every host
      0. PRECHECK first: hosts that already have an NFS VMkernel adapter are left untouched
         (no cluster join, no vDS/uplink/VMkernel changes, no NFS adapter, no mount).
         An existing NFS datastore with the same name must point to the configured export.

.DESIGN (default - change in the CONFIGURATION block)
      vDS-01 (Mgmt/vMotion/VM)  : vmnic0, vmnic1  -> DVPG-Mgmt, DVPG-vMotion, DVPG-VM
      vDS-02 (Storage)          : vmnic2, vmnic3  -> DVPG-NFS (MTU 9000)

    VMkernel migration is done safely: the spare uplink moves first, then the last uplink
    moves together with the VMkernel adapters in a single operation, so host management
    connectivity is never lost.

.REQUIREMENTS
    - VMware PowerCLI 12.0+
    - All hosts use the same root password (prompted once)
    - VLAN IDs below MUST match what the physical switch ports carry, especially Mgmt
    - Jumbo frames (MTU 9000) must be enabled end to end if you keep MTU 9000 for NFS

.EXAMPLE
    .\Build-ClusterVDS-NFS.ps1
#>

[CmdletBinding()]
param()

#region ===================== CONFIGURATION - EDIT THIS SECTION =====================

$Config = @{
    # --- vCenter ---
    vCenterServer = "site-a-vcsa.arkvcfimp.kodevirtual.com"
    vCenterUser   = "administrator@vsphere.local"

    # --- Datacenter / Cluster ---
    Datacenter    = "site-a-dc01"
    Cluster       = "site-a-cl01"
    EnableDRS     = $true
    DRSLevel      = "FullyAutomated"      # Manual | PartiallyAutomated | FullyAutomated
    EnableHA      = $true                 # Enabled at the end, after NFS storage is mounted

    # --- ESXi hosts (FQDN or IP) ---
    Hosts = @(
        "site-a-esx-01.arkvcfimp.kodevirtual.com"
        "site-a-esx-02.arkvcfimp.kodevirtual.com"
        "site-a-esx-03.arkvcfimp.kodevirtual.com"
    )

    # --- Distributed switches ---
    VDSwitches = @(
        @{
            Name         = "vDS-01-Mgmt"
            Mtu          = 9000
            Uplinks      = 2
            PhysicalNics = @("vmnic0", "vmnic1")   # vmnic0 should be the one currently carrying vmk0
            PortGroups   = @(
                @{ Name = "DVPG-Mgmt";    VlanId = 2100 }   # MUST match current management VLAN
                @{ Name = "DVPG-vMotion"; VlanId = 2102 }
                @{ Name = "DVPG-NFS";     VlanId = 2107 }
            )
        }
        @{
            Name         = "vDS-02-WLD"
            Mtu          = 9000
            Uplinks      = 2
            PhysicalNics = @("vmnic2", "vmnic3")
            PortGroups   = @(
                @{ Name = "Test-PG"; VlanId = 2104 }
            )
        }
    )

    # --- VMkernel migration: existing vmk -> distributed port group (on vDS-01) ---
    VmkMigration = @{
        "vmk0" = "DVPG-Mgmt"
        # "vmk1" = "DVPG-vMotion"     # Uncomment if hosts already have a vMotion vmk on the vSS
    }
    RemoveStandardSwitch = $true          # Remove vSwitch0 after migration if it has no VMs and no vmks left

    # --- NFS VMkernel (dedicated, one IP per host) ---
    NfsVDSwitch   = "vDS-01-Mgmt"
    NfsPortGroup  = "DVPG-NFS"
    NfsSubnetMask = "255.255.255.0"
    NfsVmkMtu     = 9000
    NfsVmkIPs = @{
        "site-a-esx-01.arkvcfimp.kodevirtual.com" = "172.21.17.11"
        "site-a-esx-02.arkvcfimp.kodevirtual.com" = "172.21.17.12"
        "site-a-esx-03.arkvcfimp.kodevirtual.com" = "172.21.17.13"   # Duplicate host key in the source values - confirm the host name
    }

    # --- NFS datastore ---
    NfsDatastoreName = "nfs-store1"
    NfsServer        = "172.21.17.10"     # For NFS 4.1 multipath: comma separated "ip1,ip2"
    NfsExportPath    = "/mnt/vcf"
    NfsVersion       = "3"                # "3" or "4.1"
    NfsReadOnly      = $false
}

#endregion ===========================================================================

$ErrorActionPreference = "Stop"

function Write-Step  { param($Msg) Write-Host "`n==> $Msg" -ForegroundColor Cyan }
function Write-Ok    { param($Msg) Write-Host "    [OK] $Msg" -ForegroundColor Green }
function Write-Skip  { param($Msg) Write-Host "    [SKIP] $Msg" -ForegroundColor DarkGray }
function Write-Warn2 { param($Msg) Write-Host "    [WARN] $Msg" -ForegroundColor Yellow }

#region ===================== PRE-CHECKS & CONNECT =====================

Write-Step "Pre-checks"
Import-Module VMware.VimAutomation.Core, VMware.VimAutomation.Vds -ErrorAction Stop | Out-Null
Write-Ok "PowerCLI modules loaded"

foreach ($h in $Config.Hosts) {
    if (-not $Config.NfsVmkIPs.ContainsKey($h)) { throw "No NFS VMkernel IP defined for host $h in NfsVmkIPs." }
}
$allPgNames = $Config.VDSwitches.PortGroups.Name
foreach ($pg in $Config.VmkMigration.Values + $Config.NfsPortGroup) {
    if ($allPgNames -notcontains $pg) { throw "Port group '$pg' is referenced but not defined in VDSwitches." }
}
Write-Ok "Configuration is consistent"

$vcCred   = Get-Credential -UserName $Config.vCenterUser -Message "vCenter credentials"
$hostCred = Get-Credential -UserName "root" -Message "ESXi root credentials (same for all hosts)"

Write-Step "Connecting to vCenter $($Config.vCenterServer)"
Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -ParticipateInCEIP $false -Scope Session -Confirm:$false | Out-Null
$vc = Connect-VIServer -Server $Config.vCenterServer -Credential $vcCred
Write-Ok "Connected to $($vc.Name) (vCenter $($vc.Version))"

#endregion

try {
    #region ===================== 0. PRECHECK EXISTING STATE =====================

    Write-Step "Precheck: existing NFS datastore and NFS VMkernel adapters"

    $nfsFirstServer = ($Config.NfsServer -split ',')[0].Trim()
    $existingDs = Get-Datastore -Name $Config.NfsDatastoreName -ErrorAction SilentlyContinue
    if ($existingDs) {
        $remote = $existingDs.ExtensionData.Info.Nas
        if ($remote.RemoteHost -ne $nfsFirstServer -or $remote.RemotePath -ne $Config.NfsExportPath) {
            throw "Datastore '$($Config.NfsDatastoreName)' already exists but points to $($remote.RemoteHost):$($remote.RemotePath). Expected $($nfsFirstServer):$($Config.NfsExportPath). Rename or remove it first."
        }
        Write-Ok "Datastore $($Config.NfsDatastoreName) exists and points to $($nfsFirstServer):$($Config.NfsExportPath)"
    } else {
        Write-Ok "Datastore $($Config.NfsDatastoreName) not found - will be mounted on configured hosts"
    }

    $hostsToConfigure = @()
    $hostsSkipped     = @()
    foreach ($h in $Config.Hosts) {
        $existingHost = Get-VMHost -Name $h -ErrorAction SilentlyContinue
        $nfsVmk = $null
        if ($existingHost) {
            $nfsVmk = Get-VMHostNetworkAdapter -VMHost $existingHost -VMKernel -ErrorAction SilentlyContinue |
                      Where-Object { $_.PortGroupName -eq $Config.NfsPortGroup -or $_.IP -eq $Config.NfsVmkIPs[$h] } |
                      Select-Object -First 1
        }
        if ($nfsVmk) {
            $hostsSkipped += $h
            Write-Skip "$h already has NFS VMkernel $($nfsVmk.Name) ($($nfsVmk.IP) on $($nfsVmk.PortGroupName)) - host left untouched"
        } else {
            $hostsToConfigure += $h
            Write-Ok "$h needs configuration"
        }
    }
    Write-Host "  Configure: $(if ($hostsToConfigure) { $hostsToConfigure -join ', ' } else { 'none' })"
    Write-Host "  Skip:      $(if ($hostsSkipped) { $hostsSkipped -join ', ' } else { 'none' })"

    #endregion

    #region ===================== 1. DATACENTER & CLUSTER =====================

    Write-Step "Datacenter and cluster"
    $dc = Get-Datacenter -Name $Config.Datacenter -ErrorAction SilentlyContinue
    if (-not $dc) {
        $dc = New-Datacenter -Name $Config.Datacenter -Location (Get-Folder -NoRecursion)
        Write-Ok "Created datacenter $($dc.Name)"
    } else { Write-Skip "Datacenter $($dc.Name) already exists" }

    $cluster = Get-Cluster -Name $Config.Cluster -Location $dc -ErrorAction SilentlyContinue
    if (-not $cluster) {
        $clParams = @{ Name = $Config.Cluster; Location = $dc }
        if ($Config.EnableDRS) { $clParams.DrsEnabled = $true; $clParams.DrsAutomationLevel = $Config.DRSLevel }
        $cluster = New-Cluster @clParams
        Write-Ok "Created cluster $($cluster.Name) (DRS: $($Config.EnableDRS))"
    } else { Write-Skip "Cluster $($cluster.Name) already exists" }

    #endregion

    #region ===================== 2. ADD HOSTS =====================

    Write-Step "Adding hosts to $($cluster.Name)"
    $vmHosts = @()
    foreach ($h in $hostsToConfigure) {
        $vmh = Get-VMHost -Name $h -ErrorAction SilentlyContinue
        if (-not $vmh) {
            $vmh = Add-VMHost -Name $h -Location $cluster -Credential $hostCred -Force -Confirm:$false
            Write-Ok "Added $h"
        } elseif ($vmh.Parent.Name -ne $cluster.Name) {
            throw "Host $h already exists in '$($vmh.Parent.Name)', not in $($cluster.Name). Move it manually first."
        } else { Write-Skip "$h already in cluster" }

        if ($vmh.ConnectionState -ne 'Connected' -and $vmh.ConnectionState -ne 'Maintenance') {
            throw "Host $h is $($vmh.ConnectionState)."
        }
        $vmHosts += $vmh
    }

    #endregion

    #region ===================== 3. CREATE vDS & PORT GROUPS =====================

    Write-Step "Creating distributed switches and port groups"
    $vdsObjects = @{}
    foreach ($s in $Config.VDSwitches) {
        $vds = Get-VDSwitch -Name $s.Name -Location $dc -ErrorAction SilentlyContinue
        if (-not $vds) {
            $vds = New-VDSwitch -Name $s.Name -Location $dc -NumUplinkPorts $s.Uplinks -Mtu $s.Mtu `
                                -LinkDiscoveryProtocol LLDP -LinkDiscoveryProtocolOperation Both
            Write-Ok "Created $($vds.Name) (MTU $($s.Mtu), $($s.Uplinks) uplinks, version $($vds.Version))"
        } else { Write-Skip "$($vds.Name) already exists" }
        $vdsObjects[$s.Name] = $vds

        foreach ($pg in $s.PortGroups) {
            if (Get-VDPortgroup -VDSwitch $vds -Name $pg.Name -ErrorAction SilentlyContinue) {
                Write-Skip "Port group $($pg.Name) already exists"; continue
            }
            $pgParams = @{ VDSwitch = $vds; Name = $pg.Name; NumPorts = 128 }
            if ($pg.VlanId -gt 0) { $pgParams.VlanId = $pg.VlanId }
            New-VDPortgroup @pgParams | Out-Null
            Write-Ok "Created $($pg.Name) on $($vds.Name) (VLAN $($pg.VlanId))"
        }
    }

    #endregion

    #region ===================== 4 & 5. ADD HOSTS TO vDS, MIGRATE UPLINKS + VMKs =====================

    Write-Step "Adding hosts to vDS and migrating uplinks / VMkernel adapters"
    foreach ($vmh in $vmHosts) {
        Write-Host "  Host: $($vmh.Name)" -ForegroundColor White

        foreach ($s in $Config.VDSwitches) {
            $vds = $vdsObjects[$s.Name]

            if (-not (Get-VDSwitch -VMHost $vmh | Where-Object Name -eq $vds.Name)) {
                Add-VDSwitchVMHost -VDSwitch $vds -VMHost $vmh -Confirm:$false
                Write-Ok "Joined $($vds.Name)"
            } else { Write-Skip "Already a member of
