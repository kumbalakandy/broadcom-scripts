<#
.SYNOPSIS
  Clone the segmentation lab VMs from an Ubuntu template and hand each one its cloud-init files.

.DESCRIPTION
  Reads lab-plan.json and the cloud-init folder (from make_cloudinit.py). For every VM:
    1. clones it from the template (a few at a time)
    2. sets CPU / memory (DB servers bigger) and connects network adapter 1 to the VM's NSX segment
    3. writes its cloud-init metadata (static IP, gateway, hostname) and user data (runs install.sh) into
       guestinfo.metadata / guestinfo.userdata, base64 encoded; cloud-init's VMware datasource reads them on first boot
    4. powers it on, then waits for the planned IP to show in VMware Tools
  No vCenter customization spec is used. The template must be prepared as in the README (cloud-init reset, open-vm-tools).
  Needs PowerShell 7 and VCF PowerCLI for vSphere 9.x (Install-Module VCF.PowerCLI -Scope CurrentUser).

.EXAMPLE
  ./New-SeglabVMs.ps1 -VCenter vc01.corp.local -Template ubuntu-seglab -Cluster site-a-cl01 -Datastore ds01 -WhatIf
  ./New-SeglabVMs.ps1 -VCenter vc01.corp.local -Template ubuntu-seglab -Cluster site-a-cl01 -Datastore ds01
  ./New-SeglabVMs.ps1 ... -Environment prod                 # only the Production VMs
  ./New-SeglabVMs.ps1 ... -Name prod-db01, 'dev-*'          # by name (wildcards)
  ./New-SeglabVMs.ps1 ... -Remove                           # power off and delete the plan's VMs
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory)] [string] $VCenter,
    [pscredential] $Credential,
    [Parameter(Mandatory)] [string] $Template,
    [Parameter(Mandatory)] [string] $Cluster,
    [Parameter(Mandatory)] [string] $Datastore,
    [string] $Folder = 'seglab',
    [string] $PlanPath = (Join-Path $PSScriptRoot 'lab-plan.json'),
    [string] $CloudInitDir = (Join-Path $PSScriptRoot 'cloud-init'),
    [string[]] $Name = @('*'),
    [ValidateSet('prod', 'dev', 'stg')] [string[]] $Environment,
    [int] $WebAppCpu = 1, [int] $WebAppMemoryGB = 1,
    [int] $DbCpu = 2, [int] $DbMemoryGB = 2,
    [ValidateRange(1, 10)] [int] $Parallel = 4,
    [int] $WaitMinutes = 10,
    [switch] $Recreate,
    [switch] $Remove,
    [switch] $NoPowerOn,
    [switch] $IgnoreCertificate
)
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------- plan and files
$plan = Get-Content -Raw -Path $PlanPath | ConvertFrom-Json
$vms = foreach ($e in $plan.environments) {
    if ($Environment -and $e.key -notin $Environment) { continue }
    foreach ($v in $e.vms) {
        if (-not ($Name | Where-Object { $v.name -like $_ })) { continue }
        [pscustomobject]@{ Name = $v.name; Env = $e.key; Role = $v.role; Ip = $v.ip; Segment = $v.segment
                           Cpu = $(if ($v.role -eq 'db') { $DbCpu } else { $WebAppCpu }); MemoryGB = $(if ($v.role -eq 'db') { $DbMemoryGB } else { $WebAppMemoryGB }) }
    }
}
if (-not $vms) { throw "No VMs in $PlanPath match -Name $($Name -join ', ')$(if ($Environment) { " and -Environment $($Environment -join ', ')" })." }
if (-not $Remove) {
    $missing = $vms | Where-Object { -not (Test-Path (Join-Path $CloudInitDir "$($_.Name)-metadata.yaml")) -or -not (Test-Path (Join-Path $CloudInitDir "$($_.Name)-userdata.yaml")) }
    if ($missing) { throw "Cloud-init files missing for $($missing.Name -join ', ') in $CloudInitDir. Run: python3 make_cloudinit.py" }
}
function Get-B64([string] $path) { [Convert]::ToBase64String([IO.File]::ReadAllBytes($path)) }

# ---------------------------------------------------------------- vCenter
# vSphere 9.x needs VCF PowerCLI (module VCF.PowerCLI, PowerShell 7); VMware.PowerCLI 13.x is for vSphere 8 and earlier
if (-not (Get-Command Connect-VIServer -ErrorAction SilentlyContinue)) {
    if (Get-Module -ListAvailable VCF.PowerCLI) { Import-Module VCF.PowerCLI } else { Import-Module VMware.VimAutomation.Core }
}
if ($PSVersionTable.PSVersion.Major -lt 7) { Write-Warning "This is Windows PowerShell $($PSVersionTable.PSVersion). For vSphere 9.x use PowerShell 7 (pwsh) with VCF.PowerCLI." }
if ($IgnoreCertificate) { Set-PowerCLIConfiguration -InvalidCertificateAction Ignore -Scope Session -Confirm:$false | Out-Null }
$conn = if ($Credential) { Connect-VIServer -Server $VCenter -Credential $Credential } else { Connect-VIServer -Server $VCenter }
try {
    # one object each: a name that matches two objects makes New-VM fail with "Parameter set cannot be resolved"
    $cl = @(Get-Cluster -Name $Cluster)
    if ($cl.Count -gt 1) { Write-Warning "$($cl.Count) clusters are called '$Cluster'; using the first ($($cl[0].Uid))." }
    $cl = $cl[0]
    $existing = @{}; foreach ($v in $vms) { $vm = Get-VM -Name $v.Name -ErrorAction SilentlyContinue; if ($vm) { $existing[$v.Name] = $vm } }

    # ------------------------------------------------------------ remove
    if ($Remove -or $Recreate) {
        $gone = $vms | Where-Object { $existing.ContainsKey($_.Name) }
        foreach ($v in $gone) {
            if ($PSCmdlet.ShouldProcess($v.Name, 'Power off and delete VM')) {
                $vm = $existing[$v.Name]
                if ($vm.PowerState -eq 'PoweredOn') { Stop-VM -VM $vm -Confirm:$false | Out-Null }
                Remove-VM -VM $vm -DeletePermanently -Confirm:$false
                $existing.Remove($v.Name)
                Write-Host "deleted  $($v.Name)"
            }
        }
        if ($Remove) { return }
    }

    $dc = Get-Datacenter -Cluster $cl | Select-Object -First 1
    $tpl = @(Get-Template -Name $Template -Location $dc -ErrorAction SilentlyContinue)
    if (-not $tpl) { $tpl = @(Get-Template -Name $Template) }
    if ($tpl.Count -gt 1) { Write-Warning "$($tpl.Count) templates are called '$Template'; using the first ($($tpl[0].Uid))." }
    $tpl = $tpl[0]
    $ds = @(Get-Datastore -Name $Datastore -RelatedObject $cl -ErrorAction SilentlyContinue)
    if (-not $ds) { $ds = @(Get-Datastore -Name $Datastore -ErrorAction SilentlyContinue) }
    if (-not $ds) { $ds = @(Get-DatastoreCluster -Name $Datastore) }
    if ($ds.Count -gt 1) { Write-Warning "$($ds.Count) datastores are called '$Datastore'; using the first ($($ds[0].Uid))." }
    $ds = $ds[0]
    $fld = Get-Folder -Name $Folder -Type VM -Location $dc -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $fld -and $PSCmdlet.ShouldProcess($Folder, 'Create VM folder')) { $fld = New-Folder -Name $Folder -Location (Get-Folder -Name vm -Type VM -Location $dc | Select-Object -First 1) }
    # NSX segments show up as port groups on the cluster's distributed switch (or as opaque networks on N-VDS)
    $host1 = Get-VMHost -Location $cl | Select-Object -First 1
    $vds = Get-VDSwitch -VMHost $host1 -ErrorAction SilentlyContinue

    $todo = @($vms | Where-Object { -not $existing.ContainsKey($_.Name) })
    $vms | Where-Object { $existing.ContainsKey($_.Name) } | ForEach-Object { Write-Host "skip     $($_.Name) (already exists; -Recreate replaces it)" }
    $made = @()
    for ($i = 0; $i -lt $todo.Count; $i += $Parallel) {
        $batch = $todo[$i..([Math]::Min($i + $Parallel, $todo.Count) - 1)]
        # 1. clone a batch at once
        $tasks = foreach ($v in $batch) {
            if ($PSCmdlet.ShouldProcess($v.Name, "Clone from $Template")) {
                Write-Host "clone    $($v.Name)"
                $p = @{ Name = $v.Name; Template = $tpl; ResourcePool = $cl; Datastore = $ds; RunAsync = $true }
                if ($fld) { $p.Location = $fld }
                try { New-VM @p }
                catch {
                    Write-Warning "New-VM failed for $($v.Name): $($_.Exception.Message)"
                    foreach ($k in $p.Keys) { $val = $p[$k]; Write-Warning ("  -{0} = {1}   [{2}, {3} item(s)]" -f $k, ($val -join ', '), $(if ($null -ne $val) { $val.GetType().FullName } else { 'null' }), @($val).Count) }
                    throw
                }
            }
        }
        if ($tasks) { Wait-Task -Task $tasks | Out-Null }
        # 2-4. hardware, network, cloud-init, power on
        foreach ($v in $batch) {
            if (-not $PSCmdlet.ShouldProcess($v.Name, "Set $($v.Cpu) vCPU / $($v.MemoryGB) GB, segment $($v.Segment), cloud-init, power on")) { continue }
            $step = 'find the new VM'
            try {
                $vm = Get-VM -Name $v.Name
                $step = 'set CPU and memory'
                Set-VM -VM $vm -NumCpu $v.Cpu -MemoryGB $v.MemoryGB -Confirm:$false | Out-Null
                $step = "connect network adapter 1 to $($v.Segment)"
                $nic = Get-NetworkAdapter -VM $vm | Select-Object -First 1
                $pg = if ($vds) { Get-VDPortgroup -VDSwitch $vds -Name $v.Segment -ErrorAction SilentlyContinue | Select-Object -First 1 }
                # -Portgroup is its own parameter set (no -StartConnected), so connect first, then set "connect at power on"
                if ($pg) { $nic = Set-NetworkAdapter -NetworkAdapter $nic -Portgroup $pg -Confirm:$false }
                else { $nic = Set-NetworkAdapter -NetworkAdapter $nic -NetworkName $v.Segment -Confirm:$false }
                Set-NetworkAdapter -NetworkAdapter $nic -StartConnected:$true -Confirm:$false | Out-Null
                $step = 'write the cloud-init files'
                foreach ($kind in 'metadata', 'userdata') {
                    New-AdvancedSetting -Entity $vm -Name "guestinfo.$kind" -Value (Get-B64 (Join-Path $CloudInitDir "$($v.Name)-$kind.yaml")) -Force -Confirm:$false | Out-Null
                    New-AdvancedSetting -Entity $vm -Name "guestinfo.$kind.encoding" -Value 'base64' -Force -Confirm:$false | Out-Null
                }
                $step = 'power on'
                if (-not $NoPowerOn) { Start-VM -VM $vm -Confirm:$false | Out-Null }
            }
            catch {
                Write-Warning "$($v.Name) was cloned, but this step failed: $step. $($_.Exception.Message)"
                Write-Warning "Fix the cause, then run again with -Name $($v.Name) -Recreate."
                throw
            }
            Write-Host "ready    $($v.Name)  $($v.Cpu) vCPU / $($v.MemoryGB) GB · $($v.Segment) · $($v.Ip)$(if ($NoPowerOn) { ' (powered off)' })"
            $made += $v
        }
    }
    if ($NoPowerOn -or -not $made) { return }

    # ------------------------------------------------------------ wait for the planned IPs
    Write-Host "`nWaiting up to $WaitMinutes min for cloud-init to set the addresses..."
    $deadline = (Get-Date).AddMinutes($WaitMinutes)
    do {
        $state = foreach ($v in $made) {
            $g = (Get-VM -Name $v.Name).Guest
            [pscustomobject]@{ VM = $v.Name; Planned = $v.Ip; Reported = (@($g.IPAddress) | Where-Object { $_ -match '^\d+\.' }) -join ', '; OK = (@($g.IPAddress) -contains $v.Ip) }
        }
        if (-not ($state | Where-Object { -not $_.OK })) { break }
        Start-Sleep -Seconds 20
    } while ((Get-Date) -lt $deadline)
    $state | Format-Table -AutoSize | Out-Host
    $bad = @($state | Where-Object { -not $_.OK })
    if ($bad) { Write-Warning "$($bad.Count) VM(s) don't show the planned IP yet. In the VM console: cloud-init status --long; sudo cat /var/log/cloud-init.log" }
    else { Write-Host "All $($made.Count) VMs have their planned addresses. install.sh runs on first boot: see /var/log/seglab-install.log in each VM." }
}
finally {
    Disconnect-VIServer -Server $conn -Confirm:$false
}
