#Requires -Modules VMware.PowerCLI, ActiveDirectory
<#
.SYNOPSIS
    Reports AD users and groups that hold vCenter permissions, with the role and
    the inventory object each permission applies to. Optionally expands AD groups
    so every individual user who gets access through a group is listed.

.EXAMPLE
    .\Get-VCenterADPermissions.ps1 -vCenter vc01.corp.local -Domain CORP -ExpandGroups

.NOTES
    Requires: VMware.PowerCLI, RSAT ActiveDirectory module, read access to vCenter and AD.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string]   $vCenter,                      # vCenter FQDN or IP
    [Parameter(Mandatory)] [string[]] $Domain,                       # AD NetBIOS name(s), e.g. CORP
    [switch]                          $ExpandGroups,                 # list the users inside each AD group
    [string]                          $OutputFolder = (Get-Location).Path
)

$ErrorActionPreference = 'Stop'
Import-Module VMware.PowerCLI, ActiveDirectory

$null = Connect-VIServer -Server $vCenter

# ---- 1. Every permission in vCenter (global + all inventory objects) for the AD domain(s)
$perms = Get-VIPermission | Where-Object {
    $Domain -contains (($_.Principal -split '\\', 2)[0])
}
Write-Host "Found $($perms.Count) AD permission assignments." -ForegroundColor Cyan

# ---- 2. Small cache so each AD user is queried only once
$adCache = @{}
function Get-ADUserCached {
    param([string]$Sam)
    if (-not $adCache.ContainsKey($Sam)) {
        $adCache[$Sam] = Get-ADUser -Identity $Sam -Properties Enabled -ErrorAction SilentlyContinue
    }
    return $adCache[$Sam]
}

# ---- 3. Build the report
$report = New-Object System.Collections.Generic.List[object]

foreach ($p in $perms) {
    $name       = ($p.Principal -split '\\', 2)[1]
    $objType    = ($p.EntityId -split '-')[0]          # e.g. Folder, VirtualMachine, Datacenter
    $principalT = if ($p.IsGroup) { 'Group' } else { 'User' }

    # Helper that creates one output row for this permission
    $row = {
        param($adUser, $via, $enabled)
        [pscustomobject]@{
            ADUser        = $adUser
            UserEnabled   = $enabled
            GrantedVia    = $via
            Principal     = $p.Principal
            PrincipalType = $principalT
            Role          = $p.Role
            ObjectType    = $objType
            ObjectName    = $p.Entity.Name
            Propagate     = $p.Propagate
        }
    }

    # Direct user permission
    if (-not $p.IsGroup) {
        $u = Get-ADUserCached $name
        $report.Add((& $row $name 'Direct' $u.Enabled))
        continue
    }

    # Group permission, not expanded
    if (-not $ExpandGroups) {
        $report.Add((& $row '' "Group: $name" ''))
        continue
    }

    # Group permission, expanded to member users (nested groups included)
    try {
        $members = Get-ADGroupMember -Identity $name -Recursive -ErrorAction Stop |
                   Where-Object { $_.objectClass -eq 'user' }
    }
    catch {
        Write-Warning "Cannot read AD group '$name': $($_.Exception.Message)"
        $report.Add((& $row '' "Group: $name (unreadable)" ''))
        continue
    }

    foreach ($m in $members) {
        $u = Get-ADUserCached $m.SamAccountName
        $report.Add((& $row $m.SamAccountName "Group: $name" $u.Enabled))
    }
}

# ---- 4. Role definitions and their privileges
$roles = Get-VIRole | Select-Object Name, IsSystem,
         @{ n = 'Privileges'; e = { $_.PrivilegeList -join '; ' } }

# ---- 5. Export
$permFile = Join-Path $OutputFolder 'vcenter_ad_permissions.csv'
$roleFile = Join-Path $OutputFolder 'vcenter_roles.csv'

$report | Sort-Object ADUser, ObjectName | Export-Csv -Path $permFile -NoTypeInformation
$roles  | Export-Csv -Path $roleFile -NoTypeInformation

$uniqueUsers = ($report | Where-Object ADUser | Select-Object -ExpandProperty ADUser -Unique).Count
Write-Host "Unique AD users with access : $uniqueUsers"   -ForegroundColor Green
Write-Host "Permission rows exported    : $permFile"     -ForegroundColor Green
Write-Host "Role definitions exported   : $roleFile"      -ForegroundColor Green

Disconnect-VIServer -Server $vCenter -Confirm:$false