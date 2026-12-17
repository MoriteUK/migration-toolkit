#Requires -Version 7.0
<#
.SYNOPSIS
    Admin-side preparation for a cross-tenant Entra-joined device migration.

.DESCRIPTION
    Part 1 of the Tenant Device Migration toolkit (no third-party agent required).

    Input:
      -DeviceCsv   : devices to migrate (column DeviceName / Name / ComputerName / Hostname)
      -UserMapCsv  : user mapping (columns SourceUPN, TargetUPN)

    Steps:
      1. Connects to the SOURCE tenant and resolves every source user's object ID.
      2. Validates each device in the source tenant (Entra joined, enabled, Windows,
         recently active, Intune primary user present and mapped).
      3. Optionally adds Ready devices to an ASSIGNED group in the source tenant, which you
         use to target the device package (Win32 app) in source Intune. Requires -Commit.
      4. Connects to the TARGET tenant and resolves every target user's object ID.
      5. Calculates the Entra user SIDs (S-1-12-1-...) for both sides and writes
         MigrationMap.json. The device-side script uses this file to re-point profiles.

    Read-only unless -Commit is used. Without -Commit, group changes are only reported.

.OUTPUTS
    <OutputFolder>\MigrationMap.json                   (ships with the device package)
    <OutputFolder>\DeviceReadiness_<timestamp>.csv
    <OutputFolder>\UserMap_<timestamp>.csv

.EXAMPLE
    .\New-TenantMigrationMap.ps1 -DeviceCsv .\Wave1.csv -UserMapCsv .\Users.csv `
        -SourceTenant source.onmicrosoft.com -TargetTenant target.onmicrosoft.com

.EXAMPLE
    .\New-TenantMigrationMap.ps1 -DeviceCsv .\Wave1.csv -UserMapCsv .\Users.csv `
        -SourceTenant src.onmicrosoft.com -TargetTenant tgt.onmicrosoft.com `
        -DeployGroupName "SG-TenantMigration-Wave1" -Commit
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path $_ -PathType Leaf })][string]$DeviceCsv,
    [Parameter(Mandatory)][ValidateScript({ Test-Path $_ -PathType Leaf })][string]$UserMapCsv,
    [Parameter(Mandatory)][string]$SourceTenant,
    [Parameter(Mandatory)][string]$TargetTenant,
    [string]$OutputFolder = (Join-Path (Get-Location) 'MigrationOutput'),
    [string]$DeployGroupName,
    [ValidateRange(1, 365)][int]$StaleDays = 14,
    [switch]$Commit
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region Helpers ---------------------------------------------------------------------

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
$script:LogFile = Join-Path $OutputFolder "MapBuild_$stamp.log"

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'OK')][string]$Level = 'INFO')
    $colour = @{ INFO = 'Gray'; WARN = 'Yellow'; ERROR = 'Red'; OK = 'Green' }[$Level]
    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message
    Write-Host $line -ForegroundColor $colour
    Add-Content -Path $script:LogFile -Value $line
}

function Connect-Tenant {
    param([string]$Tenant, [string[]]$Scopes)
    if (Get-MgContext) { Disconnect-MgGraph | Out-Null }
    try {
        Connect-MgGraph -TenantId $Tenant -Scopes $Scopes -NoWelcome
    }
    catch {
        Write-Log "Interactive sign-in failed ($($_.Exception.Message)). Falling back to device code." 'WARN'
        Connect-MgGraph -TenantId $Tenant -Scopes $Scopes -NoWelcome -UseDeviceCode
    }
    $ctx = Get-MgContext
    Write-Log "Connected to $Tenant (tenant ID $($ctx.TenantId)) as $($ctx.Account)" 'OK'
    return $ctx.TenantId
}

function Invoke-GraphGetAll {
    param([string]$Uri)
    $results = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    while ($next) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject
        if ($resp.PSObject.Properties.Name -contains 'value') { foreach ($v in $resp.value) { $results.Add($v) } }
        $next = if ($resp.PSObject.Properties.Name -contains '@odata.nextLink') { $resp.'@odata.nextLink' } else { $null }
    }
    return , $results
}

function Get-Prop { param($Object, [string]$Name) if ($null -ne $Object -and $Object.PSObject.Properties.Name -contains $Name) { $Object.$Name } }

function Get-GraphUser {
    # Returns the user, or $null if not found
    param([string]$Upn)
    $uri = "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($Upn))?`$select=id,userPrincipalName,displayName,accountEnabled"
    try { return Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject }
    catch {
        if ($_.Exception.Message -match '404|NotFound|Request_ResourceNotFound') { return $null }
        throw
    }
}

function ConvertTo-EntraSid {
    # Entra user SID = S-1-12-1-<objectId as 4 x UInt32>
    param([Parameter(Mandatory)][guid]$ObjectId)
    $b = $ObjectId.ToByteArray()
    $parts = 0..3 | ForEach-Object { [BitConverter]::ToUInt32($b, $_ * 4) }
    'S-1-12-1-' + ($parts -join '-')
}

function Get-OData { param([string]$Value) [uri]::EscapeDataString($Value.Replace("'", "''")) }

#endregion

#region Input -----------------------------------------------------------------------

$devRows = @(Import-Csv $DeviceCsv)
$nameCol = @('DeviceName', 'Name', 'ComputerName', 'Hostname', 'Device') | Where-Object { $devRows[0].PSObject.Properties.Name -contains $_ } | Select-Object -First 1
if (-not $nameCol) { throw "Device CSV needs a column named DeviceName, Name, ComputerName, Hostname or Device." }
$deviceNames = @($devRows | ForEach-Object { [string](Get-Prop $_ $nameCol) } | Where-Object { $_ -and $_.Trim() } |
    ForEach-Object { ($_.Trim() -split '\.')[0].ToUpperInvariant() } | Sort-Object -Unique)

$userRows = @(Import-Csv $UserMapCsv)
foreach ($col in 'SourceUPN', 'TargetUPN') {
    if ($userRows[0].PSObject.Properties.Name -notcontains $col) { throw "User map CSV needs the columns SourceUPN and TargetUPN." }
}
$userRows = @($userRows | Where-Object { $_.SourceUPN -and $_.TargetUPN } | ForEach-Object {
        [pscustomobject]@{ SourceUPN = $_.SourceUPN.Trim().ToLowerInvariant(); TargetUPN = $_.TargetUPN.Trim().ToLowerInvariant() } })

$dupes = $userRows | Group-Object SourceUPN | Where-Object Count -gt 1
if ($dupes) { throw "Duplicate SourceUPN entries in the user map: $($dupes.Name -join ', ')" }

Write-Log "$($deviceNames.Count) device(s), $($userRows.Count) user mapping(s). Commit: $([bool]$Commit)"

#endregion

#region Source tenant ---------------------------------------------------------------

$srcScopes = @('User.Read.All', 'Device.Read.All', 'DeviceManagementManagedDevices.Read.All')
if ($DeployGroupName) { $srcScopes += 'GroupMember.ReadWrite.All' }
$sourceTenantId = Connect-Tenant -Tenant $SourceTenant -Scopes $srcScopes

$userMap = [ordered]@{}   # key: source UPN
foreach ($u in $userRows) {
    $src = Get-GraphUser $u.SourceUPN
    $userMap[$u.SourceUPN] = [pscustomobject]@{
        SourceUPN         = $u.SourceUPN
        SourceObjectId    = Get-Prop $src 'id'
        SourceSid         = if ($src) { ConvertTo-EntraSid $src.id } else { $null }
        TargetUPN         = $u.TargetUPN
        TargetObjectId    = $null
        TargetSid         = $null
        TargetDisplayName = $null
        TargetEnabled     = $null
        Status            = if ($src) { 'SourceResolved' } else { 'SourceNotFound' }
    }
    if (-not $src) { Write-Log "Source user not found: $($u.SourceUPN)" 'WARN' }
}

# Validate devices
$cutoff = (Get-Date).ToUniversalTime().AddDays(-$StaleDays)
$deviceReport = [System.Collections.Generic.List[object]]::new()

foreach ($name in $deviceNames) {
    $blocked = [System.Collections.Generic.List[string]]::new()
    $warn = [System.Collections.Generic.List[string]]::new()

    $entraAll = Invoke-GraphGetAll ("https://graph.microsoft.com/v1.0/devices?`$filter=displayName eq '$(Get-OData $name)'" +
        "&`$select=id,deviceId,displayName,accountEnabled,operatingSystem,operatingSystemVersion,trustType,approximateLastSignInDateTime")
    $mdAll = Invoke-GraphGetAll ("https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$filter=deviceName eq '$(Get-OData $name)'" +
        "&`$select=id,deviceName,azureADDeviceId,userPrincipalName,lastSyncDateTime,isEncrypted,serialNumber")

    $entra = $entraAll | Sort-Object @{ e = { (Get-Prop $_ 'trustType') -eq 'AzureAd' }; Descending = $true },
                                     @{ e = { if (Get-Prop $_ 'approximateLastSignInDateTime') { [datetime]$_.approximateLastSignInDateTime } else { [datetime]::MinValue } }; Descending = $true } |
        Select-Object -First 1
    $md = $null
    if ($entra) { $md = $mdAll | Where-Object { (Get-Prop $_ 'azureADDeviceId') -eq $entra.deviceId } | Select-Object -First 1 }
    if (-not $md) { $md = $mdAll | Select-Object -First 1 }

    if (-not $entra) { $blocked.Add('Not found in source Entra') }
    else {
        if ($entraAll.Count -gt 1) { $warn.Add("$($entraAll.Count) Entra objects share this name") }
        if ($entra.trustType -ne 'AzureAd') { $blocked.Add("trustType '$($entra.trustType)': only Entra joined (AzureAd) is supported") }
        if (-not $entra.accountEnabled) { $blocked.Add('Entra device object is disabled') }
        if ((Get-Prop $entra 'operatingSystem') -notmatch '^Windows') { $blocked.Add("Not Windows ($($entra.operatingSystem))") }
        $ls = Get-Prop $entra 'approximateLastSignInDateTime'
        if ($ls -and ([datetime]$ls).ToUniversalTime() -lt $cutoff) { $warn.Add("No Entra sign-in since $(([datetime]$ls).ToString('yyyy-MM-dd'))") }
    }

    $primary = (Get-Prop $md 'userPrincipalName')
    if ($primary) { $primary = $primary.ToLowerInvariant() }
    if (-not $md) { $warn.Add('Not found in source Intune') }
    elseif (-not $primary) { $warn.Add('No Intune primary user. All mapped profiles on the device will still be migrated') }
    elseif (-not $userMap.Contains($primary)) { $blocked.Add("Primary user $primary is not in the user map") }
    elseif ($userMap[$primary].Status -eq 'SourceNotFound') { $blocked.Add("Primary user $primary not found in source Entra") }

    $status = if ($blocked.Count) { 'Blocked' } elseif ($warn.Count) { 'Warning' } else { 'Ready' }
    $deviceReport.Add([pscustomobject]@{
            DeviceName     = $name
            Status         = $status
            Reasons        = (@($blocked) + @($warn)) -join '; '
            PrimaryUser    = $primary
            TargetUser     = if ($primary -and $userMap.Contains($primary)) { $userMap[$primary].TargetUPN } else { $null }
            TrustType      = Get-Prop $entra 'trustType'
            OSVersion      = Get-Prop $entra 'operatingSystemVersion'
            BitLocker      = Get-Prop $md 'isEncrypted'
            SerialNumber   = Get-Prop $md 'serialNumber'
            EntraObjectId  = Get-Prop $entra 'id'
            EntraDeviceId  = Get-Prop $entra 'deviceId'
            GroupAction    = $null
        })
    Write-Log ("{0,-18} {1,-8} {2}" -f $name, $status, $deviceReport[-1].Reasons) (@{ Ready = 'OK'; Warning = 'WARN'; Blocked = 'ERROR' }[$status])
}

# Deployment group (source tenant)
if ($DeployGroupName) {
    $groups = Invoke-GraphGetAll "https://graph.microsoft.com/v1.0/groups?`$filter=displayName eq '$(Get-OData $DeployGroupName)'&`$select=id,displayName,groupTypes"
    if ($groups.Count -ne 1) { throw "Expected exactly one group named '$DeployGroupName', found $($groups.Count)." }
    $group = $groups[0]
    if (@($group.groupTypes) -contains 'DynamicMembership') { throw "'$DeployGroupName' uses dynamic membership. Use an assigned group." }
    $members = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    (Invoke-GraphGetAll "https://graph.microsoft.com/v1.0/groups/$($group.id)/members/microsoft.graph.device?`$select=id") | ForEach-Object { [void]$members.Add($_.id) }

    foreach ($d in ($deviceReport | Where-Object { $_.Status -ne 'Blocked' -and $_.EntraObjectId })) {
        if ($members.Contains($d.EntraObjectId)) { $d.GroupAction = 'Already a member'; continue }
        if (-not $Commit) { $d.GroupAction = 'DRY-RUN: would add'; continue }
        try {
            $body = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($d.EntraObjectId)" } | ConvertTo-Json
            Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/groups/$($group.id)/members/`$ref" -Body $body -ContentType 'application/json'
            $d.GroupAction = 'Added'
        }
        catch { $d.GroupAction = "Failed: $($_.Exception.Message)" }
        Write-Log "Group '$DeployGroupName': $($d.DeviceName) - $($d.GroupAction)"
    }
}

#endregion

#region Target tenant ---------------------------------------------------------------

$targetTenantId = Connect-Tenant -Tenant $TargetTenant -Scopes @('User.Read.All')

foreach ($entry in $userMap.Values) {
    $tgt = Get-GraphUser $entry.TargetUPN
    if (-not $tgt) {
        $entry.Status = if ($entry.Status -eq 'SourceNotFound') { 'BothNotFound' } else { 'TargetNotFound' }
        Write-Log "Target user not found: $($entry.TargetUPN)" 'WARN'
        continue
    }
    $entry.TargetObjectId = $tgt.id
    $entry.TargetSid = ConvertTo-EntraSid $tgt.id
    $entry.TargetDisplayName = $tgt.displayName
    $entry.TargetEnabled = $tgt.accountEnabled
    if ($entry.Status -eq 'SourceResolved') { $entry.Status = if ($tgt.accountEnabled) { 'Ready' } else { 'TargetDisabled' } }
}

# Devices whose primary user cannot be resolved in the target tenant are blocked
foreach ($d in $deviceReport | Where-Object { $_.PrimaryUser -and $userMap.Contains($_.PrimaryUser) }) {
    $u = $userMap[$d.PrimaryUser]
    if ($u.Status -ne 'Ready') {
        $d.Status = 'Blocked'
        $d.Reasons = (@($d.Reasons, "Primary user mapping status: $($u.Status)") | Where-Object { $_ }) -join '; '
    }
}

Disconnect-MgGraph | Out-Null

#endregion

#region Output ----------------------------------------------------------------------

$readyUsers = @($userMap.Values | Where-Object Status -eq 'Ready')
$map = [ordered]@{
    SchemaVersion  = 1
    Generated      = (Get-Date).ToUniversalTime().ToString('o')
    SourceTenantId = $sourceTenantId
    TargetTenantId = $targetTenantId
    Users          = @($readyUsers | Select-Object SourceUPN, SourceObjectId, SourceSid, TargetUPN, TargetObjectId, TargetSid, TargetDisplayName)
}
$mapPath = Join-Path $OutputFolder 'MigrationMap.json'
$map | ConvertTo-Json -Depth 5 | Set-Content -Path $mapPath -Encoding UTF8

$devCsv = Join-Path $OutputFolder "DeviceReadiness_$stamp.csv"
$usrCsv = Join-Path $OutputFolder "UserMap_$stamp.csv"
$deviceReport | Export-Csv $devCsv -NoTypeInformation -Encoding UTF8
$userMap.Values | Export-Csv $usrCsv -NoTypeInformation -Encoding UTF8

Write-Log ('Devices: ' + (($deviceReport | Group-Object Status | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ' '))
Write-Log ('Users  : ' + (($userMap.Values | Group-Object Status | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ' '))
Write-Log "Migration map : $mapPath ($($readyUsers.Count) users)" 'OK'
Write-Log "Device report : $devCsv"
Write-Log "User report   : $usrCsv"
if (-not $Commit -and $DeployGroupName) { Write-Log 'Dry run: no group changes made. Re-run with -Commit to apply them.' 'WARN' }

#endregion
