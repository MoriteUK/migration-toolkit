#Requires -Version 7.0
<#
.SYNOPSIS
    Builds the Intune Win32 app for the Tenant Device Migration toolkit.

.DESCRIPTION
    Copies Invoke-DeviceTenantMigration.ps1, MigrationMap.json and the target tenant join
    package (.ppkg) into <OutputFolder>\IntuneSource, writes the detection script and the
    Intune app settings, and builds the .intunewin with IntuneWinAppUtil.exe when it can find it
    (-IntuneWinAppUtil, on PATH, or next to this script).

    The install command runs the device script in Stage mode, which schedules Execute for
    -NotBefore (and every startup until it completes).

.OUTPUTS
    <OutputFolder>\IntuneSource\                  (the Win32 app source folder)
    <OutputFolder>\Detect-DeviceMigration.ps1     (Intune custom detection script)
    <OutputFolder>\Intune-AppSettings.txt         (install / uninstall / detection settings)
    <OutputFolder>\Invoke-DeviceTenantMigration.intunewin  (if IntuneWinAppUtil was found)
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path $_ -PathType Leaf })][string]$MapPath,
    [Parameter(Mandatory)][ValidateScript({ Test-Path $_ -PathType Leaf })][string]$PackagePath,
    [Parameter(Mandatory)][string]$OutputFolder,
    [string]$NotBefore,
    [switch]$RestartIfInUse,
    [switch]$Reboot,
    [switch]$GrantLocalAdmin,
    [switch]$SkipAppReset,
    [string]$IntuneWinAppUtil
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Write-Step { param([string]$Text, [string]$Colour = 'Gray') Write-Host $Text -ForegroundColor $Colour }

# Inputs
$deviceScript = Join-Path $PSScriptRoot 'Invoke-DeviceTenantMigration.ps1'
if (-not (Test-Path $deviceScript)) { throw "Invoke-DeviceTenantMigration.ps1 not found next to this script ($PSScriptRoot)." }
if ([IO.Path]::GetExtension($PackagePath) -ne '.ppkg') { throw "The join package must be a .ppkg file: $PackagePath" }

$map = Get-Content $MapPath -Raw | ConvertFrom-Json
$users = @($map.Users)
if (-not $map.SourceTenantId -or -not $map.TargetTenantId) { throw "$MapPath has no SourceTenantId / TargetTenantId. Build it with New-TenantMigrationMap.ps1." }
if (-not $users.Count) { throw "$MapPath has no users with status Ready. Check the UserMap report from the map build." }
Write-Step "Map: $($users.Count) users, source $($map.SourceTenantId), target $($map.TargetTenantId), built $($map.Generated)" 'Green'

$notBeforeText = $null
if ($NotBefore) {
    $when = [datetime]::Parse($NotBefore, [Globalization.CultureInfo]::InvariantCulture)
    if ($when -lt (Get-Date)) { Write-Step "Warning: NotBefore ($($when.ToString('yyyy-MM-dd HH:mm'))) is in the past, so devices will migrate as soon as they install the app." 'Yellow' }
    $notBeforeText = $when.ToString('yyyy-MM-dd HH:mm')
}

# Source folder
$OutputFolder = [IO.Path]::GetFullPath($OutputFolder)
$src = Join-Path $OutputFolder 'IntuneSource'
if (Test-Path $src) { Remove-Item $src -Recurse -Force }
New-Item -ItemType Directory -Path $src -Force | Out-Null
Copy-Item $deviceScript (Join-Path $src 'Invoke-DeviceTenantMigration.ps1')
Copy-Item $MapPath (Join-Path $src 'MigrationMap.json')
Copy-Item $PackagePath (Join-Path $src 'TargetJoin.ppkg')
Write-Step "Copied the device script, MigrationMap.json and TargetJoin.ppkg to $src"

# Commands
$install = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Invoke-DeviceTenantMigration.ps1 -Mode Stage'
if ($notBeforeText)   { $install += " -NotBefore `"$notBeforeText`"" }
if ($RestartIfInUse)  { $install += ' -RestartIfInUse' }
if ($GrantLocalAdmin) { $install += ' -GrantLocalAdmin' }
if ($SkipAppReset)    { $install += ' -SkipAppReset' }
if ($Reboot)          { $install += ' -Reboot' }
$install += ' -Commit'
$uninstall = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Unregister-ScheduledTask -TaskName TenantDeviceMigration -Confirm:$false -ErrorAction SilentlyContinue; Remove-Item C:\ProgramData\TenantMigration\Package -Recurse -Force -ErrorAction SilentlyContinue"'

# Intune ANDs several file rules together, so "staged OR already migrated" needs a script
$detect = @'
# Tenant Device Migration - Intune detection: installed once the package is staged or the migration has run
if ((Test-Path 'C:\ProgramData\TenantMigration\Package\MigrationMap.json') -or (Test-Path 'C:\ProgramData\TenantMigration\state.json')) {
    Write-Output 'Detected'
    exit 0
}
exit 1
'@
$detectPath = Join-Path $OutputFolder 'Detect-DeviceMigration.ps1'
Set-Content -Path $detectPath -Value $detect -Encoding UTF8

$settings = @"
Tenant Device Migration - Intune Win32 app settings (built $(Get-Date -Format 'yyyy-MM-dd HH:mm'))

App package file : Invoke-DeviceTenantMigration.intunewin (from $src)
Install command  : $install
Uninstall command: $uninstall
Install behavior : System
Device restart   : No specific action (the script schedules its own restart)
Return codes     : keep the defaults. Exit 1 (preflight failed) is not one, so Intune reports it as Failed
Detection rules  : Use a custom detection script > $detectPath
                   Run script as 32-bit process on 64-bit clients: No. Enforce signature check: No.
Assignment       : Required, to the wave's device group in the SOURCE tenant
Scheduled for    : $(if ($notBeforeText) { $notBeforeText + ' (device local time), then at every startup until it completes' } else { 'every startup after install (no NotBefore set)' })

The .ppkg inside this app holds a bulk enrolment token for the target tenant. Delete the app from
Intune and the IntuneSource folder when the project finishes.
"@
$settingsPath = Join-Path $OutputFolder 'Intune-AppSettings.txt'
Set-Content -Path $settingsPath -Value $settings -Encoding UTF8
Write-Step "Wrote $detectPath"
Write-Step "Wrote $settingsPath"

# .intunewin
if (-not $IntuneWinAppUtil) {
    $IntuneWinAppUtil = @(
        (Get-Command IntuneWinAppUtil.exe -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty Source),
        (Join-Path $PSScriptRoot 'IntuneWinAppUtil.exe'),
        (Join-Path $OutputFolder 'IntuneWinAppUtil.exe')
    ) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
}
if ($IntuneWinAppUtil -and (Test-Path $IntuneWinAppUtil)) {
    Write-Step "Building the .intunewin with $IntuneWinAppUtil"
    & $IntuneWinAppUtil -c $src -s 'Invoke-DeviceTenantMigration.ps1' -o $OutputFolder -q | Out-Host
    $iw = Join-Path $OutputFolder 'Invoke-DeviceTenantMigration.intunewin'
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path $iw)) { throw "IntuneWinAppUtil failed (exit $LASTEXITCODE)." }
    Write-Step "Built $iw" 'Green'
}
else {
    Write-Step 'IntuneWinAppUtil.exe was not found, so no .intunewin was built. Download it from github.com/microsoft/Microsoft-Win32-Content-Prep-Tool, then pick it in the toolkit or run:' 'Yellow'
    Write-Step "  IntuneWinAppUtil.exe -c `"$src`" -s Invoke-DeviceTenantMigration.ps1 -o `"$OutputFolder`"" 'Yellow'
}

Write-Host ''
Write-Host "INSTALL_COMMAND: $install"
Write-Host "UNINSTALL_COMMAND: $uninstall"
Write-Host "OUTPUT_FOLDER: $OutputFolder"
Write-Step 'Package ready.' 'Green'
