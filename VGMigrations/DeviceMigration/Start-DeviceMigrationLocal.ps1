<#
.SYNOPSIS
    Opens an elevated Windows PowerShell 5.1 window that runs Invoke-DeviceTenantMigration.ps1
    on THIS computer, in Preflight or Execute dry-run mode only.

.DESCRIPTION
    Used by the toolkit's Device Tenant Move screen to check a device before a wave. It never
    passes -Commit: a real migration runs from the Intune package, or from a SYSTEM shell
    (psexec -s) with the commands the screen shows.
#>
[CmdletBinding()]
param(
    [ValidateSet('Preflight', 'ExecuteDryRun')][string]$Mode = 'Preflight',
    [Parameter(Mandatory)][string]$MapPath,
    [string]$PackagePath
)

$ErrorActionPreference = 'Stop'
$script = Join-Path $PSScriptRoot 'Invoke-DeviceTenantMigration.ps1'
foreach ($p in @($script, $MapPath)) { if (-not (Test-Path $p)) { throw "Not found: $p" } }

$sq = { param($s) "'" + ($s -replace "'", "''") + "'" }
$cmd = "& $(& $sq $script) -Mode $(if ($Mode -eq 'Preflight') { 'Preflight' } else { 'Execute' }) -MapPath $(& $sq $MapPath)"
if ($PackagePath) { $cmd += " -PackagePath $(& $sq $PackagePath)" }
$cmd = "`$Host.UI.RawUI.WindowTitle = 'Tenant device migration - $Mode (no changes)'; $cmd; Write-Host ''; Write-Host ('Finished (exit ' + `$LASTEXITCODE + '). Log: C:\ProgramData\TenantMigration\Logs') -ForegroundColor Yellow"
$encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($cmd))

Write-Host "Opening an elevated Windows PowerShell window for $Mode on $env:COMPUTERNAME. Accept the UAC prompt."
Write-Host 'Nothing is changed: -Commit is never passed from here.'
Start-Process -FilePath "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Verb RunAs `
    -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-NoExit', '-EncodedCommand', $encoded
