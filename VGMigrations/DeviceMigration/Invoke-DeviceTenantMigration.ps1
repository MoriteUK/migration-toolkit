#Requires -Version 5.1
<#
.SYNOPSIS
    Moves an Entra-joined Windows device from a source tenant to a target tenant and
    re-points each mapped user's existing profile to their target account.

.DESCRIPTION
    Part 2 of the Tenant Device Migration toolkit. Runs ON THE DEVICE as SYSTEM.
    It's written for Windows PowerShell 5.1 because PowerShell 7 isn't on endpoints by default.

    Modes
      Preflight : read-only checks (default)
      Stage     : copies the toolkit to C:\ProgramData\TenantMigration, locks its ACL down, and
                  registers a SYSTEM scheduled task that runs Execute at startup (and optionally
                  at -NotBefore). Deploy this mode from source Intune as a Win32 app.
      Execute   : performs the migration. It's resumable: each phase records completion in
                  state.json, so a re-run picks up where it stopped.

    Execute phases
      1. Translate profiles  For every local Entra profile (S-1-12-1-*) whose source object ID
                             is in MigrationMap.json:
                               - back up the folder ACLs (icacls /save) and the ProfileList key
                               - optionally reset app identities (Office, WAM, Teams, Outlook, OneDrive)
                               - grant the target SID full control and ownership on the profile
                                 folder, NTUSER.DAT and UsrClass.dat
                               - create the ProfileList entry for the target SID that points at the
                                 existing folder, then remove the source SID entry
      2. Leave source        removes the local Intune MDM enrollment, then dsregcmd /leave
      3. Join target         Install-ProvisioningPackage (bulk enrollment token .ppkg) and waits
                             for the target tenant join
      4. Post tasks          BitLocker key escrow to the target tenant, optional local admin,
                             last-logged-on user, cleanup, optional reboot

    Nothing changes without -Commit. Without it, every mode logs what it would do.

.PARAMETER MapPath
    MigrationMap.json produced by New-TenantMigrationMap.ps1.

.PARAMETER PackagePath
    Provisioning package (.ppkg) containing a bulk enrollment token for the TARGET tenant.

.PARAMETER NotBefore
    Execute exits without changing anything before this local date and time.
    In Stage mode it also adds a one-time trigger at this time.

.PARAMETER RestartIfInUse
    If a mapped profile is loaded when Execute runs, schedule a restart (10-minute warning)
    so the startup task can do the migration before anyone signs in.

.PARAMETER GrantLocalAdmin
    Add each target user to the local Administrators group after the join.

.PARAMETER SkipAppReset
    Leave Office/WAM/Teams/Outlook/OneDrive identity state as it is. By default it's reset so
    apps sign in fresh against the target tenant.

.PARAMETER Reboot
    Restart when Execute completes. Recommended.

.PARAMETER Commit
    Make changes. Without it, the script performs a dry run.

.EXAMPLE
    # Read-only checks on a device
    .\Invoke-DeviceTenantMigration.ps1

.EXAMPLE
    # Win32 app install command (source Intune)
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Invoke-DeviceTenantMigration.ps1 -Mode Stage -NotBefore "2027-01-15 18:00" -RestartIfInUse -Reboot -Commit

.EXAMPLE
    # Run immediately from an elevated SYSTEM shell (psexec -s), with nobody signed in
    .\Invoke-DeviceTenantMigration.ps1 -Mode Execute -Reboot -Commit

.NOTES
    Exit codes: 0 = success or dry run OK | 1 = preflight failed | 2 = phase failed |
                3 = deferred (before NotBefore, or a profile is in use)
#>
[CmdletBinding()]
param(
    [ValidateSet('Preflight', 'Stage', 'Execute')][string]$Mode = 'Preflight',
    [string]$MapPath,
    [string]$PackagePath,
    [Nullable[datetime]]$NotBefore,
    [switch]$RestartIfInUse,
    [switch]$GrantLocalAdmin,
    [switch]$SkipAppReset,
    [switch]$Reboot,
    [switch]$Commit,
    [ValidateRange(1, 60)][int]$JoinTimeoutMinutes = 10
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

#region Constants and logging ---------------------------------------------------------

$WorkRoot     = Join-Path $env:ProgramData 'TenantMigration'
$PackageDir   = Join-Path $WorkRoot 'Package'
$LogDir       = Join-Path $WorkRoot 'Logs'
$StatePath    = Join-Path $WorkRoot 'state.json'
$TaskName     = 'TenantDeviceMigration'
$ProfileListK = 'SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
$RunStamp     = Get-Date -Format 'yyyyMMdd-HHmmss'
$BackupDir    = Join-Path $WorkRoot "Backup\$RunStamp"

if (-not $MapPath)     { $MapPath = Join-Path $PSScriptRoot 'MigrationMap.json' }
if (-not $PackagePath) { $PackagePath = Get-ChildItem -Path $PSScriptRoot -Filter '*.ppkg' -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName }

foreach ($d in @($WorkRoot, $LogDir)) { if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null } }
$LogFile = Join-Path $LogDir "Migration_$RunStamp.log"
$DryRun  = -not $Commit

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'OK', 'STEP')][string]$Level = 'INFO')
    $line = '{0} [{1,-5}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $LogFile -Value $line
    $c = @{ INFO = 'Gray'; WARN = 'Yellow'; ERROR = 'Red'; OK = 'Green'; STEP = 'Cyan' }[$Level]
    Write-Host $line -ForegroundColor $c
}

function Invoke-Step {
    # Runs an action only when -Commit is set, otherwise logs it as a dry run
    param([string]$Description, [scriptblock]$Action)
    if ($DryRun) { Write-Log "[DRY-RUN] $Description"; return $null }
    Write-Log $Description
    & $Action
}

function Invoke-Native {
    # Runs an exe and returns @{ ExitCode; Output }
    param([string]$FilePath, [string[]]$Arguments)
    $out = & $FilePath @Arguments 2>&1 | Out-String
    return @{ ExitCode = $LASTEXITCODE; Output = $out.Trim() }
}

#endregion

#region State ----------------------------------------------------------------------------

function Get-State {
    $default = @{ ProfilesTranslated = $false; SourceLeft = $false; TargetJoined = $false; PostDone = $false; Completed = $false;
                  TranslatedProfiles = @(); LegalNotice = $null; History = @() }
    if (-not (Test-Path $StatePath)) { return $default }
    $json = Get-Content $StatePath -Raw | ConvertFrom-Json
    foreach ($p in $json.PSObject.Properties) { $default[$p.Name] = $p.Value }
    return $default
}

function Save-State {
    param([hashtable]$State, [string]$Event)
    if ($DryRun) { return }
    $State.History = @($State.History) + ('{0} {1}' -f (Get-Date -Format 's'), $Event)
    $State | ConvertTo-Json -Depth 6 | Set-Content -Path $StatePath -Encoding UTF8
}

#endregion

#region Identity helpers -----------------------------------------------------------------

function ConvertTo-EntraSid {
    param([Parameter(Mandatory = $true)][guid]$ObjectId)
    $b = $ObjectId.ToByteArray()
    $parts = foreach ($i in 0..3) { [BitConverter]::ToUInt32($b, $i * 4) }
    'S-1-12-1-' + ($parts -join '-')
}

function ConvertFrom-EntraSid {
    param([Parameter(Mandatory = $true)][string]$Sid)
    if ($Sid -notmatch '^S-1-12-1-(\d+)-(\d+)-(\d+)-(\d+)$') { return $null }
    $bytes = New-Object byte[] 16
    for ($i = 0; $i -lt 4; $i++) {
        [Array]::Copy([BitConverter]::GetBytes([uint32]$Matches[$i + 1]), 0, $bytes, $i * 4, 4)
    }
    return [guid]::new($bytes)
}

function Get-DsregStatus {
    $h = @{}
    foreach ($line in (& "$env:SystemRoot\System32\dsregcmd.exe" /status)) {
        if ($line -match '^\s*([A-Za-z][A-Za-z0-9 ]*?)\s*:\s*(.*)$') {
            $k = $Matches[1].Trim()
            if (-not $h.ContainsKey($k)) { $h[$k] = $Matches[2].Trim() }
        }
    }
    return $h
}

function Get-JoinState {
    param([hashtable]$Map)
    $ds = Get-DsregStatus
    $joined = ($ds['AzureAdJoined'] -eq 'YES')
    $tenant = $ds['TenantId']
    $state = 'NotJoined'
    if ($ds['DomainJoined'] -eq 'YES') { $state = 'DomainJoined' }
    elseif ($joined -and $tenant -eq $Map.SourceTenantId) { $state = 'Source' }
    elseif ($joined -and $tenant -eq $Map.TargetTenantId) { $state = 'Target' }
    elseif ($joined) { $state = 'OtherTenant' }
    return [pscustomobject]@{ State = $state; TenantId = $tenant; TenantName = $ds['TenantName']; DeviceId = $ds['DeviceId'] }
}

function Get-EntraProfiles {
    # All local profiles belonging to Entra users (S-1-12-1-*)
    $hklm = [Microsoft.Win32.Registry]::LocalMachine
    $pl = $hklm.OpenSubKey($ProfileListK)
    $list = foreach ($sid in $pl.GetSubKeyNames()) {
        if ($sid -notmatch '^S-1-12-1-\d+-\d+-\d+-\d+$') { continue }
        $k = $pl.OpenSubKey($sid)
        $path = $k.GetValue('ProfileImagePath', $null, 'DoNotExpandEnvironmentNames')
        $k.Close()
        if ($path) { $path = [Environment]::ExpandEnvironmentVariables($path) }
        [pscustomobject]@{
            Sid      = $sid
            ObjectId = (ConvertFrom-EntraSid $sid)
            Path     = $path
            Loaded   = Test-Path "Registry::HKEY_USERS\$sid"
        }
    }
    $pl.Close()
    return @($list)
}

#endregion

#region Native ACL helper (registry hives) -------------------------------------------------

$aclSource = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using Microsoft.Win32;

public static class TmAcl
{
    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    private struct TokPriv1Luid { public int Count; public long Luid; public int Attr; }

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool OpenProcessToken(IntPtr processHandle, int desiredAccess, ref IntPtr tokenHandle);
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool LookupPrivilegeValue(string systemName, string name, ref long luid);
    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool AdjustTokenPrivileges(IntPtr tokenHandle, bool disableAll, ref TokPriv1Luid newState, int len, IntPtr prev, IntPtr relen);
    [DllImport("kernel32.dll")]
    private static extern IntPtr GetCurrentProcess();
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);

    public static bool EnablePrivilege(string privilege)
    {
        IntPtr token = IntPtr.Zero;
        if (!OpenProcessToken(GetCurrentProcess(), 0x0028, ref token)) return false;
        try
        {
            long luid = 0;
            if (!LookupPrivilegeValue(null, privilege, ref luid)) return false;
            TokPriv1Luid tp = new TokPriv1Luid();
            tp.Count = 1; tp.Luid = luid; tp.Attr = 0x2;
            if (!AdjustTokenPrivileges(token, false, ref tp, 0, IntPtr.Zero, IntPtr.Zero)) return false;
            return Marshal.GetLastWin32Error() == 0;
        }
        finally { CloseHandle(token); }
    }

    public class Result
    {
        public int Keys;
        public int Updated;
        public int Failed;
        public List<string> Errors = new List<string>();
    }

    // Walks HKEY_USERS\<hkuSubKey>. Wherever oldSid has an explicit ACE, adds the same ACE for
    // newSid. Wherever oldSid is the owner, makes newSid the owner. Inherited ACEs follow from
    // the explicit ones.
    public static Result GrantRegistryTree(string hkuSubKey, string oldSid, string newSid)
    {
        Result r = new Result();
        Walk(Registry.Users, hkuSubKey, new SecurityIdentifier(oldSid), new SecurityIdentifier(newSid), r);
        return r;
    }

    private static void Walk(RegistryKey parent, string name, SecurityIdentifier oldId, SecurityIdentifier newId, Result r)
    {
        RegistryKey key = null;
        try
        {
            key = parent.OpenSubKey(name, RegistryKeyPermissionCheck.ReadWriteSubTree,
                RegistryRights.ReadKey | RegistryRights.ChangePermissions | RegistryRights.TakeOwnership);
        }
        catch (Exception ex) { r.Failed++; Note(r, parent.Name + "\\" + name, ex); return; }
        if (key == null) { r.Failed++; return; }

        using (key)
        {
            r.Keys++;
            try
            {
                RegistrySecurity sec = key.GetAccessControl(AccessControlSections.Access | AccessControlSections.Owner);
                bool changed = false;
                foreach (RegistryAccessRule rule in sec.GetAccessRules(true, false, typeof(SecurityIdentifier)))
                {
                    if (rule.IdentityReference.Equals(oldId))
                    {
                        sec.AddAccessRule(new RegistryAccessRule(newId, rule.RegistryRights, rule.InheritanceFlags, rule.PropagationFlags, rule.AccessControlType));
                        changed = true;
                    }
                }
                IdentityReference owner = sec.GetOwner(typeof(SecurityIdentifier));
                if (owner != null && owner.Equals(oldId)) { sec.SetOwner(newId); changed = true; }
                if (changed) { key.SetAccessControl(sec); r.Updated++; }
            }
            catch (Exception ex) { r.Failed++; Note(r, key.Name, ex); }

            string[] subs;
            try { subs = key.GetSubKeyNames(); }
            catch (Exception ex) { r.Failed++; Note(r, key.Name, ex); return; }
            foreach (string s in subs) { Walk(key, s, oldId, newId, r); }
        }
    }

    private static void Note(Result r, string name, Exception ex)
    {
        if (r.Errors.Count < 50) { r.Errors.Add(name + ": " + ex.Message); }
    }
}
'@

function Initialize-AclHelper {
    if (-not ('TmAcl' -as [type])) { Add-Type -TypeDefinition $aclSource -Language CSharp }
    foreach ($p in 'SeRestorePrivilege', 'SeBackupPrivilege', 'SeTakeOwnershipPrivilege') {
        if (-not [TmAcl]::EnablePrivilege($p)) { Write-Log "Could not enable $p" 'WARN' }
    }
}

#endregion

#region Profile translation ------------------------------------------------------------

function Mount-Hive {
    param([string]$Name, [string]$File)
    $r = Invoke-Native "$env:SystemRoot\System32\reg.exe" @('load', "HKU\$Name", $File)
    if ($r.ExitCode -ne 0) { throw "reg load $File failed: $($r.Output)" }
}

function Dismount-Hive {
    param([string]$Name)
    for ($i = 1; $i -le 5; $i++) {
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $r = Invoke-Native "$env:SystemRoot\System32\reg.exe" @('unload', "HKU\$Name")
        if ($r.ExitCode -eq 0) { return }
        Start-Sleep -Seconds 2
    }
    Write-Log "Could not unload HKU\$Name. It will unload at the next reboot." 'WARN'
}

function Rename-IfExists {
    param([string]$Path)
    if (Test-Path -LiteralPath $Path) {
        $new = "$Path.premigration-$RunStamp"
        Rename-Item -LiteralPath $Path -NewName (Split-Path $new -Leaf) -ErrorAction Continue
        Write-Log "  Renamed $Path"
    }
}

function Reset-AppIdentity {
    # Clears tenant-bound sign-in state so apps authenticate fresh against the target tenant.
    # Items are renamed rather than deleted where possible.
    param([string]$HiveName, [string]$ProfilePath)
    $hku = "Registry::HKEY_USERS\$HiveName"
    foreach ($ver in '16.0', '15.0') {
        $id = "$hku\Software\Microsoft\Office\$ver\Common\Identity"
        if (Test-Path $id) { Remove-Item $id -Recurse -Force -ErrorAction Continue; Write-Log "  Removed Office $ver identity cache" }
        $olp = "$hku\Software\Microsoft\Office\$ver\Outlook\Profiles"
        if (Test-Path $olp) { Rename-Item $olp -NewName "Profiles.premigration-$RunStamp" -ErrorAction Continue; Write-Log "  Renamed Outlook $ver profiles (a new profile will be created)" }
    }
    Get-ChildItem "$hku\Software\Microsoft\OneDrive\Accounts" -ErrorAction SilentlyContinue |
        Where-Object { $_.PSChildName -like 'Business*' } |
        ForEach-Object { Remove-Item $_.PSPath -Recurse -Force -ErrorAction Continue; Write-Log "  Removed OneDrive account config $($_.PSChildName)" }

    $local = Join-Path $ProfilePath 'AppData\Local'
    Rename-IfExists (Join-Path $local 'Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy')
    Rename-IfExists (Join-Path $local 'Packages\MSTeams_8wekyb3d8bbwe\LocalCache')
    Rename-IfExists (Join-Path $local 'Microsoft\Teams')
    Get-ChildItem (Join-Path $local 'Microsoft\OneDrive\settings') -Directory -Filter 'Business*' -ErrorAction SilentlyContinue |
        ForEach-Object { Rename-IfExists $_.FullName }
}

function Convert-UserProfile {
    param([pscustomobject]$Profile, [pscustomobject]$User)
    $old = $Profile.Sid; $new = $User.TargetSid; $path = $Profile.Path
    Write-Log "Translating profile $path : $($User.SourceUPN) ($old) -> $($User.TargetUPN) ($new)" 'STEP'

    if ($DryRun) {
        Write-Log "[DRY-RUN] Back up ACLs and the ProfileList key to $BackupDir"
        if (-not $SkipAppReset) { Write-Log '[DRY-RUN] Reset Office/Outlook/OneDrive/Teams/WAM identity state' }
        Write-Log "[DRY-RUN] Grant $new full control and ownership on $path, NTUSER.DAT and UsrClass.dat"
        Write-Log "[DRY-RUN] Create ProfileList\$new -> $path and remove ProfileList\$old"
        return
    }

    if (-not (Test-Path $BackupDir)) { New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null }
    $tag = $old.Replace('-', '_')

    # 1. Backups
    $r = Invoke-Native "$env:SystemRoot\System32\reg.exe" @('export', "HKLM\$ProfileListK\$old", (Join-Path $BackupDir "ProfileList_$tag.reg"), '/y')
    if ($r.ExitCode -ne 0) { throw "ProfileList backup failed: $($r.Output)" }
    $r = Invoke-Native "$env:SystemRoot\System32\icacls.exe" @($path, '/save', (Join-Path $BackupDir "ACL_$tag.txt"), '/T', '/C', '/Q')
    Write-Log "  ACL backup exit code $($r.ExitCode)"

    # 2. Registry hives: app reset (NTUSER only) + re-ACL
    Initialize-AclHelper
    $hives = @(
        @{ Name = "TM_NT_$tag"; File = (Join-Path $path 'NTUSER.DAT') },
        @{ Name = "TM_UC_$tag"; File = (Join-Path $path 'AppData\Local\Microsoft\Windows\UsrClass.dat') }
    )
    foreach ($h in $hives) {
        if (-not (Test-Path -LiteralPath $h.File)) { Write-Log "  $($h.File) not found, skipping" 'WARN'; continue }
        Mount-Hive -Name $h.Name -File $h.File
        try {
            if ($h.Name -like 'TM_NT_*' -and -not $SkipAppReset) { Reset-AppIdentity -HiveName $h.Name -ProfilePath $path }
            $res = [TmAcl]::GrantRegistryTree($h.Name, $old, $new)
            Write-Log ("  {0}: {1} keys, {2} updated, {3} failed" -f (Split-Path $h.File -Leaf), $res.Keys, $res.Updated, $res.Failed) $(if ($res.Failed) { 'WARN' } else { 'OK' })
            foreach ($e in $res.Errors) { Write-Log "    $e" 'WARN' }
        }
        finally { Dismount-Hive -Name $h.Name }
    }

    # 3. File system: grant, then take ownership (hive files are included)
    $r = Invoke-Native "$env:SystemRoot\System32\icacls.exe" @($path, '/grant', "*$($new):(OI)(CI)F", '/T', '/C', '/Q')
    Write-Log "  icacls grant exit code $($r.ExitCode)" $(if ($r.ExitCode) { 'WARN' } else { 'OK' })
    if ($r.ExitCode -and $r.Output) { Write-Log "    $($r.Output -split "`n" | Select-Object -First 20 | Out-String)" 'WARN' }
    $r = Invoke-Native "$env:SystemRoot\System32\icacls.exe" @($path, '/setowner', "*$new", '/T', '/C', '/Q')
    Write-Log "  icacls setowner exit code $($r.ExitCode)" $(if ($r.ExitCode) { 'WARN' } else { 'OK' })

    # 4. ProfileList: new SID -> existing folder
    $hklm = [Microsoft.Win32.Registry]::LocalMachine
    $oldKey = $hklm.OpenSubKey("$ProfileListK\$old")
    $newKey = $hklm.CreateSubKey("$ProfileListK\$new")
    try {
        foreach ($n in $oldKey.GetValueNames()) {
            if ($n -in @('Sid', 'RefCount')) { continue }
            $newKey.SetValue($n, $oldKey.GetValue($n, $null, 'DoNotExpandEnvironmentNames'), $oldKey.GetValueKind($n))
        }
        $sidObj = New-Object System.Security.Principal.SecurityIdentifier($new)
        $bin = New-Object byte[] $sidObj.BinaryLength
        $sidObj.GetBinaryForm($bin, 0)
        $newKey.SetValue('Sid', $bin, [Microsoft.Win32.RegistryValueKind]::Binary)
        $newKey.SetValue('RefCount', 0, [Microsoft.Win32.RegistryValueKind]::DWord)
    }
    finally { $oldKey.Close(); $newKey.Close() }
    $hklm.DeleteSubKeyTree("$ProfileListK\$old")
    Write-Log "  ProfileList now maps $new -> $path (source entry removed; backup in $BackupDir)" 'OK'
}

#endregion

#region Leave source / join target -------------------------------------------------------

function Remove-MdmEnrollment {
    $enrollRoot = 'HKLM:\SOFTWARE\Microsoft\Enrollments'
    $guids = @(Get-ChildItem $enrollRoot -ErrorAction SilentlyContinue | Where-Object {
            $_.PSChildName -match '^[0-9A-Fa-f-]{36}$' -and (Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue).ProviderID -eq 'MS DM Server'
        } | ForEach-Object { $_.PSChildName })

    if (-not $guids.Count) { Write-Log 'No Intune MDM enrollment found'; return }

    foreach ($g in $guids) {
        Invoke-Step "Remove MDM enrollment $g (scheduled tasks, registry, backup to $BackupDir)" {
            if (-not (Test-Path $BackupDir)) { New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null }
            Get-ScheduledTask -TaskPath "\Microsoft\Windows\EnterpriseMgmt\$g\" -ErrorAction SilentlyContinue |
                Unregister-ScheduledTask -Confirm:$false -ErrorAction Continue
            try {
                $svc = New-Object -ComObject Schedule.Service; $svc.Connect()
                $svc.GetFolder('\Microsoft\Windows\EnterpriseMgmt').DeleteFolder($g, 0)
            } catch { Write-Log "  Task folder $g : $($_.Exception.Message)" 'WARN' }

            $keys = @(
                "SOFTWARE\Microsoft\Enrollments\$g",
                "SOFTWARE\Microsoft\Enrollments\Status\$g",
                "SOFTWARE\Microsoft\EnterpriseResourceManager\Tracked\$g",
                "SOFTWARE\Microsoft\PolicyManager\AdmxInstalled\$g",
                "SOFTWARE\Microsoft\PolicyManager\Providers\$g",
                "SOFTWARE\Microsoft\Provisioning\OMADM\Accounts\$g",
                "SOFTWARE\Microsoft\Provisioning\OMADM\Logger\$g",
                "SOFTWARE\Microsoft\Provisioning\OMADM\Sessions\$g"
            )
            $i = 0
            foreach ($k in $keys) {
                if (Test-Path "HKLM:\$k") {
                    $i++
                    [void](Invoke-Native "$env:SystemRoot\System32\reg.exe" @('export', "HKLM\$k", (Join-Path $BackupDir "MDM_$($g)_$i.reg"), '/y'))
                    Remove-Item "HKLM:\$k" -Recurse -Force -ErrorAction Continue
                }
            }
        }
    }
    Invoke-Step 'Remove Intune MDM device certificate(s)' {
        Get-ChildItem Cert:\LocalMachine\My | Where-Object { $_.Issuer -match 'Microsoft Intune MDM Device CA' } |
            ForEach-Object { Remove-Item $_.PSPath -Force; Write-Log "  Removed cert $($_.Thumbprint)" }
    }
}

function Wait-TargetJoin {
    param([hashtable]$Map)
    $deadline = (Get-Date).AddMinutes($JoinTimeoutMinutes)
    do {
        Start-Sleep -Seconds 15
        $js = Get-JoinState -Map $Map
        Write-Log "  Join state: $($js.State) $($js.TenantName)"
        if ($js.State -eq 'Target') { return $true }
    } while ((Get-Date) -lt $deadline)
    return $false
}

#endregion

#region Logon notice ---------------------------------------------------------------------

$SysPolicy = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System'

function Set-MigrationNotice {
    param([hashtable]$State)
    if ($DryRun) { Write-Log '[DRY-RUN] Set a "migration in progress" logon notice'; return }
    if (-not $State.LegalNotice) {
        $p = Get-ItemProperty $SysPolicy -ErrorAction SilentlyContinue
        $State.LegalNotice = @{ Caption = $(if ($p) { $p.legalnoticecaption }); Text = $(if ($p) { $p.legalnoticetext }) }
        Save-State $State 'Saved original logon notice'
    }
    Set-ItemProperty $SysPolicy -Name legalnoticecaption -Value 'Device migration in progress'
    Set-ItemProperty $SysPolicy -Name legalnoticetext -Value 'This device is being moved to your new organisation. Please do not sign in. It will restart automatically when finished.'
}

function Restore-MigrationNotice {
    param([hashtable]$State)
    if ($DryRun -or -not $State.LegalNotice) { return }
    $cap = $State.LegalNotice.Caption
    $txt = $State.LegalNotice.Text
    Set-ItemProperty $SysPolicy -Name legalnoticecaption -Value $(if ($cap) { $cap } else { '' })
    Set-ItemProperty $SysPolicy -Name legalnoticetext -Value $(if ($txt) { $txt } else { '' })
}

#endregion

#region Preflight --------------------------------------------------------------------------

function Test-Preflight {
    param([hashtable]$State)
    $fail = New-Object System.Collections.Generic.List[string]
    $warn = New-Object System.Collections.Generic.List[string]

    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $isSystem = $id.User.Value -eq 'S-1-5-18'
    $isAdmin = (New-Object Security.Principal.WindowsPrincipal $id).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) { $fail.Add('Not running elevated') }
    elseif (-not $isSystem) { $warn.Add('Not running as SYSTEM. Execute should run from the staged task or psexec -s') }

    if (-not (Test-Path $MapPath)) { $fail.Add("Map not found: $MapPath"); return @{ Fail = $fail; Warn = $warn; Map = $null } }
    $mj = Get-Content $MapPath -Raw | ConvertFrom-Json
    $map = @{ SourceTenantId = $mj.SourceTenantId; TargetTenantId = $mj.TargetTenantId; Users = @($mj.Users) }
    Write-Log "Map: $($map.Users.Count) users, source $($map.SourceTenantId), target $($map.TargetTenantId)"

    if (-not $State.TargetJoined) {
        if (-not $PackagePath -or -not (Test-Path $PackagePath)) { $fail.Add('Provisioning package (.ppkg) not found') }
        else { Write-Log "Package: $PackagePath" }
    }

    $js = Get-JoinState -Map $map
    Write-Log "Join state: $($js.State) ($($js.TenantName) $($js.TenantId))"
    switch ($js.State) {
        'DomainJoined' { $fail.Add('Device is AD/hybrid joined. This toolkit only handles Entra-joined devices') }
        'OtherTenant'  { $fail.Add("Device is joined to an unexpected tenant ($($js.TenantId))") }
        'NotJoined'    { if (-not $State.SourceLeft) { $warn.Add('Device is not Entra joined. It will be joined to the target tenant') } }
    }

    # Profiles
    $profiles = Get-EntraProfiles
    $matched = @()
    foreach ($p in $profiles) {
        $u = $map.Users | Where-Object { $_.SourceObjectId -and [guid]$_.SourceObjectId -eq $p.ObjectId } | Select-Object -First 1
        $already = $map.Users | Where-Object { $_.TargetSid -eq $p.Sid } | Select-Object -First 1
        if ($already) { Write-Log "Profile $($p.Path) already belongs to target user $($already.TargetUPN)"; continue }
        if (-not $u) { Write-Log "Profile $($p.Path) ($($p.Sid)) has no mapping. It will be left as it is" 'WARN'; continue }
        if (-not (Test-Path -LiteralPath $p.Path)) { $warn.Add("Profile folder missing for $($u.SourceUPN): $($p.Path)"); continue }
        if ($p.Loaded) { $fail.Add("PROFILE_IN_USE: $($u.SourceUPN) is signed in or the profile is loaded") }
        Write-Log "Mapped profile: $($p.Path)  $($u.SourceUPN) -> $($u.TargetUPN)"
        $matched += [pscustomobject]@{ Profile = $p; User = $u }
    }
    if (-not $matched.Count -and -not $State.ProfilesTranslated) { $warn.Add('No mapped profiles found on this device. Only the tenant move will happen') }

    # Fallback sign-in once the device leaves the source tenant
    $adminGroup = @(Get-LocalGroupMember -SID 'S-1-5-32-544' -ErrorAction SilentlyContinue | Where-Object { $_.PrincipalSource -eq 'Local' -and $_.ObjectClass -eq 'User' })
    $enabledLocal = @($adminGroup | Where-Object { $m = $_; (Get-LocalUser -SID $m.SID -ErrorAction SilentlyContinue).Enabled })
    if (-not $enabledLocal.Count) { $warn.Add('No enabled local administrator account. If the target join fails, nobody can sign in to fix it (consider Windows LAPS)') }

    # Power
    $batt = Get-CimInstance Win32_Battery -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($batt -and $batt.BatteryStatus -ne 2 -and $batt.EstimatedChargeRemaining -lt 30) {
        $fail.Add("On battery at $($batt.EstimatedChargeRemaining)%. Connect power")
    }

    # Must not run under the Intune Management Extension during Execute (the MDM removal would affect it)
    if ($Mode -eq 'Execute') {
        $parent = Get-CimInstance Win32_Process -Filter "ProcessId=$PID" | ForEach-Object { Get-CimInstance Win32_Process -Filter "ProcessId=$($_.ParentProcessId)" -ErrorAction SilentlyContinue }
        if ($parent -and $parent.Name -match 'AgentExecutor|IntuneWindowsAgent|IntuneManagementExtension') {
            $fail.Add('Execute must not run directly from Intune. Deploy with -Mode Stage')
        }
    }

    return @{ Fail = $fail; Warn = $warn; Map = $map; Join = $js; Matched = $matched }
}

#endregion

#region Main -------------------------------------------------------------------------------

Write-Log "=== Tenant device migration | Mode: $Mode | Commit: $([bool]$Commit) | Host: $env:COMPUTERNAME ===" 'STEP'
$state = Get-State
if ($state.Completed) { Write-Log 'Migration already completed on this device (state.json). Nothing to do.' 'OK'; exit 0 }

$pf = Test-Preflight -State $state
foreach ($w in $pf.Warn) { Write-Log $w 'WARN' }
foreach ($f in $pf.Fail) { Write-Log $f 'ERROR' }

# --- Stage ---------------------------------------------------------------------------------
if ($Mode -eq 'Stage') {
    if ($pf.Fail | Where-Object { $_ -notlike 'PROFILE_IN_USE*' }) { Write-Log 'Stage aborted: fix the preflight failures first' 'ERROR'; exit 1 }

    $stagedScript = Join-Path $PackageDir (Split-Path $PSCommandPath -Leaf)
    $stagedMap = Join-Path $PackageDir 'MigrationMap.json'
    $stagedPkg = Join-Path $PackageDir 'TargetJoin.ppkg'

    Invoke-Step "Copy toolkit to $PackageDir and restrict access to SYSTEM and Administrators" {
        New-Item -ItemType Directory -Path $PackageDir -Force | Out-Null
        Copy-Item $PSCommandPath $stagedScript -Force
        Copy-Item $MapPath $stagedMap -Force
        Copy-Item $PackagePath $stagedPkg -Force
        [void](Invoke-Native "$env:SystemRoot\System32\icacls.exe" @($WorkRoot, '/inheritance:r', '/grant:r', '*S-1-5-18:(OI)(CI)F', '*S-1-5-32-544:(OI)(CI)F', '/T', '/C', '/Q'))
    }

    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$stagedScript`"", '-Mode', 'Execute',
        '-MapPath', "`"$stagedMap`"", '-PackagePath', "`"$stagedPkg`"", '-JoinTimeoutMinutes', $JoinTimeoutMinutes, '-Commit')
    if ($NotBefore)       { $argList += @('-NotBefore', "`"$($NotBefore.ToString('yyyy-MM-dd HH:mm'))`"") }
    if ($RestartIfInUse)  { $argList += '-RestartIfInUse' }
    if ($GrantLocalAdmin) { $argList += '-GrantLocalAdmin' }
    if ($SkipAppReset)    { $argList += '-SkipAppReset' }
    if ($Reboot)          { $argList += '-Reboot' }
    $argString = $argList -join ' '

    Invoke-Step "Register scheduled task '$TaskName' (SYSTEM, at startup$(if ($NotBefore) { " + once at $NotBefore" }))" {
        $action = New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument $argString
        $triggers = @(New-ScheduledTaskTrigger -AtStartup)
        if ($NotBefore) { $triggers += New-ScheduledTaskTrigger -Once -At $NotBefore }
        $principal = New-ScheduledTaskPrincipal -UserId 'NT AUTHORITY\SYSTEM' -LogonType ServiceAccount -RunLevel Highest
        $settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Hours 4) -MultipleInstances IgnoreNew
        Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $triggers -Principal $principal -Settings $settings -Force | Out-Null
    }
    Write-Log "Task arguments: $argString"
    Write-Log 'Stage complete' 'OK'
    exit 0
}

# --- Preflight ------------------------------------------------------------------------------
if ($Mode -eq 'Preflight') {
    if ($pf.Fail.Count) { Write-Log "Preflight FAILED ($($pf.Fail.Count) issue(s))" 'ERROR'; exit 1 }
    Write-Log 'Preflight passed' 'OK'
    exit 0
}

# --- Execute --------------------------------------------------------------------------------
if ($NotBefore -and (Get-Date) -lt $NotBefore) { Write-Log "Before NotBefore ($NotBefore). Exiting without changes."; exit 3 }

$inUse = @($pf.Fail | Where-Object { $_ -like 'PROFILE_IN_USE*' })
$hard = @($pf.Fail | Where-Object { $_ -notlike 'PROFILE_IN_USE*' })
if ($hard.Count) { Write-Log 'Execute aborted on preflight failures' 'ERROR'; exit 1 }
if ($inUse.Count -and -not $state.ProfilesTranslated) {
    if ($RestartIfInUse) {
        Invoke-Step 'Schedule restart in 10 minutes (profile in use)' {
            [void](Invoke-Native "$env:SystemRoot\System32\shutdown.exe" @('/r', '/t', '600', '/c', 'Your device will restart in 10 minutes to move it to your new organisation. Please save your work.'))
        }
    }
    else { Write-Log 'A mapped profile is in use. Sign the user out, or use -RestartIfInUse' 'WARN' }
    exit 3
}

$map = $pf.Map
$exitCode = 0
try {
    Set-MigrationNotice -State $state

    # Phase 1: profiles
    if (-not $state.ProfilesTranslated) {
        Write-Log 'PHASE 1: Translate profiles' 'STEP'
        $done = @($state.TranslatedProfiles)
        foreach ($m in $pf.Matched) {
            if ($done -contains $m.Profile.Sid) { continue }
            Convert-UserProfile -Profile $m.Profile -User $m.User
            $done += $m.Profile.Sid
            $state.TranslatedProfiles = $done
            Save-State $state "Translated $($m.User.SourceUPN) -> $($m.User.TargetUPN)"
        }
        $state.ProfilesTranslated = $true
        Save-State $state 'Phase 1 complete'
    }

    # Phase 2: leave source
    $js = Get-JoinState -Map $map
    if ($js.State -eq 'Source') {
        Write-Log 'PHASE 2: Leave source tenant' 'STEP'
        Remove-MdmEnrollment
        Invoke-Step 'dsregcmd /leave' {
            $r = Invoke-Native "$env:SystemRoot\System32\dsregcmd.exe" @('/leave')
            Write-Log "  dsregcmd /leave exit $($r.ExitCode)"
            if ((Get-JoinState -Map $map).State -eq 'Source') { throw 'Device is still joined to the source tenant after dsregcmd /leave' }
        }
        $state.SourceLeft = $true
        Save-State $state 'Phase 2 complete'
    }
    elseif ($js.State -in @('NotJoined', 'Target')) { $state.SourceLeft = $true }

    # Phase 3: join target
    if ((Get-JoinState -Map $map).State -ne 'Target') {
        Write-Log 'PHASE 3: Join target tenant' 'STEP'
        Invoke-Step "Install provisioning package $PackagePath" {
            $pkgLog = Join-Path $LogDir "ppkg_$RunStamp"
            New-Item -ItemType Directory -Path $pkgLog -Force | Out-Null
            Install-ProvisioningPackage -PackagePath $PackagePath -ForceInstall -QuietInstall -LogsDirectoryPath $pkgLog | Out-Null
            if (-not (Wait-TargetJoin -Map $map)) { throw "Target tenant join not confirmed within $JoinTimeoutMinutes minutes. See $pkgLog" }
        }
        $state.TargetJoined = $true
        Save-State $state 'Phase 3 complete'
        if (-not $DryRun) { Write-Log 'Joined target tenant' 'OK' }
    }
    else { $state.TargetJoined = $true }

    # Phase 4: post tasks
    if (-not $state.PostDone) {
        Write-Log 'PHASE 4: Post tasks' 'STEP'
        if ($DryRun) { $users = @($pf.Matched | ForEach-Object { $_.User }) }
        else { $users = @($map.Users | Where-Object { @($state.TranslatedProfiles) -contains $_.SourceSid }) }

        $vol = Get-BitLockerVolume -MountPoint $env:SystemDrive -ErrorAction SilentlyContinue
        $rp = if ($vol) { @($vol.KeyProtector | Where-Object KeyProtectorType -eq 'RecoveryPassword') } else { @() }
        foreach ($k in $rp) {
            Invoke-Step "Escrow BitLocker recovery key $($k.KeyProtectorId) to the target tenant" {
                try { BackupToAAD-BitLockerKeyProtector -MountPoint $env:SystemDrive -KeyProtectorId $k.KeyProtectorId | Out-Null }
                catch { Write-Log "  BitLocker escrow failed: $($_.Exception.Message). Retry after reboot or rotate the key from Intune" 'WARN' }
            }
        }

        if ($GrantLocalAdmin) {
            foreach ($u in $users) {
                Invoke-Step "Add AzureAD\$($u.TargetUPN) to local Administrators" {
                    $r = Invoke-Native "$env:SystemRoot\System32\net.exe" @('localgroup', 'Administrators', "AzureAD\$($u.TargetUPN)", '/add')
                    if ($r.ExitCode -ne 0) { Write-Log "  $($r.Output)" 'WARN' }
                }
            }
        }

        $primary = $users | Select-Object -First 1
        if ($primary) {
            Invoke-Step "Set the last signed-in user to AzureAD\$($primary.TargetUPN)" {
                $lui = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Authentication\LogonUI'
                Set-ItemProperty $lui -Name LastLoggedOnUser -Value "AzureAD\$($primary.TargetUPN)"
                Set-ItemProperty $lui -Name LastLoggedOnSAMUser -Value "AzureAD\$($primary.TargetUPN)"
                Set-ItemProperty $lui -Name LastLoggedOnUserSID -Value $primary.TargetSid
                if ($primary.TargetDisplayName) { Set-ItemProperty $lui -Name LastLoggedOnDisplayName -Value $primary.TargetDisplayName }
            }
        }

        Restore-MigrationNotice -State $state
        Invoke-Step "Remove scheduled task and staged package (the .ppkg holds a bulk token)" {
            Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
            if (Test-Path $PackageDir) { Remove-Item $PackageDir -Recurse -Force -ErrorAction Continue }
        }
        $state.PostDone = $true
        $state.Completed = $true
        Save-State $state 'Migration completed'
    }

    Write-Log $(if ($DryRun) { 'Dry run complete. Re-run with -Commit to make changes.' } else { 'MIGRATION COMPLETE' }) 'OK'
    if ($Reboot) { Invoke-Step 'Restart in 60 seconds' { [void](Invoke-Native "$env:SystemRoot\System32\shutdown.exe" @('/r', '/t', '60', '/c', 'Device migration complete. Restarting.')) } }
}
catch {
    $exitCode = 2
    Write-Log "FAILED: $($_.Exception.Message)" 'ERROR'
    Write-Log $_.ScriptStackTrace 'ERROR'
    Write-Log 'State is saved. Fix the cause and re-run Execute (or reboot to let the task retry). Completed phases will be skipped.' 'WARN'
}
exit $exitCode

#endregion
