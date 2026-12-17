# Tenant Device Migration toolkit

Moves Entra-joined Windows laptops from a source tenant to a target tenant without rebuilding them. Each user's existing profile (desktop, documents, app settings, browser data) is kept in place and re-pointed to their new target account. No third-party agent or server is needed.

**In the Migration Toolkit:** Migration › Device Tenant Move runs steps 1 and 2 below (build the map, build the Intune package) and can run Preflight or an Execute dry run on the PC it's on. Its output folder defaults to `Documents\TenantDeviceMigration`: keep it outside the toolkit folder, because the map holds user data and the `.ppkg` is a join token.

| File | Runs where | Purpose |
|---|---|---|
| `New-DeviceMigrationPackage.ps1` | Admin workstation, PowerShell 7 | Builds the Win32 app source folder, detection script, settings and (with IntuneWinAppUtil) the `.intunewin` |
| `Start-DeviceMigrationLocal.ps1` | Used by the toolkit | Opens an elevated window for Preflight / Execute dry run on this PC (never `-Commit`) |
| `New-TenantMigrationMap.ps1` | Admin workstation, PowerShell 7 | Device CSV + user map CSV → readiness report + `MigrationMap.json` |
| `Invoke-DeviceTenantMigration.ps1` | On each laptop, as SYSTEM, Windows PowerShell 5.1 | Preflight / Stage / Execute the migration |
| `TargetJoin.ppkg` | You create this (see below) | Bulk enrollment token for the target tenant |

## How it works

On the device, Execute runs four resumable phases. Progress is recorded in `C:\ProgramData\TenantMigration\state.json`.

1. **Translate profiles.** Entra user SIDs come straight from the object ID (`S-1-12-1-…`), so the target user's SID can be calculated before the device ever sees the target tenant. For each mapped profile:
   - Back up the ACLs (`icacls /save`) and the ProfileList key.
   - Reset tenant-bound app sign-in state.
   - Grant the target SID full control and ownership of the profile folder, `NTUSER.DAT` and `UsrClass.dat`.
   - Create a ProfileList entry that points the target SID at the existing folder.

   When the target user signs in, Windows loads the old profile as theirs.
2. **Leave the source tenant.** Remove the local Intune MDM enrollment (tasks, registry, certificate), then run `dsregcmd /leave`.
3. **Join the target tenant.** `Install-ProvisioningPackage` with a bulk enrollment token. The device joins Entra and auto-enrolls in target Intune.
4. **Post tasks.** Escrow the BitLocker key to the target tenant, optionally add the user to local admins, set the last signed-in user to `AzureAD\<target UPN>`, remove the staged files, then reboot.

Nothing changes without `-Commit`. A logon notice ("migration in progress, do not sign in") is shown while Execute runs.

## Prerequisites

**Target tenant**
- Target users exist, are enabled and licensed. Mailbox and OneDrive data migration is handled separately (Fly, MigrationWiz, etc.).
- Entra › Devices › Device settings:
  - Users may join devices: All, or a group containing the package account.
  - **Require MFA to register or join devices: No.** Bulk-token joins fail otherwise.
  - Maximum devices per user: high enough for the package account.
- Conditional Access: exclude the `package_<guid>@…` account (created by Windows Configuration Designer) from policies that would block it, and exclude the Device Registration Service from MFA-to-register.
- Intune automatic enrollment (MDM user scope) enabled for All, or a group that includes the package account.

**Creating `TargetJoin.ppkg`**
1. Install Windows Configuration Designer (Microsoft Store).
2. Choose *Provision desktop devices*. Untick *Set up device* (so the device name isn't changed) and untick network/local admin unless you need them.
3. *Account Management* › *Enroll in Azure AD* › *Get Bulk Token*, then sign in as a target admin.
4. Export the package unencrypted (encrypted packages need a password at install).
5. The bulk token is valid for a maximum of 180 days. Treat the .ppkg as a secret: it lets anyone join devices to your tenant. When the project finishes, delete the `package_…` account in the target tenant to revoke it.

**Source side**
- Laptops must be Entra joined (not hybrid) and online in source Intune, so the package can reach them.
- Each laptop needs a working fallback sign-in (Windows LAPS local admin). Preflight warns if none is found.

## Workflow

```powershell
# 1. Build the map and check device readiness (admin workstation, PowerShell 7)
.\New-TenantMigrationMap.ps1 -DeviceCsv .\Wave1-Devices.csv -UserMapCsv .\UserMap.csv `
    -SourceTenant source.onmicrosoft.com -TargetTenant target.onmicrosoft.com `
    -DeployGroupName "SG-TenantMigration-Wave1"            # dry run
# ...review DeviceReadiness_<timestamp>.csv, then re-run with -Commit to fill the group
```

2. Build a Win32 app (IntuneWinAppUtil) from a folder containing `Invoke-DeviceTenantMigration.ps1`, `MigrationMap.json` and `TargetJoin.ppkg`.
   - **Install command:**
     `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Invoke-DeviceTenantMigration.ps1 -Mode Stage -NotBefore "2027-01-15 18:00" -RestartIfInUse -Reboot -Commit`
   - **Detection:** custom script `Detect-DeviceMigration.ps1` (written by `New-DeviceMigrationPackage.ps1`): installed when `C:\ProgramData\TenantMigration\Package\MigrationMap.json` **or** `C:\ProgramData\TenantMigration\state.json` exists. Intune ANDs multiple file rules, so this can't be done with two file rules.
   - **Install behaviour:** System. Assign *Required* to the wave group.
3. At `NotBefore` the task runs:
   - If a mapped user is signed in, it schedules a restart with a 10-minute warning.
   - At startup, before anyone signs in, it runs the migration and reboots.
4. The user signs in as `target UPN` and finds their desktop as it was. Outlook, Teams and OneDrive sign in fresh against the target tenant.

**Manual / war-room run on one device (no Intune):**
```powershell
psexec -s -i powershell.exe   # SYSTEM shell
.\Invoke-DeviceTenantMigration.ps1                                   # preflight
.\Invoke-DeviceTenantMigration.ps1 -Mode Execute                     # dry run
.\Invoke-DeviceTenantMigration.ps1 -Mode Execute -Reboot -Commit     # do it
```

## Input files

`Wave1-Devices.csv`
```
DeviceName
LT-001
LT-002
```
`UserMap.csv`
```
SourceUPN,TargetUPN
jane.smith@source.com,jane.smith@target.com
```

## Logs, state and rollback

- Logs: `C:\ProgramData\TenantMigration\Logs\` (the ppkg install logs are in a sub-folder)
- Backups per run: `C:\ProgramData\TenantMigration\Backup\<timestamp>\`
  - `ProfileList_<sid>.reg`: import it to restore the source user's ProfileList entry
  - `ACL_<sid>.txt`: restore with `icacls C:\Users /restore ACL_<sid>.txt`
  - `MDM_*.reg`: the removed enrollment keys, for reference only
- If a phase fails, fix the cause and re-run Execute, or reboot to let the task retry. Completed phases are skipped.
- A full rollback to the source tenant means: restore the ProfileList entry and ACLs, then rejoin the source tenant (Settings › Access work or school, or a source bulk token). The target SID's added ACEs are harmless and can stay.

## Known limitations / test first

- **Not yet tested on a real device.** Pilot on a VM with a snapshot, then a handful of IT laptops, before a wave.
- Entra-joined only. Hybrid and AD-joined devices are refused.
- Policies applied by source Intune stay "tattooed" until target Intune policies overwrite them. Win32 apps from the source stay installed.
- OneDrive Known Folder Move: Desktop/Documents still point to the `OneDrive - <Source>` folder after migration. The data is local and intact. Target KFM policy will move it into `OneDrive - <Target>`, or redirect it yourself.
- Windows Hello for Business: the user sets up a new PIN for the target tenant. Old containers aren't removed.
- Store/AppX apps re-register at first sign-in. If Start or Search misbehaves for a user, run `Get-AppxPackage | % { Add-AppxPackage -Register "$($_.InstallLocation)\AppxManifest.xml" -DisableDevelopmentMode }` as that user.
- The device record in source Entra/Intune isn't deleted. Clean it up from the source tenant after the wave.
- Bulk-enrolled devices have no Intune primary user. Set it afterwards if you rely on it.
