#Requires -Version 7.0
<#
.SYNOPSIS
    Get-DomainGroupGuests.ps1 - Lists the external guests in a domain's Teams / Microsoft 365
    Groups in the SOURCE tenant, as a CSV ready for Invite External Users on the target.

.DESCRIPTION
    Guest accounts don't migrate with a Team or Group, so external collaborators lose access
    after the move. This captures who they were, before cutover:
      1. Finds the domain's Teams / M365 Groups - from Discovery's 06_M365Groups.csv /
         11_Teams.csv (or the Assessment workbook) when -Source is given, otherwise every
         Microsoft 365 group whose mail address is on -Domain.
      2. Lists each group's members whose userType is Guest.
      3. Writes one row per guest per group: Email, Name, Groups (the group's mail nickname),
         plus GroupDisplayName / GroupMail / Role for reference.
    The CSV is in Invite External Users' "simple list" format - after migration, run that page
    on the DESTINATION tenant with this CSV and it invites each guest and adds them back to the
    same-named group. Check the Groups column matches the destination group first.

    Read-only. Sign in with a SOURCE tenant admin (Global Reader is enough).

.PARAMETER Domain
    The domain being migrated, e.g. contoso.com.
.PARAMETER Source
    Optional Discovery folder / assessment folder / Assessment workbook - scopes the groups to
    exactly the ones Discovery found for this domain.
.PARAMETER OutputCsv
    Folder or .csv path. Defaults to the Logs folder.
.PARAMETER TenantId
    Optional tenant id / domain to sign into.
#>
param(
    [Parameter(Mandatory)][string]$Domain,
    [string]$Source = '',
    [string]$OutputCsv = '',
    [string]$TenantId = 'ourvolaris.onmicrosoft.com'   # source tenant (v2.9.267)
)

$ErrorActionPreference = 'Stop'
$Domain = $Domain.Trim().TrimStart('@').ToLowerInvariant()
. (Join-Path $PSScriptRoot 'TargetCommon.ps1')   # logging + Import-SourceRows
Start-TargetLog -Name 'DomainGroupGuests' -Tag $Domain

$csvName = "DomainGroupGuests-$Domain-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
if (-not $OutputCsv) { $OutputCsv = Split-Path $script:resultsCsv -Parent }
if ((Test-Path $OutputCsv -PathType Container) -or ($OutputCsv -notmatch '\.csv$')) { $OutputCsv = Join-Path $OutputCsv $csvName }
$outDir = Split-Path -Parent $OutputCsv
if ($outDir -and -not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }

Log "=== Domain Team / Group Guests (source) ==="
Log "Domain       : $Domain"
Log "Output CSV   : $OutputCsv"

# ── Which groups (ids from Discovery, if given) ──────────────────────────────────
$groupIds = @()
if ($Source) {
    foreach ($spec in @(@{ Csv = '06_M365Groups.csv'; Sheet = 'M365 Groups' }, @{ Csv = '11_Teams.csv'; Sheet = 'Teams' })) {
        try {
            $rows = Import-SourceRows -Source $Source -CsvName $spec.Csv -SheetName $spec.Sheet
            $groupIds += @($rows | ForEach-Object { "$($_.GroupId)" } | Where-Object { $_ -match '^[0-9a-f-]{36}$' })
        } catch { Log "  ($($spec.Csv): $($_.Exception.Message.Split([Environment]::NewLine)[0]))" }
    }
    $groupIds = @($groupIds | Select-Object -Unique)
    Log "Discovery lists $($groupIds.Count) Team/Group id(s) for this domain"
}

# ── Graph (raw REST only - see Invite-externalUsers.ps1 for why) ─────────────────
. (Join-Path $PSScriptRoot 'Ensure-GraphModules.ps1')
$scopes = @('Group.Read.All', 'GroupMember.Read.All', 'User.Read.All')
try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
Log 'Connecting to Microsoft Graph - sign in with a SOURCE tenant admin when the browser opens...'
$connect = @{ Scopes = $scopes; NoWelcome = $true; ErrorAction = 'Stop' }
if ($TenantId) { $connect.TenantId = $TenantId }
try { Connect-MgGraph @connect; Log "Connected as $((Get-MgContext).Account)" }
catch { Log "ERROR: Graph sign-in failed: $($_.Exception.Message.Split([Environment]::NewLine)[0])"; exit 1 }

function Invoke-GraphAll {
    param([string]$Uri, [hashtable]$Headers = @{})
    $out = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    while ($next) {
        for ($attempt = 1; $attempt -le 5; $attempt++) {
            try { $resp = Invoke-MgGraphRequest -Method GET -Uri $next -Headers $Headers -OutputType PSObject -ErrorAction Stop; break }
            catch {
                $code = $null; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
                if ($code -in 429, 503, 504 -and $attempt -lt 5) { Start-Sleep -Seconds ([math]::Min(60, [math]::Pow(2, $attempt))); continue }
                throw
            }
        }
        if ($resp.value) { $out.AddRange(@($resp.value)) } elseif ($resp.id) { $out.Add($resp) }
        $next = $resp.'@odata.nextLink'
    }
    return $out.ToArray()
}

$groups = @()
if ($groupIds.Count) {
    foreach ($id in $groupIds) {
        try { $groups += Invoke-GraphAll -Uri "https://graph.microsoft.com/v1.0/groups/$($id)?`$select=id,displayName,mail,mailNickname,resourceProvisioningOptions" }
        catch { Log "  ! group $id not found in this tenant - skipped" }
    }
} else {
    Log "No Discovery source given - finding Microsoft 365 groups with a mail address on @$Domain ..."
    $uri = "https://graph.microsoft.com/v1.0/groups?`$filter=groupTypes/any(c:c eq 'Unified') and endsWith(mail,'@$Domain')&`$count=true&`$select=id,displayName,mail,mailNickname,resourceProvisioningOptions&`$top=999"
    try { $groups = Invoke-GraphAll -Uri $uri -Headers @{ ConsistencyLevel = 'eventual' } }
    catch { Log "ERROR: group search failed: $($_.Exception.Message.Split([Environment]::NewLine)[0])"; exit 1 }
}
Log "Checking $($groups.Count) Team(s)/Group(s) for guests..."

$rows = [System.Collections.Generic.List[object]]::new()
$i = 0
foreach ($g in $groups) {
    $i++
    if ($i % 25 -eq 0) { Log "  ...$i / $($groups.Count)" }
    $kind = if (@($g.resourceProvisioningOptions) -contains 'Team') { 'Team' } else { 'Group' }
    foreach ($rel in 'owners', 'members') {
        try { $people = Invoke-GraphAll -Uri "https://graph.microsoft.com/v1.0/groups/$($g.id)/$rel/microsoft.graph.user?`$select=id,displayName,mail,userPrincipalName,userType,otherMails&`$top=999" }
        catch { Log "  ! $($g.displayName): could not read $rel - $($_.Exception.Message.Split([Environment]::NewLine)[0])"; continue }
        foreach ($u in ($people | Where-Object { $_.userType -eq 'Guest' })) {
            $email = if ($u.mail) { $u.mail } elseif (@($u.otherMails).Count) { @($u.otherMails)[0] } else { '' }
            if (-not $email) { Log "  ! $($g.displayName): guest '$($u.displayName)' has no email - skipped"; continue }
            $rows.Add([pscustomobject]@{
                Email            = $email
                Name             = $u.displayName
                Groups           = $g.mailNickname
                GroupDisplayName = $g.displayName
                GroupMail        = $g.mail
                GroupKind        = $kind
                Role             = if ($rel -eq 'owners') { 'Owner' } else { 'Member' }
            })
        }
    }
}

try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}

# A guest who is both owner and member of a group appears once (as Owner)
$rows = @($rows | Sort-Object Email, Groups, @{ Expression = { $_.Role -ne 'Owner' } } | Group-Object Email, Groups | ForEach-Object { $_.Group[0] })
if ($rows.Count -eq 0) {
    Log ''
    Log "No guests found in the domain's $($groups.Count) Team(s)/Group(s) - no CSV written."
    exit 0
}
$rows | Export-Csv -Path $OutputCsv -NoTypeInformation -Encoding UTF8

Log ''
Log '=== Guests per Team / Group ==='
$rows | Group-Object GroupDisplayName | Sort-Object Name | ForEach-Object {
    Log "$($_.Name)  ($($_.Count) guest(s))"
    foreach ($r in $_.Group) { Log "    $($r.Email)  [$($r.Role)]" }
}
Log ''
Log "=== Complete: $($rows.Count) guest membership(s), $(@($rows.Email | Select-Object -Unique).Count) distinct guest(s), $(@($rows.Groups | Select-Object -Unique).Count) Team(s)/Group(s) ==="
Log "CSV : $OutputCsv"
Log "Log : $($script:logFile)"
