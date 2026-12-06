#Requires -Version 7.0
<#
.SYNOPSIS
    New-DistributionGroups.ps1 — Creates any Distribution Groups / mail-enabled security groups
    from Discovery that don't already exist in the destination tenant, and adds their members.

.DESCRIPTION
    Reads 03_DistributionGroups.csv (written by every Run-Assessment.ps1 assessment, or the
    older search-domain.ps1) and, for each row:
      1. Checks whether a group with the same Alias already exists in the DESTINATION tenant.
      2. If not, creates it — as a Distribution Group or Mail-Enabled Security Group, matching
         the source GroupType — using the DESTINATION TENANT's onmicrosoft.com address as its
         primary SMTP address (e.g. sales@mbuaepts.onmicrosoft.com), since the real vanity
         domain isn't verified on the destination tenant yet at this point in a migration. Run
         Update-DistributionGroupDomain.ps1 afterwards, once the domain has cut over, to flip
         the primary address back to the real one.
      3. Adds every member captured in Discovery's Members column, resolving each one's NEW
         (destination-tenant) address the same way Restore-ProxyAddresses.ps1 and
         Restore-DomainTeamMemberships.ps1 do — via -MappingCsv (the Fly exchange mapping file,
         authoritative) or -CustomerPrefix (derives <local-part>@<tenant domain> as a fallback).
      4. Membership is synced on every run, not just at creation - a group that already exists
         still gets any missing members added. Existing members and existing groups are left
         alone (idempotent - safe to re-run).

    Connects to Exchange Online — sign in with the DESTINATION tenant admin account.

.PARAMETER DiscoveryFolder
    Path to the domain's discovery output folder (or its Discovery subfolder directly).

.PARAMETER CustomerPrefix
    Settings > Customers Prefix (e.g. "AEP"). Looked up in
    %APPDATA%\FlyMigration\config.json to derive the destination tenant's onmicrosoft.com
    domain from that customer's AccountName (e.g. itvolaris@mbuaepts.onmicrosoft.com ->
    mbuaepts.onmicrosoft.com) — required to build the temporary primary address new groups are
    created with.

.PARAMETER MappingCsv
    Optional. The Fly exchange mapping file (Source/Destination columns) used to resolve each
    member's new destination-tenant address. Accepts .xlsx (via ImportExcel) or .csv. Falls
    back to -CustomerPrefix's tenant domain for anyone not found in it.

.PARAMETER WhatIf
    Preview which groups would be created and which members would be added, without making
    any changes.

.EXAMPLE
    .\New-DistributionGroups.ps1 -DiscoveryFolder "C:\...\aep-italia.it" -CustomerPrefix AEP -WhatIf

.EXAMPLE
    .\New-DistributionGroups.ps1 -DiscoveryFolder "C:\...\aep-italia.it" -CustomerPrefix AEP `
        -MappingCsv ".\AEP mapping exchange.xlsx"

.NOTES
    Not yet exercised against a live tenant - run with -WhatIf first and read the results CSV
    closely before trusting a live run.
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$DiscoveryFolder,

    [Parameter(Mandatory = $true)]
    [string]$CustomerPrefix,

    [string]$MappingCsv = '',
    [switch]$WhatIf
)

$ErrorActionPreference = 'Stop'

# ── Logging ──────────────────────────────────────────────────────────────────────
$_logDir = 'C:\Users\andyw\OneDrive - Andy White\Contracts\Jolera\Migrations\Logs'
if (-not (Test-Path $_logDir)) { New-Item -ItemType Directory -Path $_logDir -Force | Out-Null }
$logFile = Join-Path $_logDir "new-distribution-groups-$(Get-Date -Format 'yyyyMMdd-HHmmss').log"
function Log { param([string]$m) $ts = Get-Date -Format 'HH:mm:ss'; "$ts $m" | Tee-Object -FilePath $logFile -Append | Write-Host }

$_reportsDir = 'C:\Users\andyw\OneDrive - Andy White\Contracts\Jolera\Migrations\Logs'
if (-not (Test-Path $_reportsDir)) { New-Item -ItemType Directory -Path $_reportsDir -Force | Out-Null }
$resultsCsv = Join-Path $_reportsDir "NewDistributionGroups-$CustomerPrefix-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"

Log "=== New Distribution Groups$(if ($WhatIf) { ' [WhatIf]' }) ==="
Log "Customer      : $CustomerPrefix"
if ($MappingCsv) { Log "Mapping file  : $MappingCsv" }
Log "Results CSV   : $resultsCsv"

# ── Resolve the Discovery folder + source CSV ──────────────────────────────────────
$discFolder = $DiscoveryFolder.Trim().Trim('"')
$candidate  = Join-Path $discFolder 'Discovery'
if ((Split-Path $discFolder -Leaf) -ne 'Discovery' -and (Test-Path $candidate)) {
    $discFolder = $candidate
}
$csvPath = Join-Path $discFolder '03_DistributionGroups.csv'
if (-not (Test-Path $csvPath)) {
    Log "ERROR: 03_DistributionGroups.csv not found in: $discFolder"
    exit 1
}
$rows = @(Import-Csv -Path $csvPath -Encoding UTF8 | Where-Object { $_.Alias })
Log "Loaded $($rows.Count) group(s) from 03_DistributionGroups.csv"

# ── Members: 03_DistributionGroups.csv's Members column, or 03b_DistributionGroup_Members.csv ──
# The assessment engine writes a pipe-separated Members column on 03. search-domain.ps1 (the
# Discovery screen) writes membership to a separate 03b file instead (GroupEmail/MemberEmail, or
# GroupPrimarySmtpAddress/MemberAddress), with a '(no members)' row - blank MemberEmail - for
# empty groups. Load 03b keyed by group address so either layout works.
$membersByGroupEmail = $null
$hasMembersColumn = $rows.Count -gt 0 -and $null -ne $rows[0].PSObject.Properties['Members']
$membersCsvPath = Join-Path $discFolder '03b_DistributionGroup_Members.csv'
if (-not $hasMembersColumn -and (Test-Path $membersCsvPath)) {
    $membersByGroupEmail = @{}
    foreach ($m in @(Import-Csv -Path $membersCsvPath -Encoding UTF8)) {
        $gAddr = if ($m.PSObject.Properties['GroupPrimarySmtpAddress']) { "$($m.GroupPrimarySmtpAddress)" } else { "$($m.GroupEmail)" }
        $mAddr = if ($m.PSObject.Properties['MemberAddress']) { "$($m.MemberAddress)" } else { "$($m.MemberEmail)" }
        if (-not $gAddr) { continue }
        $key = $gAddr.Trim().ToLowerInvariant()
        if (-not $membersByGroupEmail.ContainsKey($key)) { $membersByGroupEmail[$key] = [System.Collections.Generic.List[string]]::new() }
        if ($mAddr) { $membersByGroupEmail[$key].Add($mAddr.Trim()) }
    }
    Log "Loaded members for $($membersByGroupEmail.Count) group(s) from 03b_DistributionGroup_Members.csv"
}
if ($rows.Count -eq 0) {
    Log "Nothing to create."
    exit 0
}

# ── Resolve the destination tenant's onmicrosoft.com domain ───────────────────────
$cfgPath = Join-Path $env:APPDATA 'FlyMigration\config.json'
$tenantDomain = $null
if (Test-Path $cfgPath) {
    try {
        $cfg      = Get-Content $cfgPath -Raw | ConvertFrom-Json
        $customer = @($cfg.Customers) | Where-Object { $_.Prefix -and $_.Prefix.ToLower() -eq $CustomerPrefix.ToLower() } | Select-Object -First 1
        if ($customer -and $customer.AccountName -and $customer.AccountName -match '@(.+)$') {
            $tenantDomain = $Matches[1]
        }
    } catch { }
}
if (-not $tenantDomain) {
    Log "ERROR: Could not resolve a tenant domain for customer '$CustomerPrefix' from config.json. Check Settings > Customers."
    exit 1
}
Log "Destination tenant domain: $tenantDomain"

# ── Load the member address mapping (old -> new), if given ────────────────────────
$mappingTable = @{}
if ($MappingCsv) {
    if (-not (Test-Path $MappingCsv)) {
        Log "WARNING: -MappingCsv not found: $MappingCsv — continuing without it"
    } else {
        try {
            $mapRows = if ($MappingCsv -match '\.xlsx$') {
                Import-Module ImportExcel -DisableNameChecking -ErrorAction Stop
                @(Import-Excel -Path $MappingCsv -ErrorAction Stop)
            } else {
                @(Import-Csv -Path $MappingCsv -Encoding UTF8 -ErrorAction Stop)
            }
            foreach ($m in $mapRows) {
                $src = "" + $m.Source
                $dst = "" + $m.Destination
                if ($src -and $dst) { $mappingTable[$src.ToLowerInvariant()] = $dst }
            }
            Log "Loaded $($mappingTable.Count) address mapping(s) from -MappingCsv"
        } catch {
            Log "WARNING: Could not read -MappingCsv: $($_.Exception.Message.Split([Environment]::NewLine)[0])"
        }
    }
}

function Resolve-NewAddress {
    param([string]$OldAddress)
    if (-not $OldAddress) { return $null }
    $key = $OldAddress.ToLowerInvariant()
    if ($mappingTable.ContainsKey($key)) { return $mappingTable[$key] }
    if ($OldAddress -match '^([^@]+)@') { return "$($Matches[1])@$tenantDomain" }
    return $null
}

# ── Throttling/session-hiccup-aware retry wrapper ──────────────────────────────────
# EXO's REST-backed cmdlets can return a transient error (or, worse, just no result) under
# sustained back-to-back single-item calls like this script makes - retries a few times with
# backoff before giving up, and always surfaces the real error message via $script:lastExoError
# rather than a silent 'catch {}' that made a throttling hiccup indistinguishable from a
# genuinely-missing group.
$script:lastExoError = $null
function Invoke-ExoRetry {
    param([scriptblock]$Script, [int]$MaxAttempts = 3)
    $script:lastExoError = $null
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            return & $Script
        } catch {
            $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
            $script:lastExoError = $msg
            $transient = $msg -match 'throttl|too many|try again|temporarily|timed? ?out|timeout|session|connection|server was not found|service unavailable|50[0-9]\b|429'
            if ($transient -and $attempt -lt $MaxAttempts) {
                Start-Sleep -Seconds ([math]::Pow(2, $attempt))
                continue
            }
            return $null
        }
    }
    return $null
}

# Same retry-on-transient behaviour, but rethrows the final error instead of swallowing it -
# for calls whose caller needs to distinguish specific real errors (e.g. 'already a member').
function Invoke-ExoRetryThrowing {
    param([scriptblock]$Script, [int]$MaxAttempts = 3)
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            return & $Script
        } catch {
            $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
            $transient = $msg -match 'throttl|too many|try again|temporarily|timed? ?out|timeout|session|connection|server was not found|service unavailable|50[0-9]\b|429'
            if ($transient -and $attempt -lt $MaxAttempts) {
                Start-Sleep -Seconds ([math]::Pow(2, $attempt))
                continue
            }
            throw
        }
    }
}

# ── Connect to Exchange Online (destination tenant) ────────────────────────────────
$mod = Get-Module -ListAvailable -Name 'ExchangeOnlineManagement' -ErrorAction SilentlyContinue
if (-not $mod) {
    Log 'ERROR: ExchangeOnlineManagement module is not installed.'
    exit 1
}
Import-Module 'ExchangeOnlineManagement' -ErrorAction Stop

# Disconnect any existing session first - a session left over from an earlier script run
# (e.g. Discovery, moments earlier, against the SOURCE tenant) is otherwise silently reused
# instead of prompting fresh, and -Organization below would be the only thing standing
# between this run and creating everything against the wrong tenant.
try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}

Log "Connecting to Exchange Online ($tenantDomain) — sign in with the DESTINATION tenant admin account when the browser opens..."
try {
    Connect-ExchangeOnline -Organization $tenantDomain -ShowBanner:$false -DisableWAM -ErrorAction Stop
    Log 'Connected to Exchange Online.'
} catch {
    Log "ERROR: Failed to connect to Exchange Online: $($_.Exception.Message.Split([Environment]::NewLine)[0])"
    exit 1
}

$results = [System.Collections.Generic.List[object]]::new()
$created = 0; $existing = 0; $failed = 0
$membersAdded = 0; $membersSkipped = 0; $membersFailed = 0
$rowsWithNoMembersColumn = 0

foreach ($row in $rows) {
    $alias       = $row.Alias
    $displayName = if ($row.DisplayName) { $row.DisplayName } else { $alias }
    $isSecurity  = $row.GroupType -eq 'MailUniversalSecurityGroup'
    $tenantAddress = "$alias@$tenantDomain"

    Log "--- $displayName [$alias] ---"

    # A short pacing gap between groups - EXO's per-item Get-DistributionGroup/Get-Recipient
    # cmdlets throttle hard under a tight back-to-back loop like this one.
    Start-Sleep -Milliseconds 300

    # ── Find or create ──────────────────────────────────────────────────────────
    # Exact -Identity lookups only (Alias, then the temporary tenant address) - never a -Filter
    # wildcard. A loose '-like *alias@*' filter (the form this used to use) matches ANY
    # EmailAddresses entry containing that substring anywhere - including X500/legacyDN entries
    # - so a short/common alias like 'ict' or 'bes' could silently match an unrelated recipient
    # and get reported as 'Already exists', when the real group was never actually created.
    $dg = Invoke-ExoRetry { Get-DistributionGroup -Identity $alias -ErrorAction Stop }
    $lookupErr = $script:lastExoError
    if (-not $dg) {
        $dg = Invoke-ExoRetry { Get-DistributionGroup -Identity "$alias@$tenantDomain" -ErrorAction Stop }
        if ($script:lastExoError) { $lookupErr = $script:lastExoError }
    }
    if (-not $dg) {
        $dg = Invoke-ExoRetry { Get-Recipient -Identity $alias -ErrorAction Stop }
        if ($script:lastExoError) { $lookupErr = $script:lastExoError }
    }

    if ($dg) {
        Log "  Already exists: $($dg.PrimarySmtpAddress)"
        $existing++
        $results.Add([pscustomobject]@{ DisplayName = $displayName; Alias = $alias; Result = 'AlreadyExists'; Address = "$($dg.PrimarySmtpAddress)"; Message = '' })
    }
    elseif ($WhatIf) {
        Log "  WhatIf: would create as $(if ($isSecurity) { 'Mail-Enabled Security Group' } else { 'Distribution Group' }) with primary $tenantAddress"
        $results.Add([pscustomobject]@{ DisplayName = $displayName; Alias = $alias; Result = 'WhatIf-WouldCreate'; Address = $tenantAddress; Message = '' })
    }
    else {
        try {
            $newParams = @{
                Name               = $displayName
                Alias              = $alias
                PrimarySmtpAddress = $tenantAddress
                ErrorAction        = 'Stop'
            }
            if ($isSecurity) { $newParams.Type = 'Security' }
            $dg = New-DistributionGroup @newParams
            Log "  CREATED: $tenantAddress"
            $created++

            if ($row.HiddenFromAddressListsEnabled -eq 'True') {
                try { Set-DistributionGroup -Identity $alias -HiddenFromAddressListsEnabled $true -ErrorAction Stop } catch { }
            }
            $results.Add([pscustomobject]@{ DisplayName = $displayName; Alias = $alias; Result = 'Created'; Address = $tenantAddress; Message = '' })
        } catch {
            $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
            Log "  FAILED to create: $msg"
            $failed++
            $results.Add([pscustomobject]@{ DisplayName = $displayName; Alias = $alias; Result = 'Failed'; Address = $tenantAddress; Message = $msg })
            continue
        }
    }

    # ── Members ──────────────────────────────────────────────────────────────────
    if (-not $dg -and -not $WhatIf) { continue }
    # Address the group by the GUID actually resolved/created above - not the raw CSV $alias -
    # so a case/character mismatch between the CSV and the real object can't send
    # Add-DistributionGroupMember looking for an identity that doesn't exist.
    $dgIdentity = if ($dg) { $dg.Guid } else { $null }
    if ($row.PSObject.Properties['Members']) {
        $members = @($row.Members -split '\|' | Where-Object { $_ })
    } elseif ($null -ne $membersByGroupEmail) {
        $gKey = "$($row.PrimarySmtpAddress)".Trim().ToLowerInvariant()
        $members = if ($gKey -and $membersByGroupEmail.ContainsKey($gKey)) { @($membersByGroupEmail[$gKey]) } else { @() }
    } else {
        Log "    No 'Members' column and no 03b_DistributionGroup_Members.csv - this Discovery folder predates member capture. Re-run Discovery, then re-run this script (it's safe to re-run - existing groups/members are left alone)."
        $rowsWithNoMembersColumn++
        continue
    }
    if ($members.Count -eq 0) {
        Log "    No members captured for this group in Discovery."
        continue
    }

    $currentMemberAddrs = @()
    if ($dg -and -not $WhatIf) {
        $memberResult = Invoke-ExoRetry { Get-DistributionGroupMember -Identity $dgIdentity -ResultSize Unlimited -ErrorAction Stop }
        if ($memberResult) {
            $currentMemberAddrs = @($memberResult | ForEach-Object { "$($_.PrimarySmtpAddress)".ToLowerInvariant() } | Where-Object { $_ })
        } elseif ($script:lastExoError) {
            Log "    WARNING: could not read current membership ($($script:lastExoError)) - existing members may be re-added (harmless, EXO treats it as a no-op)"
        }
    }

    foreach ($oldAddr in $members) {
        $newAddr = Resolve-NewAddress -OldAddress $oldAddr
        if (-not $newAddr) {
            Log "    member $oldAddr — SKIPPED: no new address resolvable"
            $membersSkipped++
            continue
        }

        if ($currentMemberAddrs -contains $newAddr.ToLowerInvariant()) {
            $membersSkipped++
            continue
        }

        if ($WhatIf) {
            Log "    member $oldAddr — WhatIf: would add $newAddr"
            $membersAdded++
            continue
        }

        try {
            Invoke-ExoRetryThrowing { Add-DistributionGroupMember -Identity $dgIdentity -Member $newAddr -ErrorAction Stop } | Out-Null
            Log "    member added: $newAddr"
            $membersAdded++
        } catch {
            $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
            if ($msg -match 'already a member|already exist') {
                $membersSkipped++
            } else {
                Log "    member $newAddr — FAILED: $msg"
                $membersFailed++
            }
        }
    }
}

try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}

$results | Export-Csv -Path $resultsCsv -Encoding UTF8

Log ''
Log "=== Complete: groups created $created  |  already existed $existing  |  failed $failed ==="
Log "=== Members: added $membersAdded  |  skipped (already present / unresolvable) $membersSkipped  |  failed $membersFailed ==="
if ($rowsWithNoMembersColumn -gt 0) {
    Log "=== WARNING: $rowsWithNoMembersColumn group(s) had no 'Members' column and no 03b_DistributionGroup_Members.csv - this Discovery folder predates member capture. Re-run Discovery, then re-run this script. ==="
}
Log "Results CSV : $resultsCsv"
Log "Log         : $logFile"
