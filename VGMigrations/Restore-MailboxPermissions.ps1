#Requires -Version 7.0
<#
.SYNOPSIS
    Restore-MailboxPermissions.ps1 - Re-grants the domain's mailbox delegation (Full Access,
    Send As, Send on Behalf - captured from the SOURCE tenant by Run Assessment) in the
    DESTINATION tenant.

.DESCRIPTION
    Target-side partner of Run Assessment's mailbox permission capture (the Assessment
    workbook's "Mailbox Permissions" sheet, or Raw\MailboxPermissions.json). One row per grant:
    Mailbox, MailboxType, Delegate, PermissionType (FullAccess / SendAs / SendOnBehalf).

    Both the mailbox and the delegate are translated to their destination-tenant address the
    same way every other target script does it (Fly mapping file first, then
    <local-part>@<tenant>.onmicrosoft.com) and looked up in the destination tenant. A grant is
    skipped - and listed in the results CSV - when either side doesn't exist there (typically a
    delegate from another business unit who isn't migrating), or when it is already in place.

    Run it after the mailboxes exist in the destination (user mailboxes migrated / licensed,
    shared mailboxes created with Create Target Shared Mailboxes). Idempotent - safe to re-run.
    Sign in with the DESTINATION tenant admin account.

    Note: M365 Discovery (search-domain.ps1) does not capture permissions - point -Source at the
    Run Assessment output folder or its workbook.

.PARAMETER Source
    The Run Assessment output folder or its <name>-Assessment.xlsx workbook.
.PARAMETER CustomerPrefix
    Settings > Customers prefix - gives the destination tenant.
.PARAMETER MappingFile
    Optional Fly exchange mapping file (.xlsx/.csv) - Source/Destination columns.
.PARAMETER NoAutoMapping
    Don't auto-add Full Access mailboxes to the delegate's Outlook.
.PARAMETER WhatIf
    Preview only.
#>
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$CustomerPrefix,
    [string]$MappingFile = '',
    [switch]$NoAutoMapping,
    [switch]$WhatIf
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'TargetCommon.ps1')
Start-TargetLog -Name 'RestoreMailboxPermissions' -Tag $CustomerPrefix

Log "=== Restore Mailbox Permissions$(if ($WhatIf) { ' [WhatIf]' }) ==="
Log "Customer     : $CustomerPrefix"

$rows = $null
try { $rows = Import-SourceRows -Source $Source -SheetName 'Mailbox Permissions' }
catch {
    # Fall back to the assessment's raw JSON (kept unless it was run with -DeleteRawJson)
    $src = $Source.Trim().Trim('"')
    $base = if (Test-Path $src -PathType Leaf) { Split-Path $src -Parent } else { $src }
    $json = @((Join-Path $base 'Raw\MailboxPermissions.json'), (Join-Path (Split-Path $base -Parent) 'Raw\MailboxPermissions.json')) | Where-Object { Test-Path $_ } | Select-Object -First 1
    if ($json) {
        $rows = @(Get-Content $json -Raw | ConvertFrom-Json)
        Log "Source data  : $json"
    } else {
        Log "ERROR: $($_.Exception.Message)"
        Log "Mailbox permissions are only captured by Run Assessment - point this at its output folder or workbook."
        exit 1
    }
}

$rows = @($rows | Where-Object { $_.Mailbox -and $_.Delegate -and $_.PermissionType -in 'FullAccess', 'SendAs', 'SendOnBehalf' })
Log "Loaded $($rows.Count) grant(s): $(@($rows | Group-Object PermissionType | ForEach-Object { "$($_.Count) $($_.Name)" }) -join ', ')"
if ($rows.Count -eq 0) { Log 'Nothing to restore.'; exit 0 }

$tenantDomain = Get-CustomerTenantDomain -CustomerPrefix $CustomerPrefix
if (-not $tenantDomain) { Log "ERROR: no tenant domain for customer '$CustomerPrefix' - check Settings > Customers (AccountName)."; exit 1 }
Log "Destination  : $tenantDomain"
Import-AddressMapping -MappingFile $MappingFile

if (-not (Connect-TargetExchange -TenantDomain $tenantDomain)) { exit 1 }

# Old address -> destination recipient (or $null), cached: the same people appear many times
$recipCache = @{}
function Find-TargetRecipient {
    param([string]$OldAddress)
    $key = ("" + $OldAddress).ToLowerInvariant()
    if ($recipCache.ContainsKey($key)) { return $recipCache[$key] }
    $hit = $null
    if ($OldAddress -match '@') {
        $new = Resolve-NewAddress -OldAddress $OldAddress -TenantDomain $tenantDomain
        $ids = @($new, $(if ($OldAddress -match '^([^@]+)@') { $Matches[1] })) | Where-Object { $_ } | Select-Object -Unique
        foreach ($id in $ids) {
            $hit = Invoke-ExoRetry { Get-Recipient -Identity $id -ErrorAction Stop }
            if ($hit) { break }
        }
    }
    $recipCache[$key] = $hit
    return $hit
}

$results = [System.Collections.Generic.List[object]]::new()
$granted = 0; $already = 0; $skipped = 0; $failed = 0
function Add-Result { param($r, $mbx, $del, $res, $msg)
    $results.Add([pscustomobject]@{ Mailbox = $r.Mailbox; Delegate = $r.Delegate; Permission = $r.PermissionType
        TargetMailbox = "$($mbx.PrimarySmtpAddress)"; TargetDelegate = "$($del.PrimarySmtpAddress)"; Result = $res; Message = $msg })
}

foreach ($r in ($rows | Sort-Object Mailbox, PermissionType, Delegate)) {
    $label = "$($r.PermissionType): $($r.Delegate) -> $($r.Mailbox)"
    if ("$($r.Delegate)" -notmatch '@') {
        Log "  $label - SKIPPED: delegate isn't an address (couldn't be resolved in the source)"
        $skipped++; Add-Result $r $null $null 'Skipped-UnresolvedDelegate' ''; continue
    }
    $mbx = Find-TargetRecipient $r.Mailbox
    if (-not $mbx) { Log "  $label - SKIPPED: mailbox not found in the destination"; $skipped++; Add-Result $r $null $null 'Skipped-MailboxNotInTarget' ''; continue }
    $del = Find-TargetRecipient $r.Delegate
    if (-not $del) { Log "  $label - SKIPPED: delegate not found in the destination"; $skipped++; Add-Result $r $mbx $null 'Skipped-DelegateNotInTarget' ''; continue }

    $mId = "$($mbx.Guid)"; $dAddr = "$($del.PrimarySmtpAddress)"
    Start-Sleep -Milliseconds 200
    try {
        $exists = switch ($r.PermissionType) {
            'FullAccess'   { [bool](Invoke-ExoRetry { Get-MailboxPermission -Identity $mId -User $dAddr -ErrorAction Stop } | Where-Object { "$($_.AccessRights)" -match 'FullAccess' -and -not $_.Deny }) }
            'SendAs'       { [bool](Invoke-ExoRetry { Get-RecipientPermission -Identity $mId -Trustee $dAddr -ErrorAction Stop } | Where-Object { "$($_.AccessRights)" -match 'SendAs' }) }
            'SendOnBehalf' { $cur = Invoke-ExoRetry { Get-Mailbox -Identity $mId -ErrorAction Stop }
                             [bool](@($cur.GrantSendOnBehalfTo) | Where-Object { "$_" -in @("$($del.Name)", "$($del.Identity)", "$($del.DisplayName)", $dAddr) }) }
        }
        if ($exists) { $already++; Add-Result $r $mbx $del 'AlreadyGranted' ''; continue }
        if ($WhatIf) { Log "  $label - WhatIf: would grant ($dAddr on $($mbx.PrimarySmtpAddress))"; Add-Result $r $mbx $del 'WhatIf-WouldGrant' ''; continue }

        switch ($r.PermissionType) {
            'FullAccess'   { Invoke-ExoRetryThrowing { Add-MailboxPermission -Identity $mId -User $dAddr -AccessRights FullAccess -InheritanceType All -AutoMapping (-not $NoAutoMapping) -Confirm:$false -ErrorAction Stop } | Out-Null }
            'SendAs'       { Invoke-ExoRetryThrowing { Add-RecipientPermission -Identity $mId -Trustee $dAddr -AccessRights SendAs -Confirm:$false -ErrorAction Stop } | Out-Null }
            'SendOnBehalf' { Invoke-ExoRetryThrowing { Set-Mailbox -Identity $mId -GrantSendOnBehalfTo @{ Add = $dAddr } -ErrorAction Stop } | Out-Null }
        }
        Log "  $label - GRANTED"
        $granted++; Add-Result $r $mbx $del 'Granted' ''
    } catch {
        $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
        if ($msg -match 'already (has|exists|present)') { $already++; Add-Result $r $mbx $del 'AlreadyGranted' $msg; continue }
        Log "  $label - FAILED: $msg"
        $failed++; Add-Result $r $mbx $del 'Failed' $msg
    }
}

try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
$results | Export-Csv -Path $script:resultsCsv -NoTypeInformation -Encoding UTF8
Log ''
Log "=== Complete: granted $granted  |  already in place $already  |  skipped $skipped  |  failed $failed$(if ($WhatIf) { '  (WhatIf - nothing changed)' }) ==="
if ($skipped) { Log "Skipped grants are listed in the results CSV - usually delegates who aren't migrating, or mailboxes not created yet." }
Log "Results CSV : $($script:resultsCsv)"
Log "Log         : $($script:logFile)"
