#Requires -Version 7.0
<#
.SYNOPSIS
    New-TargetSharedMailboxes.ps1 - Creates the domain's shared, room and equipment mailboxes
    (captured from the SOURCE tenant by Discovery) in the DESTINATION tenant, so FLY has a
    mailbox to migrate their content into.

.DESCRIPTION
    Target-side partner of Discovery's shared/resource mailbox capture: 05_SharedMailboxes.csv
    (M365 Discovery - every non-user type, MailboxType column) or the Assessment workbook's
    "Shared Mailboxes" + "Resource Mailboxes" sheets.

    For each mailbox:
      - works out its destination address: the Fly exchange mapping file's Destination if given
        AND that domain is already accepted in the destination tenant; otherwise
        <alias>@<tenant>.onmicrosoft.com (the real domain usually isn't verified there yet -
        Restore Proxy Addresses adds the real address later)
      - skips it if the destination tenant already has a recipient on that address or alias
      - otherwise creates it (New-Mailbox -Shared / -Room / -Equipment), hidden from the
        address book if it was hidden in the source
    Shared and resource mailboxes need no licence. Idempotent - safe to re-run.
    Run it before FLY's Full migration. Sign in with the DESTINATION tenant admin account.

.PARAMETER Source
    The domain's Discovery folder, its assessment output folder, or the Assessment workbook.
.PARAMETER CustomerPrefix
    Settings > Customers prefix - gives the destination tenant.
.PARAMETER MappingFile
    Optional Fly exchange mapping file (.xlsx/.csv) - Source/Destination columns.
.PARAMETER IncludeResources
    Also create room and equipment mailboxes (on by default in the app).
.PARAMETER WhatIf
    Preview only.
#>
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$CustomerPrefix,
    [string]$MappingFile = '',
    [switch]$IncludeResources,
    [switch]$WhatIf
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'TargetCommon.ps1')
Start-TargetLog -Name 'NewTargetSharedMailboxes' -Tag $CustomerPrefix

Log "=== Create Target Shared Mailboxes$(if ($WhatIf) { ' [WhatIf]' }) ==="
Log "Customer     : $CustomerPrefix"

# ── Source rows, normalised to DisplayName / PrimarySmtpAddress / Alias / Kind / Hidden ──
$items = [System.Collections.Generic.List[object]]::new()
function Add-Item {
    param($r, [string]$Kind)
    # Same rule as the mapping files: a workbook row marked Migrate = No is left behind
    if ($r.PSObject.Properties['Migrate'] -and "$($r.Migrate)" -and "$($r.Migrate)" -ne 'Yes') { return }
    $addr = ("" + $r.PrimarySmtpAddress).Trim()
    $alias = ("" + $r.Alias).Trim()
    if (-not $alias -and $addr -match '^([^@]+)@') { $alias = $Matches[1] }
    if (-not $addr -and -not $alias) { return }
    $hidden = $false
    foreach ($p in 'HiddenFromAddressLists', 'HiddenFromAddressListsEnabled') {
        if ($r.PSObject.Properties[$p] -and "$($r.$p)" -eq 'True') { $hidden = $true }
    }
    $items.Add([pscustomobject]@{
        DisplayName = if ($r.DisplayName) { ("" + $r.DisplayName).Trim() } else { $alias }
        Address = $addr; Alias = $alias; Kind = $Kind; Hidden = $hidden
    })
}

try {
    $rows = Import-SourceRows -Source $Source -CsvName '05_SharedMailboxes.csv' -SheetName 'Shared Mailboxes'
    foreach ($r in $rows) {
        $type = if ($r.PSObject.Properties['MailboxType'] -and $r.MailboxType) { "$($r.MailboxType)" } else { 'SharedMailbox' }
        $kind = switch ($type) { 'RoomMailbox' { 'Room' } 'EquipmentMailbox' { 'Equipment' } 'SharedMailbox' { 'Shared' } default { '' } }
        if (-not $kind) { Log "  skipping $($r.DisplayName) - $type mailboxes aren't created by this script"; continue }
        if ($kind -ne 'Shared' -and -not $IncludeResources) { continue }
        Add-Item $r $kind
    }
} catch { Log "ERROR: $($_.Exception.Message)"; exit 1 }

# The Assessment workbook keeps rooms/equipment on their own sheet
if ($IncludeResources -and -not ($items | Where-Object Kind -ne 'Shared')) {
    try {
        $res = Import-SourceRows -Source $Source -SheetName 'Resource Mailboxes'
        foreach ($r in $res) { Add-Item $r $(if ("$($r.ResourceType)" -eq 'Equipment') { 'Equipment' } else { 'Room' }) }
    } catch { }
}

Log "Loaded $($items.Count) mailbox(es): $(@($items | Group-Object Kind | ForEach-Object { "$($_.Count) $($_.Name)" }) -join ', ')"
if ($items.Count -eq 0) { Log 'Nothing to create.'; exit 0 }

$tenantDomain = Get-CustomerTenantDomain -CustomerPrefix $CustomerPrefix
if (-not $tenantDomain) { Log "ERROR: no tenant domain for customer '$CustomerPrefix' - check Settings > Customers (AccountName)."; exit 1 }
Log "Destination  : $tenantDomain"
Import-AddressMapping -MappingFile $MappingFile

if (-not (Connect-TargetExchange -TenantDomain $tenantDomain)) { exit 1 }

$accepted = @(Invoke-ExoRetry { Get-AcceptedDomain -ErrorAction Stop } | ForEach-Object { "$($_.DomainName)".ToLowerInvariant() })

$results = [System.Collections.Generic.List[object]]::new()
$created = 0; $existing = 0; $failed = 0

foreach ($it in $items) {
    Start-Sleep -Milliseconds 250
    $mapped = if ($it.Address) { $script:mappingTable[$it.Address.ToLowerInvariant()] } else { $null }
    $target = if ($mapped -and $mapped -match '@(.+)$' -and $accepted -contains $Matches[1].ToLowerInvariant()) { $mapped } else { "$($it.Alias)@$tenantDomain" }
    $label = "$($it.DisplayName) [$($it.Kind)]"

    $hit = $null
    foreach ($id in @($target, $mapped, $it.Alias) | Where-Object { $_ } | Select-Object -Unique) {
        $hit = Invoke-ExoRetry { Get-Recipient -Identity $id -ErrorAction Stop }
        if ($hit) { break }
    }
    if ($hit) {
        Log "  $label - already exists: $($hit.PrimarySmtpAddress) ($($hit.RecipientTypeDetails))"
        $existing++
        $results.Add([pscustomobject]@{ DisplayName = $it.DisplayName; Kind = $it.Kind; SourceAddress = $it.Address; TargetAddress = "$($hit.PrimarySmtpAddress)"; Result = 'AlreadyExists'; Message = '' })
        continue
    }
    if ($WhatIf) {
        Log "  $label - WhatIf: would create $target"
        $results.Add([pscustomobject]@{ DisplayName = $it.DisplayName; Kind = $it.Kind; SourceAddress = $it.Address; TargetAddress = $target; Result = 'WhatIf-WouldCreate'; Message = '' })
        continue
    }
    try {
        $p = @{ Name = $it.DisplayName; DisplayName = $it.DisplayName; Alias = $it.Alias; PrimarySmtpAddress = $target; ErrorAction = 'Stop' }
        $p[$it.Kind] = $true
        Invoke-ExoRetryThrowing { New-Mailbox @p } | Out-Null
        if ($it.Hidden) { try { Set-Mailbox -Identity $target -HiddenFromAddressListsEnabled $true -ErrorAction Stop } catch { Log "    (could not hide from address book: $($_.Exception.Message.Split([Environment]::NewLine)[0]))" } }
        Log "  $label - CREATED: $target"
        $created++
        $results.Add([pscustomobject]@{ DisplayName = $it.DisplayName; Kind = $it.Kind; SourceAddress = $it.Address; TargetAddress = $target; Result = 'Created'; Message = '' })
    } catch {
        $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
        Log "  $label - FAILED: $msg"
        $failed++
        $results.Add([pscustomobject]@{ DisplayName = $it.DisplayName; Kind = $it.Kind; SourceAddress = $it.Address; TargetAddress = $target; Result = 'Failed'; Message = $msg })
    }
}

try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
$results | Export-Csv -Path $script:resultsCsv -NoTypeInformation -Encoding UTF8
Log ''
Log "=== Complete: created $created  |  already present $existing  |  failed $failed$(if ($WhatIf) { '  (WhatIf - nothing changed)' }) ==="
Log "Results CSV : $($script:resultsCsv)"
Log "Log         : $($script:logFile)"
