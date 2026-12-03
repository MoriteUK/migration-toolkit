#Requires -Version 7.0
<#
.SYNOPSIS
    New-TargetMailContacts.ps1 - Creates the domain's mail contacts (captured from the SOURCE
    tenant by Discovery) in the DESTINATION tenant.

.DESCRIPTION
    Target-side partner of Discovery's mail contact capture (04_MailContacts.csv, or the
    Assessment workbook's "Mail Contacts" sheet). For each contact:
      - skips it if anything in the destination tenant already answers to its external address
        (an existing contact, or a migrated mailbox/user - a contact that pointed at one of the
        domain's own users is replaced by the real mailbox, so it must not be recreated)
      - otherwise creates a mail contact with the same display name and external address
    Idempotent - safe to re-run. Sign in with the DESTINATION tenant admin account.

.PARAMETER Source
    The domain's Discovery folder, its assessment output folder, or the Assessment workbook.

.PARAMETER CustomerPrefix
    Settings > Customers prefix - gives the destination tenant to connect to.

.PARAMETER WhatIf
    Preview only.
#>
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$CustomerPrefix,
    [switch]$WhatIf
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'TargetCommon.ps1')
Start-TargetLog -Name 'NewTargetMailContacts' -Tag $CustomerPrefix

Log "=== Create Target Mail Contacts$(if ($WhatIf) { ' [WhatIf]' }) ==="
Log "Customer     : $CustomerPrefix"

try { $rows = Import-SourceRows -Source $Source -CsvName '04_MailContacts.csv' -SheetName 'Mail Contacts' }
catch { Log "ERROR: $($_.Exception.Message)"; exit 1 }

$rows = @($rows | Where-Object { $_.PSObject.Properties['ExternalEmailAddress'] -and ("" + $_.ExternalEmailAddress).Trim() })
Log "Loaded $($rows.Count) mail contact(s) with an external address"
if ($rows.Count -eq 0) { Log 'Nothing to create.'; exit 0 }

$tenantDomain = Get-CustomerTenantDomain -CustomerPrefix $CustomerPrefix
if (-not $tenantDomain) { Log "ERROR: no tenant domain for customer '$CustomerPrefix' - check Settings > Customers (AccountName)."; exit 1 }
Log "Destination  : $tenantDomain"

if (-not (Connect-TargetExchange -TenantDomain $tenantDomain)) { exit 1 }

$results = [System.Collections.Generic.List[object]]::new()
$created = 0; $existing = 0; $failed = 0

foreach ($row in $rows) {
    $ext   = ("" + $row.ExternalEmailAddress).Trim() -replace '^(?i)smtp:', ''
    $name  = if ($row.DisplayName) { ("" + $row.DisplayName).Trim() } else { $ext }
    $alias = ("" + $row.Alias).Trim()
    Start-Sleep -Milliseconds 200

    $hit = Invoke-ExoRetry { Get-Recipient -Identity $ext -ErrorAction Stop }
    if ($hit) {
        $what = "$($hit.RecipientTypeDetails)"
        Log "  $name <$ext> - already in the tenant as $what ($($hit.PrimarySmtpAddress))"
        $existing++
        $results.Add([pscustomobject]@{ DisplayName = $name; ExternalEmailAddress = $ext; Result = 'AlreadyExists'; Detail = $what })
        continue
    }
    if ($WhatIf) {
        Log "  $name <$ext> - WhatIf: would create mail contact"
        $results.Add([pscustomobject]@{ DisplayName = $name; ExternalEmailAddress = $ext; Result = 'WhatIf-WouldCreate'; Detail = '' })
        continue
    }
    try {
        $p = @{ Name = $name; DisplayName = $name; ExternalEmailAddress = $ext; ErrorAction = 'Stop' }
        if ($alias) { $p.Alias = $alias }
        try { Invoke-ExoRetryThrowing { New-MailContact @p } | Out-Null }
        catch {
            # Name must be unique in the directory - retry once with the address appended
            if ($_.Exception.Message -match 'already (exists|being used)') {
                $p.Name = "$name ($ext)"; $p.Remove('Alias')
                Invoke-ExoRetryThrowing { New-MailContact @p } | Out-Null
            } else { throw }
        }
        Log "  $name <$ext> - CREATED"
        $created++
        $results.Add([pscustomobject]@{ DisplayName = $name; ExternalEmailAddress = $ext; Result = 'Created'; Detail = '' })
    } catch {
        $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
        Log "  $name <$ext> - FAILED: $msg"
        $failed++
        $results.Add([pscustomobject]@{ DisplayName = $name; ExternalEmailAddress = $ext; Result = 'Failed'; Detail = $msg })
    }
}

try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
$results | Export-Csv -Path $script:resultsCsv -NoTypeInformation -Encoding UTF8
Log ''
Log "=== Complete: created $created  |  already present $existing  |  failed $failed$(if ($WhatIf) { '  (WhatIf - nothing changed)' }) ==="
Log "Results CSV : $($script:resultsCsv)"
Log "Log         : $($script:logFile)"
