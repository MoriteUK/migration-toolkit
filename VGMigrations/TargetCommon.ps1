#Requires -Version 7.0
<#
.SYNOPSIS
    TargetCommon.ps1 - shared plumbing for the "write it to the target" Exchange scripts
    (New-TargetMailContacts.ps1, New-TargetSharedMailboxes.ps1, Restore-MailboxPermissions.ps1).

.DESCRIPTION
    Dot-source it after the caller's param() block. Provides:
      Start-TargetLog              - log file + results CSV paths, and the Log function
      Import-SourceRows            - rows captured from the SOURCE tenant, read from either a
                                     Discovery folder's numbered CSV or the Assessment workbook's
                                     sheet (whichever exists)
      Get-CustomerTenantDomain     - the destination tenant's onmicrosoft.com domain for a
                                     Settings > Customers prefix
      Import-AddressMapping        - old -> new address table from the Fly exchange mapping file
      Resolve-NewAddress           - an old (source) address's new (destination) address
      Invoke-ExoRetry / Invoke-ExoRetryThrowing - transient-error retry wrappers
      Connect-TargetExchange       - fresh Exchange Online sign-in to the DESTINATION tenant

    Same conventions as New-DistributionGroups.ps1 / Restore-ProxyAddresses.ps1, so every
    target-side script resolves addresses the same way.
#>

$script:TransientPattern = 'throttl|too many|try again|temporarily|timed? ?out|timeout|session|connection|server was not found|service unavailable|50[0-9]\b|429'

function Start-TargetLog {
    param([Parameter(Mandatory)][string]$Name, [string]$Tag = '')
    $dir = 'C:\Users\andyw\OneDrive - Andy White\Contracts\Jolera\Migrations\Logs'
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:logFile    = Join-Path $dir "$($Name.ToLowerInvariant())-$stamp.log"
    $script:resultsCsv = Join-Path $dir "$Name$(if ($Tag) { "-$Tag" })-$stamp.csv"
}

function Log {
    param([string]$m)
    $ts = Get-Date -Format 'HH:mm:ss'
    "$ts $m" | Tee-Object -FilePath $script:logFile -Append | Write-Host
}

# Finds the source data: <Source> may be the Assessment workbook (.xlsx), an assessment output
# folder (holding <name>-Assessment.xlsx), or a Discovery folder (holding the numbered CSVs).
function Import-SourceRows {
    param(
        [Parameter(Mandatory)][string]$Source,
        [string]$CsvName = '',
        [string]$SheetName = ''
    )
    $src = $Source.Trim().Trim('"')
    if (-not (Test-Path $src)) { throw "Source not found: $src" }

    $workbook = $null
    $folders  = @()
    if ((Test-Path $src -PathType Leaf) -and $src -match '\.xlsx$') {
        $workbook = $src
    } elseif (Test-Path $src -PathType Container) {
        $folders = @($src, (Join-Path $src 'Discovery'), (Split-Path $src -Parent)) | Where-Object { $_ -and (Test-Path $_) }
        foreach ($f in $folders) {
            $wb = Get-ChildItem -Path $f -Filter '*-Assessment.xlsx' -File -ErrorAction SilentlyContinue |
                  Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($wb) { $workbook = $wb.FullName; break }
        }
    } else {
        throw "Source must be a Discovery/assessment folder or the Assessment workbook (.xlsx): $src"
    }

    if ($CsvName) {
        foreach ($f in $folders) {
            $p = Join-Path $f $CsvName
            if (Test-Path $p) {
                Log "Source data  : $p"
                return @(Import-Csv -Path $p -Encoding UTF8)
            }
        }
    }
    if ($SheetName -and $workbook) {
        Import-Module ImportExcel -DisableNameChecking -ErrorAction Stop
        try {
            $rows = @(Import-Excel -Path $workbook -WorksheetName $SheetName -ErrorAction Stop)
            Log "Source data  : $workbook  [sheet '$SheetName']"
            return $rows
        } catch {
            Log "WARNING: workbook has no readable '$SheetName' sheet ($($_.Exception.Message.Split([Environment]::NewLine)[0]))"
        }
    }
    $what = @($CsvName, $(if ($SheetName) { "the Assessment workbook's '$SheetName' sheet" })) | Where-Object { $_ }
    throw "Could not find $($what -join ' or ') under: $src"
}

function Get-CustomerTenantDomain {
    param([Parameter(Mandatory)][string]$CustomerPrefix)
    $cfgPath = Join-Path $env:APPDATA 'FlyMigration\config.json'
    if (-not (Test-Path $cfgPath)) { return $null }
    try {
        $cfg      = Get-Content $cfgPath -Raw | ConvertFrom-Json
        $customer = @($cfg.Customers) | Where-Object { $_.Prefix -and $_.Prefix.ToLower() -eq $CustomerPrefix.ToLower() } | Select-Object -First 1
        if ($customer -and $customer.AccountName -and $customer.AccountName -match '@(.+)$') { return $Matches[1] }
    } catch { }
    return $null
}

$script:mappingTable = @{}
function Import-AddressMapping {
    param([string]$MappingFile)
    if (-not $MappingFile) { return }
    if (-not (Test-Path $MappingFile)) { Log "WARNING: mapping file not found: $MappingFile - continuing without it"; return }
    try {
        $mapRows = if ($MappingFile -match '\.xlsx$') {
            Import-Module ImportExcel -DisableNameChecking -ErrorAction Stop
            @(Import-Excel -Path $MappingFile -ErrorAction Stop)
        } else {
            @(Import-Csv -Path $MappingFile -Encoding UTF8 -ErrorAction Stop)
        }
        foreach ($m in $mapRows) {
            $s = "" + $m.Source; $d = "" + $m.Destination
            if ($s -and $d) { $script:mappingTable[$s.ToLowerInvariant()] = $d }
        }
        Log "Loaded $($script:mappingTable.Count) address mapping(s) from the mapping file"
    } catch {
        Log "WARNING: could not read the mapping file: $($_.Exception.Message.Split([Environment]::NewLine)[0])"
    }
}

# Mapping file first (authoritative), then <local-part>@<destination tenant domain>
function Resolve-NewAddress {
    param([string]$OldAddress, [string]$TenantDomain)
    $a = ("" + $OldAddress).Trim() -replace '^(?i)smtp:', ''
    if (-not $a) { return $null }
    $key = $a.ToLowerInvariant()
    if ($script:mappingTable.ContainsKey($key)) { return $script:mappingTable[$key] }
    if ($a -match '^([^@\s]+)@' -and $TenantDomain) { return "$($Matches[1])@$TenantDomain" }
    return $null
}

$script:lastExoError = $null
function Invoke-ExoRetry {
    param([scriptblock]$Script, [int]$MaxAttempts = 3)
    $script:lastExoError = $null
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try { return & $Script }
        catch {
            $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
            $script:lastExoError = $msg
            if ($msg -match $script:TransientPattern -and $attempt -lt $MaxAttempts) { Start-Sleep -Seconds ([math]::Pow(2, $attempt)); continue }
            return $null
        }
    }
    return $null
}

function Invoke-ExoRetryThrowing {
    param([scriptblock]$Script, [int]$MaxAttempts = 3)
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try { return & $Script }
        catch {
            $msg = $_.Exception.Message.Split([Environment]::NewLine)[0]
            if ($msg -match $script:TransientPattern -and $attempt -lt $MaxAttempts) { Start-Sleep -Seconds ([math]::Pow(2, $attempt)); continue }
            throw
        }
    }
}

function Connect-TargetExchange {
    param([Parameter(Mandatory)][string]$TenantDomain)
    if (-not (Get-Module -ListAvailable -Name 'ExchangeOnlineManagement')) {
        Log 'ERROR: ExchangeOnlineManagement module is not installed.'
        return $false
    }
    Import-Module 'ExchangeOnlineManagement' -ErrorAction Stop
    # Never reuse a leftover session - it may be the SOURCE tenant from an earlier run
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
    Log "Connecting to Exchange Online ($TenantDomain) - sign in with the DESTINATION tenant admin account when the browser opens..."
    try {
        Connect-ExchangeOnline -Organization $TenantDomain -ShowBanner:$false -DisableWAM -ErrorAction Stop
        Log 'Connected to Exchange Online.'
        return $true
    } catch {
        Log "ERROR: Failed to connect to Exchange Online: $($_.Exception.Message.Split([Environment]::NewLine)[0])"
        return $false
    }
}
