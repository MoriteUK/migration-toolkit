#Requires -Version 7.0
<#
.SYNOPSIS
    Update-SharePointSitesCache.ps1 - Saves the list of every SharePoint site in the source tenant
    for M365 Discovery (search-domain.ps1) to reuse.

.DESCRIPTION
    M365 Discovery needs every site in the source tenant (Get-SPOSite -Limit All) to find a
    domain's SharePoint sites. When tenant-sites.json is 7 days old or newer, Discovery reads it
    and skips its own SharePoint sign-in. This script writes that file on demand from the app's
    Discovery > Refresh Discovery Cache screen.

    Output (v2.9.270): %LOCALAPPDATA%\FlyMigration\tenant-sites.json and tenant-sites.meta.json,
    in the same format search-domain.ps1 writes. That folder is per user and always writable; the
    old location next to the scripts is read-only when the app is installed under Program Files.

.PARAMETER SharePointAdminUrl
    Source tenant SharePoint admin URL, e.g. https://ourvolaris-admin.sharepoint.com

.PARAMETER CacheDir
    Optional output folder. Defaults to %LOCALAPPDATA%\FlyMigration.

.EXAMPLE
    .\Update-SharePointSitesCache.ps1 -SharePointAdminUrl https://ourvolaris-admin.sharepoint.com
#>

param(
    [Parameter(Mandatory)]
    [string]$SharePointAdminUrl,

    [string]$CacheDir
)

$ErrorActionPreference = 'Stop'
function Say([string]$Text, [string]$Colour = 'Gray') { Write-Host $Text -ForegroundColor $Colour }

$SharePointAdminUrl = $SharePointAdminUrl.Trim().TrimEnd('/')
if ($SharePointAdminUrl -notmatch '^https://[^.]+-admin\.sharepoint\.com$') {
    Say "[FAIL] '$SharePointAdminUrl' is not a SharePoint admin URL (expected https://<tenant>-admin.sharepoint.com)" Red
    exit 1
}
$tenantTag = ($SharePointAdminUrl -replace '^https://([^.]+?)-admin\..*$', '$1') + '.onmicrosoft.com'
if (-not $CacheDir) { $CacheDir = Join-Path $env:LOCALAPPDATA 'FlyMigration' }

Say ''
Say 'SharePoint Sites Cache Refresh' Cyan
Say ('=' * 40) Cyan
Say "[>>]   Source tenant : $tenantTag" DarkGray
Say "[>>]   Saves to      : $(Join-Path $CacheDir 'tenant-sites.json')" DarkGray
Say ''

# Native PowerShell 7 import first (what Discovery's own SharePoint step uses); Windows
# PowerShell compatibility only as a fallback. v2.9.270: the old -UseWindowsPowerShell-only
# import failed on machines where the module is installed for PowerShell 7 only.
$loaded = $false
foreach ($useWinPS in $false, $true) {
    try {
        $p = @{ Name = 'Microsoft.Online.SharePoint.PowerShell'; DisableNameChecking = $true; ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
        if ($useWinPS) { $p.UseWindowsPowerShell = $true }
        Import-Module @p
        $loaded = $true
        break
    } catch { $lastErr = $_.Exception.Message }
}
if (-not $loaded) {
    Say "[FAIL] Microsoft.Online.SharePoint.PowerShell could not be loaded: $lastErr" Red
    Say '       Install it with:  Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser' Yellow
    exit 1
}
$mod = Get-Module Microsoft.Online.SharePoint.PowerShell | Select-Object -First 1
Say "[OK]   SharePoint module $($mod.Version) loaded" Green

try { Disconnect-SPOService -ErrorAction SilentlyContinue } catch {}
Say "[>>]   Connecting to $SharePointAdminUrl..." DarkGray
Say '[!!]   Your default browser will open - sign in as a SharePoint admin on the source tenant' Yellow
try {
    # -UseSystemBrowser: this runs with no window of its own when started from the app, so the
    # plain sign-in popup can't show (fails with 403 / "No valid OAuth 2.0 authentication session").
    Connect-SPOService -Url $SharePointAdminUrl -UseSystemBrowser:$true -ErrorAction Stop
    Say '[OK]   Connected' Green
} catch {
    Say "[FAIL] SharePoint sign-in failed: $($_.Exception.Message)" Red
    Say '       Check the account holds the SharePoint Administrator role (activated, if it is a PIM role).' Yellow
    exit 1
}

$exitCode = 0
try {
    Say '[>>]   Listing every site (Get-SPOSite -Limit All) - this can take a few minutes...' DarkGray
    $t0 = Get-Date
    $sites = @(Get-SPOSite -Limit All -ErrorAction Stop)
    Say ("[OK]   {0} site(s) in {1:F0}s" -f $sites.Count, ((Get-Date) - $t0).TotalSeconds) Green
    if ($sites.Count -eq 0) { throw 'Get-SPOSite returned no sites - not overwriting the cache.' }

    # Same shape search-domain.ps1 writes and reads (its SPO child process projection)
    $projected = foreach ($s in $sites) {
        [PSCustomObject]@{
            id                      = if ($s.SiteId) { $s.SiteId.ToString() } else { '' }
            displayName             = $s.Title
            webUrl                  = $s.Url
            description             = ''
            createdDateTime         = ''
            template                = $s.Template
            storageUsageMB          = $s.StorageUsageCurrent
            storageQuotaMB          = $s.StorageQuota
            owner                   = $s.Owner
            ownerEmail              = $s.Owner
            sharingCapability       = "$($s.SharingCapability)"
            lastContentModifiedDate = if ($s.LastContentModifiedDate) { $s.LastContentModifiedDate.ToString('o') } else { '' }
            status                  = $s.Status
        }
    }

    New-Item -ItemType Directory -Path $CacheDir -Force | Out-Null
    $jsonPath = Join-Path $CacheDir 'tenant-sites.json'
    $metaPath = Join-Path $CacheDir 'tenant-sites.meta.json'
    $tmpPath  = "$jsonPath.tmp"
    @($projected) | ConvertTo-Json -Depth 6 -Compress | Set-Content -Path $tmpPath -Encoding UTF8
    Move-Item -Path $tmpPath -Destination $jsonPath -Force
    [ordered]@{ ExportedAt = (Get-Date -Format 'o'); SiteCount = @($projected).Count; TenantTag = $tenantTag } |
        ConvertTo-Json | Set-Content -Path $metaPath -Encoding UTF8
    Say ''
    Say "[OK]   Cache saved: $jsonPath ($(@($projected).Count) sites). M365 Discovery will use it for 7 days and skip its SharePoint sign-in." Green
} catch {
    Say "[FAIL] Cache refresh failed: $($_.Exception.Message)" Red
    $exitCode = 1
} finally {
    try { Disconnect-SPOService -ErrorAction SilentlyContinue } catch {}
}
exit $exitCode
