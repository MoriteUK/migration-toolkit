#Requires -Version 7.0
<#
.SYNOPSIS
    Retired (v2.9.270). Kept only so older app screens that still call it finish cleanly.

.DESCRIPTION
    Nothing has read the Distribution Groups & Members cache since v2.9.128, and the helper functions this
    script needed were removed then, so it failed on every run. Installed copies of the app
    kept the old Refresh Discovery Cache screen (UI updates never reached installed apps until
    v2.9.271), which still calls this script - so it now exits successfully without doing anything.
#>
param([string]$SharePointAdminUrl, [string]$CacheRoot)
Write-Host ''
Write-Host '[--]   Distribution Groups & Members cache: no longer used by Discovery (retired in v2.9.270) - skipped.' -ForegroundColor DarkGray
exit 0