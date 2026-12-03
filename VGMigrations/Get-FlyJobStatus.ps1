#Requires -Version 7.0
<#
.SYNOPSIS
    Counts each Fly project's mappings by stage (Verify / Scan / Sync) and status, for the
    toolkit's Jobs panel.
.DESCRIPTION
    Read-only. Connects to the Fly API once, then for every "<Prefix> - <Workload>" project
    asked for, pages through its mapping summaries and counts the mappings whose current stage
    is Verification (1), Scan source data (2) or Migration (3 - both Full and Incremental, plus the
    Exchange follow-on steps 4 and 6+ that run after it):

      InProgress = In queue / In queue with priority / In progress  (stageStatus 1, 2, 3)
      Complete   = Finished or Finished with exceptions             (stageStatus 4, 5, 9)
      Failed     = Failed only                                      (stageStatus 6)
      Stopped    = Stopped                                          (stageStatus 7)

    Writes one JSON object to stdout (last line):
      { "Projects": { "<Prefix>|<Workload>": { "Found": true,
            "Verify": {InProgress,Complete,Failed,Stopped}, "Scan": {...}, "Sync": {...} } } }
.PARAMETER Targets
    Comma-separated "<Prefix>|<Workload>" pairs, e.g. "Fara|Exchange,Fara|OneDrive".
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$Targets
)

. "$PSScriptRoot\lib.ps1"
$ErrorActionPreference = 'Stop'

$cfgPath = Join-Path $env:APPDATA 'FlyMigration\config.json'
if (-not (Test-Path $cfgPath)) { Write-Error 'Fly API config not found. Configure in Settings first.'; exit 1 }

try {
    $cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json
    $clientSecret = [Net.NetworkCredential]::new('', (ConvertTo-FlySecureSecret $cfg.EncSecret)).Password
} catch { Write-Error "Failed to load config: $_"; exit 1 }

try {
    Import-Module Fly.Client -ErrorAction Stop
    Connect-Fly -Url $cfg.Url -ClientId $cfg.ClientId -ClientSecret $clientSecret -ErrorAction Stop | Out-Null
} catch { Write-Error "Failed to connect to Fly: $_"; exit 1 }

# Bearer token for the raw mapping-summaries REST call (not exposed by a Fly.Client cmdlet with paging)
$identityHost = if ($cfg.Url -match '\-gov\.') { 'identity-gov.avepointonlineservices.com' } else { 'identity.avepointonlineservices.com' }
try {
    $tokenBody = "grant_type=client_credentials&scope=fly.graph.readwrite.all" +
                 "&client_id=$([uri]::EscapeDataString($cfg.ClientId))" +
                 "&client_secret=$([uri]::EscapeDataString($clientSecret))"
    $tok = Invoke-RestMethod -Uri "https://$identityHost/connect/token" -Method POST `
        -ContentType 'application/x-www-form-urlencoded' -Body $tokenBody
    $headers = @{ Authorization = "Bearer $($tok.access_token)"; Accept = 'application/json' }
} catch { Write-Error "Failed to get Fly access token: $_"; exit 1 }

$base = $cfg.Url.TrimEnd('/')
$stageKey = @{ 1 = 'Verify'; 2 = 'Scan'; 3 = 'Sync' }

function New-Counts { [ordered]@{ InProgress = 0; Complete = 0; Failed = 0; Stopped = 0 } }

$out = [ordered]@{}
foreach ($t in ($Targets -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)) {
    $prefix, $wl = $t -split '\|', 2
    $entry = [ordered]@{ Found = $false; Verify = (New-Counts); Scan = (New-Counts); Sync = (New-Counts) }
    $out[$t] = $entry
    try {
        $project = Get-FlyMigrationProject -Name "$prefix - $wl" -ErrorAction SilentlyContinue
        if (-not $project -or -not $project.Id) { continue }
        $entry.Found = $true
        if ([int]($project.mappingTotalCount ?? 0) -eq 0) { continue }

        $skip = 0; $top = 500
        while ($true) {
            $page = Invoke-RestMethod -Uri "$base/projects/$($project.Id)/mappings/summaries?top=$top&skip=$skip" -Headers $headers
            $rows = @($page.data.data)
            foreach ($m in $rows) {
                # 4 and 6+ are Exchange follow-on steps (email forwarding, X500, aliases...) that run as
                # part of a migration, so they count as Sync. 5 (StopMigration) is not counted.
                $st = [int]$m.stage
                $k  = if ($st -eq 4 -or $st -ge 6) { 'Sync' } else { $stageKey[$st] }
                if (-not $k) { continue }
                switch ([int]$m.stageStatus) {
                    { $_ -in 1, 2, 3 } { $entry[$k].InProgress++ }
                    # 9 is what FLY reports for a finished Verification (Fly.Client's own
                    # Get-FlyMappingStageStatus shows 9 as 'Finished', though its enum calls it NewlyCreated)
                    { $_ -in 4, 5, 9 } { $entry[$k].Complete++ }
                    6                  { $entry[$k].Failed++ }
                    7                  { $entry[$k].Stopped++ }
                }
            }
            if ($rows.Count -lt $top) { break }
            $skip += $top
            if ($skip -ge 20000) { break }   # safety stop
        }
    } catch {
        $entry.Error = "$($_.Exception.Message)"
    }
}

Disconnect-Fly -ErrorAction SilentlyContinue
[ordered]@{ CheckedAt = (Get-Date).ToString('o'); Projects = $out } | ConvertTo-Json -Depth 6 -Compress
