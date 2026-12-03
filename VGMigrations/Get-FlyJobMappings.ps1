#Requires -Version 7.0
<#
.SYNOPSIS
    Lists the mappings behind one number in the Home page jobs table, e.g. "AcrossSystemsmbh -
    OneDrive - Verify - Failed".
.DESCRIPTION
    Read-only. Uses exactly the same stage/status buckets as Get-FlyJobStatus.ps1, so the list
    always matches the number that was clicked:
      Box  Verify = stage 1, Scan = stage 2, Sync = stage 3 plus Exchange follow-on steps 4 and 6+
      Kind InProgress = stageStatus 1, 2, 3 · Complete = 4, 5, 9 · Failed = 6
    Writes one JSON object (last line of stdout):
      { "Projects": { "<Workload>": "<projectId>" }, "Items": [ { Workload, ProjectId, MappingId,
        Source, Destination, Status, LastUpdate, ErrorItems } ] }
.PARAMETER Prefix
    Customer prefix, e.g. "AcrossSystemsmbh".
.PARAMETER Workloads
    Comma-separated workload keys (Exchange, SharePoint, Teams, OneDrive, Groups, TeamChat).
.PARAMETER Box
    Verify, Scan or Sync.
.PARAMETER Kind
    InProgress, Complete or Failed.
#>
param(
    [Parameter(Mandatory = $true)][string]$Prefix,
    [Parameter(Mandatory = $true)][string]$Workloads,
    [Parameter(Mandatory = $true)][ValidateSet('Verify', 'Scan', 'Sync')][string]$Box,
    [Parameter(Mandatory = $true)][ValidateSet('InProgress', 'Complete', 'Failed')][string]$Kind
)

. "$PSScriptRoot\lib.ps1"
$ErrorActionPreference = 'Stop'

$cfgPath = Join-Path $env:APPDATA 'FlyMigration\config.json'
if (-not (Test-Path $cfgPath)) { Write-Error 'Fly API config not found. Configure in Settings first.'; exit 1 }
try {
    $cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json
    $clientSecret = [Net.NetworkCredential]::new('', (ConvertTo-FlySecureSecret $cfg.EncSecret)).Password
    Import-Module Fly.Client -ErrorAction Stop
    Connect-Fly -Url $cfg.Url -ClientId $cfg.ClientId -ClientSecret $clientSecret -ErrorAction Stop | Out-Null
    $identityHost = if ($cfg.Url -match '\-gov\.') { 'identity-gov.avepointonlineservices.com' } else { 'identity.avepointonlineservices.com' }
    $tokenBody = "grant_type=client_credentials&scope=fly.graph.readwrite.all" +
                 "&client_id=$([uri]::EscapeDataString($cfg.ClientId))" +
                 "&client_secret=$([uri]::EscapeDataString($clientSecret))"
    $tok = Invoke-RestMethod -Uri "https://$identityHost/connect/token" -Method POST `
        -ContentType 'application/x-www-form-urlencoded' -Body $tokenBody
    $headers = @{ Authorization = "Bearer $($tok.access_token)"; Accept = 'application/json' }
} catch { Write-Error "Failed to connect to Fly: $_"; exit 1 }

$base = $cfg.Url.TrimEnd('/')
$statuses = @{ InProgress = @(1, 2, 3); Complete = @(4, 5, 9); Failed = @(6) }[$Kind]
$statusName = @{ 1 = 'In queue'; 2 = 'In queue (priority)'; 3 = 'In progress'; 4 = 'Finished'; 5 = 'Finished with exceptions'; 6 = 'Failed'; 9 = 'Finished' }

function Test-Box([int]$stage) {
    switch ($Box) {
        'Verify' { return $stage -eq 1 }
        'Scan'   { return $stage -eq 2 }
        'Sync'   { return ($stage -eq 3 -or $stage -eq 4 -or $stage -ge 6) }
    }
}

$projects = [ordered]@{}
$items = [System.Collections.Generic.List[object]]::new()
foreach ($wl in ($Workloads -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
    $project = Get-FlyMigrationProject -Name "$Prefix - $wl" -ErrorAction SilentlyContinue
    if (-not $project -or -not $project.Id) { continue }
    $projects[$wl] = "$($project.Id)"
    $skip = 0; $top = 500
    while ($true) {
        $page = Invoke-RestMethod -Uri "$base/projects/$($project.Id)/mappings/summaries?top=$top&skip=$skip" -Headers $headers
        $rows = @($page.data.data)
        foreach ($m in $rows) {
            if (-not (Test-Box ([int]$m.stage))) { continue }
            if ([int]$m.stageStatus -notin $statuses) { continue }
            $last = ''
            try { if ($m.lastUpdateTime -gt 0) { $last = [datetime]::new([int64]$m.lastUpdateTime, 'Utc').ToString('o') } } catch {}
            $items.Add([ordered]@{
                Workload    = $wl
                ProjectId   = "$($project.Id)"
                MappingId   = "$($m.id)"
                Source      = "$(($m.sourceName ?? $m.sourceIdentity) ?? '')"
                Destination = "$(($m.destinationName ?? $m.destinationIdentity) ?? '')"
                Status      = $statusName[[int]$m.stageStatus] ?? "$($m.stageStatus)"
                LastUpdate  = $last
                ErrorItems  = [int]($m.errorItemCount ?? 0)
            })
        }
        if ($rows.Count -lt $top) { break }
        $skip += $top
        if ($skip -ge 20000) { break }
    }
}

Disconnect-Fly -ErrorAction SilentlyContinue
[ordered]@{ Projects = $projects; Items = $items } | ConvertTo-Json -Depth 5 -Compress
