#Requires -Version 7.0
<#
.SYNOPSIS
    Where every Fly project is up to, for the Home dashboard.
.DESCRIPTION
    Read-only. Lists every project in one call, then reads the mappings of each project that has
    any (8 at a time) to see which stage they are in. About 20 seconds for ~190 projects.

    Synced / Exceptions / Failed / NotSynced come from Fly's own project totals, which describe the
    last migration and survive a later re-verify. Verify and Scan are counted from each mapping's
    current stage: Fly only keeps the latest one, so they drop to 0 once the mapping is synced.

    Writes one JSON object to stdout (last line): { CheckedAt, AllNames: [ every project name ], Projects: [ ... ] }
.PARAMETER Prefix
    Only read this customer's projects (names starting with it), which takes a few seconds, and list
    each mapping under Items: { Source, Destination, Box (Verify/Scan/Sync or ''), Kind
    (Running/Done/Failed/Stopped or ''), Status, Updated, Errors }.
#>
param([string]$Prefix = '')
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

function Stop-WithMessage([string]$Message) { [Console]::Error.WriteLine($Message); exit 1 }

$cfgPath = Join-Path $env:APPDATA 'FlyMigration\config.json'
if (-not (Test-Path $cfgPath)) { Stop-WithMessage 'Fly API is not set up. Fill in Settings > Config first.' }
$cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json
if (-not $cfg.EncSecret) { Stop-WithMessage 'No Fly Client Secret saved. Enter it in Settings > Config.' }
try { $secret = [Net.NetworkCredential]::new('', ($cfg.EncSecret | ConvertTo-SecureString)).Password }
catch { Stop-WithMessage "The saved Fly Client Secret can't be read by this Windows account. Enter it again in Settings > Config." }

try {
    Import-Module Fly.Client
    Connect-Fly -Url $cfg.Url -ClientId $cfg.ClientId -ClientSecret $secret | Out-Null
} catch { Stop-WithMessage "Could not connect to Fly: $($_.Exception.Message)" }

try {
    $module  = Get-Module Fly.Client
    $flyCfg  = & $module { $Script:Configuration }
    $base    = ($flyCfg['BaseUrl'] ?? $cfg.Url).TrimEnd('/')
    $headers = @{ Authorization = "Bearer $($flyCfg['AccessToken'])"; Accept = 'application/json' }

    $projects = [System.Collections.Generic.List[object]]::new()
    $skip = 0
    do {
        $page = & $module { param($s) Get-FlyProjects -Top 200 -Skip $s } $skip
        foreach ($p in $page.data) { $projects.Add($p) }
        $skip += 200
    } while ($page.nextLink -and $skip -lt 10000)

    $allNames = @($projects.name)
    if ($Prefix) {
        $projects = @($projects | Where-Object { $_.name -eq $Prefix -or $_.name.StartsWith("$Prefix ", 'OrdinalIgnoreCase') })
    }
    $withItems = [bool]$Prefix

    $out = $projects | ForEach-Object -ThrottleLimit 8 -Parallel {
        $p = $_
        function New-Counts { [ordered]@{ Running = 0; Done = 0; Failed = 0; Stopped = 0 } }
        $r = [ordered]@{
            Name       = "$($p.name)"
            Id         = "$($p.id)"
            Total      = [int]($p.mappingTotalCount ?? 0)
            NotSynced  = [int]($p.mappingNotMigratedCount ?? 0)
            Synced     = [int]($p.mappingCompletedCount ?? 0)
            Exceptions = [int]($p.mappingCompletedWithExceptionCount ?? 0)
            Failed     = [int]($p.mappingFailedCount ?? 0)
            Scheduled  = 0
            Verify = New-Counts; Scan = New-Counts; Sync = New-Counts
            LastUpdate = ''; Error = ''
            Items = [System.Collections.Generic.List[object]]::new()
        }
        $statusName = @{ 1 = 'Waiting'; 2 = 'Queued'; 3 = 'In progress'; 4 = 'Finished'; 5 = 'Finished with exceptions'; 6 = 'Failed'; 7 = 'Stopped'; 9 = 'Finished' }
        if ($r.Total -gt 0) {
            try {
                $top = 500; $skip = 0; $last = [int64]0; $now = [datetime]::UtcNow.Ticks
                do {
                    $res  = Invoke-RestMethod "$using:base/projects/$($p.id)/mappings/summaries?top=$top&skip=$skip" `
                        -Headers $using:headers -TimeoutSec 60 -MaximumRetryCount 2 -RetryIntervalSec 2 -ErrorAction Stop
                    $rows = @($res.data.data)
                    foreach ($m in $rows) {
                        if ([int64]$m.lastUpdateTime -gt $last) { $last = [int64]$m.lastUpdateTime }
                        $st  = [int]$m.stageStatus
                        # 3 = migration; 4 and 6+ are the Exchange follow-on steps (forwarding, X500...)
                        $box = switch ([int]$m.stage) { 0 { '' } 1 { 'Verify' } 2 { 'Scan' } default { 'Sync' } }
                        $status = $statusName[$st] ?? "Status $st"
                        # 9 is how Fly reports a finished verification
                        $kind = switch ($st) { { $_ -in 1, 2, 3 } { 'Running' } { $_ -in 4, 5, 9 } { 'Done' } 6 { 'Failed' } 7 { 'Stopped' } default { '' } }
                        if ($st -eq 1 -and [int64]$m.scheduleTime -gt $now) { $r.Scheduled++; $kind = ''; $status = 'Scheduled' }
                        if (-not $box) { $kind = ''; if ($status -ne 'Scheduled') { $status = 'Not started' } }
                        if ([int]$m.stage -notin 0, 1, 2, 3) { $status += ' (follow-on step)' }
                        if ($kind) { $r[$box][$kind]++ }
                        if ($using:withItems) {
                            $r.Items.Add([ordered]@{
                                Source      = "$($m.sourceName ? $m.sourceName : $m.sourceIdentity)"
                                Destination = "$($m.destinationName ? $m.destinationName : $m.destinationIdentity)"
                                Box = "$box"; Kind = "$kind"; Status = $status
                                Updated = [int64]$m.lastUpdateTime -gt 0 ? [datetime]::new([int64]$m.lastUpdateTime, 'Utc').ToString('o') : ''
                                Errors  = [int]($m.errorItemCount ?? 0)
                            })
                        }
                    }
                    $skip += $top
                } while ($rows.Count -eq $top -and $skip -lt 20000)
                if ($last -gt 0) { $r.LastUpdate = [datetime]::new($last, 'Utc').ToString('o') }
            } catch { $r.Error = "$($_.Exception.Message)" }
        }
        [pscustomobject]$r
    }
} catch { Stop-WithMessage "Fly did not return the projects: $($_.Exception.Message)" }
finally { Disconnect-Fly -ErrorAction SilentlyContinue | Out-Null }

[ordered]@{ CheckedAt = [datetime]::UtcNow.ToString('o'); AllNames = $allNames; Projects = @($out) } | ConvertTo-Json -Depth 6 -Compress
