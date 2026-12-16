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

    Writes one JSON object to stdout (last line): { CheckedAt, Projects: [ ... ] }
#>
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
        }
        if ($r.Total -gt 0) {
            try {
                $top = 500; $skip = 0; $last = [int64]0; $now = [datetime]::UtcNow.Ticks
                do {
                    $res  = Invoke-RestMethod "$using:base/projects/$($p.id)/mappings/summaries?top=$top&skip=$skip" `
                        -Headers $using:headers -TimeoutSec 60 -MaximumRetryCount 2 -RetryIntervalSec 2 -ErrorAction Stop
                    $rows = @($res.data.data)
                    foreach ($m in $rows) {
                        if ([int64]$m.lastUpdateTime -gt $last) { $last = [int64]$m.lastUpdateTime }
                        $st = [int]$m.stageStatus
                        if ($st -eq 1 -and [int64]$m.scheduleTime -gt $now) { $r.Scheduled++; continue }
                        # 3 = migration; 4 and 6+ are the Exchange follow-on steps (forwarding, X500...)
                        $c = switch ([int]$m.stage) { 0 { $null } 1 { $r.Verify } 2 { $r.Scan } default { $r.Sync } }
                        if ($null -eq $c) { continue }
                        # 9 is how Fly reports a finished verification
                        switch ($st) {
                            { $_ -in 1, 2, 3 } { $c.Running++ }
                            { $_ -in 4, 5, 9 } { $c.Done++ }
                            6 { $c.Failed++ }
                            7 { $c.Stopped++ }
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

[ordered]@{ CheckedAt = [datetime]::UtcNow.ToString('o'); Projects = @($out) } | ConvertTo-Json -Depth 5 -Compress
