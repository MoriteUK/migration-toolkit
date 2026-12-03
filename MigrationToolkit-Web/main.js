// Migration Toolkit - Electron Main Process
const { app, BrowserWindow, ipcMain, screen } = require('electron');
const path = require('path');
const { spawn, exec } = require('child_process');

// Tracks the currently-running streamed PowerShell child process (one at a time — the UI only
// ever has one active streaming run/log panel), so a Stop button can cancel it mid-run.
let currentPsProcess = null;

app.commandLine.appendSwitch('disable-gpu-shader-disk-cache');

// PowerShell integration — resolves correctly in both dev (source) and installed (packaged) modes
const PS_SCRIPT_PATH = app.isPackaged
  ? path.join(process.resourcesPath, 'VGMigrations')
  : path.join(__dirname, '..', 'VGMigrations');

// Toolkit version this main process started with. If version.json on disk moves on (an update or a
// source change), the window can be reloaded but this process keeps running the old main.js until the
// app is fully closed - the renderer compares the two and asks for a restart instead of running old code.
function readToolkitVersion() {
  try { return JSON.parse(require('fs').readFileSync(path.join(PS_SCRIPT_PATH, 'version.json'), 'utf8').replace(/^﻿/, '')).version || ''; }
  catch { return ''; }
}
const STARTED_VERSION = readToolkitVersion();

// Shared OneDrive folder so script-run logs land in one place across every device, instead of
// each machine's own local %APPDATA%\FlyMigration\Logs.
const LOGS_DIR = 'C:\\Users\\andyw\\OneDrive - Andy White\\Contracts\\Jolera\\Migrations\\Logs';

let mainWindow;

function createWindow() {
  // Pick target display from personal config (windowMonitor is 0-based index)
  const fs = require('fs');
  const cfgPath = path.join(process.env.APPDATA, 'FlyMigration', 'config.json');
  let cfg = {};
  try { cfg = JSON.parse(fs.readFileSync(cfgPath, 'utf8')); } catch {}
  const displays = screen.getAllDisplays();
  const monIdx = (typeof cfg.windowMonitor === 'number' && cfg.windowMonitor < displays.length)
    ? cfg.windowMonitor : 0;
  const targetDisplay = displays[monIdx] || displays[0];

  mainWindow = new BrowserWindow({
    width: 1000,
    height: 720,
    minWidth: 800,
    minHeight: 600,
    x: targetDisplay.workArea.x,
    y: targetDisplay.workArea.y,
    backgroundColor: '#e8ecf3',
    webPreferences: {
      nodeIntegration: false,
      contextIsolation: true,
      preload: path.join(__dirname, 'preload.js'),
      cache: false
    },
    icon: path.join(__dirname, 'public', 'icon.ico'),
    autoHideMenuBar: true,
    resizable: true,
    frame: true,
    titleBarStyle: 'default',
    show: false  // Don't show until maximized
  });

  // Absolute path: a relative loadFile resolves against the app root (inside app.asar), not this
  // file's folder - which matters when bootstrap.js runs an updated copy of main.js (v2.9.271).
  mainWindow.loadFile(path.join(__dirname, 'index.html'));

  // Maximize onto the target display, then show
  mainWindow.maximize();
  mainWindow.show();

  // DevTools disabled for production - uncomment line below to enable for debugging
  // mainWindow.webContents.openDevTools();

  // Keyboard shortcut for DevTools (Ctrl+Shift+I)
  mainWindow.webContents.on('before-input-event', (event, input) => {
    if (input.control && input.shift && input.key.toLowerCase() === 'i') {
      mainWindow.webContents.toggleDevTools();
    }
  });

  mainWindow.on('closed', () => {
    mainWindow = null;
  });
}

// Shared: open a timestamped log file for a script run
function openScriptLog(scriptName) {
  const fs = require('fs');
  const logsDir = LOGS_DIR;
  if (!fs.existsSync(logsDir)) fs.mkdirSync(logsDir, { recursive: true });
  const ts = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
  // scriptName can include a subfolder (e.g. "Assessment/Run-Assessment.ps1") - flatten any
  // path separators into the filename itself so the log always lands directly in logsDir.
  // Without this, path.join below treated the subfolder as a literal directory segment that
  // was never created, and fs.createWriteStream threw ENOENT.
  const base = scriptName.replace(/\.ps1$/i, '').replace(/[\\/]+/g, '_');
  const logFile = fs.createWriteStream(path.join(logsDir, `${base}_${ts}.log`), { flags: 'a' });
  logFile.write(`=== ${scriptName}  ${new Date().toISOString()} ===\n`);
  return logFile;
}

// PowerShell Script Executor
function executePowerShellScript(scriptName, args = [], { timeoutMs = 0 } = {}) {
  return new Promise((resolve, reject) => {
    let timedOut = false;
    const scriptPath = path.join(PS_SCRIPT_PATH, scriptName);
    const psArgs = [
      '-NoProfile',
      '-ExecutionPolicy', 'Bypass',
      '-File', scriptPath,
      ...args
    ];

    const ps = spawn('pwsh.exe', psArgs, {
      cwd: PS_SCRIPT_PATH
    });

    const logFile = openScriptLog(scriptName);
    // Never write the plain-text Client Secret to the log
    logFile.write(`Args: ${scriptName === 'Encrypt-Secret.ps1' ? '-Secret ********' : args.join(' ')}\n\n`);

    let stdout = '';
    let stderr = '';

    // Optional limit (status checks): a hung FLY call must not block the next refresh forever
    const killTimer = timeoutMs ? setTimeout(() => {
      timedOut = true;
      try { spawn('taskkill', ['/PID', String(ps.pid), '/T', '/F']); } catch { try { ps.kill(); } catch {} }
    }, timeoutMs) : null;

    ps.stdout.on('data', (data) => {
      const text = data.toString();
      stdout += text;
      logFile.write(text);
    });

    ps.stderr.on('data', (data) => {
      const text = data.toString();
      stderr += text;
      logFile.write(text);
    });

    ps.on('close', (code) => {
      if (killTimer) clearTimeout(killTimer);
      logFile.write(`\n=== Exit code: ${code}${timedOut ? ' (timed out)' : ''} ===\n`);
      logFile.end();
      if (timedOut) {
        reject({ success: false, error: `FLY did not answer within ${Math.round(timeoutMs / 60000)} minutes`, code });
      } else if (code === 0) {
        resolve({ success: true, output: stdout });
      } else {
        reject({ success: false, error: stderr || stdout, code });
      }
    });

    ps.on('error', (err) => {
      if (killTimer) clearTimeout(killTimer);
      logFile.write(`\n=== Error: ${err.message} ===\n`);
      logFile.end();
      reject({ success: false, error: err.message });
    });
  });
}

// ---------------------------------------------------------------------------------------------
// Jobs tracker - Verify / Pre-Scan / Full / Incremental started from the Migrate view.
//
// Starting a stage only asks FLY to queue the work (Start-FlyMigrationStage.ps1 returns in about a
// minute) - the jobs then run on AvePoint's side. Each start runs in its own background pwsh (not
// currentPsProcess), so several customers can be started back to back. Every started stage becomes a
// job in %APPDATA%\FlyMigration\jobs.json; while any job is running, Get-FlyJobStatus.ps1 polls FLY
// (one connection for all of them) and counts each job's mappings by stage. When nothing is left
// queued or in progress the job is marked finished and a Windows notification is shown.
// ---------------------------------------------------------------------------------------------
const JOBS_FILE      = path.join(process.env.APPDATA || '', 'FlyMigration', 'jobs.json');
const JOB_POLL_MS    = 3 * 60 * 1000;   // how often to check FLY while jobs are running
const JOB_GRACE_MS   = 2 * 60 * 1000;   // don't call a job finished until FLY has had time to queue it
const STATUS_TIMEOUT_MS = 4 * 60 * 1000; // give up on a status check FLY hasn't answered by then
const ALL_WORKLOADS  = ['Exchange', 'OneDrive', 'SharePoint', 'Teams', 'TeamChat', 'Groups'];
const STAGE_BOX      = { Verify: 'Verify', PreScan: 'Scan', FullMigration: 'Sync', IncrementalMigration: 'Sync' };
const STAGE_LABEL    = { Verify: 'Verify', PreScan: 'Pre-Scan', FullMigration: 'Full sync', IncrementalMigration: 'Incremental sync' };

let jobs = [];
let jobsTimer = null;
let jobsPolling = false;
let jobsLastCheck = null;
let jobsLastError = '';

function loadJobs() {
  try { jobs = JSON.parse(require('fs').readFileSync(JOBS_FILE, 'utf8')); if (!Array.isArray(jobs)) jobs = []; }
  catch { jobs = []; }
  // A start that was mid-flight when the app closed never reported which workloads it started
  for (const j of jobs) if (j.state === 'starting') { j.state = 'running'; j.startedAt = j.startedAt || Date.now(); }
}

function saveJobs() {
  try {
    const fs = require('fs');
    fs.mkdirSync(path.dirname(JOBS_FILE), { recursive: true });
    fs.writeFileSync(JOBS_FILE, JSON.stringify(jobs, null, 2));
  } catch (e) { console.error('saveJobs failed:', e.message); }
}

// The panel's three boxes show the customer picked in the Migrate dropdown: live counts across all
// six of that customer's projects (whether or not the job was started from the toolkit).
let selectedPrefix = '';
const customerStatus = {};   // prefix -> { Verify, Scan, Sync, checkedAt, loading, error }

function parseJobStatus(output) {
  const line = String(output || '').trim().split(/\r?\n/).reverse().find(l => l.trim().startsWith('{'));
  if (!line) throw new Error('No status returned by Get-FlyJobStatus.ps1');
  return JSON.parse(line).Projects || {};
}

// Totals per stage, plus the per-workload breakdown the Home page table shows
function sumCustomer(prefix, projects) {
  const out = { Workloads: {} };
  for (const box of ['Verify', 'Scan', 'Sync']) {
    const c = { InProgress: 0, Complete: 0, Failed: 0, Stopped: 0 };
    for (const w of ALL_WORKLOADS) {
      const s = projects[`${prefix}|${w}`]?.[box];
      if (s) for (const k of Object.keys(c)) c[k] += s[k] || 0;
    }
    out[box] = c;
  }
  for (const w of ALL_WORKLOADS) {
    const p = projects[`${prefix}|${w}`];
    out.Workloads[w] = p
      ? { Found: !!p.Found, Error: p.Error || '', Verify: p.Verify, Scan: p.Scan, Sync: p.Sync }
      : { Found: false };
  }
  return out;
}

async function fetchCustomerStatus(prefix) {
  if (!prefix) return;
  const cs = customerStatus[prefix] || (customerStatus[prefix] = {});
  if (cs.loading) return;
  cs.loading = true; broadcastJobs();
  try {
    const targets = ALL_WORKLOADS.map(w => `${prefix}|${w}`).join(',');
    const result = await executePowerShellScript('Get-FlyJobStatus.ps1', ['-Targets', targets], { timeoutMs: STATUS_TIMEOUT_MS });
    Object.assign(cs, sumCustomer(prefix, parseJobStatus(result.output)), { checkedAt: Date.now(), error: '' });
  } catch (e) {
    cs.error = String((e && (e.error || e.message)) || 'Status check failed').split(/\r?\n/).find(l => l.trim()) || 'Status check failed';
  } finally {
    cs.loading = false; broadcastJobs();
  }
}

function jobsState() {
  return {
    selected: selectedPrefix,
    customer: selectedPrefix ? (customerStatus[selectedPrefix] || null) : null,
    jobs, polling: jobsPolling, lastCheck: jobsLastCheck, error: jobsLastError,
    nextCheck: (jobsTimer && (selectedPrefix || jobs.some(j => j.state === 'running'))) ? jobsNextCheck : null
  };
}

function broadcastJobs() {
  if (mainWindow && !mainWindow.isDestroyed()) mainWindow.webContents.send('jobs-updated', jobsState());
}

// One timer for the whole app life: every JOB_POLL_MS it checks the toolkit's running jobs (which
// also refreshes the selected customer) or, with none running, just the selected customer - so the
// Home page keeps updating for jobs started straight from FLY too.
let jobsNextCheck = null;
function jobsTick() {
  jobsNextCheck = Date.now() + JOB_POLL_MS;
  if (jobs.some(j => j.state === 'running')) pollJobs();
  else if (selectedPrefix) fetchCustomerStatus(selectedPrefix);
  else broadcastJobs();
}
function ensureJobsTimer() {
  if (!jobsTimer) { jobsTimer = setInterval(jobsTick, JOB_POLL_MS); jobsNextCheck = Date.now() + JOB_POLL_MS; }
}

function notifyJobFinished(job) {
  const { Notification } = require('electron');
  const c = job.counts || {};
  const title = `${job.prefix} – ${STAGE_LABEL[job.stage] || job.stage} finished`;
  const body  = `${c.Complete || 0} complete, ${c.Failed || 0} failed` +
                (c.Stopped ? `, ${c.Stopped} stopped` : '') + ` (${job.workloads.join(', ')})`;
  try {
    if (Notification.isSupported()) {
      const n = new Notification({ title, body, icon: path.join(__dirname, 'public', 'icon.ico') });
      n.on('click', () => {
        if (!mainWindow) return;
        if (mainWindow.isMinimized()) mainWindow.restore();
        mainWindow.show(); mainWindow.focus();
        mainWindow.webContents.send('jobs-focus');
      });
      n.show();
    }
  } catch (e) { console.error('Notification failed:', e.message); }
  if (mainWindow && !mainWindow.isDestroyed() && !mainWindow.isFocused()) mainWindow.flashFrame(true);
}

async function pollJobs() {
  const running = jobs.filter(j => j.state === 'running');
  if (running.length === 0 || jobsPolling) { ensureJobsTimer(); return; }
  jobsPolling = true; broadcastJobs();
  try {
    // Same call also refreshes the selected customer's boxes (all six of its workloads)
    const sel = selectedPrefix;
    const targets = [...new Set([
      ...running.flatMap(j => j.workloads.map(w => `${j.prefix}|${w}`)),
      ...(sel ? ALL_WORKLOADS.map(w => `${sel}|${w}`) : [])
    ])];
    const result = await executePowerShellScript('Get-FlyJobStatus.ps1', ['-Targets', targets.join(',')], { timeoutMs: STATUS_TIMEOUT_MS });
    const projects = parseJobStatus(result.output);
    const now = Date.now();
    if (sel) {
      const cs = customerStatus[sel] || (customerStatus[sel] = {});
      Object.assign(cs, sumCustomer(sel, projects), { checkedAt: now, error: '' });
    }
    for (const j of running) {
      const c = { InProgress: 0, Complete: 0, Failed: 0, Stopped: 0 };
      for (const w of j.workloads) {
        const p = projects[`${j.prefix}|${w}`];
        const s = p && p[j.box];
        if (s) for (const k of Object.keys(c)) c[k] += s[k] || 0;
      }
      j.counts = c;
      j.checkedAt = now;
      if (c.InProgress === 0 && now - j.startedAt >= JOB_GRACE_MS) {
        j.state = 'finished';
        j.finishedAt = now;
        notifyJobFinished(j);
      }
    }
    jobsLastError = '';
  } catch (e) {
    jobsLastError = (e && (e.error || e.message)) ? String(e.error || e.message).split(/\r?\n/).find(l => l.trim()) || 'Status check failed' : 'Status check failed';
  } finally {
    jobsPolling = false;
    jobsLastCheck = Date.now();
    saveJobs();
    ensureJobsTimer();
    broadcastJobs();
  }
}

function startStageJob(event, { prefix, stage, workloads }) {
  if (!prefix || !STAGE_BOX[stage]) return { success: false, error: 'Customer and stage are required.' };
  const box = STAGE_BOX[stage];
  if (jobs.some(j => j.state === 'starting' && j.prefix === prefix && j.stage === stage)) {
    return { success: false, error: `${STAGE_LABEL[stage]} for ${prefix} is already being started.` };
  }
  const wanted = (Array.isArray(workloads) && workloads.length) ? workloads : ALL_WORKLOADS;
  const job = {
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    prefix, stage, box, workloads: wanted.slice(), state: 'starting',
    requestedAt: Date.now(), startedAt: null, counts: null, message: ''
  };
  jobs.push(job); saveJobs(); broadcastJobs();

  const args = ['-CustomerPrefix', prefix, '-Stage', stage];
  if (Array.isArray(workloads) && workloads.length) args.push('-Workloads', workloads.join(','));
  const ps = spawn('pwsh.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
    path.join(PS_SCRIPT_PATH, 'Start-FlyMigrationStage.ps1'), ...args], { cwd: PS_SCRIPT_PATH });
  const logFile = openScriptLog('Start-FlyMigrationStage.ps1');
  logFile.write(`Args: ${args.join(' ')}\n\n`);

  let all = '';
  let partial = '';
  const send = (text) => {
    logFile.write(text);
    all += text;
    partial += text;
    const lines = partial.split(/\r?\n/);
    partial = lines.pop();
    if (lines.length && !event.sender.isDestroyed()) {
      event.sender.send('stage-output', lines.map(l => `[${prefix}] ${l}`).join('\n') + '\n');
    }
  };
  ps.stdout.on('data', d => send(d.toString()));
  ps.stderr.on('data', d => send(d.toString()));

  const finish = (code, errMsg) => {
    if (partial && !event.sender.isDestroyed()) event.sender.send('stage-output', `[${prefix}] ${partial}\n`);
    logFile.write(`\n=== Exit code: ${code} ===\n`); logFile.end();
    // Workloads FLY accepted ("✓ Verify started for Exchange") or that were already running
    const clean = all.replace(/\x1b\[[0-9;]*m/g, '');
    const started = new Set();
    for (const m of clean.matchAll(/started for (\w+)\s*$/gm)) started.add(m[1]);
    for (const m of clean.matchAll(/(\w+) skipped .{0,8}mappings already in progress/gm)) started.add(m[1]);
    if (started.size > 0) {
      // A newer run of the same box for the same customer replaces the older one
      jobs = jobs.filter(o => !(o !== job && o.prefix === prefix && o.box === box && o.state === 'running'));
      job.workloads = [...started];
      job.state = 'running';
      job.startedAt = Date.now();
      job.message = '';
    } else {
      job.state = 'start-failed';
      job.finishedAt = Date.now();
      const lastErr = clean.split(/\r?\n/).map(l => l.trim()).filter(l => /error|fail|warn|not found|skipp/i.test(l)).pop();
      job.message = errMsg || lastErr || `Nothing was started (exit ${code})`;
    }
    saveJobs(); ensureJobsTimer(); broadcastJobs();
  };
  ps.on('close', code => finish(code));
  ps.on('error', err => finish(-1, err.message));
  return { success: true, id: job.id };
}

// Register IPC Handlers
function registerIPCHandlers() {
  ipcMain.handle('start-stage', async (event, opts) => startStageJob(event, opts || {}));
  ipcMain.handle('get-jobs', async () => jobsState());
  // The mappings behind one number in the Home jobs table (same buckets as Get-FlyJobStatus.ps1)
  ipcMain.handle('get-job-mappings', async (event, { prefix, workloads, box, kind } = {}) => {
    try {
      const wl = (Array.isArray(workloads) && workloads.length ? workloads : ALL_WORKLOADS).join(',');
      const result = await executePowerShellScript('Get-FlyJobMappings.ps1',
        ['-Prefix', prefix, '-Workloads', wl, '-Box', box, '-Kind', kind]);
      const line = String(result.output || '').trim().split(/\r?\n/).reverse().find(l => l.trim().startsWith('{'));
      if (!line) return { success: false, error: 'No data returned' };
      return { success: true, ...JSON.parse(line) };
    } catch (e) {
      const msg = String((e && (e.error || e.message)) || 'Lookup failed').split(/\r?\n/).find(l => l.trim()) || 'Lookup failed';
      return { success: false, error: msg };
    }
  });
  ipcMain.handle('refresh-jobs', async () => {
    if (jobs.some(j => j.state === 'running')) await pollJobs();   // also covers the selected customer
    else await fetchCustomerStatus(selectedPrefix);
    return jobsState();
  });
  ipcMain.handle('select-jobs-customer', async (event, prefix) => {
    selectedPrefix = String(prefix || '').trim();
    const cs = customerStatus[selectedPrefix];
    // Re-use counts less than a minute old; otherwise fetch (in the background - the panel
    // shows "Loading…" and updates via jobs-updated when it lands)
    if (selectedPrefix && (!cs || !cs.checkedAt || Date.now() - cs.checkedAt > 60 * 1000)) fetchCustomerStatus(selectedPrefix);
    return jobsState();
  });
  ipcMain.handle('dismiss-job', async (event, id) => {
    jobs = jobs.filter(j => j.id !== id || j.state === 'starting');
    saveJobs(); ensureJobsTimer(); broadcastJobs(); return jobsState();
  });
  ipcMain.handle('clear-finished-jobs', async () => {
    jobs = jobs.filter(j => j.state === 'running' || j.state === 'starting');
    saveJobs(); broadcastJobs(); return jobsState();
  });

  ipcMain.handle('launch-script', async (event, scriptName, args = []) => {
    const launchLog = openScriptLog(`launch_${scriptName}`);
    try {
      // Open the script in its OWN new, visible console window that STAYS open. History:
      //   pre-2.9.131  spawn('cmd.exe', ['/c','start','pwsh.exe',...args], {detached, shell:true})
      //               WORKED (visible window) — its only fault was cmd mangling the quoting of
      //               args (CSV paths) that contained spaces.
      //   v2.9.131  spawn('pwsh', {detached})                 -> no window
      //   v2.9.132  cmd /c start pwsh, shell:false            -> no window
      //   v2.9.133  headless pwsh -> Start-Process pwsh       -> no window (Start-Process exit 0)
      //   v2.9.134  same via a wrapper .ps1 to survive exit   -> STILL no window
      // So `cmd /c start` with shell:true is the form that actually produces a window here; every
      // form that spawns pwsh / Start-Process directly does not. This restores that exact form,
      // and sidesteps its quoting fault by pointing `start` at a generated wrapper .ps1 in %TEMP%
      // (a path with no spaces or special chars — nothing for cmd to mangle). The real target
      // path and args live INSIDE that wrapper as PowerShell single-quoted literals and never
      // touch a command line.
      //
      // The wrapper also fixes a second problem (v2.9.134): `-NoExit` only holds the prompt when
      // the script finishes NORMALLY, but Invite-externalUsers.ps1 calls `exit 1` on bad input
      // and an explicit `exit` kills the pwsh host even under -NoExit — so the window vanished
      // instantly, which looked like "no window". The wrapper runs the target as a SEPARATE child
      // pwsh (its `exit` only ends that child), then holds the window open with Read-Host.
      const fs = require('fs');
      const os = require('os');
      const scriptPath = path.join(PS_SCRIPT_PATH, scriptName);
      const sq = (s) => `'${String(s).replace(/'/g, "''")}'`;

      const targetArgs = Array.isArray(args) ? args.map(String) : [];
      const innerList = ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', scriptPath, ...targetArgs]
        .map(sq).join(', ');

      const wrapperBody = [
        `# Auto-generated by Migration Toolkit launch-script - safe to delete.`,
        `try { $Host.UI.RawUI.WindowTitle = ${sq(scriptName + ' - Migration Toolkit')} } catch {}`,
        `Set-Location ${sq(PS_SCRIPT_PATH)}`,
        `$pwsh = (Get-Command pwsh.exe -ErrorAction SilentlyContinue).Source`,
        `if (-not $pwsh) { $pwsh = 'pwsh.exe' }`,
        `& $pwsh @(${innerList})`,
        `$code = $LASTEXITCODE`,
        `Write-Host ''`,
        `Write-Host ('=== ' + ${sq(scriptName)} + ' finished (exit ' + $code + '). ===') -ForegroundColor Yellow`,
        `Read-Host 'Press Enter to close this window'`,
        ``
      ].join('\r\n');

      const wrapperPath = path.join(
        os.tmpdir(),
        `mtk-launch-${scriptName.replace(/[^\w.-]+/g, '_')}-${Date.now()}.ps1`
      );
      fs.writeFileSync(wrapperPath, wrapperBody, 'utf8');

      const cmdArgs = [
        '/c', 'start', '""',
        'pwsh.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-NoExit', '-File', wrapperPath
      ];
      launchLog.write(`wrapper: ${wrapperPath}\n${wrapperBody}\n`);
      launchLog.write(`spawn: cmd.exe ${cmdArgs.join(' ')}  (detached, shell:true, windowsHide:false)\n`);

      const child = spawn('cmd.exe', cmdArgs, {
        cwd: PS_SCRIPT_PATH,
        detached: true,
        shell: true,
        windowsHide: false
      });

      child.on('error', (err) => {
        launchLog.write(`spawn error: ${err.message}\n`);
        launchLog.end();
      });
      child.on('exit', (code) => {
        launchLog.write(`cmd/start exited: ${code}\n`);
        launchLog.end();
      });

      launchLog.write(`cmd/start spawned, pid=${child.pid}\n`);
      child.unref();

      return { success: true };
    } catch (error) {
      launchLog.write(`handler threw: ${error.message}\n`);
      launchLog.end();
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('check-updates', async () => {
    try {
      const result = await executePowerShellScript('Check-Updates.ps1', ['-Force']);
      return result;
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('get-version', async () => {
    try {
      const versionPath = path.join(PS_SCRIPT_PATH, 'version.json');
      const fs = require('fs');
      const versionData = JSON.parse(fs.readFileSync(versionPath, 'utf8'));
      return { success: true, version: versionData.version };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('get-config', async () => {
    try {
      const configPath = path.join(process.env.APPDATA, 'FlyMigration', 'config.json');
      const fs = require('fs');

      if (!fs.existsSync(configPath)) {
        return { success: true, config: null };
      }

      const configData = JSON.parse(fs.readFileSync(configPath, 'utf8').replace(/^﻿/, ''));
      return { success: true, config: configData };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('save-config', async (event, config) => {
    try {
      const configPath = path.join(process.env.APPDATA, 'FlyMigration', 'config.json');
      const fs = require('fs');
      const configDir = path.dirname(configPath);

      // Ensure directory exists
      if (!fs.existsSync(configDir)) {
        fs.mkdirSync(configDir, { recursive: true });
      }

      // Load existing config (strip UTF-8 BOM written by PS 5.1)
      let existingConfig = {};
      if (fs.existsSync(configPath)) {
        const rawData = fs.readFileSync(configPath, 'utf8').replace(/^﻿/, '');
        try {
          existingConfig = JSON.parse(rawData);
        } catch {
          existingConfig = {};
        }
      }

      // Merge configs
      const mergedConfig = { ...existingConfig, ...config };

      // If ClientSecret is provided (plain text), encrypt it
      if (config.ClientSecret) {
        try {
          const encryptResult = await executePowerShellScript('Encrypt-Secret.ps1', ['-Secret', config.ClientSecret]);
          const enc = encryptResult && encryptResult.success && (encryptResult.output || '').trim();
          if (!enc) return { success: false, error: 'Failed to encrypt the Client Secret - nothing was saved. Try again.' };
          mergedConfig.EncSecret = enc;
          delete mergedConfig.ClientSecret; // Remove plain text
        } catch (encError) {
          return { success: false, error: 'Failed to encrypt secret: ' + (encError.error || encError.message || encError) };
        }
      }

      // Save to file
      fs.writeFileSync(configPath, JSON.stringify(mergedConfig, null, 2), 'utf8');
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('open-logs', async () => {
    try {
      const { shell } = require('electron');
      const fs = require('fs');
      const logsPath = LOGS_DIR;
      if (!fs.existsSync(logsPath)) fs.mkdirSync(logsPath, { recursive: true });
      shell.openPath(logsPath);
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('get-migration-data', async (event, projectPrefix) => {
    try {
      const scriptPath = path.join(PS_SCRIPT_PATH, 'Get-MigrationData.ps1');
      const result = await executePowerShellScript('Get-MigrationData.ps1', ['-ProjectPrefix', projectPrefix]);

      if (result.success && result.output) {
        try {
          // Strip any non-JSON lines (Fly.Client verbose output)
          let cleanOutput = result.output.trim();
          const lines = cleanOutput.split('\n');

          // Find the first line that starts with { (JSON start)
          const jsonStartIndex = lines.findIndex(line => line.trim().startsWith('{'));
          if (jsonStartIndex >= 0) {
            cleanOutput = lines.slice(jsonStartIndex).join('\n');
          }

          const data = JSON.parse(cleanOutput);
          return { success: true, data };
        } catch (parseError) {
          return { success: false, error: 'Failed to parse migration data', output: result.output };
        }
      }

      return result;
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('test-connection', async () => {
    try {
      const result = await executePowerShellScript('Test-FlyConnection.ps1');

      if (result.success && result.output.includes('SUCCESS')) {
        return { success: true, message: 'Connected to Fly API' };
      } else {
        // Extract error message from output
        const errorMatch = result.output.match(/ERROR: (.+)/);
        const errorMsg = errorMatch ? errorMatch[1] : (result.error || result.output || 'Unknown error');
        return { success: false, error: errorMsg };
      }
    } catch (error) {
      return { success: false, error: error.error || error.message };
    }
  });

  ipcMain.handle('execute-powershell', async (event, scriptName, args = []) => {
    try {
      const result = await executePowerShellScript(scriptName, args);
      return result;
    } catch (error) {
      return { success: false, error: error.error || error.message };
    }
  });

  // Streaming variant — sends each stdout/stderr chunk as it arrives via 'ps-output' event
  ipcMain.handle('stream-powershell', async (event, scriptName, args = []) => {
    return new Promise((resolve) => {
      const scriptPath = path.join(PS_SCRIPT_PATH, scriptName);
      const psArgs = ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', scriptPath, ...args];
      const ps = spawn('pwsh.exe', psArgs, { cwd: PS_SCRIPT_PATH });
      currentPsProcess = ps;

      const logFile = openScriptLog(scriptName);
      logFile.write(`Args: ${args.join(' ')}\n\n`);

      ps.stdout.on('data', (data) => {
        const text = data.toString();
        logFile.write(text);
        if (!event.sender.isDestroyed()) event.sender.send('ps-output', text);
      });
      ps.stderr.on('data', (data) => {
        const text = data.toString();
        logFile.write(text);
        if (!event.sender.isDestroyed()) event.sender.send('ps-output', text);
      });
      ps.on('close', (code) => {
        if (currentPsProcess === ps) currentPsProcess = null;
        logFile.write(`\n=== Exit code: ${code} ===\n`);
        logFile.end();
        resolve({ success: code === 0, code });
      });
      ps.on('error', (err) => {
        if (currentPsProcess === ps) currentPsProcess = null;
        logFile.write(`\n=== Error: ${err.message} ===\n`);
        logFile.end();
        resolve({ success: false, error: err.message });
      });
    });
  });

  // Stop the currently-running streamed PowerShell script (Stop button). Uses taskkill /T to
  // kill the whole process tree — pwsh.exe itself, plus anything it spawned (e.g. an isolated
  // sign-in window) — since a plain ChildProcess.kill() only signals the immediate process.
  ipcMain.handle('stop-powershell', async () => {
    const ps = currentPsProcess;
    if (!ps || ps.pid == null) return { success: false, error: 'No script is currently running.' };
    return new Promise((resolve) => {
      exec(`taskkill /PID ${ps.pid} /T /F`, (err) => {
        if (err) resolve({ success: false, error: err.message });
        else resolve({ success: true });
      });
    });
  });

  ipcMain.handle('get-shared-config', async () => {
    try {
      const fs = require('fs');
      const cfgPath = path.join(process.env.LOCALAPPDATA, 'FlyMigration', 'shared-config.json');
      if (!fs.existsSync(cfgPath)) return { success: true, config: {} };
      const cfg = JSON.parse(fs.readFileSync(cfgPath, 'utf8').replace(/^﻿/, ''));
      return { success: true, config: cfg };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('save-shared-config', async (event, values) => {
    try {
      const fs = require('fs');
      const cfgPath = path.join(process.env.LOCALAPPDATA, 'FlyMigration', 'shared-config.json');
      const cfgDir  = path.dirname(cfgPath);
      if (!fs.existsSync(cfgDir)) fs.mkdirSync(cfgDir, { recursive: true });
      let cfg = {};
      if (fs.existsSync(cfgPath)) {
        try { cfg = JSON.parse(fs.readFileSync(cfgPath, 'utf8').replace(/^﻿/, '')); } catch {}
      }
      Object.assign(cfg, values);
      fs.writeFileSync(cfgPath, JSON.stringify(cfg, null, 2), 'utf8');
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('show-open-dialog', async (event, options) => {
    const { dialog } = require('electron');
    return dialog.showOpenDialog(mainWindow, options || {
      properties: ['openFile'],
      filters: [
        { name: 'CSV Files', extensions: ['csv'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    });
  });

  ipcMain.handle('show-save-dialog', async (event, options) => {
    const { dialog } = require('electron');
    return dialog.showSaveDialog(mainWindow, options || {});
  });

  ipcMain.handle('open-external', async (event, url) => {
    try {
      const { shell } = require('electron');
      await shell.openExternal(url);
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('open-file', async (event, filePath) => {
    try {
      const { shell } = require('electron');
      await shell.openPath(filePath);
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  ipcMain.handle('read-vbu-csv', async (event, filePath) => {
    try {
      const fs = require('fs');
      if (!filePath || !fs.existsSync(filePath)) {
        return { success: false, error: 'File not found', rows: [] };
      }
      const content = fs.readFileSync(filePath, 'utf8');
      const lines = content.split(/\r?\n/).filter(l => l.trim());
      if (lines.length < 2) return { success: true, rows: [] };

      const header = lines[0].split(',').map(h => h.trim().toLowerCase());
      const domainIdx  = header.indexOf('email domain');
      const vbuIdIdx   = header.indexOf('vbu id');
      const vbuNameIdx = header.indexOf('vbu name');

      if (domainIdx === -1 || vbuIdIdx === -1) {
        return { success: false, error: 'Columns "Email Domain" and "VBU ID" not found in CSV', rows: [] };
      }

      const rows = lines.slice(1)
        .map(line => {
          const cols = line.split(',');
          return {
            domain:  (cols[domainIdx]  || '').trim().toLowerCase(),
            vbuId:   (cols[vbuIdIdx]   || '').trim(),
            vbuName: vbuNameIdx >= 0 ? (cols[vbuNameIdx] || '').trim() : ''
          };
        })
        .filter(r => r.domain && r.domain.includes('.'))
        .sort((a, b) => a.domain.localeCompare(b.domain));

      return { success: true, rows };
    } catch (error) {
      return { success: false, error: error.message, rows: [] };
    }
  });

  // ── FLY Executive Brief (Reports → FLY Executive Brief) ──────────────────────────────────
  // Runs VGMigrations\FlyBrief\Invoke-FlyBriefs.ps1 for one customer prefix: it exports each
  // workload's FLY migration report and builds a one-page brief per project. Output streams on
  // 'ps-output' like every other panel (and sets currentPsProcess so the global Stop button works);
  // the per-project results come back from the JSON file the script writes (-ResultPath), not by
  // scraping its console table.
  ipcMain.handle('generate-fly-brief', async (event, options = {}) => {
    const fs = require('fs');
    const os = require('os');
    const { shell } = require('electron');
    const { customerPrefix, clientName, internalDomains, outputPath, generatePdf = true, autoOpen = false } = options;
    // mode 'tech' = Reports → Fly TechTeam Report: interactive drill-down HTML only (no PDF), opened when done.
    // exportFolder (optional, tech mode) = downloaded FLY reports for item-level detail.
    // exportFolder = the customer's folder of FLY reports downloaded from the portal (both reports use it when given)
    const tech = options.mode === 'tech', exportFolder = options.exportFolder || '';
    if (!customerPrefix) return { success: false, error: 'No customer selected.' };
    if (exportFolder && !fs.existsSync(exportFolder)) return { success: false, error: `Reports folder not found: ${exportFolder}` };

    const scriptPath = path.join(PS_SCRIPT_PATH, 'FlyBrief', 'Invoke-FlyBriefs.ps1');
    if (!fs.existsSync(scriptPath)) return { success: false, error: `Brief script not found: ${scriptPath}` };

    const resultPath = path.join(os.tmpdir(), `fly-brief-${Date.now()}.json`);
    // Same folder-name rule as $safeName in Invoke-FlyBriefs.ps1
    const safe = (s) => s.replace(/[^\w.-]+/g, '_').replace(/^_+|_+$/g, '');
    const outputRoot = tech
      ? (outputPath || (exportFolder ? path.join(exportFolder, 'TechTeam Report') : path.join(LOGS_DIR, 'FlyBriefs', safe(customerPrefix), 'TechTeam Report')))
      : (outputPath || (exportFolder ? path.join(exportFolder, 'Executive Brief') : path.join(LOGS_DIR, 'FlyBriefs')));
    // Briefs: every "{Prefix} - {Workload}" project. TechTeam: downloaded reports (item level) + live status for the rest.
    const args = [customerPrefix, '-OutputRoot', outputRoot, '-ResultPath', resultPath];
    if (tech) args.push('-TechReport');
    if (exportFolder) args.push('-ExportFolder', exportFolder);
    if (clientName) args.push('-ClientName', clientName);
    if (internalDomains) args.push('-InternalDomains', internalDomains);
    if (!generatePdf) args.push('-NoPdf');

    const code = await new Promise((resolve) => {
      const ps = spawn('pwsh.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', scriptPath, ...args],
        { cwd: path.dirname(scriptPath) });
      currentPsProcess = ps;
      const logFile = openScriptLog('FlyBrief/Invoke-FlyBriefs.ps1');
      logFile.write(`Args: ${args.join(' ')}\n\n`);
      let done = false;
      const relay = (data) => {
        const text = data.toString();
        if (!done) logFile.write(text);
        if (!event.sender.isDestroyed()) event.sender.send('ps-output', text);
      };
      const finish = (c, note) => {
        if (done) return;
        done = true;
        if (currentPsProcess === ps) currentPsProcess = null;
        logFile.write(`\n=== ${note} ===\n`);
        logFile.end();
        resolve(c);
      };
      ps.stdout.on('data', relay);
      ps.stderr.on('data', relay);
      ps.on('close', (c) => finish(c, `Exit code: ${c}`));
      ps.on('error', (err) => { relay(`Failed to start pwsh.exe: ${err.message}\n`); finish(-1, `Error: ${err.message}`); });
    });

    let briefs = [];
    try {
      briefs = JSON.parse(fs.readFileSync(resultPath, 'utf8').replace(/^﻿/, ''));
      fs.unlinkSync(resultPath);
    } catch { /* script failed before writing results */ }
    if (!Array.isArray(briefs)) briefs = [briefs];
    for (const b of briefs) {
      if (b.summaryPath && fs.existsSync(b.summaryPath)) {
        try { b.summary = JSON.parse(fs.readFileSync(b.summaryPath, 'utf8')); } catch { /* preview only */ }
      }
    }

    const ok = briefs.filter(b => b.status === 'OK');
    if (!ok.length) {
      const error = code !== 0 ? `Script exited with code ${code} - see the log above.`
        : briefs.length ? 'No briefs were built - see the failures above.'
        : `No FLY projects found for "${customerPrefix}" (expected names like "${customerPrefix} - Exchange").`;
      return { success: false, code, briefs, error };
    }

    if (tech) {
      const report = ok.find(b => b.htmlPath);
      if (report) await shell.openPath(report.htmlPath);   // always open the TechTeam HTML when it's ready
    } else if (autoOpen) {
      const first = ok.find(b => b.pdfPath) || ok[0];
      await shell.openPath(first.pdfPath || first.htmlPath);
    }
    const outputFolder = (tech || exportFolder) ? outputRoot : path.join(outputRoot, safe(clientName || customerPrefix));
    // missing / stale FLY reports the script asked FLY to re-run, with what to download
    const actions = [].concat(...briefs.map(b => Array.isArray(b.actions) ? b.actions : (b.actions ? [b.actions] : [])));
    return { success: true, code, briefs, outputFolder, actions };
  });

  // Open a file or folder with its default handler (brief PDF / output folder)
  ipcMain.handle('app-build', async () => ({ started: STARTED_VERSION, current: readToolkitVersion() }));

  ipcMain.handle('open-path', async (event, filePath) => {
    const { shell } = require('electron');
    const error = await shell.openPath(filePath);
    return error ? { success: false, error } : { success: true };
  });

}

// App lifecycle
app.whenReady().then(() => {
  // Windows toast notifications need an AppUserModelID; in dev (npm start) it must be the exe path
  app.setAppUserModelId(app.isPackaged ? 'com.morite.migrationtoolkit' : process.execPath);
  loadJobs();
  registerIPCHandlers();
  createWindow();
  // Jobs still running when the app was last closed: check them shortly after start-up
  ensureJobsTimer();
  if (jobs.some(j => j.state === 'running')) setTimeout(pollJobs, 15 * 1000);
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') {
    app.quit();
  }
});

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) {
    createWindow();
  }
});
