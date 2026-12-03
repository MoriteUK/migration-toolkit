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
function executePowerShellScript(scriptName, args = []) {
  return new Promise((resolve, reject) => {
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
      logFile.write(`\n=== Exit code: ${code} ===\n`);
      logFile.end();
      if (code === 0) {
        resolve({ success: true, output: stdout });
      } else {
        reject({ success: false, error: stderr || stdout, code });
      }
    });

    ps.on('error', (err) => {
      logFile.write(`\n=== Error: ${err.message} ===\n`);
      logFile.end();
      reject({ success: false, error: err.message });
    });
  });
}

// Register IPC Handlers
function registerIPCHandlers() {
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
          if (encryptResult.success && encryptResult.output) {
            mergedConfig.EncSecret = encryptResult.output.trim();
            delete mergedConfig.ClientSecret; // Remove plain text
          }
        } catch (encError) {
          return { success: false, error: 'Failed to encrypt secret: ' + encError.message };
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

  // Generate FLY Executive Brief
  ipcMain.handle('generate-fly-brief', async (event, options) => {
    try {
      const { spawn } = require('child_process');
      const path = require('path');
      const fs = require('fs');

      const {
        clientName,
        workload,
        exportPath,
        internalDomains,
        outputPath,
        generatePdf,
        autoOpen,
        email
      } = options;

      // Validate export path exists
      if (!fs.existsSync(exportPath)) {
        return { success: false, error: 'Export folder not found' };
      }

      // Find the FLY template directory
      // Located at migration-toolkit-main/FLY/Template
      const templatePath = path.join(__dirname, '..', 'FLY', 'Template');
      const flyBriefScript = path.join(templatePath, 'fly-brief.js');

      if (!fs.existsSync(flyBriefScript)) {
        return { success: false, error: `FLY brief script not found at: ${flyBriefScript}` };
      }

      // Build node command arguments
      const args = [
        flyBriefScript,
        '--in', exportPath,
        '--client', clientName
      ];

      if (workload) {
        args.push('--workload', workload);
      }

      if (internalDomains) {
        args.push('--internal', internalDomains);
      }

      if (outputPath && outputPath !== exportPath) {
        args.push('--out', outputPath);
      }

      if (!generatePdf) {
        args.push('--no-pdf');
      }

      console.log('Running FLY brief generation:', 'node', args.join(' '));

      // Run the fly-brief.js script
      return new Promise((resolve, reject) => {
        const nodeProcess = spawn('node', args, {
          cwd: templatePath,
          env: process.env
        });

        let stdout = '';
        let stderr = '';

        nodeProcess.stdout.on('data', (data) => {
          stdout += data.toString();
          console.log('FLY Brief:', data.toString());
        });

        nodeProcess.stderr.on('data', (data) => {
          stderr += data.toString();
          console.error('FLY Brief Error:', data.toString());
        });

        nodeProcess.on('close', async (code) => {
          if (code !== 0) {
            resolve({
              success: false,
              error: stderr || `Process exited with code ${code}`
            });
            return;
          }

          // Extract output paths from stdout
          const htmlMatch = /HTML:\s*(.+?)$/m.exec(stdout);
          const pdfMatch = /PDF:\s*(.+?)$/m.exec(stdout);

          const result = {
            success: true,
            htmlPath: htmlMatch ? htmlMatch[1].trim() : null,
            pdfPath: pdfMatch ? pdfMatch[1].trim() : null
          };

          // Read summary JSON if it exists
          const baseFileName = clientName.replace(/[^\w.-]+/g, '_') +
                              (workload ? '_' + workload : '') +
                              '_Executive_Brief';
          const summaryPath = path.join(outputPath || exportPath, baseFileName + '.summary.json');

          if (fs.existsSync(summaryPath)) {
            try {
              const summaryContent = fs.readFileSync(summaryPath, 'utf8');
              result.summary = JSON.parse(summaryContent);
            } catch (err) {
              console.error('Failed to read summary:', err);
            }
          }

          // Auto-open PDF if requested
          if (autoOpen && result.pdfPath && fs.existsSync(result.pdfPath)) {
            const { shell } = require('electron');
            await shell.openPath(result.pdfPath);
          }

          // Send email if requested
          if (email && result.pdfPath && fs.existsSync(result.pdfPath)) {
            try {
              // Note: Email functionality would require additional setup
              // For now, we'll just indicate that email was requested
              // You would need to integrate with an email service here
              console.log('Email requested but not implemented yet');
              console.log('Email to:', email.to);
              console.log('Subject:', email.subject);
              result.emailSent = false;
              result.emailNote = 'Email functionality requires additional setup';
            } catch (emailErr) {
              console.error('Email error:', emailErr);
              result.emailError = emailErr.message;
            }
          }

          resolve(result);
        });

        nodeProcess.on('error', (err) => {
          reject(new Error(`Failed to start process: ${err.message}`));
        });
      });

    } catch (error) {
      console.error('Generate FLY Brief error:', error);
      return { success: false, error: error.message };
    }
  });

  // Helper to open file or folder
  ipcMain.handle('open-path', async (event, filePath) => {
    try {
      const { shell } = require('electron');
      await shell.openPath(filePath);
      return { success: true };
    } catch (error) {
      return { success: false, error: error.message };
    }
  });

  // Generate FLY Executive Brief from API (auto-download reports)
  ipcMain.handle('generate-fly-brief-from-api', async (event, options) => {
    try {
      const { spawn } = require('child_process');
      const path = require('path');
      const fs = require('fs');

      const {
        customerName,
        outputPath,
        generatePdf,
        autoOpen,
        email
      } = options;

      console.log('Generating FLY briefs from API for:', customerName);
      console.log('Processing all workloads');

      // Find the FLY template directory
      const templatePath = path.join(__dirname, '..', 'FLY', 'Template');
      const invokeFlyScript = path.join(templatePath, 'Invoke-FlyBriefs.ps1');

      if (!fs.existsSync(invokeFlyScript)) {
        return { success: false, error: `FLY script not found at: ${invokeFlyScript}` };
      }

      // Build PowerShell command arguments
      const psArgs = [
        '-NoProfile',
        '-ExecutionPolicy', 'Bypass',
        '-File', invokeFlyScript,
        customerName
      ];

      // Add output path if specified
      if (outputPath) {
        // We'll handle this via config - for now just use default
      }

      console.log('Running Invoke-FlyBriefs.ps1:', psArgs.join(' '));

      // Run the PowerShell script
      return new Promise((resolve, reject) => {
        const psProcess = spawn('pwsh', psArgs, {
          cwd: templatePath,
          env: process.env
        });

        let stdout = '';
        let stderr = '';
        const briefsGenerated = [];

        psProcess.stdout.on('data', (data) => {
          const text = data.toString();
          stdout += text;
          console.log('FLY Brief PS:', text);

          // Send progress to renderer
          if (mainWindow && !mainWindow.isDestroyed()) {
            mainWindow.webContents.send('ps-output', text);
          }
        });

        psProcess.stderr.on('data', (data) => {
          stderr += data.toString();
          console.error('FLY Brief PS Error:', data.toString());
        });

        psProcess.on('close', async (code) => {
          if (code !== 0) {
            resolve({
              success: false,
              error: stderr || `Process exited with code ${code}`
            });
            return;
          }

          // Parse output to find generated files
          // Look for lines like "Project: X - Y Status: OK Folder: C:\path"
          const lines = stdout.split(/\r?\n/);
          const projectRegex = /Project\s+Status\s+Folder/i;
          const dataRegex = /^(.+?)\s+(OK|Failed:.*?)\s+(.+)$/;

          let inResultsTable = false;
          for (const line of lines) {
            if (projectRegex.test(line)) {
              inResultsTable = true;
              continue;
            }

            if (inResultsTable && line.trim()) {
              const match = dataRegex.exec(line.trim());
              if (match) {
                const [, project, status, folder] = match;
                if (status === 'OK' && folder && fs.existsSync(folder)) {
                  // Find the generated files
                  const files = fs.readdirSync(folder);
                  const pdfFile = files.find(f => f.endsWith('_Executive_Brief.pdf'));
                  const htmlFile = files.find(f => f.endsWith('_Executive_Brief.html'));
                  const summaryFile = files.find(f => f.endsWith('_Executive_Brief.summary.json'));

                  if (htmlFile) {
                    const briefInfo = {
                      workload: project.split(' - ').pop() || 'Unknown',
                      htmlPath: path.join(folder, htmlFile),
                      pdfPath: pdfFile ? path.join(folder, pdfFile) : null,
                      folder: folder
                    };

                    // Read summary if available
                    if (summaryFile) {
                      try {
                        const summaryPath = path.join(folder, summaryFile);
                        const summaryContent = fs.readFileSync(summaryPath, 'utf8');
                        briefInfo.summary = JSON.parse(summaryContent);
                      } catch (err) {
                        console.error('Failed to read summary:', err);
                      }
                    }

                    briefsGenerated.push(briefInfo);
                  }
                }
              }
            }
          }

          if (briefsGenerated.length === 0) {
            resolve({
              success: false,
              error: 'No briefs were generated. Check that FLY projects exist for this client.'
            });
            return;
          }

          // Auto-open first PDF if requested
          if (autoOpen && briefsGenerated.length > 0) {
            const firstBrief = briefsGenerated[0];
            if (firstBrief.pdfPath && fs.existsSync(firstBrief.pdfPath)) {
              const { shell } = require('electron');
              await shell.openPath(firstBrief.pdfPath);
            }
          }

          // Email functionality placeholder
          let emailSent = false;
          if (email && briefsGenerated.length > 0) {
            console.log('Email requested but not implemented yet');
            // Email integration would go here
          }

          resolve({
            success: true,
            briefs: briefsGenerated,
            outputFolder: briefsGenerated[0]?.folder ? path.dirname(briefsGenerated[0].folder) : null,
            emailSent
          });
        });

        psProcess.on('error', (err) => {
          reject(new Error(`Failed to start PowerShell: ${err.message}`));
        });
      });

    } catch (error) {
      console.error('Generate FLY Brief from API error:', error);
      return { success: false, error: error.message };
    }
  });
}

// App lifecycle
app.whenReady().then(() => {
  registerIPCHandlers();
  createWindow();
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
