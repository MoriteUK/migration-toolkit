// Migration Toolkit - Preload Script (Bridge between Electron and Renderer)
const { contextBridge, ipcRenderer } = require('electron');

// Expose protected methods to renderer process
contextBridge.exposeInMainWorld('electronAPI', {
  // Launch PowerShell scripts
  launchScript: (scriptName, args = []) => ipcRenderer.invoke('launch-script', scriptName, args),

  // Check for updates
  checkUpdates: () => ipcRenderer.invoke('check-updates'),

  // Get current version
  getVersion: () => ipcRenderer.invoke('get-version'),

  // Config management
  getConfig: () => ipcRenderer.invoke('get-config'),
  saveConfig: (config) => ipcRenderer.invoke('save-config', config),

  // Open logs folder
  openLogs: () => ipcRenderer.invoke('open-logs'),

  // Get real migration data
  getMigrationData: (projectPrefix) => ipcRenderer.invoke('get-migration-data', projectPrefix),

  // Test Fly API connection
  testConnection: () => ipcRenderer.invoke('test-connection'),

  // Open external URL
  openExternal: (url) => ipcRenderer.invoke('open-external', url),

  // Execute PowerShell script with arguments
  executePowerShell: (scriptName, args) => ipcRenderer.invoke('execute-powershell', scriptName, args),

  // Stream PowerShell script output
  streamPowerShell: (scriptName, args) => ipcRenderer.invoke('stream-powershell', scriptName, args),

  // Stop the currently running streamed PowerShell script, if any
  stopPowerShell: () => ipcRenderer.invoke('stop-powershell'),

  // Listen for PowerShell output events
  onPsOutput: (callback) => ipcRenderer.on('ps-output', (event, text) => callback(text)),
  offPsOutput: () => ipcRenderer.removeAllListeners('ps-output'),

  // Open file with default application
  openFile: (filePath) => ipcRenderer.invoke('open-file', filePath),

  // Show native open dialog for file/folder selection
  showOpenDialog: (options) => ipcRenderer.invoke('show-open-dialog', options),
  showSaveDialog: (options) => ipcRenderer.invoke('show-save-dialog', options),

  // AOS tenant details (%LOCALAPPDATA%\FlyMigration\shared-config.json) - used by AOS Setup
  getSharedConfig: () => ipcRenderer.invoke('get-shared-config'),
  saveSharedConfig: (values) => ipcRenderer.invoke('save-shared-config', values),

  // Read VBU CSV file for domain dropdown
  readVbuCsv: (filePath) => ipcRenderer.invoke('read-vbu-csv', filePath),

  // FLY Executive Brief: export FLY reports for a customer and build the briefs (streams on ps-output)
  generateFlyBrief: (options) => ipcRenderer.invoke('generate-fly-brief', options),

  // Open a file or folder with its default handler
  openPath: (filePath) => ipcRenderer.invoke('open-path', filePath),

  // Jobs tracker: start a stage in the background, read/refresh/dismiss tracked jobs
  startStage: (opts) => ipcRenderer.invoke('start-stage', opts),
  getJobs: () => ipcRenderer.invoke('get-jobs'),
  getJobMappings: (opts) => ipcRenderer.invoke('get-job-mappings', opts),
  refreshJobs: () => ipcRenderer.invoke('refresh-jobs'),
  selectJobsCustomer: (prefix) => ipcRenderer.invoke('select-jobs-customer', prefix),
  dismissJob: (id) => ipcRenderer.invoke('dismiss-job', id),
  clearFinishedJobs: () => ipcRenderer.invoke('clear-finished-jobs'),
  onJobsUpdated: (callback) => ipcRenderer.on('jobs-updated', (event, state) => callback(state)),
  onJobsFocus: (callback) => ipcRenderer.on('jobs-focus', () => callback()),
  onStageOutput: (callback) => ipcRenderer.on('stage-output', (event, text) => callback(text)),

  // { started, current } toolkit version of the running main process vs version.json on disk
  appBuild: () => ipcRenderer.invoke('app-build')
});
