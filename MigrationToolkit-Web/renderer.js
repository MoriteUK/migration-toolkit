// Migration Toolkit - Renderer Process (UI Logic)

// Settings > Documentation "Open Runbook" link — kept in sync with the toolkit by hand
// (see VGMigrations/version.json's changelog for the source of truth on what changed).
const RUNBOOK_URL = 'https://claude.ai/code/artifact/48d1fa4f-056b-4443-bf7c-eae3764224e5';

// ---------------------------------------------------------------------------
// File browser helper — opens a native CSV file-open dialog and writes the
// chosen path into the given input element.  Works for any Browse button.
// ---------------------------------------------------------------------------
async function openFileBrowser(inputEl, opts) {
  try {
    const result = await window.electronAPI.showOpenDialog(Object.assign({
      properties: ['openFile'],
      filters: [
        { name: 'CSV Files', extensions: ['csv'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    }, opts || {}));
    if (!result.canceled && result.filePaths.length > 0) {
      inputEl.value = result.filePaths[0];
      inputEl.dispatchEvent(new Event('change', { bubbles: true }));
    }
  } catch (err) {
    console.error('File dialog error:', err);
  }
}

// Event delegation — handles every Browse button that sits inside an
// .input-with-button container (all views, current and future).
// Buttons may carry data-extensions="xlsx" (or other comma-separated exts)
// to override the default CSV filter.
document.addEventListener('click', (e) => {
  const btn = e.target.closest('.input-with-button button');
  if (!btn) return;

  console.log('Browse button clicked:', btn);

  const input = btn.closest('.input-with-button')?.querySelector('input');
  if (!input) {
    console.error('No input found in .input-with-button container');
    return;
  }

  console.log('Found input:', input.id);

  const exts = btn.dataset.extensions;
  console.log('Extensions:', exts);

  if (btn.dataset.folder) {
    console.log('Opening folder browser');
    window.electronAPI.showOpenDialog({ properties: ['openDirectory'] }).then(result => {
      if (!result.canceled && result.filePaths.length > 0) {
        input.value = result.filePaths[0];
        input.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }).catch(err => console.error('Folder dialog error:', err));
    return; // Don't fall through to file browser
  }

  if (exts) {
    const extList = exts.split(',').map(s => s.trim());
    console.log('Opening file browser with extensions:', extList);
    openFileBrowser(input, {
      filters: [
        { name: extList.map(x => x.toUpperCase()).join('/') + ' Files', extensions: extList },
        { name: 'All Files', extensions: ['*'] }
      ]
    });
    return; // Don't fall through to default
  }

  console.log('Opening file browser with default CSV filter');
  openFileBrowser(input);
});

// ---------------------------------------------------------------------------
// Global Stop button — one floating control shared by every streaming script
// panel, so any run (Rename Domain, Retire Devices, Discovery, etc.) can be
// cancelled mid-run if the wrong details were entered. Only one streamed
// script ever runs at a time (they all share the single 'ps-output' channel),
// so a single global button/handler covers every screen without needing a
// Stop button wired into each individual view.
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// Stale-process guard. Reloading the window picks up new screen code, but the app's main process
// keeps running the main.js it started with until the app is fully closed. Old main.js + new screens
// silently does the wrong thing (e.g. builds the executive brief when the TechTeam report was asked
// for), so compare the version the main process started with against version.json on disk.
// ---------------------------------------------------------------------------
async function ensureCurrentBuild() {
  let stale = false, detail = '';
  try {
    const b = await window.electronAPI.appBuild();
    stale = !!(b && b.started && b.current && b.started !== b.current);
    detail = stale ? ` (running ${b.started}, installed ${b.current})` : '';
  } catch { stale = true; }   // main process predates this check
  let bar = document.getElementById('staleBuildBanner');
  if (stale && !bar) {
    bar = document.createElement('div');
    bar.id = 'staleBuildBanner';
    bar.style.cssText = 'position:sticky;top:0;z-index:3000;background:#b3261e;color:#fff;padding:10px 16px;font-weight:600;text-align:center';
    bar.textContent = `The Migration Toolkit has been updated${detail}. Close the app completely and reopen it before running anything - until then some screens run old code.`;
    document.body.prepend(bar);
  }
  return !stale;
}
document.addEventListener('DOMContentLoaded', () => { ensureCurrentBuild(); });

// Each customer's folder of FLY reports downloaded from the portal. Set on the TechTeam screen and reused
// by the Executive Brief so both reports use the same full-detail downloads.
const flyReportsFolderKey = (prefix) => 'flyReportsFolder:' + String(prefix || '').trim().toLowerCase();
const getFlyReportsFolder = (prefix) => (prefix ? localStorage.getItem(flyReportsFolderKey(prefix)) || '' : '');
function setFlyReportsFolder(prefix, folder) { if (!prefix) return; if (folder) localStorage.setItem(flyReportsFolderKey(prefix), folder); else localStorage.removeItem(flyReportsFolderKey(prefix)); }

// "Action needed" box: missing / stale (> 7 days) FLY reports the script asked FLY to re-run, and what to download
function showFlyReportActions(afterEl, actions, id) {
  const old = document.getElementById(id); if (old) old.remove();
  if (!actions || !actions.length || !afterEl) return;
  const box = document.createElement('div');
  box.id = id;
  box.style.cssText = 'margin:12px 0;padding:12px 14px;border-radius:6px;background:#fbf0d9;border:1px solid #efd39c;color:#5c3d00;font-size:13px;line-height:1.5';
  box.innerHTML = '<b>Action needed - FLY reports to download (' + actions.length + ')</b><ul style="margin:6px 0 0 18px;padding:0">' +
    actions.map(a => '<li>' + String(a).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])) + '</li>').join('') + '</ul>' +
    '<div style="margin-top:6px;opacity:.8">Reports older than 7 days are re-run in FLY automatically. Download the fresh ones from the FLY portal Download Center, unzip them into the folder above, and generate again.</div>';
  afterEl.parentNode.insertBefore(box, afterEl.nextSibling);
}

async function runStreamingScript(scriptName, args) {
  const stopBtn = document.getElementById('globalStopBtn');
  if (stopBtn) { stopBtn.disabled = false; stopBtn.textContent = '■ Stop Script'; stopBtn.style.display = 'inline-flex'; }
  try {
    return await window.electronAPI.streamPowerShell(scriptName, args);
  } finally {
    if (stopBtn) stopBtn.style.display = 'none';
  }
}

document.addEventListener('DOMContentLoaded', () => {
  const stopBtn = document.getElementById('globalStopBtn');
  if (!stopBtn) return;
  stopBtn.addEventListener('click', async () => {
    stopBtn.disabled = true;
    stopBtn.textContent = 'Stopping…';
    try {
      const result = await window.electronAPI.stopPowerShell();
      if (!result.success) console.error('Stop script failed:', result.error);
    } catch (err) {
      console.error('Stop script error:', err);
    }
  });
});

console.log('=== RENDERER.JS LOADING ===');
console.log('Document ready state:', document.readyState);

// Wait for DOM to load
document.addEventListener('DOMContentLoaded', async () => {
  console.log('=== DOMCONTENTLOADED EVENT FIRED ===');
  console.log('Migration Toolkit loaded');
  console.log('electronAPI available:', !!window.electronAPI);


  if (!window.electronAPI) {
    console.error('FATAL: electronAPI not available! Preload script may not be working.');
    document.body.innerHTML = '<div style="padding:40px;text-align:center;color:red;"><h1>Error</h1><p>electronAPI not loaded. Check console for details.</p></div>';
    return;
  }

  // Get version and check for updates on startup
  await loadVersion();
  await checkForUpdates();

  // Tile click handlers
  const tiles = document.querySelectorAll('.tile');
  console.log('Attaching click handlers to', tiles.length, 'tiles');

  tiles.forEach((tile, index) => {
    const scriptName = tile.getAttribute('data-script');
    console.log(`  Tile ${index}: ${scriptName}`);

    tile.addEventListener('click', async (event) => {
      console.log('!!! TILE CLICKED !!!', scriptName);
      if (scriptName) {
        await launchScript(scriptName, tile);
      }
    });

    // Verify listener was attached
    console.log(`  ✓ Click handler attached to tile ${index}`);
  });

  console.log('All click handlers attached');

  // Sidebar navigation - regular items
  const sidebarItems = document.querySelectorAll('.sidebar-item:not(.sidebar-item-expandable)');
  sidebarItems.forEach((item) => {
    item.addEventListener('click', (event) => {
      const view = item.getAttribute('data-view');

      // Update active state
      sidebarItems.forEach(i => i.classList.remove('active'));
      document.querySelectorAll('.sidebar-subitem').forEach(i => i.classList.remove('active'));
      item.classList.add('active');

      // Switch views
      if (view) {
        switchView(view);
      }
    });
  });

  // Sidebar navigation - expandable items
  const expandableItems = document.querySelectorAll('.sidebar-item-expandable');
  expandableItems.forEach((item) => {
    item.addEventListener('click', (event) => {
      const menuId = item.getAttribute('data-menu');
      const submenu = document.getElementById(`submenu-${menuId}`);

      // Toggle this menu
      const isExpanded = item.classList.contains('expanded');

      // Close all other menus
      expandableItems.forEach(i => {
        if (i !== item) {
          i.classList.remove('expanded');
        }
      });
      document.querySelectorAll('.sidebar-submenu').forEach(s => {
        if (s !== submenu) {
          s.classList.remove('expanded');
        }
      });

      // Toggle current menu
      if (isExpanded) {
        item.classList.remove('expanded');
        submenu.classList.remove('expanded');
      } else {
        item.classList.add('expanded');
        submenu.classList.add('expanded');
      }
    });
  });

  // Sidebar navigation - sub-items
  const sidebarSubitems = document.querySelectorAll('.sidebar-subitem');
  sidebarSubitems.forEach((subitem) => {
    subitem.addEventListener('click', async (event) => {
      event.stopPropagation();
      const view = subitem.getAttribute('data-view');
      const script = subitem.getAttribute('data-script');

      // Update active state
      sidebarItems.forEach(i => i.classList.remove('active'));
      sidebarSubitems.forEach(i => i.classList.remove('active'));
      subitem.classList.add('active');

      // Launch script or switch view
      if (script) {
        await launchScript(script, subitem);
      } else if (view) {
        switchView(view);
      }
    });
  });

  // Launch buttons in views - any button with data-script attribute
  const launchButtons = document.querySelectorAll('button[data-script]');
  launchButtons.forEach((button) => {
    button.addEventListener('click', async () => {
      const scriptName = button.getAttribute('data-script');
      if (scriptName) {
        await launchScript(scriptName, button);
      }
    });
  });

  // Discovery form - domain mode toggle
  const domainModeRadios = document.querySelectorAll('input[name="domainMode"]');
  domainModeRadios.forEach(radio => {
    radio.addEventListener('change', (e) => {
      const singleSection = document.getElementById('singleDomainSection');
      const multipleSection = document.getElementById('multipleDomainSection');

      if (e.target.value === 'single') {
        singleSection.classList.remove('hidden');
        multipleSection.classList.add('hidden');
      } else {
        singleSection.classList.add('hidden');
        multipleSection.classList.remove('hidden');
      }
    });
  });

  // Discovery domain combobox
  (function initDomainCombobox() {
    const input  = document.getElementById('discoveryDomain');
    const btn    = document.getElementById('domainDropdownBtn');
    const panel  = document.getElementById('domainDropdownPanel');
    const list   = document.getElementById('domainDropdownList');
    if (!input || !btn || !panel || !list) return;

    let highlightedIndex = -1;

    function selectDomain(domain) {
      input.value = domain;
      const vbuInput = document.getElementById('discoveryVbuId');
      if (vbuInput) vbuInput.value = _vbuMap[domain.toLowerCase()] || '';
      closePanel();
    }

    function getVisibleItems() {
      return Array.from(list.querySelectorAll('.domain-dropdown-item'));
    }

    function setHighlight(index) {
      const items = getVisibleItems();
      items.forEach(el => el.classList.remove('highlighted'));
      if (index >= 0 && index < items.length) {
        items[index].classList.add('highlighted');
        items[index].scrollIntoView({ block: 'nearest' });
      }
      highlightedIndex = index;
    }

    function renderItems(filter) {
      highlightedIndex = -1;
      const q = (filter || '').toLowerCase();
      const rows = _vbuRows.filter(r => !q || r.domain.includes(q) || (r.vbuName && r.vbuName.toLowerCase().includes(q)));
      if (rows.length === 0) {
        list.innerHTML = `<div class="domain-dropdown-empty">No matches</div>`;
      } else {
        list.innerHTML = rows.map(r =>
          `<div class="domain-dropdown-item" data-domain="${r.domain}">
            <span class="di-domain">${r.domain}</span>
            ${r.vbuName ? `<span class="di-vbu">${r.vbuName}</span>` : ''}
          </div>`
        ).join('');
        list.querySelectorAll('.domain-dropdown-item').forEach(el => {
          el.addEventListener('mousedown', e => { e.preventDefault(); selectDomain(el.dataset.domain); });
        });
      }
    }

    function openPanel() {
      // Don't show panel if no data is loaded — just let user type freely
      if (_vbuRows.length === 0) { closePanel(); return; }
      renderItems(input.value);
      panel.classList.remove('hidden');
    }

    function closePanel() {
      panel.classList.add('hidden');
      highlightedIndex = -1;
    }

    btn.addEventListener('click', () => {
      if (_vbuRows.length === 0) { input.focus(); return; }
      if (panel.classList.contains('hidden')) { input.focus(); openPanel(); } else { closePanel(); }
    });

    input.addEventListener('input', () => { openPanel(); });
    input.addEventListener('focus', () => { openPanel(); });
    input.addEventListener('blur', () => {
      setTimeout(() => {
        closePanel();
        // auto-fill VBU if exact match
        const domain = input.value.trim().toLowerCase();
        const vbuInput = document.getElementById('discoveryVbuId');
        if (vbuInput && _vbuMap[domain] !== undefined) vbuInput.value = _vbuMap[domain];
      }, 150);
    });

    input.addEventListener('keydown', e => {
      if (panel.classList.contains('hidden')) return;
      const items = getVisibleItems();
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        setHighlight(Math.min(highlightedIndex + 1, items.length - 1));
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        setHighlight(Math.max(highlightedIndex - 1, 0));
      } else if (e.key === 'Enter' && highlightedIndex >= 0) {
        e.preventDefault();
        selectDomain(items[highlightedIndex].dataset.domain);
      } else if (e.key === 'Escape') {
        closePanel();
      }
    });

    document.addEventListener('click', e => {
      if (!input.contains(e.target) && !btn.contains(e.target) && !panel.contains(e.target)) closePanel();
    });
  })();

  // FLY Brief customer combobox - initialize once. Customers come from Settings (config.Customers);
  // FLY projects are named "{Prefix} - {Workload}", so the Prefix is what the brief script matches on.
  (function initFlyBriefCustomerCombobox() {
    const input  = document.getElementById('flyBriefCustomer');
    const btn    = document.getElementById('flyBriefCustomerBtn');
    const panel  = document.getElementById('flyBriefCustomerPanel');
    const list   = document.getElementById('flyBriefCustomerList');
    if (!input || !btn || !panel || !list) return;

    const esc = (s) => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    let customers = [];   // [{ Prefix, AccountName, Domain }]

    function selectCustomer(prefix) {
      input.value = prefix;
      closePanel();
      input.dispatchEvent(new Event('change'));   // lets the reports-folder note update
    }

    function renderItems(filter) {
      const q = (filter || '').toLowerCase();
      const filtered = customers.filter(c => !q || c.Prefix.toLowerCase().includes(q));
      if (filtered.length === 0) {
        list.innerHTML = '<div class="domain-dropdown-empty">No matches</div>';
        return;
      }
      list.innerHTML = filtered.map(c =>
        `<div class="domain-dropdown-item" data-customer="${esc(c.Prefix)}">
          <span class="di-domain">${esc(c.Prefix)}</span>
        </div>`
      ).join('');
      list.querySelectorAll('.domain-dropdown-item').forEach(el => {
        el.addEventListener('mousedown', e => { e.preventDefault(); selectCustomer(el.dataset.customer); });
      });
    }

    function openPanel() {
      if (customers.length === 0) { closePanel(); return; }
      renderItems(input.value);
      panel.classList.remove('hidden');
    }
    function closePanel() { panel.classList.add('hidden'); }

    btn.addEventListener('click', () => {
      input.focus();
      if (panel.classList.contains('hidden')) openPanel(); else closePanel();
    });
    input.addEventListener('input', openPanel);
    input.addEventListener('focus', openPanel);
    input.addEventListener('blur', () => setTimeout(closePanel, 150));
    input.addEventListener('change', () => {
      const c = customers.find(x => x.Prefix.toLowerCase() === input.value.trim().toLowerCase());
      if (c) selectCustomer(c.Prefix);
    });

    // Called from switchView when the Reports → FLY Executive Brief view opens
    window._loadFlyBriefCustomerNames = async function () {
      try {
        const cfgResult = await window.electronAPI.getConfig();
        const seen = new Set();
        customers = (cfgResult?.config?.Customers || [])
          .filter(c => c.Prefix && !seen.has(c.Prefix) && seen.add(c.Prefix))
          .sort((a, b) => a.Prefix.localeCompare(b.Prefix));
      } catch (err) {
        console.error('Failed to load FLY Brief customers:', err);
        customers = [];
      }
    };
  })();

  // Discovery - Start button
  const startDiscoveryBtn = document.getElementById('startDiscoveryBtn');
  if (startDiscoveryBtn) {
    startDiscoveryBtn.addEventListener('click', async () => {
      const domainMode = document.querySelector('input[name="domainMode"]:checked')?.value || 'single';
      const vbuId = document.getElementById('discoveryVbuId').value.trim();
      const skipPP = document.getElementById('skipPowerPlatform').checked;
      const hybrid = document.getElementById('discoveryHybrid')?.checked ?? false;
      const continueOnError = document.getElementById('continueOnError').checked;
      const outputFolder = document.getElementById('outputFolder').value.trim() || 'E:\\Work\\Jolera\\Volaris\\Discovery';

      let domainsToRun = [];
      if (domainMode === 'single') {
        const domain = document.getElementById('discoveryDomain').value.trim();
        if (!domain) { alert('Please enter a domain name'); return; }
        domainsToRun = [domain];
      } else {
        domainsToRun = (document.getElementById('discoveryDomains').value || '')
          .split('\n').map(d => d.trim().toLowerCase()).filter(d => d && !d.startsWith('#') && d.includes('.'));
        if (domainsToRun.length === 0) { alert('Please enter at least one domain name'); return; }
      }

      // Show log section
      const logSection = document.getElementById('discoveryLog');
      const logOutput = document.getElementById('discoveryLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = `Starting discovery for: ${domainsToRun.join(', ')}\n`;
      if (vbuId) logOutput.textContent += `VBU ID: ${vbuId}\n`;
      logOutput.textContent += `Options: SkipPP=${skipPP}, Hybrid=${hybrid}, IncludeMembers=true\n`;
      logOutput.textContent += `Output: ${outputFolder}\n\n`;

      startDiscoveryBtn.disabled = true;
      startDiscoveryBtn.textContent = 'Running…';

      // search-domain.ps1 (VGMigrations root, restored from _Legacy/) streams its own output
      // directly - one run per domain, in this same panel, same pattern as every other
      // streamed script below. The same -BusinessUnitId value is used for every domain in a
      // multi-domain batch (search-domain.ps1 has no per-domain lookup of its own).
      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });

      try {
        let lastResult;
        for (const domain of domainsToRun) {
          if (domainsToRun.length > 1) logOutput.textContent += `\n=== ${domain} ===\n`;
          // Group members (DLs + M365 Groups) are always collected from the UI - no option to skip.
          const args = ['-Domain', domain, '-OutputPath', outputFolder, '-IncludeMembers'];
          if (vbuId) args.push('-BusinessUnitId', vbuId);
          if (skipPP) args.push('-SkipPowerPlatform');
          if (hybrid) args.push('-Hybrid');
          lastResult = await runStreamingScript('search-domain.ps1', args);
          if (!lastResult?.success && !continueOnError) break;
        }
        logOutput.textContent += lastResult?.success ? '\n✓ Discovery complete\n' : `\n✗ Failed (exit ${lastResult?.code})\n`;
      } catch (err) {
        logOutput.textContent += `\n✗ Error: ${err.message}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        startDiscoveryBtn.disabled = false;
        startDiscoveryBtn.textContent = 'Start Discovery';
      }
    });
  }

  // Domain Readiness - Run button
  const runDomainReadinessBtn = document.getElementById('runDomainReadinessBtn');
  if (runDomainReadinessBtn) {
    runDomainReadinessBtn.addEventListener('click', async () => {
      const logSection = document.getElementById('domainReadinessLog');
      const logOutput = document.getElementById('domainReadinessLogOutput');
      const processAll = document.getElementById('domainProcessAll').checked;

      logSection.classList.remove('hidden');
      logOutput.textContent = 'Starting Domain Readiness Check...\n\n';

      runDomainReadinessBtn.disabled = true;
      runDomainReadinessBtn.textContent = 'Running...';

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });

      try {
        const tenantIDsPath = document.getElementById('domainTenantIDsPath').value.trim();
        // Script falls back to Settings > Discovery > Tenant IDs Xlsx Path when omitted.
        const args = [];
        if (tenantIDsPath) {
          args.push('-TenantIDsPath', tenantIDsPath);
        }
        if (processAll) {
          args.push('-ProcessAll');
        }

        const result = await runStreamingScript('Check-DomainMigrationReadiness.ps1', args);
        logOutput.textContent += result?.success ? '\n✓ Domain Readiness Check complete\n' : `\n✗ Failed (exit ${result?.code})\n`;
      } catch (err) {
        logOutput.textContent += `\n✗ Error: ${err.message}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        runDomainReadinessBtn.disabled = false;
        runDomainReadinessBtn.textContent = '🚀 Run Domain Readiness Check';
      }
    });

    // Browse button for Tenant IDs file
    const browseDomainTenantIDsBtn = document.getElementById('browseDomainTenantIDs');
    if (browseDomainTenantIDsBtn) {
      browseDomainTenantIDsBtn.addEventListener('click', async () => {
        const result = await window.electronAPI.showOpenDialog({
          title: 'Select Tenant IDs Excel File',
          filters: [{ name: 'Excel Files', extensions: ['xlsx', 'xls'] }],
          properties: ['openFile']
        });
        if (result && !result.canceled && result.filePaths.length > 0) {
          document.getElementById('domainTenantIDsPath').value = result.filePaths[0];
        }
      });
    }
  }

  // Option launch button click handlers
  const launchBtns = document.querySelectorAll('.option-launch-btn');
  launchBtns.forEach(btn => {
    btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      const optionItem = btn.closest('.option-item');
      const scriptName = optionItem.getAttribute('data-script');
      if (scriptName) {
        await launchScript(scriptName, btn);
      }
    });
  });

  // Logs button
  document.getElementById('logsBtn').addEventListener('click', async () => {
    try {
      const result = await window.electronAPI.openLogs();
      if (!result.success) {
        alert('Failed to open logs folder: ' + result.error);
      }
    } catch (error) {
      console.error('Error opening logs:', error);
      alert('Error opening logs folder: ' + error.message);
    }
  });

  // Settings button
  document.getElementById('settingsBtn').addEventListener('click', async () => {
    await openSettings();
  });

  // Settings tab switching
  const settingsTabs = document.querySelectorAll('.settings-tab');
  settingsTabs.forEach(tab => {
    tab.addEventListener('click', () => {
      const tabName = tab.getAttribute('data-tab');

      // Update active tab
      settingsTabs.forEach(t => t.classList.remove('settings-tab-active'));
      tab.classList.add('settings-tab-active');

      // Update active content
      document.querySelectorAll('.settings-tab-content').forEach(content => {
        content.classList.remove('settings-tab-content-active');
        content.classList.add('hidden');
      });

      const activeContent = document.getElementById(tabName + 'Tab');
      if (activeContent) {
        activeContent.classList.add('settings-tab-content-active');
        activeContent.classList.remove('hidden');
      }
    });
  });

  // Auto-populate domain and SPO from account name (e.g. admin@contoso.onmicrosoft.com → contoso)
  function autoFillCustomerRow(accountInput) {
    const row = accountInput.closest('tr');
    if (!row) return;
    const domainInput = row.querySelector('.customer-domain');
    const spoInput    = row.querySelector('.customer-spo');
    if (!domainInput || !spoInput) return;

    const m = accountInput.value.trim().match(/@([^@]+)\.onmicrosoft\.com$/i);
    if (!m) return;
    const tenant = m[1];

    if (!domainInput.value.trim()) domainInput.value = tenant;
    if (!spoInput.value.trim())    spoInput.value    = `https://${tenant}-admin.sharepoint.com`;
  }

  document.getElementById('customerTableBody')?.addEventListener('input', (e) => {
    if (e.target.classList.contains('customer-account')) autoFillCustomerRow(e.target);
  });

  // Add customer row (each row has its own Delete button, see addCustomerRow)
  document.getElementById('addCustomerBtn')?.addEventListener('click', () => {
    addCustomerRow().querySelector('.customer-prefix').focus();
  });

  // Close button
  document.getElementById('closeBtn').addEventListener('click', () => {
    window.close();
  });

  // Settings dialog buttons
  document.getElementById('cancelSettingsBtn').addEventListener('click', closeSettings);
  document.getElementById('saveSettingsBtn').addEventListener('click', saveSettings);
  document.getElementById('testConnectionBtn').addEventListener('click', testConnection);
  document.getElementById('checkUpdatesBtn').addEventListener('click', manualCheckUpdates);
  document.getElementById('settingsAosSignInBtn').addEventListener('click', settingsAosSignIn);
  document.getElementById('openRunbookBtn').addEventListener('click', () => {
    window.electronAPI.openExternal(RUNBOOK_URL);
  });

  // Skip rename operations checkbox handler
  const skipRenameCheckbox = document.getElementById('skipRenameOperations');
  const renameObjectsGroup = document.getElementById('renameObjectsGroup');
  const removeSectionCheckboxes = document.querySelectorAll('.remove-section:not(#removeDomainFromTenant)');

  if (skipRenameCheckbox && renameObjectsGroup) {
    skipRenameCheckbox.addEventListener('change', () => {
      if (skipRenameCheckbox.checked) {
        // Disable and uncheck all rename checkboxes
        removeSectionCheckboxes.forEach(cb => {
          cb.checked = false;
          cb.disabled = true;
        });
        renameObjectsGroup.style.opacity = '0.5';
        renameObjectsGroup.style.pointerEvents = 'none';
      } else {
        // Re-enable all rename checkboxes and check them by default
        removeSectionCheckboxes.forEach(cb => {
          cb.checked = true;
          cb.disabled = false;
        });
        renameObjectsGroup.style.opacity = '1';
        renameObjectsGroup.style.pointerEvents = 'auto';
      }
    });
  }

  // Install update button
  document.getElementById('installUpdateBtn').addEventListener('click', installUpdate);

  // Close dialog on overlay click
  document.getElementById('settingsDialog').addEventListener('click', (e) => {
    if (e.target.classList.contains('dialog-overlay')) {
      closeSettings();
    }
  });

  // Monitor functionality
  let monitorTimer = null;
  let lastMonitorData = null;
  const monitorRefreshBtn = document.getElementById('monitorRefreshBtn');
  const monitorAutoRefresh = document.getElementById('monitorAutoRefresh');
  const monitorInterval = document.getElementById('monitorInterval');
  const monitorProject = document.getElementById('monitorProject');
  const monitorStatus = document.getElementById('monitorStatus');
  const monitorTableBody = document.getElementById('monitorTableBody');
  const monitorConnection = document.getElementById('monitorConnection');
  let _cachedPortalUrl = null;

  if (monitorRefreshBtn) {
    monitorRefreshBtn.addEventListener('click', async () => {
      await refreshMonitor();
    });
  }

  if (monitorAutoRefresh) {
    monitorAutoRefresh.addEventListener('change', () => {
      if (monitorAutoRefresh.checked) {
        startMonitorTimer();
      } else {
        stopMonitorTimer();
      }
    });
  }

  async function refreshMonitor() {
    const project = monitorProject.value.trim();
    if (!project) {
      monitorStatus.textContent = 'Please enter a project prefix';
      return;
    }

    monitorStatus.textContent = 'Refreshing...';
    monitorTableBody.innerHTML = '<tr class="monitor-empty-row"><td colspan="8">Loading project data...</td></tr>';
    updateConnectionStatus('checking');

    try {
      // Get real migration data from API
      const result = await window.electronAPI.getMigrationData(project);
      const now = new Date().toLocaleTimeString();

      if (result.success && result.data) {
        const data = result.data;
        lastMonitorData = data;
        monitorTableBody.innerHTML = '';

        // Display each workload
        const workloads = data.Workloads || {};
        if (Object.keys(workloads).length === 0) {
          monitorTableBody.innerHTML = '<tr class="monitor-empty-row"><td colspan="8">No workload data found for this project</td></tr>';
          monitorStatus.textContent = 'No data available';
          updateConnectionStatus('failed');
          return;
        }

        Object.keys(workloads).forEach(workloadName => {
          const wl = workloads[workloadName];
          const total = wl.Total || 0;
          const complete = wl.Completed || 0;
          const failed = wl.Failed || 0;
          const inProgress = wl.InProgress || 0;
          const notStarted = wl.NotStarted || 0;
          const warnings = wl.Warnings || 0;

          const row = document.createElement('tr');
          const projectFound = wl.ProjectFound !== false;
          row.style.cursor = 'pointer';
          row.title = projectFound ? 'Click to open in Fly portal' : 'Project not yet created';

          // Apply row styling based on status
          if (!projectFound) {
            row.style.opacity = '0.45';
          } else if (failed > 0) {
            row.classList.add('monitor-row-failed');
          } else if (warnings > 0) {
            row.classList.add('monitor-row-warning');
          } else if (complete === total && total > 0) {
            row.classList.add('monitor-row-success');
          }

          row.innerHTML = `
            <td>${project} - ${workloadName}</td>
            <td>${total}</td>
            <td>${notStarted}</td>
            <td>${inProgress}</td>
            <td>${complete}</td>
            <td>${warnings}</td>
            <td>${failed}</td>
            <td>${now}</td>
          `;

          row.addEventListener('click', async () => {
            if (!projectFound) return;
            if (_cachedPortalUrl === null) {
              try {
                const cfg = await window.electronAPI.getConfig();
                _cachedPortalUrl = (cfg.success && cfg.config?.PortalUrl) ? cfg.config.PortalUrl : '';
              } catch (_) { _cachedPortalUrl = ''; }
            }
            if (!_cachedPortalUrl) return;
            const wlPaths = {
              Exchange: 'exchange', SharePoint: 'sharepoint', OneDrive: 'onedrive',
              Teams: 'teams', TeamChat: 'teamchat', Groups: 'm365group'
            };
            const origin = _cachedPortalUrl.replace(/#.*$/, '').replace(/\/$/, '');
            const projectId = wl.ProjectId;
            const flyUrl = projectId
              ? `${origin}/#/project/${projectId}/mappings`
              : origin;
            await window.electronAPI.openExternal(flyUrl);
          });
          monitorTableBody.appendChild(row);
        });

        monitorStatus.textContent = `Last refresh: ${now} — click a row to open in Fly`;
        updateConnectionStatus('connected');
      } else {
        monitorTableBody.innerHTML = '<tr class="monitor-empty-row"><td colspan="8">Failed to load data - check console for details</td></tr>';
        monitorStatus.textContent = `Error: ${result.error || 'Unknown error'}`;
        updateConnectionStatus('failed');
        console.error('Monitor refresh error:', result);
      }
    } catch (error) {
      monitorTableBody.innerHTML = '<tr class="monitor-empty-row"><td colspan="8">Error loading data</td></tr>';
      monitorStatus.textContent = `Error: ${error.message}`;
      updateConnectionStatus('failed');
      console.error('Monitor refresh exception:', error);
    }
  }

  // ── Monitor detail modal ──────────────────────────────────────────────────
  const monitorDetailOverlay = document.getElementById('monitorDetailOverlay');
  const monitorDetailTitle   = document.getElementById('monitorDetailTitle');
  const monitorDetailBody    = document.getElementById('monitorDetailBody');
  const monitorDetailClose   = document.getElementById('monitorDetailClose');

  if (monitorDetailClose) {
    monitorDetailClose.addEventListener('click', () => monitorDetailOverlay.classList.add('hidden'));
  }
  if (monitorDetailOverlay) {
    monitorDetailOverlay.addEventListener('click', (e) => {
      if (e.target === monitorDetailOverlay) monitorDetailOverlay.classList.add('hidden');
    });
  }

  function showMonitorDetail(workloadName, data) {
    if (!data || !monitorDetailOverlay) return;

    monitorDetailTitle.textContent = `${monitorProject.value.trim()} — ${workloadName}`;

    const failed    = (data.FailedItems    || []).filter(i => i.Workload === workloadName);
    const warnings  = (data.WarningItems   || []).filter(i => i.Workload === workloadName);
    const inProg    = (data.InProgressItems|| []).filter(i => i.Workload === workloadName);
    const completed = (data.CompletedItems || []).filter(i => i.Workload === workloadName);

    // Store items by index so expand click handlers can look them up
    window._monitorItems = [...failed, ...warnings, ...inProg, ...completed];

    // Columns whose values we skip when hunting for error text (source/dest/status noise)
    const _noiseCol = /^(source|target|destination|.*principal.*name|upn|stage.?status|job.?progress|workload|project|status|state)$/i;

    // Finds the most meaningful error text for an item.
    // Strategy: captured Exception field → error-named AllFields key → longest AllFields value (≥60 chars) → Error/Warning fallback
    function findErrorText(item) {
      if (item.Exception && item.Exception.trim()) return item.Exception.trim();

      const af = item.AllFields || {};
      let bestNamed = '';   // longest value from a key matching error/exception/fail/reason/message/detail
      let longestVal = '';  // longest value overall (real error messages are much longer than status codes/emails)

      for (const [k, v] of Object.entries(af)) {
        if (_noiseCol.test(k)) continue;
        const s = String(v).trim();
        if (!s || s === '0' || s === '-') continue;
        if (/error|exception|fail|reason|message|detail/i.test(k) && s.length > bestNamed.length) bestNamed = s;
        if (s.length >= 60 && s.length > longestVal.length) longestVal = s;
      }

      return bestNamed || longestVal || item.Error || item.Warning || '';
    }

    // Returns summary text for the collapsed row (first line, truncated)
    function bestErrorSummary(item) {
      const full = findErrorText(item);
      if (!full) return item.Status || '';
      const firstLine = full.split(/\r?\n/)[0].trim();
      return firstLine.length > 160 ? firstLine.substring(0, 157) + '…' : firstLine;
    }

    // Builds the inline expanded detail — status info + Fly link
    function buildInlineDetail(item, flyUrl) {
      const isFailed = item.Status === 'Failed';
      const color = isFailed ? '#dc2626' : '#d97706';
      const errCount = item.ErrorCount > 0 ? ` (${item.ErrorCount} item${item.ErrorCount !== 1 ? 's' : ''} affected)` : '';
      const msg = isFailed
        ? `Migration failed${errCount} — open in Fly portal for full error details`
        : `Completed with exceptions${errCount} — open in Fly portal for details`;

      const msgHtml = flyUrl
        ? `<span style="font-size:12px;color:${color};flex:1;">${msg}</span>`
        : `<span style="font-size:12px;color:#6b7280;flex:1;">Error details only available in the Fly portal.</span>`;

      const flyLinkHtml = flyUrl
        ? `<a class="detail-fly-link" href="#" style="font-size:12px;font-weight:600;color:#2563eb;text-decoration:underline;white-space:nowrap;flex-shrink:0;padding-top:1px;">↗ Open in Fly</a>`
        : '';

      return `<div style="padding:7px 14px 9px 32px;background:#f9fafb;border-bottom:2px solid #e5e7eb;display:flex;gap:14px;align-items:flex-start;">
        ${msgHtml}
        ${flyLinkHtml}
      </div>`;
    }

    function section(title, color, items, renderRow) {
      if (!items.length) return '';
      const rows = items.map(renderRow).join('');
      return `
        <h3 style="margin:16px 0 8px; font-size:13px; font-weight:600; color:${color};">${title} (${items.length})</h3>
        <table style="width:100%; border-collapse:collapse; font-size:12px;">
          <tbody>${rows}</tbody>
        </table>`;
    }

    const tdStyle = 'padding:5px 8px; border-bottom:1px solid #f0f0f0; word-break:break-all;';

    const html = [
      section('Failed', '#dc2626', failed, i => {
        const idx = window._monitorItems.indexOf(i);
        const summary = bestErrorSummary(i);
        return `<tr class="monitor-item-row" data-item-idx="${idx}" style="cursor:pointer;" title="Open in Fly portal">
          <td style="${tdStyle} width:38%">${i.Name}</td>
          <td style="${tdStyle} color:#dc2626;">${summary}</td></tr>`;
      }),
      section('Warnings', '#d97706', warnings, i => {
        const idx = window._monitorItems.indexOf(i);
        const summary = bestErrorSummary(i);
        return `<tr class="monitor-item-row" data-item-idx="${idx}" style="cursor:pointer;" title="Open in Fly portal">
          <td style="${tdStyle} width:38%">${i.Name}</td>
          <td style="${tdStyle} color:#d97706;">${summary || i.Warning || i.Status}</td></tr>`;
      }),
      section('In Progress', '#2563eb', inProg, i =>
        `<tr style="cursor:default;"><td style="${tdStyle} width:38%">${i.Name}</td><td style="${tdStyle} color:#2563eb">${i.Status}</td><td style="${tdStyle} color:#9ca3af;font-size:11px;">currently running</td></tr>`),
      section('Recently Completed', '#16a34a', completed, i =>
        `<tr><td style="${tdStyle} width:38%">${i.Name}</td><td style="${tdStyle} color:#16a34a">${i.Status}</td></tr>`)
    ].join('');

    monitorDetailBody.innerHTML = html ||
      '<p style="color:#6b7280; font-size:13px;">No detail items available for this workload.</p>';

    const workloadPaths = {
      Exchange: 'exchange', SharePoint: 'sharepoint', OneDrive: 'onedrive',
      Teams: 'teams', TeamChat: 'teamchat', Groups: 'm365group'
    };

    monitorDetailBody.querySelectorAll('.monitor-item-row').forEach(row => {
      row.addEventListener('mouseenter', () => { row.style.backgroundColor = '#f9fafb'; });
      row.addEventListener('mouseleave', () => { row.style.backgroundColor = ''; });
      row.addEventListener('click', async () => {
        const idx  = parseInt(row.getAttribute('data-item-idx'), 10);
        const item = window._monitorItems[idx];

        if (_cachedPortalUrl === null) {
          try {
            const cfg = await window.electronAPI.getConfig();
            _cachedPortalUrl = (cfg.success && cfg.config?.PortalUrl) ? cfg.config.PortalUrl : '';
          } catch (_) { _cachedPortalUrl = ''; }
        }
        if (!_cachedPortalUrl) return;

        const origin = _cachedPortalUrl.replace(/#.*$/, '').replace(/\/$/, '');
        const flyUrl = item.ProjectId
          ? `${origin}/#/project/${item.ProjectId}/mappings`
          : origin;

        await window.electronAPI.openExternal(flyUrl);
      });
    });

    monitorDetailOverlay.classList.remove('hidden');
  }

  function updateConnectionStatus(status) {
    const dot = monitorConnection.querySelector('.connection-dot');
    const text = monitorConnection.querySelectorAll('span')[1]; // Second span is the text

    dot.className = 'connection-dot';
    if (status === 'connected') {
      dot.classList.add('connection-connected');
      text.textContent = 'Connected to AvePoint Fly';
    } else if (status === 'failed') {
      dot.classList.add('connection-failed');
      text.textContent = 'Connection failed';
    } else {
      dot.classList.add('connection-checking');
      text.textContent = 'Checking connection...';
    }
  }

  function startMonitorTimer() {
    stopMonitorTimer();
    const intervalText = monitorInterval.value;
    const minutes = parseInt(intervalText);
    const ms = minutes * 60 * 1000;

    monitorTimer = setInterval(() => {
      refreshMonitor();
    }, ms);
  }

  // ── Monitor table sorting ──────────────────────────────────────────────────
  let _monitorSortCol = -1;
  let _monitorSortAsc = true;

  function getMonitorCellValue(row, col) {
    const cells = row.querySelectorAll('td');
    if (!cells[col]) return '';
    const text = cells[col].textContent.trim();
    // Numeric columns (1-7 except 7 which is time string)
    if (col >= 1 && col <= 6) return parseInt(text, 10) || 0;
    return text.toLowerCase();
  }

  function applyMonitorSort() {
    if (_monitorSortCol < 0) return;
    const tbody = monitorTableBody;
    const rows = Array.from(tbody.querySelectorAll('tr:not(.monitor-empty-row)'));
    if (!rows.length) return;
    rows.sort((a, b) => {
      const va = getMonitorCellValue(a, _monitorSortCol);
      const vb = getMonitorCellValue(b, _monitorSortCol);
      if (va < vb) return _monitorSortAsc ? -1 : 1;
      if (va > vb) return _monitorSortAsc ? 1 : -1;
      return 0;
    });
    rows.forEach(r => tbody.appendChild(r));
    // Update arrow indicators
    document.querySelectorAll('#monitorTableHead th').forEach(th => {
      const arrow = th.querySelector('.sort-arrow');
      if (!arrow) return;
      const col = parseInt(th.getAttribute('data-col'), 10);
      arrow.textContent = col === _monitorSortCol ? (_monitorSortAsc ? ' ▲' : ' ▼') : '';
    });
  }

  document.getElementById('monitorTableHead')?.addEventListener('click', (e) => {
    const th = e.target.closest('th[data-col]');
    if (!th) return;
    const col = parseInt(th.getAttribute('data-col'), 10);
    if (_monitorSortCol === col) {
      _monitorSortAsc = !_monitorSortAsc;
    } else {
      _monitorSortCol = col;
      _monitorSortAsc = col === 0; // text column → A-Z first; numeric → desc first
    }
    applyMonitorSort();
  });

  // Re-apply sort after every refresh
  const _origRefreshMonitor = refreshMonitor;
  refreshMonitor = async function() {
    await _origRefreshMonitor();
    applyMonitorSort();
  };

  function stopMonitorTimer() {
    if (monitorTimer) {
      clearInterval(monitorTimer);
      monitorTimer = null;
    }
  }

  // Stop timer when switching views
  const originalSwitchView = switchView;
  switchView = function(viewName) {
    stopMonitorTimer();
    originalSwitchView(viewName);
  };

  // ── Home: where the chosen domain is up to in FLY, and starting Verify / Scan / Sync ─────────
  const DASH_WL = ['Exchange', 'SharePoint', 'Teams', 'OneDrive', 'Groups', 'TeamChat'];
  const DASH_WL_LABEL = { Exchange: 'Exchange', OneDrive: 'OneDrive', SharePoint: 'SharePoint', Teams: 'Teams', TeamChat: 'Teams Chat', Groups: 'M365 Groups' };
  const DASH_STAGE = { Verify: 'Verify', PreScan: 'Scan', FullMigration: 'Full sync', IncrementalMigration: 'Incremental sync' };
  const DASH_POLL = 3 * 60 * 1000;

  const dEsc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const dNum = n => Number(n || 0).toLocaleString();

  // "TeamsChats", "M365 Groups", "Onedrives"... - older projects were named by hand
  function dashWorkload(text) {
    const t = text.toLowerCase().replace(/[^a-z0-9]/g, '');
    if (/^(exchange|exchangeonline|exo)$/.test(t)) return 'Exchange';
    if (/^onedrives?$/.test(t)) return 'OneDrive';
    if (/^(sharepoint|sharepointonline|spo)$/.test(t)) return 'SharePoint';
    if (/^(ms|microsoft)?teams(sites)?$/.test(t)) return 'Teams';
    if (/^(microsoft)?teams?chats?$/.test(t)) return 'TeamChat';
    if (/^(m365|microsoft365)?groups$/.test(t)) return 'Groups';
    return '';
  }

  // Where one project is up to: the furthest stage any of its items has reached
  function dashStep(p) {
    if (!p) return { step: 'none' };
    if (!p.Total) return { step: 'empty' };
    const total = p.Total;
    const synced = p.Synced + p.Exceptions;
    const any = c => c.Running + c.Done + c.Failed + c.Stopped;
    const running = p.Sync.Running ? 'Sync' : p.Scan.Running ? 'Scan' : p.Verify.Running ? 'Verify' : '';
    const runCount = p.Sync.Running + p.Scan.Running + p.Verify.Running;
    let step = 'new', done = 0, failed = 0;
    if (synced + p.Failed + p.Sync.Running > 0) { step = 'sync'; done = synced; failed = p.Failed; }
    else if (any(p.Scan)) { step = 'scan'; done = p.Scan.Done; failed = p.Scan.Failed + p.Verify.Failed; }
    else if (any(p.Verify)) { step = 'verify'; done = p.Verify.Done; failed = p.Verify.Failed; }
    const bad = step !== 'new' && !done && failed > 0;   // nothing got through this stage
    return { step, bad, done, failed, total, running, runCount, left: step === 'sync' ? p.NotSynced : total };
  }

  function dashBuild(projects, customers) {
    const map = new Map();
    const get = name => {
      const k = name.toLowerCase();
      if (!map.has(k)) map.set(k, { key: k, name, inSettings: false, wl: {}, other: [] });
      return map.get(k);
    };
    for (const c of customers) if (c.Prefix) Object.assign(get(c.Prefix.trim()), { inSettings: true, domain: c.Domain || '' });
    for (const p of projects) {
      let prefix, rest;
      const cut = p.Name.indexOf(' - ');
      if (cut > 0) { prefix = p.Name.slice(0, cut).trim(); rest = p.Name.slice(cut + 3).trim(); }
      else {
        // "CSI to Volaris Teams Chats": take the workload off the end, longest match first
        const words = p.Name.split(' ');
        for (let i = 1; i < words.length && !prefix; i++) {
          if (dashWorkload(words.slice(i).join(' '))) { prefix = words.slice(0, i).join(' '); rest = words.slice(i).join(' '); }
        }
        if (!prefix) { prefix = p.Name; rest = p.Name; }
      }
      const d = get(prefix), wl = dashWorkload(rest);
      // Start-FlyMigrationStage.ps1 only finds projects named exactly "<customer> - <workload>"
      const canStart = !!wl && cut > 0 && rest.toLowerCase() === wl.toLowerCase();
      const item = { ...p, wl, canStart };
      if (!wl) d.other.push(item);
      else if (!d.wl[wl]) d.wl[wl] = item;
      else if (canStart && !d.wl[wl].canStart) { d.other.push(d.wl[wl]); d.wl[wl] = item; }
      else d.other.push(item);
    }
    const list = [...map.values()];
    for (const d of list) {
      const all = [...Object.values(d.wl), ...d.other];
      const steps = all.map(dashStep).filter(s => s.total);
      const rank = { new: 0, verify: 1, scan: 2, sync: 3 };
      // A stage only counts as reached by a workload where something succeeded
      const good = steps.filter(s => !s.bad);
      const top = (good.some(s => s.step !== 'new') ? good : steps).reduce((a, s) => rank[s.step] > rank[a] ? s.step : a, 'new');
      const at = good.filter(s => s.step === top).length;
      const run = steps.filter(s => s.running);
      d.failed = steps.reduce((n, s) => n + s.failed, 0);
      d.left = steps.reduce((n, s) => n + (s.left || 0), 0);
      d.last = all.reduce((a, p) => p.LastUpdate > a ? p.LastUpdate : a, '');
      d.errors = all.filter(p => p.Error).length;
      d.running = run.length;
      const of = at < steps.length ? `${at} of ${steps.length} workloads` : '';
      if (!all.length)        { d.state = 'setup'; d.tone = 'none'; d.label = 'No FLY projects'; d.note = ''; }
      else if (!steps.length) { d.state = 'setup'; d.tone = 'none'; d.label = 'No mappings yet'; d.note = `${all.length} empty projects`; }
      else if (run.length) {
        const s = run.find(x => x.running === 'Sync') || run.find(x => x.running === 'Scan') || run[0];
        d.state = 'running'; d.tone = 'running';
        d.label = { Sync: 'Syncing', Scan: 'Scanning', Verify: 'Verifying' }[s.running];
        d.note = `${dNum(run.reduce((n, x) => n + x.runCount, 0))} items in ${run.length} workload${run.length > 1 ? 's' : ''}`;
      }
      else if (top === 'sync' && !d.left) { d.state = 'synced'; d.tone = 'sync'; d.label = 'Synced'; d.note = d.failed ? 'with failures' : ''; }
      else {
        d.state = 'progress'; d.tone = top;
        d.label = { new: 'Ready to verify', verify: 'Verified', scan: 'Scanned', sync: 'Part synced' }[top];
        if (top !== 'new' && !at) { d.tone = 'bad'; d.label = { verify: 'Verify failed', scan: 'Scan failed', sync: 'Sync failed' }[top]; d.note = ''; }
        else d.note = top === 'sync' ? `${dNum(d.left)} item${d.left > 1 ? 's' : ''} never synced` : of;
      }
    }
    const order = { running: 0, progress: 1, synced: 2, setup: 3 };
    return list.sort((a, b) => order[a.state] - order[b.state] || a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
  }

  function dashAgo(iso) {
    const t = Date.parse(iso || '');
    if (!t) return '–';
    const m = Math.round((Date.now() - t) / 60000);
    if (m < 1) return 'just now';
    if (m < 60) return `${m} min ago`;
    if (m < 1440) return `${Math.round(m / 60)} h ago`;
    if (m < 14 * 1440) { const n = Math.round(m / 1440); return `${n} day${n > 1 ? 's' : ''} ago`; }
    return new Date(t).toLocaleDateString('en-GB', { day: 'numeric', month: 'short', year: 'numeric' });
  }

  const jobsPanel = document.getElementById('jobsPanel');
  const homeSelect = document.getElementById('dashboardDomainSelect');
  const homeItems = { open: null };        // the mapping list on screen
  const BOXES = ['Verify', 'Scan', 'Sync'];
  const BOX_KINDS = [['Running', 'run', 'running'], ['Done', 'done', 'done'], ['Failed', 'fail', 'failed']];
  const homeStore = {
    get(k, d) { try { return JSON.parse(localStorage.getItem(`home.${k}`)) ?? d; } catch { return d; } },
    set(k, v) { try { localStorage.setItem(`home.${k}`, JSON.stringify(v)); } catch {} }
  };
  const home = {
    prefix: homeStore.get('customer', ''),
    data: {},                              // customer key -> { domain, at }
    loading: new Set(), error: {}, starting: {}, message: null,
    jobs: homeStore.get('jobs', []),       // stages started from this page, all customers
    customers: [], otherNames: [], portal: '', nextCheck: 0
  };
  const homeKey = p => p.trim().toLowerCase();
  const homeTime = ms => new Date(ms).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const homeVisible = () => !document.getElementById('dashboardView').classList.contains('hidden');

  // Dropdown: customers from Settings, then anything else that has projects in FLY
  function fillHomeSelect() {
    const opt = n => `<option value="${dEsc(n)}">${dEsc(n)}</option>`;
    const byName = (a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' });
    const mine = home.customers.map(c => (c.Prefix || '').trim()).filter(Boolean).sort(byName);
    const known = new Set(mine.map(homeKey));
    const others = home.otherNames.filter(n => !known.has(homeKey(n))).sort(byName);
    if (home.prefix && !known.has(homeKey(home.prefix)) && !others.includes(home.prefix)) others.unshift(home.prefix);
    homeSelect.innerHTML = '<option value="">Select domain...</option>' + mine.map(opt).join('') +
      (others.length ? `<optgroup label="Other projects in FLY">${others.map(opt).join('')}</optgroup>` : '');
    const match = [...homeSelect.options].find(o => homeKey(o.value) === homeKey(home.prefix));
    homeSelect.value = match ? match.value : '';
  }

  async function loadHomeCustomers() {
    const cfg = await window.electronAPI.getConfig();
    home.customers = cfg?.config?.Customers || [];
    home.portal = cfg?.config?.PortalUrl || '';
    fillHomeSelect();
  }

  // Read one customer from FLY (a few seconds). Returns its domain object, or null if it failed
  async function fetchHome(prefix) {
    const key = homeKey(prefix);
    if (!key || home.loading.has(key)) return null;
    home.loading.add(key); renderHome();
    try {
      const r = await window.electronAPI.getFlyOverview(prefix);
      if (!r.success) throw new Error(r.error || 'unknown error');
      const domain = dashBuild(r.data.Projects || [], [{ Prefix: prefix }]).find(d => d.key === key);
      home.data[key] = { domain, at: Date.now() };
      delete home.error[key];
      // Customer names behind every project in FLY, so projects missing from Settings can be picked too
      home.otherNames = dashBuild((r.data.AllNames || []).map(Name => ({ Name, Total: 0, LastUpdate: '' })), [])
        .map(d => d.name);
      fillHomeSelect();
      checkHomeJobs(key, domain);
      return domain;
    } catch (e) { home.error[key] = e.message || String(e); return null; }
    finally { home.loading.delete(key); renderHome(); }
  }

  // ---- Stages started from this page: finished when nothing is left queued or running in FLY ----
  function checkHomeJobs(key, domain) {
    for (const j of home.jobs) {
      if (j.state !== 'running' || homeKey(j.prefix) !== key) continue;
      const box = j.stage === 'Verify' ? 'Verify' : j.stage === 'PreScan' ? 'Scan' : 'Sync';
      const c = { Running: 0, Done: 0, Failed: 0 };
      for (const w of j.workloads) for (const k of Object.keys(c)) c[k] += domain.wl[w]?.[box]?.[k] || 0;
      if (j.workloads.some(w => !domain.wl[w] || domain.wl[w].Error)) continue;
      j.counts = c;
      // FLY needs a moment to queue the items, so don't call it finished in the first 2 minutes
      if (c.Running || Date.now() - j.startedAt < 2 * 60 * 1000) continue;
      j.state = 'finished'; j.finishedAt = Date.now();
      try {
        const n = new Notification(`${j.prefix}: ${DASH_STAGE[j.stage]} finished`, { body: `${c.Done} done, ${c.Failed} failed` });
        n.onclick = () => { window.focus(); switchView('dashboard'); pickHome(j.prefix); };
      } catch {}
    }
    homeStore.set('jobs', home.jobs);
  }

  // Every 3 minutes: the chosen domain (while Home is open) and any domain with a stage running
  async function homeTick() {
    const want = new Map();
    for (const j of home.jobs) if (j.state === 'running') want.set(homeKey(j.prefix), j.prefix);
    if (home.prefix && homeVisible()) want.set(homeKey(home.prefix), home.prefix);
    home.nextCheck = Date.now() + DASH_POLL;
    for (const p of want.values()) await fetchHome(p);
    renderHome();
  }

  // ---- Table: one row per workload, Verify / Scan / Sync x running / done / failed ----
  const boxCells = (get, where) => BOXES.map(b => BOX_KINDS.map(([k, cls], i) => {
    const v = get(b, k);
    return `<td class="${i ? '' : 'g'}${v ? ` n-${cls}` : ''}">${v ? `<button type="button" data-list="${where}|${b}|${k}" title="Show these ${v} mappings">${dNum(v)}</button>` : '0'}</td>`;
  }).join('')).join('');

  function homeRow(label, p) {
    if (!p) return `<tr class="noproj"><td class="wl">${label}</td><td colspan="14">no project</td></tr>`;
    if (p.Error) return `<tr><td class="wl">${label}</td><td colspan="14" class="n-fail">Couldn't read this project: ${dEsc(p.Error)}</td></tr>`;
    if (!p.Total) return `<tr class="noproj"><td class="wl">${label}</td><td colspan="14">project has no mappings yet</td></tr>`;
    const s = dashStep(p);
    const upTo = s.running ? { Sync: 'Syncing', Scan: 'Scanning', Verify: 'Verifying' }[s.running]
      : s.bad ? { verify: 'Verify failed', scan: 'Scan failed', sync: 'Sync failed' }[s.step]
      : s.step === 'sync' && p.NotSynced ? 'Part synced'
      : { new: 'Not started', verify: 'Verified', scan: 'Scanned', sync: 'Synced' }[s.step];
    return `<tr><td class="wl">${label}</td>
      <td class="up"><span class="dash-pill dash-p-${s.running ? 'running' : s.bad ? 'bad' : s.step}">${upTo}</span></td>
      <td class="n-done"><button type="button" data-list="${p.Id}||" title="Show every mapping">${dNum(p.Total)}</button></td>
      ${boxCells((b, k) => p[b][k], p.Id)}
      <td class="g n-done">${dNum(p.NotSynced)}</td><td class="last">${dashAgo(p.LastUpdate)}</td>
      <td><button type="button" class="jobs-link" data-fly="${dEsc(p.Id)}">Open in FLY ↗</button></td></tr>`;
  }

  function renderHome() {
    if (!jobsPanel) return;
    const key = homeKey(home.prefix), got = home.data[key], d = got?.domain, loading = home.loading.has(key);
    const $ = id => document.getElementById(id);
    $('jobsTitle').textContent = home.prefix || 'Select a domain above';
    $('jobsUpTo').innerHTML = !d ? '' : `<span class="dash-pill dash-p-${d.tone}">${dEsc(d.label)}</span>${d.note ? ` <span class="jobs-checked">${dEsc(d.note)}</span>` : ''}`;
    $('jobsCheckedAt').textContent = loading ? 'Checking FLY…' : got ? `Checked ${homeTime(got.at)}${home.nextCheck ? ` · next ${homeTime(home.nextCheck)}` : ''}` : '';
    $('jobsError').textContent = home.error[key] ? `Last check failed: ${home.error[key]}` : '';
    $('dashboardRefreshBtn').disabled = loading || !home.prefix;
    $('jobsStageMsg').innerHTML = !home.message ? '' : `<div class="dash-msg ${home.message.ok ? '' : 'dash-msg-bad'}"><span>${dEsc(home.message.text)}</span><button type="button" class="jobs-link" data-dismissmsg="1">Dismiss</button></div>`;
    const can = d && DASH_WL.some(w => d.wl[w]?.canStart && d.wl[w].Total);
    for (const b of document.querySelectorAll('.jobs-stage-btn')) {
      b.disabled = !can || !!home.starting[key];
      b.title = !d || can ? '' : d.state === 'setup' ? 'Import mappings first (Avepoint Steps › Migrate)' : "These projects were named by hand, so the toolkit can't start them. Use FLY.";
    }

    const all = d ? [...DASH_WL.map(w => d.wl[w]).filter(Boolean), ...d.other] : [];
    const sum = f => all.reduce((n, p) => n + (p.Error ? 0 : f(p)), 0);
    $('jobsTableBody').innerHTML = !home.prefix ? '<tr class="noproj"><td class="wl" colspan="15">Pick a domain above to see where it is up to in FLY.</td></tr>'
      : !d ? `<tr class="noproj"><td class="wl" colspan="15">${loading ? 'Reading from FLY…' : 'Nothing to show yet. Click Refresh.'}</td></tr>`
      : DASH_WL.map(w => homeRow(DASH_WL_LABEL[w], d.wl[w])).join('') + d.other.map(p => homeRow(dEsc(p.Name), p)).join('');
    $('jobsTableFoot').innerHTML = !sum(p => p.Total) ? '' : `<tr><td class="wl">Total</td><td></td>
      <td class="n-done"><button type="button" data-list="*||" title="Show every mapping">${dNum(sum(p => p.Total))}</button></td>
      ${boxCells((b, k) => sum(p => p[b][k]), '*')}<td class="g n-done">${dNum(sum(p => p.NotSynced))}</td><td class="last">${dashAgo(d.last)}</td><td></td></tr>`;

    // Stages started from here, for every domain, the chosen one first
    const jobs = home.jobs.slice().sort((a, b) => (homeKey(b.prefix) === key) - (homeKey(a.prefix) === key) || b.startedAt - a.startedAt);
    $('jobsTracked').classList.toggle('hidden', !jobs.length);
    $('jobsList').innerHTML = jobs.map(j => {
      const c = j.counts;
      const st = j.state === 'running' ? ['running', c ? `running, ${dNum(c.Running)} left` : 'running']
        : [c.Failed ? 'bad' : 'ok', `finished ${homeTime(j.finishedAt)}, ${dNum(c.Done)} done${c.Failed ? `, ${dNum(c.Failed)} failed` : ''}`];
      return `<div class="jobs-row"><button type="button" class="jobs-link who" data-pick="${dEsc(j.prefix)}">${dEsc(j.prefix)}</button><span class="stage">${DASH_STAGE[j.stage]}</span>
        <span class="what">${j.workloads.map(w => DASH_WL_LABEL[w]).join(', ')} · started ${dashAgo(new Date(j.startedAt).toISOString())}</span>
        <button type="button" class="state ${st[0]}" data-job="${dEsc(j.id)}" title="Show the mappings in this ${DASH_STAGE[j.stage].toLowerCase()}">${st[1]}</button><button type="button" class="x" data-dropjob="${dEsc(j.id)}" title="Remove from list" aria-label="Remove from list">✕</button></div>`;
    }).join('');
  }

  // ---- Click a number: the mappings behind it (already loaded with the counts) ----
  const listDlg = document.getElementById('jobsDetailOverlay');
  function showHomeList(where, box, kind) {
    const d = home.data[homeKey(home.prefix)]?.domain;
    if (!d) return;
    const projects = [...DASH_WL.map(w => d.wl[w]).filter(Boolean), ...d.other].filter(p => where === '*' || p.Id === where);
    const rows = projects.flatMap(p => (p.Items || []).filter(i => !box || (i.Box === box && i.Kind === kind))
      .map(i => ({ ...i, wl: DASH_WL_LABEL[p.wl] || p.Name })));
    const kindName = BOX_KINDS.find(k => k[0] === kind)?.[2];
    openHomeList(projects, rows, [home.prefix, projects.length > 1 ? 'All workloads' : DASH_WL_LABEL[projects[0].wl] || projects[0].Name, box ? `${box} ${kindName}` : 'All mappings'].join(' · '));
  }
  function openHomeList(projects, rows, title, summary = '') {
    homeItems.open = { rows, many: projects.length > 1, summary };
    document.getElementById('jobsDetailTitle').textContent = title;
    document.getElementById('jobsDetailOpen').innerHTML = projects.length !== 1 ? '' : `<button type="button" class="btn btn-primary btn-xs" data-fly="${dEsc(projects[0].Id)}">↗ Open in FLY</button>`;
    document.getElementById('jobsDetailSearch').value = '';
    listDlg.classList.remove('hidden');
    drawHomeList();
  }

  // ---- Click a started stage's status: every mapping in that stage for its workloads, running first ----
  async function showJobList(id) {
    const j = home.jobs.find(x => x.id === id);
    if (!j) return;
    const key = homeKey(j.prefix);
    if (!home.data[key]) await fetchHome(j.prefix);   // a domain other than the one on screen
    const d = home.data[key]?.domain;
    if (!d) { home.message = { ok: false, text: `${j.prefix}: couldn't read this domain from FLY. ${home.error[key] || ''}` }; return renderHome(); }
    const box = j.stage === 'Verify' ? 'Verify' : j.stage === 'PreScan' ? 'Scan' : 'Sync';
    const projects = j.workloads.map(w => d.wl[w]).filter(Boolean);
    const order = { Running: 0, Failed: 1, Done: 2 };
    const rows = projects.flatMap(p => (p.Items || []).filter(i => i.Box === box).map(i => ({ ...i, wl: DASH_WL_LABEL[p.wl] || p.Name })))
      .sort((a, b) => (order[a.Kind] ?? 3) - (order[b.Kind] ?? 3) || String(b.Updated || '').localeCompare(String(a.Updated || '')));
    const n = k => rows.filter(i => i.Kind === k).length;
    const summary = [`${dNum(n('Running'))} running`, `${dNum(n('Done'))} done`, n('Failed') ? `${dNum(n('Failed'))} failed` : '']
      .filter(Boolean).join(' · ') + ` · started ${homeTime(j.startedAt)}${j.finishedAt ? `, finished ${homeTime(j.finishedAt)}` : ''}` +
      ` · checked ${homeTime(home.data[key].at)}`;
    openHomeList(projects, rows, [j.prefix, DASH_STAGE[j.stage], j.workloads.map(w => DASH_WL_LABEL[w]).join(', ')].join(' · '), summary);
  }
  const homeListRows = () => {
    const q = document.getElementById('jobsDetailSearch').value.trim().toLowerCase();
    return homeItems.open.rows.filter(i => !q || `${i.Source} ${i.Destination} ${i.Status}`.toLowerCase().includes(q));
  };
  function drawHomeList() {
    const rows = homeListRows(), many = homeItems.open.many;
    document.getElementById('jobsDetailCount').textContent = homeItems.open.summary || `${dNum(rows.length)} mapping${rows.length === 1 ? '' : 's'}`;
    document.getElementById('jobsDetailBody').innerHTML = !rows.length ? '<div class="jobs-detail-note">Nothing matches.</div>' : `<table>
      <thead><tr>${many ? '<th>Workload</th>' : ''}<th>Source</th><th>Destination</th><th>Status</th><th>Last update</th><th>Error items</th></tr></thead>
      <tbody>${rows.map(i => `<tr>${many ? `<td class="dim">${dEsc(i.wl)}</td>` : ''}<td>${dEsc(i.Source)}</td><td>${dEsc(i.Destination)}</td>
        <td class="${i.Kind === 'Failed' ? 'st-Failed' : ''}">${dEsc(i.Box ? `${i.Box}: ${i.Status}` : i.Status)}</td>
        <td class="dim">${i.Updated ? dEsc(new Date(i.Updated).toLocaleString('en-GB', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' })) : ''}</td>
        <td class="dim">${i.Errors || ''}</td></tr>`).join('')}</tbody></table>`;
  }

  // ---- Start a stage: choose the workloads first ----
  const dashDlg = document.getElementById('dashStageDialog');
  let dashPick = null;
  const pickedWorkloads = () => [...dashDlg.querySelectorAll('input[type=checkbox]:checked')].map(c => c.value);
  function openStageDialog(stage) {
    const d = home.data[homeKey(home.prefix)]?.domain;
    if (!d) return;
    dashPick = { d, stage, prefix: home.prefix };
    document.getElementById('dashStageTitle').textContent = `${DASH_STAGE[stage]}: ${d.name}`;
    document.getElementById('dashStageBody').innerHTML = `<p>${{
      Verify: 'Checks FLY can reach every source and destination. No data is moved.',
      PreScan: 'Scans the source for size and problems. No data is moved.',
      FullMigration: 'Copies everything to the destination tenant. Use it for the first sync.',
      IncrementalMigration: 'Copies what has changed since the last sync to the destination tenant.' }[stage]}</p><h4>Workloads</h4>` +
      DASH_WL.filter(w => d.wl[w]).map(w => {
        const p = d.wl[w], s = dashStep(p);
        const why = p.Error ? "couldn't be read from FLY" : !p.Total ? 'no mappings' : !p.canStart ? `named "${p.Name}" in FLY, start it there`
          : stage === 'PreScan' && w === 'TeamChat' ? 'FLY has no scan for Teams Chat' : s.running ? 'already running' : '';
        const text = why || `${dNum(p.Total)} items, ${s.step === 'new' ? 'not started' : `${dNum(s.done)} ${{ verify: 'verified', scan: 'scanned', sync: 'synced' }[s.step]}`}${s.failed ? `, ${dNum(s.failed)} failed` : ''}`;
        return `<label class="dash-opt ${why ? 'dash-off' : ''}"><input type="checkbox" value="${w}" ${why ? 'disabled' : 'checked'}><span><b>${DASH_WL_LABEL[w]}</b> – ${dEsc(text)}</span></label>`;
      }).join('');
    dashDlg.classList.remove('hidden');
    syncStageButton();
  }
  function syncStageButton() {
    const btn = document.getElementById('dashStageStart'), n = pickedWorkloads().length;
    btn.disabled = !n;
    btn.textContent = `Start ${DASH_STAGE[dashPick.stage].toLowerCase()}${n ? ` on ${n} workload${n > 1 ? 's' : ''}` : ''}`;
  }
  async function startFromDialog() {
    const { d, stage, prefix: shown } = dashPick, workloads = pickedWorkloads(), name = DASH_STAGE[stage];
    if (!workloads.length) return;
    dashDlg.classList.add('hidden');
    home.starting[d.key] = true;
    home.message = { ok: true, text: `Starting ${name.toLowerCase()} for ${shown}. This takes about a minute and you can pick another domain meanwhile.` };
    renderHome();
    // The project's own spelling of the customer name, in case Settings differs in case
    const prefix = d.wl[workloads[0]].Name.split(' - ')[0];
    let r;
    try { r = await window.electronAPI.startStage({ prefix, stage, workloads }); }
    catch (e) { r = { started: [], notes: [e.message] }; }
    delete home.starting[d.key];
    const started = r.started || [], missed = workloads.filter(w => !started.includes(w));
    const names = l => l.map(w => DASH_WL_LABEL[w]).join(', ');
    home.message = { ok: !missed.length, text: `${shown}: ` +
      (started.length ? `${name} started for ${names(started)}.` : `${name} was not started.`) +
      (missed.length ? `${started.length ? ` Not started: ${names(missed)}.` : ''} ${(r.notes || []).join(' ') || 'See Logs for details.'}` : '') };
    if (started.length) {
      const box = s => s === 'FullMigration' || s === 'IncrementalMigration' ? 'Sync' : s;
      home.jobs = home.jobs.filter(j => !(homeKey(j.prefix) === homeKey(shown) && box(j.stage) === box(stage) && j.workloads.every(w => started.includes(w))));
      home.jobs.push({ id: `${Date.now()}`, prefix: shown, stage, workloads: started, startedAt: Date.now(), state: 'running', counts: null });
      homeStore.set('jobs', home.jobs);
      setTimeout(() => fetchHome(shown), 20 * 1000);   // give FLY a moment to queue the items
    }
    renderHome();
  }

  // ---- Choosing a domain. Home and the Migrate screen follow each other ----
  const migrateSelect = document.getElementById('psCustomerPrefix');
  function pickHome(prefix) {
    home.prefix = prefix; homeStore.set('customer', prefix);
    fillHomeSelect();
    if (migrateSelect && [...migrateSelect.options].some(o => o.value === prefix)) migrateSelect.value = prefix;
    renderHome();
    if (prefix && Date.now() - (home.data[homeKey(prefix)]?.at || 0) > 60 * 1000) fetchHome(prefix);
  }
  homeSelect?.addEventListener('change', () => pickHome(homeSelect.value));
  migrateSelect?.addEventListener('change', () => { if (migrateSelect.value) pickHome(migrateSelect.value); });

  dashDlg?.addEventListener('change', syncStageButton);
  dashDlg?.addEventListener('click', e => { if (e.target === dashDlg) dashDlg.classList.add('hidden'); });
  document.getElementById('dashStageCancel')?.addEventListener('click', () => dashDlg.classList.add('hidden'));
  document.getElementById('dashStageStart')?.addEventListener('click', startFromDialog);
  document.getElementById('jobsDetailClose')?.addEventListener('click', () => listDlg.classList.add('hidden'));
  document.getElementById('jobsDetailSearch')?.addEventListener('input', drawHomeList);
  document.getElementById('jobsDetailCopy')?.addEventListener('click', async e => {
    try { await navigator.clipboard.writeText(homeListRows().map(i => i.Source).join('\n')); e.target.textContent = 'copied'; }
    catch { e.target.textContent = 'copy failed'; }
    setTimeout(() => { e.target.textContent = 'copy list'; }, 1500);
  });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') { dashDlg?.classList.add('hidden'); listDlg?.classList.add('hidden'); } });
  document.getElementById('dashboardRefreshBtn')?.addEventListener('click', () => fetchHome(home.prefix));
  document.getElementById('openMonitorBtn')?.addEventListener('click', () => switchView('avepoint-monitor'));
  document.getElementById('openAvepointBtn')?.addEventListener('click', async () => {
    const config = await window.electronAPI.getConfig();
    if (config.success && config.config && config.config.PortalUrl) await window.electronAPI.openExternal(config.config.PortalUrl);
    else alert('Portal URL not configured. Please set it in Settings > Config tab.');
  });
  document.getElementById('dashboardView')?.addEventListener('click', e => {
    if (e.target === listDlg) return listDlg.classList.add('hidden');
    const b = e.target.closest('button');
    if (!b) return;
    if (b.dataset.list) showHomeList(...b.dataset.list.split('|'));
    else if (b.dataset.job) showJobList(b.dataset.job);
    else if (b.dataset.stage) openStageDialog(b.dataset.stage);
    else if (b.dataset.pick) pickHome(b.dataset.pick);
    else if (b.dataset.dismissmsg) { home.message = null; renderHome(); }
    else if (b.dataset.dropjob || b.id === 'jobsClearBtn') {
      home.jobs = home.jobs.filter(j => b.dataset.dropjob ? j.id !== b.dataset.dropjob : j.state === 'running');
      homeStore.set('jobs', home.jobs); renderHome();
    }
    else if (b.dataset.fly) {
      let origin = 'https://fly.avepointonlineservices.com';
      try { origin = new URL(home.portal).origin; } catch {}
      window.electronAPI.openExternal(`${origin}/#/project/${b.dataset.fly}/mappings`);
    }
  });

  // Called by switchView when Home is opened, and after Settings are saved
  window._homeShown = () => { if (home.prefix && Date.now() - (home.data[homeKey(home.prefix)]?.at || 0) > 60 * 1000) fetchHome(home.prefix); };
  window._homeRefresh = loadHomeCustomers;
  renderHome();
  loadHomeCustomers().catch(() => {}).finally(homeTick);
  setInterval(homeTick, DASH_POLL);
});

// Pre-fill the Discovery Cache screen's SPO Admin URL with the same Settings value (or default)
// Run-Assessment.ps1 itself falls back to, so a refresh here keys the same cache folder Discovery reads.
async function loadDiscoveryCacheDefaults() {
  try {
    const input = document.getElementById('cacheSharePointAdminUrl');
    if (!input || input.value.trim()) return;
    const config = await window.electronAPI.getConfig();
    input.value = (config.success && config.config && config.config.SharePointAdminUrl)
      ? config.config.SharePointAdminUrl
      : 'https://ourvolaris-admin.sharepoint.com';
  } catch (error) {
    console.error('Error loading Discovery Cache defaults:', error);
  }
}

// Populate OneDrive tenant URL dropdown from customer settings
async function loadOneDriveTenants() {
  try {
    console.log('Loading OneDrive tenants...');
    const onedriveTenantUrl = document.getElementById('onedriveTenantUrl');
    if (!onedriveTenantUrl) {
      console.log('onedriveTenantUrl element not found');
      return;
    }

    const config = await window.electronAPI.getConfig();
    console.log('Config loaded:', config);

    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      console.log('Customers found:', customers.length);
      onedriveTenantUrl.innerHTML = '<option value="">Select tenant...</option>';

      customers.forEach(customer => {
        console.log('Processing customer:', customer.Prefix, customer.SharePointAdminUrl);
        if (customer.SharePointAdminUrl) {
          const option = document.createElement('option');
          option.value = customer.SharePointAdminUrl;
          option.textContent = `${customer.Prefix} - ${customer.SharePointAdminUrl}`;
          onedriveTenantUrl.appendChild(option);
        }
      });
      console.log('Dropdown populated with', onedriveTenantUrl.options.length, 'options');
    }
  } catch (error) {
    console.error('Error loading OneDrive tenants:', error);
  }
}

// Populate tenant dropdown for DL External Senders from customer settings
// Populate customer dropdown for Restore Proxy Addresses from Settings > Customers
async function loadRestoreProxyCustomers() {
  try {
    const select = document.getElementById('restoreProxyCustomerPrefix');
    if (!select) return;

    const config = await window.electronAPI.getConfig();
    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      select.innerHTML = '<option value="">None — match by old domain address only</option>';

      customers.forEach(customer => {
        if (customer.Prefix) {
          const option = document.createElement('option');
          option.value = customer.Prefix;
          option.textContent = customer.Prefix;
          select.appendChild(option);
        }
      });
    }
  } catch (error) {
    console.error('Error loading Restore Proxy Addresses customers:', error);
  }
}

// Populate customer dropdown for Restore Team Memberships from Settings > Customers
async function loadRestoreTeamMembershipsCustomers() {
  try {
    const select = document.getElementById('restoreTeamMembershipsCustomerPrefix');
    if (!select) return;

    const config = await window.electronAPI.getConfig();
    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      select.innerHTML = '<option value="">None — mapping file only</option>';

      customers.forEach(customer => {
        if (customer.Prefix) {
          const option = document.createElement('option');
          option.value = customer.Prefix;
          option.textContent = customer.Prefix;
          select.appendChild(option);
        }
      });
    }
  } catch (error) {
    console.error('Error loading Restore Team Memberships customers:', error);
  }
}

// Shared: populate a customer-prefix <select> from Settings > Customers
async function loadCustomerDropdownInto(selectId, placeholderText) {
  try {
    const select = document.getElementById(selectId);
    if (!select) return;

    const config = await window.electronAPI.getConfig();
    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      select.innerHTML = `<option value="">${placeholderText}</option>`;

      customers.forEach(customer => {
        if (customer.Prefix) {
          const option = document.createElement('option');
          option.value = customer.Prefix;
          option.textContent = customer.Prefix;
          select.appendChild(option);
        }
      });
    }
  } catch (error) {
    console.error(`Error loading customers into #${selectId}:`, error);
  }
}

async function loadDLExternalSendersTenants() {
  try {
    const tenantSelect = document.getElementById('dlExternalSendersTenant');
    if (!tenantSelect) return;

    const config = await window.electronAPI.getConfig();
    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      tenantSelect.innerHTML = '<option value="">Use current/cached sign-in session</option>';

      customers.forEach(customer => {
        if (customer.Domain) {
          const option = document.createElement('option');
          option.value = customer.Domain;
          option.textContent = `${customer.Prefix} (${customer.Domain})`;
          tenantSelect.appendChild(option);
        }
      });
    }
  } catch (error) {
    console.error('Error loading DL External Senders tenants:', error);
  }
}

// Populate Monitor project dropdown from customer settings
async function loadMonitorProjects() {
  try {
    const monitorProject = document.getElementById('monitorProject');
    if (!monitorProject) return;

    const config = await window.electronAPI.getConfig();
    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      monitorProject.innerHTML = '<option value="">Select project...</option>';

      customers.forEach(customer => {
        if (customer.Prefix) {
          const option = document.createElement('option');
          option.value = customer.Prefix;
          option.textContent = customer.Prefix;
          monitorProject.appendChild(option);
        }
      });
    }
  } catch (error) {
    console.error('Error loading monitor projects:', error);
  }
}

// Load saved AOS tenant details into the AOS Setup view
async function loadAosConfig() {
  try {
    const result = await window.electronAPI.getSharedConfig();
    if (!result.success || !result.config) return;
    const cfg = result.config;
    const dn = document.getElementById('aosDisplayName');
    const sc = document.getElementById('aosSearchCode');
    const pn = document.getElementById('aosProfileName');
    if (dn && cfg.TenantName)   dn.value = cfg.TenantName;
    if (sc && cfg.TenantSearch) sc.value = cfg.TenantSearch;
    if (pn && cfg.AppProfileName) pn.value = cfg.AppProfileName;
    else if (pn && cfg.TenantName && !pn.value) pn.value = cfg.TenantName + ' App';
  } catch (error) {
    console.error('Error loading AOS config:', error);
  }
}

// Populate customer dropdown in Connections view
async function loadConnectionsCustomers() {
  try {
    const psCustomerPrefix = document.getElementById('psCustomerPrefix');
    if (!psCustomerPrefix) {
      console.log('psCustomerPrefix element not found');
      return;
    }

    const config = await window.electronAPI.getConfig();

    if (config.success && config.config && config.config.Customers) {
      const customers = [...config.config.Customers].sort((a, b) => (a.Prefix || '').localeCompare(b.Prefix || ''));
      console.log('Loading customers into dropdown:', customers.length);

      psCustomerPrefix.innerHTML = '<option value="">Select customer...</option>';

      customers.forEach(customer => {
        if (customer.Prefix) {
          const option = document.createElement('option');
          option.value = customer.Prefix;
          option.textContent = customer.Prefix;
          psCustomerPrefix.appendChild(option);
        }
      });

      // Start on the domain chosen on Home
      const onHome = document.getElementById('dashboardDomainSelect')?.value;
      if (onHome && [...psCustomerPrefix.options].some(o => o.value === onHome)) psCustomerPrefix.value = onHome;
      console.log('Customer dropdown populated with', psCustomerPrefix.options.length, 'options');
    }
  } catch (error) {
    console.error('Error loading connections customers:', error);
  }
}

function fitConnectionsLog() {
  const logPre = document.getElementById('connMappingsLogPre');
  const view   = document.getElementById('avepointConnectionsView');
  if (!logPre || !view || view.classList.contains('hidden')) return;
  requestAnimationFrame(() => {
    const top     = logPre.getBoundingClientRect().top;
    const content = document.querySelector('.content');
    const padBot  = content ? (parseInt(getComputedStyle(content).paddingBottom) || 40) : 40;
    const height  = window.innerHeight - top - padBot;
    logPre.style.height = Math.max(80, height) + 'px';
  });
}

window.addEventListener('resize', fitConnectionsLog);

// Show full error/exception detail for a single migration item
async function showItemDetail(item) {
  if (!item) return;
  const overlay = document.getElementById('itemDetailOverlay');
  const title   = document.getElementById('itemDetailTitle');
  const body    = document.getElementById('itemDetailBody');
  if (!overlay) return;

  title.textContent = item.Name || 'Item Details';
  body.innerHTML = '<p style="color:#6b7280;font-size:13px;">Loading...</p>';
  overlay.classList.remove('hidden');

  // Get portal URL for the Fly link
  let portalUrl = null;
  try {
    const cfg = await window.electronAPI.getConfig();
    if (cfg.success && cfg.config) portalUrl = cfg.config.PortalUrl || null;
  } catch (_) {}

  // Workload → Fly portal URL path segment
  const workloadPaths = {
    Exchange: 'exchange', SharePoint: 'sharepoint', OneDrive: 'onedrive',
    Teams: 'teams', TeamChat: 'teamchat', Groups: 'm365group'
  };
  const flyUrl = portalUrl
    ? `${portalUrl.replace(/\/$/, '')}` +
      (workloadPaths[item.Workload] ? `/migration/${workloadPaths[item.Workload]}/projects` : '')
    : null;

  function field(label, value, color) {
    if (!value) return '';
    return `<div style="margin-bottom:14px;">
      <div style="font-size:11px;font-weight:600;color:#6b7280;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:4px;">${label}</div>
      <div style="font-size:13px;color:${color || '#1c1c20'};word-break:break-word;">${value}</div>
    </div>`;
  }

  const errorValue = item.Error || item.Warning || '';
  const errorColor = item.Error ? '#dc2626' : item.Warning ? '#d97706' : '#1c1c20';

  // Build "All Fly Fields" section from the raw CSV row — this shows every column
  // AvePoint Fly exported, including error codes and exception detail regardless of column naming
  const skipKeys = new Set(['Name','Destination','Workload','Project','Status','Error','Warning',
    'Exception','TotalItems','MigratedItems','FailedItemCount','LastRunTime','AllFields']);
  let allFieldsHtml = '';
  const allFields = item.AllFields || {};
  const flyFieldEntries = Object.entries(allFields).filter(([k]) => !skipKeys.has(k) && k !== 'SourceUserPrincipalName');
  if (flyFieldEntries.length) {
    const rows = flyFieldEntries.map(([k, v]) => {
      const isError = /error|exception|fail/i.test(k);
      const color = isError ? (item.Error ? '#dc2626' : '#d97706') : '#374151';
      return `<tr>
        <td style="padding:4px 10px 4px 0;font-size:11px;font-weight:600;color:#6b7280;white-space:nowrap;vertical-align:top;">${k}</td>
        <td style="padding:4px 0;font-size:12px;color:${color};word-break:break-word;">${v}</td>
      </tr>`;
    }).join('');
    allFieldsHtml = `<div style="margin-bottom:14px;">
      <div style="font-size:11px;font-weight:600;color:#6b7280;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:6px;">Fly Migration Data</div>
      <table style="width:100%;border-collapse:collapse;">${rows}</table>
    </div>`;
  }

  const flyLinkHtml = flyUrl ? `
    <div style="margin-bottom:16px;">
      <button id="openInFlyBtn" class="btn btn-secondary btn-compact" style="font-size:12px;">
        ↗ Open in AvePoint Fly
      </button>
    </div>` : '';

  body.innerHTML = `
    <div>
      ${flyLinkHtml}
      ${field('Source', item.Name)}
      ${field('Destination', item.Destination)}
      ${item.Project ? field('Project', item.Project) : ''}
      ${field('Workload', item.Workload)}
      ${field('Status / Error', errorValue, errorColor)}
      ${item.Exception ? `<div style="margin-bottom:14px;">
        <div style="font-size:11px;font-weight:600;color:#6b7280;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:4px;">Exception</div>
        <pre style="font-size:11px;background:#1a1b26;color:#cdd4e6;padding:14px;border-radius:6px;overflow-x:auto;white-space:pre-wrap;word-break:break-word;margin:0;line-height:1.5;">${item.Exception}</pre>
      </div>` : ''}
      ${allFieldsHtml}
      ${field('Last Run', item.LastRunTime)}
    </div>`;

  if (flyUrl) {
    document.getElementById('openInFlyBtn')?.addEventListener('click', async () => {
      await window.electronAPI.openExternal(flyUrl);
    });
  }
}

// Switch between views
function switchView(viewName) {
  console.log('Switching to view:', viewName);

  // Hide all views
  const allViews = document.querySelectorAll('.view-container');
  allViews.forEach(view => view.classList.add('hidden'));

  // Show selected view
  const viewMap = {
    'dashboard': 'dashboardView',
    'discovery': 'discoveryView',
    // Discovery sub-views
    'discovery-cache': 'discoveryCacheView',
    'domainReadiness': 'domainReadinessView',
    'discovery-tenant-licenses': 'discoveryTenantLicensesView',
    // AvePoint Fly sub-views
    'avepoint-appreg': 'avepointAppRegView',
    'avepoint-aos': 'avepointAosView',
    'avepoint-mappingfiles': 'avepointMappingFilesView',
    'avepoint-connections': 'avepointConnectionsView',
    'avepoint-reports': 'avepointReportsView',
    'avepoint-monitor': 'avepointMonitorView',
    // Reports sub-views
    'reports-fly-brief': 'flyBriefView',
    'reports-fly-tech': 'flyTechView',
    // Misc Scripts sub-views
    'misc-baseline': 'miscBaselineView',
    'misc-baseline-status': 'miscBaselineStatusView',
    'misc-onedrive': 'miscOneDriveView',
    'misc-teams': 'miscTeamsView',
    'misc-invite-external': 'miscInviteExternalView',
    'misc-deduplicate': 'miscDeduplicateView',
    'misc-purge-spo':     'miscPurgeSpoView',
    'misc-restore-proxy': 'miscRestoreProxyView',
    'post-migration-team-memberships': 'postMigrationTeamMembershipsView',
    'post-migration-enable-ca': 'postMigrationEnableCaView',
    'migration-new-dgs': 'migrationNewDgsView',
    'migration-update-dg-domain': 'migrationUpdateDgDomainView',
    'migration-device-move': 'deviceMoveView',
    'misc-add-dg-members': 'miscAddDgMembersView',
    'misc-dl-external-senders': 'miscDLExternalSendersView',
    // Domain Removal sub-views
    'domain-workflow': 'domainWorkflowView',
    'domain-remove': 'domainRemoveView',
    'domain-onprem': 'domainOnPremView',
    'domain-cloud': 'domainCloudView',
    'domain-hide': 'domainHideView',
    'domain-clear-employeeid': 'domainClearEmployeeIdView',
    'domain-alias': 'domainAliasView',
    'domain-sip': 'domainSIPView',
    'domain-retire-devices': 'domainRetireDevicesView',
    'domain-check-cloud': 'domainCheckCloudView',
    'domain-check-ad': 'domainCheckADView',
    'domain-entra-remove': 'domainEntraRemoveView'
  };

  const targetViewId = viewMap[viewName];
  if (targetViewId) {
    const targetView = document.getElementById(targetViewId);
    if (targetView) {
      targetView.classList.remove('hidden');

      // Load dropdowns when specific views are shown
      if (viewName === 'discovery') {
        loadDiscoveryDomains();
      } else if (viewName === 'discovery-cache') {
        loadDiscoveryCacheDefaults();
      } else if (['domain-remove', 'domain-onprem', 'domain-cloud', 'domain-sip', 'domain-check-cloud', 'domain-check-ad', 'domain-retire-devices'].includes(viewName)) {
        loadTargetDomain();
      } else if (viewName === 'misc-onedrive') {
        loadOneDriveTenants();
      } else if (viewName === 'misc-dl-external-senders') {
        loadDLExternalSendersTenants();
      } else if (viewName === 'misc-restore-proxy') {
        loadRestoreProxyCustomers();
      } else if (viewName === 'post-migration-team-memberships') {
        loadRestoreTeamMembershipsCustomers();
      } else if (viewName === 'migration-new-dgs') {
        loadCustomerDropdownInto('newDgsCustomerPrefix', 'Select customer...');
      } else if (viewName === 'migration-update-dg-domain') {
        loadCustomerDropdownInto('updateDgDomainCustomerPrefix', 'Select customer...');
      } else if (viewName === 'misc-add-dg-members') {
        loadCustomerDropdownInto('addDgMembersCustomerPrefix', 'Select customer...');
      } else if (viewName === 'reports-fly-brief') {
        if (window._loadFlyBriefCustomerNames) window._loadFlyBriefCustomerNames();
      } else if (viewName === 'reports-fly-tech') {
        const sel = document.getElementById('flyTechCustomer');
        const keep = sel ? sel.value : '';
        loadCustomerDropdownInto('flyTechCustomer', 'Select customer...').then(() => { if (keep && sel) sel.value = keep; });
      } else if (viewName === 'avepoint-monitor') {
        loadMonitorProjects();
      } else if (viewName === 'avepoint-aos') {
        loadAosConfig();
      } else if (viewName === 'avepoint-connections') {
        loadConnectionsCustomers();
        fitConnectionsLog();
      } else if (viewName === 'dashboard') {
        if (window._homeShown) window._homeShown();
      }
    }
  }
}

// ── Discovery: domain/VBU dropdown ───────────────────────────────────────────
let _vbuMap = {};
let _vbuRows = [];

async function loadTargetDomain() {
  try {
    const cfgResult = await window.electronAPI.getConfig();
    const targetDomain = cfgResult?.config?.TargetDomain || 'ourvolaris.onmicrosoft.com';

    // Update all target domain fields
    const fields = [
      'removeNewDomain',      // Rename Domain Objects
      'onpremTargetDomain',   // Update On-Prem UPNs
      'cloudNewDomain',       // Update Cloud UPNs
      'sipNewDomain',         // SIP/IM Addresses
      'retireDomain'          // Retire Devices
    ];

    fields.forEach(fieldId => {
      const input = document.getElementById(fieldId);
      if (input) {
        input.value = targetDomain;
      }
    });
  } catch (err) {
    console.error('loadTargetDomain failed:', err);
  }
}

async function loadDiscoveryDomains() {
  // Say where the Domain list came from - it used to fall back to Customers silently,
  // which looked like the VBU list "picking existing connections".
  const sourceEl = document.getElementById('discoveryDomainSource');
  const setSource = (text, warn) => {
    if (!sourceEl) return;
    sourceEl.textContent = text;
    sourceEl.style.color = warn ? '#B45309' : '';
  };
  try {
    const cfgResult = await window.electronAPI.getConfig();
    const csvPath = cfgResult?.config?.VbuCsvPath;
    let csvProblem = 'no VBU CSV is set in Settings';

    // Try to load from VBU CSV if configured
    if (csvPath) {
      const result = await window.electronAPI.readVbuCsv(csvPath);
      if (result.success && result.rows.length) {
        _vbuMap = {};
        _vbuRows = result.rows;
        result.rows.forEach(r => { _vbuMap[r.domain] = r.vbuId; });
        setSource(`${result.rows.length} domains from the VBU CSV (${csvPath.split(/[\\/]/).pop()}).`, false);
        return;
      }
      csvProblem = result.success ? `the VBU CSV has no rows (${csvPath})` : `the VBU CSV could not be read: ${result.error} (${csvPath})`;
      console.warn('VBU CSV not used:', csvProblem);
    }
    setSource(`Showing Customers from Settings, not the VBU list, because ${csvProblem}. VBU ID won't auto-fill. Set the VBU CSV path in Settings.`, true);

    // Fallback: use Customers array from config
    const customers = cfgResult?.config?.Customers;
    if (customers && customers.length > 0) {
      _vbuMap = {};
      _vbuRows = customers
        .filter(c => c.Domain) // Only include customers with a domain
        .map(c => ({
          domain: c.Domain || '',
          vbuId: '',
          vbuName: c.Prefix || ''
        }));
      _vbuRows.forEach(r => { _vbuMap[r.domain.toLowerCase()] = r.vbuId; });
      console.log(`Loaded ${_vbuRows.length} domains from Customers config`);
    }
  } catch (err) {
    console.error('loadDiscoveryDomains failed:', err);
  }
}

// Launch PowerShell script
async function launchScript(scriptName, buttonElement) {
  try {
    console.log(`Launching script: ${scriptName}`);

    // Check if electronAPI is available
    if (!window.electronAPI) {
      console.error('electronAPI not found! Check preload.js');
      alert('Error: electronAPI not available. Make sure preload.js is loaded.');
      return;
    }

    // Show visual feedback - button flash
    if (buttonElement) {
      buttonElement.style.transform = 'scale(0.98)';
      setTimeout(() => {
        buttonElement.style.transform = '';
      }, 150);
    }

    const result = await window.electronAPI.launchScript(scriptName);
    console.log('Launch result:', result);

    if (result.success) {
      console.log('✓ Script launched successfully');

      // Show success flash
      if (buttonElement) {
        const originalFilter = buttonElement.style.filter;
        buttonElement.style.filter = 'brightness(1.2)';
        setTimeout(() => {
          buttonElement.style.filter = originalFilter;
        }, 300);
      }
    } else {
      console.error('Script launch failed:', result.error);
      alert(`Failed to launch script:\n${result.error}`);
    }
  } catch (error) {
    console.error('Error launching script:', error);
    alert(`Error launching script:\n${error.message}`);
  }
}

// Load version
async function loadVersion() {
  try {
    const result = await window.electronAPI.getVersion();
    if (result.success) {
      document.getElementById('versionDisplay').textContent = `Version ${result.version}`;
    }
  } catch (error) {
    console.error('Error loading version:', error);
  }
}

// Check for updates
async function checkForUpdates() {
  try {
    // This would normally check GitHub, but for now we'll skip auto-check
    // The PowerShell script handles this
    console.log('Update check skipped (handled by PowerShell)');
  } catch (error) {
    console.error('Error checking updates:', error);
  }
}

// AOS sign-in from Settings Config tab
async function settingsAosSignIn() {
  const btn = document.getElementById('settingsAosSignInBtn');
  const statusSpan = document.getElementById('settingsAosSessionStatus');
  btn.disabled = true;
  btn.textContent = 'Opening browser...';
  statusSpan.style.color = 'var(--color-text-muted)';
  statusSpan.textContent = 'Waiting for sign-in...';
  try {
    await runStreamingScript('Login-AOS.ps1', []);
    statusSpan.style.color = 'var(--color-success, #4caf50)';
    statusSpan.textContent = 'Session saved';
  } catch (err) {
    statusSpan.style.color = 'var(--color-error, #f44336)';
    statusSpan.textContent = `Failed: ${err.message || err}`;
  } finally {
    btn.disabled = false;
    btn.textContent = 'Sign in to AOS';
  }
}

// Manual check for updates (from settings) — streams output so user can see progress
async function manualCheckUpdates() {
  const statusSpan = document.getElementById('updateStatus');
  const logPre = document.getElementById('updateLog');
  const btn = document.getElementById('checkUpdatesBtn');

  btn.disabled = true;
  statusSpan.textContent = 'Checking...';
  statusSpan.style.color = '#6c757d';
  logPre.textContent = '';
  logPre.style.display = 'block';

  let accumulated = '';

  const onOutput = (text) => {
    accumulated += text;
    logPre.textContent += text;
    logPre.scrollTop = logPre.scrollHeight;
  };

  window.electronAPI.onPsOutput(onOutput);

  try {
    const result = await runStreamingScript('Check-Updates.ps1', ['-Force']);

    if (result.success || result.code === 0) {
      if (accumulated.includes('UPDATE_AVAILABLE')) {
        statusSpan.textContent = '✓ Update available!';
        statusSpan.style.color = '#28a745';
      } else {
        statusSpan.textContent = '✓ Already up to date';
        statusSpan.style.color = '#28a745';
      }
    } else {
      statusSpan.textContent = `❌ Check failed (exit ${result.code ?? '?'})`;
      statusSpan.style.color = '#dc3545';
    }
  } catch (error) {
    statusSpan.textContent = `❌ Error: ${error.message}`;
    statusSpan.style.color = '#dc3545';
  } finally {
    window.electronAPI.offPsOutput(onOutput);
    btn.disabled = false;
  }
}

// Install update
async function installUpdate() {
  const btn = document.getElementById('installUpdateBtn');
  const originalText = btn.textContent;

  try {
    btn.textContent = 'Installing...';
    btn.disabled = true;

    await window.electronAPI.launchScript('Check-Updates.ps1');

    btn.textContent = '✓ Complete';
    setTimeout(() => {
      document.getElementById('updateBanner').classList.add('hidden');
    }, 2000);
  } catch (error) {
    btn.textContent = originalText;
    btn.disabled = false;
    alert(`Update failed:\n${error.message}`);
  }
}

const TRASH_ICON = '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 6h18M8 6V4a1 1 0 0 1 1-1h6a1 1 0 0 1 1 1v2M19 6l-1 14a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1L5 6M10 11v6M14 11v6"/></svg>';

// Add a row to the Settings > Customer grid. Delete only marks the row (Undo brings it back);
// saveSettings leaves marked rows out, so Cancel keeps everything as it was.
function addCustomerRow(customer = {}) {
  const row = document.createElement('tr');
  const fields = [
    ['customer-prefix',  customer.Prefix,             'Project prefix'],
    ['customer-account', customer.AccountName,        'account@domain.onmicrosoft.com'],
    ['customer-domain',  customer.Domain,             'e.g. mbufara'],
    ['customer-spo',     customer.SharePointAdminUrl, 'https://tenant-admin.sharepoint.com']
  ];
  const inputs = fields.map(([cls, value, placeholder]) => {
    const input = document.createElement('input');
    input.type = 'text';
    input.className = `form-input form-input-compact ${cls}`;
    input.value = value || '';
    input.placeholder = placeholder;
    row.insertCell().appendChild(input);
    return input;
  });

  const btn = document.createElement('button');
  btn.type = 'button';
  const setDeleted = (deleted) => {
    row.classList.toggle('customer-deleted', deleted);
    inputs.forEach(i => { i.disabled = deleted; });
    btn.className = deleted ? 'btn btn-xs btn-secondary' : 'icon-btn-trash';
    btn.innerHTML = deleted ? 'Undo' : TRASH_ICON;
    btn.title = deleted ? 'Keep this customer' : 'Delete this customer when you click Save All';
    btn.setAttribute('aria-label', `${deleted ? 'Undo' : 'Delete'} ${inputs[0].value.trim() || 'row'}`);
  };
  btn.addEventListener('click', () => {
    if (inputs.every(i => !i.value.trim())) { row.remove(); return; }  // nothing typed, nothing to undo
    setDeleted(!row.classList.contains('customer-deleted'));
  });
  setDeleted(false);
  row.insertCell().appendChild(btn);

  document.getElementById('customerTableBody').appendChild(row);
  return row;
}

// Open settings dialog
async function openSettings() {
  try {
    // Load current config
    const result = await window.electronAPI.getConfig();

    if (result.success && result.config) {
      // Config tab
      document.getElementById('apiUrl').value = result.config.Url || '';
      document.getElementById('clientId').value = result.config.ClientId || '';

      // Show placeholder dots if secret exists, otherwise leave empty
      const clientSecretInput = document.getElementById('clientSecret');
      if (result.config.EncSecret) {
        clientSecretInput.placeholder = '••••••••••••••••';
      } else {
        clientSecretInput.placeholder = 'Enter Client Secret';
      }
      clientSecretInput.value = ''; // Never show actual secret

      document.getElementById('portalUrl').value = result.config.PortalUrl || '';
      document.getElementById('sharePointAdminUrl').value = result.config.SharePointAdminUrl || '';
      document.getElementById('secretExpiry').value = result.config.SecretExpiry || '';
      document.getElementById('discoveryOutputPath').value = result.config.DiscoveryOutputPath || '';
      document.getElementById('vbuCsvPath').value = result.config.VbuCsvPath || '';
      document.getElementById('targetDomain').value = result.config.TargetDomain || 'ourvolaris.onmicrosoft.com';
      document.getElementById('tenantsFilePath').value = result.config.TenantsFilePath || '';

      // Load customers into table
      const customerTableBody = document.getElementById('customerTableBody');
      customerTableBody.innerHTML = '';

      const customers = result.config.Customers || [];
      customers.forEach(addCustomerRow);
      if (!customers.length) addCustomerRow();
    }

    document.getElementById('settingsDialog').classList.remove('hidden');
  } catch (error) {
    console.error('Error opening settings:', error);
    document.getElementById('settingsDialog').classList.remove('hidden');
  }
}

// Close settings dialog
function closeSettings() {
  document.getElementById('settingsDialog').classList.add('hidden');
}

// Save settings
async function saveSettings() {
  try {
    // Get existing config first
    const existingResult = await window.electronAPI.getConfig();
    const existingConfig = (existingResult.success && existingResult.config) ? existingResult.config : {};

    const apiUrl = document.getElementById('apiUrl').value.trim();
    const clientId = document.getElementById('clientId').value.trim();
    const clientSecret = document.getElementById('clientSecret').value.trim();
    const portalUrl = document.getElementById('portalUrl').value.trim();
    const sharePointAdminUrl = document.getElementById('sharePointAdminUrl').value.trim();
    const secretExpiry = document.getElementById('secretExpiry').value.trim();
    const discoveryOutputPath = document.getElementById('discoveryOutputPath').value.trim();
    const vbuCsvPath = document.getElementById('vbuCsvPath').value.trim();
    const targetDomain = document.getElementById('targetDomain').value.trim();
    const tenantsFilePath = document.getElementById('tenantsFilePath').value.trim();

    // Collect customer data from table
    const customerRows = document.querySelectorAll('#customerTableBody tr:not(.customer-deleted)');
    const customers = [];

    customerRows.forEach(row => {
      const prefix = row.querySelector('.customer-prefix').value.trim();
      const accountName = row.querySelector('.customer-account').value.trim();
      const domain = row.querySelector('.customer-domain')?.value.trim() || '';
      const spoUrl = row.querySelector('.customer-spo').value.trim();

      if (prefix) {
        customers.push({
          Prefix: prefix,
          AccountName: accountName,
          Domain: domain,
          SharePointAdminUrl: spoUrl
        });
      }
    });

    // Merge with existing config to preserve all fields
    const config = {
      ...existingConfig,  // Start with existing config
      Url: apiUrl,
      ClientId: clientId,
      PortalUrl: portalUrl,
      SharePointAdminUrl: sharePointAdminUrl,
      SecretExpiry: secretExpiry,
      DiscoveryOutputPath: discoveryOutputPath,
      VbuCsvPath: vbuCsvPath,
      TargetDomain: targetDomain,
      TenantsFilePath: tenantsFilePath,
      Customers: customers
    };

    // Only update secret if provided (will be encrypted by PowerShell)
    if (clientSecret) {
      config.ClientSecret = clientSecret;
    }

    console.log('Saving config:', config);

    const result = await window.electronAPI.saveConfig(config);

    if (result.success) {
      // No confirmation popup - closing the Settings box is the confirmation. Failures still alert.
      closeSettings();

      // Reload customer data in all views that cache it
      if (window._homeRefresh) window._homeRefresh();
      if (typeof loadMonitorProjects === 'function') loadMonitorProjects();
      if (typeof loadConnectionsCustomers === 'function') loadConnectionsCustomers();
    } else {
      alert(`Failed to save settings:\n${result.error}`);
    }
  } catch (error) {
    console.error('Error saving settings:', error);
    alert(`Error:\n${error.message}`);
  }
}

  // Test connection to Fly API
  async function testConnection() {
    const statusSpan = document.getElementById('connectionStatus');
    const testBtn = document.getElementById('testConnectionBtn');

    try {
      testBtn.disabled = true;
      statusSpan.textContent = 'Testing...';
      statusSpan.style.color = '#6c757d';

      const apiUrl = document.getElementById('apiUrl').value.trim();
      const clientId = document.getElementById('clientId').value.trim();
      const clientSecret = document.getElementById('clientSecret').value.trim();

      if (!apiUrl || !clientId) {
        statusSpan.textContent = '❌ Please fill in API URL and Client ID';
        statusSpan.style.color = '#dc3545';
        testBtn.disabled = false;
        return;
      }

      // Check if we have a saved secret or a new one
      const config = await window.electronAPI.getConfig();
      const hasExistingSecret = config.success && config.config && config.config.EncSecret;

      if (!clientSecret && !hasExistingSecret) {
        statusSpan.textContent = '❌ Please enter Client Secret';
        statusSpan.style.color = '#dc3545';
        testBtn.disabled = false;
        return;
      }

      // If a new secret is provided, save credentials first
      if (clientSecret) {
        const tempConfig = {
          Url: apiUrl,
          ClientId: clientId,
          ClientSecret: clientSecret
        };
        const saveResult = await window.electronAPI.saveConfig(tempConfig);
        if (!saveResult.success) {
          statusSpan.textContent = `❌ Failed to save credentials: ${saveResult.error}`;
          statusSpan.style.color = '#dc3545';
          testBtn.disabled = false;
          return;
        }
      } else {
        // Using existing secret, but need to save URL and ClientId in case they changed
        const tempConfig = {
          Url: apiUrl,
          ClientId: clientId
        };
        await window.electronAPI.saveConfig(tempConfig);
      }

      // Test the connection
      const result = await window.electronAPI.testConnection();

      if (result.success) {
        statusSpan.textContent = '✓ Connection successful';
        statusSpan.style.color = '#28a745';
      } else {
        statusSpan.textContent = `❌ ${result.error || 'Connection failed'}`;
        statusSpan.style.color = '#dc3545';
      }
    } catch (error) {
      statusSpan.textContent = `❌ Error: ${error.message}`;
      statusSpan.style.color = '#dc3545';
    } finally {
      testBtn.disabled = false;
    }
  }

// Wire up item detail modal close
document.addEventListener('DOMContentLoaded', () => {
  const itemOverlay = document.getElementById('itemDetailOverlay');
  document.getElementById('itemDetailClose')?.addEventListener('click', () => {
    itemOverlay?.classList.add('hidden');
  });
  itemOverlay?.addEventListener('click', (e) => {
    if (e.target === itemOverlay) itemOverlay.classList.add('hidden');
  });
});

// ── AvePoint Fly - Mapping Files (Generate-FlyMappingFiles.ps1) ──────────────
document.addEventListener('DOMContentLoaded', () => {
  const mfGenerateBtn = document.getElementById('mfGenerateBtn');
  if (!mfGenerateBtn) return;

  mfGenerateBtn.addEventListener('click', async () => {
    const workbookPath    = document.getElementById('mfWorkbookPath').value.trim();
    const destDomain      = document.getElementById('mfDestDomain').value.trim();
    const destSpoUrl      = document.getElementById('mfDestSpoUrl').value.trim();
    const templatesFolder = document.getElementById('mfTemplatesFolder').value.trim();
    const outputFolder    = document.getElementById('mfOutputFolder').value.trim();

    if (!workbookPath) { alert('Please browse for the assessment workbook.'); return; }
    if (!destDomain)   { alert('Please enter the destination domain.'); return; }
    if (!destSpoUrl)   { alert('Please enter the destination SPO base URL.'); return; }
    if (!outputFolder) { alert('Please browse for the folder to create the FLY folder in.'); return; }

    const logSection = document.getElementById('mfGenerateLog');
    const logOutput  = document.getElementById('mfGenerateLogPre');
    logSection.classList.remove('hidden');
    logOutput.textContent = '';

    mfGenerateBtn.disabled = true;
    mfGenerateBtn.textContent = 'Generating…';

    window.electronAPI.onPsOutput((text) => {
      logOutput.textContent += text;
      logOutput.scrollTop = logOutput.scrollHeight;
    });
    try {
      const args = [
        '-WorkbookPath', workbookPath,
        '-DestDomain',   destDomain,
        '-DestSpoUrl',   destSpoUrl,
        '-OutputFolder', outputFolder
      ];
      if (templatesFolder) { args.push('-FlyTemplatesFolder', templatesFolder); }
      const result = await runStreamingScript('Generate-FlyMappingFiles.ps1', args);
      logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
    } catch (err) {
      logOutput.textContent += `\nError: ${err.message || err}\n`;
    } finally {
      window.electronAPI.offPsOutput();
      mfGenerateBtn.disabled = false;
      mfGenerateBtn.textContent = '⚙ Generate Mapping Files';
    }
  });
});

// PowerShell Automation - needs to be called during DOMContentLoaded
// Initialize after DOM is ready
document.addEventListener('DOMContentLoaded', () => {
  const psCustomerPrefix    = document.getElementById('psCustomerPrefix');
  const psCreateProjectBtn  = document.getElementById('psCreateProjectBtn');
  const psImportMappingsBtn = document.getElementById('psImportMappingsBtn');
  const psCreateSitesBtn    = document.getElementById('psCreateSitesBtn');
  const psVerifyBtn         = document.getElementById('psVerifyBtn');
  const psPreScanBtn        = document.getElementById('psPreScanBtn');
  const psFullMigrBtn       = document.getElementById('psFullMigrBtn');
  const psIncrMigrBtn       = document.getElementById('psIncrMigrBtn');
  const psStartWorkflowBtn  = document.getElementById('psStartWorkflowBtn');
  const psStopJobsBtn       = document.getElementById('psStopJobsBtn');
  const psClearMappingsBtn  = document.getElementById('psClearMappingsBtn');
  const psViewDocsBtn       = document.getElementById('psViewDocsBtn');
  const connMappingsLog     = document.getElementById('connMappingsLog');
  const connMappingsLogPre  = document.getElementById('connMappingsLogPre');

  function appendConnLog(text) {
    if (!connMappingsLogPre) return;
    connMappingsLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    connMappingsLogPre.scrollTop = connMappingsLogPre.scrollHeight;
  }

  function showConnLog(clearFirst) {
    if (connMappingsLog) connMappingsLog.style.display = '';
    if (clearFirst && connMappingsLogPre) connMappingsLogPre.textContent = '';
    fitConnectionsLog();
  }

  const connWorkloadDefs = [
    { id: 'exchangeMapping',   workload: 'Exchange'   },
    { id: 'onedriveMapping',   workload: 'OneDrive'   },
    { id: 'sharepointMapping', workload: 'SharePoint' },
    { id: 'teamsMapping',      workload: 'Teams'      },
    { id: 'teamschatsMapping', workload: 'TeamChat'   },
    { id: 'groupsMapping',     workload: 'Groups'     },
  ];

  function getFilledWorkloads() {
    return connWorkloadDefs
      .map(w => ({ ...w, file: document.getElementById(w.id)?.value?.trim() }))
      .filter(w => w.file);
  }

  function getSelectedWorkloads() {
    return connWorkloadDefs
      .filter(w => document.getElementById(`wlChk-${w.workload}`)?.checked)
      .map(w => w.workload);
  }

  if (psCreateProjectBtn) {
    psCreateProjectBtn.addEventListener('click', async () => {
      const prefix = psCustomerPrefix?.value?.trim();
      if (!prefix) { alert('Please select a customer first.'); return; }

      const cfgResult = await window.electronAPI.getConfig();
      const cfg = cfgResult.success ? cfgResult.config : {};

      const sourceConnMap = {
        Exchange:   'OurVolaris - EXO',
        OneDrive:   'OurVolaris - OneDrive',
        SharePoint: 'OurVolaris - SPO',
        Teams:      'OurVolaris - MS Teams',
        TeamChat:   'OurVolaris - Teams Chats',
        Groups:     'OurVolaris - M365 Groups',
      };

      const customer = (cfg.Customers || []).find(c => c.Prefix === prefix);
      const customerDomain = customer?.Domain?.trim() || '';
      if (!customerDomain) {
        alert(`No domain found for customer "${prefix}".\n\nAdd the customer's domain in Settings → Customer.`);
        return;
      }

      psCreateProjectBtn.disabled = true;
      psCreateProjectBtn.textContent = 'Creating...';
      showConnLog(true);
      appendConnLog(`=== Creating Projects for ${prefix} ===\n\n`);

      window.electronAPI.onPsOutput(appendConnLog);
      try {
        for (const item of connWorkloadDefs) {
          const projectName = `${prefix} - ${item.workload}`;
          appendConnLog(`\n--- ${projectName} ---\n`);
          const result = await runStreamingScript('New-FlyProject.ps1', [
            '-ProjectName',      projectName,
            '-Workload',         item.workload,
            '-SourceConnection', sourceConnMap[item.workload],
            '-CustomerDomain',   customerDomain
          ]);
          appendConnLog(result.success ? `\n✓ Done\n` : `\n✗ Failed (exit ${result.code})\n`);
        }
        appendConnLog('\n=== Finished ===\n');
      } catch (err) {
        appendConnLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        psCreateProjectBtn.disabled = false;
        psCreateProjectBtn.textContent = '📁 Create Projects';
      }
    });
  }

  if (psImportMappingsBtn) {
    psImportMappingsBtn.addEventListener('click', async () => {
      const prefix = psCustomerPrefix?.value?.trim();
      if (!prefix) { alert('Please select a customer first.'); return; }

      const toImport = getFilledWorkloads();
      if (toImport.length === 0) { alert('Please browse for at least one mapping file.'); return; }

      psImportMappingsBtn.disabled = true;
      psImportMappingsBtn.textContent = 'Importing...';
      showConnLog(true);
      appendConnLog(`=== Importing Mappings for ${prefix} ===\n\n`);

      window.electronAPI.onPsOutput(appendConnLog);
      try {
        for (const item of toImport) {
          const projectName = `${prefix} - ${item.workload}`;
          appendConnLog(`\n--- ${item.workload} ---\n`);
          psImportMappingsBtn.textContent = `Importing ${item.workload}…`;
          const result = await runStreamingScript('Import-FlyMappings.ps1', [
            '-ProjectName', projectName,
            '-Workload',    item.workload,
            '-MappingFile', item.file
          ]);
          appendConnLog(result.success ? `\n✓ Done\n` : `\n✗ Failed (exit ${result.code})\n`);
        }
        appendConnLog('\n=== Finished ===\n');
      } catch (err) {
        appendConnLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        psImportMappingsBtn.disabled = false;
        psImportMappingsBtn.textContent = '📥 Import Mappings';
      }
    });
  }

  if (psCreateSitesBtn) {
    psCreateSitesBtn.addEventListener('click', async () => {
      const prefix = psCustomerPrefix?.value?.trim();
      if (!prefix) { alert('Please select a customer first.'); return; }

      const spFile = document.getElementById('sharepointMapping')?.value?.trim();
      if (!spFile) {
        alert('Please browse for the SharePoint mapping CSV file first.');
        return;
      }

      const cfgResult = await window.electronAPI.getConfig();
      const cfg = cfgResult.success ? cfgResult.config : {};
      const customer = (cfg.Customers || []).find(c => c.Prefix === prefix);
      const ownerEmail = customer?.AccountName?.trim();
      if (!ownerEmail) {
        alert(`No AccountName found for customer "${prefix}".\n\nAdd the destination admin email in Settings → Customer.`);
        return;
      }

      psCreateSitesBtn.disabled = true;
      psCreateSitesBtn.textContent = 'Creating Sites...';
      showConnLog(true);
      appendConnLog(`=== Create SharePoint Sites — ${prefix} ===\n`);
      appendConnLog(`Site owner: ${ownerEmail}\n\n`);

      window.electronAPI.onPsOutput(appendConnLog);
      try {
        const result = await runStreamingScript('New-SharePointSites.ps1', [
          '-MappingFile', spFile,
          '-SiteOwner',   ownerEmail
        ]);
        appendConnLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
        appendConnLog('\n=== Finished ===\n');
      } catch (err) {
        appendConnLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        psCreateSitesBtn.disabled = false;
        psCreateSitesBtn.textContent = '🌐 Create Sites';
      }
    });
  }

  async function runMigrationStage(stage, label, btn, originalLabel) {
    const prefix = psCustomerPrefix?.value?.trim();
    if (!prefix) { alert('Please select a customer first.'); return; }

    btn.disabled = true;
    btn.textContent = `${label}…`;
    showConnLog(true);
    appendConnLog(`=== ${label} — ${prefix} ===\n\n`);

    window.electronAPI.onPsOutput(appendConnLog);
    try {
      const args = ['-CustomerPrefix', prefix, '-Stage', stage];
      // Only pass -Workloads when a non-empty subset is explicitly ticked;
      // if nothing (or everything) is ticked, let the PS script run all workloads
      // and skip any projects that don't exist automatically.
      const selected = getSelectedWorkloads();
      if (selected.length > 0 && selected.length < connWorkloadDefs.length) {
        args.push('-Workloads', selected.join(','));
      }
      const result = await runStreamingScript('Start-FlyMigrationStage.ps1', args);
      appendConnLog(result.success ? `\n✓ Done\n` : `\n✗ Failed (exit ${result.code})\n`);
      appendConnLog('\n=== Finished ===\n');
    } catch (err) {
      appendConnLog(`\nError: ${err.message || err}\n`);
    } finally {
      window.electronAPI.offPsOutput();
      btn.disabled = false;
      btn.textContent = originalLabel;
    }
  }

  if (psVerifyBtn) {
    psVerifyBtn.addEventListener('click', () =>
      runMigrationStage('Verify', 'Verify', psVerifyBtn, '✓ Verify'));
  }

  if (psPreScanBtn) {
    psPreScanBtn.addEventListener('click', () =>
      runMigrationStage('PreScan', 'Pre-Scan', psPreScanBtn, '🔍 Pre-Scan'));
  }

  if (psFullMigrBtn) {
    psFullMigrBtn.addEventListener('click', () =>
      runMigrationStage('FullMigration', 'Full Migration', psFullMigrBtn, '▶ Full'));
  }

  if (psIncrMigrBtn) {
    psIncrMigrBtn.addEventListener('click', () =>
      runMigrationStage('IncrementalMigration', 'Incremental Migration', psIncrMigrBtn, '↺ Incremental'));
  }

  if (psStopJobsBtn) {
    psStopJobsBtn.addEventListener('click', async () => {
      const prefix = psCustomerPrefix?.value?.trim();
      if (!prefix) { alert('Please select a customer first.'); return; }
      if (!confirm(`Stop all in-progress jobs for "${prefix}"?`)) return;

      psStopJobsBtn.disabled = true;
      psStopJobsBtn.textContent = 'Stopping…';
      showConnLog(true);
      appendConnLog(`=== Stop Jobs — ${prefix} ===\n\n`);

      window.electronAPI.onPsOutput(appendConnLog);
      try {
        const args = ['-CustomerPrefix', prefix];
        const selected = getSelectedWorkloads();
        if (selected.length > 0 && selected.length < connWorkloadDefs.length) {
          args.push('-Workloads', selected.join(','));
        }
        const result = await runStreamingScript('Stop-FlyMigrationStage.ps1', args);
        appendConnLog(result.success ? `\n✓ Done\n` : `\n✗ Failed (exit ${result.code})\n`);
        appendConnLog('\n=== Finished ===\n');
      } catch (err) {
        appendConnLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        psStopJobsBtn.disabled = false;
        psStopJobsBtn.textContent = '⏹ Stop Jobs';
      }
    });
  }

  if (psStartWorkflowBtn) {
    psStartWorkflowBtn.addEventListener('click', async () => {
      const prefix = psCustomerPrefix?.value?.trim();
      if (!prefix) { alert('Please select a customer first.'); return; }

      const toRun = getFilledWorkloads();
      if (toRun.length === 0) { alert('Please browse for at least one mapping file.'); return; }

      const cfgResult2 = await window.electronAPI.getConfig();
      const cfg2 = cfgResult2.success ? cfgResult2.config : {};
      const wfCustomer = (cfg2.Customers || []).find(c => c.Prefix === prefix);
      const wfDomain = wfCustomer?.Domain?.trim() || '';

      psStartWorkflowBtn.disabled = true;
      psStartWorkflowBtn.textContent = 'Running...';
      showConnLog(true);
      appendConnLog(`=== Full Migration Workflow for ${prefix} ===\n\n`);

      window.electronAPI.onPsOutput(appendConnLog);
      try {
        for (const item of toRun) {
          appendConnLog(`\n--- ${item.workload} ---\n`);
          psStartWorkflowBtn.textContent = `Running ${item.workload}…`;
          const wfArgs = [
            '-CustomerPrefix', prefix,
            '-Workload',       item.workload,
            '-MappingFile',    item.file
          ];
          if (wfDomain) { wfArgs.push('-CustomerDomain', wfDomain); }
          const result = await runStreamingScript('Start-FlyMigrationWorkflow.ps1', wfArgs);
          appendConnLog(result.success ? `\n✓ Done\n` : `\n✗ Failed (exit ${result.code})\n`);
        }
        appendConnLog('\n=== Finished ===\n');
      } catch (err) {
        appendConnLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        psStartWorkflowBtn.disabled = false;
        psStartWorkflowBtn.textContent = '🚀 Full Workflow';
      }
    });
  }

  if (psClearMappingsBtn) {
    psClearMappingsBtn.addEventListener('click', () => {
      connWorkloadDefs.forEach(w => {
        const el = document.getElementById(w.id);
        if (el) el.value = '';
      });
      if (connMappingsLogPre) connMappingsLogPre.textContent = '';
      if (connMappingsLog)    connMappingsLog.style.display = 'none';
    });
  }

  if (psViewDocsBtn) {
    psViewDocsBtn.addEventListener('click', async () => {
      try {
        await window.electronAPI.openExternal('https://docs.avepoint.com/fly/');
      } catch (error) {
        alert(`Error opening documentation: ${error.message}`);
      }
    });
  }

  // App Registration handlers
  const appRegTenantId = document.getElementById('appRegTenantId');
  const appRegName = document.getElementById('appRegName');
  const createAppRegBtn = document.getElementById('createAppRegBtn');
  const viewAppRegDocsBtn = document.getElementById('viewAppRegDocsBtn');
  const appRegStatus = document.getElementById('appRegStatus');

  const appRegLog    = document.getElementById('appRegLog');
  const appRegLogPre = document.getElementById('appRegLogPre');

  function appendAppRegLog(text) {
    if (!appRegLogPre) return;
    const clean = text.replace(/\x1b\[[0-9;]*m/g, '');
    // Detect ##OPEN_FILE:<path>## signal from the PS script and open via Electron
    const fileMarker = clean.match(/##OPEN_FILE:(.+?)##/);
    if (fileMarker) {
      window.electronAPI.openFile(fileMarker[1].trim());
      appRegLogPre.textContent += clean.replace(/##OPEN_FILE:.+?##/g, '').replace(/^\n/, '');
    } else {
      appRegLogPre.textContent += clean;
    }
    appRegLogPre.scrollTop = appRegLogPre.scrollHeight;
  }

  if (createAppRegBtn) {
    createAppRegBtn.addEventListener('click', async () => {
      const tenantId = appRegTenantId.value.trim();
      const appName = appRegName.value.trim();

      if (!tenantId) {
        alert('Please enter the Destination Tenant ID');
        return;
      }

      if (!appName) {
        alert('Please enter an Application Name');
        return;
      }

      const confirmed = confirm(
        `Create Azure AD App Registration?\n\n` +
        `Tenant ID: ${tenantId}\n` +
        `App Name: ${appName}\n\n` +
        `This will:\n` +
        `1. Show a device code in PowerShell window\n` +
        `2. You visit https://microsoft.com/devicelogin\n` +
        `3. Enter the code to authenticate\n` +
        `4. Create app in Azure AD\n` +
        `5. Configure Graph & SharePoint permissions\n` +
        `6. Generate Client ID & Secret\n\n` +
        `You must be Global Admin or Application Admin.\n\n` +
        `Continue?`
      );
      if (!confirmed) return;

      createAppRegBtn.disabled = true;
      createAppRegBtn.textContent = 'Creating...';

      if (appRegLog)    { appRegLog.style.display = 'block'; }
      if (appRegLogPre) { appRegLogPre.textContent = ''; }
      appRegStatus.style.display = 'block';
      appRegStatus.style.color = '#6c757d';
      appRegStatus.textContent = '⏳ Running — device code will appear in the log below. Copy it and visit https://microsoft.com/devicelogin';

      appendAppRegLog('Starting app registration...\n\n');

      // Stream output line-by-line so the device code appears immediately
      window.electronAPI.onPsOutput((data) => appendAppRegLog(data));

      try {
        const result = await runStreamingScript('New-AzureAppRegistration.ps1', [
          '-TenantId', tenantId,
          '-AppName', appName,
          '-SkipSavePrompt'
        ]);

        if (result.success) {
          appendAppRegLog('\n✓ Completed successfully.\n');
          appRegStatus.style.color = '#28a745';
          appRegStatus.textContent = '✓ App registration created — see log above for credentials.';
        } else {
          appendAppRegLog('\n✗ Failed (exit code ' + result.code + ').\n');
          appRegStatus.style.color = '#dc3545';
          appRegStatus.textContent = '✗ Failed — see log above for details.';
        }
      } catch (error) {
        appendAppRegLog('\n✗ Error: ' + (error.message || error) + '\n');
        appRegStatus.style.color = '#dc3545';
        appRegStatus.textContent = `✗ Error: ${error.message || error}`;
      } finally {
        window.electronAPI.offPsOutput();
        createAppRegBtn.disabled = false;
        createAppRegBtn.textContent = '🚀 Create App Registration';
      }
    });
  }

  if (viewAppRegDocsBtn) {
    viewAppRegDocsBtn.addEventListener('click', async () => {
      try {
        await window.electronAPI.openExternal('https://docs.avepoint.com/fly/user_guide/migration/get_started_with_fly_migration/create_an_azure_ad_application.htm');
      } catch (error) {
        alert(`Error opening documentation: ${error.message}`);
      }
    });
  }

  // AOS Setup handlers
  const aosDisplayNameInput = document.getElementById('aosDisplayName');
  if (aosDisplayNameInput) {
    aosDisplayNameInput.addEventListener('input', () => {
      const pn = document.getElementById('aosProfileName');
      if (pn && (!pn.value || pn.value.endsWith(' App'))) {
        pn.value = aosDisplayNameInput.value.trim() ? aosDisplayNameInput.value.trim() + ' App' : '';
      }
    });
  }

  // ── Step 1: Assign Exchange Administrator role ────────────────────────────
  const aosAddExchangeAdminBtn = document.getElementById('aosAddExchangeAdminBtn');
  if (aosAddExchangeAdminBtn) {
    aosAddExchangeAdminBtn.addEventListener('click', async () => {
      const upn = (document.getElementById('aosExchangeAdminUpn') || {}).value?.trim();
      if (!upn) { alert('Enter the UPN of the account to assign the Exchange Administrator role to.'); return; }

      const logDiv = document.getElementById('aosExchangeAdminLog');
      const logPre = document.getElementById('aosExchangeAdminLogPre');
      if (logDiv) logDiv.style.display = 'block';
      if (logPre) logPre.textContent = '';

      aosAddExchangeAdminBtn.disabled = true;
      aosAddExchangeAdminBtn.textContent = 'Assigning…';

      window.electronAPI.onPsOutput((data) => {
        if (logPre) {
          logPre.textContent += data.replace(/\x1b\[[0-9;]*m/g, '');
          logPre.scrollTop = logPre.scrollHeight;
        }
      });
      try {
        const result = await runStreamingScript('Add-ExchangeAdmin.ps1', ['-UPN', upn]);
        if (logPre) logPre.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        if (logPre) logPre.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        aosAddExchangeAdminBtn.disabled = false;
        aosAddExchangeAdminBtn.textContent = 'Assign Role';
      }
    });
  }

  const aosLog    = document.getElementById('aosLog');
  const aosLogPre = document.getElementById('aosLogPre');

  function appendAosLog(text) {
    if (!aosLogPre) return;
    aosLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    aosLogPre.scrollTop = aosLogPre.scrollHeight;
  }

  function showAosStatus(msg, type) {
    const el = document.getElementById('aosStatus');
    if (!el) return;
    el.style.display = 'block';
    el.style.color = type === 'error' ? '#dc3545' : type === 'warning' ? '#856404' : '#0064b4';
    el.textContent = msg;
  }

  function aosGetFields() {
    return {
      displayName: (document.getElementById('aosDisplayName') || {}).value?.trim() || '',
      searchCode:  (document.getElementById('aosSearchCode')  || {}).value?.trim() || '',
      profileName: (document.getElementById('aosProfileName') || {}).value?.trim() || ''
    };
  }

  const aosSignInBtn = document.getElementById('aosSignInBtn');
  if (aosSignInBtn) {
    aosSignInBtn.addEventListener('click', async () => {
      const { displayName, searchCode, profileName } = aosGetFields();
      if (!displayName || !searchCode) {
        showAosStatus('Enter Display Name and Search Code first.', 'warning');
        return;
      }
      aosSignInBtn.disabled = true;
      aosSignInBtn.textContent = 'Signing in...';
      if (aosLog)    { aosLog.style.display = 'block'; }
      if (aosLogPre) { aosLogPre.textContent = ''; }
      showAosStatus('Opening browser for AOS sign-in...', 'info');
      appendAosLog('Starting sign-in...\n\n');
      window.electronAPI.onPsOutput((data) => appendAosLog(data));
      try {
        await window.electronAPI.saveSharedConfig({ TenantName: displayName, TenantSearch: searchCode, AppProfileName: profileName });
        const result = await runStreamingScript('Aos-SignIn.ps1');
        if (result.success) {
          appendAosLog('\n✓ Sign-in complete.\n');
          showAosStatus('✓ Signed in. Session saved.', 'info');
        } else {
          appendAosLog('\n✗ Sign-in failed (exit code ' + result.code + ').\n');
          showAosStatus('✗ Sign-in failed — see log above.', 'error');
        }
      } catch (error) {
        appendAosLog('\n✗ Error: ' + (error.message || error) + '\n');
        showAosStatus('Error: ' + (error.message || error), 'error');
      } finally {
        window.electronAPI.offPsOutput();
        aosSignInBtn.disabled = false;
        aosSignInBtn.textContent = '🔐 Sign in to AOS';
      }
    });
  }

  const aosRunSetupBtn = document.getElementById('aosRunSetupBtn');
  if (aosRunSetupBtn) {
    aosRunSetupBtn.addEventListener('click', async () => {
      const { displayName, searchCode, profileName } = aosGetFields();
      if (!displayName || !searchCode || !profileName) {
        showAosStatus('Please fill in all three fields before running setup.', 'warning');
        return;
      }
      aosRunSetupBtn.disabled = true;
      aosRunSetupBtn.textContent = 'Running...';
      if (aosLog)    { aosLog.style.display = 'block'; }
      if (aosLogPre) { aosLogPre.textContent = ''; }
      showAosStatus('Browser automation running — approve any consent prompts that appear.', 'info');
      appendAosLog('Starting app profile setup...\n\n');
      window.electronAPI.onPsOutput((data) => appendAosLog(data));
      try {
        await window.electronAPI.saveSharedConfig({ TenantName: displayName, TenantSearch: searchCode, AppProfileName: profileName });
        const result = await runStreamingScript('Aos-Setup.ps1');
        if (result.success) {
          appendAosLog('\n✓ Setup complete.\n');
          showAosStatus('✓ App profile created and consent granted.', 'info');
        } else {
          appendAosLog('\n✗ Setup failed (exit code ' + result.code + ').\n');
          showAosStatus('✗ Setup failed — see log above.', 'error');
        }
      } catch (error) {
        appendAosLog('\n✗ Error: ' + (error.message || error) + '\n');
        showAosStatus('Error: ' + (error.message || error), 'error');
      } finally {
        window.electronAPI.offPsOutput();
        aosRunSetupBtn.disabled = false;
        aosRunSetupBtn.textContent = '🚀 Create App Profile & Grant Consent';
      }
    });
  }

  // --- dead code kept for reference, remove this block if aosTestConnectionBtn no longer exists ---
  const aosTestConnectionBtn = document.getElementById('aosTestConnectionBtn');
  const aosConnectionStatus  = document.getElementById('aosConnectionStatus');
  if (aosTestConnectionBtn) {
    aosTestConnectionBtn.addEventListener('click', async () => {
      aosTestConnectionBtn.disabled = true;
      aosTestConnectionBtn.textContent = 'Testing...';
      aosConnectionStatus.style.display = 'block';
      aosConnectionStatus.style.color = '#6c757d';
      aosConnectionStatus.textContent = '⏳ Testing connection...';

      try {
        const result = await window.electronAPI.testConnection();

        if (result.success) {
          aosConnectionStatus.style.color = '#28a745';
          aosConnectionStatus.textContent = '✓ Connection successful';
        } else {
          aosConnectionStatus.style.color = '#dc3545';
          aosConnectionStatus.textContent = `❌ ${result.error || 'Connection failed'}`;
        }
      } catch (error) {
        aosConnectionStatus.style.color = '#dc3545';
        aosConnectionStatus.textContent = `❌ Error: ${error.message}`;
      } finally {
        aosTestConnectionBtn.disabled = false;
        aosTestConnectionBtn.textContent = '🔌 Test Connection';
      }
    });
  }

});

// ── Misc Scripts handlers ─────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {

  // ── Provision OneDrives ───────────────────────────────────────────────────
  const provisionOneDriveBtn      = document.getElementById('provisionOneDriveBtn');
  const checkOneDriveStatusBtn    = document.getElementById('checkOneDriveStatusBtn');
  const onedriveTenantUrl         = document.getElementById('onedriveTenantUrl');
  const onedriveAdHocUrl          = document.getElementById('onedriveAdHocUrl');
  const onedriveMappingFile       = document.getElementById('onedriveMappingFile');
  const onedriveColumnOverride    = document.getElementById('onedriveColumnOverride');
  const onedriveWhatIf            = document.getElementById('onedriveWhatIf');
  const onedriveExportClean       = document.getElementById('onedriveExportClean');
  const onedriveExportCleanBrowse = document.getElementById('onedriveExportCleanBrowse');
  const provisionOneDriveLog      = document.getElementById('provisionOneDriveLog');
  const provisionOneDriveLogPre   = document.getElementById('provisionOneDriveLogPre');

  function appendProvLog(text) {
    if (!provisionOneDriveLogPre) return;
    provisionOneDriveLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    provisionOneDriveLogPre.scrollTop = provisionOneDriveLogPre.scrollHeight;
  }

  if (provisionOneDriveBtn) {
    provisionOneDriveBtn.addEventListener('click', async () => {
      const adminUrl = onedriveAdHocUrl?.value?.trim() || onedriveTenantUrl?.value?.trim();
      const mapFile  = onedriveMappingFile?.value?.trim();
      if (!adminUrl) { alert('Please select an SPO Admin URL or enter a one-off URL.'); return; }
      if (!mapFile)  { alert('Please browse for a mapping file.'); return; }

      provisionOneDriveBtn.disabled = true;
      provisionOneDriveBtn.textContent = 'Running…';
      if (provisionOneDriveLog) provisionOneDriveLog.style.display = '';
      if (provisionOneDriveLogPre) provisionOneDriveLogPre.textContent = '';

      const args = ['-MappingFile', mapFile, '-AdminUrl', adminUrl];
      const col  = onedriveColumnOverride?.value?.trim();
      if (col) args.push('-Column', col);
      if (onedriveWhatIf?.checked) args.push('-WhatIf');

      window.electronAPI.onPsOutput(appendProvLog);
      try {
        const result = await runStreamingScript('Provision-OneDrives.ps1', args);
        appendProvLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendProvLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        provisionOneDriveBtn.disabled = false;
        provisionOneDriveBtn.textContent = '▶ Start Provisioning';
      }
    });
  }

  if (onedriveExportCleanBrowse) {
    onedriveExportCleanBrowse.addEventListener('click', async () => {
      const mapFile = onedriveMappingFile?.value?.trim() || '';
      const defaultName = mapFile
        ? mapFile.replace(/(\.[^.]+)$/, '_clean$1')
        : 'mapping_clean.csv';
      const result = await window.electronAPI.showSaveDialog({
        defaultPath: defaultName,
        filters: [{ name: 'CSV Files', extensions: ['csv'] }, { name: 'All Files', extensions: ['*'] }]
      });
      if (!result.canceled && result.filePath) {
        onedriveExportClean.value = result.filePath;
      }
    });
  }

  if (checkOneDriveStatusBtn) {
    checkOneDriveStatusBtn.addEventListener('click', async () => {
      const adminUrl = onedriveAdHocUrl?.value?.trim() || onedriveTenantUrl?.value?.trim();
      const mapFile  = onedriveMappingFile?.value?.trim();
      if (!adminUrl) { alert('Please select an SPO Admin URL or enter a one-off URL.'); return; }
      if (!mapFile)  { alert('Please browse for a mapping file.'); return; }

      checkOneDriveStatusBtn.disabled = true;
      provisionOneDriveBtn.disabled   = true;
      checkOneDriveStatusBtn.textContent = 'Checking…';
      if (provisionOneDriveLog) provisionOneDriveLog.style.display = '';
      if (provisionOneDriveLogPre) provisionOneDriveLogPre.textContent = '';

      const args = ['-MappingFile', mapFile, '-AdminUrl', adminUrl];
      const col  = onedriveColumnOverride?.value?.trim();
      if (col) args.push('-Column', col);
      const exportPath = onedriveExportClean?.value?.trim();
      if (exportPath) args.push('-ExportCleanCsv', exportPath);

      window.electronAPI.onPsOutput(appendProvLog);
      try {
        const result = await runStreamingScript('Check-OneDriveStatus.ps1', args);
        appendProvLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendProvLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        checkOneDriveStatusBtn.disabled = false;
        provisionOneDriveBtn.disabled   = false;
        checkOneDriveStatusBtn.textContent = 'Check Status';
      }
    });
  }

  // ── Tenant Baseline Config ────────────────────────────────────────────────
  const baselineRunBtn       = document.getElementById('baselineRunBtn');
  const baselineAdminUpn      = document.getElementById('baselineAdminUpn');
  const baselineBreakGlassUpn = document.getElementById('baselineBreakGlassUpn');
  const baselineLogPre        = document.getElementById('baselineLogPre');

  function appendBaselineLog(text) {
    if (!baselineLogPre) return;
    baselineLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    baselineLogPre.scrollTop = baselineLogPre.scrollHeight;
  }

  if (baselineRunBtn) {
    baselineRunBtn.addEventListener('click', async () => {
      const adminUpn = baselineAdminUpn?.value?.trim();
      if (!adminUpn) { alert('Please enter the Exchange Online admin UPN.'); return; }

      baselineRunBtn.disabled = true;
      baselineRunBtn.textContent = 'Running…';
      if (baselineLogPre) baselineLogPre.textContent = '';

      // -Restarted skips the script's self-relaunch/process-kill logic so it
      // runs inline in this already-clean pwsh child process and streams here.
      const args = ['-Restarted', '-AdminUPN', adminUpn];
      const breakGlassUpn = baselineBreakGlassUpn?.value?.trim();
      if (breakGlassUpn) args.push('-BreakGlassUpn', breakGlassUpn);

      window.electronAPI.onPsOutput(appendBaselineLog);
      try {
        const result = await runStreamingScript('Invoke-TenantBaseline.ps1', args);
        appendBaselineLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendBaselineLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        baselineRunBtn.disabled = false;
        baselineRunBtn.textContent = '▶ Run Baseline Config';
      }
    });
  }

  // ── Deduplicate Inventory ─────────────────────────────────────────────────
  const deduplicateRunBtn   = document.getElementById('deduplicateRunBtn');
  const deduplicateWorkbook = document.getElementById('deduplicateWorkbook');
  const deduplicateLogPre   = document.getElementById('deduplicateLogPre');

  function appendDeduplicateLog(text) {
    if (!deduplicateLogPre) return;
    deduplicateLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    deduplicateLogPre.scrollTop = deduplicateLogPre.scrollHeight;
  }

  if (deduplicateRunBtn) {
    deduplicateRunBtn.addEventListener('click', async () => {
      const workbook = deduplicateWorkbook?.value?.trim();
      if (!workbook) { alert('Please browse for a discovery workbook.'); return; }

      deduplicateRunBtn.disabled = true;
      deduplicateRunBtn.textContent = 'Running…';
      if (deduplicateLogPre) deduplicateLogPre.textContent = '';

      const args = ['-SourceWorkbook', workbook];

      window.electronAPI.onPsOutput(appendDeduplicateLog);
      try {
        const result = await runStreamingScript('Deduplicate-Inventory.ps1', args);
        appendDeduplicateLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendDeduplicateLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        deduplicateRunBtn.disabled = false;
        deduplicateRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Purge Deleted SPO Sites ───────────────────────────────────────────────
  const purgeSpoRunBtn     = document.getElementById('purgeSpoRunBtn');
  const purgeSpoMappingFile = document.getElementById('purgeSpoMappingFile');
  const purgeSpoLogPre     = document.getElementById('purgeSpoLogPre');

  if (purgeSpoRunBtn) {
    purgeSpoRunBtn.addEventListener('click', async () => {
      const mappingFile = purgeSpoMappingFile?.value?.trim();
      if (!mappingFile) { alert('Please browse for the SharePoint mapping CSV file.'); return; }

      purgeSpoRunBtn.disabled = true;
      purgeSpoRunBtn.textContent = 'Purging…';
      if (purgeSpoLogPre) purgeSpoLogPre.textContent = '';

      const appendLog = text => {
        if (!purgeSpoLogPre) return;
        purgeSpoLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
        purgeSpoLogPre.scrollTop = purgeSpoLogPre.scrollHeight;
      };

      window.electronAPI.onPsOutput(appendLog);
      try {
        const result = await runStreamingScript('Remove-DeletedSharePointSites.ps1', [
          '-MappingFile', mappingFile
        ]);
        appendLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        purgeSpoRunBtn.disabled = false;
        purgeSpoRunBtn.textContent = '🗑 Purge Deleted Sites';
      }
    });
  }

  // ── Restore Proxy Addresses ───────────────────────────────────────────────
  const restoreProxyRunBtn = document.getElementById('restoreProxyRunBtn');
  if (restoreProxyRunBtn) {
    restoreProxyRunBtn.addEventListener('click', async () => {
      const folder         = document.getElementById('restoreProxyDiscoveryFolder').value.trim();
      const domain         = document.getElementById('restoreProxyDomain').value.trim();
      const customerPrefix = document.getElementById('restoreProxyCustomerPrefix').value.trim();
      const doSMTP         = document.getElementById('restoreProxySMTP').checked;
      const doSIP          = document.getElementById('restoreProxySIP').checked;
      const doX500         = document.getElementById('restoreProxyX500').checked;
      const whatIf         = document.getElementById('restoreProxyWhatIf').checked;

      if (!folder) { alert('Please select a discovery folder.'); return; }
      if (!doSMTP && !doSIP && !doX500) { alert('Select at least one address type to restore.'); return; }

      const logSection = document.getElementById('restoreProxyLog');
      const logOutput  = document.getElementById('restoreProxyLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      restoreProxyRunBtn.disabled = true;
      restoreProxyRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder];
      if (domain) args.push('-Domain', domain);
      if (customerPrefix) args.push('-CustomerPrefix', customerPrefix);
      if (!doSMTP) args.push('-SkipSMTP');
      if (!doSIP)  args.push('-SkipSIP');
      if (doX500)  args.push('-IncludeX500');
      if (whatIf)  args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Restore-ProxyAddresses.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        restoreProxyRunBtn.disabled = false;
        restoreProxyRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Post Migration - Restore Team Memberships ───────────────────────────────
  const restoreTeamMembershipsRunBtn = document.getElementById('restoreTeamMembershipsRunBtn');
  if (restoreTeamMembershipsRunBtn) {
    restoreTeamMembershipsRunBtn.addEventListener('click', async () => {
      const membershipCsv = document.getElementById('restoreTeamMembershipsCsv').value.trim();
      const domain         = document.getElementById('restoreTeamMembershipsDomain').value.trim();
      const mappingCsv      = document.getElementById('restoreTeamMembershipsMappingCsv').value.trim();
      const customerPrefix  = document.getElementById('restoreTeamMembershipsCustomerPrefix').value.trim();
      const tenantId        = document.getElementById('restoreTeamMembershipsTenantId').value.trim();
      const sendInvite       = document.getElementById('restoreTeamMembershipsSendInvite').checked;
      const whatIf           = document.getElementById('restoreTeamMembershipsWhatIf').checked;

      if (!membershipCsv) { alert('Please select the membership CSV.'); return; }
      if (!domain)         { alert('Please enter the domain that migrated away.'); return; }

      const logSection = document.getElementById('restoreTeamMembershipsLog');
      const logOutput  = document.getElementById('restoreTeamMembershipsLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      restoreTeamMembershipsRunBtn.disabled = true;
      restoreTeamMembershipsRunBtn.textContent = 'Running…';

      const args = ['-MembershipCsv', membershipCsv, '-Domain', domain];
      if (mappingCsv)     args.push('-MappingCsv', mappingCsv);
      if (customerPrefix) args.push('-CustomerPrefix', customerPrefix);
      if (tenantId)       args.push('-TenantId', tenantId);
      if (sendInvite)     args.push('-SendInvitationEmail');
      if (whatIf)         args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Restore-DomainTeamMemberships.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        restoreTeamMembershipsRunBtn.disabled = false;
        restoreTeamMembershipsRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Post Migration - Enable Baseline Conditional Access Policies ──────────
  const enableCaRunBtn = document.getElementById('enableCaRunBtn');
  if (enableCaRunBtn) {
    enableCaRunBtn.addEventListener('click', async () => {
      const tenantId              = document.getElementById('enableCaTenantId').value.trim();
      const breakGlassUpn         = document.getElementById('enableCaBreakGlassUpn').value.trim();
      const enforce               = document.getElementById('enableCaEnforce').checked;
      const disableSecurityDefs   = document.getElementById('enableCaDisableSecurityDefaults').checked;
      const force                 = document.getElementById('enableCaForce').checked;
      const whatIf                = document.getElementById('enableCaWhatIf').checked;

      if (enforce && !breakGlassUpn && !force) {
        alert('Enforce with no break-glass account will be refused by the script. Enter a break-glass UPN, untick Enforce (report-only), or tick Force.');
        return;
      }

      const logSection = document.getElementById('enableCaLog');
      const logOutput  = document.getElementById('enableCaLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      enableCaRunBtn.disabled = true;
      enableCaRunBtn.textContent = 'Running…';

      const args = [];
      if (tenantId)            args.push('-TenantId', tenantId);
      if (breakGlassUpn)       args.push('-BreakGlassUpn', breakGlassUpn);
      if (enforce)             args.push('-Enforce');
      if (disableSecurityDefs) args.push('-DisableSecurityDefaults');
      if (force)               args.push('-Force');
      if (whatIf)              args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Enable-BaselineCAPolicies.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        enableCaRunBtn.disabled = false;
        enableCaRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Discovery - Refresh SharePoint Sites Cache ───────────────────────────────
  const refreshSpoSitesCacheBtn = document.getElementById('refreshSpoSitesCacheBtn');
  if (refreshSpoSitesCacheBtn) {
    refreshSpoSitesCacheBtn.addEventListener('click', async () => {
      const url = document.getElementById('cacheSharePointAdminUrl').value.trim();
      if (!url) { alert('Please enter the SPO Admin URL.'); return; }

      const logSection = document.getElementById('refreshSpoSitesCacheLog');
      const logOutput  = document.getElementById('refreshSpoSitesCacheLogPre');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      refreshSpoSitesCacheBtn.disabled = true;
      refreshSpoSitesCacheBtn.textContent = 'Running…';

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Update-SharePointSitesCache.ps1', ['-SharePointAdminUrl', url]);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        refreshSpoSitesCacheBtn.disabled = false;
        refreshSpoSitesCacheBtn.textContent = '▶ Refresh SharePoint Sites Cache';
      }
    });
  }

  // ── Migration - Create Target DLs ────────────────────────────────────────────
  const newDgsRunBtn = document.getElementById('newDgsRunBtn');
  if (newDgsRunBtn) {
    newDgsRunBtn.addEventListener('click', async () => {
      const folder         = document.getElementById('newDgsDiscoveryFolder').value.trim();
      const customerPrefix = document.getElementById('newDgsCustomerPrefix').value.trim();
      const mappingCsv     = document.getElementById('newDgsMappingCsv').value.trim();
      const whatIf          = document.getElementById('newDgsWhatIf').checked;

      if (!folder)         { alert('Please select the discovery folder.'); return; }
      if (!customerPrefix) { alert('Please select a customer.'); return; }

      const logSection = document.getElementById('newDgsLog');
      const logOutput  = document.getElementById('newDgsLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      newDgsRunBtn.disabled = true;
      newDgsRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder, '-CustomerPrefix', customerPrefix];
      if (mappingCsv) args.push('-MappingCsv', mappingCsv);
      if (whatIf)     args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('New-DistributionGroups.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        newDgsRunBtn.disabled = false;
        newDgsRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Migration - Update Target DL Domain ──────────────────────────────────────
  const updateDgDomainRunBtn = document.getElementById('updateDgDomainRunBtn');
  if (updateDgDomainRunBtn) {
    updateDgDomainRunBtn.addEventListener('click', async () => {
      const folder         = document.getElementById('updateDgDomainDiscoveryFolder').value.trim();
      const customerPrefix = document.getElementById('updateDgDomainCustomerPrefix').value.trim();
      const whatIf          = document.getElementById('updateDgDomainWhatIf').checked;

      if (!folder)         { alert('Please select the discovery folder.'); return; }
      if (!customerPrefix) { alert('Please select a customer.'); return; }

      const logSection = document.getElementById('updateDgDomainLog');
      const logOutput  = document.getElementById('updateDgDomainLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      updateDgDomainRunBtn.disabled = true;
      updateDgDomainRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder, '-CustomerPrefix', customerPrefix];
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Update-DistributionGroupDomain.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        updateDgDomainRunBtn.disabled = false;
        updateDgDomainRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Misc Scripts - Add DL Members ───────────────────────────────────────────
  const addDgMembersRunBtn = document.getElementById('addDgMembersRunBtn');
  if (addDgMembersRunBtn) {
    addDgMembersRunBtn.addEventListener('click', async () => {
      const folder         = document.getElementById('addDgMembersDiscoveryFolder').value.trim();
      const customerPrefix = document.getElementById('addDgMembersCustomerPrefix').value.trim();
      const mappingCsv     = document.getElementById('addDgMembersMappingCsv').value.trim();
      const whatIf          = document.getElementById('addDgMembersWhatIf').checked;

      if (!folder)         { alert('Please select the discovery folder.'); return; }
      if (!customerPrefix) { alert('Please select a customer.'); return; }

      const logSection = document.getElementById('addDgMembersLog');
      const logOutput  = document.getElementById('addDgMembersLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      addDgMembersRunBtn.disabled = true;
      addDgMembersRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder, '-CustomerPrefix', customerPrefix];
      if (mappingCsv) args.push('-MappingCsv', mappingCsv);
      if (whatIf)     args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Add-DistributionGroupMembers.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        addDgMembersRunBtn.disabled = false;
        addDgMembersRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Misc Scripts - Distribution Group External Senders ─────────────────────
  const dlExternalSendersRunBtn = document.getElementById('dlExternalSendersRunBtn');
  if (dlExternalSendersRunBtn) {
    dlExternalSendersRunBtn.addEventListener('click', async () => {
      const commit   = document.getElementById('dlExternalSendersCommit').checked;
      const csvPath  = document.getElementById('dlExternalSendersCsvPath').value.trim();
      const tenant   = document.getElementById('dlExternalSendersTenant').value.trim();
      const override = document.getElementById('dlExternalSendersTenantOverride').value.trim();
      const tenantDomain = override || tenant;

      const logSection = document.getElementById('dlExternalSendersLog');
      const logOutput  = document.getElementById('dlExternalSendersLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      dlExternalSendersRunBtn.disabled = true;
      dlExternalSendersRunBtn.textContent = 'Running…';

      const args = [];
      if (commit)       args.push('-Commit');
      if (csvPath)      args.push('-CsvPath', csvPath);
      if (tenantDomain) args.push('-TenantDomain', tenantDomain);

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Set-DistributionGroupExternalSenders.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        dlExternalSendersRunBtn.disabled = false;
        dlExternalSendersRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Set Teams Owners ──────────────────────────────────────────────────────
  const setTeamsOwnersBtn  = document.getElementById('setTeamsOwnersBtn');
  const teamsOwnerUpn      = document.getElementById('teamsOwnerUpn');
  const teamsCsvFile       = document.getElementById('teamsCsvFile');
  const teamsWhatIf        = document.getElementById('teamsWhatIf');
  const teamsOwnersLog     = document.getElementById('teamsOwnersLog');
  const teamsOwnersLogPre  = document.getElementById('teamsOwnersLogPre');

  function appendTeamsLog(text) {
    if (!teamsOwnersLogPre) return;
    teamsOwnersLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    teamsOwnersLogPre.scrollTop = teamsOwnersLogPre.scrollHeight;
  }

  if (setTeamsOwnersBtn) {
    setTeamsOwnersBtn.addEventListener('click', async () => {
      const ownerUpn = teamsOwnerUpn?.value?.trim();
      const csvFile  = teamsCsvFile?.value?.trim();
      if (!ownerUpn) { alert('Please enter the owner UPN.'); return; }
      if (!csvFile)  { alert('Please browse for a CSV file.'); return; }

      setTeamsOwnersBtn.disabled = true;
      setTeamsOwnersBtn.textContent = 'Running…';
      if (teamsOwnersLog) teamsOwnersLog.style.display = '';
      if (teamsOwnersLogPre) teamsOwnersLogPre.textContent = '';

      const args = ['-CsvFile', csvFile, '-OwnerUpn', ownerUpn];
      if (teamsWhatIf?.checked) args.push('-WhatIf');

      window.electronAPI.onPsOutput(appendTeamsLog);
      try {
        const result = await runStreamingScript('Set-TeamsOwners-Run.ps1', args);
        appendTeamsLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendTeamsLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        setTeamsOwnersBtn.disabled = false;
        setTeamsOwnersBtn.textContent = '▶ Add Owner';
      }
    });
  }

  // ── Invite External Users ─────────────────────────────────────────────────
  const inviteExternalRunBtn   = document.getElementById('inviteExternalRunBtn');
  const inviteExternalCsvFile  = document.getElementById('inviteExternalCsvFile');
  const inviteExternalGroups   = document.getElementById('inviteExternalTargetGroups');
  const inviteExternalTenantId = document.getElementById('inviteExternalTenantId');
  const inviteExternalSendEmail = document.getElementById('inviteExternalSendEmail');
  const inviteExternalWhatIf   = document.getElementById('inviteExternalWhatIf');
  const inviteExternalLog      = document.getElementById('inviteExternalLog');
  const inviteExternalLogPre   = document.getElementById('inviteExternalLogPre');

  function appendInviteExternalLog(text) {
    if (!inviteExternalLogPre) return;
    inviteExternalLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    inviteExternalLogPre.scrollTop = inviteExternalLogPre.scrollHeight;
  }

  if (inviteExternalRunBtn) {
    inviteExternalRunBtn.addEventListener('click', async () => {
      const csvFile = inviteExternalCsvFile?.value?.trim();
      const groups  = inviteExternalGroups?.value?.trim();
      const tenantId = inviteExternalTenantId?.value?.trim();
      if (!csvFile) { alert('Please browse for the external users CSV.'); return; }

      inviteExternalRunBtn.disabled = true;
      inviteExternalRunBtn.textContent = 'Opening…';
      if (inviteExternalLog) inviteExternalLog.style.display = '';
      if (inviteExternalLogPre) inviteExternalLogPre.textContent = '';

      const args = ['-CsvFile', csvFile];
      if (groups)   args.push('-TargetGroups', groups);
      if (tenantId) args.push('-TenantId', tenantId);
      if (inviteExternalSendEmail?.checked) args.push('-SendInvitationEmail');
      if (inviteExternalWhatIf?.checked)    args.push('-WhatIf');

      // Runs in its own PowerShell window, not streamed here — Connect-MgGraph's interactive
      // browser sign-in can't complete in the app's headless child process, and device-code
      // sign-in is blocked on this tenant. The new window gives that flow a real console.
      try {
        const result = await window.electronAPI.launchScript('Invite-externalUsers.ps1', args);
        if (result?.success) {
          appendInviteExternalLog('A PowerShell window has opened for Invite External Users.\n');
          appendInviteExternalLog('Complete the sign-in and watch the run there — output is not mirrored here.\n');
          appendInviteExternalLog(`Results CSV is written to ...\\OneDrive - Andy White\\Contracts\\Jolera\\Migrations\\Logs\\InviteExternalUsers-*.csv\n`);
        } else {
          appendInviteExternalLog(`\n✗ Could not open the window: ${result?.error || 'unknown error'}\n`);
        }
      } catch (err) {
        appendInviteExternalLog(`\nError: ${err.message || err}\n`);
      } finally {
        inviteExternalRunBtn.disabled = false;
        inviteExternalRunBtn.textContent = '▶ Invite & Add';
      }
    });
  }

  // ── Tenant License Report ─────────────────────────────────────────────────
  const tenantLicensesRunBtn = document.getElementById('tenantLicensesRunBtn');
  const tenantLicensesCsvFile = document.getElementById('tenantLicensesCsvFile');
  const tenantLicensesLogPre = document.getElementById('tenantLicensesLogPre');

  function appendTenantLicensesLog(text) {
    if (!tenantLicensesLogPre) return;
    const clean = text.replace(/\x1b\[[0-9;]*m/g, '');
    // Detect ##OPEN_FILE:<path>## signal from the PS script and open via Electron —
    // pops the finished CSV report open on screen (same convention as App Registration).
    const fileMarker = clean.match(/##OPEN_FILE:(.+?)##/);
    if (fileMarker) {
      window.electronAPI.openFile(fileMarker[1].trim());
      tenantLicensesLogPre.textContent += clean.replace(/##OPEN_FILE:.+?##/g, '').replace(/^\n/, '');
    } else {
      tenantLicensesLogPre.textContent += clean;
    }
    tenantLicensesLogPre.scrollTop = tenantLicensesLogPre.scrollHeight;
  }

  if (tenantLicensesRunBtn) {
    tenantLicensesRunBtn.addEventListener('click', async () => {
      const processAll = document.getElementById('tenantLicensesProcessAll')?.checked;

      tenantLicensesRunBtn.disabled = true;
      tenantLicensesRunBtn.textContent = 'Running…';
      if (tenantLicensesLogPre) tenantLicensesLogPre.textContent = '';

      // Script uses hardcoded default path, only pass -ProcessAll if checked
      const args = [];
      if (processAll) {
        args.push('-ProcessAll');
      }

      window.electronAPI.onPsOutput(appendTenantLicensesLog);
      try {
        const result = await runStreamingScript('Get-TenantLicenseReport.ps1', args);
        appendTenantLicensesLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendTenantLicensesLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        tenantLicensesRunBtn.disabled = false;
        tenantLicensesRunBtn.textContent = '▶ Run Check Licenses';
      }
    });
  }

  // ── Check Baseline Status ───────────────────────────────────────────────
  const baselineStatusRunBtn = document.getElementById('baselineStatusRunBtn');
  const baselineStatusLogPre = document.getElementById('baselineStatusLogPre');

  function appendBaselineStatusLog(text) {
    if (!baselineStatusLogPre) return;
    const clean = text.replace(/\x1b\[[0-9;]*m/g, '');
    const fileMarker = clean.match(/##OPEN_FILE:(.+?)##/);
    if (fileMarker) {
      window.electronAPI.openFile(fileMarker[1].trim());
      baselineStatusLogPre.textContent += clean.replace(/##OPEN_FILE:.+?##/g, '').replace(/^\n/, '');
    } else {
      baselineStatusLogPre.textContent += clean;
    }
    baselineStatusLogPre.scrollTop = baselineStatusLogPre.scrollHeight;
  }

  if (baselineStatusRunBtn) {
    baselineStatusRunBtn.addEventListener('click', async () => {
      baselineStatusRunBtn.disabled = true;
      baselineStatusRunBtn.textContent = 'Running…';
      if (baselineStatusLogPre) baselineStatusLogPre.textContent = '';

      const args = [];

      window.electronAPI.onPsOutput(appendBaselineStatusLog);
      try {
        const result = await runStreamingScript('Check-TenantBaselineStatus.ps1', args);
        appendBaselineStatusLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendBaselineStatusLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        baselineStatusRunBtn.disabled = false;
        baselineStatusRunBtn.textContent = '▶ Run Baseline Status Check';
      }
    });
  }

  // ── Clear Employee ID (On-Prem AD) ────────────────────────────────────────
  const clearEmployeeIdRunBtn = document.getElementById('clearEmployeeIdRunBtn');
  const clearEmployeeIdCsvFile = document.getElementById('clearEmployeeIdCsvFile');
  const clearEmployeeIdWhatIf = document.getElementById('clearEmployeeIdWhatIf');
  const clearEmployeeIdLogPre = document.getElementById('clearEmployeeIdLogPre');

  function appendClearEmployeeIdLog(text) {
    if (!clearEmployeeIdLogPre) return;
    clearEmployeeIdLogPre.textContent += text.replace(/\x1b\[[0-9;]*m/g, '');
    clearEmployeeIdLogPre.scrollTop = clearEmployeeIdLogPre.scrollHeight;
  }

  if (clearEmployeeIdRunBtn) {
    clearEmployeeIdRunBtn.addEventListener('click', async () => {
      const csvFile = clearEmployeeIdCsvFile?.value?.trim();
      if (!csvFile) { alert('Please browse for the AvePoint mapping CSV file.'); return; }

      clearEmployeeIdRunBtn.disabled = true;
      clearEmployeeIdRunBtn.textContent = 'Running…';
      if (clearEmployeeIdLogPre) clearEmployeeIdLogPre.textContent = '';

      const args = ['-MappingFile', csvFile];
      if (clearEmployeeIdWhatIf?.checked) args.push('-WhatIf');

      window.electronAPI.onPsOutput(appendClearEmployeeIdLog);
      try {
        const result = await runStreamingScript('Clear-EmployeeId.ps1', args);
        appendClearEmployeeIdLog(result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`);
      } catch (err) {
        appendClearEmployeeIdLog(`\nError: ${err.message || err}\n`);
      } finally {
        window.electronAPI.offPsOutput();
        clearEmployeeIdRunBtn.disabled = false;
        clearEmployeeIdRunBtn.textContent = '▶ Clear Employee ID';
      }
    });
  }

  // ── Reports → redirect to Monitor ────────────────────────────────────────
  const reportsGoToMonitorBtn = document.getElementById('reportsGoToMonitorBtn');
  if (reportsGoToMonitorBtn) {
    reportsGoToMonitorBtn.addEventListener('click', () => {
      switchView('avepoint-monitor');
    });
  }

  // ── Remove Domain — browse & run ──────────────────────────────────────────
  const removeBrowseBtn = document.getElementById('removeBrowseBtn');
  if (removeBrowseBtn) {
    removeBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({ properties: ['openDirectory'] });
      if (result && !result.canceled && result.filePaths.length > 0) {
        document.getElementById('removeDiscoveryFolder').value = result.filePaths[0];
      }
    });
  }

  const removeRunBtn = document.getElementById('removeRunBtn');
  if (removeRunBtn) {
    removeRunBtn.addEventListener('click', async () => {
      const folder    = document.getElementById('removeDiscoveryFolder').value.trim();
      const oldDomain = document.getElementById('removeOldDomain').value.trim();
      const newDomain = document.getElementById('removeNewDomain').value.trim();
      const whatIf    = document.getElementById('removeWhatIf').checked;
      const checked   = [...document.querySelectorAll('.remove-section:checked')].map(cb => cb.value);

      if (!folder)    { alert('Please select a Discovery folder.'); return; }
      if (!oldDomain) { alert('Please enter the Old Domain (rename from).'); return; }
      if (!newDomain) { alert('Please enter the New Domain (rename to).'); return; }
      if (checked.length === 0) { alert('Please select at least one object type.'); return; }

      const logSection = document.getElementById('removeLog');
      const logOutput  = document.getElementById('removeLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      removeRunBtn.disabled = true;
      removeRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder, '-OldDomain', oldDomain, '-NewDomain', newDomain,
                    '-Sections', checked.join(',')];
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Rename-DomainObjects.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        removeRunBtn.disabled = false;
        removeRunBtn.textContent = '▶ Rename Domain';
      }
    });
  }

  // ── Update On-Prem UPNs ───────────────────────────────────────────────────
  const onpremCsvBrowseBtn = document.getElementById('onpremCsvBrowseBtn');
  if (onpremCsvBrowseBtn) {
    onpremCsvBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({ properties: ['openDirectory'] });
      if (!result.canceled && result.filePaths.length > 0) {
        document.getElementById('onpremCsvFolder').value = result.filePaths[0];
      }
    });
  }

  const onpremRunBtn = document.getElementById('onpremRunBtn');
  if (onpremRunBtn) {
    onpremRunBtn.addEventListener('click', async () => {
      const folder = document.getElementById('onpremCsvFolder').value.trim();
      const src    = document.getElementById('onpremSourceDomain').value.trim();
      const tgt    = document.getElementById('onpremTargetDomain').value.trim();
      const whatIf = document.getElementById('onpremWhatIf').checked;

      if (!folder) { alert('Please select a CSV folder.'); return; }
      if (!src || !tgt) { alert('Please enter both source and target domains.'); return; }

      const logSection = document.getElementById('onpremLog');
      const logOutput  = document.getElementById('onpremLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      onpremRunBtn.disabled = true;
      onpremRunBtn.textContent = 'Running…';

      const args = ['-CSVFolder', folder, '-SourceDomain', src, '-TargetDomain', tgt];
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Update-OnPremUPN.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        onpremRunBtn.disabled = false;
        onpremRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Update Cloud UPNs ─────────────────────────────────────────────────────
  const cloudRunBtn = document.getElementById('cloudRunBtn');
  if (cloudRunBtn) {
    cloudRunBtn.addEventListener('click', async () => {
      const oldDomain = document.getElementById('cloudOldDomain').value.trim();
      const newDomain = document.getElementById('cloudNewDomain').value.trim();
      const whatIf    = document.getElementById('cloudWhatIf').checked;

      if (!oldDomain || !newDomain) { alert('Please enter both old and new domains.'); return; }

      const logSection = document.getElementById('cloudLog');
      const logOutput  = document.getElementById('cloudLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      cloudRunBtn.disabled = true;
      cloudRunBtn.textContent = 'Running…';

      const args = ['-OldDomain', oldDomain, '-NewDomain', newDomain];
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Update-UPN.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        cloudRunBtn.disabled = false;
        cloudRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Hide from Address Book ────────────────────────────────────────────────
  const hideBrowseBtn = document.getElementById('hideBrowseBtn');
  if (hideBrowseBtn) {
    hideBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({ properties: ['openDirectory'] });
      if (!result.canceled && result.filePaths.length > 0) {
        document.getElementById('hideDiscoveryFolder').value = result.filePaths[0];
      }
    });
  }

  const hideRunBtn = document.getElementById('hideRunBtn');
  if (hideRunBtn) {
    hideRunBtn.addEventListener('click', async () => {
      const folder = document.getElementById('hideDiscoveryFolder').value.trim();
      const whatIf = document.getElementById('hideWhatIf').checked;

      if (!folder) { alert('Please select a discovery folder.'); return; }

      const logSection = document.getElementById('hideLog');
      const logOutput  = document.getElementById('hideLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      hideRunBtn.disabled = true;
      hideRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder];
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Hide-AddressBook.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        hideRunBtn.disabled = false;
        hideRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Remove Alias Addresses ────────────────────────────────────────────────
  const aliasBrowseBtn = document.getElementById('aliasBrowseBtn');
  if (aliasBrowseBtn) {
    aliasBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({ properties: ['openDirectory'] });
      if (!result.canceled && result.filePaths.length > 0) {
        document.getElementById('aliasDiscoveryFolder').value = result.filePaths[0];
      }
    });
  }

  const aliasRunBtn = document.getElementById('aliasRunBtn');
  if (aliasRunBtn) {
    aliasRunBtn.addEventListener('click', async () => {
      const folder         = document.getElementById('aliasDiscoveryFolder').value.trim();
      const domain         = document.getElementById('aliasDomain').value.trim();
      const removeAliases  = document.getElementById('aliasRemoveAliases').checked;
      const removeSIP      = document.getElementById('aliasRemoveSIP').checked;
      const checkExo       = document.getElementById('aliasCheckExo').checked;
      const whatIf         = document.getElementById('aliasWhatIf').checked;

      if (!folder) { alert('Please select a discovery folder.'); return; }
      if (!removeAliases && !removeSIP) { alert('Select at least one address type to remove.'); return; }

      const logSection = document.getElementById('aliasLog');
      const logOutput  = document.getElementById('aliasLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      aliasRunBtn.disabled = true;
      aliasRunBtn.textContent = 'Running…';

      const args = ['-DiscoveryFolder', folder];
      if (!removeAliases) args.push('-SkipAliases');
      if (!removeSIP)     args.push('-SkipSIP');
      if (domain) args.push('-Domain', domain);
      if (checkExo) args.push('-CheckExchangeOnline');
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Remove-AliasAddresses.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        aliasRunBtn.disabled = false;
        aliasRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── SIP / IM Addresses — mode toggle ──────────────────────────────────────
  const sipModeEl = document.getElementById('sipMode');
  if (sipModeEl) {
    const sipToggle = () => {
      const isRemove = sipModeEl.value === 'Remove';
      document.getElementById('sipNewDomainGroup').style.display = isRemove ? 'none' : '';
    };
    sipModeEl.addEventListener('change', sipToggle);
    sipToggle();
  }

  // ── SIP / IM Addresses — run ───────────────────────────────────────────────
  const sipRunBtn = document.getElementById('sipRunBtn');
  if (sipRunBtn) {
    sipRunBtn.addEventListener('click', async () => {
      const mode      = document.getElementById('sipMode').value;
      const oldDomain = document.getElementById('sipOldDomain').value.trim();
      const newDomain = document.getElementById('sipNewDomain').value.trim();
      const whatIf    = document.getElementById('sipWhatIf').checked;

      if (!oldDomain) { alert('Please enter the old domain.'); return; }
      if (mode === 'Replace' && !newDomain) { alert('Please enter the new domain.'); return; }

      const logSection = document.getElementById('sipLog');
      const logOutput  = document.getElementById('sipLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      sipRunBtn.disabled = true;
      sipRunBtn.textContent = 'Running…';

      const args = ['-OldDomain', oldDomain, '-Mode', mode];
      if (mode === 'Replace') {
        args.push('-NewDomain', newDomain);
      }
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Update-SIPDomain.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        sipRunBtn.disabled = false;
        sipRunBtn.textContent = '▶ Run';
      }
    });
  }

  // ── Retire Devices ────────────────────────────────────────────────────────
  const retireFolderBrowseBtn = document.getElementById('retireFolderBrowseBtn');
  if (retireFolderBrowseBtn) {
    retireFolderBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({ properties: ['openDirectory'] });
      if (result && !result.canceled && result.filePaths.length > 0) {
        document.getElementById('retireDiscoveryFolder').value = result.filePaths[0];
      }
    });
  }

  const retireCsvBrowseBtn = document.getElementById('retireCsvBrowseBtn');
  if (retireCsvBrowseBtn) {
    retireCsvBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({
        properties: ['openFile'],
        filters: [{ name: 'CSV files', extensions: ['csv'] }, { name: 'All files', extensions: ['*'] }]
      });
      if (result && !result.canceled && result.filePaths.length > 0) {
        document.getElementById('retireCsvFile').value = result.filePaths[0];
      }
    });
  }

  const retireRunBtn = document.getElementById('retireRunBtn');
  if (retireRunBtn) {
    retireRunBtn.addEventListener('click', async () => {
      const folder  = document.getElementById('retireDiscoveryFolder').value.trim();
      const csvFile = document.getElementById('retireCsvFile').value.trim();
      const domain  = document.getElementById('retireDomain').value.trim();
      const whatIf  = document.getElementById('retireWhatIf').checked;

      if (!folder && !csvFile) { alert('Please select a Discovery folder or CSV file.'); return; }
      if (!domain) { alert('Tenant Domain is not set.\n\nSet it in Settings (⚙) > Discovery tab — without it, sign-in lands in your own home tenant, not the customer\'s, and every update fails with Request_ResourceNotFound.'); return; }

      const logSection = document.getElementById('retireLog');
      const logOutput  = document.getElementById('retireLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      retireRunBtn.disabled = true;
      retireRunBtn.textContent = 'Running…';

      const args = [];
      if (csvFile)  args.push('-CsvFile', csvFile);
      else          args.push('-DiscoveryFolder', folder);
      args.push('-Domain', domain);
      if (whatIf)   args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Retire-Devices.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        retireRunBtn.disabled = false;
        retireRunBtn.textContent = '▶ Retire Devices';
      }
    });
  }

  // ── Check M365 Domain References ─────────────────────────────────────
  const checkCloudRunBtn = document.getElementById('checkCloudRunBtn');
  if (checkCloudRunBtn) {
    checkCloudRunBtn.addEventListener('click', async () => {
      const domain = document.getElementById('checkCloudDomain').value.trim();
      const targetDomain = document.getElementById('checkCloudTargetDomain').value.trim();
      const logPath = document.getElementById('checkCloudLog').value.trim();
      const apply = document.getElementById('checkCloudApply').checked;

      if (!domain) { alert('Please enter the domain to check.'); return; }
      if (!targetDomain) { alert('Please enter the target domain.'); return; }

      const logSection = document.getElementById('checkCloudLog');
      const logOutput = document.getElementById('checkCloudLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      checkCloudRunBtn.disabled = true;
      checkCloudRunBtn.textContent = 'Running…';

      const args = ['-OldDomain', domain, '-NewDomain', targetDomain];
      if (logPath) args.push('-LogPath', logPath);
      if (apply) args.push('-Apply');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Remove-DomainDependants.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        checkCloudRunBtn.disabled = false;
        checkCloudRunBtn.textContent = '▶ Check M365';
      }
    });
  }

  // ── Check AD Domain References ─────────────────────────────────────
  const checkADRunBtn = document.getElementById('checkADRunBtn');
  if (checkADRunBtn) {
    checkADRunBtn.addEventListener('click', async () => {
      const csvPath = document.getElementById('checkADCsv').value.trim();
      const domain = document.getElementById('checkADDomain').value.trim();
      const targetDomain = document.getElementById('checkADTargetDomain').value.trim();
      const logPath = document.getElementById('checkADLog').value.trim();
      const apply = document.getElementById('checkADApply').checked;

      if (!csvPath) { alert('Please select an AD discovery CSV file.'); return; }
      if (!domain) { alert('Please enter the domain to check.'); return; }
      if (!targetDomain) { alert('Please enter the target domain.'); return; }

      const logSection = document.getElementById('checkADLog');
      const logOutput = document.getElementById('checkADLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      checkADRunBtn.disabled = true;
      checkADRunBtn.textContent = 'Running…';

      const args = ['-CsvPath', csvPath, '-OldDomain', domain, '-NewDomain', targetDomain];
      if (logPath) args.push('-LogPath', logPath);
      if (apply) args.push('-Apply');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Check-ADDomainReferences.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Done\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        checkADRunBtn.disabled = false;
        checkADRunBtn.textContent = '▶ Check AD';
      }
    });
  }

  // ── Remove Entra Users (last resort) ─────────────────────────────────────
  const entraRemoveBrowseBtn = document.getElementById('entraRemoveBrowseBtn');
  if (entraRemoveBrowseBtn) {
    entraRemoveBrowseBtn.addEventListener('click', async () => {
      const result = await window.electronAPI.showOpenDialog({ properties: ['openDirectory'] });
      if (result && !result.canceled && result.filePaths.length > 0) {
        document.getElementById('entraRemoveOutputFolder').value = result.filePaths[0];
      }
    });
  }

  const entraRemoveRunBtn = document.getElementById('entraRemoveRunBtn');
  if (entraRemoveRunBtn) {
    entraRemoveRunBtn.addEventListener('click', async () => {
      const domain       = document.getElementById('entraRemoveDomain').value.trim();
      const outputFolder = document.getElementById('entraRemoveOutputFolder').value.trim();
      const whatIf       = document.getElementById('entraRemoveWhatIf').checked;

      if (!domain) { alert('Please enter the domain to target.'); return; }

      const logSection = document.getElementById('entraRemoveLog');
      const logOutput  = document.getElementById('entraRemoveLogOutput');
      logSection.classList.remove('hidden');
      logOutput.textContent = '';

      entraRemoveRunBtn.disabled = true;
      entraRemoveRunBtn.textContent = 'Running…';

      const args = ['-Domain', domain];
      if (outputFolder) args.push('-OutputFolder', outputFolder);
      if (whatIf) args.push('-WhatIf');

      window.electronAPI.onPsOutput((text) => {
        logOutput.textContent += text;
        logOutput.scrollTop = logOutput.scrollHeight;
      });
      try {
        const result = await runStreamingScript('Remove-EntraUsers.ps1', args);
        logOutput.textContent += result.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${result.code})\n`;
      } catch (err) {
        logOutput.textContent += `\nError: ${err.message || err}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        entraRemoveRunBtn.disabled = false;
        entraRemoveRunBtn.textContent = '▶ Export & Remove';
      }
    });
  }

  // ── Workflow step navigation buttons ──────────────────────────────────────
  document.querySelectorAll('.workflow-nav-btn[data-view]').forEach((btn) => {
    btn.addEventListener('click', () => switchView(btn.getAttribute('data-view')));
  });

  // ══════════════════════════════════════════════════════════════════════════
  // FLY EXECUTIVE BRIEF  (VGMigrations\FlyBrief\Invoke-FlyBriefs.ps1)
  // ══════════════════════════════════════════════════════════════════════════
  const generateFlyBriefBtn = document.getElementById('generateFlyBriefBtn');
  const flyBriefLog = document.getElementById('flyBriefLog');
  const flyBriefLogOutput = document.getElementById('flyBriefLogOutput');
  const downloadFlyBriefBtn = document.getElementById('downloadFlyBriefBtn');
  const openFlyBriefBtn = document.getElementById('openFlyBriefBtn');
  const flyBriefPreview = document.getElementById('flyBriefPreview');
  const flyBriefPreviewContent = document.getElementById('flyBriefPreviewContent');
  const flyEsc = (s) => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const flyNum = (n) => (typeof n === 'number' ? n.toLocaleString() : '-');

  if (generateFlyBriefBtn) {
    generateFlyBriefBtn.addEventListener('click', async () => {
      const customerPrefix = document.getElementById('flyBriefCustomer').value.trim();
      if (!customerPrefix) { alert('Please select a customer'); return; }
      if (!(await ensureCurrentBuild())) { alert('The Migration Toolkit has been updated. Close the app completely and reopen it, then generate the brief again.'); return; }
      // The brief is titled with the customer prefix; internal email domains are detected from FLY's data.
      // (Settings → Customers AccountName is the admin sign-in and Domain a tenant prefix - neither fits.)
      const options = {
        customerPrefix,
        outputPath: document.getElementById('flyBriefOutputPath').value.trim(),
        exportFolder: getFlyReportsFolder(customerPrefix),   // downloaded reports, if a folder was set on the TechTeam screen
        generatePdf: document.getElementById('flyBriefGeneratePdf').checked,
        autoOpen: document.getElementById('flyBriefAutoOpen').checked
      };

      flyBriefLog.classList.remove('hidden');
      flyBriefPreview.classList.add('hidden');
      downloadFlyBriefBtn.classList.add('hidden');
      openFlyBriefBtn.classList.add('hidden');
      flyBriefLogOutput.textContent = `Connecting to AvePoint FLY for "${customerPrefix}"...${options.exportFolder ? '\nUsing downloaded FLY reports from ' + options.exportFolder : ''}\n\n`;
      showFlyReportActions(flyBriefLog, [], 'flyBriefActions');
      generateFlyBriefBtn.disabled = true;
      generateFlyBriefBtn.textContent = 'Processing...';

      const stopBtn = document.getElementById('globalStopBtn');
      if (stopBtn) { stopBtn.disabled = false; stopBtn.textContent = '■ Stop Script'; stopBtn.style.display = 'inline-flex'; }
      window.electronAPI.onPsOutput((text) => {
        // Per-file paths aren't useful here - the all-areas brief is linked below when the run finishes
        const shown = text.split(/(?<=\n)/).filter(l => !/^\s*(PACK )?(HTML|PDF):\s/.test(l)).join('');
        if (!shown) return;
        flyBriefLogOutput.textContent += shown;
        flyBriefLogOutput.scrollTop = flyBriefLogOutput.scrollHeight;
      });

      try {
        const result = await window.electronAPI.generateFlyBrief(options);
        const briefs = result.briefs || [];
        const ok = briefs.filter(b => b.status === 'OK');
        const failed = briefs.filter(b => b.status !== 'OK');
        const pack = ok.find(b => b.workload === 'All');   // summary page + one page per area

        if (result.success) {
          flyBriefLogOutput.textContent += `\n✅ ${ok.length - (pack ? 1 : 0)} area brief(s) built${pack ? ' + the all-areas executive brief' : ''}${failed.length ? `, ${failed.length} failed` : ''}.\n`;
        } else {
          flyBriefLogOutput.textContent += `\n❌ ${result.error}\n`;
        }
        failed.forEach(b => { flyBriefLogOutput.textContent += `   ✗ ${b.project}: ${b.status}\n`; });
        showFlyReportActions(flyBriefLog, result.actions, 'flyBriefActions');
        flyBriefLogOutput.scrollTop = flyBriefLogOutput.scrollHeight;

        const firstPdf = (pack && pack.pdfPath) ? pack : ok.find(b => b.pdfPath);
        if (firstPdf) {
          downloadFlyBriefBtn.classList.remove('hidden');
          downloadFlyBriefBtn.setAttribute('data-pdf-path', firstPdf.pdfPath);
        }
        if (result.outputFolder) {
          openFlyBriefBtn.classList.remove('hidden');
          openFlyBriefBtn.setAttribute('data-output-path', result.outputFolder);
        }

        // Show only the all-areas brief; the per-area files are still written to the output folder.
        // If the combined brief failed, fall back to listing the area briefs so there is still something to open.
        const shownBriefs = pack ? [pack] : ok;
        if (shownBriefs.length) {
          let html = `<div style="font-size:12px;line-height:1.6;"><strong>${flyEsc(options.clientName || customerPrefix || 'Migration')}</strong> &middot; generated ${flyEsc(new Date().toLocaleString())}<br><br>`;
          shownBriefs.forEach(b => {
            const s = b.summary;
            html += b === pack
              ? `<div style="margin-bottom:12px;"><strong>All areas</strong> &mdash; executive brief for email (summary page + one page per area)`
              : `<div style="margin-bottom:12px;"><strong>${flyEsc(b.workload)}</strong> &mdash; ${flyEsc(b.project)}`;
            if (b.pdfPath) html += ` &middot; <a href="#" data-open-path="${flyEsc(b.pdfPath)}">PDF</a>`;
            if (b.htmlPath) html += ` &middot; <a href="#" data-open-path="${flyEsc(b.htmlPath)}">HTML</a>`;
            html += '<br>';
            if (b.source && b !== pack) html += `<span style="opacity:.7">Source: ${flyEsc(b.source)}</span><br>`;
            if (s && s.m) {
              html += `Mappings: ${flyNum(s.m.total)} total, ${flyNum(s.m.finished)} finished, ${flyNum(s.m.exceptions)} with exceptions, ${flyNum(s.m.failed)} failed<br>`;
              html += (s.source === 'api' ? '' : `Objects migrated: ${flyNum(s.m.ok)} &middot; `) + `Data: ${typeof s.m.gb === 'number' ? s.m.gb.toFixed(1) : '-'} GB<br>`;
              if (s.sec) html += `Permissions: ${flyNum(s.sec.ok)} / ${flyNum(s.sec.total)} OK<br>`;
              if (s.links) html += `Sharing links: ${flyNum(s.links.total)} total, ${flyNum(s.links.anyoneEdit)} "anyone can edit"<br>`;
            }
            html += '</div>';
          });
          html += '</div>';
          flyBriefPreviewContent.innerHTML = html;
          flyBriefPreviewContent.querySelectorAll('[data-open-path]').forEach(a => {
            a.addEventListener('click', (e) => { e.preventDefault(); window.electronAPI.openPath(a.dataset.openPath); });
          });
          flyBriefPreview.classList.remove('hidden');
        }
      } catch (err) {
        console.error('Generate FLY Brief error:', err);
        flyBriefLogOutput.textContent += `\n❌ Error: ${err.message}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        if (stopBtn) stopBtn.style.display = 'none';
        generateFlyBriefBtn.disabled = false;
        generateFlyBriefBtn.innerHTML = '<span class="btn-icon">📄</span> Generate Brief';
      }
    });
  }

  // ── Fly TechTeam Report: interactive drill-down HTML (no PDF), opened automatically by main.js ──
  const genTechBtn = document.getElementById('generateFlyTechBtn');
  const techCustSel = document.getElementById('flyTechCustomer');
  if (techCustSel) techCustSel.addEventListener('change', () => {
    document.getElementById('flyTechReportsFolder').value = getFlyReportsFolder(techCustSel.value);
  });
  // Executive Brief: say when a customer's downloaded reports folder (set on the TechTeam screen) will be used
  const briefCust = document.getElementById('flyBriefCustomer'), briefNote = document.getElementById('flyBriefReportsNote');
  const updateBriefNote = () => {
    const f = getFlyReportsFolder(briefCust.value);
    briefNote.textContent = f ? 'Using downloaded FLY reports from ' + f + ' (folder set on the Fly TechTeam Report screen). Reports older than 7 days are re-run in FLY.' : '';
    briefNote.classList.toggle('hidden', !f);
  };
  if (briefCust && briefNote) { briefCust.addEventListener('change', updateBriefNote); briefCust.addEventListener('input', updateBriefNote); }
  if (genTechBtn) {
    const techLog = document.getElementById('flyTechLog'), techOut = document.getElementById('flyTechLogOutput');
    const openTechBtn = document.getElementById('openFlyTechBtn'), openTechFolderBtn = document.getElementById('openFlyTechFolderBtn');
    genTechBtn.addEventListener('click', async () => {
      const customerPrefix = document.getElementById('flyTechCustomer').value.trim();
      if (!customerPrefix) { alert('Please select a customer'); return; }
      if (!(await ensureCurrentBuild())) { alert('The Migration Toolkit has been updated. Close the app completely and reopen it, then run the TechTeam report again.'); return; }
      const exportFolder = document.getElementById('flyTechReportsFolder').value.trim();
      setFlyReportsFolder(customerPrefix, exportFolder);   // remembered for this customer (TechTeam + Executive Brief)
      techLog.classList.remove('hidden');
      openTechBtn.classList.add('hidden'); openTechFolderBtn.classList.add('hidden');
      showFlyReportActions(techLog, [], 'flyTechActions');
      techOut.textContent = `Building the TechTeam report for "${customerPrefix}"${exportFolder ? ' from ' + exportFolder + ' + live FLY status' : ' from live FLY status'}...\n\n`;
      genTechBtn.disabled = true;
      const stopBtn = document.getElementById('globalStopBtn');
      if (stopBtn) { stopBtn.disabled = false; stopBtn.textContent = '■ Stop Script'; stopBtn.style.display = 'inline-flex'; }
      window.electronAPI.onPsOutput((text) => {
        // keep the log readable: drop the per-part progress lines of large multi-file reports
        const shown = text.split(/(?<=\n)/).filter(l => !/objects\(\d+\)\.csv:/.test(l)).join('');
        if (!shown) return;
        techOut.textContent += shown;
        techOut.scrollTop = techOut.scrollHeight;
      });
      try {
        const result = await window.electronAPI.generateFlyBrief({ customerPrefix, mode: 'tech', exportFolder });
        // only ever offer the TechTeam report itself (never an executive brief from the same run)
        const report = (result.briefs || []).find(b => b.status === 'OK' && b.workload === 'TechTeam' && b.htmlPath);
        if (result.success && report) {
          techOut.textContent += `\n✅ TechTeam report ready and opened in your browser:\n   ${report.htmlPath}\n`;
          openTechBtn.classList.remove('hidden'); openTechBtn.setAttribute('data-path', report.htmlPath);
        } else {
          techOut.textContent += `\n❌ ${result.error || 'The report was not built - see the log above.'}\n`;
        }
        if (result.outputFolder) { openTechFolderBtn.classList.remove('hidden'); openTechFolderBtn.setAttribute('data-path', result.outputFolder); }
        showFlyReportActions(techLog, result.actions, 'flyTechActions');
      } catch (err) {
        techOut.textContent += `\n❌ Error: ${err.message}\n`;
      } finally {
        window.electronAPI.offPsOutput();
        if (stopBtn) stopBtn.style.display = 'none';
        genTechBtn.disabled = false;
        techOut.scrollTop = techOut.scrollHeight;
      }
    });
    [openTechBtn, openTechFolderBtn].forEach(b => b && b.addEventListener('click', () => {
      const p = b.getAttribute('data-path'); if (p) window.electronAPI.openPath(p);
    }));
  }

  if (downloadFlyBriefBtn) {
    downloadFlyBriefBtn.addEventListener('click', () => {
      const p = downloadFlyBriefBtn.getAttribute('data-pdf-path');
      if (p) window.electronAPI.openPath(p);
    });
  }
  if (openFlyBriefBtn) {
    openFlyBriefBtn.addEventListener('click', () => {
      const p = openFlyBriefBtn.getAttribute('data-output-path');
      if (p) window.electronAPI.openPath(p);
    });
  }

});

// ── Migration › Device Tenant Move (VGMigrations\DeviceMigration) ─────────────────────────────
// 1. New-TenantMigrationMap.ps1 (streams)  2. New-DeviceMigrationPackage.ps1 (streams)
// 3. Start-DeviceMigrationLocal.ps1 (own elevated window, never -Commit) + war-room commands
document.addEventListener('DOMContentLoaded', () => {
  const view = document.getElementById('deviceMoveView');
  if (!view) return;
  const $ = id => document.getElementById(id);
  const val = id => $(id).value.trim();
  const SCRIPT = n => `DeviceMigration\\${n}`;
  const runBtns = [$('dmMapBtn'), $('dmPackageBtn')];
  let paths = { folder: '', output: '' };

  // Fields are remembered between sessions (a wave takes several days)
  const keep = [...view.querySelectorAll('.dm-keep')];
  for (const el of keep) {
    const v = localStorage.getItem(`dm.${el.id}`);
    if (v !== null) { if (el.type === 'checkbox') el.checked = v === '1'; else el.value = v; }
    el.addEventListener('change', () => { localStorage.setItem(`dm.${el.id}`, el.type === 'checkbox' ? (el.checked ? '1' : '0') : el.value); drawCommands(); });
    el.addEventListener('input', drawCommands);
  }
  const setVal = (id, v) => { $(id).value = v; localStorage.setItem(`dm.${id}`, v); };
  const mapInOutput = () => val('dmOutputFolder') ? `${val('dmOutputFolder').replace(/[\\/]+$/, '')}\\MigrationMap.json` : '';
  $('dmOutputFolder').addEventListener('change', () => { if (!val('dmMapPath') || /\\MigrationMap\.json$/i.test(val('dmMapPath'))) setVal('dmMapPath', mapInOutput()); });

  window.electronAPI.deviceMigrationPaths?.().then(p => {
    paths = p || paths;
    if (!val('dmOutputFolder') && paths.output) setVal('dmOutputFolder', paths.output);
    if (!val('dmMapPath')) setVal('dmMapPath', mapInOutput());
  }).catch(() => {});

  // The output holds tenant user data, so it must never sit inside the toolkit (the repo is public)
  function outputInsideToolkit() {
    const toolkit = paths.folder ? paths.folder.replace(/[\\/]DeviceMigration$/i, '').toLowerCase() : '';
    const out = val('dmOutputFolder').toLowerCase().replace(/[\\/]+$/, '');
    return toolkit && (out === toolkit || out.startsWith(toolkit + '\\'));
  }

  function switches() {
    const s = [];
    if ($('dmRestartIfInUse').checked) s.push('-RestartIfInUse');
    if ($('dmGrantLocalAdmin').checked) s.push('-GrantLocalAdmin');
    if ($('dmSkipAppReset').checked) s.push('-SkipAppReset');
    if ($('dmReboot').checked) s.push('-Reboot');
    return s;
  }
  function drawCommands() {
    const base = '.\\Invoke-DeviceTenantMigration.ps1';
    const opts = switches().filter(s => s !== '-RestartIfInUse' && s !== '-Reboot');
    $('dmCmdPreflight').textContent = base;
    $('dmCmdDry').textContent = [base, '-Mode Execute', ...opts].join(' ');
    $('dmCmdCommit').textContent = [base, '-Mode Execute', ...opts, ...($('dmReboot').checked ? ['-Reboot'] : []), '-Commit'].join(' ');
  }
  drawCommands();

  async function run(btn, script, args) {
    const log = $('dmLogOutput');
    $('dmLog').classList.remove('hidden');
    log.textContent = '';
    let all = '';
    const label = btn.textContent;
    runBtns.forEach(b => { b.disabled = true; });
    btn.textContent = 'Running…';
    window.electronAPI.onPsOutput(text => { all += text; log.textContent += text; log.scrollTop = log.scrollHeight; });
    try {
      const r = await runStreamingScript(SCRIPT(script), args);
      log.textContent += r.success ? '\n✓ Done\n' : `\n✗ Failed (exit ${r.code ?? r.error})\n`;
      return { ...r, text: all };
    } catch (err) {
      log.textContent += `\nError: ${err.message || err}\n`;
      return { success: false, text: all };
    } finally {
      window.electronAPI.offPsOutput();
      runBtns.forEach(b => { b.disabled = false; });
      btn.textContent = label;
      log.scrollTop = log.scrollHeight;
    }
  }

  $('dmMapBtn').addEventListener('click', async () => {
    const need = [['dmDeviceCsv', 'Device CSV'], ['dmUserMapCsv', 'User map CSV'], ['dmSourceTenant', 'Source tenant'], ['dmTargetTenant', 'Target tenant'], ['dmOutputFolder', 'Output folder']]
      .filter(([id]) => !val(id)).map(([, n]) => n);
    if (need.length) return alert(`Fill in: ${need.join(', ')}.`);
    if (outputInsideToolkit()) return alert('Pick an output folder outside the toolkit folder. The map and reports hold user data and the toolkit folder is published to GitHub.');
    if ($('dmMapCommit').checked && !val('dmDeployGroup')) return alert('Enter the deployment group name, or untick "Add the ready devices to the deployment group".');
    if ($('dmMapCommit').checked && !confirm(`Add every device that isn't blocked to "${val('dmDeployGroup')}" in ${val('dmSourceTenant')}?\n\nIf the Intune package is already assigned to that group, those devices will start migrating at the scheduled time.`)) return;
    const args = ['-DeviceCsv', val('dmDeviceCsv'), '-UserMapCsv', val('dmUserMapCsv'), '-SourceTenant', val('dmSourceTenant'),
      '-TargetTenant', val('dmTargetTenant'), '-OutputFolder', val('dmOutputFolder'), '-StaleDays', String(parseInt(val('dmStaleDays'), 10) || 14)];
    if (val('dmDeployGroup')) args.push('-DeployGroupName', val('dmDeployGroup'));
    if ($('dmMapCommit').checked) args.push('-Commit');
    const r = await run($('dmMapBtn'), 'New-TenantMigrationMap.ps1', args);
    if (r.success) setVal('dmMapPath', mapInOutput());
  });

  $('dmPackageBtn').addEventListener('click', async () => {
    const need = [['dmMapPath', 'MigrationMap.json'], ['dmPpkg', 'Target join package'], ['dmOutputFolder', 'Output folder (step 1)']]
      .filter(([id]) => !val(id)).map(([, n]) => n);
    if (need.length) return alert(`Fill in: ${need.join(', ')}.`);
    if (outputInsideToolkit()) return alert('Pick an output folder outside the toolkit folder. The package holds the join token and the toolkit folder is published to GitHub.');
    const args = ['-MapPath', val('dmMapPath'), '-PackagePath', val('dmPpkg'), '-OutputFolder', val('dmOutputFolder'), ...switches()];
    if (val('dmNotBefore')) args.push('-NotBefore', val('dmNotBefore').replace('T', ' '));
    if (val('dmIntuneWinUtil')) args.push('-IntuneWinAppUtil', val('dmIntuneWinUtil'));
    $('dmPackageResult').classList.add('hidden');
    const r = await run($('dmPackageBtn'), 'New-DeviceMigrationPackage.ps1', args);
    const line = k => (r.text.match(new RegExp(`^${k}: (.+)$`, 'm')) || [])[1]?.trim() || '';
    if (r.success && line('INSTALL_COMMAND')) {
      $('dmInstallCmd').textContent = line('INSTALL_COMMAND');
      $('dmUninstallCmd').textContent = line('UNINSTALL_COMMAND');
      $('dmPackageResult').classList.remove('hidden');
    }
  });

  view.addEventListener('click', async e => {
    const b = e.target.closest('button');
    if (!b) return;
    if (b.dataset.dmcopy) {
      try { await navigator.clipboard.writeText($(b.dataset.dmcopy).textContent); b.textContent = 'copied'; }
      catch { b.textContent = 'copy failed'; }
      setTimeout(() => { b.textContent = 'copy'; }, 1500);
    }
    else if (b.dataset.dmopen) {
      if (!val('dmOutputFolder')) return alert('Set the output folder first.');
      const r = await window.electronAPI.openPath(val('dmOutputFolder'));
      if (r && !r.success) alert(`Couldn't open ${val('dmOutputFolder')}: ${r.error}\n\nIt is created when the map is first built.`);
    }
    else if (b.id === 'dmReadmeBtn' || b.id === 'dmSamplesBtn') {
      if (!paths.folder) return alert('The Migration Toolkit has been updated. Close the app completely and reopen it.');
      window.electronAPI.openPath(b.id === 'dmReadmeBtn' ? `${paths.folder}\\README.md` : paths.folder);
    }
    else if (b.dataset.dmlocal) {
      if (!val('dmMapPath')) return alert('Set MigrationMap.json in step 2 first.');
      const args = ['-Mode', b.dataset.dmlocal, '-MapPath', val('dmMapPath')];
      if (val('dmPpkg')) args.push('-PackagePath', val('dmPpkg'));
      const r = await window.electronAPI.launchScript(SCRIPT('Start-DeviceMigrationLocal.ps1'), args);
      if (r && !r.success) alert(`Couldn't open the window: ${r.error}`);
    }
  });
});
