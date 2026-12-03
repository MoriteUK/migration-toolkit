// Entry point (v2.9.271). Decides which copy of the app's UI/main process to run.
//
// An installed (packaged) app carries its own main.js/index.html/renderer.js inside
// resources\app.asar. In-app updates (VGMigrations\Check-Updates.ps1) can't change that file; they
// copy the new UI to resources\MigrationToolkit-Web and the new scripts to resources\VGMigrations
// in the same run. Before this bootstrap existed, nothing ever loaded that folder, so installed
// machines got script updates but never UI changes.
//
// Rule: when packaged, run resources\MigrationToolkit-Web\main.js if it exists AND the installed
// scripts' version (VGMigrations\version.json, rewritten by every update) is newer than the version
// this installer was built from (resources\build-version.json, never touched by updates).
// Otherwise - and always in development - run the bundled main.js.
const path = require('path');
const fs = require('fs');
const { app } = require('electron');

function readVersion(file) {
  try { return JSON.parse(fs.readFileSync(file, 'utf8').replace(/^﻿/, '')).version || ''; }
  catch { return ''; }
}

function newer(a, b) {
  const pa = String(a).split('.').map(Number), pb = String(b).split('.').map(Number);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i] || 0, y = pb[i] || 0;
    if (x !== y) return x > y;
  }
  return false;
}

let entry = path.join(__dirname, 'main.js');
if (app.isPackaged) {
  const updatedMain = path.join(process.resourcesPath, 'MigrationToolkit-Web', 'main.js');
  const installed = readVersion(path.join(process.resourcesPath, 'VGMigrations', 'version.json'));
  const built = readVersion(path.join(process.resourcesPath, 'build-version.json'));
  if (fs.existsSync(updatedMain) && installed && (!built || newer(installed, built))) {
    entry = updatedMain;
  }
  console.log(`[bootstrap] built=${built || '?'} installed=${installed || '?'} -> ${entry}`);
}
require(entry);
