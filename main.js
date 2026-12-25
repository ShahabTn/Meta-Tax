'use strict';
const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');
const core = require('./core');

const ECB_URL = 'https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.zip';
let win;
let files = [];
const cache = () => path.join(app.getPath('userData'), 'eurofxref-hist.csv');

function ratesInfo() {
  try {
    const r = core.parseRates(fs.readFileSync(cache(), 'utf8'));
    return { ok: true, until: r.days[r.days.length - 1][0] };
  } catch { return { ok: false }; }
}

ipcMain.handle('pick', async () => {
  const r = await dialog.showOpenDialog(win, { title: 'MT5-Exporte auswählen', properties: ['openFile', 'multiSelections'], filters: [{ name: 'Excel', extensions: ['xlsx'] }] });
  for (const f of r.filePaths) if (!files.includes(f)) files.push(f);
  return files.map(f => path.basename(f));
});
ipcMain.handle('clear', () => { files = []; return []; });
ipcMain.handle('rates-info', () => ratesInfo());
async function downloadRates() {
  try {
    const res = await fetch(ECB_URL, { signal: AbortSignal.timeout(30000) });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const zip = await JSZip.loadAsync(Buffer.from(await res.arrayBuffer()));
    const csv = await zip.file('eurofxref-hist.csv').async('string');
    core.parseRates(csv);
    fs.writeFileSync(cache(), csv);
    return ratesInfo();
  } catch (e) { return { ...ratesInfo(), error: 'Laden fehlgeschlagen: ' + e.message }; }
}
// Lädt nur, wenn die gespeicherten Kurse das Steuerjahr noch nicht abdecken
async function ensureRates(year) {
  const info = ratesInfo();
  const needed = Math.min(Date.UTC(year, 11, 28), Date.now() - 5 * 864e5);
  if (info.ok && Date.parse(info.until) >= needed) return info;
  return downloadRates();
}
ipcMain.handle('rates-download', () => downloadRates());
ipcMain.handle('rates-auto', (_e, year) => ensureRates(year));
ipcMain.handle('rates-file', async () => {
  const r = await dialog.showOpenDialog(win, { title: 'eurofxref-hist.csv auswählen', properties: ['openFile'], filters: [{ name: 'CSV', extensions: ['csv'] }] });
  if (!r.filePaths.length) return ratesInfo();
  try {
    const csv = fs.readFileSync(r.filePaths[0], 'utf8');
    core.parseRates(csv);
    fs.writeFileSync(cache(), csv);
    return ratesInfo();
  } catch (e) { return { ok: false, error: e.message }; }
});
ipcMain.handle('run', async (_e, o) => {
  try {
    if (!files.length) throw new Error('Bitte zuerst Dateien auswählen.');
    win.webContents.send('progress', 'Prüfe EZB-Kurse …');
    const info = await ensureRates(o.year);
    if (!info.ok) throw new Error((info.error || 'Keine EZB-Kurse vorhanden.') + ' Bitte Internetverbindung prüfen.');
    const rates = core.parseRates(fs.readFileSync(cache(), 'utf8'));
    const accounts = [], failed = [];
    for (let i = 0; i < files.length; i++) {
      win.webContents.send('progress', `Lese Datei ${i + 1} von ${files.length}: ${path.basename(files[i])}`);
      await new Promise(r => setTimeout(r, 20));
      try { accounts.push(await core.parseReport(files[i])); }
      catch (e) { failed.push({ name: path.basename(files[i]), error: e.message }); }
    }
    if (!accounts.length) throw new Error('Keine Datei lesbar: ' + failed.map(f => `${f.name} (${f.error})`).join(', '));
    win.webContents.send('progress', 'Rechne und erstelle die Excel-Datei …');
    await new Promise(r => setTimeout(r, 20));
    const result = core.evaluate(accounts, rates, { year: o.year, offset: o.offset });
    const save = await dialog.showSaveDialog(win, { title: 'Ergebnis speichern', defaultPath: path.join(app.getPath('documents'), `Steueraufstellung ${o.year}.xlsx`), filters: [{ name: 'Excel', extensions: ['xlsx'] }] });
    if (save.canceled) return { message: 'Abgebrochen, nichts gespeichert.' };
    const { draft } = await core.writeWorkbook(result, o, failed, save.filePath);
    shell.showItemInFolder(save.filePath);
    const lines = result.checks.map(c => `${c.status}  ${c.acc.number}${c.problems ? ': ' + c.notes.join('; ') : ''}`);
    failed.forEach(f => lines.push(`ROT  ${f.name}: ${f.error}`));
    if (result.missing.length) lines.push('ROT  Es fehlen Exporte zu Konto: ' + result.missing.join(', '));
    return { message: (draft ? 'Gespeichert als ENTWURF (bitte Hinweise prüfen).' : 'Fertig und gespeichert.') + '\n\n' + lines.join('\n') };
  } catch (e) {
    return { message: 'Fehler: ' + (e.code === 'EBUSY' || e.code === 'EPERM' ? 'Datei ist noch in Excel geöffnet?' : e.message) };
  }
});

app.whenReady().then(() => {
  win = new BrowserWindow({ width: 720, height: 800, title: 'MT5 Steuerauswertung', webPreferences: { preload: path.join(__dirname, 'preload.js') } });
  win.loadFile(path.join(__dirname, 'index.html'));
});
app.on('window-all-closed', () => app.quit());
