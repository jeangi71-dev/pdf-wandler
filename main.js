const { app, BrowserWindow, ipcMain, dialog, shell, nativeTheme, nativeImage } = require('electron');
const path = require('path');
const fs = require('fs');
const fsp = fs.promises;
const crypto = require('crypto');
const { spawn, execFile } = require('child_process');
const { pathToFileURL } = require('url');
const { PDFDocument, StandardFonts, rgb, degrees } = require('@cantoo/pdf-lib');

const EXT = {
  excel: ['xlsx', 'xls', 'xlsm', 'xlsb', 'xltx', 'xlt', 'csv', 'ods'],
  word: ['docx', 'doc', 'docm', 'dotx', 'dot', 'rtf', 'odt'],
  ppt: ['pptx', 'ppt', 'pptm', 'ppsx', 'pps', 'potx', 'odp'],
  image: ['jpg', 'jpeg', 'png', 'gif', 'bmp', 'webp', 'svg'],
  text: ['txt', 'log', 'md'],
  html: ['html', 'htm'],
  pdf: ['pdf'],
};
const ALL_EXT = Object.values(EXT).flat();
const kindOf = (file) => {
  const e = path.extname(file).slice(1).toLowerCase();
  return Object.keys(EXT).find((k) => EXT[k].includes(e)) || null;
};

let win = null;
let tmpDir = null;
const infoCache = new Map();

// ---------- Office-Helfer (PowerShell, bleibt fuer mehrere Dateien offen) ----------
let worker = null;
let workerBuf = '';
let pending = null;
let queue = Promise.resolve();
const officePids = new Set();
const JOB_TIMEOUT = 5 * 60 * 1000;

function startWorker() {
  const script = app.isPackaged ? path.join(process.resourcesPath, 'worker.ps1') : path.join(__dirname, 'worker.ps1');
  worker = spawn('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', script], { windowsHide: true });
  workerBuf = '';
  worker.stdout.setEncoding('ascii');
  worker.stdout.on('data', (d) => {
    workerBuf += d;
    let i;
    while ((i = workerBuf.indexOf('\n')) >= 0) {
      const line = workerBuf.slice(0, i).trim();
      workerBuf = workerBuf.slice(i + 1);
      if (!line) continue;
      let msg;
      try { msg = JSON.parse(Buffer.from(line, 'base64').toString('utf8')); } catch { continue; }
      if (msg.event === 'pid') { officePids.add(msg.pid); rememberOffice(msg.pid, msg.start); continue; }
      if (pending) { const p = pending; pending = null; clearTimeout(p.timer); p.resolve(msg); }
    }
  });
  worker.stderr.on('data', () => {});
  worker.on('exit', () => {
    worker = null;
    if (pending) { const p = pending; pending = null; clearTimeout(p.timer); p.resolve({ ok: false, error: 'Office wurde unerwartet beendet.' }); }
  });
}

function killOffice() {
  for (const pid of officePids) { try { process.kill(pid); } catch {} }
  officePids.clear();
  forgetOffice();
}

// Merkzettel der gestarteten Office-Prozesse: Wird die App hart beendet (Absturz, Installation, Task-Manager),
// bleiben unsichtbare Excel/Word-Prozesse zurück. Beim nächsten Start werden genau diese aufgeräumt.
const officeNote = () => path.join(app.getPath('userData'), 'office-prozesse.json');
function rememberOffice(pid, start) {
  if (!start) return;
  let list = [];
  try { list = JSON.parse(fs.readFileSync(officeNote(), 'utf8')); } catch {}
  list.push({ pid, start });
  try { fs.writeFileSync(officeNote(), JSON.stringify(list)); } catch {}
}
function forgetOffice() { try { fs.rmSync(officeNote(), { force: true }); } catch {} }
function cleanOldOffice() {
  let list = [];
  try { list = JSON.parse(fs.readFileSync(officeNote(), 'utf8')); } catch { return; }
  forgetOffice();
  if (!Array.isArray(list) || !list.length) return;
  const script = list.filter((e) => Number.isInteger(e.pid) && /^\d+$/.test(String(e.start)))
    .map((e) => `try { $p = Get-Process -Id ${e.pid} -ErrorAction Stop; if ([string]$p.StartTime.Ticks -eq '${e.start}' -and 'EXCEL','WINWORD','POWERPNT' -contains $p.ProcessName -and $p.MainWindowTitle -eq '') { Stop-Process -Id ${e.pid} -Force } } catch {}`).join('; ');
  if (script) execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', script], { windowsHide: true, timeout: 30000 }, () => {});
}

function officeJob(job) {
  const run = () => new Promise((resolve) => {
    if (!worker) startWorker();
    const timer = setTimeout(() => {
      if (!pending) return;
      pending = null;
      try { worker && worker.kill(); } catch {}
      killOffice();
      resolve({ ok: false, error: 'Office hat nicht geantwortet (Zeit überschritten).' });
    }, JOB_TIMEOUT);
    pending = { resolve, timer };
    worker.stdin.write(Buffer.from(JSON.stringify(job), 'utf8').toString('base64') + '\n');
  });
  const p = queue.then(run);
  queue = p.catch(() => {});
  return p;
}

function friendlyError(msg) {
  const m = String(msg || '');
  if (/80040154|REGDB_E_CLASSNOTREG|nicht registriert|not registered/i.test(m)) return 'Microsoft Office wurde auf diesem PC nicht gefunden.';
  if (/passwor|kennwort/i.test(m)) return 'Die Datei ist mit einem Passwort geschützt.';
  if (/Dateiformat oder die Dateierweiterung|beschädigt|corrupt|not a valid/i.test(m)) return 'Die Datei ist beschädigt oder hat ein falsches Format und lässt sich nicht öffnen.';
  return m.replace(/\s+/g, ' ').trim() || 'Unbekannter Fehler.';
}

// ---------- Umwandlung ohne Office (Bilder, Text, Webseiten) ----------
async function printWith(file, { js, image }) {
  const w = new BrowserWindow({ show: false, width: 1000, height: 1400, webPreferences: { sandbox: true, javascript: js, contextIsolation: true } });
  try {
    await w.loadFile(file);
    let landscape = false;
    if (image) {
      const size = await w.webContents.executeJavaScript(
        'new Promise(r=>{const i=document.images[0];const d=()=>r([i.naturalWidth,i.naturalHeight]);if(i.complete)d();else{i.onload=d;i.onerror=()=>r([0,0])}})'
      );
      if (!size[0]) throw new Error('Das Bild konnte nicht gelesen werden.');
      landscape = size[0] > size[1];
    }
    return await w.webContents.printToPDF({
      printBackground: true,
      pageSize: 'A4',
      landscape,
      margins: image ? { marginType: 'none' } : { marginType: 'default' },
    });
  } finally { w.destroy(); }
}

const escHtml = (s) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));

async function convertLocal(kind, file, out, key, small) {
  let data;
  if (kind === 'image' && small && /\.(jpe?g|png)$/i.test(file)) {
    try {
      const img = nativeImage.createFromPath(file);
      const s = img.getSize();
      const max = 1500;
      if (s.width && s.height) {
        const k = Math.min(1, max / Math.max(s.width, s.height));
        const jpg = img.resize({ width: Math.round(s.width * k), height: Math.round(s.height * k), quality: 'best' }).toJPEG(68);
        const smallFile = path.join(tmpDir, key + '-klein.jpg');
        await fsp.writeFile(smallFile, jpg);
        file = smallFile;
      }
    } catch {}
  }
  if (kind === 'pdf') { await fsp.copyFile(file, out); return; }
  if (kind === 'html') {
    data = await printWith(file, { js: false });
  } else if (kind === 'image') {
    const page = path.join(tmpDir, key + '.html');
    await fsp.writeFile(page,
      `<!doctype html><meta charset="utf-8"><style>html,body{margin:0;height:100%}body{display:flex;align-items:center;justify-content:center;height:100vh}img{max-width:100%;max-height:100vh;object-fit:contain}</style><img src="${pathToFileURL(file).href}">`);
    data = await printWith(page, { js: true, image: true });
  } else {
    const raw = await fsp.readFile(file);
    let text;
    if (raw[0] === 0xFF && raw[1] === 0xFE) text = raw.toString('utf16le');
    else if (raw[0] === 0xFE && raw[1] === 0xFF) text = Buffer.from(raw).swap16().toString('utf16le');
    else {
      text = raw.toString('utf8');
      if (text.includes('�')) text = new TextDecoder('windows-1252').decode(raw);
    }
    const page = path.join(tmpDir, key + '.html');
    await fsp.writeFile(page,
      `<!doctype html><meta charset="utf-8"><style>body{margin:0}pre{font:10pt/1.45 Consolas,'Courier New',monospace;white-space:pre-wrap;word-wrap:break-word;margin:0}</style><pre>${escHtml(text.replace(/^﻿/, ''))}</pre>`);
    data = await printWith(page, { js: false });
  }
  await fsp.writeFile(out, data);
}

const canShrink = (file) => ['excel', 'word'].includes(kindOf(file)) || /\.(jpe?g|png)$/i.test(file);

async function convert(file, opts = {}) {
  const kind = kindOf(file);
  if (!kind) return { ok: false, error: 'Dieser Dateityp wird nicht unterstützt.' };
  let st;
  try { st = await fsp.stat(file); } catch { return { ok: false, error: 'Die Datei wurde nicht gefunden.' }; }
  const excel = kind === 'excel';
  const small = !!opts.small && canShrink(file);
  const sheetNames = excel && Array.isArray(opts.sheetNames) && opts.sheetNames.length ? opts.sheetNames.map(String) : null;
  const key = crypto.createHash('sha1')
    .update([file, st.mtimeMs, st.size, excel && opts.activeOnly ? 1 : 0, excel && opts.fitWidth ? 1 : 0, small ? 1 : 0, JSON.stringify(sheetNames)].join('|'))
    .digest('hex').slice(0, 20);
  const out = path.join(tmpDir, key + '.pdf');
  if (infoCache.has(key) && fs.existsSync(out)) return infoCache.get(key);
  try {
    let extra = {};
    // Office kommt mit sehr langen Pfaden nicht zurecht (Excel ab ca. 218 Zeichen): dann eine Kopie mit kurzem Namen umwandeln.
    let input = file;
    if (file.length > 200 && kind !== 'html' && kind !== 'pdf') {
      input = path.join(tmpDir, 'q-' + key + path.extname(file).toLowerCase());
      await fsp.copyFile(file, input);
    }
    if (['excel', 'word', 'ppt'].includes(kind)) {
      const r = await officeJob({ kind, input, output: out, activeOnly: !!opts.activeOnly, fitWidth: !!opts.fitWidth, small, sheetNames });
      if (!r.ok) return { ok: false, error: friendlyError(r.error) };
      extra = { sheets: r.sheets || 0, sheetNames: r.sheetNames ? [].concat(r.sheetNames).map(String) : [] };
    } else {
      await convertLocal(kind, input, out, key, small);
    }
    const bytes = await fsp.readFile(out);
    const doc = await PDFDocument.load(bytes, { ignoreEncryption: true, updateMetadata: false });
    if (!doc.getPageCount()) return { ok: false, error: 'Die Datei ist leer – es gibt nichts umzuwandeln.' };
    const res = { ok: true, pdf: out, pages: doc.getPageCount(), bytes: bytes.length, mtime: st.mtimeMs, ...extra };
    infoCache.set(key, res);
    return res;
  } catch (e) {
    return { ok: false, error: friendlyError(e.message) };
  }
}

// ---------- Bearbeiten: Seiten drehen/löschen/umsortieren, Stempel, Passwort ----------
const STAMP_COLORS = { BEZAHLT: [0.10, 0.52, 0.28], KOPIE: [0.15, 0.38, 0.78] };
const latin1 = (s) => String(s).replace(/[^\x20-\x7E\xA0-\xFF]/g, '?');

function drawStamp(page, font, text) {
  const { width, height } = page.getSize();
  const rot = ((page.getRotation().angle % 360) + 360) % 360;
  const visW = rot % 180 === 0 ? width : height;
  const visH = rot % 180 === 0 ? height : width;
  const target = Math.min(visW * 0.78, visH * 0.6);
  const size = Math.min(170, target / font.widthOfTextAtSize(text, 1));
  const w = font.widthOfTextAtSize(text, size);
  const h = size * 0.72;
  const a = ((28 + rot) * Math.PI) / 180;
  const u = [Math.cos(a), Math.sin(a)];
  const v = [-Math.sin(a), Math.cos(a)];
  const cx = width / 2, cy = height / 2;
  const c = STAMP_COLORS[text] || [0.86, 0.18, 0.2];
  const color = rgb(c[0], c[1], c[2]);
  const pad = size * 0.24;
  page.drawRectangle({
    x: cx - (w / 2 + pad) * u[0] - (h / 2 + pad) * v[0], y: cy - (w / 2 + pad) * u[1] - (h / 2 + pad) * v[1],
    width: w + 2 * pad, height: h + 2 * pad, rotate: degrees(28 + rot),
    borderColor: color, borderWidth: Math.max(1.5, size * 0.07), borderOpacity: 0.42,
  });
  page.drawText(text, {
    x: cx - (w / 2) * u[0] - (h / 2) * v[0], y: cy - (w / 2) * u[1] - (h / 2) * v[1],
    size, font, color, opacity: 0.42, rotate: degrees(28 + rot),
  });
}

// Zeichen, die die eingebauten PDF-Schriften kennen (Westeuropa samt Euro, Gedankenstrich, Anführungszeichen); alles andere wird zu "?".
const winAnsi = (s) => String(s).replace(/[^\x20-\x7E\xA0-\xFF€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]/g, '?');
const num = (v) => (Number.isFinite(Number(v)) ? Number(v) : 0);
const col = (c, d) => (Array.isArray(c) && c.length === 3 ? rgb(...c.map((v) => Math.min(1, Math.max(0, num(v) / 255)))) : d);

// Textänderungen: alten Text in der Hintergrundfarbe abdecken und den neuen an derselben Stelle schreiben.
async function drawTexts(src, texts) {
  const fonts = {};
  const fontFor = async (t) => {
    const name = t.serif ? (t.bold ? StandardFonts.TimesRomanBold : StandardFonts.TimesRoman) : (t.bold ? StandardFonts.HelveticaBold : StandardFonts.Helvetica);
    if (!fonts[name]) fonts[name] = await src.embedFont(name);
    return fonts[name];
  };
  const count = src.getPageCount();
  for (const t of texts) {
    const p = num(t.p);
    if (!Number.isInteger(p) || p < 0 || p >= count) continue;
    const page = src.getPage(p);
    const size = Math.min(200, Math.max(3, num(t.size) || 11));
    const x = num(t.x), y = num(t.y);
    if (!t.neu && num(t.w) > 0) {
      page.drawRectangle({ x: x - 0.8, y: y - size * 0.24, width: num(t.w) + 1.6, height: size * 1.18, color: col(t.bg, rgb(1, 1, 1)) });
    }
    const text = winAnsi(t.text || '').slice(0, 400);
    if (text.trim()) page.drawText(text, { x, y, size, font: await fontFor(t), color: col(t.fg, rgb(0, 0, 0)) });
  }
}

// Liefert das bearbeitete PDF (ohne Passwort, damit die Vorschau es zeigen kann).
async function applyEdits(basePdf, edit = {}) {
  if (!inTmp(basePdf)) throw new Error('Nicht erlaubt');
  const pages = Array.isArray(edit.pages) && edit.pages.length ? edit.pages : null;
  const stamp = latin1(edit.stamp || '').trim().toUpperCase().slice(0, 40);
  const texts = Array.isArray(edit.texts) ? edit.texts.filter((t) => t && typeof t === 'object').slice(0, 2000) : [];
  if (!pages && !stamp && !texts.length) return basePdf;
  const key = 'b-' + crypto.createHash('sha1').update(basePdf + JSON.stringify([pages, stamp, texts])).digest('hex').slice(0, 20);
  const out = path.join(tmpDir, key + '.pdf');
  if (fs.existsSync(out)) return out;
  const src = await PDFDocument.load(await fsp.readFile(basePdf), { ignoreEncryption: true });
  if (texts.length) await drawTexts(src, texts);
  const doc = await PDFDocument.create();
  const order = pages || src.getPageIndices().map((i) => ({ src: i, rot: 0 }));
  const copied = await doc.copyPages(src, order.map((p) => p.src));
  copied.forEach((pg, i) => {
    const r = Number(order[i].rot) || 0;
    if (r) pg.setRotation(degrees((pg.getRotation().angle + r) % 360));
    doc.addPage(pg);
  });
  if (stamp) {
    const font = await doc.embedFont(StandardFonts.HelveticaBold);
    for (const pg of doc.getPages()) drawStamp(pg, font, stamp);
  }
  await fsp.writeFile(out, await doc.save());
  return out;
}

async function protect(pdf, password) {
  if (!password) return pdf;
  const doc = await PDFDocument.load(await fsp.readFile(pdf), { ignoreEncryption: true });
  doc.encrypt({ userPassword: password, ownerPassword: password + '-' + crypto.randomBytes(6).toString('hex') });
  const out = path.join(tmpDir, 'p-' + crypto.randomBytes(8).toString('hex') + '.pdf');
  await fsp.writeFile(out, await doc.save());
  return out;
}

// Fertiges PDF zum Speichern, Senden oder Kopieren.
async function finalPdf(basePdf, edit = {}) {
  return protect(await applyEdits(basePdf, edit), edit.password || '');
}
const hasEdits = (e) => !!(e && ((e.pages && e.pages.length) || (e.texts && e.texts.length) || (e.stamp || '').trim() || e.password));

// ---------- Speichern ----------
function uniquePath(target) {
  if (!fs.existsSync(target)) return target;
  const dir = path.dirname(target);
  const base = path.basename(target, '.pdf');
  for (let n = 2; ; n++) {
    const t = path.join(dir, `${base} (${n}).pdf`);
    if (!fs.existsSync(t)) return t;
  }
}

async function save({ items, merge, outDir, pick: chosen }) {
  if (merge) {
    const first = items[0].src;
    const pick = flag('test-merge') ? { filePath: flag('test-merge') } : await dialog.showSaveDialog(win, {
      title: 'Zusammengefügtes PDF speichern',
      defaultPath: path.join(outDir || path.dirname(first), path.basename(first, path.extname(first)) + ' (zusammengefügt).pdf'),
      filters: [{ name: 'PDF', extensions: ['pdf'] }],
    });
    if (pick.canceled || !pick.filePath) return { canceled: true };
    try {
      const out = await PDFDocument.create();
      // Mit Seitenauswahl: nur die gewählten Seiten in der gewählten Reihenfolge; je Datei ein Kopiervorgang, damit Schriften nicht mehrfach im PDF landen.
      const want = Array.isArray(chosen) ? chosen : null;
      const copies = new Map();
      for (const it of items) {
        const d = await PDFDocument.load(await fsp.readFile(await applyEdits(it.pdf, it.edit)), { ignoreEncryption: true });
        const count = d.getPageCount();
        const idx = want
          ? [...new Set(want.filter((p) => p.id === it.id && Number.isInteger(p.page) && p.page >= 0 && p.page < count).map((p) => p.page))]
          : d.getPageIndices();
        if (!idx.length) continue;
        const cp = await out.copyPages(d, idx);
        if (want) copies.set(it.id, new Map(idx.map((n, k) => [n, cp[k]])));
        else cp.forEach((p) => out.addPage(p));
      }
      if (want) {
        const used = new Set();
        for (const p of want) {
          const pg = copies.get(p.id) && copies.get(p.id).get(p.page);
          if (pg && !used.has(pg)) { used.add(pg); out.addPage(pg); }
        }
      }
      if (!out.getPageCount()) throw new Error('Es ist keine Seite ausgewählt.');
      const pw = (items.find((it) => it.edit && it.edit.password) || { edit: {} }).edit.password;
      if (pw) out.encrypt({ userPassword: pw, ownerPassword: pw + '-' + crypto.randomBytes(6).toString('hex') });
      await fsp.writeFile(pick.filePath, await out.save());
      return { results: items.map((it) => ({ id: it.id, ok: true, file: pick.filePath })), files: [pick.filePath] };
    } catch (e) {
      return { results: items.map((it) => ({ id: it.id, ok: false, error: friendlyError(e.message) })), files: [] };
    }
  }
  const results = [];
  const files = [];
  for (const it of items) {
    try {
      if (it.kind === 'pdf' && !hasEdits(it.edit)) { results.push({ id: it.id, ok: true, file: it.src, skipped: true }); continue; }
      const dir = outDir || path.dirname(it.src);
      const target = uniquePath(path.join(dir, path.basename(it.src, path.extname(it.src)) + '.pdf'));
      await fsp.copyFile(await finalPdf(it.pdf, it.edit), target);
      results.push({ id: it.id, ok: true, file: target });
      files.push(target);
    } catch (e) {
      results.push({ id: it.id, ok: false, error: /EPERM|EACCES/.test(e.code || '') ? 'Im Zielordner darf nicht gespeichert werden.' : friendlyError(e.message) });
    }
  }
  return { results, files };
}

// ---------- Drucken, E-Mail, Kopieren ----------
const printJobs = new Map();
const inTmp = (file) => path.dirname(path.resolve(file)) === tmpDir;

function printPdf(file) {
  if (!inTmp(file)) return { ok: false, error: 'Nicht erlaubt' };
  return new Promise((resolve) => {
    const pw = new BrowserWindow({
      show: false, parent: win, width: 900, height: 1200,
      webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true },
    });
    printJobs.set(pw.id, resolve);
    pw.loadFile(path.join(__dirname, 'renderer', 'print.html'), { query: { f: file } });
  });
}

// Kopie mit dem richtigen Dateinamen (die Zwischendatei hat nur eine Nummer als Namen).
async function namedCopy(file, name) {
  if (!inTmp(file)) throw new Error('Nicht erlaubt');
  const dir = path.join(tmpDir, 'teilen', path.basename(file, '.pdf'));
  await fsp.mkdir(dir, { recursive: true });
  const clean = String(name || 'Dokument').replace(/\.[^.]+$/, '').replace(/[\\/:*?"<>|]/g, '_');
  const target = path.join(dir, clean + '.pdf');
  await fsp.copyFile(file, target);
  return target;
}

function runPs(script, env, timeout = 60000) {
  return new Promise((resolve) => {
    execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-STA', '-ExecutionPolicy', 'Bypass', '-Command', script],
      { windowsHide: true, env: { ...process.env, ...env }, timeout },
      (_err, stdout) => resolve(String(stdout || '').trim().split(/\r?\n/).pop() || ''));
  });
}

// ---------- Einstellungen ----------
const settingsFile = () => path.join(app.getPath('userData'), 'einstellungen.json');
function readSettings() {
  try { return JSON.parse(fs.readFileSync(settingsFile(), 'utf8')); } catch { return {}; }
}

// ---------- Dateien sammeln ----------
async function expand(paths) {
  const found = [];
  let skipped = 0;
  for (const p of paths) {
    let st;
    try { st = await fsp.stat(p); } catch { continue; }
    const list = st.isDirectory() ? (await fsp.readdir(p)).map((n) => path.join(p, n)) : [p];
    for (const f of list) {
      const name = path.basename(f);
      if (name.startsWith('~$')) continue;
      const kind = kindOf(f);
      if (!kind) { if (!st.isDirectory()) skipped++; continue; }
      try { if (!(await fsp.stat(f)).isFile()) continue; } catch { continue; }
      found.push({ path: f, name, kind });
    }
  }
  return { found, skipped };
}

const isDir = (a) => { try { return fs.statSync(a).isDirectory(); } catch { return false; } };
const argvFiles = (argv) => argv.slice(1).filter((a) => !a.startsWith('-') && a !== '.' && ((kindOf(a) && fs.existsSync(a)) || (app.isPackaged || argv.indexOf(a) > 1 ? isDir(a) : false)));
const flag = (name) => { const a = process.argv.find((x) => x.startsWith(`--${name}=`)); return a ? a.slice(name.length + 3) : null; };

// ---------- Updates: neue Version wird im Hintergrund geladen und beim Schliessen installiert ----------
let autoUpdater = null;
let updateReady = false;
let restartAfterUpdate = false;
let updateVersion = flag('test-update');
function setupUpdates() {
  if (!app.isPackaged) return;
  try {
    autoUpdater = require('electron-updater').autoUpdater;
    autoUpdater.autoDownload = true;
    autoUpdater.autoInstallOnAppQuit = false;
    autoUpdater.on('error', () => {});
    autoUpdater.on('update-downloaded', (info) => {
      updateReady = true;
      updateVersion = info.version;
      if (win) win.webContents.send('update-ready', info.version);
    });
    const check = () => autoUpdater.checkForUpdates().catch(() => {});
    check();
    setInterval(check, 4 * 60 * 60 * 1000);
  } catch {}
}

function overlayColors() {
  return nativeTheme.shouldUseDarkColors
    ? { color: '#1c1c1e', symbolColor: '#e6e6e6', height: 46 }
    : { color: '#ffffff', symbolColor: '#3a3a3a', height: 46 };
}

function createWindow() {
  win = new BrowserWindow({
    width: 1120, height: 760, minWidth: 860, minHeight: 560,
    show: false,
    backgroundColor: nativeTheme.shouldUseDarkColors ? '#1c1c1e' : '#ffffff',
    titleBarStyle: 'hidden',
    titleBarOverlay: overlayColors(),
    icon: path.join(__dirname, 'build', 'icon.ico'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, sandbox: true },
  });
  win.removeMenu();
  win.loadFile(path.join(__dirname, 'renderer', 'index.html'));
  win.once('ready-to-show', () => win.show());
  win.webContents.on('will-navigate', (e) => e.preventDefault());
  if (flag('test-log')) win.webContents.on('console-message', (ev) => { try { fs.appendFileSync(flag('test-log'), ev.message + '\n'); } catch {} });
  win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  win.webContents.on('did-finish-load', async () => {
    const files = argvFiles(process.argv);
    if (files.length) win.webContents.send('add-paths', files, process.argv.includes('--umwandeln'));
    const shot = flag('test-shot');
    if (shot) {
      if (flag('test-dark')) nativeTheme.themeSource = 'dark';
      const deadline = Date.now() + (Number(flag('test-wait')) || 180) * 1000;
      await new Promise((r) => setTimeout(r, 1500));
      while (Date.now() < deadline && !(await win.webContents.executeJavaScript('window.__idle ? window.__idle() : false'))) {
        await new Promise((r) => setTimeout(r, 400));
      }
      if (flag('test-js')) {
        await win.webContents.executeJavaScript(fs.readFileSync(flag('test-js'), 'utf8'));
        await new Promise((r) => setTimeout(r, 600));
      }
      if (flag('test-print')) {
        await win.webContents.executeJavaScript('window.__act("print")');
      }
      if (flag('test-copy')) {
        await win.webContents.executeJavaScript('window.__act("copy")');
      }
      if (flag('test-save')) {
        await win.webContents.executeJavaScript('window.__convertAll()');
      }
      await new Promise((r) => setTimeout(r, 1200));
      await fsp.writeFile(shot, (await win.webContents.capturePage()).toPNG());
      app.quit();
    }
  });
  nativeTheme.on('updated', () => { try { win.setTitleBarOverlay(overlayColors()); } catch {} });
}

// Prüfläufe nutzen ein eigenes Profil und stören eine geöffnete App nicht.
const testMode = process.argv.some((x) => x.startsWith('--test-shot='));
if (testMode) app.setPath('userData', path.join(app.getPath('temp'), 'nicole-wandelt-um-pruefung'));

if (!testMode && !app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on('second-instance', (_e, argv) => {
    if (!win) return;
    if (win.isMinimized()) win.restore();
    win.focus();
    const files = argvFiles(argv);
    if (files.length) win.webContents.send('add-paths', files, argv.includes('--umwandeln'));
  });

  app.whenReady().then(() => {
    tmpDir = path.join(app.getPath('temp'), 'pdf-wandler-' + process.pid);
    fs.mkdirSync(tmpDir, { recursive: true });

    ipcMain.handle('pick', async () => {
      const r = await dialog.showOpenDialog(win, {
        title: 'Dateien auswählen',
        properties: ['openFile', 'multiSelections'],
        filters: [
          { name: 'Alle unterstützten Dateien', extensions: ALL_EXT },
          { name: 'Excel', extensions: EXT.excel },
          { name: 'Word', extensions: EXT.word },
          { name: 'PowerPoint', extensions: EXT.ppt },
          { name: 'Bilder', extensions: EXT.image },
          { name: 'Alle Dateien', extensions: ['*'] },
        ],
      });
      return r.canceled ? [] : r.filePaths;
    });
    ipcMain.handle('expand', (_e, paths) => expand(paths));
    ipcMain.handle('mtimes', (_e, paths) => Promise.all(paths.map((p) => fsp.stat(p).then((s) => s.mtimeMs, () => null))));
    ipcMain.handle('convert', (_e, file, opts) => convert(file, opts));
    ipcMain.handle('read-pdf', (_e, file) => {
      if (path.dirname(path.resolve(file)) !== tmpDir) throw new Error('Nicht erlaubt');
      return fsp.readFile(file);
    });
    ipcMain.handle('save', (_e, req) => save(req));
    ipcMain.handle('pick-folder', async () => {
      const r = await dialog.showOpenDialog(win, { title: 'Zielordner wählen', properties: ['openDirectory', 'createDirectory'] });
      return r.canceled ? null : r.filePaths[0];
    });
    ipcMain.handle('open', (_e, file) => shell.openPath(file));
    ipcMain.handle('reveal', (_e, file) => shell.showItemInFolder(file));
    ipcMain.handle('get-settings', () => ({ ...readSettings(), __test: !!flag('test-shot'), __intro: !!flag('test-intro') }));
    ipcMain.handle('set-settings', (_e, s) => { try { fs.writeFileSync(settingsFile(), JSON.stringify(s)); } catch {} });

    ipcMain.handle('print', (_e, file) => printPdf(file));
    ipcMain.handle('apply-edits', async (_e, file, edit) => {
      try { return { ok: true, pdf: await applyEdits(file, edit) }; } catch (err) { return { ok: false, error: friendlyError(err.message) }; }
    });
    ipcMain.handle('print-ready', (e, ok) => {
      const pw = BrowserWindow.fromWebContents(e.sender);
      const job = pw && printJobs.get(pw.id);
      if (!job) return;
      printJobs.delete(pw.id);
      const done = (res) => { try { pw.destroy(); } catch {} job(res); };
      if (!ok) { done({ ok: false, error: 'Das PDF konnte nicht für den Druck vorbereitet werden.' }); return; }
      const testOut = flag('test-print');
      if (testOut) {
        pw.webContents.printToPDF({ preferCSSPageSize: true, printBackground: true })
          .then((d) => { fs.writeFileSync(testOut, d); done({ ok: true }); })
          .catch((err) => done({ ok: false, error: err.message }));
      } else {
        pw.webContents.print({ silent: false, printBackground: true, margins: { marginType: 'none' } },
          (success, reason) => done({ ok: success, canceled: !success && /cancel/i.test(reason || ''), error: reason }));
      }
    });
    ipcMain.handle('mail', async (_e, file, name, edit) => {
      const copy = await namedCopy(await finalPdf(file, edit), name);
      const r = await runPs(
        "if (-not (Test-Path 'Registry::HKEY_CLASSES_ROOT\\Outlook.Application')) { 'KEIN'; exit }; " +
        "try { $o = New-Object -ComObject Outlook.Application; $m = $o.CreateItem(0); $m.Subject = $env:PDFW_SUBJECT; " +
        "[void]$m.Attachments.Add($env:PDFW_FILE); $m.Display(); 'OK' } catch { 'FEHLER ' + $_.Exception.Message }",
        { PDFW_FILE: copy, PDFW_SUBJECT: path.basename(copy, '.pdf') }, 25000);
      if (r === 'OK') return { ok: true };
      return { ok: false, noOutlook: true };
    });
    ipcMain.handle('copy-file', async (_e, file, name, edit) => {
      const copy = await namedCopy(await finalPdf(file, edit), name);
      const r = await runPs("Set-Clipboard -LiteralPath $env:PDFW_FILE; 'OK'", { PDFW_FILE: copy });
      return { ok: r === 'OK' };
    });
    ipcMain.handle('version', () => app.getVersion());
    ipcMain.handle('install-update', () => { restartAfterUpdate = true; app.quit(); });
    ipcMain.handle('update-version', () => updateVersion);

    cleanOldOffice();
    createWindow();
    setupUpdates();
  });

  let quitting = false;
  app.on('before-quit', (e) => {
    if (quitting) return;
    quitting = true;
    const finish = () => {
      killOffice();
      try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch {}
      if (updateReady && autoUpdater) {
        try { autoUpdater.quitAndInstall(true, restartAfterUpdate); return; } catch {}
      }
      app.exit(0);
    };
    if (!worker) { finish(); return; }
    e.preventDefault();
    const t = setTimeout(() => { try { worker && worker.kill(); } catch {} finish(); }, 6000);
    worker.once('exit', () => { clearTimeout(t); officePids.clear(); finish(); });
    try { worker.stdin.write(Buffer.from('{"cmd":"quit"}').toString('base64') + '\n'); } catch { clearTimeout(t); finish(); }
  });
  app.on('window-all-closed', () => app.quit());
}
