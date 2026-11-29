import * as pdfjsLib from '../node_modules/pdfjs-dist/build/pdf.mjs';
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('../node_modules/pdfjs-dist/build/pdf.worker.mjs', import.meta.url).href;

const api = window.api;
const $ = (s) => document.querySelector(s);
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const LETTER = { excel: 'X', word: 'W', ppt: 'P', image: '▣', text: 'T', html: '‹›', pdf: 'PDF' };
const SPARKS = [[-78, -50, 0], [-96, -6, 0.1], [-70, 40, 0.22], [78, -50, 0.05], [98, -4, 0.16], [72, 42, 0.28], [-28, -70, 0.12], [30, -72, 0.2], [-100, 22, 0.3], [102, 20, 0.34]];
const baseName =(p) => p.split(/[\\/]/).pop();

let items = [];
let selId = null;
let seq = 0;
let pumping = false;
let saving = false;
let settings = { outDir: null, merge: false };

// ---------- Dateien hinzufuegen ----------
async function addPaths(paths) {
  if (!paths || !paths.length) return;
  const { found, skipped } = await api.expand(paths);
  let added = 0;
  for (const f of found) {
    if (items.some((i) => i.path === f.path)) continue;
    items.push({ id: ++seq, path: f.path, name: f.name, kind: f.kind, status: 'queued', opts: { activeOnly: false, fitWidth: false } });
    added++;
  }
  if (!selId && items.length) selId = items[0].id;
  render();
  showPreview();
  pump();
  if (skipped && !added) toast('Dieser Dateityp wird nicht unterstützt.');
  else if (skipped) toast(`${skipped} ${skipped === 1 ? 'Datei' : 'Dateien'} übersprungen (Dateityp nicht unterstützt).`);
}

// ---------- Umwandeln im Hintergrund (eine Datei nach der anderen) ----------
async function pump() {
  if (pumping) return;
  pumping = true;
  try {
    for (;;) {
      const it = items.find((i) => i.id === selId && i.status === 'queued') || items.find((i) => i.status === 'queued');
      if (!it) break;
      it.status = 'working';
      render();
      if (it.id === selId) showPreview();
      const key = JSON.stringify(it.opts);
      const r = await api.convert(it.path, it.opts);
      if (!items.includes(it)) continue;
      if (JSON.stringify(it.opts) !== key) { it.status = 'queued'; continue; }
      if (r.ok) Object.assign(it, { status: 'ready', pdf: r.pdf, pages: r.pages, sheets: r.sheets || 0, error: null });
      else Object.assign(it, { status: 'error', pdf: null, error: r.error });
      render();
      if (it.id === selId) showPreview();
    }
  } finally { pumping = false; }
}
const isIdle = () => !pumping && !saving && !items.some((i) => i.status === 'queued' || i.status === 'working');
window.__idle = isIdle;

// ---------- Speichern ----------
async function convertAll() {
  if (saving || !items.length) return;
  saving = true;
  render();
  while (pumping || items.some((i) => i.status === 'queued' || i.status === 'working')) await sleep(120);
  const merge = settings.merge && items.filter((i) => i.pdf).length > 1;
  const todo = items.filter((i) => i.pdf && (merge ? i.status === 'ready' || i.status === 'saved' : i.status === 'ready'));
  if (!todo.length) {
    saving = false;
    render();
    toast(items.some((i) => i.status === 'saved') ? 'Alles ist bereits gespeichert.' : 'Keine Datei konnte umgewandelt werden.');
    return;
  }
  const r = await api.save({ items: todo.map((i) => ({ id: i.id, src: i.path, pdf: i.pdf, kind: i.kind })), merge, outDir: settings.outDir });
  saving = false;
  if (r.canceled) { render(); return; }
  let failed = 0;
  for (const res of r.results) {
    const it = items.find((i) => i.id === res.id);
    if (!it) continue;
    if (res.ok) { it.status = 'saved'; it.saved = res.file; } else { it.saveError = res.error; failed++; }
  }
  render();
  const files = r.files || [];
  if (failed) toast(`${failed} ${failed === 1 ? 'Datei konnte' : 'Dateien konnten'} nicht gespeichert werden.`);
  else if (files.length === 1) toast(`Gespeichert: ${baseName(files[0])}`, [['Öffnen', () => api.open(files[0])], ['Ordner zeigen', () => api.reveal(files[0])]]);
  else if (files.length) toast(`${files.length} PDFs gespeichert.`, [['Ordner zeigen', () => api.reveal(files[0])]]);
  else toast('Diese Dateien sind bereits PDFs.');
}
window.__convertAll = convertAll;

// ---------- Anzeige ----------
function subText(it) {
  if (it.status === 'queued') return '<p class="sub">Wartet</p>';
  if (it.status === 'working') return '<div class="track"><i></i></div>';
  if (it.status === 'error') return `<p class="sub err">${esc(it.error)}</p>`;
  const parts = [];
  if (it.sheets) parts.push(`${it.sheets} ${it.sheets === 1 ? 'Blatt' : 'Blätter'}`);
  parts.push(`${it.pages} ${it.pages === 1 ? 'Seite' : 'Seiten'}`);
  if (it.saveError) return `<p class="sub err">${esc(it.saveError)}</p>`;
  if (it.status === 'saved') parts.push(esc(baseName(it.saved)));
  return `<p class="sub">${parts.join(' · ')}</p>`;
}
function badge(it) {
  if (it.status === 'queued') return '<span class="badge">Wartet</span>';
  if (it.status === 'working') return '<span class="badge">Läuft …</span>';
  if (it.status === 'error') return '<span class="badge error">Fehler</span>';
  if (it.status === 'saved') return `<button class="badge saved" data-act="open" title="PDF öffnen">✓ Fertig</button>`;
  return '<span class="badge ready">Bereit</span>';
}

function render() {
  document.body.classList.toggle('empty', !items.length);
  $('#listhead').hidden = !items.length;
  $('#count').textContent = `${items.length} ${items.length === 1 ? 'Datei' : 'Dateien'}`;
  const showOrder = settings.merge && items.length > 1;
  $('#list').innerHTML = items.map((it, idx) => `
    <li class="row${it.id === selId ? ' sel' : ''}" data-id="${it.id}">
      <div class="ficon ${it.kind}">${LETTER[it.kind]}</div>
      <div class="meta"><p class="name" title="${esc(it.path)}">${esc(it.name)}</p>${subText(it)}</div>
      ${badge(it)}
      ${showOrder ? `<button class="mini" data-act="up" title="Nach oben" ${idx === 0 ? 'disabled' : ''}>↑</button><button class="mini" data-act="down" title="Nach unten" ${idx === items.length - 1 ? 'disabled' : ''}>↓</button>` : ''}
      <button class="mini" data-act="remove" title="Entfernen">✕</button>
    </li>`).join('');

  const sel = items.find((i) => i.id === selId);
  $('#actions').hidden = !(sel && sel.pdf);
  for (const b of document.querySelectorAll('#actions button')) b.disabled = !!acting;
  const excel = sel && sel.kind === 'excel';
  $('#opts').hidden = !excel;
  if (excel) {
    $('#optAll').checked = !sel.opts.activeOnly;
    $('#optActive').checked = sel.opts.activeOnly;
    $('#optFit').checked = sel.opts.fitWidth;
  }

  $('#dest').textContent = settings.outDir || 'Gleicher Ordner wie Original';
  $('#dest').title = settings.outDir || '';
  $('#merge').checked = !!settings.merge;
  const go = $('#go');
  go.disabled = !items.length || saving;
  const n = items.length;
  go.textContent = saving ? 'Wird umgewandelt …' : n > 1 ? (settings.merge ? `${n} Dateien zu einem PDF` : `${n} Dateien in PDF umwandeln`) : 'In PDF umwandeln';
}

// ---------- Vorschau ----------
let pvToken = 0;
let pvDoc = null;
let pvFor = null;
let pvPage = 1;

function hint(html, cls = '') { $('#stage').innerHTML = `<div class="hint ${cls}">${html}</div>`; $('#nav').hidden = true; }

async function showPreview() {
  const tok = ++pvToken;
  const it = items.find((i) => i.id === selId);
  const label = $('#pvlabel');
  if (!it) { label.textContent = 'Vorschau'; hint('Hier siehst du, wie das PDF aussehen wird.'); return; }
  if (it.status === 'queued') { label.textContent = 'Vorschau'; hint('<div class="spin"></div>Gleich an der Reihe …'); return; }
  if (it.status === 'working') {
    label.textContent = 'Vorschau';
    hint(`<div class="scene" aria-hidden="true">
      <div class="sheet in ${it.kind}"><b>${LETTER[it.kind]}</b><i></i><i></i><i></i></div>
      <div class="machine"><span class="slot"></span><span class="lamp"></span><span class="gear">✦</span><span class="slot low"></span></div>
      ${SPARKS.map(([x, y, d], i) => `<span class="spark${i % 2 ? ' dot' : ''}" style="--x:${x}px;--y:${y}px;animation-delay:${d}s">${i % 2 ? '' : '✦'}</span>`).join('')}
      <div class="sheet out"><i></i><i></i><b>PDF</b></div>
    </div>Wird in PDF umgewandelt …`);
    return;
  }
  if (it.status === 'error' || !it.pdf) { label.textContent = 'Vorschau'; hint(esc(it.error || 'Keine Vorschau möglich.'), 'err'); return; }
  try {
    if (pvFor !== it.pdf) {
      const data = await api.readPdf(it.pdf);
      if (tok !== pvToken) return;
      const doc = await pdfjsLib.getDocument({ data }).promise;
      if (tok !== pvToken) { doc.destroy(); return; }
      if (pvDoc) pvDoc.destroy();
      pvDoc = doc; pvFor = it.pdf; pvPage = 1;
    }
    pvPage = Math.min(Math.max(1, pvPage), pvDoc.numPages);
    const page = await pvDoc.getPage(pvPage);
    if (tok !== pvToken) return;
    const stage = $('#stage');
    const base = page.getViewport({ scale: 1 });
    const scale = Math.min((stage.clientWidth - 28) / base.width, (stage.clientHeight - 24) / base.height, 1.7);
    const dpr = window.devicePixelRatio || 1;
    const vp = page.getViewport({ scale: scale * dpr });
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(vp.width); canvas.height = Math.floor(vp.height);
    canvas.style.width = Math.floor(vp.width / dpr) + 'px';
    await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
    if (tok !== pvToken) return;
    stage.replaceChildren(canvas);
    stage.scrollTop = 0;
    label.textContent = `Vorschau · Seite ${pvPage} von ${pvDoc.numPages}`;
    $('#nav').hidden = pvDoc.numPages < 2;
    $('#prev').disabled = pvPage <= 1;
    $('#next').disabled = pvPage >= pvDoc.numPages;
  } catch (e) {
    if (tok === pvToken) hint('Die Vorschau konnte nicht angezeigt werden.', 'err');
  }
}
function turn(d) { if (!pvDoc) return; const p = pvPage + d; if (p < 1 || p > pvDoc.numPages) return; pvPage = p; showPreview(); }

// ---------- Hinweis unten ----------
let toastTimer = null;
function toast(text, actions = []) {
  const el = $('#toast');
  el.innerHTML = `<span>${esc(text)}</span>`;
  for (const [label, fn] of actions) {
    const b = document.createElement('button');
    b.textContent = label;
    b.onclick = fn;
    el.appendChild(b);
  }
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.hidden = true; }, actions.length ? 9000 : 4500);
}

// ---------- Drucken, E-Mail, Kopieren (für die ausgewählte Datei) ----------
let acting = false;
async function act(kind) {
  const it = items.find((i) => i.id === selId);
  if (!it || !it.pdf || acting) return;
  acting = true; render();
  try {
    if (kind === 'print') {
      toast('Druck wird vorbereitet …');
      const r = await api.print(it.pdf);
      if (r.ok) toast('An den Drucker geschickt.');
      else if (r.canceled) $('#toast').hidden = true;
      else toast('Drucken hat nicht geklappt.');
    } else if (kind === 'mail') {
      toast('E-Mail wird geöffnet …');
      const r = await api.mail(it.pdf, it.name);
      if (r.ok) toast('Neue E-Mail mit dem PDF im Anhang ist offen.');
      else {
        const c = await api.copyFile(it.pdf, it.name);
        toast(c.ok ? 'Outlook ist nicht bereit. Das PDF ist kopiert – in deiner E-Mail mit Strg+V einfügen.' : 'Die E-Mail konnte nicht geöffnet werden.');
      }
    } else {
      const r = await api.copyFile(it.pdf, it.name);
      toast(r.ok ? 'PDF kopiert – mit Strg+V einfügen, wo du es brauchst.' : 'Kopieren hat nicht geklappt.');
    }
  } finally { acting = false; render(); }
}
window.__act = act;
$('#actPrint').onclick = () => act('print');
$('#actMail').onclick = () => act('mail');
$('#actCopy').onclick = () => act('copy');

// ---------- Bedienung ----------
$('#drop').onclick = async () => addPaths(await api.pick());
$('#clear').onclick = () => { items = []; selId = null; render(); showPreview(); };
$('#go').onclick = convertAll;
$('#prev').onclick = () => turn(-1);
$('#next').onclick = () => turn(1);

$('#list').onclick = (e) => {
  const row = e.target.closest('.row');
  if (!row) return;
  const id = Number(row.dataset.id);
  const idx = items.findIndex((i) => i.id === id);
  const it = items[idx];
  const act = e.target.closest('[data-act]')?.dataset.act;
  if (act === 'remove') {
    items.splice(idx, 1);
    if (selId === id) selId = (items[idx] || items[idx - 1] || {}).id || null;
    render(); showPreview();
    return;
  }
  if (act === 'up' || act === 'down') {
    const j = idx + (act === 'up' ? -1 : 1);
    if (j >= 0 && j < items.length) { [items[idx], items[j]] = [items[j], items[idx]]; render(); }
    return;
  }
  if (act === 'open' && it.saved) { api.open(it.saved); return; }
  if (selId !== id) { selId = id; render(); showPreview(); pump(); }
};
$('#list').ondblclick = (e) => {
  const row = e.target.closest('.row');
  const it = row && items.find((i) => i.id === Number(row.dataset.id));
  if (it && it.saved) api.open(it.saved);
};

function optChanged() {
  const it = items.find((i) => i.id === selId);
  if (!it || it.kind !== 'excel') return;
  it.opts = { activeOnly: $('#optActive').checked, fitWidth: $('#optFit').checked };
  Object.assign(it, { status: 'queued', pdf: null, saved: null, saveError: null });
  render(); showPreview(); pump();
}
$('#optAll').onchange = optChanged;
$('#optActive').onchange = optChanged;
$('#optFit').onchange = optChanged;

const saveSettings = () => api.setSettings(settings);
$('#merge').onchange = (e) => { settings.merge = e.target.checked; saveSettings(); render(); };
$('#dest').onclick = (e) => { e.stopPropagation(); $('#destmenu').hidden = !$('#destmenu').hidden; };
document.addEventListener('click', () => { $('#destmenu').hidden = true; });
$('#destSame').onclick = () => { settings.outDir = null; saveSettings(); render(); };
$('#destPick').onclick = async () => { const d = await api.pickFolder(); if (d) { settings.outDir = d; saveSettings(); render(); } };

let dragDepth = 0;
const hasFiles = (e) => e.dataTransfer && [...e.dataTransfer.types].includes('Files');
window.addEventListener('dragenter', (e) => { if (!hasFiles(e)) return; e.preventDefault(); dragDepth++; $('#veil').hidden = false; });
window.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
window.addEventListener('dragleave', () => { dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) $('#veil').hidden = true; });
window.addEventListener('drop', (e) => {
  e.preventDefault();
  dragDepth = 0; $('#veil').hidden = true;
  addPaths([...e.dataTransfer.files].map((f) => api.pathOf(f)).filter(Boolean));
});

window.addEventListener('keydown', (e) => {
  if (e.key === 'ArrowLeft') turn(-1);
  else if (e.key === 'ArrowRight') turn(1);
  else if (e.key === 'Delete' && selId) {
    const idx = items.findIndex((i) => i.id === selId);
    if (idx >= 0) { items.splice(idx, 1); selId = (items[idx] || items[idx - 1] || {}).id || null; render(); showPreview(); }
  } else if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && items.length) {
    const idx = items.findIndex((i) => i.id === selId) + (e.key === 'ArrowDown' ? 1 : -1);
    if (idx >= 0 && idx < items.length) { selId = items[idx].id; render(); showPreview(); pump(); e.preventDefault(); }
  }
});
let resizeTimer = null;
window.addEventListener('resize', () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(showPreview, 150); });

api.onAddPaths(addPaths);
api.onUpdateReady((v) => toast(`Version ${v} ist bereit und wird beim Schliessen installiert.`, [['Jetzt neu starten', () => api.installUpdate()]]));
api.version().then((v) => { $('#version').textContent = 'Version ' + v; });
(async () => {
  settings = Object.assign(settings, await api.getSettings());
  render();
  showPreview();
})();
