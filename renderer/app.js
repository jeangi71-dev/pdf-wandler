import * as pdfjsLib from '../node_modules/pdfjs-dist/build/pdf.mjs';
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('../node_modules/pdfjs-dist/build/pdf.worker.mjs', import.meta.url).href;

const api = window.api;
const $ = (s) => document.querySelector(s);
const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const LETTER = { excel: 'X', word: 'W', ppt: 'P', image: '▣', text: 'T', html: '‹›', pdf: 'PDF' };
const SPARKS = [[-78, -50, 0], [-96, -6, 0.1], [-70, 40, 0.22], [78, -50, 0.05], [98, -4, 0.16], [72, 42, 0.28], [-28, -70, 0.12], [30, -72, 0.2], [-100, 22, 0.3], [102, 20, 0.34]];
const baseName = (p) => p.split(/[\\/]/).pop();
const fmtSize = (b) => (b >= 1048576 ? (b / 1048576).toFixed(1).replace('.', ',') + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB');
const canShrink = (it) => it.kind === 'excel' || it.kind === 'word' || /\.(jpe?g|png)$/i.test(it.name);

let items = [];
let selId = null;
let seq = 0;
let pumping = false;
let saving = false;
let acting = false;
let panel = null;
let settings = { outDir: null, merge: false };
const closeDoc = (d) => { try { d.loadingTask.destroy(); } catch {} };
const current = () => items.find((i) => i.id === selId);

// ---------- Dateien hinzufuegen ----------
async function addPaths(paths, auto) {
  if (!paths || !paths.length) return;
  const { found, skipped } = await api.expand(paths);
  let added = 0;
  for (const f of found) {
    if (items.some((i) => i.path === f.path)) continue;
    items.push({
      id: ++seq, path: f.path, name: f.name, kind: f.kind, status: 'queued', auto: !!auto,
      opts: { activeOnly: false, fitWidth: false, small: false },
      edit: { pages: null, stamp: '', password: '' },
    });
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
      if (r.ok) {
        Object.assign(it, { status: 'ready', pdf: r.pdf, pages: r.pages, basePages: r.pages, bytes: r.bytes, mtime: r.mtime, sheets: r.sheets || 0, error: null, view: null, thumbs: null });
        it.edit.pages = null;
        if (it.edit.stamp) await refreshView(it, true);
      } else Object.assign(it, { status: 'error', pdf: null, view: null, error: r.error });
      render();
      if (it.id === selId) showPreview();
    }
  } finally { pumping = false; }
  const auto = items.filter((i) => i.auto && i.status === 'ready');
  if (auto.length && !saving) { auto.forEach((i) => { i.auto = false; }); saveItems(auto, false); }
}
const isIdle = () => !pumping && !saving && !acting && !items.some((i) => i.status === 'queued' || i.status === 'working');
window.__idle = isIdle;
window.__items = () => items.map((i) => ({ name: i.name, kind: i.kind, status: i.status, pages: i.pages, sheets: i.sheets, bytes: i.bytes, error: i.error || i.saveError || '' }));

// Bearbeitetes PDF (Seiten, Stempel) fuer Vorschau und Druck neu erstellen.
async function refreshView(it, quiet) {
  const r = await api.applyEdits(it.pdf, { pages: it.edit.pages, stamp: it.edit.stamp });
  it.view = r.ok && r.pdf !== it.pdf ? r.pdf : null;
  it.pages = it.edit.pages ? it.edit.pages.length : it.basePages;
  if (it.status === 'saved') it.status = 'ready';
  if (!quiet) { render(); if (it.id === selId) showPreview(); }
}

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
  await saveItems(todo, merge);
}
async function saveItems(todo, merge) {
  saving = true;
  render();
  const r = await api.save({ items: todo.map((i) => ({ id: i.id, src: i.path, pdf: i.pdf, kind: i.kind, edit: i.edit })), merge, outDir: settings.outDir });
  saving = false;
  if (r.canceled) { render(); return; }
  let failed = 0;
  for (const res of r.results) {
    const it = items.find((i) => i.id === res.id);
    if (!it) continue;
    if (res.ok) { it.status = 'saved'; it.saved = res.file; it.saveError = null; } else { it.saveError = res.error; failed++; }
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
  if (it.bytes) parts.push(fmtSize(it.bytes));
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

  const sel = current();
  const has = !!(sel && sel.pdf);
  if (!has && panel) panel = null;
  $('#actions').hidden = !has;
  $('#tools').hidden = !has;
  for (const b of document.querySelectorAll('#actions button')) b.disabled = !!acting;
  if (has) {
    const e = sel.edit;
    const set = (id, on, label) => { const b = $(id); b.classList.toggle('on', !!on); b.querySelector('span').textContent = label; };
    set('#tPages', e.pages || panel === 'pages', e.pages ? 'Seiten ✓' : 'Seiten');
    set('#tStamp', e.stamp || panel === 'stamp', e.stamp ? `Stempel: ${e.stamp}` : 'Stempel');
    set('#tPass', e.password || panel === 'pass', e.password ? 'Geschützt ✓' : 'Passwort');
    set('#tSmall', sel.opts.small, sel.opts.small ? 'Verkleinert ✓' : 'Verkleinern');
  }
  $('#panel').hidden = !panel;
  $('#stage').hidden = !!panel;
  const excel = sel && sel.kind === 'excel' && !panel;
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
  const it = current();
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
    const file = it.view || it.pdf;
    if (pvFor !== file) {
      const data = await api.readPdf(file);
      if (tok !== pvToken) return;
      const doc = await pdfjsLib.getDocument({ data }).promise;
      if (tok !== pvToken) { closeDoc(doc); return; }
      if (pvDoc) closeDoc(pvDoc);
      pvDoc = doc; pvFor = file; pvPage = 1;
    }
    pvPage = Math.min(Math.max(1, pvPage), pvDoc.numPages);
    const page = await pvDoc.getPage(pvPage);
    if (tok !== pvToken) return;
    const stage = $('#stage');
    const base = page.getViewport({ scale: 1 });
    const scale = Math.min((stage.clientWidth - 28) / base.width, (stage.clientHeight - 24) / base.height, 1.7);
    const dpr = window.devicePixelRatio || 1;
    const vp = page.getViewport({ scale: Math.max(0.1, scale) * dpr });
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(vp.width); canvas.height = Math.floor(vp.height);
    canvas.style.width = Math.floor(vp.width / dpr) + 'px';
    await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
    if (tok !== pvToken) return;
    stage.replaceChildren(canvas);
    stage.scrollTop = 0;
    label.textContent = `Vorschau · Seite ${pvPage} von ${pvDoc.numPages}`;
    $('#nav').hidden = pvDoc.numPages < 2 || !!panel;
    $('#prev').disabled = pvPage <= 1;
    $('#next').disabled = pvPage >= pvDoc.numPages;
  } catch (e) {
    if (tok === pvToken) hint('Die Vorschau konnte nicht angezeigt werden.', 'err');
  }
}
function turn(d) { if (!pvDoc || panel) return; const p = pvPage + d; if (p < 1 || p > pvDoc.numPages) return; pvPage = p; showPreview(); }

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
async function act(kind) {
  const it = current();
  if (!it || !it.pdf || acting) return;
  acting = true; render();
  try {
    if (kind === 'print') {
      toast('Druck wird vorbereitet …');
      const r = await api.print(it.view || it.pdf);
      if (r.ok) toast('An den Drucker geschickt.');
      else if (r.canceled) $('#toast').hidden = true;
      else toast('Drucken hat nicht geklappt.');
    } else if (kind === 'mail') {
      toast('E-Mail wird geöffnet …');
      const r = await api.mail(it.pdf, it.name, it.edit);
      if (r.ok) toast('Neue E-Mail mit dem PDF im Anhang ist offen.');
      else {
        const c = await api.copyFile(it.pdf, it.name, it.edit);
        toast(c.ok ? 'Outlook ist nicht bereit. Das PDF ist kopiert – in deiner E-Mail mit Strg+V einfügen.' : 'Die E-Mail konnte nicht geöffnet werden.');
      }
    } else {
      const r = await api.copyFile(it.pdf, it.name, it.edit);
      toast(r.ok ? 'PDF kopiert – mit Strg+V einfügen, wo du es brauchst.' : 'Kopieren hat nicht geklappt.');
    }
  } finally { acting = false; render(); }
}
window.__act = act;
$('#actPrint').onclick = () => act('print');
$('#actMail').onclick = () => act('mail');
$('#actCopy').onclick = () => act('copy');

// ---------- Werkzeuge: Seiten, Stempel, Passwort, Verkleinern ----------
function openPanel(name) {
  panel = panel === name ? null : name;
  render();
  if (panel) drawPanel(); else showPreview();
}
window.__panel = openPanel;

async function drawPanel() {
  const it = current();
  if (!it || !panel) return;
  const body = $('#panelBody');
  if (panel === 'stamp') {
    $('#panelTitle').textContent = 'Stempel quer über jede Seite';
    const std = ['Entwurf', 'Bezahlt', 'Kopie'];
    const cur = it.edit.stamp;
    const custom = cur && !std.some((s) => s.toUpperCase() === cur.toUpperCase()) ? cur : '';
    body.innerHTML = `<div class="chips">
        <button class="chip${!cur ? ' on' : ''}" data-stamp="">Kein Stempel</button>
        ${std.map((s) => `<button class="chip${cur.toUpperCase() === s.toUpperCase() ? ' on' : ''}" data-stamp="${s}">${s}</button>`).join('')}
      </div>
      <label class="field">Eigener Text<div class="line"><input id="stampText" maxlength="30" placeholder="z. B. Mahnung" value="${esc(custom)}"><button class="btn" id="stampOk">Übernehmen</button></div></label>
      <p class="note">Der Stempel erscheint halb durchsichtig auf allen Seiten. Das Original bleibt unverändert.</p>`;
    const apply = async (text) => { it.edit.stamp = text.trim(); await refreshView(it, true); panel = null; render(); showPreview(); };
    body.querySelectorAll('[data-stamp]').forEach((b) => { b.onclick = () => apply(b.dataset.stamp); });
    $('#stampOk').onclick = () => apply($('#stampText').value);
    $('#stampText').onkeydown = (e) => { if (e.key === 'Enter') apply($('#stampText').value); e.stopPropagation(); };
  } else if (panel === 'pass') {
    $('#panelTitle').textContent = 'PDF mit Passwort schützen';
    body.innerHTML = `<label class="field">Passwort<div class="line"><input id="passText" maxlength="60" placeholder="Passwort eingeben" value="${esc(it.edit.password)}"><button class="btn" id="passOk">Schützen</button></div></label>
      ${it.edit.password ? '<button class="link" id="passOff">Passwort entfernen</button>' : ''}
      <p class="note">Wer das PDF öffnen will, muss dieses Passwort eingeben. Merk es dir gut – ohne Passwort lässt sich das PDF nicht mehr öffnen. Die Vorschau hier bleibt sichtbar.</p>`;
    const apply = (pw) => {
      it.edit.password = pw;
      if (it.status === 'saved') it.status = 'ready';
      panel = null; render(); showPreview();
      toast(pw ? 'Das PDF wird beim Speichern, Senden und Kopieren geschützt.' : 'Passwortschutz entfernt.');
    };
    $('#passOk').onclick = () => { const v = $('#passText').value; if (v) apply(v); else $('#passText').focus(); };
    $('#passText').onkeydown = (e) => { if (e.key === 'Enter') $('#passOk').click(); e.stopPropagation(); };
    if ($('#passOff')) $('#passOff').onclick = () => apply('');
    $('#passText').focus();
  } else if (panel === 'pages') {
    $('#panelTitle').textContent = 'Seiten drehen, löschen, umsortieren';
    body.innerHTML = '<div class="hint"><div class="spin"></div>Seiten werden geladen …</div>';
    if (!it.thumbs) {
      const doc = await pdfjsLib.getDocument({ data: await api.readPdf(it.pdf) }).promise;
      const thumbs = [];
      for (let n = 1; n <= doc.numPages; n++) {
        const page = await doc.getPage(n);
        const base = page.getViewport({ scale: 1 });
        const vp = page.getViewport({ scale: 150 / Math.max(base.width, base.height) });
        const c = document.createElement('canvas');
        c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
        await page.render({ canvas: c, canvasContext: c.getContext('2d'), viewport: vp }).promise;
        thumbs.push(c.toDataURL('image/jpeg', 0.8));
      }
      closeDoc(doc);
      it.thumbs = thumbs;
    }
    if (panel !== 'pages' || current() !== it) return;
    drawPages(it);
  }
}

function drawPages(it) {
  const order = it.edit.pages || it.thumbs.map((_, i) => ({ src: i, rot: 0 }));
  const body = $('#panelBody');
  body.innerHTML = `<div class="thumbs">${order.map((p, i) => `
      <div class="thumb" draggable="true" data-i="${i}">
        <div class="tbox"><img src="${it.thumbs[p.src]}" style="transform:rotate(${p.rot}deg)" draggable="false"></div>
        <div class="tbar"><span>${i + 1}</span>
          <button data-do="rot" title="Drehen">⟳</button>
          <button data-do="del" title="Seite löschen" ${order.length < 2 ? 'disabled' : ''}>✕</button></div>
      </div>`).join('')}</div>
    <div class="panelfoot"><span class="note">Seite mit der Maus an eine andere Stelle ziehen = umsortieren.</span>
      ${it.edit.pages ? '<button class="link" id="pagesReset">Zurücksetzen</button>' : ''}<button class="btn" id="pagesDone">Fertig</button></div>`;
  const commit = async (next) => { it.edit.pages = next; await refreshView(it, true); render(); drawPages(it); };
  body.querySelectorAll('.thumb').forEach((el) => {
    const i = Number(el.dataset.i);
    el.querySelector('[data-do=rot]').onclick = () => commit(order.map((p, k) => (k === i ? { src: p.src, rot: (p.rot + 90) % 360 } : p)));
    el.querySelector('[data-do=del]').onclick = () => { if (order.length > 1) commit(order.filter((_, k) => k !== i)); };
    el.ondragstart = (e) => { e.dataTransfer.setData('text/x-seite', String(i)); e.dataTransfer.effectAllowed = 'move'; el.classList.add('drag'); };
    el.ondragend = () => el.classList.remove('drag');
    el.ondragover = (e) => { if ([...e.dataTransfer.types].includes('text/x-seite')) { e.preventDefault(); el.classList.add('over'); } };
    el.ondragleave = () => el.classList.remove('over');
    el.ondrop = (e) => {
      e.preventDefault(); e.stopPropagation();
      const from = Number(e.dataTransfer.getData('text/x-seite'));
      if (Number.isNaN(from) || from === i) return;
      const next = order.slice();
      const [moved] = next.splice(from, 1);
      next.splice(i, 0, moved);
      commit(next);
    };
  });
  if ($('#pagesReset')) $('#pagesReset').onclick = () => commit(null);
  $('#pagesDone').onclick = () => { panel = null; render(); showPreview(); };
}

$('#tPages').onclick = () => openPanel('pages');
$('#tStamp').onclick = () => openPanel('stamp');
$('#tPass').onclick = () => openPanel('pass');
$('#panelClose').onclick = () => { panel = null; render(); showPreview(); };
$('#tSmall').onclick = () => {
  const it = current();
  if (!it) return;
  if (!canShrink(it)) { toast('Verkleinern geht bei Excel, Word und Fotos (JPG, PNG). Diese Datei bleibt, wie sie ist.'); return; }
  it.opts = { ...it.opts, small: !it.opts.small };
  Object.assign(it, { status: 'queued', pdf: null, view: null, saved: null, saveError: null });
  panel = null;
  render(); showPreview(); pump();
  toast(it.opts.small ? 'Wird kleiner gemacht: Bilder werden für E-Mail verkleinert.' : 'Wieder in voller Qualität.');
};

// ---------- Geänderte Originale erkennen ----------
// Wer die Datei in Word/Excel korrigiert und speichert, bekommt beim Zurückkehren automatisch das neue PDF.
async function checkChanged() {
  const list = items.filter((i) => i.mtime && (i.status === 'ready' || i.status === 'saved'));
  if (!list.length || saving || acting) return;
  const now = await api.mtimes(list.map((i) => i.path));
  let n = 0;
  list.forEach((it, k) => {
    if (now[k] && now[k] !== it.mtime && items.includes(it) && (it.status === 'ready' || it.status === 'saved')) {
      Object.assign(it, { status: 'queued', pdf: null, view: null, saved: null, saveError: null, thumbs: null });
      n++;
    }
  });
  if (!n) return;
  if (panel) panel = null;
  render(); showPreview(); pump();
  toast(n === 1 ? 'Das Original wurde geändert – das PDF wird neu erstellt.' : `${n} Originale wurden geändert – die PDFs werden neu erstellt.`);
}
window.addEventListener('focus', checkChanged);
window.__checkChanged = checkChanged;

// ---------- Einführung und Hilfe ----------
function showIntro(on) { $('#intro').hidden = !on; }
$('#help').onclick = () => showIntro(true);
$('#introClose').onclick = $('#introOk').onclick = () => {
  showIntro(false);
  if (!settings.introSeen) { settings.introSeen = true; saveSettings(); }
};

// ---------- Bedienung ----------
$('#drop').onclick = async () => addPaths(await api.pick());
$('#clear').onclick = () => { items = []; selId = null; panel = null; render(); showPreview(); };
$('#go').onclick = convertAll;
$('#prev').onclick = () => turn(-1);
$('#next').onclick = () => turn(1);

function select(id) {
  if (selId === id) return;
  selId = id; panel = null;
  render(); showPreview(); pump();
}

$('#list').onclick = (e) => {
  const row = e.target.closest('.row');
  if (!row) return;
  const id = Number(row.dataset.id);
  const idx = items.findIndex((i) => i.id === id);
  const it = items[idx];
  const actName = e.target.closest('[data-act]')?.dataset.act;
  if (actName === 'remove') {
    items.splice(idx, 1);
    if (selId === id) { selId = (items[idx] || items[idx - 1] || {}).id || null; panel = null; }
    render(); showPreview();
    return;
  }
  if (actName === 'up' || actName === 'down') {
    const j = idx + (actName === 'up' ? -1 : 1);
    if (j >= 0 && j < items.length) { [items[idx], items[j]] = [items[j], items[idx]]; render(); }
    return;
  }
  if (actName === 'open' && it.saved) { api.open(it.saved); return; }
  select(id);
};
$('#list').ondblclick = (e) => {
  const row = e.target.closest('.row');
  const it = row && items.find((i) => i.id === Number(row.dataset.id));
  if (it && it.saved) api.open(it.saved);
};

function optChanged() {
  const it = current();
  if (!it || it.kind !== 'excel') return;
  it.opts = { ...it.opts, activeOnly: $('#optActive').checked, fitWidth: $('#optFit').checked };
  Object.assign(it, { status: 'queued', pdf: null, view: null, saved: null, saveError: null });
  render(); showPreview(); pump();
}
$('#optAll').onchange = optChanged;
$('#optActive').onchange = optChanged;
$('#optFit').onchange = optChanged;

function saveSettings() {
  const { __test, __intro, ...keep } = settings;
  api.setSettings(keep);
}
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
  if (!hasFiles(e)) return;
  addPaths([...e.dataTransfer.files].map((f) => api.pathOf(f)).filter(Boolean));
});

window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    if (!$('#intro').hidden) $('#introOk').click();
    else if (panel) { panel = null; render(); showPreview(); }
    return;
  }
  if (panel || !$('#intro').hidden) return;
  if (e.key === 'ArrowLeft') turn(-1);
  else if (e.key === 'ArrowRight') turn(1);
  else if (e.key === 'Delete' && selId) {
    const idx = items.findIndex((i) => i.id === selId);
    if (idx >= 0) { items.splice(idx, 1); selId = (items[idx] || items[idx - 1] || {}).id || null; render(); showPreview(); }
  } else if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && items.length) {
    const idx = items.findIndex((i) => i.id === selId) + (e.key === 'ArrowDown' ? 1 : -1);
    if (idx >= 0 && idx < items.length) { select(items[idx].id); e.preventDefault(); }
  }
});
let resizeTimer = null;
window.addEventListener('resize', () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(() => { if (!panel) showPreview(); }, 150); });

api.onAddPaths(addPaths);
// Neue Version: Der Hinweis bleibt stehen, bis man sich entschieden hat, und sagt genau, was zu tun ist.
let updateShown = false;
function showUpdate(v) {
  if (!v || updateShown) return;
  updateShown = true;
  const el = $('#update');
  $('#updateTitle').textContent = `Die neue Version ${v} ist da`;
  el.hidden = false;
  $('#updateNow').onclick = () => {
    $('#updateNow').disabled = true;
    $('#updateLater').hidden = true;
    $('#updateTitle').textContent = 'Einen Moment …';
    $('#updateText').textContent = 'Das Programm schliesst sich und öffnet sich in etwa einer Minute von selbst wieder.';
    api.installUpdate();
  };
  $('#updateLater').onclick = () => {
    el.hidden = true;
    toast('In Ordnung. Die neue Version wird eingerichtet, sobald du das Programm schliesst.');
  };
}
api.onUpdateReady(showUpdate);
api.updateVersion().then(showUpdate);
api.version().then((v) => { $('#version').textContent = 'Version ' + v; });
(async () => {
  settings = Object.assign(settings, await api.getSettings());
  render();
  showPreview();
  if (settings.__intro || (!settings.introSeen && !settings.__test)) showIntro(true);
})();
