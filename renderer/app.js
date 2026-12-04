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
      opts: { activeOnly: false, fitWidth: false, small: false, sheetNames: null },
      edit: { pages: null, stamp: '', password: '', texts: [] },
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
        // Textänderungen gelten nur für genau dieses PDF: nach einer Änderung am Original oder an den Blättern stimmen die Stellen nicht mehr.
        const same = it.textFor === r.pdf || (it.textMtime === r.mtime && it.textPages === r.pages && it.textSheets === JSON.stringify(it.opts.sheetNames));
        const lost = !same && it.edit.texts.length;
        if (!same) it.edit.texts = [];
        Object.assign(it, { status: 'ready', pdf: r.pdf, pages: r.pages, basePages: r.pages, bytes: r.bytes, mtime: r.mtime, sheets: r.sheets || 0, sheetNames: r.sheetNames || [], error: null, view: null, thumbs: null });
        Object.assign(it, { textFor: r.pdf, textMtime: r.mtime, textPages: r.pages, textSheets: JSON.stringify(it.opts.sheetNames) });
        it.edit.pages = null;
        if (it.edit.stamp || it.edit.texts.length) await refreshView(it, true);
        if (lost) toast('Die Datei wurde neu umgewandelt – die Textänderungen im PDF sind dabei entfallen.');
      } else Object.assign(it, { status: 'error', pdf: null, view: null, error: r.error });
      render();
      if (it.id === selId) showPreview();
    }
  } finally { pumping = false; }
  const auto = items.filter((i) => i.auto && i.status === 'ready');
  if (auto.length && !saving) { auto.forEach((i) => { i.auto = false; }); saveItems(auto, false); }
}
const isIdle = () => !pumping && !saving && !acting && !(pick && pick.loading) && !items.some((i) => i.status === 'queued' || i.status === 'working');
window.__idle = isIdle;
window.__items = () => items.map((i) => ({ name: i.name, kind: i.kind, status: i.status, pages: i.pages, sheets: i.sheets, bytes: i.bytes, error: i.error || i.saveError || '' }));

// Bearbeitetes PDF (Seiten, Stempel) fuer Vorschau und Druck neu erstellen.
async function refreshView(it, quiet) {
  const r = await api.applyEdits(it.pdf, { pages: it.edit.pages, stamp: it.edit.stamp, texts: it.edit.texts });
  it.view = r.ok && r.pdf !== it.pdf ? r.pdf : null;
  it.pages = it.edit.pages ? it.edit.pages.length : it.basePages;
  if (it.status === 'saved') it.status = 'ready';
  if (!quiet) { render(); if (it.id === selId) showPreview(); }
}

// ---------- Speichern ----------
async function convertAll(direct) {
  if (saving || pick || ted || !items.length) return;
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
  // Zusammenfügen: zuerst alle Seiten zeigen, damit man auswählen kann, was ins PDF kommt.
  if (merge && direct !== true) { saving = false; render(); openPick(todo); return; }
  await saveItems(todo, merge);
}
async function saveItems(todo, merge, chosen) {
  saving = true;
  render();
  const r = await api.save({ items: todo.map((i) => ({ id: i.id, src: i.path, pdf: i.pdf, kind: i.kind, edit: i.edit })), merge, outDir: settings.outDir, pick: chosen });
  saving = false;
  if (r.canceled) { render(); return r; }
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
  return r;
}
window.__convertAll = () => convertAll(true);

// ---------- Seitenübersicht vor dem Zusammenfügen ----------
// Alle Seiten aller Dateien als kleine Blätter: herausnehmen, zurückholen, umsortieren, gross ansehen.
let pick = null;
let pickToken = 0;
async function openPick(todo) {
  const tok = ++pickToken;
  pick = { list: [], docs: new Map(), todo, loading: true, zoom: -1 };
  $('#pick').hidden = false;
  $('#zoom').hidden = true;
  $('#pickOk').disabled = true;
  $('#pickOk').textContent = 'Seiten übernehmen';
  $('#pickCount').textContent = '';
  const body = $('#pickBody');
  body.innerHTML = '<div class="hint"><div class="spin"></div><span id="pickLoad">Seiten werden geladen …</span></div>';
  const total = todo.reduce((n, it) => n + (it.pages || 0), 0);
  let done = 0;
  try {
    for (const it of todo) {
      const doc = await pdfjsLib.getDocument({ data: await api.readPdf(it.view || it.pdf) }).promise;
      if (tok !== pickToken) { closeDoc(doc); return; }
      pick.docs.set(it.id, doc);
      for (let n = 1; n <= doc.numPages; n++) {
        const page = await doc.getPage(n);
        const base = page.getViewport({ scale: 1 });
        const vp = page.getViewport({ scale: 260 / Math.max(base.width, base.height) });
        const c = document.createElement('canvas');
        c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
        await page.render({ canvas: c, canvasContext: c.getContext('2d'), viewport: vp }).promise;
        if (tok !== pickToken) return;
        pick.list.push({ id: it.id, page: n - 1, off: false, thumb: c.toDataURL('image/jpeg', 0.8) });
        done++;
        const el = $('#pickLoad');
        if (el) el.textContent = `Seiten werden geladen … ${done} von ${Math.max(total, done)}`;
      }
    }
  } catch (e) {
    if (tok === pickToken) { closePick(); toast('Die Seiten konnten nicht angezeigt werden.'); }
    return;
  }
  pick.loading = false;
  drawPick();
}
function closePick() {
  pickToken++;
  if (pick) for (const d of pick.docs.values()) closeDoc(d);
  pick = null;
  $('#pick').hidden = true;
  $('#zoom').hidden = true;
}
function drawPick() {
  const { list } = pick;
  const body = $('#pickBody');
  const top = body.scrollTop;
  const on = list.filter((p) => !p.off).length;
  const files = new Set(list.filter((p) => !p.off).map((p) => p.id)).size;
  $('#pickCount').textContent = `${on} von ${list.length} Seiten · ${files} ${files === 1 ? 'Datei' : 'Dateien'}`;
  $('#pickOk').disabled = !on || saving;
  $('#pickOk').textContent = on === 1 ? 'Diese Seite übernehmen' : `Diese ${on} Seiten übernehmen`;
  $('#pickAll').hidden = on === list.length;
  let html = '';
  let last = null;
  let nr = 0;
  list.forEach((p, i) => {
    if (p.id !== last) {
      const it = items.find((x) => x.id === p.id) || { kind: 'pdf', name: '' };
      html += `<div class="pickfile"><span class="ficon ${it.kind}">${LETTER[it.kind]}</span>${esc(it.name)}</div>`;
      last = p.id;
    }
    if (!p.off) nr++;
    html += `<div class="pthumb${p.off ? ' off' : ''}" draggable="true" data-i="${i}">
      <div class="pbox"><img src="${p.thumb}" draggable="false"></div>
      <button class="px" type="button" title="${p.off ? 'Seite wieder aufnehmen' : 'Seite herausnehmen'}">${p.off ? '↩' : '✕'}</button>
      <span class="pn">${p.off ? 'herausgenommen' : 'Seite ' + nr}</span></div>`;
  });
  body.innerHTML = html;
  body.scrollTop = top;
  body.querySelectorAll('.pthumb').forEach((el) => {
    const i = Number(el.dataset.i);
    el.querySelector('.px').onclick = (e) => { e.stopPropagation(); list[i].off = !list[i].off; drawPick(); };
    el.ondblclick = () => zoomPick(i);
    el.ondragstart = (e) => { e.dataTransfer.setData('text/x-blatt', String(i)); e.dataTransfer.effectAllowed = 'move'; el.classList.add('drag'); };
    el.ondragend = () => el.classList.remove('drag');
    el.ondragover = (e) => { if ([...e.dataTransfer.types].includes('text/x-blatt')) { e.preventDefault(); el.classList.add('over'); } };
    el.ondragleave = () => el.classList.remove('over');
    el.ondrop = (e) => {
      e.preventDefault(); e.stopPropagation();
      const from = Number(e.dataTransfer.getData('text/x-blatt'));
      if (Number.isNaN(from) || from === i) return;
      const [moved] = list.splice(from, 1);
      list.splice(i, 0, moved);
      drawPick();
    };
  });
}
// Eine Seite gross zum Lesen; mit den Pfeilen blättert man durch alle Seiten der Übersicht.
async function zoomPick(i) {
  if (!pick || pick.loading || i < 0 || i >= pick.list.length) return;
  pick.zoom = i;
  const p = pick.list[i];
  const it = items.find((x) => x.id === p.id) || { name: '' };
  $('#zoom').hidden = false;
  $('#zoomTitle').textContent = `${it.name} · Seite ${p.page + 1}`;
  $('#zoomPrev').disabled = i === 0;
  $('#zoomNext').disabled = i === pick.list.length - 1;
  $('#zoomToggle').textContent = p.off ? 'Wieder aufnehmen' : 'Seite herausnehmen';
  const stage = $('#zoomStage');
  try {
    const page = await pick.docs.get(p.id).getPage(p.page + 1);
    if (!pick || pick.zoom !== i) return;
    const base = page.getViewport({ scale: 1 });
    const scale = Math.max(0.2, Math.min((stage.clientWidth - 60) / base.width, 2.2));
    const dpr = window.devicePixelRatio || 1;
    const vp = page.getViewport({ scale: scale * dpr });
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(vp.width); canvas.height = Math.floor(vp.height);
    canvas.style.width = Math.floor(vp.width / dpr) + 'px';
    canvas.classList.toggle('off', p.off);
    await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
    if (!pick || pick.zoom !== i) return;
    stage.replaceChildren(canvas);
    stage.scrollTop = 0;
  } catch (e) { stage.innerHTML = '<div class="hint err">Diese Seite konnte nicht angezeigt werden.</div>'; }
}
function closeZoom() { if (pick) pick.zoom = -1; $('#zoom').hidden = true; if (pick && !pick.loading) drawPick(); }
$('#zoomClose').onclick = closeZoom;
$('#zoomStage').ondblclick = closeZoom;
$('#zoomPrev').onclick = () => zoomPick(pick.zoom - 1);
$('#zoomNext').onclick = () => zoomPick(pick.zoom + 1);
$('#zoomToggle').onclick = () => { const p = pick.list[pick.zoom]; p.off = !p.off; zoomPick(pick.zoom); };
$('#pickClose').onclick = $('#pickCancel').onclick = closePick;
$('#pickAll').onclick = () => { pick.list.forEach((p) => { p.off = false; }); drawPick(); };
$('#pickOk').onclick = async () => {
  if (!pick || pick.loading || saving) return;
  const chosen = pick.list.filter((p) => !p.off).map((p) => ({ id: p.id, page: p.page }));
  if (!chosen.length) return;
  $('#pickOk').disabled = true;
  const r = await saveItems(pick.todo, true, chosen);
  if (r && r.canceled) { if (pick) drawPick(); return; }
  closePick();
};
window.__pick = () => pick && { loading: pick.loading, list: pick.list.map((p) => ({ id: p.id, page: p.page, off: p.off })) };
window.__pickDo = (what, i) => {
  if (what === 'toggle') { pick.list[i].off = !pick.list[i].off; drawPick(); }
  else if (what === 'zoom') return zoomPick(i);
  else if (what === 'move') { const [m] = pick.list.splice(i[0], 1); pick.list.splice(i[1], 0, m); drawPick(); }
  else if (what === 'ok') return $('#pickOk').onclick();
};
window.__openPick = () => convertAll();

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
  $('#toolbox').hidden = !has;
  for (const b of document.querySelectorAll('#actions button')) b.disabled = !!acting;
  if (has) {
    const e = sel.edit;
    const set = (id, on, label) => { const b = $(id); b.classList.toggle('on', !!on); b.querySelector('span').textContent = label; };
    set('#tText', e.texts.length, e.texts.length ? 'Text geändert ✓' : 'Ändern');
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
    $('#optFit').checked = sel.opts.fitWidth;
    const names = sel.sheetNames || [];
    $('#sheetBox').hidden = names.length < 2;
    if (names.length > 1) {
      const on = sel.opts.sheetNames;
      $('#sheetAll').hidden = !on;
      $('#sheetList').innerHTML = names.map((n, i) => `<label title="${esc(n)}"><input type="checkbox" data-sheet="${i}" ${!on || on.includes(n) ? 'checked' : ''}><span>${esc(n)}</span></label>`).join('');
    }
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

// ---------- Text im PDF ändern: Text anklicken und neu schreiben, leere Stelle anklicken und Text hinzufügen ----------
// Der alte Text wird in der Hintergrundfarbe abgedeckt, der neue an derselben Stelle geschrieben (applyEdits im Hauptprozess).
let ted = null;
const near = (a, b) => Math.abs(a - b) < 0.6;
function groupLines(tc, page) {
  const out = [];
  let cur = null;
  for (const item of tc.items) {
    if (!item.str || !item.transform) continue;
    const [a, b, c, d, e, f] = item.transform;
    if (Math.abs(b) > 0.01 || Math.abs(c) > 0.01 || a <= 0) { cur = null; continue; }
    const size = Math.abs(d) || item.height || 10;
    if (!item.str.trim()) { if (cur) cur.gap = true; continue; }
    const gap = cur ? e - (cur.x + cur.w) : 0;
    if (cur && cur.font === item.fontName && Math.abs(f - cur.y) < 0.5 && gap > -1.5 && gap < size * 0.7) {
      if ((cur.gap || gap > size * 0.18) && !cur.text.endsWith(' ') && !item.str.startsWith(' ')) cur.text += ' ';
      cur.text += item.str; cur.w = e + item.width - cur.x; cur.gap = false;
    } else {
      let name = '';
      let serifFont = false;
      try { const fo = page.commonObjs.get(item.fontName) || {}; name = String(fo.name || ''); serifFont = !!fo.isSerifFont; } catch {}
      const fam = String((tc.styles[item.fontName] || {}).fontFamily || '');
      cur = { x: e, y: f, w: item.width, size, text: item.str, font: item.fontName, gap: false,
        bold: /bold|black|heavy|semib|demi/i.test(name), serif: serifFont || (/serif/i.test(fam) && !/sans/i.test(fam)) || /times|georgia|cambria|garamond|palatino/i.test(name) };
      out.push(cur);
    }
  }
  out.forEach((l) => { l.text = l.text.replace(/\s+$/, ''); });
  return out.filter((l) => l.text && l.w > 0);
}
// Kasten eines Textes in Bildschirmpunkten.
function tedBox(t) {
  const vp = ted.vp;
  const [x1, y1] = vp.convertToViewportPoint(t.x, t.y - t.size * 0.24);
  const [x2, y2] = vp.convertToViewportPoint(t.x + Math.max(t.w, 0), t.y + t.size * 0.94);
  return { left: Math.min(x1, x2), top: Math.min(y1, y2), width: Math.abs(x2 - x1), height: Math.abs(y2 - y1) };
}
// Hintergrund- und Schriftfarbe an der Stelle aus dem gezeichneten Bild lesen.
function tedColors(box) {
  const k = ted.dpr, cv = ted.canvas;
  const x = Math.max(0, Math.floor(box.left * k)), y = Math.max(0, Math.floor(box.top * k));
  const w = Math.max(2, Math.min(cv.width - x, Math.ceil(box.width * k))), h = Math.max(2, Math.min(cv.height - y, Math.ceil(box.height * k)));
  let d;
  try { d = cv.getContext('2d').getImageData(x, y, w, h).data; } catch { return { bg: [255, 255, 255], fg: [0, 0, 0] }; }
  const groups = new Map();
  const edge = (i) => {
    const key = (d[i] >> 3) + ',' + (d[i + 1] >> 3) + ',' + (d[i + 2] >> 3);
    const g = groups.get(key) || [0, 0, 0, 0];
    g[0] += d[i]; g[1] += d[i + 1]; g[2] += d[i + 2]; g[3]++;
    groups.set(key, g);
  };
  for (let px = 0; px < w; px++) { edge(px * 4); edge(((h - 1) * w + px) * 4); }
  for (let py = 0; py < h; py++) { edge(py * w * 4); edge((py * w + w - 1) * 4); }
  const top = [...groups.values()].sort((p, q) => q[3] - p[3])[0];
  const bg = [top[0] / top[3], top[1] / top[3], top[2] / top[3]].map(Math.round);
  let best = 0, fg = null;
  for (let i = 0; i < d.length; i += 4) {
    const dist = Math.abs(d[i] - bg[0]) + Math.abs(d[i + 1] - bg[1]) + Math.abs(d[i + 2] - bg[2]);
    if (dist > best) { best = dist; fg = [d[i], d[i + 1], d[i + 2]]; }
  }
  if (!fg || best < 90) fg = bg[0] + bg[1] + bg[2] > 380 ? [0, 0, 0] : [255, 255, 255];
  return { bg, fg };
}
async function openTed() {
  const it = current();
  if (!it || !it.pdf || ted) return;
  const order = it.edit.pages;
  const start = order && order[pvPage - 1] ? order[pvPage - 1].src + 1 : pvPage;
  ted = { it, doc: null, n: 1, dirty: false, lines: [], busy: true };
  $('#ted').hidden = false;
  $('#tedStage').innerHTML = '<div class="hint"><div class="spin"></div>Seite wird geladen …</div>';
  try {
    ted.doc = await pdfjsLib.getDocument({ data: await api.readPdf(it.pdf), fontExtraProperties: true }).promise;
    ted.n = Math.min(Math.max(1, start || 1), ted.doc.numPages);
    await drawTed();
  } catch (e) { await closeTed(); toast('Die Seite konnte nicht zum Bearbeiten geöffnet werden.'); }
}
async function drawTed() {
  const t = ted;
  t.busy = true;
  const stage = $('#tedStage');
  const page = await t.doc.getPage(t.n);
  const base = page.getViewport({ scale: 1 });
  const scale = Math.max(0.3, Math.min((stage.clientWidth - 60) / base.width, 2));
  const dpr = window.devicePixelRatio || 1;
  const vp = page.getViewport({ scale: scale * dpr });
  const canvas = document.createElement('canvas');
  canvas.width = Math.floor(vp.width); canvas.height = Math.floor(vp.height);
  canvas.style.width = canvas.width / dpr + 'px'; canvas.style.height = canvas.height / dpr + 'px';
  await page.render({ canvas, canvasContext: canvas.getContext('2d', { willReadFrequently: true }), viewport: vp }).promise;
  const tc = await page.getTextContent();
  if (ted !== t) return;
  Object.assign(t, { vp: page.getViewport({ scale }), scale, dpr, canvas, lines: groupLines(tc, page), busy: false });
  const wrap = document.createElement('div');
  wrap.className = 'tedpage';
  wrap.style.width = canvas.style.width; wrap.style.height = canvas.style.height;
  const layer = document.createElement('div');
  layer.className = 'tedlayer'; layer.id = 'tedLayer';
  wrap.append(canvas, layer);
  stage.replaceChildren(wrap);
  stage.scrollTop = 0;
  layer.onclick = (e) => {
    if (e.target.closest('.tedin')) return;
    if (layer.querySelector('.tedin')) { layer.querySelector('.tedin').blur(); return; }
    const hit = e.target.closest('[data-line],[data-edit]');
    if (hit && hit.dataset.line) tedInput({ line: t.lines[Number(hit.dataset.line)] });
    else if (hit) tedInput({ edit: t.it.edit.texts[Number(hit.dataset.edit)] });
    else {
      const r = layer.getBoundingClientRect();
      const sizes = t.lines.map((l) => l.size).sort((p, q) => p - q);
      const size = sizes.length ? sizes[Math.floor(sizes.length / 2)] : 11;
      const [x, y] = t.vp.convertToPdfPoint(e.clientX - r.left, e.clientY - r.top + size * 0.3 * t.scale);
      tedInput({ fresh: { p: t.n - 1, x, y, w: 0, size, text: '', neu: true, bold: false, serif: false } });
    }
  };
  drawTedLayer();
}
function drawTedLayer() {
  const t = ted;
  const texts = t.it.edit.texts;
  $('#tedTitle').textContent = `Text ändern · ${t.it.name}`;
  $('#tedPage').textContent = `Seite ${t.n} von ${t.doc.numPages}`;
  $('#tedPrev').disabled = t.n <= 1;
  $('#tedNext').disabled = t.n >= t.doc.numPages;
  $('#tedReset').hidden = !texts.length;
  const px = (b) => `left:${b.left.toFixed(1)}px;top:${b.top.toFixed(1)}px;width:${b.width.toFixed(1)}px;height:${b.height.toFixed(1)}px`;
  const changed = (l) => texts.some((x) => !x.neu && x.p === t.n - 1 && near(x.x, l.x) && near(x.y, l.y));
  let html = t.lines.map((l, i) => (changed(l) ? '' : `<div class="tl" data-line="${i}" style="${px(tedBox(l))}"></div>`)).join('');
  texts.forEach((x, i) => {
    if (x.p !== t.n - 1) return;
    const b = tedBox(x);
    const font = `font:${x.bold ? 700 : 400} ${(x.size * t.scale).toFixed(2)}px/${b.height.toFixed(1)}px ${x.serif ? '"Times New Roman",serif' : 'Arial,Helvetica,sans-serif'}`;
    html += `<div class="tc" data-edit="${i}" style="${px(b)};${x.neu ? '' : `background:rgb(${x.bg.join(',')});`}color:rgb(${x.fg.join(',')});${font}"><span>${esc(x.text)}</span></div>`;
  });
  $('#tedLayer').innerHTML = html;
}
function tedCommit(target, value) {
  const t = ted;
  const texts = t.it.edit.texts;
  value = value.replace(/\s+$/, '');
  if (target.line) {
    const l = target.line;
    if (value === l.text) return;
    const { bg, fg } = tedColors(tedBox(l));
    texts.push({ p: t.n - 1, x: l.x, y: l.y, w: l.w, size: l.size, text: value, orig: l.text, bg, fg, bold: l.bold, serif: l.serif, neu: false });
  } else if (target.edit) {
    const x = target.edit;
    if ((x.neu && !value.trim()) || (!x.neu && value === x.orig)) texts.splice(texts.indexOf(x), 1);
    else if (value === x.text) return;
    else x.text = value;
  } else {
    if (!value.trim()) return;
    const f = target.fresh;
    const [vx, vy] = t.vp.convertToViewportPoint(f.x, f.y);
    const { bg } = tedColors({ left: vx, top: vy - f.size * t.scale, width: 40, height: f.size * t.scale });
    texts.push({ ...f, text: value, bg, fg: bg[0] + bg[1] + bg[2] > 380 ? [0, 0, 0] : [255, 255, 255] });
  }
  t.dirty = true;
}
function tedInput(target) {
  const t = ted;
  const layer = $('#tedLayer');
  const src = target.line || target.edit || target.fresh;
  const b = tedBox(src);
  const inp = document.createElement('input');
  inp.className = 'tedin'; inp.maxLength = 400; inp.spellcheck = false;
  inp.value = src.text;
  const fs = Math.max(11, src.size * t.scale);
  inp.style.cssText = `left:${(b.left - 5).toFixed(1)}px;top:${(b.top - 3).toFixed(1)}px;height:${(b.height + 6).toFixed(1)}px;width:${Math.max(b.width + 40, 220).toFixed(0)}px;font:${src.bold ? 700 : 400} ${fs.toFixed(1)}px ${src.serif ? '"Times New Roman",serif' : 'Arial,Helvetica,sans-serif'}`;
  let done = false;
  const finish = (ok) => { if (done) return; done = true; if (ok) tedCommit(target, inp.value); inp.remove(); if (ted === t) drawTedLayer(); };
  inp.onkeydown = (e) => { e.stopPropagation(); if (e.key === 'Enter') finish(true); else if (e.key === 'Escape') finish(false); };
  inp.onblur = () => finish(true);
  inp.onclick = (e) => e.stopPropagation();
  layer.appendChild(inp);
  inp.focus(); inp.select();
}
async function tedTurn(d) {
  if (!ted || ted.busy) return;
  const n = ted.n + d;
  if (n < 1 || n > ted.doc.numPages) return;
  const open = document.querySelector('.tedin');
  if (open) open.blur();
  ted.n = n;
  await drawTed();
}
async function closeTed() {
  const t = ted;
  if (!t) return;
  const open = document.querySelector('.tedin');
  if (open) open.blur();
  ted = null;
  $('#ted').hidden = true;
  if (t.doc) closeDoc(t.doc);
  if (t.dirty) {
    t.it.saved = null;
    await refreshView(t.it);
    toast(t.it.edit.texts.length ? 'Text geändert. Das Original bleibt, wie es ist – die Änderung steht nur im PDF.' : 'Alle Textänderungen sind zurückgenommen.');
  }
}
// Knopf «Ändern»: zuerst fragen, wie – empfohlen im Original, für kleine Korrekturen direkt im PDF.
function openChoice() {
  const it = current();
  if (!it || !it.pdf) return;
  const isPdf = it.kind === 'pdf';
  $('#choiceOrig').disabled = isPdf;
  $('#choiceOrigText').textContent = isPdf
    ? 'Diese Datei ist bereits ein PDF – dazu gibt es hier kein Original zum Ändern.'
    : 'Öffnet die Datei in ' + ({ excel: 'Excel', word: 'Word', ppt: 'PowerPoint' }[it.kind] || 'ihrem Programm') + '. Nach dem Speichern wird das PDF von selbst neu erstellt. Das Ergebnis ist immer sauber.';
  $('#choice').hidden = false;
}
const closeChoice = () => { $('#choice').hidden = true; };
async function openOrig() {
  const it = current();
  if (!it) return;
  const err = await api.open(it.path);
  toast(err ? 'Das Original konnte nicht geöffnet werden.' : 'Das Original ist offen. Dort ändern und speichern – das PDF hier wird danach von selbst neu erstellt.');
}
$('#choiceClose').onclick = closeChoice;
$('#choice').onclick = (e) => { if (e.target === $('#choice')) closeChoice(); };
$('#choiceOrig').onclick = () => { closeChoice(); openOrig(); };
$('#choicePdf').onclick = () => { closeChoice(); openTed(); };
$('#tText').onclick = openChoice;
window.__choice = openChoice;
$('#tedClose').onclick = $('#tedDone').onclick = closeTed;
$('#tedPrev').onclick = () => tedTurn(-1);
$('#tedNext').onclick = () => tedTurn(1);
$('#tedReset').onclick = () => { ted.it.edit.texts = []; ted.dirty = true; drawTedLayer(); };
window.__ted = {
  open: openTed, close: closeTed, turn: tedTurn,
  lines: () => (ted ? ted.lines.map((l) => ({ text: l.text, x: Math.round(l.x), y: Math.round(l.y), size: Math.round(l.size * 10) / 10, bold: l.bold })) : null),
  set: (i, value) => { tedCommit({ line: ted.lines[i] }, value); drawTedLayer(); },
  add: (x, y, text, size) => { tedCommit({ fresh: { p: ted.n - 1, x, y, w: 0, size: size || 11, text: '', neu: true, bold: false, serif: false } }, text); drawTedLayer(); },
  texts: () => ted && ted.it.edit.texts,
};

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
  if (!list.length || saving || acting || pick || ted) return;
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
  it.opts = { ...it.opts, fitWidth: $('#optFit').checked };
  it.textFor = null; it.textMtime = null;
  Object.assign(it, { status: 'queued', pdf: null, view: null, saved: null, saveError: null });
  render(); showPreview(); pump();
}
$('#optFit').onchange = optChanged;
// Tabellenblätter: angehakte Blätter kommen ins PDF; alle angehakt = ganze Datei.
function setSheets(names) {
  const it = current();
  if (!it || it.kind !== 'excel') return;
  const all = it.sheetNames || [];
  const pickNames = names && names.length < all.length ? names : null;
  if (JSON.stringify(pickNames) === JSON.stringify(it.opts.sheetNames)) { render(); return; }
  it.opts = { ...it.opts, sheetNames: pickNames };
  Object.assign(it, { status: 'queued', pdf: null, view: null, saved: null, saveError: null });
  render(); showPreview(); pump();
}
$('#sheetList').onchange = () => {
  const it = current();
  if (!it) return;
  const names = [...document.querySelectorAll('#sheetList input')].filter((c) => c.checked).map((c) => it.sheetNames[Number(c.dataset.sheet)]);
  if (!names.length) { toast('Mindestens ein Tabellenblatt muss angehakt bleiben.'); render(); return; }
  setSheets(names);
};
$('#sheetAll').onclick = () => setSheets(null);
window.__sheets = (names) => setSheets(names);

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
  if (!hasFiles(e) || pick || ted) return;
  addPaths([...e.dataTransfer.files].map((f) => api.pathOf(f)).filter(Boolean));
});

window.addEventListener('keydown', (e) => {
  if (!$('#choice').hidden) { if (e.key === 'Escape') closeChoice(); return; }
  if (ted) {
    if (e.key === 'Escape') closeTed();
    else if (e.key === 'ArrowLeft' || e.key === 'PageUp') tedTurn(-1);
    else if (e.key === 'ArrowRight' || e.key === 'PageDown') tedTurn(1);
    return;
  }
  if (pick) {
    if (e.key === 'Escape') { if (!$('#zoom').hidden) closeZoom(); else closePick(); }
    else if (!$('#zoom').hidden && e.key === 'ArrowLeft') zoomPick(pick.zoom - 1);
    else if (!$('#zoom').hidden && e.key === 'ArrowRight') zoomPick(pick.zoom + 1);
    return;
  }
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
