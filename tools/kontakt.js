// Kontaktbögen: zeigt von allen PDFs eines Ordners die ersten Seiten als Bildübersicht.
// Aufruf: electron tools/kontakt.js <ordner> <ausgabe-praefix> [proBogen=12] [seitenProPdf=1] [filter]
const { app, BrowserWindow } = require('electron');
const fs = require('fs');
const path = require('path');
const [dirArg, outPrefix, perArg, pagesArg, filter] = process.argv.slice(2);
const dir = path.resolve(dirArg);
const per = Number(perArg) || 12;
const pagesPer = Number(pagesArg) || 1;

app.on('window-all-closed', () => {});
app.whenReady().then(async () => {
  let files = fs.readdirSync(dir).filter((f) => f.toLowerCase().endsWith('.pdf')).sort();
  if (filter) files = files.filter((f) => f.toLowerCase().includes(filter.toLowerCase()));
  const cols = 4;
  let sheet = 0;
  for (let i = 0; i < files.length; i += per) {
    sheet++;
    const chunk = files.slice(i, i + per);
    const cells = chunk.length * pagesPer;
    const rows = Math.ceil(cells / cols);
    const win = new BrowserWindow({
      width: 1320, height: rows * 470 + 20, useContentSize: true, show: false, frame: false,
      webPreferences: { offscreen: true, nodeIntegration: true, contextIsolation: false, sandbox: false },
    });
    let last = null;
    win.webContents.on('paint', (_e, _d, image) => { last = image; });
    win.webContents.setFrameRate(10);
    await win.loadFile(path.join(__dirname, 'kontakt.html'), { query: { dir, files: JSON.stringify(chunk), pages: String(pagesPer) } });
    for (let n = 0; n < 600 && win.getTitle() !== 'fertig'; n++) await new Promise((r) => setTimeout(r, 200));
    await new Promise((r) => setTimeout(r, 1200));
    const out = `${outPrefix}-${String(sheet).padStart(2, '0')}.png`;
    if (last) fs.writeFileSync(path.resolve(out), last.toPNG());
    console.log(out, chunk.length, 'PDFs');
    win.destroy();
  }
  app.exit(0);
});
