// Macht ein Bild einer HTML-Datei: electron tools/shot.js <datei.html> <bild.png> <breite> <hoehe> [transparent]
// Zeichnet unsichtbar (ohne Fenster), damit es auch bei gesperrtem Bildschirm klappt.
const { app, BrowserWindow } = require('electron');
const fs = require('fs');
const path = require('path');
const [file, out, w, h, transparent] = process.argv.slice(2);

app.whenReady().then(async () => {
  const win = new BrowserWindow({
    width: Number(w), height: Number(h), useContentSize: true, frame: false, show: false,
    transparent: !!transparent, webPreferences: { offscreen: true },
  });
  let last = null;
  win.webContents.on('paint', (_e, _dirty, image) => { last = image; });
  win.webContents.setFrameRate(30);
  await win.loadFile(path.resolve(file));
  for (let i = 0; i < 40 && !last; i++) await new Promise((r) => setTimeout(r, 100));
  await new Promise((r) => setTimeout(r, 900));
  if (!last) { console.error('kein Bild'); app.exit(1); return; }
  fs.writeFileSync(path.resolve(out), last.toPNG());
  app.exit(0);
});
setTimeout(() => app.exit(2), 20000);
