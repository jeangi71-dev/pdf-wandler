// Gibt den Text eines PDFs seitenweise aus: node tools/pdftext.mjs <datei.pdf> [maxZeichenProSeite]
import fs from 'node:fs';
import { getDocument } from '../node_modules/pdfjs-dist/legacy/build/pdf.mjs';

const [file, maxArg] = process.argv.slice(2);
const max = Number(maxArg) || 300;
const doc = await getDocument({ data: new Uint8Array(fs.readFileSync(file)), useSystemFonts: true, verbosity: 0 }).promise;
console.log(`Seiten: ${doc.numPages}`);
for (let n = 1; n <= doc.numPages; n++) {
  const page = await doc.getPage(n);
  const vp = page.getViewport({ scale: 1 });
  const text = (await page.getTextContent()).items.map((i) => i.str).join(' ').replace(/\s+/g, ' ').trim();
  console.log(`[${n}] ${Math.round(vp.width)}x${Math.round(vp.height)} ${text.slice(0, max)}`);
}
