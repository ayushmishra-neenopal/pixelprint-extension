// Phase 7: point PixelPrint at its hosted address (GitHub Pages for testing, AWS later).
//
//   npm run point-to-host -- https://<user>.github.io/pixelprint/ ["C:\path\Workbook.twbx" ...]
//
// 1. Writes manifests/pixelprint.trex: the dev manifest with the hosted URL (name "PixelPrint").
//    Add it in Tableau with Extension → Access Local Extensions. The dev manifest stays as is.
// 2. For each workbook given: writes "<name> (hosted).twbx" next to it, a copy whose PixelPrint
//    zones load from the hosted URL. The template (report settings) stays, because it's stored
//    in the zone; removing and re-adding the extension in Tableau would lose it. The original
//    workbook is never changed.
//
// Tableau keeps the extension URL in three places in the .twb: the zone's `param`, the
// <add-in extension-url>, and a copy of the manifest under <referenced-extensions>.
import { readFile, writeFile } from 'node:fs/promises';
import { basename, dirname, extname, join } from 'node:path';
import JSZip from 'jszip';

const DEV_URL = 'http://localhost:5173/index.html';
const [base, ...workbooks] = process.argv.slice(2);

if (!base || !/^https:\/\/[^/]+(\/.*)?$/.test(base)) {
  console.error('Usage: npm run point-to-host -- https://<host>/<folder>/ [Workbook.twbx ...]');
  console.error('The address must start with https:// (Tableau rejects http except for localhost).');
  process.exit(1);
}
// Accept ".../pixelprint", ".../pixelprint/" or ".../pixelprint/index.html".
const url = new URL('index.html', base.endsWith('/') || base.endsWith('.html') ? base : `${base}/`).href;

// 1. Hosted manifest
const dev = await readFile('manifests/pixelprint.dev.trex', 'utf8');
const trex = dev
  .replace(/<!-- Dev manifest:[\s\S]*?-->/, `<!-- Hosted manifest, written by scripts/point-to-host.mjs: loads PixelPrint from\n     ${url}\n     The site's Tableau admin must safe-list this address (Settings → Extensions). -->`)
  .replace(DEV_URL, url)
  .replace('PixelPrint (dev): ', 'PixelPrint: ')
  .replace('>PixelPrint (dev)<', '>PixelPrint<');
if (!trex.includes(url)) throw new Error(`The dev manifest no longer contains ${DEV_URL}`);
await writeFile('manifests/pixelprint.trex', trex);
console.log(`✓ manifests/pixelprint.trex → ${url}`);

// 2. Workbook copies
for (const file of workbooks) {
  const isPacked = extname(file).toLowerCase() === '.twbx';
  const out = join(dirname(file), `${basename(file, extname(file))} (hosted)${extname(file)}`);
  const retarget = (twb) => {
    const zones = twb.split(`extension-url='${DEV_URL}'`).length - 1;
    const text = twb
      .replaceAll(DEV_URL, url)
      .replace(/(<referenced-extension>[\s\S]*?)PixelPrint \(dev\): /, '$1PixelPrint: ')
      .replace(/(<referenced-extension>[\s\S]*?)>PixelPrint \(dev\)</, '$1>PixelPrint<');
    return { text, zones };
  };
  let zones;
  if (isPacked) {
    const zip = await JSZip.loadAsync(await readFile(file));
    const twbName = Object.keys(zip.files).find((n) => n.toLowerCase().endsWith('.twb') && !n.includes('/'));
    if (!twbName) throw new Error(`${file}: no .twb inside`);
    const r = retarget(await zip.file(twbName).async('string'));
    zones = r.zones;
    zip.file(twbName, r.text);
    await writeFile(out, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  } else {
    const r = retarget(await readFile(file, 'utf8'));
    zones = r.zones;
    await writeFile(out, r.text);
  }
  if (!zones) console.warn(`! ${basename(file)}: no PixelPrint zone loading from ${DEV_URL}, copy unchanged`);
  else console.log(`✓ ${basename(out)}: ${zones} PixelPrint zone(s) now load from the hosted address`);
}
