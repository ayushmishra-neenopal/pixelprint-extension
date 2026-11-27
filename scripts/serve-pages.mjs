// Dev tool (Phase 7): serve a built folder the way GitHub Pages will, under a sub-folder
// (http://localhost:4173/pixelprint/), to check relative paths, the dialog URL, the PDF worker
// and the Content-Security-Policy before uploading.
//   node scripts/serve-pages.mjs [folder=.mock-build] [port=4173] [prefix=/pixelprint/]
// With the check build (npm run build:mocktest) open http://localhost:4173/pixelprint/index.html?mock
import { createServer } from 'node:http';
import { readFile, stat } from 'node:fs/promises';
import { extname, join, normalize, resolve } from 'node:path';

const [folder = '.mock-build', port = '4173', prefix = '/pixelprint/'] = process.argv.slice(2);
const root = resolve(folder);
const types = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.trex': 'application/xml',
};

createServer(async (req, res) => {
  const path = decodeURIComponent(new URL(req.url ?? '/', 'http://x').pathname);
  if (path === '/' || path === prefix.slice(0, -1)) {
    res.writeHead(302, { location: prefix }).end();
    return;
  }
  if (!path.startsWith(prefix)) {
    res.writeHead(404).end('Not found (outside the site folder, as on GitHub Pages)');
    return;
  }
  let file = normalize(join(root, path.slice(prefix.length)));
  if (!file.startsWith(root)) {
    res.writeHead(403).end();
    return;
  }
  try {
    if ((await stat(file)).isDirectory()) file = join(file, 'index.html');
    const body = await readFile(file);
    res.writeHead(200, { 'content-type': types[extname(file)] ?? 'application/octet-stream' }).end(body);
  } catch {
    res.writeHead(404).end('Not found');
  }
}).listen(Number(port), 'localhost', () => console.log(`Serving ${root} at http://localhost:${port}${prefix}`));
