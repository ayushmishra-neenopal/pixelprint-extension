// PixelPrint view-image helper. Tableau won't let a dashboard extension take a picture of a sheet,
// but Tableau Desktop 2026.3.1+ (with Tableau Studio) has a local External Client API that renders
// any worksheet exactly as Tableau draws it. This small local server reads that API's access token
// (written by Tableau under %LOCALAPPDATA%\Tableau\...\ExternalApi) and hands PixelPrint the image
// of a worksheet, for visuals PowerPoint, Word and Excel can't draw as editable charts (maps,
// density, packed bubbles …). The Tableau code is the tableau-ppt-export project's
// (tableau.mjs, tableau-window.mjs, worksheet-image.mjs, full-worksheet-images.mjs).
//
// Run it next to Tableau Desktop:   npm run helper
// Tableau: Help > Settings & Performance > External Client API Access (on), then restart Tableau.

import { once } from 'node:events';
import { createServer } from 'node:http';
import { connect, getViews, renderView } from './tableau.mjs';
import { tableauWindowPid } from './tableau-window.mjs';
import { renderSlideImage } from './worksheet-image.mjs';
import { readFullWorksheetImages } from './full-worksheet-images.mjs';
import { handleStore } from './store.mjs';

const PORT = Number(process.env.PIXELPRINT_HELPER_PORT ?? 4179);
/** The pages PixelPrint runs from: the dev server, the mock test build and the published extension. */
const ORIGINS = new Set([
  'http://localhost:5173',
  'http://127.0.0.1:5173',
  'http://localhost:4173',
  'https://rahul-neenopal.github.io',
  ...(process.env.PIXELPRINT_ORIGINS ?? '').split(',').filter(Boolean),
]);
/**
 * A sheet that scrolls in Tableau needs Tableau's whole-workbook PowerPoint export to be seen in
 * full. That export crashed Tableau Desktop 2026.3 in testing (its web engine, Qt6WebEngineCore,
 * during the export of a workbook whose dashboards hold extensions), so it is OFF unless asked
 * for: PIXELPRINT_FULL_SHEET_EXPORT=on. Off, a scrolling sheet gets no image and the report falls
 * back (editable chart, PixelPrint's drawing or the table).
 */
const FULL_SHEET_EXPORT = process.env.PIXELPRINT_FULL_SHEET_EXPORT === 'on';
/** Tableau's full-sheet images (one workbook export) are reused for a minute: one report asks for several sheets. */
const FULL_IMAGES_TTL = 60_000;
const fullImages = new Map(); // pid → { at, promise: Promise<Map<name, Buffer>> }

function headersFor(origin) {
  return {
    'Access-Control-Allow-Origin': origin,
    'Access-Control-Allow-Methods': 'GET, POST, PUT, DELETE, OPTIONS',
    'Access-Control-Allow-Headers': 'X-PixelPrint-Request, X-PixelPrint-User, Content-Type',
    // Chrome's Private Network Access: an https page (the published extension) calling localhost
    'Access-Control-Allow-Private-Network': 'true',
    'Access-Control-Max-Age': '600',
    Vary: 'Origin',
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
  };
}

function reply(response, status, origin, data) {
  response.writeHead(status, { ...headersFor(origin), 'Content-Type': 'application/json; charset=utf-8' }).end(JSON.stringify(data));
}

/** The Tableau window that sent the request (the extension runs inside it); else the only one open. */
async function tableauFor(socket) {
  const owner = await tableauWindowPid(socket).catch(() => undefined);
  if (owner) {
    const connection = await connect(owner).catch(() => undefined);
    if (connection) return connection;
  }
  return connect(); // one Tableau window open: that one (a browser tab, testing)
}

function fullImagesOf(connection, names) {
  const hit = fullImages.get(connection.pid);
  if (hit && Date.now() - hit.at < FULL_IMAGES_TTL) return hit.promise;
  const promise = readFullWorksheetImages(connection, names);
  fullImages.set(connection.pid, { at: Date.now(), promise });
  promise.catch(() => fullImages.delete(connection.pid));
  return promise;
}

const server = createServer(async (request, response) => {
  const origin = request.headers.origin ?? '';
  if (!ORIGINS.has(origin)) {
    response.writeHead(403, { 'Content-Type': 'application/json' }).end(JSON.stringify({ error: 'PixelPrint only.' }));
    return;
  }
  if (request.method === 'OPTIONS') {
    response.writeHead(204, headersFor(origin)).end();
    return;
  }
  // a custom header: a plain cross-site form or image request can't send it
  if (request.headers['x-pixelprint-request'] !== '1') return reply(response, 403, origin, { error: 'PixelPrint only.' });
  const url = new URL(request.url ?? '/', `http://localhost:${PORT}`);
  try {
    // saved reports and schedules, in the project folder (helper/store.mjs)
    const handled = await handleStore(
      request,
      url,
      (status, data) => reply(response, status, origin, data),
      (status, buffer, name) =>
        response
          .writeHead(status, { ...headersFor(origin), 'Content-Type': 'application/octet-stream', 'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(name)}` })
          .end(buffer),
    );
    if (handled) return;
    if (request.method !== 'GET') return reply(response, 405, origin, { error: 'Not allowed.' });
    if (url.pathname === '/api/status') {
      const connection = await tableauFor(request.socket).catch((error) => ({ error }));
      if ('error' in connection) return reply(response, 200, origin, { ok: true, tableau: false, error: connection.error.message });
      const data = await getViews(connection);
      return reply(response, 200, origin, { ok: true, tableau: true, workbook: data.workbook, worksheets: data.views.filter((v) => v.collection === 'worksheets').map((v) => v.name) });
    }
    if (url.pathname === '/api/sheet-image') {
      const name = url.searchParams.get('sheet') ?? '';
      if (!name) return reply(response, 400, origin, { error: 'Which worksheet?' });
      const connection = await tableauFor(request.socket);
      const data = await getViews(connection);
      const sheets = data.views.filter((v) => v.collection === 'worksheets' && v.name === name);
      if (sheets.length !== 1) return reply(response, 404, origin, { error: sheets.length ? `More than one worksheet is called "${name}".` : `Tableau has no worksheet called "${name}" in "${data.workbook}".` });
      const names = new Set(data.views.filter((v) => v.collection === 'worksheets').map((v) => v.name));
      const started = Date.now();
      const png = await renderSlideImage(connection, sheets[0], async () => {
        if (!FULL_SHEET_EXPORT) throw new Error('the sheet scrolls in Tableau, and the whole-workbook export that shows it in full is off');
        return (await fullImagesOf(connection, names)).get(name);
      });
      console.log(`[helper] "${name}": ${png.length.toLocaleString()} bytes in ${Date.now() - started} ms`);
      return reply(response, 200, origin, { png: png.toString('base64'), width: png.readUInt32BE(16), height: png.readUInt32BE(20) });
    }
    if (url.pathname === '/api/dashboard-image') {
      // the whole dashboard as Tableau draws it: a full-page picture in the report
      const name = url.searchParams.get('dashboard') ?? '';
      if (!name) return reply(response, 400, origin, { error: 'Which dashboard?' });
      const connection = await tableauFor(request.socket);
      const data = await getViews(connection);
      const boards = data.views.filter((v) => v.collection === 'dashboards' && v.name === name);
      if (boards.length !== 1) return reply(response, 404, origin, { error: boards.length ? `More than one dashboard is called "${name}".` : `Tableau has no dashboard called "${name}" in "${data.workbook}".` });
      const started = Date.now();
      const png = await renderView(connection, boards[0]);
      console.log(`[helper] dashboard "${name}": ${png.length.toLocaleString()} bytes in ${Date.now() - started} ms`);
      return reply(response, 200, origin, { png: png.toString('base64'), width: png.readUInt32BE(16), height: png.readUInt32BE(20) });
    }
    return reply(response, 404, origin, { error: 'Not found.' });
  } catch (error) {
    console.warn(`[helper] ${url.pathname}${url.search}: ${error.message}`);
    return reply(response, error.status ?? 502, origin, { error: error.message });
  }
});

server.listen(PORT, '127.0.0.1');
await once(server, 'listening');
console.log(`PixelPrint view-image helper on http://localhost:${PORT} (Tableau Desktop's External Client API). Ctrl+C stops it.`);
