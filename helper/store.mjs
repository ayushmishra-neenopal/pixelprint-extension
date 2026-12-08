// PixelPrint's local store, served by the helper (a browser page can't write files):
//  - saved reports: saved-reports/<id>/report.json (the report's settings) + every file exported
//    from it, side by side;
//  - schedules: saved-reports/schedules.json (stored only: nothing is sent yet).
// Who saved what comes from the signed-in e-mail the page sends (X-PixelPrint-User): the sign-in
// is a dummy for now, so this is a label, not a check.

import { randomBytes } from 'node:crypto';
import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const REPORTS = join(ROOT, 'saved-reports');
const SCHEDULES = join(REPORTS, 'schedules.json');
const MAX_BODY = 200 * 1024 * 1024; // an exported file (a big PDF or workbook)
const FILE_TYPES = /\.(pdf|pptx|docx|xlsx|csv|zip)$/i;

// ---------- helpers ----------

async function readBody(request, limit = MAX_BODY) {
  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > limit) throw Object.assign(new Error('Too large.'), { status: 413 });
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

async function readJson(request) {
  const body = await readBody(request, 20 * 1024 * 1024);
  try {
    return JSON.parse(body.toString('utf8') || '{}');
  } catch {
    throw Object.assign(new Error('Not JSON.'), { status: 400 });
  }
}

/** A folder-safe id from a report name: "Sales_pixel_perfect" → "sales-pixel-perfect-4f2a". */
const newId = (name) =>
  `${String(name).toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 50) || 'report'}-${randomBytes(2).toString('hex')}`;
const validId = (id) => /^[a-z0-9-]{1,80}$/.test(id ?? '');
/** A file name that stays inside the report's folder. */
const safeFileName = (name) => String(name).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '_').replace(/^\.+/, '').slice(0, 150);
const userOf = (request) => String(request.headers['x-pixelprint-user'] ?? '').slice(0, 200) || 'unknown';

async function writeAtomic(path, data) {
  const tmp = `${path}.${randomBytes(3).toString('hex')}.tmp`;
  await writeFile(tmp, data);
  await rename(tmp, path);
}

async function readJsonFile(path, fallback) {
  try {
    return JSON.parse(await readFile(path, 'utf8'));
  } catch (err) {
    if (err.code === 'ENOENT') return fallback;
    throw err;
  }
}

async function filesOf(dir) {
  const files = [];
  for (const f of await readdir(dir).catch(() => [])) {
    if (!FILE_TYPES.test(f)) continue;
    const st = await stat(join(dir, f));
    files.push({ name: f, size: st.size, savedAt: st.mtime.toISOString() });
  }
  return files.sort((a, b) => b.savedAt.localeCompare(a.savedAt));
}

async function listReports() {
  await mkdir(REPORTS, { recursive: true });
  const out = [];
  for (const entry of await readdir(REPORTS, { withFileTypes: true })) {
    if (!entry.isDirectory() || !validId(entry.name)) continue;
    const dir = join(REPORTS, entry.name);
    const meta = await readJsonFile(join(dir, 'report.json'), undefined).catch(() => undefined);
    // only reports this version wrote (a name and the visuals it holds)
    if (!meta?.name || !Array.isArray(meta.sheets)) continue;
    out.push({ ...meta, id: entry.name, files: await filesOf(dir) });
  }
  return out.sort((a, b) => (b.updatedAt ?? '').localeCompare(a.updatedAt ?? ''));
}

// ---------- routing ----------

/**
 * Handles the store's routes; false when the path isn't one of them.
 * `reply(status, data)` answers JSON; `send(status, buffer, name)` answers a file.
 */
export async function handleStore(request, url, reply, send) {
  const path = url.pathname;
  const method = request.method;
  if (!path.startsWith('/api/reports') && !path.startsWith('/api/schedules')) return false;

  // ---- saved reports ----
  if (path === '/api/reports' && method === 'GET') return reply(200, { reports: await listReports(), folder: REPORTS }), true;
  if (path === '/api/reports' && method === 'POST') {
    const body = await readJson(request);
    const name = String(body.name ?? '').trim().slice(0, 120);
    if (!name) return reply(400, { error: 'A saved report needs a name.' }), true;
    if (!Array.isArray(body.sheets)) return reply(400, { error: 'Which visuals are in the report?' }), true;
    const id = validId(body.id) ? body.id : newId(name);
    const dir = join(REPORTS, id);
    // one report per name (ignoring case and extra spaces)
    const same = (n) => String(n ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
    const clash = (await listReports()).find((r) => r.id !== id && same(r.name) === same(name));
    if (clash) return reply(409, { error: `A report called "${clash.name}" already exists. Choose another name.` }), true;
    await mkdir(dir, { recursive: true });
    const old = await readJsonFile(join(dir, 'report.json'), undefined);
    const now = new Date().toISOString();
    const user = userOf(request);
    const meta = {
      id,
      name,
      dashboard: String(body.dashboard ?? old?.dashboard ?? ''),
      pageSize: String(body.pageSize ?? old?.pageSize ?? 'A4'),
      orientation: String(body.orientation ?? old?.orientation ?? 'auto'),
      sheets: body.sheets.map(String),
      dashboardPicture: Boolean(body.dashboardPicture),
      formats: Array.isArray(body.formats) ? body.formats.map(String) : (old?.formats ?? []),
      // the report builder's pages and placed visuals (kept as sent: the page validates it)
      ...(body.layout && Array.isArray(body.layout.pages) ? { layout: body.layout } : old?.layout ? { layout: old.layout } : {}),
      // the report's own title, cover, contents, footer and watermark
      ...(body.options && typeof body.options === 'object' && !Array.isArray(body.options) ? { options: body.options } : old?.options ? { options: old.options } : {}),
      createdBy: old?.createdBy ?? user,
      createdAt: old?.createdAt ?? now,
      updatedBy: user,
      updatedAt: now,
    };
    await writeAtomic(join(dir, 'report.json'), JSON.stringify(meta, null, 2));
    console.log(`[helper] saved report "${name}" (${id})`);
    return reply(200, { report: { ...meta, files: await filesOf(dir) }, folder: dir }), true;
  }
  const m = /^\/api\/reports\/([a-z0-9-]{1,80})(?:\/files\/([^/]+))?$/.exec(path);
  if (m) {
    const [, id, rawFile] = m;
    const dir = join(REPORTS, id);
    if (!rawFile) {
      if (method === 'GET') {
        const meta = await readJsonFile(join(dir, 'report.json'), undefined);
        return (meta ? reply(200, { ...meta, id, files: await filesOf(dir) }) : reply(404, { error: 'No such saved report.' })), true;
      }
      if (method === 'DELETE') {
        await rm(dir, { recursive: true, force: true });
        console.log(`[helper] deleted saved report ${id}`);
        return reply(200, { ok: true }), true;
      }
    } else {
      const file = safeFileName(decodeURIComponent(rawFile));
      if (!FILE_TYPES.test(file)) return reply(400, { error: 'Only PDF, PowerPoint, Word, Excel, CSV or ZIP files.' }), true;
      if (method === 'PUT') {
        const meta = await readJsonFile(join(dir, 'report.json'), undefined);
        if (!meta) return reply(404, { error: 'Save the report first.' }), true;
        await writeAtomic(join(dir, file), await readBody(request));
        console.log(`[helper] kept ${file} in ${id}`);
        return reply(200, { name: file, path: join(dir, file) }), true;
      }
      if (method === 'GET') {
        try {
          return send(200, await readFile(join(dir, file)), file), true;
        } catch {
          return reply(404, { error: 'No such file.' }), true;
        }
      }
    }
  }

  // ---- schedules (stored, not sent) ----
  if (path === '/api/schedules' && method === 'GET') return reply(200, { schedules: await readJsonFile(SCHEDULES, []) }), true;
  if (path === '/api/schedules' && method === 'POST') {
    const body = await readJson(request);
    if (!String(body.name ?? '').trim()) return reply(400, { error: 'A schedule needs a report.' }), true;
    await mkdir(REPORTS, { recursive: true });
    const all = await readJsonFile(SCHEDULES, []);
    const now = new Date().toISOString();
    const id = /^[a-z0-9-]{1,80}$/.test(body.id ?? '') ? body.id : `sched-${randomBytes(4).toString('hex')}`;
    const old = all.find((s) => s.id === id);
    const user = userOf(request);
    const next = { ...old, ...body, id, createdBy: old?.createdBy ?? user, createdAt: old?.createdAt ?? now, updatedAt: now };
    await writeAtomic(SCHEDULES, JSON.stringify([...all.filter((s) => s.id !== id), next], null, 2));
    console.log(`[helper] saved schedule for "${next.name}" (${next.status})`);
    return reply(200, { schedule: next }), true;
  }
  const sm = /^\/api\/schedules\/([a-z0-9-]{1,80})$/.exec(path);
  if (sm && method === 'DELETE') {
    const all = await readJsonFile(SCHEDULES, []);
    await writeAtomic(SCHEDULES, JSON.stringify(all.filter((s) => s.id !== sm[1]), null, 2));
    return reply(200, { ok: true }), true;
  }
  return reply(404, { error: 'Not found.' }), true;
}
