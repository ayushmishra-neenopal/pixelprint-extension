// PixelPrint's local store, served by the helper (a browser page can't write files):
//  - a dummy login against users.csv in the project folder (TESTING ONLY: plain-text passwords);
//  - saved reports: saved-reports/<id>/report.json (the report's settings) + the files exported
//    from it, side by side;
//  - schedules: saved-reports/schedules.json (stored only: nothing is sent yet).
// Every call but the login needs the session token the login returns (X-PixelPrint-Session).

import { randomBytes } from 'node:crypto';
import { mkdir, readdir, readFile, rm, stat, writeFile, rename } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { join } from 'node:path';

const ROOT = fileURLToPath(new URL('..', import.meta.url));
const USERS = join(ROOT, 'users.csv');
const REPORTS = join(ROOT, 'saved-reports');
const SCHEDULES = join(REPORTS, 'schedules.json');
const SESSION_TTL = 12 * 3600_000;
const MAX_BODY = 200 * 1024 * 1024; // an exported file (a big PDF or workbook)
const FILE_TYPES = /\.(pdf|pptx|docx|xlsx|csv|zip)$/i;

const sessions = new Map(); // token → { username, name, at }

// ---------- helpers ----------

function parseCsv(text) {
  const rows = [];
  for (const line of text.replace(/^﻿/, '').split(/\r?\n/)) {
    if (!line.trim() || line.trim().startsWith('#')) continue;
    const cells = [];
    let cell = '';
    let quoted = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (quoted) {
        if (ch === '"' && line[i + 1] === '"') (cell += '"'), i++;
        else if (ch === '"') quoted = false;
        else cell += ch;
      } else if (ch === '"') quoted = true;
      else if (ch === ',') cells.push(cell), (cell = '');
      else cell += ch;
    }
    cells.push(cell);
    rows.push(cells.map((c) => c.trim()));
  }
  const [head, ...body] = rows;
  return body.map((r) => Object.fromEntries((head ?? []).map((h, i) => [h.toLowerCase(), r[i] ?? ''])));
}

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

const readJson = async (request) => {
  const body = await readBody(request, 20 * 1024 * 1024);
  try {
    return JSON.parse(body.toString('utf8') || '{}');
  } catch {
    throw Object.assign(new Error('Not JSON.'), { status: 400 });
  }
};

/** A folder-safe id from a report name: "Monthly Sales Report" → "monthly-sales-report-4f2a". */
const newId = (name) => `${String(name).toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 50) || 'report'}-${randomBytes(2).toString('hex')}`;
const validId = (id) => /^[a-z0-9-]{1,80}$/.test(id ?? '');
/** A file name that stays inside the report's folder. */
const safeFileName = (name) => String(name).replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '_').replace(/^\.+/, '').slice(0, 150);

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

function sessionOf(request) {
  const token = request.headers['x-pixelprint-session'];
  const s = typeof token === 'string' ? sessions.get(token) : undefined;
  if (!s || Date.now() - s.at > SESSION_TTL) return undefined;
  s.at = Date.now();
  return s;
}

// ---------- reports ----------

async function listReports() {
  await mkdir(REPORTS, { recursive: true });
  const out = [];
  for (const entry of await readdir(REPORTS, { withFileTypes: true })) {
    if (!entry.isDirectory() || !validId(entry.name)) continue;
    const meta = await readJsonFile(join(REPORTS, entry.name, 'report.json'), undefined).catch(() => undefined);
    if (!meta) continue;
    const files = [];
    for (const f of await readdir(join(REPORTS, entry.name)).catch(() => [])) {
      if (!FILE_TYPES.test(f)) continue;
      const st = await stat(join(REPORTS, entry.name, f));
      files.push({ name: f, size: st.size, savedAt: st.mtime.toISOString() });
    }
    files.sort((a, b) => b.savedAt.localeCompare(a.savedAt));
    const { template, ...rest } = meta;
    out.push({ ...rest, id: entry.name, files, sheets: (template?.sheets ?? []).filter((s) => s.include).length });
  }
  return out.sort((a, b) => (b.updatedAt ?? '').localeCompare(a.updatedAt ?? ''));
}

// ---------- routing ----------

/**
 * Handles the store's routes; false when the path isn't one of them.
 * `reply(status, data)` answers JSON; `send(status, buffer, type, name)` answers a file.
 */
export async function handleStore(request, url, reply, send) {
  const path = url.pathname;
  const method = request.method;

  if (path === '/api/login' && method === 'POST') {
    const { username = '', password = '' } = await readJson(request);
    let users;
    try {
      users = parseCsv(await readFile(USERS, 'utf8'));
    } catch {
      return reply(500, { error: `No users file. Create ${USERS} with the columns username,password,display_name.` }), true;
    }
    const user = users.find((u) => u.username.toLowerCase() === String(username).trim().toLowerCase() && u.password === String(password));
    if (!user) return reply(401, { error: 'Wrong username or password.' }), true;
    const token = randomBytes(24).toString('base64url');
    const name = user.display_name || user.username;
    sessions.set(token, { username: user.username, name, at: Date.now() });
    console.log(`[helper] ${user.username} logged in`);
    return reply(200, { token, user: { username: user.username, name } }), true;
  }

  if (!path.startsWith('/api/session') && !path.startsWith('/api/logout') && !path.startsWith('/api/reports') && !path.startsWith('/api/schedules')) return false;
  const session = sessionOf(request);
  if (!session) return reply(401, { error: 'Log in again.' }), true;

  if (path === '/api/session' && method === 'GET') return reply(200, { user: { username: session.username, name: session.name } }), true;
  if (path === '/api/logout' && method === 'POST') {
    sessions.delete(request.headers['x-pixelprint-session']);
    return reply(200, { ok: true }), true;
  }

  // ---- saved reports ----
  if (path === '/api/reports' && method === 'GET') return reply(200, { reports: await listReports(), folder: REPORTS }), true;
  if (path === '/api/reports' && method === 'POST') {
    const body = await readJson(request);
    const name = String(body.name ?? '').trim();
    if (!name) return reply(400, { error: 'A saved report needs a name.' }), true;
    if (!body.template || typeof body.template !== 'object') return reply(400, { error: 'No report settings.' }), true;
    const id = validId(body.id) ? body.id : newId(name);
    const dir = join(REPORTS, id);
    await mkdir(dir, { recursive: true });
    const old = await readJsonFile(join(dir, 'report.json'), undefined);
    const now = new Date().toISOString();
    const meta = {
      id,
      name,
      dashboard: body.dashboard ?? old?.dashboard ?? '',
      formats: Array.isArray(body.formats) ? body.formats : old?.formats ?? [],
      savedBy: old?.savedBy ?? session.name,
      savedAt: old?.savedAt ?? now,
      updatedBy: session.name,
      updatedAt: now,
      template: body.template,
    };
    await writeAtomic(join(dir, 'report.json'), JSON.stringify(meta, null, 2));
    console.log(`[helper] saved report "${name}" (${id})`);
    return reply(200, { id, folder: dir }), true;
  }
  const m = /^\/api\/reports\/([a-z0-9-]{1,80})(?:\/files\/([^/]+))?$/.exec(path);
  if (m) {
    const [, id, rawFile] = m;
    const dir = join(REPORTS, id);
    if (!rawFile) {
      if (method === 'GET') {
        const meta = await readJsonFile(join(dir, 'report.json'), undefined);
        return meta ? reply(200, meta) : reply(404, { error: 'No such saved report.' }), true;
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
        console.log(`[helper] saved ${file} in ${id}`);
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

  // ---- schedules (UI only: stored, not sent) ----
  if (path === '/api/schedules' && method === 'GET') return reply(200, { schedules: await readJsonFile(SCHEDULES, []) }), true;
  if (path === '/api/schedules' && method === 'POST') {
    const body = await readJson(request);
    if (!String(body.name ?? '').trim()) return reply(400, { error: 'A schedule needs a report name.' }), true;
    await mkdir(REPORTS, { recursive: true });
    const all = await readJsonFile(SCHEDULES, []);
    const now = new Date().toISOString();
    const id = /^[a-z0-9-]{1,80}$/.test(body.id ?? '') ? body.id : `sched-${randomBytes(4).toString('hex')}`;
    const old = all.find((s) => s.id === id);
    const next = { ...old, ...body, id, createdBy: old?.createdBy ?? session.name, createdAt: old?.createdAt ?? now, updatedAt: now };
    await writeAtomic(SCHEDULES, JSON.stringify([...all.filter((s) => s.id !== id), next], null, 2));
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
