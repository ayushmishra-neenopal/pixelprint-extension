import { readdir, readFile } from 'node:fs/promises';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';

const setup = 'Open Tableau Desktop 2026.3.1+ with Tableau Studio activated. Enable External Client API Access under Help > Settings & Performance, then restart Tableau.';
const collections = { worksheets: 'Worksheet', dashboards: 'Dashboard', storyboards: 'Story' };

function discoveryFolders() {
  const root = process.platform === 'win32'
    ? process.env.LOCALAPPDATA ?? join(homedir(), 'AppData', 'Local')
    : join(homedir(), 'Library', 'Application Support');
  return [join(root, 'Tableau', 'Tableau', 'ExternalApi'), join(root, 'Tableau', 'ExternalApi')];
}

function isRunning(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    if (error.code === 'EPERM') return true;
    if (error.code === 'ESRCH') return false;
    throw error;
  }
}

async function discover() {
  const sessions = new Map();
  for (const folder of discoveryFolders()) {
    const names = await readdir(folder).catch((error) => {
      if (error.code === 'ENOENT') return [];
      throw error;
    });
    for (const name of names) {
      if (!/^\d+\.json$/.test(name)) continue;
      const pid = Number(name.slice(0, -5));
      if (pid < 1 || pid > 2_147_483_647 || sessions.has(pid) || !isRunning(pid)) continue;
      let record;
      try {
        record = JSON.parse((await readFile(join(folder, name), 'utf8')).replace(/^\uFEFF/, ''));
      } catch (error) {
        // Tableau can close or rewrite a discovery file while we enumerate it.
        if (error.code === 'ENOENT' || error instanceof SyntaxError) continue;
        throw error;
      }
      if (record?.pid !== pid || typeof record.token !== 'string' || !record.token || /[\r\n]/.test(record.token)) continue;
      if (!/^http:\/\/(127\.0\.0\.1|localhost):\d+\/?$/.test(record.baseUrl)) continue;
      const origin = new URL(record.baseUrl).origin;
      sessions.set(pid, { pid, token: record.token, origin, instanceId: record.instanceId ?? origin });
    }
  }
  return sessions;
}

export async function connect(pid) {
  const sessions = await discover();
  if (!sessions.size) throw new Error(`No running Tableau Studio session was found. ${setup}`);
  if (pid === undefined && sessions.size > 1) {
    throw new Error(`More than one Tableau session is open. Run again with --pid and one of these process IDs: ${[...sessions.keys()].join(', ')}.`);
  }
  const session = pid === undefined ? sessions.values().next().value : sessions.get(pid);
  if (!session) throw new Error(`Tableau session ${pid} is unavailable. Restart the command with the PID of a running Tableau window.`);
  return sessionConnection(session);
}

function sessionConnection(session) {
  return {
    pid: session.pid,
    instanceId: session.instanceId,
    get: (path, timeout) => tableauRequest(session, path, timeout),
    post: (path, body, timeout) => tableauRequest(session, path, timeout, body),
  };
}

async function tableauRequest(session, path, timeout = 10_000, payload) {
  const signal = AbortSignal.timeout(timeout);
  async function request(url, input) {
    const headers = { Authorization: `Bearer ${session.token}`, 'User-Agent': 'pixelprint-view-ppt/0.1.0' };
    if (input !== undefined) headers['Content-Type'] = 'application/json';
    const response = await fetch(url, {
      method: input === undefined ? 'GET' : 'POST',
      headers,
      body: input === undefined ? undefined : JSON.stringify(input),
      redirect: 'error',
      signal,
    });
    const type = response.headers.get('content-type') ?? '';
    const body = /(?:\/|\+)xml\b/i.test(type) ? await response.text() : await response.json();
    if (!response.ok) {
      if (path === '/v0/workbook' && response.status === 404) throw new Error('Open a workbook in Tableau, then try again.');
      const detail = body.message ?? body.error?.message ?? body.code ?? response.status;
      throw new Error(`Tableau returned ${detail}.`);
    }
    return { response, body };
  }

  try {
    const { response, body } = await request(new URL(path, session.origin), payload);
    if (response.status !== 202) return body;

    const location = response.headers.get('location');
    const operation = location && new URL(location, session.origin);
    if (!operation || operation.origin !== session.origin || !/^\/v0\/operations\/[\w-]+$/.test(operation.pathname)) {
      throw new Error('Tableau returned an invalid operation link.');
    }
    while (true) {
      await delay(250, undefined, { signal });
      const { body: poll } = await request(operation);
      if (poll.state === 'SUCCEEDED') return poll.result;
      if (poll.state === 'FAILED' || poll.state === 'CANCELLED' || poll.completedAt) {
        throw new Error(poll.error?.message ?? `Tableau could not complete the request (${poll.state}).`);
      }
    }
  } catch (error) {
    if (signal.aborted) throw new Error('Tableau took too long to respond. Close any open Tableau dialog and try again.');
    if (error instanceof TypeError) throw new Error(`Could not connect to the local Tableau API. ${setup}`, { cause: error });
    throw error;
  }
}

export async function getViews(connection) {
  const workbook = await connection.get('/v0/workbook');
  const views = Object.entries(collections).flatMap(([collection, kind]) =>
    (workbook[collection] ?? []).map((sheet) => ({
      id: sheet.id,
      name: sheet.name,
      active: sheet.isActiveSheet,
      index: sheet.index,
      kind,
      collection,
      containedSheets: sheet.containedSheets,
    })),
  );
  views.sort((a, b) => a.index - b.index);
  return { workbook: workbook.title, location: workbook.location, views };
}

export function worksheetsToExport(view, views) {
  if (view.collection !== 'dashboards') return [view];
  const sheetIds = [...new Set(view.containedSheets)];
  if (!sheetIds.length) throw new Error(`Dashboard "${view.name}" has no worksheets to export.`);

  const worksheets = new Map(views.filter(({ collection }) => collection === 'worksheets').map((sheet) => [sheet.id, sheet]));
  return sheetIds.map((id) => {
    const sheet = worksheets.get(id);
    if (!sheet) throw new Error(`Tableau did not return worksheet ${id} for dashboard "${view.name}". Refresh the workbook and try again.`);
    return sheet;
  });
}

export async function getWorksheetDocument(connection, sheet) {
  const document = await connection.get(`/v0/workbook/worksheets/${encodeURIComponent(sheet.id)}/document`);
  return typeof document === 'string' ? document : document?.document;
}

export function getWorksheetSummary(connection, sheet, maxRows) {
  return connection.get(`/v0/workbook/worksheets/${encodeURIComponent(sheet.id)}/summaryData?ignoreSelection=true&maxRows=${maxRows}`);
}

export async function renderView(connection, view, mimeType = 'image/png') {
  const result = await connection.get(
    `/v0/workbook/${view.collection}/${encodeURIComponent(view.id)}/image?mimeType=${encodeURIComponent(mimeType)}`,
    45_000,
  );
  if (result?.effectiveMimeType !== mimeType || typeof result.imageBase64 !== 'string') {
    throw new Error(`Tableau did not return ${mimeType} for this view.`);
  }
  return Buffer.from(result.imageBase64, 'base64');
}
