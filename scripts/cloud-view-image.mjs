// Test: Tableau Cloud's own image of a published sheet (REST API "Query View Image"), the route
// PixelPrint would use on Tableau Cloud, where Tableau Desktop's local API (helper/) isn't there.
//
//   npm run cloud-test
//
// Asks for the site and a Personal Access Token (the secret is hidden as you type and never
// saved), lists the workbook's sheets that Tableau Cloud publishes as views, and saves the image
// of the ones you pick to cloud-test-output/. Signs out at the end.

import { mkdir, writeFile } from 'node:fs/promises';
import { createInterface } from 'node:readline';
import { stdin, stdout } from 'node:process';

const API = '3.22';
const OUT = new URL('../cloud-test-output/', import.meta.url);

function ask(question, { hidden = false } = {}) {
  return new Promise((resolve) => {
    const rl = createInterface({ input: stdin, output: stdout, terminal: true });
    if (hidden) {
      // print the question, then swallow the typed characters
      rl._writeToOutput = (s) => (s.includes(question) ? stdout.write(s) : stdout.write(''));
    }
    rl.question(question, (answer) => {
      rl.close();
      if (hidden) stdout.write('\n');
      resolve(answer.trim());
    });
  });
}

async function call(server, path, { method = 'GET', token, body, raw = false } = {}) {
  const response = await fetch(`${server}/api/${API}${path}`, {
    method,
    headers: { Accept: 'application/json', ...(body ? { 'Content-Type': 'application/json' } : {}), ...(token ? { 'X-Tableau-Auth': token } : {}) },
    body: body ? JSON.stringify(body) : undefined,
  });
  if (!response.ok) {
    const text = await response.text();
    throw new Error(`${method} ${path} → ${response.status}: ${text.slice(0, 400)}`);
  }
  if (raw) return response;
  return response.status === 204 ? undefined : response.json();
}

async function all(server, path, token, key, item) {
  const out = [];
  for (let page = 1; ; page++) {
    const sep = path.includes('?') ? '&' : '?';
    const data = await call(server, `${path}${sep}pageSize=1000&pageNumber=${page}`, { token });
    out.push(...(data[key]?.[item] ?? []));
    const { totalAvailable, pageSize } = data.pagination ?? {};
    if (!totalAvailable || page * Number(pageSize) >= Number(totalAvailable)) return out;
  }
}

const safe = (s) => s.replace(/[<>:"/\\|?*]+/g, '_');

const server = (await ask('Tableau Cloud address (e.g. https://prod-apnortheast-a.online.tableau.com): ')).replace(/\/+$/, '').replace(/\/#.*$/, '');
const site = await ask('Site name as in the URL after /site/ (e.g. neenopal): ');
const patName = await ask('Personal Access Token name: ');
const patSecret = await ask('Personal Access Token secret (hidden): ', { hidden: true });

let token;
try {
  const signin = await call(server, '/auth/signin', {
    method: 'POST',
    body: { credentials: { personalAccessTokenName: patName, personalAccessTokenSecret: patSecret, site: { contentUrl: site } } },
  });
  token = signin.credentials.token;
  const siteId = signin.credentials.site.id;
  console.log(`\nSigned in to site "${site}".`);

  const workbookName = await ask('Workbook name (as shown on Tableau Cloud): ');
  const workbooks = await all(server, `/sites/${siteId}/workbooks?filter=name:eq:${encodeURIComponent(workbookName)}`, token, 'workbooks', 'workbook');
  if (workbooks.length === 0) throw new Error(`No workbook called "${workbookName}" that this token can see.`);
  const wb = workbooks[0];
  console.log(`Workbook "${wb.name}" in project "${wb.project?.name}"${workbooks.length > 1 ? ` (${workbooks.length} with that name; using the first)` : ''}.`);

  const views = await all(server, `/sites/${siteId}/workbooks/${wb.id}/views`, token, 'views', 'view');
  console.log(`\nSheets published as views (${views.length}):`);
  views.forEach((v, i) => console.log(`  ${String(i + 1).padStart(2)}. ${v.name}${v.sheetType ? `  [${v.sheetType}]` : ''}`));
  console.log('Sheets missing from this list were hidden when the workbook was published: Query View Image cannot reach them.');

  const pick = await ask('\nWhich to download? Numbers separated by commas (e.g. 3,7), or "all": ');
  const chosen = pick.toLowerCase() === 'all' ? views : pick.split(',').map((n) => views[Number(n.trim()) - 1]).filter(Boolean);
  const filter = await ask('Optional filter as Field=Value (e.g. Region=East), or Enter for none: ');
  const vf = filter.includes('=') ? `&vf_${encodeURIComponent(filter.split('=')[0].trim())}=${encodeURIComponent(filter.split('=').slice(1).join('=').trim())}` : '';

  await mkdir(OUT, { recursive: true });
  for (const v of chosen) {
    const started = Date.now();
    try {
      const res = await call(server, `/sites/${siteId}/views/${v.id}/image?resolution=high&maxAge=1${vf}`, { token, raw: true });
      const png = Buffer.from(await res.arrayBuffer());
      const file = new URL(`${safe(v.name)}${vf ? ' (filtered)' : ''}.png`, OUT);
      await writeFile(file, png);
      console.log(`  OK   ${v.name}: ${png.readUInt32BE(16)}x${png.readUInt32BE(20)} px, ${Date.now() - started} ms → cloud-test-output/${safe(v.name)}${vf ? ' (filtered)' : ''}.png`);
    } catch (err) {
      console.log(`  FAIL ${v.name}: ${err.message}`);
    }
  }
} catch (err) {
  console.error(`\n${err.message}`);
  process.exitCode = 1;
} finally {
  if (token) await call(server, '/auth/signout', { method: 'POST', token }).catch(() => {});
  console.log('\nSigned out. Done.');
}
