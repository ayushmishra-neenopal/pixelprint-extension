import { spawn, type ChildProcess } from 'node:child_process';
import { appendFileSync, mkdirSync } from 'node:fs';
import { defineConfig, type Plugin } from 'vite';

// Content-Security-Policy for the built pages (Phase 7). The extension may load its own files
// and nothing else: no calls to any other server, no remote scripts, fonts or images. This is
// what makes the "zero-server" promise checkable by the Tableau admin who safe-lists the URL.
// - data:/blob: = logos, fonts and files built in the browser (and fetch(dataUrl) in xlsx.ts)
// - 'unsafe-inline' styles: the panel, dialog and Proof set style attributes in their HTML
// - http://localhost:4179 = PixelPrint's own helper on the user's machine (helper/server.mjs):
//   Tableau's image of a sheet, through Tableau Desktop's local API. Nothing else off the page.
// Tableau's Extensions library talks to Tableau through postMessage, which CSP doesn't restrict.
// Dev pages get no CSP: Vite's dev client needs a websocket and inline styles.
export const CSP = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "connect-src 'self' data: blob: http://localhost:4179",
  "worker-src 'self' blob:",
  "object-src 'none'",
  "base-uri 'self'",
  "form-action 'none'",
].join('; ');

function contentSecurityPolicy(): Plugin {
  return {
    name: 'pixelprint-csp',
    apply: 'build',
    transformIndexHtml: () => [
      { tag: 'meta', attrs: { 'http-equiv': 'Content-Security-Policy', content: CSP }, injectTo: 'head-prepend' },
    ],
  };
}

/**
 * `npm run dev` also starts the view-image helper (helper/server.mjs), so one terminal runs
 * both: the dev server Tableau loads the extension from, and the helper that fetches Tableau's
 * images of sheets. It's stopped with the dev server. Already running on its own
 * (`npm run helper`)? Then that one is used and this one stops quietly.
 */
function viewImageHelper(): Plugin {
  let child: ChildProcess | undefined;
  const stop = () => {
    if (child && child.exitCode === null) child.kill();
    child = undefined;
  };
  return {
    name: 'pixelprint-view-image-helper',
    apply: 'serve',
    configureServer(server) {
      // testing the fallbacks without it: $env:PIXELPRINT_HELPER='off'; npm run dev
      if (process.env.PIXELPRINT_HELPER === 'off') return void server.config.logger.info('  helper: off (PIXELPRINT_HELPER=off)');
      child = spawn(process.execPath, ['helper/server.mjs'], { stdio: ['ignore', 'pipe', 'pipe'] });
      const say = (data: Buffer) => {
        for (const line of data.toString().split(/\r?\n/).filter(Boolean)) {
          // two helpers can't share the port: the one already running stays
          if (/EADDRINUSE/.test(line)) return void server.config.logger.info('  helper: already running on port 4179 (npm run helper)');
          if (/^\s+at /.test(line) || /node:internal|^\s*\^|Node\.js v\d/.test(line)) continue;
          server.config.logger.info(`  helper: ${line}`);
        }
      };
      child.stdout?.on('data', say);
      child.stderr?.on('data', say);
      server.httpServer?.on('close', stop);
      process.once('exit', stop);
      for (const signal of ['SIGINT', 'SIGTERM'] as const) process.once(signal, () => (stop(), process.exit()));
    },
  };
}

/**
 * Dev only: the PixelPrint window reports the sizes Tableau gave it (POST /__pixelprint/window),
 * printed in this terminal and kept in node_modules/.cache/pixelprint-window.log, so the window's
 * size can be tuned to what Tableau really does on this machine.
 */
function windowSizeReport(): Plugin {
  return {
    name: 'pixelprint-window-size-report',
    apply: 'serve',
    configureServer(server) {
      server.middlewares.use('/__pixelprint/window', (request, response) => {
        let body = '';
        request.on('data', (chunk: Buffer) => (body += chunk.toString()).length > 4000 && request.destroy());
        request.on('end', () => {
          const line = `${new Date().toISOString()} ${body.slice(0, 2000)}`;
          server.config.logger.info(`  window: ${body.slice(0, 2000)}`);
          try {
            mkdirSync('node_modules/.cache', { recursive: true });
            appendFileSync('node_modules/.cache/pixelprint-window.log', `${line}\n`);
          } catch {
            // printed above anyway
          }
          response.statusCode = 204;
          response.end();
        });
      });
    },
  };
}

export default defineConfig({
  // Relative asset paths, so one build works at any address: a domain root (AWS) or a
  // sub-folder such as https://<user>.github.io/pixelprint/ (GitHub Pages).
  base: './',
  plugins: [contentSecurityPolicy(), viewImageHelper(), windowSizeReport()],
  // The dev .trex points at http://localhost:5173, so the port must never drift.
  server: {
    host: 'localhost',
    port: 5173,
    strictPort: true,
  },
  // Dev server only: pre-bundle every lazy-loaded export library when the server starts.
  // Otherwise Vite discovers one on its first click, re-bundles and reloads the page itself,
  // and a self-reloaded extension never reconnects to Tableau ("Connecting to Tableau…"
  // forever; Phase 5e test). The production build doesn't do this.
  optimizeDeps: {
    include: [
      'exceljs',
      'pdfmake/build/pdfmake',
      'pdfmake/build/vfs_fonts',
      // Table style's serif / monospace fonts (src/export/pdf.ts, only when a table uses them)
      'pdfmake/build/standard-fonts/Times',
      'pdfmake/build/standard-fonts/Courier',
      'docx',
      'docx/watermarks',
      'docx/charts', // 5c-3
      'pptxgenjs',
      'jszip',
      // 5c charts (src/charts/render.ts)
      'echarts/core',
      'echarts/charts',
      'echarts/components',
      'echarts/features',
      'echarts/renderers',
    ],
  },
  build: {
    target: 'es2020',
    // ExcelJS (~930 kB) is its own lazy-loaded chunk, fetched only on the first Excel export.
    chunkSizeWarningLimit: 1000,
    rollupOptions: {
      // Two pages: the dashboard zone and the popup dialog.
      input: { main: 'index.html', dialog: 'dialog.html' },
      // GitHub Pages hides files whose names start with "_" (e.g. __vite-browser-external)
      // unless the site has a .nojekyll file (public/.nojekyll). Avoid such names anyway.
      output: { sanitizeFileName: (name: string) => name.replace(/[\0?*]/g, '').replace(/^_+/, '') },
    },
  },
});
