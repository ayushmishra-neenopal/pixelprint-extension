// Ways to hand a generated file to the user. Phase 0 tests which of them
// survive inside Tableau Desktop (Qt WebEngine) and Tableau Server/Cloud (real browser).

export function downloadViaBlobLink(content: BlobPart, fileName: string, mime = 'text/csv'): void {
  const url = URL.createObjectURL(new Blob([content], { type: mime }));
  clickLink(url, fileName);
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

export function downloadViaDataUrl(content: string, fileName: string, mime = 'text/csv'): void {
  clickLink(`data:${mime};charset=utf-8,${encodeURIComponent(content)}`, fileName);
}

export function openInNewWindow(content: string, mime = 'text/plain'): boolean {
  const url = URL.createObjectURL(new Blob([content], { type: mime }));
  const win = window.open(url, '_blank');
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
  return win !== null;
}

export async function copyToClipboard(text: string): Promise<'clipboard-api' | 'exec-command'> {
  // Legacy path first: it is synchronous, so it still counts as part of the click.
  if (copyViaExecCommand(text)) return 'exec-command';

  // In Tableau Desktop (Qt WebEngine) writeText() can wait forever for a permission
  // that is never granted, so give it a deadline instead of hanging silently.
  if (!navigator.clipboard?.writeText) throw new Error('Clipboard API not available');
  await Promise.race([
    navigator.clipboard.writeText(text),
    new Promise((_, reject) => setTimeout(() => reject(new Error('Clipboard API did not answer within 3 s')), 3000)),
  ]);
  return 'clipboard-api';
}

function copyViaExecCommand(text: string): boolean {
  const area = document.createElement('textarea');
  area.value = text;
  area.style.position = 'fixed';
  area.style.opacity = '0';
  document.body.appendChild(area);
  area.select();
  let ok = false;
  try {
    ok = document.execCommand('copy');
  } catch {
    ok = false;
  }
  area.remove();
  return ok;
}

function clickLink(href: string, fileName: string): void {
  const a = document.createElement('a');
  a.href = href;
  a.download = fileName;
  a.rel = 'noopener';
  document.body.appendChild(a);
  a.click();
  a.remove();
}

export function timestamp(): string {
  return new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
}
