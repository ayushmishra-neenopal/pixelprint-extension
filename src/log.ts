export type LogLevel = 'info' | 'ok' | 'warn' | 'error';

export function log(message: string, level: LogLevel = 'info'): void {
  const list = document.getElementById('log');
  const time = new Date().toLocaleTimeString();
  console[level === 'error' ? 'error' : 'log'](`[PixelPrint] ${message}`);
  if (!list) return;
  const item = document.createElement('li');
  item.className = level;
  item.textContent = `${time}  ${message}`;
  list.prepend(item);
}

/** The status line in the top bar; 'busy' shows a pulsing dot (6c). */
export function setStatus(text: string, level: LogLevel | 'busy' = 'info'): void {
  const el = document.getElementById('status');
  if (!el) return;
  el.textContent = text;
  el.title = text; // narrow zones show only the dot (6a)
  el.className = `status ${level}`;
}

export function errorText(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}
