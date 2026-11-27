// The dummy login (TESTING ONLY): the local helper checks the name and password against users.csv
// in the project folder and hands back a session token, kept for this browser session. Every call
// to the local store (saved reports, schedules) carries it.

export const HELPER = 'http://localhost:4179';
const KEY = 'pixelprint.session';

export interface User {
  username: string;
  name: string;
}
export interface Session {
  token: string;
  user: User;
}

let current: Session | undefined;

export class HelperError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message);
  }
}

/** A call to the local helper: JSON in and out (or raw bytes), the session token added. */
export async function helperFetch<T>(path: string, init: { method?: string; json?: unknown; body?: BodyInit; raw?: boolean; timeout?: number } = {}): Promise<T> {
  const headers: Record<string, string> = { 'X-PixelPrint-Request': '1' };
  if (current) headers['X-PixelPrint-Session'] = current.token;
  if (init.json !== undefined) headers['Content-Type'] = 'application/json';
  let response: Response;
  try {
    response = await fetch(`${HELPER}${path}`, {
      method: init.method ?? (init.json !== undefined || init.body ? 'POST' : 'GET'),
      headers,
      body: init.json !== undefined ? JSON.stringify(init.json) : init.body,
      signal: AbortSignal.timeout(init.timeout ?? 30_000),
    });
  } catch {
    throw new HelperError("PixelPrint's local helper isn't running. Start it with npm run dev (or npm run helper), then try again.", 0);
  }
  if (init.raw && response.ok) return response as unknown as T;
  const body = (await response.json().catch(() => ({}))) as { error?: string };
  if (!response.ok) {
    if (response.status === 401 && current && path !== '/api/login') forget();
    throw new HelperError(body.error ?? `The helper answered ${response.status}`, response.status);
  }
  return body as T;
}

function remember(s: Session): void {
  current = s;
  try {
    sessionStorage.setItem(KEY, JSON.stringify(s));
  } catch {
    // storage blocked: logged in for this page only
  }
}

function forget(): void {
  current = undefined;
  try {
    sessionStorage.removeItem(KEY);
  } catch {
    // nothing stored
  }
}

export const currentSession = (): Session | undefined => current;

/** Use a session handed over by the panel (the popup window has its own storage). */
export function adoptSession(s: Session | undefined): void {
  if (s) current = s;
}

export async function login(username: string, password: string): Promise<Session> {
  const s = await helperFetch<Session>('/api/login', { json: { username, password } });
  remember(s);
  return s;
}

/** The session kept from earlier, if the helper still knows it. */
export async function resumeSession(): Promise<Session | undefined> {
  let saved: Session | undefined;
  try {
    saved = JSON.parse(sessionStorage.getItem(KEY) ?? 'null') ?? undefined;
  } catch {
    saved = undefined;
  }
  if (!saved?.token) return undefined;
  current = saved;
  try {
    await helperFetch('/api/session');
    return saved;
  } catch {
    forget();
    return undefined;
  }
}

export async function logout(): Promise<void> {
  try {
    await helperFetch('/api/logout', { method: 'POST', json: {} });
  } catch {
    // the helper may be gone: forget the session anyway
  }
  forget();
}
