// The login screen (TESTING ONLY: names and passwords come from users.csv in the project folder,
// checked by the local helper). Covers the panel until someone logs in.

import { icon } from '../ui/icons';
import { HelperError, login, type Session } from './session';

/** The PixelPrint mark + name, for the app bars and the login card. */
export function brandHtml(): string {
  return `<span class="app-mark">${icon('bars')}</span><span class="app-name">Pixel<b>Print</b></span>`;
}

export function showLogin(onLogin: (s: Session) => void): void {
  document.getElementById('pp-login')?.remove();
  const screen = Object.assign(document.createElement('div'), { id: 'pp-login', className: 'login-screen' });
  screen.setAttribute('role', 'dialog');
  screen.setAttribute('aria-label', 'Log in to PixelPrint');
  screen.innerHTML = `
    <header class="app-bar"><span class="app-logo">${brandHtml()}</span><span class="tagline">Tableau Report Export &amp; Scheduling</span></header>
    <div class="login-body">
      <form class="pp-card login-card" novalidate>
        <div class="brand-big">${brandHtml()}</div>
        <p class="lead">Create, customize, schedule and share Tableau reports in PDF, PPT, Excel and Word.</p>
        <p class="login-error" role="alert" hidden></p>
        <div class="field">
          <label for="pp-username">Username</label>
          <span class="input-icon">${icon('user')}<input id="pp-username" name="username" type="text" autocomplete="username" placeholder="Enter username" required /></span>
        </div>
        <div class="field">
          <label for="pp-password">Password</label>
          <span class="input-icon">${icon('lock')}<input id="pp-password" name="password" type="password" autocomplete="current-password" placeholder="Enter password" required />
            <button type="button" class="reveal" aria-label="Show password" title="Show password">${icon('eye')}</button></span>
        </div>
        <button type="submit" class="pp-btn primary large block">Log in</button>
        <div class="banner info">${icon('info')}<span>Testing mode: user credentials are stored in a CSV file (<code>users.csv</code> in the project folder), for development and testing only.</span></div>
      </form>
    </div>`;
  document.body.appendChild(screen);

  const form = screen.querySelector('form')!;
  const user = screen.querySelector<HTMLInputElement>('#pp-username')!;
  const pass = screen.querySelector<HTMLInputElement>('#pp-password')!;
  const error = screen.querySelector<HTMLElement>('.login-error')!;
  const submit = form.querySelector<HTMLButtonElement>('button[type="submit"]')!;
  const reveal = screen.querySelector<HTMLButtonElement>('.reveal')!;
  reveal.addEventListener('click', () => {
    const show = pass.type === 'password';
    pass.type = show ? 'text' : 'password';
    reveal.innerHTML = icon(show ? 'eyeOff' : 'eye');
    reveal.setAttribute('aria-label', show ? 'Hide password' : 'Show password');
    pass.focus();
  });
  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    error.hidden = true;
    if (!user.value.trim() || !pass.value) {
      error.textContent = 'Enter your username and password.';
      error.hidden = false;
      (user.value.trim() ? pass : user).focus();
      return;
    }
    submit.disabled = true;
    submit.textContent = 'Logging in…';
    try {
      const s = await login(user.value.trim(), pass.value);
      screen.remove();
      onLogin(s);
    } catch (err) {
      error.textContent = err instanceof HelperError ? err.message : 'Login failed. Try again.';
      error.hidden = false;
      pass.select();
    } finally {
      submit.disabled = false;
      submit.textContent = 'Log in';
    }
  });
  setTimeout(() => user.focus(), 0);
}
