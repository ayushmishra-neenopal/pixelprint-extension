import { execFile } from 'node:child_process';
import { join } from 'node:path';
import { promisify } from 'node:util';

const run = promisify(execFile);
const socketOwners = new WeakMap();

export function tableauWindowPid(socket) {
  // The request comes from Tableau's web engine. Resolve the client side of the
  // accepted socket so identical workbook copies still bind to different windows.
  if (!socketOwners.has(socket)) socketOwners.set(socket, lookupOwner(socket));
  return socketOwners.get(socket);
}

async function lookupOwner({ localAddress, localPort, remoteAddress, remotePort }) {
  if (localAddress !== '127.0.0.1' || remoteAddress !== '127.0.0.1') return undefined;
  const client = `${remoteAddress}:${remotePort}`;
  const server = `${localAddress}:${localPort}`;
  const options = { windowsHide: true, timeout: 3_000 };

  if (process.platform === 'win32') {
    const netstat = join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'netstat.exe');
    const { stdout } = await run(netstat, ['-ano', '-p', 'tcp'], options);
    for (const line of stdout.split(/\r?\n/)) {
      const [protocol, address, peer, , pid] = line.trim().split(/\s+/);
      if (protocol === 'TCP' && address === client && peer === server && Number(pid) > 0) return Number(pid);
    }
    return undefined;
  }
  if (process.platform === 'darwin') {
    const { stdout } = await run('/usr/sbin/lsof', ['-nP', `-iTCP:${localPort}`, '-sTCP:ESTABLISHED', '-Fpn'], options);
    let pid;
    for (const line of stdout.split('\n')) {
      if (line.startsWith('p')) pid = Number(line.slice(1));
      if (line === `n${client}->${server}` && pid > 0) return pid;
    }
  }
}
