import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createHash } from 'node:crypto';
import { execFile } from 'node:child_process';
import { promisify } from 'node:util';

const run = promisify(execFile);
const bundle = fileURLToPath(new URL('../bridge/publish/', import.meta.url));
const files = ['WordLiveBridge.dll', 'WordLiveBridge.runtimeconfig.json', 'StartWordLiveBridge.vbs', 'word-live.ico'];
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
export const dotnetPath = () => path.join(process.env.ProgramW6432 || process.env.ProgramFiles || 'C:\\Program Files', 'dotnet', 'dotnet.exe');

async function plainDirectory(directory) {
  const stat = await fs.lstat(directory);
  if (!stat.isDirectory() || stat.isSymbolicLink()) throw new Error('Instalacja nie obsługuje dowiązań w ścieżce docelowej.');
}

export async function wordAvailability() {
  if (process.platform !== 'win32') return 'unsupported_platform';
  const reg = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'reg.exe');
  let unknown = false;
  for (const view of ['64', '32']) {
    try {
      await run(reg, ['query', 'HKCR\\Word.Application\\CLSID', '/ve', '/reg:' + view], { windowsHide: true, timeout: 5000 });
      return 'registered';
    } catch (error) { if (error.code !== 1) unknown = true; }
  }
  return unknown ? 'unknown' : 'not_installed';
}

async function runtimeAvailability() {
  if (process.platform !== 'win32') return 'missing';
  try {
    const { stdout } = await run(dotnetPath(), ['--list-runtimes'], { windowsHide: true, timeout: 5000 });
    return /^Microsoft.WindowsDesktop.App 6\.\d+\.\d+ /m.test(stdout) ? 'available' : 'missing';
  } catch (error) { return error.code === 'ENOENT' ? 'missing' : 'unknown'; }
}

export async function inspectSetup(dataDirectory, { runtimeProbe = runtimeAvailability, wordProbe = wordAvailability } = {}) {
  let installed = false;
  try {
    await plainDirectory(path.join(dataDirectory, 'app'));
    for (const name of files) {
      const stat = await fs.lstat(path.join(dataDirectory, 'app', name));
      if (!stat.isFile() || stat.isSymbolicLink()) throw new Error('Invalid installed file');
    }
    installed = true;
  } catch {}
  const [runtime, word] = await Promise.all([runtimeProbe(), wordProbe()]);
  return {
    installed, location: path.join(dataDirectory, 'app'), platform: process.platform,
    runtime, word, ready: installed && runtime === 'available' && word === 'registered',
    message: !installed ? 'Most nie jest zainstalowany. Zapytaj użytkownika o zgodę, następnie użyj install z consent=true.'
      : runtime !== 'available' ? 'Most zainstalowany. Wymagany .NET 6 Desktop Runtime x64; nie pobrano go automatycznie.'
      : word === 'not_installed' ? 'Most zainstalowany. Zainstaluj desktopowy Microsoft Word, aby korzystać z edycji na żywo.'
      : word !== 'registered' ? 'Nie udało się potwierdzić instalacji Worda.'
      : 'Most i wymagane składniki są dostępne. Otwórz dokument w Wordzie.',
  };
}

// Installs packaged bytes only. Never downloads, starts Word, changes autorun,
// invokes a shell or overwrites an existing installation.
export async function installBridge(dataDirectory, consent, source = bundle) {
  if (consent !== true) throw new Error('Wymagana wyraźna zgoda użytkownika: consent=true.');
  if (process.platform !== 'win32') throw new Error('Word Live Bridge wymaga Windows.');
  const root = path.resolve(dataDirectory);
  const payload = new Map();
  for (const name of files) {
    const filename = path.join(source, name);
    const stat = await fs.lstat(filename);
    if (!stat.isFile() || stat.isSymbolicLink()) throw new Error('Nieprawidłowy plik pakietu: ' + name);
    payload.set(name, await fs.readFile(filename));
  }
  // Reject redirected ancestors before any write.
  let ancestor = root;
  while (true) {
    try { await plainDirectory(ancestor); } catch (error) { if (error.code !== 'ENOENT') throw error; }
    const parent = path.dirname(ancestor);
    if (parent === ancestor) break;
    ancestor = parent;
  }
  await fs.mkdir(root, { recursive: true });
  await plainDirectory(root);
  const lock = path.join(root, '.setup-lock');
  try { await fs.mkdir(lock); } catch (error) {
    if (error.code === 'EEXIST') throw new Error('Inna instalacja jest w toku lub pozostała blokada .setup-lock. Nie zmieniono mostu.');
    throw error;
  }
  let stage;
  try {
    const destination = path.join(root, 'app');
    let existing = false;
    try { await plainDirectory(destination); existing = true; } catch (error) { if (error.code !== 'ENOENT') throw error; }
    if (existing) {
      for (const [name, bytes] of payload) {
        const target = path.join(destination, name);
        const stat = await fs.lstat(target).catch(() => null);
        if (!stat?.isFile() || stat.isSymbolicLink() || hash(await fs.readFile(target)) !== hash(bytes)) {
          throw new Error('Istniejąca instalacja różni się od pakietu lub jest niepełna. Użyj instalatora aktualizacji; nie nadpisano plików działającego mostu.');
        }
      }
      return { installed: true, changed: false, location: destination };
    }
    stage = await fs.mkdtemp(path.join(root, '.setup-'));
    for (const [name, bytes] of payload) {
      const target = path.join(stage, name);
      await fs.writeFile(target, bytes, { flag: 'wx' });
      if (hash(await fs.readFile(target)) !== hash(bytes)) throw new Error('Weryfikacja kopii nie powiodła się.');
    }
    await fs.rename(stage, destination);
    stage = undefined;
    return { installed: true, changed: true, location: destination };
  } finally {
    // Only remove our own fixed, staged files; no recursive deletion.
    if (stage) {
      for (const name of files) await fs.unlink(path.join(stage, name)).catch(() => {});
      await fs.rmdir(stage).catch(() => {});
    }
    await fs.rmdir(lock);
  }
}
