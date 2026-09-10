import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { installBridge, inspectSetup, inspectInstallation, dotnetPath } from './setup.mjs';

const run = promisify(execFile);
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));
let queue = Promise.resolve();

export function health() {
  return new Promise((resolve, reject) => {
    const req = http.get('http://127.0.0.1:8766/health', { timeout: 1500 }, res => {
      let body = '';
      res.on('data', chunk => { body += chunk; if (body.length > 16384) res.destroy(); });
      res.on('error', reject);
      res.on('end', () => {
        try {
          const value = JSON.parse(body);
          if (res.statusCode !== 200 || !value.ok || value.service !== 'Word Live Bridge') throw new Error();
          resolve(true);
        } catch { reject(new Error('Port 8766 odpowiada, ale nie jako Word Live Bridge. Nie uruchomiono innej instancji.')); }
      });
    });
    req.on('timeout', () => req.destroy(new Error('Port mostu nie odpowiada. Nie wymuszono restartu.')));
    req.on('error', err => err.code === 'ECONNREFUSED' ? resolve(false) : reject(err));
  });
}

export function manageBridge(operation, dataDirectory, consent = false) {
  const work = async () => {
    if (operation === 'diagnose') return inspectSetup(dataDirectory);
    if (operation === 'install') {
      const installation = await installBridge(dataDirectory, consent);
      return { ...await inspectSetup(dataDirectory), ...installation };
    }
    if (!['status', 'start', 'stop', 'restart'].includes(operation)) throw new Error('Nieprawidłowa operacja mostu.');
    if (operation === 'status') return { running: await health() };
    const dll = path.join(dataDirectory, 'app', 'WordLiveBridge.dll');
    const dotnet = dotnetPath();
    const requireInstallation = () => {
      if (!fs.existsSync(dll)) throw new Error('Brak mostu. Użyj word_manage_bridge diagnose, zapytaj o zgodę i wywołaj install z consent=true.');
      if (!fs.existsSync(dotnet)) throw new Error('Brak .NET. Użyj word_manage_bridge diagnose, aby sprawdzić wymagania.');
    };
    if (operation === 'stop' || operation === 'restart') {
      requireInstallation();
      await run(dotnet, [dll, '--stop', '--quiet'], { windowsHide: true, timeout: 55000 });
      if (await health()) throw new Error('Most nadal działa lub starsza wersja nie obsługuje zamknięcia.');
      if (operation === 'stop') return { running: false };
    }
    if (await health()) return { running: true, started: false };
    if (fs.existsSync(path.join(dataDirectory, '.setup-lock'))) throw new Error('Instalacja mostu jest w toku. Nie uruchomiono częściowej instalacji.');
    requireInstallation();
    const installation = await inspectInstallation(dataDirectory);
    if (installation.state !== 'current') throw new Error('Pliki mostu są niepełne lub różnią się od pakietu. Użyj word_manage_bridge diagnose i instalatora aktualizacji.');
    // Direct, fixed argument list: no shell, PowerShell, encoded commands or VBScript.
    const child = spawn(dotnet, [dll, '--ensure-started', '--quiet'], { windowsHide: true, stdio: 'ignore' });
    let launchError;
    child.on('error', error => { launchError = error; });
    child.on('exit', code => { if (code) launchError = new Error(`Most zakończył start z kodem ${code}.`); });
    child.unref();
    for (let attempt = 0; attempt < 40; attempt++) {
      await delay(250);
      if (launchError) throw launchError;
      if (await health()) return { running: true, started: true };
    }
    throw new Error('Uruchomiono most, ale nie zgłosił gotowości. Nie wysłano operacji Worda.');
  };
  const result = queue.then(work);
  queue = result.catch(() => {});
  return result;
}
