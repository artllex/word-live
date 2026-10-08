import fs from 'node:fs';
import path from 'node:path';
import { bridgeEndpoint, probeEndpoint, defaultDataDirectory } from './endpoint.mjs';
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { installBridge, inspectSetup, inspectInstallation, dotnetPath } from './setup.mjs';

const run = promisify(execFile);
const delay = ms => new Promise(resolve => setTimeout(resolve, ms));
let queue = Promise.resolve();

export async function health(dataDirectory = defaultDataDirectory) {
  const probe = await probeEndpoint(bridgeEndpoint(dataDirectory));
  if (probe.state === 'bridge') return true;
  if (probe.state === 'stopped') return false;
  throw new Error(probe.message);
}

export function manageBridge(operation, dataDirectory, consent = false) {
  const work = async () => {
    if (operation === 'diagnose') {
      const endpoint = await probeEndpoint(bridgeEndpoint(dataDirectory));
      const setup = await inspectSetup(dataDirectory);
      return { ...setup, endpoint, ready: setup.ready && ['bridge', 'stopped'].includes(endpoint.state) };
    }
    if (operation === 'install') {
      const installation = await installBridge(dataDirectory, consent);
      return { ...await inspectSetup(dataDirectory), ...installation };
    }
    if (!['status', 'start', 'stop', 'restart'].includes(operation)) throw new Error('Nieprawidłowa operacja mostu.');
    if (operation === 'status') return { running: await health(dataDirectory), endpoint: bridgeEndpoint(dataDirectory) };
    const dll = path.join(dataDirectory, 'app', 'WordLiveBridge.dll');
    const dotnet = dotnetPath();
    const requireInstallation = () => {
      if (!fs.existsSync(dll)) throw new Error('Brak mostu. Użyj word_manage_bridge diagnose, zapytaj o zgodę i wywołaj install z consent=true.');
      if (!fs.existsSync(dotnet)) throw new Error('Brak .NET. Użyj word_manage_bridge diagnose, aby sprawdzić wymagania.');
    };
    if (operation === 'stop' || operation === 'restart') {
      requireInstallation();
      await run(dotnet, [dll, '--stop', '--quiet'], { windowsHide: true, timeout: 55000, env: { ...process.env, WORD_LIVE_DATA_DIR: dataDirectory } });
      // A foreign listener must not prevent stopping our own instance after a port change.
      if ((await probeEndpoint(bridgeEndpoint(dataDirectory))).state === 'bridge') throw new Error('Most nadal działa lub starsza wersja nie obsługuje zamknięcia.');
      if (operation === 'stop') return { running: false };
    }
    if (await health(dataDirectory)) return { running: true, started: false };
    if (fs.existsSync(path.join(dataDirectory, '.setup-lock'))) throw new Error('Instalacja mostu jest w toku. Nie uruchomiono częściowej instalacji.');
    requireInstallation();
    const installation = await inspectInstallation(dataDirectory);
    if (installation.state !== 'current') throw new Error('Pliki mostu są niepełne lub różnią się od pakietu. Użyj word_manage_bridge diagnose i instalatora aktualizacji.');
    // Direct, fixed argument list: no shell, PowerShell, encoded commands or VBScript.
    const child = spawn(dotnet, [dll, '--ensure-started', '--quiet'], { windowsHide: true, stdio: 'ignore', env: { ...process.env, WORD_LIVE_DATA_DIR: dataDirectory } });
    let launchError;
    child.on('error', error => { launchError = error; });
    child.on('exit', code => { if (code) launchError = new Error(`Most zakończył start z kodem ${code}.`); });
    child.unref();
    for (let attempt = 0; attempt < 40; attempt++) {
      await delay(250);
      if (launchError) throw launchError;
      if (await health(dataDirectory)) return { running: true, started: true };
    }
    throw new Error('Uruchomiono most, ale nie zgłosił gotowości. Nie wysłano operacji Worda.');
  };
  const result = queue.then(work);
  queue = result.catch(() => {});
  return result;
}
