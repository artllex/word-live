import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import http from 'node:http';

export const defaultDataDirectory = process.env.WORD_LIVE_DATA_DIR || path.join(
  process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local'), 'WordLive');

export function bridgeEndpoint(dataDirectory = defaultDataDirectory) {
  const configFile = path.join(dataDirectory, 'bridge-config.json');
  let port = 8766;
  try {
    const config = JSON.parse(fs.readFileSync(configFile, 'utf8').replace(/^\uFEFF/, ''));
    port = config?.port;
  } catch (error) {
    if (error.code !== 'ENOENT') throw new Error(`Nieprawidłowa konfiguracja ${configFile}: ${error.message}`);
  }
  if (!Number.isInteger(port) || port < 1024 || port > 65535)
    throw new Error(`Nieprawidłowy port w ${configFile}. Wymagana liczba całkowita 1024–65535.`);
  return { host: '127.0.0.1', port, url: `http://127.0.0.1:${port}`, configFile };
}

export function probeEndpoint(endpoint) {
  return new Promise(resolve => {
    const finish = (state, message) => resolve({ ...endpoint, state, ...(message ? { message } : {}) });
    const foreign = () => finish('foreign_service', `Port ${endpoint.port} zajmuje inna usługa lub odpowiada nieprawidłowo. To nie Word Live Bridge. Ustaw wolny port w ${endpoint.configFile}; nie zatrzymuj obcego procesu.`);
    const req = http.get(`${endpoint.url}/health`, { timeout: 1500 }, res => {
      let body = '';
      res.on('data', chunk => { body += chunk; if (Buffer.byteLength(body) > 16384) res.destroy(new Error('Health response too large')); });
      res.on('error', foreign);
      res.on('end', () => {
        try {
          const value = JSON.parse(body);
          if (res.statusCode !== 200 || value.ok !== true || value.service !== 'Word Live Bridge') return foreign();
          finish('bridge');
        } catch { foreign(); }
      });
    });
    req.on('timeout', () => req.destroy(new Error('Health timeout')));
    req.on('error', error => error.code === 'ECONNREFUSED'
      ? finish('stopped') : finish('unresponsive', `Port ${endpoint.port} nie odpowiada jako Word Live Bridge (${error.message}). Nie wymuszono restartu.`));
  });
}
