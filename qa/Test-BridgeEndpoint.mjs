import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import { bridgeEndpoint, probeEndpoint } from '../plugins/word-live/mcp/endpoint.mjs';
import { health } from '../plugins/word-live/mcp/lifecycle.mjs';

const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'word-live-endpoint-'));
const configFile = path.join(directory, 'bridge-config.json');
let mode = 'python';
let authorizationSeen = false;
const server = http.createServer((req, res) => {
  authorizationSeen ||= !!req.headers.authorization;
  if (mode === 'timeout') return;
  if (mode === 'python') { res.writeHead(404); res.end('<html>File not found</html>'); }
  else res.end(JSON.stringify({ ok: true, service: mode === 'bridge' ? 'Word Live Bridge' : 'Mockup' }));
});
try {
  assert.equal(bridgeEndpoint(directory).port, 8766);
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const port = server.address().port;
  await fs.writeFile(configFile, JSON.stringify({ port }));
  const endpoint = bridgeEndpoint(directory);
  assert.equal(endpoint.port, port);
  assert.equal((await probeEndpoint(endpoint)).state, 'foreign_service');
  await assert.rejects(health(directory), new RegExp(`Port ${port}`));
  mode = 'other';
  assert.equal((await probeEndpoint(endpoint)).state, 'foreign_service');
  mode = 'bridge';
  assert.equal(await health(directory), true);
  mode = 'timeout';
  assert.equal((await probeEndpoint(endpoint)).state, 'unresponsive');
  assert.equal(authorizationSeen, false, 'Health probe must never disclose the bridge token');
  await new Promise(resolve => server.close(resolve));
  assert.equal(await health(directory), false);
  for (const port of [0, 1023, 65536, 18766.5, '18766', null, true]) {
    await fs.writeFile(configFile, JSON.stringify({ port }));
    assert.throws(() => bridgeEndpoint(directory), /port/);
  }
  await fs.writeFile(configFile, '{bad');
  assert.throws(() => bridgeEndpoint(directory), /konfiguracja/);
  await fs.writeFile(configFile, '\uFEFF{"port":18766}');
  assert.equal(bridgeEndpoint(directory).port, 18766);
  console.log('PASS: configured port, Python HTML/foreign JSON rejection, healthy/stopped bridge, timeout, no token disclosure, invalid configuration and BOM');
} finally {
  server.close();
  await fs.rm(directory, { recursive: true, force: true });
}
