import assert from 'node:assert/strict';
import net from 'node:net';
import { performance } from 'node:perf_hooks';
import { bridgeEndpoint } from '../plugins/word-live/mcp/endpoint.mjs';

function rawRequest(data) {
  return new Promise((resolve, reject) => {
    const socket = net.createConnection({ host: '127.0.0.1', port: bridgeEndpoint().port });
    let response = '';
    socket.setTimeout(14000, () => socket.destroy(new Error('Transport deadline failed')));
    socket.on('connect', () => socket.write(data));
    socket.on('data', chunk => { response += chunk.toString('utf8'); });
    socket.on('error', reject);
    socket.on('close', () => resolve(response));
  });
}

assert.match(await rawRequest('GET /health HTTP/1.1\r\nHost: localhost\r\n\r\n'), /200 OK/);
assert.match(await rawRequest('POST /command HTTP/1.1\r\nHost: localhost\r\nContent-Length: 2\r\n\r\n{}'), /401 Unauthorized/);
assert.match(await rawRequest('POST /command HTTP/1.1\r\nHost: localhost\r\nContent-Length: 999999999\r\n\r\n'), /400 Bad Request/);
const started = performance.now();
assert.equal(await rawRequest('POST /command HTTP/1.1\r\n'), '');
const elapsed = performance.now() - started;
assert.ok(elapsed >= 9000 && elapsed < 14000);
assert.match(await rawRequest('GET /health HTTP/1.1\r\nHost: localhost\r\n\r\n'), /200 OK/);
console.log('PASS: auth, body limit, slow-header deadline and recovery. No Word command executed.');
