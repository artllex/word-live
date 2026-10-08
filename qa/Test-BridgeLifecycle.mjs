import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import readline from 'node:readline';
import http from 'node:http';
import { bridgeEndpoint } from '../plugins/word-live/mcp/endpoint.mjs';

// Explicit integration test: stops/restarts only the local bridge, never Word.
const child = spawn(process.execPath, [fileURLToPath(new URL('../plugins/word-live/mcp/server.mjs', import.meta.url))], { windowsHide: true });
const pending = new Map();
let id = 0;
readline.createInterface({ input: child.stdout }).on('line', line => {
  const msg = JSON.parse(line);
  pending.get(msg.id)?.(msg.result);
  pending.delete(msg.id);
});
function call(name, args) {
  return new Promise((resolve, reject) => {
    const key = ++id;
    const timer = setTimeout(() => { pending.delete(key); reject(new Error('Lifecycle test timed out')); }, 58000);
    pending.set(key, result => { clearTimeout(timer); resolve(result); });
    child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id: key, method: 'tools/call', params: { name, arguments: args } }) + '\n');
  });
}
try {
  for (const operation of ['stop', 'status', 'start', 'restart', 'stop']) {
    const r = await call('word_manage_bridge', { operation });
    assert.ok(!r.isError, JSON.stringify(r));
    assert.equal(r.structuredContent.running, ['start', 'restart'].includes(operation));
    console.log(operation + ': PASS');
  }
  const starts = await Promise.all(Array.from({ length: 8 }, () => call('word_manage_bridge', { operation: 'start' })));
  assert.ok(starts.every(result => !result.isError && result.structuredContent.running));
  assert.equal(starts.filter(result => result.structuredContent.started).length, 1);
  assert.ok(!(await call('word_manage_bridge', { operation: 'stop' })).isError);
  console.log('Concurrent starts: exactly one launch, PASS');
  // Never launch over a different service occupying the port.
  const foreign = http.createServer((req, res) => { res.end('{"ok":true,"service":"Other service"}'); });
  await new Promise(resolve => foreign.listen(bridgeEndpoint().port, '127.0.0.1', resolve));
  try {
    const conflict = await call('word_manage_bridge', { operation: 'start' });
    assert.equal(conflict.isError, true);
    assert.ok(conflict.content[0].text.includes(`Port ${bridgeEndpoint().port}`));
    console.log('Foreign service on port: safely rejected');
  } finally { await new Promise(resolve => foreign.close(resolve)); }
  // A normal read starts a stopped bridge, even if Word itself is not open.
  const documentList = await call('word_list_documents', {});
  if (!documentList.isError) {
    assert.equal(typeof documentList._meta?.['wordLive/timings']?.wordMs, 'number');
    assert.equal(typeof documentList._meta?.['wordLive/usage']?.durationMs, 'number');
  }
  const r = await call('word_manage_bridge', { operation: 'status' });
  assert.equal(r.structuredContent.running, true);
  console.log('Automatic start on ordinary tool call: PASS');
} finally { child.stdin.end(); }
