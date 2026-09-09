import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { installBridge, inspectSetup } from '../plugins/word-live/mcp/setup.mjs';
import { manageBridge } from '../plugins/word-live/mcp/lifecycle.mjs';

const root = await fs.mkdtemp(path.join(os.tmpdir(), 'word-live-setup-test-'));
const target = path.join(root, 'WordLive');
const files = ['WordLiveBridge.dll', 'WordLiveBridge.runtimeconfig.json', 'StartWordLiveBridge.vbs', 'word-live.ico'];
try {
  await assert.rejects(installBridge(target, false), /consent=true/);
  await assert.rejects(fs.access(target));
  const before = await inspectSetup(target);
  assert.equal(before.installed, false);
  const result = await manageBridge('install', target, true);
  assert.equal(result.installed, true);
  assert.equal(result.changed, true);
  assert.equal(typeof result.ready, 'boolean');
  assert.ok(['registered', 'not_installed', 'unknown'].includes(result.word));
  const missingWord = await inspectSetup(target, { runtimeProbe: async () => 'available', wordProbe: async () => 'not_installed' });
  assert.equal(missingWord.installed, true);
  assert.equal(missingWord.ready, false);
  assert.match(missingWord.message, /Microsoft Word/);
  const missingRuntime = await inspectSetup(target, { runtimeProbe: async () => 'missing', wordProbe: async () => 'not_installed' });
  assert.equal(missingRuntime.installed, true);
  assert.equal(missingRuntime.ready, false);
  assert.match(missingRuntime.message, /Runtime/);
  for (const name of files) assert.ok((await fs.stat(path.join(target, 'app', name))).size > 0);
  await fs.writeFile(path.join(target, 'bridge-token.txt'), 'test-fixture-not-a-real-token');
  assert.equal((await installBridge(target, true)).changed, false);
  assert.equal(await fs.readFile(path.join(target, 'bridge-token.txt'), 'utf8'), 'test-fixture-not-a-real-token');
  await fs.mkdir(path.join(target, '.setup-lock'));
  await assert.rejects(installBridge(target, true), /instalacja jest w toku/);
  await fs.rmdir(path.join(target, '.setup-lock'));
  await fs.writeFile(path.join(target, 'app', 'word-live.ico'), 'different');
  await assert.rejects(installBridge(target, true), /nie nadpisano/);
  assert.equal(await fs.readFile(path.join(target, 'app', 'word-live.ico'), 'utf8'), 'different');
  await assert.rejects(fs.access(path.join(target, '.setup-lock')));
  console.log('PASS: no consent/no writes; real fresh install; diagnostics; idempotence; token preservation; lock; no overwrite.');
} finally {
  for (const name of files) await fs.unlink(path.join(target, 'app', name)).catch(() => {});
  await fs.rmdir(path.join(target, 'app')).catch(() => {});
  await fs.unlink(path.join(target, 'bridge-token.txt')).catch(() => {});
  await fs.rmdir(path.join(target, '.setup-lock')).catch(() => {});
  await fs.rmdir(target);
  await fs.rmdir(root);
}
