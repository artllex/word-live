import assert from 'node:assert/strict';
import { cachedProbe } from '../plugins/word-live/mcp/probe-cache.mjs';

let time = 100, calls = 0;
const probe = cachedProbe(async () => ++calls, 15, () => time);
assert.deepEqual(await Promise.all(Array.from({ length: 100 }, () => probe())), Array(100).fill(1));
for (let i = 0; i < 100; i++) assert.equal(await probe(), 1);
assert.equal(calls, 1);
assert.equal(await probe({ fresh: true }), 2);
time += 16;
assert.equal(await probe(), 3);
let failures = 0;
const failing = cachedProbe(async () => { if (++failures === 1) throw new Error('probe failed'); return 'ok'; });
await assert.rejects(failing(), /probe failed/);
assert.equal(await failing(), 'ok');
console.log('PASS: 200 cached/concurrent reads = 1 probe; explicit refresh; TTL expiry; failure retry.');
