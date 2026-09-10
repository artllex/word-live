import assert from 'node:assert/strict';
import { responseValue, serializeResult } from '../plugins/word-live/mcp/response-format.mjs';
const source = { document: 'test.docx', saved: true, details: {
  replacements: 100, verified: true, atomicUndoRecord: true, warning: 'retain',
  originalStarts: Array.from({length:100}, (_, i) => i), finalStarts: [1,2],
}};
const compact = responseValue('word_replace_text', source);
assert.equal(compact.details.verified, true);
assert.equal(compact.details.warning, 'retain');
assert.equal(compact.details.originalStarts, undefined);
assert.equal(source.details.originalStarts.length, 100);
assert.equal(responseValue('word_replace_text', source, 'full'), source);
assert.equal(responseValue('word_find_text', source), source);
assert.deepEqual(JSON.parse(serializeResult(source)), source);
assert.ok(serializeResult(compact).length < serializeResult(source, 'full').length);
assert.throws(() => responseValue('word_replace_text', source, 'invalid'));
console.log('PASS: compact preserves verification/warnings; full retains detail; reads unchanged.');
