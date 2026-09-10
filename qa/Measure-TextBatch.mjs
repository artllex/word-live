import fs from 'node:fs';
import { responseValue, serializeResult } from '../plugins/word-live/mcp/response-format.mjs';
const report = JSON.parse(fs.readFileSync(process.argv[2], 'utf8').replace(/^\uFEFF/, ''));
function measure(entries, compact) {
  const texts = entries.map(entry => compact
    ? serializeResult(responseValue(entry.tool, entry.result))
    : JSON.stringify(entry.result, null, 2));
  return {
    calls: texts.length,
    resultTextBytes: texts.reduce((sum, text) => sum + Buffer.byteLength(text), 0),
    estimatedResultTokens: texts.reduce((sum, text) => sum + Math.ceil([...text].length / 4), 0),
  };
}
const baseline = measure(report.results.sequential, false);
const compactOnly = measure(report.results.sequential, true);
const batch = measure(report.results.batch, true);
console.log(JSON.stringify({
  operations: report.operations, durationMs: report.durationsMs,
  baseline, compactOnly, batch,
  resultTextByteReductionPercent: 100 * (1 - batch.resultTextBytes / baseline.resultTextBytes),
  scope: 'Actual result content from matched live tasks. Excludes inputs, tool catalog, telemetry, duplicate structuredContent and host accounting. Tokens are estimates, not billed usage.',
}, null, 2));
