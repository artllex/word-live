import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import readline from "node:readline";
import { manageBridge } from './lifecycle.mjs';
import { wordAvailability } from './setup.mjs';
import { bridgeEndpoint } from './endpoint.mjs';
import { responseValue, serializeResult, usageSummary } from './response-format.mjs';

const BRIDGE_HOST = "127.0.0.1";
const DATA_DIRECTORY = process.env.WORD_LIVE_DATA_DIR || path.join(
  process.env.LOCALAPPDATA || path.join(os.homedir(), "AppData", "Local"),
  "WordLive",
);
const TOKEN_FILE = path.join(DATA_DIRECTORY, "bridge-token.txt");

import { tools, toolActions } from './tool-registry.mjs';

const usageState = {
  startedAt: new Date().toISOString(),
  calls: 0,
  successfulCalls: 0,
  failedCalls: 0,
  inputCharacters: 0,
  outputCharacters: 0,
  inputBytes: 0,
  outputBytes: 0,
  estimatedInputTokens: 0,
  estimatedOutputTokens: 0,
  byTool: new Map(),
};

function measurePayload(text) {
  const value = String(text ?? "");
  const characters = [...value].length;
  const bytes = Buffer.byteLength(value, "utf8");
  return {
    characters,
    bytes,
    estimatedTokens: characters === 0 ? 0 : Math.ceil(characters / 4),
  };
}

function recordUsage(tool, inputText, outputText, succeeded, elapsedMs = 0) {
  const input = measurePayload(inputText);
  const output = measurePayload(outputText);
  const current = usageState.byTool.get(tool) ?? {
    tool,
    calls: 0,
    successfulCalls: 0,
    failedCalls: 0,
    inputCharacters: 0,
    outputCharacters: 0,
    inputBytes: 0,
    outputBytes: 0,
    estimatedInputTokens: 0,
    estimatedOutputTokens: 0,
    totalDurationMs: 0,
    maxDurationMs: 0,
  };

  usageState.calls += 1;
  usageState.successfulCalls += succeeded ? 1 : 0;
  usageState.failedCalls += succeeded ? 0 : 1;
  usageState.inputCharacters += input.characters;
  usageState.outputCharacters += output.characters;
  usageState.inputBytes += input.bytes;
  usageState.outputBytes += output.bytes;
  usageState.estimatedInputTokens += input.estimatedTokens;
  usageState.estimatedOutputTokens += output.estimatedTokens;

  current.calls += 1;
  current.totalDurationMs += elapsedMs;
  current.maxDurationMs = Math.max(current.maxDurationMs, elapsedMs);
  current.successfulCalls += succeeded ? 1 : 0;
  current.failedCalls += succeeded ? 0 : 1;
  current.inputCharacters += input.characters;
  current.outputCharacters += output.characters;
  current.inputBytes += input.bytes;
  current.outputBytes += output.bytes;
  current.estimatedInputTokens += input.estimatedTokens;
  current.estimatedOutputTokens += output.estimatedTokens;
  usageState.byTool.set(tool, current);

  return {
    scope: "current-tool-call",
    tool,
    succeeded,
    durationMs: elapsedMs,
    input,
    output,
    estimatedTotalTokens: input.estimatedTokens + output.estimatedTokens,
    sessionEstimatedTotalTokens:
      usageState.estimatedInputTokens + usageState.estimatedOutputTokens,
    estimateMethod: "ceil(Unicode code points / 4)",
    coverage: "Word Live tool name, arguments and visible result only",
    officialCodexUsage: false,
  };
}

function getUsageReport() {
  const toolCatalog = measurePayload(JSON.stringify(tools));
  return {
    scope: "current-word-live-mcp-process",
    startedAt: usageState.startedAt,
    capturedAt: new Date().toISOString(),
    calls: usageState.calls,
    successfulCalls: usageState.successfulCalls,
    failedCalls: usageState.failedCalls,
    input: {
      characters: usageState.inputCharacters,
      bytes: usageState.inputBytes,
      estimatedTokens: usageState.estimatedInputTokens,
    },
    output: {
      characters: usageState.outputCharacters,
      bytes: usageState.outputBytes,
      estimatedTokens: usageState.estimatedOutputTokens,
    },
    estimatedTotalTokens:
      usageState.estimatedInputTokens + usageState.estimatedOutputTokens,
    byTool: [...usageState.byTool.values()]
      .map((entry) => ({
        ...entry,
        estimatedTotalTokens: entry.estimatedInputTokens + entry.estimatedOutputTokens,
      }))
      .sort((left, right) => right.estimatedTotalTokens - left.estimatedTotalTokens),
    potentialToolCatalogContext: {
      ...toolCatalog,
      note: "Host może buforować lub selektywnie udostępniać katalog narzędzi; tej wartości nie dodano do sumy sesji.",
    },
    estimateMethod: "ceil(Unicode code points / 4) for each measured payload",
    measured: ["tool name", "tool arguments", "visible Word Live result or error"],
    excluded: [
      "conversation context",
      "system and developer instructions",
      "model reasoning",
      "ordinary assistant messages",
      "host-side caching and tokenization",
    ],
    officialCodexUsage: false,
    note: "To lokalny szacunek ruchu Word Live, nie rozliczenie tokenów konta OpenAI.",
    excludesThisUsageQuery: true,
  };
}

function resultWithUsage(value, usage, detail = 'compact', serialized = serializeResult(value, detail)) {
  const result = resultText(value, detail, serialized);
  result.content.push({
    type: "text",
    text: usageSummary(usage),
  });
  result._meta = { "wordLive/usage": usage };
  return result;
}

function readToken() {
  try {
    return fs.readFileSync(TOKEN_FILE, "utf8").trim();
  } catch {
    throw new Error(
      "Word Live Bridge nie jest uruchomiony. Uruchom „Word Live Bridge” z menu Start i spróbuj ponownie.",
    );
  }
}

async function callBridge(action, args = {}, onTimings = () => {}) {
  if (await wordAvailability() === 'not_installed') throw new Error('Microsoft Word nie jest zainstalowany. Wtyczka może pozostać zainstalowana, ale edycja na żywo wymaga desktopowego Worda. Użyj word_manage_bridge diagnose.');
  await manageBridge('start', DATA_DIRECTORY);
  const endpoint = bridgeEndpoint(DATA_DIRECTORY);
  const token = readToken();
  const body = Buffer.from(JSON.stringify({ action, args }), "utf8");

  return new Promise((resolve, reject) => {
    const request = http.request(
      {
        hostname: BRIDGE_HOST,
        port: endpoint.port,
        path: "/command",
        method: "POST",
        headers: {
          Authorization: `Bearer ${token}`,
          "Content-Type": "application/json; charset=utf-8",
          "Content-Length": body.length,
          Connection: "close",
        },
        timeout: 30_000,
      },
      (response) => {
        const chunks = [];
        response.on("data", (chunk) => chunks.push(chunk));
        response.on("end", () => {
          const raw = Buffer.concat(chunks).toString("utf8");
          let parsed;
          try {
            parsed = JSON.parse(raw);
          } catch {
            reject(new Error(`Nieprawidłowa odpowiedź Word Live Bridge (HTTP ${response.statusCode}).`));
            return;
          }
          if ((response.statusCode || 500) >= 400 || !parsed.ok) {
            reject(new Error(parsed.error || `Word Live Bridge zwrócił HTTP ${response.statusCode}.`));
            return;
          }
          onTimings(parsed.timings);
          resolve(parsed.result ?? {});
        });
      },
    );

    request.on("timeout", () => request.destroy(new Error("Word Live Bridge nie odpowiedział w ciągu 30 sekund. Operacja mogła zostać wykonana; nie ponawiaj edycji bez sprawdzenia dokumentu.")));
    request.on("error", (error) => {
      if (error.code === "ECONNREFUSED") {
        reject(new Error("Word Live Bridge nie jest uruchomiony. Uruchom go z menu Start i spróbuj ponownie."));
      } else {
        reject(error);
      }
    });
    request.end(body);
  });
}

function send(message) {
  process.stdout.write(`${JSON.stringify(message)}\n`);
}

function resultText(value, detail = 'compact', serialized = serializeResult(value, detail)) {
  return {
    content: [{ type: "text", text: serialized }],
    structuredContent: value,
  };
}

async function handle(message) {
  if (!message || message.jsonrpc !== "2.0" || typeof message.method !== "string") return;
  const isRequest = Object.prototype.hasOwnProperty.call(message, "id");
  if (!isRequest) return;

  try {
    let result;
    switch (message.method) {
      case "initialize": {
        const requested = message.params?.protocolVersion;
        const supported = new Set(["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"]);
        result = {
          protocolVersion: supported.has(requested) ? requested : "2025-06-18",
          capabilities: { tools: { listChanged: false } },
          serverInfo: { name: "word-live", version: "0.1.0" },
          instructions: "Prefer Word Live over mouse automation for open Microsoft Word documents. List open documents and pass the document name when the user names a file or requests edits across multiple files. Every Word Live result includes a clearly labelled local token estimate for visible tool traffic; use word_get_usage for the cumulative per-tool report and never describe it as official Codex/OpenAI usage. For language-review mode, first return and show word_get_language_review_guide, combine word_get_proofing_errors with model analysis, then create one persistent numbered audit. Red Word Live markers mean approval and manual colour removal means rejection; never reapply a removed marker. Use per-item comments for subjective or consequential issues and per-page comments for numerous mechanical findings. Before applying, list the audit; word_apply_language_fixes changes only selected still-red proposals, uses Track Changes by default and groups the batch into one Undo record. For isolated corrections outside this workflow, collect fresh word_find_text results without intervening edits, then prefer one word_replace_text replacements batch with occurrence, expectedStart and expectedCount guards for each item. Batches accept up to 100 non-overlapping targets and use one Undo record and save. Replacement responses are compact by default; request responseDetail=full only when position lists are needed. Never repeat a completed edit to obtain more response detail. For review work, list native comments immediately before replying, editing, resolving or deleting; pass fresh comment/reply selectors plus expectedStart, expectedText and expectedReplyCount guards. Word supplies authorship metadata for new comments and replies. List visuals immediately before changing pictures or charts and pass the fresh visual index and expectedStart. Insert local or public HTTPS pictures with word_insert_image; remote images are embedded and must pass the bridge's public-host, media-type, redirect and size checks. Use word_insert_chart for editable native Office charts and word_get_chart before changing existing chart data. Create native captions with word_insert_caption, automatic lists with word_insert_table_of_figures and updating references with word_insert_caption_cross_reference; never type academic figure numbers manually. Use word_apply_academic_format for thesis-wide formatting: it protects pictures, charts, caption paragraphs, native equations and complete 1x3 equation blocks, verifies equation structures and formats footnotes separately. Insert formulas with word_insert_equation so they remain editable Office Math objects and inspect existing equations before replacing or deleting them. Use page-aware inspection after layout changes and update tables of contents and tables of figures after headings, captions or pagination change. Typography audits are read-only; use only the dedicated verified repair when the user explicitly asks to fix actual line-end orphans.",
        };
        break;
      }
      case "ping":
        result = {};
        break;
      case "tools/list":
        result = { tools };
        break;
      case "tools/call": {
        const name = message.params?.name;
        const action = toolActions[name];
        if (!action) throw Object.assign(new Error(`Nieznane narzędzie: ${name}`), { code: -32602 });
        const args = message.params?.arguments ?? {};
        if (name === "word_get_usage") {
          result = resultText(getUsageReport());
          break;
        }
        const inputText = JSON.stringify({ tool: name, arguments: args });
        const started = performance.now();
        let bridgeTimings;
        try {
          const { responseDetail = 'compact', ...bridgeArgs } = args;
          if (!['compact', 'full'].includes(responseDetail)) throw new Error('responseDetail must be compact or full');
          const bridgeResult = name === 'word_manage_bridge'
            ? await manageBridge(args.operation, DATA_DIRECTORY, args.consent)
            : await callBridge(action, bridgeArgs, timings => { bridgeTimings = timings; });
          const visibleResult = responseValue(name, bridgeResult, responseDetail);
          const outputText = serializeResult(visibleResult, responseDetail);
          const usage = recordUsage(name, inputText, outputText, true, performance.now() - started);
          result = resultWithUsage(visibleResult, usage, responseDetail, outputText);
          if (bridgeTimings) result._meta['wordLive/timings'] = bridgeTimings;
        } catch (error) {
          const errorText = error instanceof Error ? error.message : String(error);
          const usage = recordUsage(name, inputText, errorText, false, performance.now() - started);
          result = {
            content: [
              { type: "text", text: errorText },
              {
                type: "text",
                text: usageSummary(usage),
              },
            ],
            isError: true,
            _meta: { "wordLive/usage": usage },
          };
        }
        break;
      }
      default:
        throw Object.assign(new Error(`Method not found: ${message.method}`), { code: -32601 });
    }
    send({ jsonrpc: "2.0", id: message.id, result });
  } catch (error) {
    send({
      jsonrpc: "2.0",
      id: message.id,
      error: {
        code: Number.isInteger(error?.code) ? error.code : -32603,
        message: error instanceof Error ? error.message : String(error),
      },
    });
  }
}

if (process.argv.includes("--self-test")) {
  const sampleUsage = recordUsage(
    "word_live_status",
    JSON.stringify({ tool: "word_live_status", arguments: {} }),
    JSON.stringify({ document: "Test.docx", saved: true }, null, 2),
    true,
  );
  const usageReport = getUsageReport();
  const usageTelemetry = sampleUsage.estimatedTotalTokens > 0 &&
    usageReport.calls === 1 &&
    usageReport.officialCodexUsage === false &&
    usageReport.byTool[0]?.tool === "word_live_status";
  process.stdout.write(`${JSON.stringify({ ok: true, tools: tools.map((tool) => tool.name), usageTelemetry, tokenFile: TOKEN_FILE }, null, 2)}\n`);
  process.exit(0);
}

const lines = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
lines.on("line", (line) => {
  if (!line.trim()) return;
  let message;
  try {
    message = JSON.parse(line);
  } catch {
    send({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
    return;
  }
  void handle(message);
});
