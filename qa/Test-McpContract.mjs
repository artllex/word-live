import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { spawn } from "node:child_process";

const qaDirectory = dirname(fileURLToPath(import.meta.url));
const serverPath = resolve(qaDirectory, "../plugins/word-live/mcp/server.mjs");
const serverSource = await readFile(serverPath, "utf8");

const expectedTools = [
  "word_manage_bridge",
  "word_get_usage", "word_live_status", "word_list_documents", "word_get_text", "word_replace_document",
  "word_replace_selection", "word_insert_text", "word_find_text", "word_replace_text",
  "word_insert_python_code", "word_insert_equation", "word_list_equations", "word_get_equation",
  "word_replace_equation", "word_delete_equation", "word_get_formatting", "word_clear_formatting",
  "word_format_text", "word_format_paragraphs", "word_apply_style", "word_set_page_layout",
  "word_list_visuals", "word_insert_image", "word_update_visual", "word_delete_visual",
  "word_insert_chart", "word_get_chart", "word_update_chart", "word_list_captions",
  "word_insert_caption", "word_list_tables_of_figures", "word_insert_table_of_figures",
  "word_update_tables_of_figures", "word_insert_caption_cross_reference", "word_apply_academic_format",
  "word_get_pages", "word_insert_break", "word_list_tables_of_contents",
  "word_insert_table_of_contents", "word_update_tables_of_contents", "word_set_page_numbers",
  "word_list_comments", "word_get_comment", "word_insert_comment", "word_add_comment_reply",
  "word_update_comment", "word_delete_comment", "word_get_language_review_guide",
  "word_get_proofing_errors", "word_create_language_audit", "word_list_language_audits",
  "word_apply_language_fixes", "word_clear_language_audit", "word_list_footnotes",
  "word_insert_footnote", "word_audit_polish_nonbreaking_spaces",
  "word_audit_polish_line_end_orphans", "word_get_page_layout", "word_fix_polish_line_end_orphans",
  "word_set_columns", "word_list_tables", "word_get_table", "word_insert_table",
  "word_set_table_cell", "word_set_table_data", "word_change_table_structure",
  "word_format_table", "word_save",
];

function runServer(requests) {
  return new Promise((resolvePromise, rejectPromise) => {
    const child = spawn(process.execPath, [serverPath], { stdio: ["pipe", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => { stdout += chunk; });
    child.stderr.on("data", (chunk) => { stderr += chunk; });
    child.on("error", rejectPromise);
    child.on("close", (code) => {
      if (code !== 0) {
        rejectPromise(new Error(`MCP server exited with ${code}: ${stderr}`));
        return;
      }
      try {
        resolvePromise(stdout.split(/\r?\n/u).filter(Boolean).map((line) => JSON.parse(line)));
      } catch (error) {
        rejectPromise(new Error(`Invalid JSON-RPC output: ${error.message}\n${stdout}`));
      }
    });
    for (const request of requests) child.stdin.write(`${JSON.stringify(request)}\n`);
    child.stdin.end();
  });
}

function validateSchema(schema, path) {
  assert.equal(schema?.type, "object", `${path} must use an object input schema`);
  assert.equal(schema.additionalProperties, false, `${path} must reject unknown arguments`);
  assert.equal(typeof schema.properties, "object", `${path} must define properties`);
  for (const required of schema.required ?? []) {
    assert.ok(Object.hasOwn(schema.properties, required), `${path} requires undefined property ${required}`);
  }
}

const responses = await runServer([
  { jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2025-06-18" } },
  { jsonrpc: "2.0", id: 2, method: "tools/list", params: {} },
  { jsonrpc: "2.0", id: 3, method: "unknown/method", params: {} },
  { jsonrpc: "2.0", id: 4, method: "tools/call", params: { name: "word_get_usage", arguments: {} } },
  { jsonrpc: "2.0", id: 5, method: "tools/call", params: { name: "word_manage_bridge", arguments: { operation: "install", consent: false } } },
]);

const initialized = responses.find((response) => response.id === 1)?.result;
const listed = responses.find((response) => response.id === 2)?.result;
const unknown = responses.find((response) => response.id === 3)?.error;
const usage = responses.find((response) => response.id === 4)?.result?.structuredContent;
assert.equal(initialized?.serverInfo?.name, "word-live");
assert.equal(initialized?.protocolVersion, "2025-06-18");
assert.match(initialized?.instructions ?? "", /fresh (?:native ranges|occurrence)/u);
assert.match(initialized?.instructions ?? "", /one Undo record/u);
assert.equal(unknown?.code, -32601);
assert.equal(usage?.officialCodexUsage, false);
assert.equal(usage?.estimatedTotalTokens, 0);
assert.equal(usage?.excludesThisUsageQuery, true);
assert.match(usage?.note ?? "", /nie rozliczenie tokenów konta OpenAI/u);

const tools = listed?.tools ?? [];
const deniedInstall = responses.find(response => response.id === 5)?.result;
assert.equal(deniedInstall?.isError, true);
assert.match(JSON.stringify(deniedInstall), /consent=true/);
const setupTool = tools.find(tool => tool.name === 'word_manage_bridge');
assert.ok(setupTool.inputSchema.properties.operation.enum.includes('install'));
assert.ok(setupTool.inputSchema.properties.operation.enum.includes('diagnose'));
assert.equal(setupTool.inputSchema.properties.consent.type, 'boolean');
assert.equal(tools.length, expectedTools.length, "Unexpected tool count");
assert.deepEqual([...tools.map((tool) => tool.name)].sort(), [...expectedTools].sort());
assert.equal(new Set(tools.map((tool) => tool.name)).size, tools.length, "Tool names must be unique");

for (const tool of tools) {
  assert.match(tool.name, /^word_[a-z0-9_]+$/u);
  assert.ok((tool.description ?? "").length >= 20, `${tool.name} needs a useful description`);
  validateSchema(tool.inputSchema, tool.name);
  for (const hint of ["readOnlyHint", "destructiveHint", "idempotentHint", "openWorldHint"]) {
    assert.equal(typeof tool.annotations?.[hint], "boolean", `${tool.name} is missing ${hint}`);
  }
  if (tool.annotations.readOnlyHint) assert.equal(tool.annotations.destructiveHint, false);
}

const actionsBlock = serverSource.match(/const toolActions = \{(?<body>[\s\S]*?)\n\};/u)?.groups?.body ?? "";
const mappedNames = [...actionsBlock.matchAll(/^\s*(word_[a-z0-9_]+):\s*"[a-z0-9_]+",?\s*$/gmu)]
  .map((match) => match[1]);
assert.deepEqual([...mappedNames].sort(), [...expectedTools].sort(), "Tool/action map differs from tools/list");

const readOnlyNames = new Set(tools.filter((tool) => tool.annotations.readOnlyHint).map((tool) => tool.name));
for (const name of [
  "word_get_text", "word_find_text", "word_get_pages", "word_get_page_layout", "word_list_tables",
  "word_list_equations", "word_list_visuals", "word_list_comments", "word_get_proofing_errors",
  "word_audit_polish_nonbreaking_spaces", "word_audit_polish_line_end_orphans",
]) assert.ok(readOnlyNames.has(name), `${name} must remain read-only`);

console.log(JSON.stringify({
  ok: true,
  tools: tools.length,
  readOnlyTools: readOnlyNames.size,
  toolActionMappings: mappedNames.length,
  protocol: initialized.protocolVersion,
}, null, 2));
