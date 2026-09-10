# Performance and refactoring

## Bounded reads

`Test-PagedReads.ps1` creates and closes only its own fixture. It checks
lossless concatenation including native mathematical Unicode, selection
boundaries, EOF, negative offsets, stable comment/equation indexes and the
physical-page equation filter. Text reads must preserve Word's Saved flag.
Page counts now use Range.Information (wdNumberOfPagesInDocument) instead of
ComputeStatistics, which was observed to dirty saved statistics. The separate
Test-ReadSavedState.ps1 compares both counts on a three-page document with
a footnote and equation, and checks Saved stays true after layout-aware reads.

Comment paging and unfiltered equation paging avoid snapshotting skipped
native items. Page-filtered equations still scan the complete collection.
No cross-command cache is introduced; offsets become stale after edits.
These are bounded-work improvements, not measured whole-tool speedup claims.

Native proofing now has continuation and accurate totals across spelling and
grammar, even when spelling fills the output limit. Persistent audit issue
pages and typography example pages preserve full-scan totals and native IDs.
These audit scans still inspect the complete scope to maintain truthful totals.

Guarded font batches support bold, italic, size, colour and underline across
up to 100 non-overlapping ranges. They require uniform touched properties,
verify target text/properties, reject protected objects, use one Undo/save,
and attempt rollback with verification on failure. No global layout invariant
is claimed. Test-FormattingAndAudits.ps1 covers success, one Undo, no-op,
stale/overlap/mixed/invalid refusals and audit/proofing continuation.

Paragraph/style batches now support up to 100 complete paragraphs with exact
native-range/text guards, one Undo/save and target-scoped verification. XML
rollback snapshots exclude only regenerated rsid session attributes. They do
not replace a global layout review. Test-ParagraphBatches.ps1 covers both
batch types, Undo and stale/invalid/overlap/partial-paragraph refusals.

All remaining object-list tools now accept offset/maxItems. Native collections
for documents, tables, footnotes and TOC/TOF are indexed only within the page.
Visual/caption discovery still traverses the full collection to preserve global
ordering and counts, but detail rendering is bounded to the requested page.
Test-ObjectLists.ps1 checks all seven lists against a complete QA fixture.
Large-document before/after benchmarks and release publication remain separate.

## Batch text benchmark

Two runs compared 12 sequential replacements with one 12-item batch on
equivalent dedicated documents. Both workflows included 12 fresh searches
and saved their edits. Running sequential first measured 14,064.6 ms versus
5,979.9 ms for the batch. Reversing execution order measured 7,525.8 ms versus
4,492.3 ms. This is about 40–57% less elapsed time in this small fixture,
not a general speed guarantee. Both use the current implementation; this
isolates the workflow difference rather than measuring the older binary.

Calls fell from 24 to 13 (12 read + 12 write versus 12 read + 1 write).
For the first run, returned result text fell from 10,342 UTF-8 bytes in the
previous verbose representation to 4,402 bytes for compact batch results
(57.4% less). Compact formatting alone measured 7,842 bytes. The local
characters/4 estimate fell from 2,595 to 1,104 result tokens. These exclude
inputs, catalog, notices, duplicate structured data and host accounting;
they are not billing or whole-conversation token measurements.

The fixtures verify equivalent final text, one-step Undo, no-op handling,
stale-position refusal, overlapping-target refusal, protected-target refusal
and isolation of a second document. Run `qa/Test-TextBatch.ps1` and repeat
with `-BatchFirst`; measure the emitted JSON using `qa/Measure-TextBatch.mjs`.

## Safety before speed

Only COM connection acquisition retries transient busy errors (at most six
attempts). A dispatched Word operation is never automatically replayed,
including a mutation that throws a COM busy error after changing content.
HTTP timeouts do not prove that an edit failed; inspect the document before
issuing another mutation.

The local server accepts at most 16 simultaneous connections and 8 pending
commands. Request reads have a 10-second deadline; response writes have a
5-second deadline. A command waiting more than 20 seconds on the Word STA
queue is rejected before it starts. Running Word edits are not forcibly
interrupted by these queue limits. COM work remains on the Word STA thread.

## Measurements

Successful bridge responses include a sibling `timings` object:

- `queueMs`: time waiting for the Word STA callback.
- `wordMs`: execution time, including COM connection and verification.
- `repaginationCount`, `repaginationMs`: explicit document repagination calls
  wrapped by Word Live, not every implicit recalculation Word may perform.

MCP exposes these values under `_meta["wordLive/timings"]`. Its usage metadata
also includes end-to-end `durationMs`; `word_get_usage` aggregates total/max
duration by tool. These values contain no document text or paths.

Live QA records successful-call timings in ignored
`qa/artifacts/performance-YYYYMMDD.jsonl`. Compare equivalent documents,
Word versions, printer settings and warm/cold runs. Short QA documents are
not representative benchmarks for long theses. No speedup is claimed solely
from adding instrumentation.

## Refactoring boundaries

The MCP catalog lives in `mcp/tool-registry.mjs`; dispatch mappings are
derived from the catalog, with a tested explicit status-name exception.
The transport/session server no longer embeds the large tool catalog.

Comments and equation management use shared verified-edit finalization.
Comment rollback is centralized. Feature-specific guards, snapshots and
verification remain in place. This is not a blanket migration of every
Word mutation to a new transaction framework.

No repagination or document integrity checks were removed. Use measurements
and document regression tests before reducing these calls.

## Initial measured QA run

The automated stages 0–9 completed on dedicated QA documents after this
refactoring. The recorded sample contains 375 successful calls: 161,082.5 ms
total Word execution time and 824.0 ms in 260 explicit repagination calls
(approximately 0.51%). This is a single short-document regression run, not a
before/after performance comparison or a benchmark for large documents.
It does not justify removing repagination safety checks.

Static checks (11), transport deadline/authentication tests and lifecycle
tests passed. Two identical-source builds produced identical SHA-256 hashes
with deterministic compilation enabled. PDF export passed; manual visual
sign-off remains separate.
