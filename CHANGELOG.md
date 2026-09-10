# Changelog

## 0.1.0+codex.20260910013704 — stable section page numbering

- Stabilized Word's header/footer model before configuring page numbers after
  TOC and section changes.
- Limited header/footer operations to the variants enabled by the section.
- Added a verified, bounded retry only for the idempotent `LinkToPrevious`
  assignment after confirming Word did not apply the failed attempt. The
  enclosing page-number command and other document mutations are never replayed.
- Reproduced the original failure at the primary-footer unlink step, then passed
  20 focused mixed-section/TOC iterations and two complete live QA 0–9 runs.

## 0.1.0+codex.20260910005803 — batch editing and visual QA pre-release

Includes the optimization sections below, plus:

- Fixed native footnote anchors after TOCs/fields, adjacent LaTeX scripts and
  numbered-equation width in multi-column sections.
- Added a four-page native visual specimen and page-by-page inspection report.
- Documented intermittent page-number configuration errors as a known limitation.

### Paragraph/style batches and remaining object lists

- Added guarded batches of up to 100 complete paragraphs for paragraph properties
  and built-in styles, with one Undo/save, preflight and target-scoped verification.
  Rollback compares paragraph XML without regenerated Word session rsid attributes.
- Added shared offset/maxItems paging to documents, tables, visuals, captions,
  tables of figures, tables of contents and footnotes. Native indexes and totals
  are preserved; omitting maxItems retains legacy full-list reads.
- Added live tests for both batch types and all seven list continuations.

### Guarded font batches and audit pagination

- Added up to 100 exact-range font changes per call with preflight checks,
  target-scoped verification, one Undo/save, and verified rollback attempts.
  Batch properties: bold, italic, size, colour, underline; mixed/protected
  or overlapping ranges are refused before mutation.
- Added continuation for native proofing, persistent audit issues and typography
  examples; retained full audit summaries and fixed hidden grammar truncation.
- Replaced page-count ComputeStatistics calls with range page information to
  avoid dirtying saved document statistics during layout-aware reads.

### Bounded reading

- Added native-range text chunks with offset, maxCharacters and nextOffset;
  paged reads preserve paragraph marks, while legacy full reads stay compatible.
- Added continuation offsets to comment and equation lists, preserving native
  indexes and reporting remaining results explicitly.
- Read only requested comments and unfiltered equation indexes through COM.
  Page-filtered equations still require a full scan; mutation safety snapshots
  remain complete.

### Batch text editing and compact results

- Added up to 100 guarded text corrections per call, one Undo record and save.
- Validate all targets before editing; reject stale, overlapping and protected
  ranges; restore the previously active document after the batch.
- Avoid page/context presentation reads during replacement-only searches.
- Compact replacement summaries retain counts, verification and warnings;
  optional full detail retains position lists. Read results are not truncated.
- Shortened token-estimate notices and reused serialized response JSON.

### Safety and performance refactoring

- Removed automatic replay of dispatched COM commands; only connection
  acquisition may retry transient busy errors.
- Extracted the MCP tool catalog and derived dispatch mappings.
- Shared verified-edit finalization for comments and equation management.
- Added bounded local transport/command queues and pre-execution deadlines.
- Added per-command queue, Word and explicit repagination timing.
- Retained all document verification and explicit repagination calls.

## 0.1.0+codex.20260909220513 — first-use setup pre-release

- Added explicit-consent installation from the bundled plugin without a
  running bridge, PowerShell, downloads or administrator rights.
- Added Word/.NET diagnostics and clear missing-Word feedback.
- Added verified staged copying, install locking and existing-file protection.
- Added fresh-install, consent, token-preservation and dependency tests.

## 0.1.0 — unreleased candidate

- Added native equations, numbered equation management and font handling.
- Added academic formatting protection, page layout, visuals and captions.
- Added native comments and persistent language-review workflows.
- Added 69-tool MCP contract checks and staged live Word QA.
- Added background-only bridge lifecycle and direct .NET start/stop controls.
- Added MIT licensing, distribution notes and draft release packaging.
