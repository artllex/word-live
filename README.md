# Word Live

By **Arkadiusz Pajda (Artllex)**. Copyright (c) 2026. MIT-licensed software.
Public-directory submission materials: [publisher packet](distribution/SUBMISSION.md).

**Installing on another Windows PC?** Follow the
[GitHub download and installation guide (Polish)](distribution/GITHUB-INSTALL.pl.md).
This package targets local Codex, not installation by attaching a ZIP to ChatGPT Web.
It uses local MCP and does not require a hosted server or tunnel. The public-directory
submission remains unsubmitted; see [distribution status](MARKETPLACE.md).

Paragraph and built-in style changes can also use guarded `operations` batches
of up to 100 complete paragraphs, including each final paragraph mark in
`expectedText`. Each batch has one Undo/save and target-scoped verification.
All object lists support continuation: the remaining lists use `offset` and
`maxItems`, with unchanged native indexes and full totals.

Bounded reads: `word_get_text` accepts `offset` and `maxCharacters`;
comment/equation lists accept `offset` with their existing limits.
Continue with `nextOffset` until null, retaining the scope and filters.
Text offsets are native Word positions (not string indexes); chunks preserve
paragraph marks and Unicode pairs. Restart pagination after edits or selection
changes. Unfiltered lists read only the requested native items.

Exact text corrections can be batched: `word_replace_text` accepts up to 100
`replacements` with fresh range/count guards from the same document state.
The batch uses one Undo record and one save. Default compact results retain
verification and counts; use `responseDetail: "full"` for position details.
Read results retain their full selected data with compact JSON serialization.

See [performance and safety notes](qa/PERFORMANCE.md) for retry semantics,
bounded queues, timing metadata and the scope of the current refactoring.

Dependency probes coalesce simultaneous requests and reuse results for at most
15 seconds; explicit `diagnose` refreshes them immediately. Diagnostics compare
installed files against the current package and report missing, unreadable or
different files without assuming every version difference is corruption.
Both installation paths share `bridge/package-files.json` and verify copies.

First-use installation is available through `word_manage_bridge`: call
`diagnose`, obtain explicit user consent, then call `install` with
`consent: true`. This copies the packaged bridge into the user profile without
PowerShell, downloads, autorun or administrator rights. It works without the
bridge port and can install even when Word or .NET is absent; diagnostics
report the missing prerequisites. It does not overwrite existing different
versions. This is local first-use setup, not a Marketplace install hook.

> Development release candidate. Not yet approved for the public OpenAI
> directory. Requires both the local plugin and the installed Windows bridge.
> See [release status](RELEASE.md), [distribution plan](MARKETPLACE.md),
> [MIT license](LICENSE) and [third-party notices](NOTICE.md).

MCP lifecycle control starts the installed .NET bridge directly with `--ensure-started --quiet` and stops it with `--stop --quiet`. It does not invoke PowerShell, encoded commands or VBScript. `--ensure-started` preserves an existing instance, including when multiple clients start concurrently. These changes do not constitute antivirus certification; antivirus protection should remain enabled.

The bridge runs in the background without a window or tray icon. Launching it again requests a graceful replacement: the running Word operation and its response finish before the old instance exits. A 45-second timeout reports an error without force-killing the old bridge.

![Word Live icon](plugins/word-live/assets/word-live.png)

Word Live reports exact MCP payload sizes and clearly labelled token estimates for every tool call. Use `word_get_usage` for cumulative and per-tool statistics. These values cover only visible Word Live tool traffic and are not official Codex/OpenAI account usage.

Word Live is a local Codex plugin for reading, editing, formatting and structuring documents that are currently open in the classic Microsoft Word desktop application on Windows.

It uses a small local bridge instead of mouse automation, so edits can target an open document by filename without closing or reloading it.

## Capabilities

- read and replace document text or the current selection;
- find exact text through native Word ranges and perform position-guarded, atomically verified replacements;
- apply character, paragraph, style and academic-document formatting;
- inspect page setup for every section and selectively change paper size, orientation, margins, gutters and header/footer distances;
- create verified equal-width or custom-width native text-column layouts in selected sections, including spacing and separator lines;
- insert and modify embedded pictures from local files or public HTTPS URLs with sizing, crop, rotation, wrapping and accessibility metadata;
- create and modify editable native Office charts from categories and data series;
- create academically formatted native captions, automatic lists of figures/charts/tables and updating cross-references;
- create, inspect, reply to, edit, resolve, reopen and delete native Word comment threads with stale-range guards;
- run persistent language audits that combine Word proofing with model review, mark proposals red, collect approval by colour, and apply tracked fixes in one Undo record;
- apply academic formatting atomically while preserving and verifying native equations and their complete numbered 1×3 blocks;
- inspect physical pages and sections;
- insert page and section breaks;
- create and update native tables of contents, page numbers and footnotes;
- create, edit and format native Word tables;
- insert syntax-coloured Python code;
- insert editable native Word equations from common LaTeX or UnicodeMath linear notation, with academic `(SEQ EQU)` numbering by default;
- list and inspect existing native equations by page, text, occurrence or exact Word range, then atomically replace or delete them without manual selection;
- audit Polish academic nonbreaking-space issues without modifying the document;
- detect only one-letter words that Word actually places at the ends of visual lines, with physical page and line numbers;
- repair those actual visual-line orphans while preserving ordinary, justifiable spaces and verifying the final Word layout.

The general typography audit reports one-letter words, configured conjunctions, titles and references, dates, numbers with units, years, initials and personal ordinals. A separate layout-aware audit repaginates Word and checks which standalone one-letter words really end visual lines. Both can inspect notes, headers and footers while protecting fields, generated tables of contents, links, equations, code-like paragraphs and technical text. A dedicated repair command fixes only verified one-letter visual-line findings: it retains U+0020 for natural justification, adds a Word-compatible U+FEFF line-break guard, uses no U+00A0, and rolls back the whole operation if the final audit fails.

Equation insertion creates an editable Office Math (`OMath`/OMML) object rather than an image. By default, Word Live places it in a borderless fixed-width 1×3 table: equal narrow side columns, a centred formula in the wide middle column and a right-aligned automatic `(SEQ EQU)` number. This reproduces an academic equation layout without depending on a locally saved Quick Part. Explicitly requested inline formulas remain available without the table or number. Existing `OMath` objects can be listed with their physical page, exact Word range, paragraph context and numbering container, then replaced or deleted atomically. Paragraph-wide replacement is available for malformed standalone blocks containing stray ordinary text, while inline formulas preserve surrounding prose. Word Live accepts Word UnicodeMath directly and converts a documented subset of common LaTeX—including fractions, roots, indices, sums, integrals, symbols, accents and matrices—before asking Word to build the professional two-dimensional layout. Unsupported LaTeX commands fail before the document is changed.

Exact text correction uses Word's native `Find` ranges rather than treating offsets in flattened `Document.Content.Text` as document positions. A read-only search returns the page, native start/end positions, context and protected-area status of every hit. Replacement can require the freshly returned position and match count, verifies every target before writing and every replacement afterward, and rolls back the complete operation without saving if any check fails.

The academic profile formats body text in ranges outside native equations. Automatically numbered and other 1×3 equation tables are excluded as complete blocks. Before saving, Word Live compares the equation structure and font and the table's contents, cell formatting, parentheses and `SEQ EQU` value with the pre-format snapshot; any mismatch rolls back the whole operation. Native footnotes are formatted separately, by default with the body font family at 10 pt and single spacing, and can be configured to match faculty-specific requirements.

Page layout is section-aware. Word Live can report every section's physical page range, dimensions, orientation, margins, gutter, header/footer distances and individual text-column widths and gaps. Page settings and columns can target one section or a contiguous section range. Column changes are grouped into one undo record and verified against Word's live object model; invalid custom widths or a post-change mismatch are rolled back. To restrict columns to only part of a page, create continuous section breaks around that content first.

Pictures are embedded from local files or public HTTPS URLs. Remote retrieval blocks local/private hosts, validates every redirect, accepts common raster image media types and enforces a 25 MB limit. Existing inline or floating pictures can be listed and then resized, cropped, rotated, re-wrapped, aligned, given alternative text, replaced or deleted with a fresh native-position guard.

Charts are native editable Office chart objects rather than screenshots. Word Live creates and updates their categories, numeric series, colours, type, title, legend, axes and dimensions. Pictures, charts and native caption paragraphs are protected from document-wide academic body formatting. Captions use Word's automatic sequence fields, can include chapter numbers and source lines, and feed native lists of figures plus updating cross-references.

Comments remain native Word review threads. Word Live lists their exact anchors, pages, context, authors, dates, state and replies; it can add comments or replies, replace their text, resolve or reopen a main thread, and delete one reply or a complete thread. Mutations use fresh range/text guards and a single verified Word undo record. New authorship comes from the current Word reviewer identity.

Language-review mode first returns a short user workflow, then combines Word-native spelling and grammar ranges with model findings such as missing letters, repetition and conspicuous style problems. A persistent audit numbers every proposal, marks its native range red and optionally comments per issue or per page. Keeping red approves a proposal; manually removing the colour rejects it. A later batch applies selected still-red fixes with Track Changes and one shared Undo step, while preserving stale or unselected proposals for review.

## Requirements

- Windows;
- classic Microsoft Word desktop application;
- Codex desktop;
- .NET 6 Desktop Runtime;
- Node.js supplied by Codex or available in `PATH`.

Building the bridge from source additionally requires the Roslyn compiler from Visual Studio 2022 Build Tools and the .NET 6 reference packs.

## Install

1. Clone or download this repository.
2. Verify the release ZIP checksum, extract the entire archive and run `Install Word Live.cmd`.
3. On the Word Live plugin page opened in Codex, choose **Install**, **Update** or **Reinstall**.
4. Start a new local Codex task so the updated tools are discovered. Run
   `word_manage_bridge` with `operation: "diagnose"` and test on a disposable Word document.

The installer copies the bridge to `%LOCALAPPDATA%\WordLive\app`, adds a Start-menu
shortcut and attempts to start the bridge in the current desktop session. Windows
autostart is off by default. The completion message alone does not establish
readiness: check `Running` and the dependency diagnosis. Keep the extracted folder.
See [INSTALL.md](INSTALL.md) for detailed usage and troubleshooting.

## Build and test

From PowerShell:

```powershell
.\qa\Run-StaticTests.ps1
```

The public-release QA suite also contains staged live-Word integration and regression tests. It creates dedicated QA documents, protects a second sentinel document from cross-file edits, compares structural snapshots before and after high-risk operations, exports a final PDF and requires visual sign-off. The separate [visual review](qa/VISUAL-REVIEW.md) records the inspected four-page specimen and known limitations; an export alone is not a visual PASS:

```powershell
.\qa\Run-LiveStage.ps1 -Stage 0
# Continue in order through stages 1 ... 9.
```

See [qa/README.md](qa/README.md), the complete [test matrix](qa/TEST-MATRIX.md) and the [public release checklist](qa/PUBLIC-RELEASE-CHECKLIST.md). Live stages must never be run on a user's real document.

The repository intentionally keeps the small `bridge/publish` runtime used by the turnkey installer. Intermediate `bin`, `obj` and local SDK directories are ignored.

## Repository layout

- `.agents/plugins/marketplace.json` — local Codex marketplace entry;
- `plugins/word-live/.codex-plugin/plugin.json` — plugin manifest;
- `plugins/word-live/bridge` — C# Word bridge;
- `plugins/word-live/mcp` — MCP server exposed to Codex;
- `plugins/word-live/skills` — Word Live operating instructions;
- `plugins/word-live/scripts` — build, install, test and uninstall scripts.

The bridge listens only on `127.0.0.1:8766` and authenticates requests using a random token stored outside the repository in the current Windows profile.

The default port is 8766. To avoid a collision, put `{"port":18766}` in
`%LOCALAPPDATA%\WordLive\bridge-config.json` (or in `WORD_LIVE_DATA_DIR` if set).
Use an available integer port from 1024 to 65535 and restart the bridge.
The bridge, MCP client, installer and QA helpers read this same file; it is
preserved during installation. Invalid settings fail instead of falling back.
`word_manage_bridge diagnose` reports the endpoint and whether it is stopped,
a Word Live bridge, a foreign service or unresponsive. Foreign services are
never stopped or sent Word commands. A port change requires the updated bridge
and plugin; older releases always use port 8766.
