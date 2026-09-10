---
name: word-live
description: Read, edit, review, proofread, format and structure one or more currently open Microsoft Word documents directly through the Word Live bridge, including persistent language audits with red approval markers and tracked fixes, verified text correction, native comments and replies, editable equations and charts, local or internet images, academic captions and lists of figures, page-aware inspection, Polish typography, section-aware page setup and columns, references, tables, and syntax-coloured Python. Use when changes should appear in open Word files without closing, reopening, or manually clicking through Word.
---

# Word Live

Use the `word_live` MCP tools for open Microsoft Word documents. The bridge edits Word's live document objects and can target a document by name without activating its window. Prefer these tools over Computer Use and filesystem-based `.docx` rewriting whenever the requested documents are already open in Word.

## Workflow

First-use setup: use `word_manage_bridge` with `diagnose` to check the local bridge, .NET and Word without requiring the HTTP port. If the bridge is absent, explain that setup copies the bundled files into the user's local WordLive/app directory, without downloads, autorun or administrator rights. Ask for explicit installation consent, then call `install` with `consent: true`. Never infer consent from an ordinary document-edit request. Setup can finish without Word or .NET; explain missing prerequisites and do not claim live editing is ready. A different or incomplete existing installation requires the separate update installer and is never overwritten by first-use setup.

The MCP server automatically starts the locally installed bridge when its port refuses connections. This works without the bridge HTTP port. Use `word_manage_bridge` with `status`, `start`, `stop`, or `restart` for explicit lifecycle requests. Stop and restart only when the user asks; keep the bridge running between document operations. Lifecycle control never closes Word. A busy, unresponsive, or occupied port must not trigger a forced restart or replay of document mutations.

1. If the user names a document or mentions multiple open documents, call `word_list_documents` once, match the requested names, and pass `document` explicitly on every subsequent call. A unique filename stem such as `Flashcards` may match `Flashcards.docx`.
2. Otherwise call `word_live_status` before the first edit to confirm the bridge and active document.
3. Apply the smallest operation that fulfills the request:
   - `word_get_text` to inspect the document or selection. For large text, request `maxCharacters` and follow `nextOffset` with the same scope; offsets are native Word positions, not string indexes. Paged text preserves paragraph marks. Prefer a fragment when a full read is unnecessary.
   - `word_replace_selection` for a selected fragment.
   - `word_insert_text` to add plain text at the start or end.
   - `word_find_text` followed by `word_replace_text` for verified exact replacements.
   - `word_insert_python_code` for Python code with Word-native syntax colours in one call.
   - `word_insert_equation` for a new editable native Office Math equation from supported LaTeX or Word UnicodeMath notation.
   - `word_list_equations` and `word_get_equation` to identify and inspect existing native equations without relying on visible plain text. For equation/comment lists, follow `nextOffset` when `truncated` is true; retain filters and limits. Native indexes are unchanged across pages. Restart all paged reads after edits or selection changes; offsets are not immutable snapshots.
   - `word_replace_equation` or `word_delete_equation` to correct or remove an existing equation without manual selection.
   - Formatting tools for fonts, paragraphs, styles, section-aware page layout, text columns and academic document presets.
     For multiple simple font changes use `word_format_text.operations` (up to 100 ranges), with fresh native `expectedStart`, `expectedEnd`, and exact `expectedText` from reads before any edits. Supply only document, operations and save. Batch supports bold, italic, fontSize (half-point steps), fontColor and underline; ranges must not overlap, contain protected objects or mix the properties being changed. One Undo/save covers the batch; validation is limited to target text and requested properties, not global layout. Other formatting still uses individual tools.
   - Read-only Polish typography audits and a dedicated, layout-verified repair of actual one-letter visual-line orphans.
   - Page and structure tools for pagination, breaks, sections, tables of contents, page numbers and footnotes.
   - Table tools for Word-native table creation, cell data, structure and formatting.
   - Visual tools for embedded pictures, editable charts, native captions, lists of figures and cross-references.
   - Comment tools for native review threads, replies, resolution, guarded editing and deletion.
   - Language-review tools for Word-native proofing errors, persistent numbered proposals, red approval markers, comments and tracked batch fixes.
     Follow `nextOffset` for native proofing (spelling then grammar; each page is position-sorted). For persistent audits, use `maxIssues` and follow each audit's `nextIssueOffset` with that auditId; summary counts remain global. Typography audits support `exampleOffset`/`nextExampleOffset`; maxExamples=0 requests totals only. Preserve filters and restart pagination after edits, proofing or layout changes. Never infer approval from an issue being absent from a returned page.
   - `word_replace_document` only when the user explicitly asks to replace or clear all content.
4. Leave `save` enabled unless the user explicitly asks for an unsaved preview.
   Batch paragraph/style changes with `word_format_paragraphs.operations` or `word_apply_style.operations`:
   up to 100 non-overlapping complete single paragraphs, each with fresh native expectedStart,
   expectedEnd and exact expectedText INCLUDING its final paragraph mark. Use bounded get_text
   reads (which preserve paragraph marks) to collect guards; never guess positions from plain
   string indexes. Supply only document, operations and save at the top level. Properties for
   each item are the corresponding single-operation paragraph/style properties. Protected
   objects are refused. Each batch uses one Undo/save and checks target text plus the requested
   paragraph properties/style, not global page layout. Inspect layout separately when relevant.
   Other object lists (documents, tables, visuals, captions, tables of figures/contents and
   footnotes) support offset/maxItems. Follow nextOffset until null; count is the full total,
   returned is this page size, and native indexes do not reset. Restart after edits.
5. Report every document name and what changed in it.

## Word Live token telemetry

- Every Word Live tool result includes a concise local estimate for the current call: input tokens, output tokens, total and cumulative total for the current MCP server process.
- Use `word_get_usage` when the user asks how much Word Live traffic the current session has consumed or wants a per-tool breakdown.
- Treat exact character and UTF-8 byte counts as measurements. Token counts are estimates calculated as `ceil(Unicode code points / 4)` for the visible tool name, arguments and result.
- Never present this telemetry as official Codex or OpenAI billing usage. Word Live cannot see the conversation context, system instructions, model reasoning, ordinary assistant messages, host-side caching or the tokenizer chosen by the host.
- The `potentialToolCatalogContext` value is informational only. The host may cache or selectively expose tool definitions, so it is not included in the cumulative call total.

## Safety

- Treat `word_replace_document` as destructive. Use it only when the user's current request clearly authorizes replacing the whole document.
- A full replacement clears previous direct formatting by default so code formatting does not leak into ordinary prose. Set `preserveFormatting: true` only when the user wants the old appearance retained.
- Edit only the documents named or otherwise clearly included in the user's request. If a requested short name matches more than one open document, stop and ask which one.
- Do not simulate macros, arbitrary COM calls, shell commands, or filesystem access. Only use the exposed Word Live operations.
- Do not use Computer Use merely to switch between Word documents; `word_list_documents` plus the `document` argument handles this directly. If the bridge is unavailable, tell the user to start **Word Live Bridge** from the Start menu. Use mouse automation only if the user explicitly asks for that fallback.

## Exact text corrections

- For proofreading, spelling correction and any precise replacement inside a structured document, call `word_find_text` immediately before every `word_replace_text` mutation. Inspect the returned page and context, and do not change a hit marked `protected`.
- For one intended occurrence, pass its one-based `occurrence`, `start` as `expectedStart`, and the result count as `expectedCount`. This makes Word Live stop before editing if another operation moved the text or changed the number of matches.
- If `word_find_text` reports `truncated: true`, narrow the search before replacing; its visible `count` is not a safe total-match guard.
- Use `all: true` only when the user intends every verified occurrence to change. For several precise corrections, collect fresh `word_find_text` results without editing in between, then call `word_replace_text` once with `replacements` (up to 100 items). Every item must have find, replace, expectedStart and expectedCount; supply occurrence when not the first match. All positions refer to the same pre-edit document state. Overlapping ranges and protected targets reject the whole batch before writing. Do not mix batch items with top-level single-replacement parameters.
- Prefer the default compact replacement response. It keeps counts, verification and protection information; `responseDetail: "full"` includes position lists when needed. Read tools still return their complete selected data. A full response must be requested before executing an edit; never repeat a completed edit only to obtain more detail.
- The replacement tool uses Word's native `Find` range, verifies the exact text again immediately before writing, groups the edit in one undo record and checks the inserted text afterward. If any check fails, report the rollback; do not ask the user to press Ctrl+Z for a failed Word Live replacement.

## Language-review mode

- For a document-wide or selection-wide spelling, grammar, repetition, missing-letter or style review, read [references/language-review.md](references/language-review.md) before acting. Use this persistent workflow instead of immediately running many unrelated `word_replace_text` calls.
- When the user enters language-review or text-repair mode, call `word_get_language_review_guide` and show its short four-step instruction before creating annotations.
- Combine `word_get_proofing_errors` with model review of the relevant text. Word supplies spelling/grammar ranges and dictionary suggestions; the model identifies omissions, repetitions, punctuation, clarity and conspicuous style problems. Filter obvious proper-name and terminology false positives.
- Create one numbered persistent audit with `word_create_language_audit`. Every proposal must use verified exact text or fresh native start/end positions and include a replacement, category and concise reason.
- Default to `markerStyle: font-red`. The decision rule is contractual: a proposal that remains red is approved; manually removing its red colour means rejection. Never reapply a removed marker unless the user explicitly asks to restore the proposal.
- Choose comments deliberately: `per-issue` for subjective, meaning-sensitive or discussion-worthy items; `per-page` for many mechanical findings; `none` when the numbered list and red markers are enough. `auto` chooses per issue up to 12 findings and per page above that threshold.
- Do not apply fixes in the audit-creation turn unless the user explicitly asked for immediate application. Let the user inspect Word, remove red from rejected proposals, and then ask to continue.
- Before applying, call `word_list_language_audits`. Use `word_apply_language_fixes` for selected proposal numbers or every still-red proposal. Leave `trackChanges` enabled for the batch unless the user explicitly declines revision tracking; the tool restores the document's previous tracking setting afterward by default.
- The application batch must remain one Word undo record. Report applied, manually rejected, stale and still-pending proposal numbers plus the number of tracked revisions created.
- Use `word_clear_language_audit` to cancel annotations without changing prose. It restores only Word Live markers that remain present and removes the audit's comments, hidden bookmarks and document variables.

## Python formatting

For coloured Python, send the complete code once with `word_insert_python_code`. Choose `target: "document"` only when the user wants the document replaced, `target: "selection"` for the selected text, or `target: "end"` to append it. The bridge applies Consolas, a code-block background, and token colours for keywords, strings, comments, numbers, decorators, built-ins, and declared function/class names.

## Equations

- For equation insertion, read [references/equations.md](references/equations.md) before acting.
- Use `word_insert_equation`; do not insert a screenshot, plain-text approximation, Unicode-art formula or manually simulate Word's equation editor.
- To correct or remove an existing equation, call `word_list_equations` immediately before the mutation, narrow by physical page when useful, then call `word_get_equation` for the chosen one. Pass its `equation` index and `expectedStart` to `word_replace_equation` or `word_delete_equation`.
- Do not ask the user to select an existing equation merely because it is an `OMath` object. The management tools address it through Word's native equation collection and exact range.
- The default `targetScope: "auto"` removes an entire numbered 1×3 block but only the native equation elsewhere. If inspection shows a malformed standalone paragraph with duplicated or quoted plain text beside the equation, use `targetScope: "paragraph"` so that debris is removed atomically. Never choose paragraph scope without first checking `paragraphText`, `prefixText` and `suffixText`; it is intentionally rejected inside table cells.
- Use `targetScope: "equation"` for a genuine inline formula that must leave surrounding prose intact. Use `targetScope: "numbered-block"` when the whole containing equation table must be replaced or deleted.
- Prefer `format: "latex"` when the user supplies LaTeX and `format: "unicode-math"` for Word linear notation. `word-linear` is an alias of `unicode-math`.
- Use the default `layout: "numbered"` whenever the user asks to add an equation without explicitly asking for inline mathematics. It creates a borderless 1×3 table with equal narrow side cells, a centred native equation in the wide middle cell and a right-aligned automatic `(SEQ EQU)` number. `layout: "display"` is a compatibility alias for this numbered layout.
- Use `layout: "inline"` only when the user explicitly requests an inline formula or the formula is grammatically part of a surrounding sentence. Leave `professional` enabled unless the user explicitly requests a linear math zone.
- Do not depend on a user-specific Quick Part or saved building-block name. Word Live recreates the native table, Office Math object and `SEQ EQU` field directly so the behavior is deterministic.
- The LaTeX converter supports a documented academic subset and rejects unknown commands before editing. Never silently remove an unsupported mathematical construct. If conversion fails, report the offending command and ask for UnicodeMath or a simpler equivalent.
- Report the source format, converted UnicodeMath, native Office Math format, placement, page and saved state. For numbered equations also report the table number, generated equation number and `SEQ EQU` numbering. For replacements or deletion, also report the selected equation index, actual target scope, removed equation count and successful atomic verification. The inserted equation and its number remain editable in Word.

## Document formatting

- Use `word_get_formatting` when font or paragraph appearance affects the requested change. Use `word_get_page_layout` when margins, page dimensions, orientation, columns or section boundaries matter.
- Use the smallest suitable scope: `selection` for selected content, `paragraphs` with one-based paragraph numbers for a defined block, or `document` for an explicitly document-wide request.
- Use `word_clear_formatting` to remove direct formatting and backgrounds. Its default also applies Word's Normal style; disable `resetToNormal` when existing paragraph styles must remain.
- Use `word_format_text` for font and character appearance, `word_format_paragraphs` for alignment, spacing, indents and pagination, `word_set_page_layout` for paper size, orientation and margins, and `word_set_columns` for newspaper-style text columns.
- Use `word_apply_style` for semantic Word styles such as `heading1`, `heading2`, `normal`, `caption` and `quote`. Prefer styles over manual heading formatting when the document should support navigation or an automatic table of contents.

## Page setup and columns

- Call `word_get_page_layout` before a layout edit when the document has multiple sections or the requested target is ambiguous. It reports each section's native character range, physical page range, paper dimensions, orientation, margins, gutter, header/footer distances and detailed text-column layout.
- `word_set_page_layout` applies to every section when section bounds are omitted. Pass one-based `startSection` and `endSection` to change only the intended section or contiguous section range.
- `word_set_columns` applies and verifies the column count, gap, equal-width mode, optional separator line and optional explicit widths. Prefer equal-width columns unless the user asks for asymmetric columns.
- Columns are a section-level property in Word. To apply columns only to part of a page or document, first isolate that content with appropriate section breaks using `word_insert_break`, inspect the resulting sections again, and then target the new section. A continuous section break is suitable when the column layout should start on the same page; a next-page section break starts it on a new page.
- Restore a section to normal single-column text with `columnCount: 1`. Do not use paragraph indentation, tables or manual line breaks as substitutes for native text columns.
- After changing page setup or columns, pagination can change. Call `word_get_pages` or `word_get_page_layout` again when later operations depend on physical page positions.

## Pictures, charts and academic captions

- For any picture, chart, caption, list of figures or caption cross-reference operation, read [references/visuals-and-captions.md](references/visuals-and-captions.md) before acting.
- Call `word_list_visuals` immediately before modifying or deleting an existing picture or chart. Pass its one-based `visual` and fresh `start` as `expectedStart`; do not infer a visual index from surrounding plain text.
- Use `word_insert_image` for both local files and public HTTPS image URLs. Images are embedded in the document. Never download from a private/local host or work around the bridge's media-type and size limits.
- Use `word_insert_chart` for data that must remain an editable native Office chart. Use `word_get_chart` before `word_update_chart` when existing data or appearance matters.
- Use `word_insert_caption` for figures, charts and tables instead of typing a number manually. It creates a native Word caption field and applies configurable academic formatting. Add a source line when the user supplies or requests attribution.
- Use `word_list_tables_of_figures` before creating or changing a list. Use `word_insert_table_of_figures` separately for each requested label such as `Rysunek`, `Wykres` or `Tabela`; update these fields after captions or pagination change. Use `word_insert_caption_cross_reference` for updating references in prose.
- `word_apply_academic_format` protects paragraphs containing pictures, charts and their native captions in addition to equations. Do not follow it with broad generic formatting over those protected blocks.

## Comments and review threads

- For comment creation, inspection, replies, edits, resolution or deletion, read [references/comments.md](references/comments.md) before acting.
- Call `word_list_comments` immediately before changing a comment thread. Pass the returned one-based `comment`, optional `reply`, `scopeStart` as `expectedStart`, and current `text` as `expectedText` so shifted or changed threads are rejected.
- Before anchoring a comment to exact document text, call `word_find_text` and pass the selected match's `start` and result count to `word_insert_comment`. Use selection, explicit range, paragraph or position targeting only when that scope is intentional.
- Use `word_add_comment_reply` for discussion inside an existing thread. Pass `expectedReplyCount` from the fresh list result as an additional concurrency guard.
- Use `word_update_comment` to replace comment or reply text. Its `done` option resolves or reopens only the main thread; do not apply it to a reply.
- `word_delete_comment` without `reply` deletes the complete thread recursively, including replies. Confirm that the user's request covers the full thread; pass `reply` to remove only one response.
- Word assigns the current Word reviewer identity to new comments and replies. Treat author and date as metadata: report them, but do not pretend to rewrite authorship.

## Academic documents

When the user asks for a document or passage to look like a thesis, dissertation, bachelor's/master's work, academic chapter, or equivalent—not merely to sound academic—use `word_apply_academic_format` after inserting or replacing the content. Put chapter and numbered section headings in their own paragraphs so automatic heading detection can apply Word heading styles.

The default profile is a common Polish thesis layout: A4 portrait, Times New Roman 12 pt, justified body text, 1.5 line spacing, 1.25 cm first-line indent, 3.5 cm left margin, 2.5 cm other margins, and black bold numbered headings. These are useful defaults, not a claim about every university. When the user provides institutional rules or a template, pass the specified font, spacing, margins and heading options instead of relying on defaults.

`word_apply_academic_format` excludes every native equation and any containing automatically numbered or 1×3 equation table from body-font, style and paragraph changes. It also excludes paragraphs containing pictures, charts and native caption fields so their object layout and academic caption formatting remain intact. It verifies the Office Math structure and font plus the equation table text, cell formatting, parentheses and `SEQ EQU` result before saving. The complete academic-format operation is one undo record and rolls back if equation verification fails. Do not follow it with document-wide generic font or paragraph formatting that would bypass this protection.

By default the academic profile formats native footnotes separately as the body font family (normally Times New Roman), 10 pt, justified, single-spaced, with zero first-line indent and zero paragraph spacing. It preserves direct italic/bold emphasis and equations inside notes. Treat these as common Polish defaults, not universal rules: use `footnoteFontName`, `footnoteFontSize`, `footnoteLineSpacing` or disable `formatFootnotes` when the user's faculty guidelines say otherwise.

For a request that both replaces all content and asks for academic appearance, call `word_replace_document` once with the complete structured text, then `word_apply_academic_format` once. Do not stop after generating academically worded prose; the visual formatting is part of the request.

## Polish nonbreaking spaces

- For Polish academic typography, read [references/polish-nonbreaking-spaces.md](references/polish-nonbreaking-spaces.md) before acting.
- Use `word_audit_polish_nonbreaking_spaces` for the general rule audit. It reports every eligible ordinary-space candidate regardless of where Word currently wraps the line.
- Use `word_audit_polish_line_end_orphans` when the user asks specifically about one-letter words that actually stand at the end of visual lines. It repaginates Word and compares the physical page and Word line number on both sides of each candidate space.
- Use `word_fix_polish_line_end_orphans` only when the user explicitly asks to repair those actual visual-line orphans. It keeps the visible ordinary U+0020 space so justified text can distribute it, inserts a U+FEFF line-break guard after that space, repaginates repeatedly and requires a clean final layout audit.
- The layout-aware audit checks only standalone `a`, `i`, `o`, `u`, `w`, `z` and their uppercase forms. It reports `page` and `line` for each example. Do not include short conjunctions, titles, references, units or initials in its count.
- If Word cannot provide physical line information, ask the user to switch the document to Print Layout view. Do not claim that Word Live lacks line awareness while the dedicated line-end audit is available.
- Both audit tools are non-mutating. Never turn an audit into a repair with `word_replace_text`, U+00A0, manual breaks, formatting changes or raw substitutions; only the dedicated repair tool may mutate these positions.
- The repair defaults to body text and excludes footnotes/endnotes and headers/footers unless the user explicitly includes them. It applies exact native positions in reverse order inside one Word undo record and rolls the entire operation back without saving if any verification fails.
- Report that the repair uses no U+00A0, how many guards were inserted, the number of layout passes, the page count before and after, remaining issues, whether a table of contents was updated and whether the document was saved.
- Leave the extended conjunction convention enabled for diploma, thesis and other academic work unless the user explicitly requests only the minimal one-letter rule.
- Report the audit count, stories and examples. For the layout-aware audit also report the number of candidates checked and each available page/line location. Make clear that the document was not changed.

## Pages and document structure

- Use `word_get_pages` whenever a request depends on what appears on a particular page, an exact or approximate page count, or a reliable character position. It repaginates Word first and returns text plus start/end positions for each physical page.
- Pagination changes after edits, formatting, breaks, a table of contents, or footnotes. Inspect it again after structural changes instead of relying on earlier page positions.
- For an exact page-count target, build and format the document, inspect pages, then adjust the body content in a bounded loop of at most three layout checks. Do not pad with meaningless repetition. If exact pagination would require distorting the requested content, report the nearest result.
- Use `word_insert_break` for native page or section breaks. Prefer `section-next-page` after a title page when later pages need independent numbering, headers or footers.
- Treat the user's phrase “two pages” as two pages of the named body/chapter when front matter is also requested, unless they explicitly define a total document page count.

## Automatic table of contents

- Apply built-in `heading1`–`heading9` styles before creating the table of contents; visually bold text alone is not a heading source.
- Call `word_list_tables_of_contents` before changing an existing TOC. Use `word_insert_table_of_contents` for a new native TOC; its default updates an existing TOC instead of creating a duplicate.
- After headings, breaks, page numbers, footnotes or body pagination change, call `word_update_tables_of_contents` with `mode: "full"`. Use `mode: "page-numbers"` only when entries are unchanged.

## Page numbers

- Use `word_set_page_numbers` only after final section breaks exist.
- To omit a title page cleanly, put the title page in section 1 with a `section-next-page` break, then start numbering in section 2 with `startSection: 2`, `startAt: 1`, and `clearEarlierSections: true`.
- `skipFirstPage` hides the first number inside the chosen start section. Prefer a separate title-page section when the first visible number should be 1.

## Footnotes

- Use `word_list_footnotes` when existing notes or their locations matter.
- Insert native notes with `word_insert_footnote`. Prefer a unique `anchorText` with `location: "after-text"`; use `occurrence` when the anchor repeats. Use a `characterPosition` returned by the latest `word_get_pages` only when text anchoring is unsuitable.
- Omit `reference` for Word's automatic numbering. Use a custom mark only when the user explicitly asks for it.
- Do not invent citations for real academic work. Fictional footnotes are acceptable only for an explicitly labelled test or mock document.

For a compound thesis request, use this dependency order: create structured text and title page; apply academic formatting and heading styles; insert the title-page section break; insert the native TOC; add footnotes; configure page numbers; inspect final pages; update the TOC; save; then run the read-only Polish typography audit if requested. Re-read pagination after any adjustment that can reflow pages.

## Tables

- Call `word_list_tables` before modifying an existing table unless its one-based table number is already established in the current request.
- Use `word_get_table` when the existing cell values affect the requested change.
- Prefer `word_insert_table` with complete `data` for new tables so creation, filling and header formatting happen in one operation.
- Use `word_set_table_cell` for one cell and `word_set_table_data` for a rectangular data block. `word_set_table_data` may expand the table when `expand` is true.
- Use `word_change_table_structure` for adding or deleting rows/columns, merging or splitting cells, and deleting a table. Treat deletion of rows, columns or the whole table as destructive and require clear user intent.
- Use `word_format_table` for the header row, borders, autofit, alignment, font and header colours.
- Merged or irregular tables may not expose a rectangular row/column grid. If Word Live reports inaccessible cells or ambiguous dimensions, preserve the table and ask the user how to proceed; do not fall back to mouse automation unless requested.
