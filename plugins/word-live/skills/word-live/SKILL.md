---
name: word-live
description: Read, edit, format and structure one or more currently open Microsoft Word documents directly through the Word Live bridge, including targeting by filename, page-aware inspection, layout-aware repair of Polish one-letter line-end orphans, breaks and sections, automatic tables of contents, page numbers, footnotes, academic layouts, tables, and syntax-coloured Python. Use when changes should appear in open Word files without closing, reopening, or manually clicking through Word.
---

# Word Live

Use the `word_live` MCP tools for open Microsoft Word documents. The bridge edits Word's live document objects and can target a document by name without activating its window. Prefer these tools over Computer Use and filesystem-based `.docx` rewriting whenever the requested documents are already open in Word.

## Workflow

1. If the user names a document or mentions multiple open documents, call `word_list_documents` once, match the requested names, and pass `document` explicitly on every subsequent call. A unique filename stem such as `Flashcards` may match `Flashcards.docx`.
2. Otherwise call `word_live_status` before the first edit to confirm the bridge and active document.
3. Apply the smallest operation that fulfills the request:
   - `word_get_text` to inspect the document or selection.
   - `word_replace_selection` for a selected fragment.
   - `word_insert_text` to add plain text at the start or end.
   - `word_replace_text` for exact replacements.
   - `word_insert_python_code` for Python code with Word-native syntax colours in one call.
   - Formatting tools for fonts, paragraphs, styles, page layout and academic document presets.
   - Dedicated layout-aware audit/fix tools for Polish one-letter line-end orphans.
   - Page and structure tools for pagination, breaks, sections, tables of contents, page numbers and footnotes.
   - Table tools for Word-native table creation, cell data, structure and formatting.
   - `word_replace_document` only when the user explicitly asks to replace or clear all content.
4. Leave `save` enabled for ordinary edits unless the user explicitly asks for an unsaved preview. Polish line-end orphan correction is the exception: keep its safer `save: false` default until visual review is complete.
5. Report every document name and what changed in it.

## Safety

- Treat `word_replace_document` as destructive. Use it only when the user's current request clearly authorizes replacing the whole document.
- A full replacement clears previous direct formatting by default so code formatting does not leak into ordinary prose. Set `preserveFormatting: true` only when the user wants the old appearance retained.
- Edit only the documents named or otherwise clearly included in the user's request. If a requested short name matches more than one open document, stop and ask which one.
- Do not simulate macros, arbitrary COM calls, shell commands, or filesystem access. Only use the exposed Word Live operations.
- Do not use Computer Use merely to switch between Word documents; `word_list_documents` plus the `document` argument handles this directly. If the bridge is unavailable, tell the user to start **Word Live Bridge** from the Start menu. Use mouse automation only if the user explicitly asks for that fallback.
- Use `word_undo` only on an explicit undo request. Start with one step and inspect the result before considering more; never save automatically after undo.

## Python formatting

For coloured Python, send the complete code once with `word_insert_python_code`. Choose `target: "document"` only when the user wants the document replaced, `target: "selection"` for the selected text, or `target: "end"` to append it. The bridge applies Consolas, a code-block background, and token colours for keywords, strings, comments, numbers, decorators, built-ins, and declared function/class names.

## Document formatting

- Use `word_get_formatting` when the current appearance affects the requested change or the user asks what formatting is applied.
- Use the smallest suitable scope: `selection` for selected content, `paragraphs` with one-based paragraph numbers for a defined block, or `document` for an explicitly document-wide request.
- Use `word_clear_formatting` to remove direct formatting and backgrounds. Its default also applies Word's Normal style; disable `resetToNormal` when existing paragraph styles must remain.
- Use `word_format_text` for font and character appearance, `word_format_paragraphs` for alignment, spacing, indents and pagination, and `word_set_page_layout` for paper size and margins.
- Use `word_apply_style` for semantic Word styles such as `heading1`, `heading2`, `normal`, `caption` and `quote`. Prefer styles over manual heading formatting when the document should support navigation or an automatic table of contents.

## Academic documents

When the user asks for a document or passage to look like a thesis, dissertation, bachelor's/master's work, academic chapter, or equivalent—not merely to sound academic—use `word_apply_academic_format` after inserting or replacing the content. Put chapter and numbered section headings in their own paragraphs so automatic heading detection can apply Word heading styles.

The default profile is a common Polish thesis layout: A4 portrait, Times New Roman 12 pt, justified body text, 1.5 line spacing, 1.25 cm first-line indent, 3.5 cm left margin, 2.5 cm other margins, and black bold numbered headings. These are useful defaults, not a claim about every university. When the user provides institutional rules or a template, pass the specified font, spacing, margins and heading options instead of relying on defaults.

For a request that both replaces all content and asks for academic appearance, call `word_replace_document` once with the complete structured text, then `word_apply_academic_format` once. Do not stop after generating academically worded prose; the visual formatting is part of the request.

## Polish one-letter line-end orphans

- For Polish academic typography, read [references/polish-nonbreaking-spaces.md](references/polish-nonbreaking-spaces.md) before acting.
- Use `word_audit_polish_line_end_orphans` for a non-mutating check and `word_fix_polish_line_end_orphans` for correction. Do not reproduce this workflow with `word_replace_text` or a series of raw one-letter substitutions.
- Audit and fix only standalone `a`, `i`, `o`, `u`, `w`, `z` that Word's paginated layout actually places at the end of a visual line. Do not modify every occurrence merely because it matches a text pattern.
- The fix keeps the visible ordinary U+0020 space and inserts one invisible U+FEFF line-break guard after it because current Microsoft Word honors that legacy zero-width no-break control while failing to honor U+2060 in this workflow. It never creates U+00A0.
- Footnotes, endnotes, headers and footers are excluded by default. Include them only when the user asks, and never bind titles, references, units, initials or extended conjunctions as part of orphan repair.
- Protected content includes whole field-bearing paragraphs, generated TOCs, hyperlinks, equations, code-like content and technical strings. The fix re-resolves Word story positions immediately before each edit and applies changes in reverse position order.
- Keep `save: false` for the first correction pass. Afterward inspect whether pagination changed, whether justified paragraphs were touched and whether `remainingIssues` is zero. Use `word_get_pages` for page-level verification, then call `word_save` only after the user accepts the result.
- The fix must repaginate and re-audit actual Word line numbers. If Word still breaks at a protected location or any safety check rolls back, do not attempt raw replacements or an improvised repair. Report the exact error and leave the document unsaved.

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

For a compound thesis request, use this dependency order: create structured text and title page; apply academic formatting and heading styles; insert the title-page section break; insert the native TOC; add footnotes; repair actual one-letter line-end orphans; configure page numbers; inspect final pages; update the TOC; save. Re-read pagination after any adjustment that can reflow pages.

## Tables

- Call `word_list_tables` before modifying an existing table unless its one-based table number is already established in the current request.
- Use `word_get_table` when the existing cell values affect the requested change.
- Prefer `word_insert_table` with complete `data` for new tables so creation, filling and header formatting happen in one operation.
- Use `word_set_table_cell` for one cell and `word_set_table_data` for a rectangular data block. `word_set_table_data` may expand the table when `expand` is true.
- Use `word_change_table_structure` for adding or deleting rows/columns, merging or splitting cells, and deleting a table. Treat deletion of rows, columns or the whole table as destructive and require clear user intent.
- Use `word_format_table` for the header row, borders, autofit, alignment, font and header colours.
- Merged or irregular tables may not expose a rectangular row/column grid. If Word Live reports inaccessible cells or ambiguous dimensions, preserve the table and ask the user how to proceed; do not fall back to mouse automation unless requested.
