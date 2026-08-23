# Polish academic nonbreaking-space audit

This reference defines only what the read-only audits report. Word Live must not automatically replace spaces, insert control characters or otherwise repair the findings.

Word Live exposes two distinct audits:

- `word_audit_polish_nonbreaking_spaces` reports all eligible rule candidates in the text, independent of the current visual line layout;
- `word_audit_polish_line_end_orphans` reports only standalone one-letter Polish words that Word actually places at the end of a visual line after repagination.

## Binding rules

Flag an ordinary space between the listed expression and the following word or element:

- Every standalone one-letter Polish conjunction or preposition: `a`, `i`, `o`, `u`, `w`, `z`, including uppercase forms.
- In the extended academic convention: `ale`, `albo`, `ani`, `bądź`, `czy`, `lecz`, `lub`, `oraz`, `więc`. Do not generalize this rule to every short word. Punctuation alone does not create a binding requirement.
- Titles, abbreviations and references such as `dr`, `prof.`, `nr`, `s.`, `rozdz.`, `rys.`, `tab.`, `art.`, `ust.`, `§` and the element that follows.
- A number and its unit, symbol, currency or year marker, for example `10 kg`, `25 cm`, `5 ml`, `100 zł`, `10 °C`, `2026 r.`.
- At least the day and month in a written date, for example `23 sierpnia 2026 r.`.
- An initial and surname, for example `A. Nowak`.
- A personal name and its ordinal, for example `Mieszko I` or `Jan Paweł II`.

Audit body text, titles and heading source paragraphs, captions, footnotes/endnotes, bibliography, table cells, lists, annexes and ordinary text in headers or footers.

## Actual visual line endings

The layout-aware audit is narrower than the general audit. It checks only standalone `a`, `i`, `o`, `u`, `w`, `z` and uppercase equivalents followed by an ordinary space. It compares Word's physical page and visual line number for the one-letter word with the first character of the following word. A candidate is reported only when those locations differ.

Do not count extended conjunctions, titles, references, dates, units, years, initials or personal ordinals as one-letter line-end orphans. The tool returns the page and line of each detected orphan and the number of textual candidates it checked. Word must expose paginated line information; Print Layout is the recommended view.

## Protected content

Match complete words only. Never perform raw replacement of individual letters.

Do not inspect as candidates:

- URLs or email addresses;
- source code or code-like paragraphs;
- file paths or technical identifiers;
- Word fields, formulas or equations;
- the generated result of an automatic table of contents.

Hyperlink display text, field results and equations remain protected even if they visually contain an eligible sequence. The audit never updates headings, the automatic table of contents or other Word fields.

## Word Live workflow

1. Use `word_audit_polish_nonbreaking_spaces` for a general academic typography check, report or preview.
2. Use `word_audit_polish_line_end_orphans` when the request explicitly depends on actual visual line endings.
3. Keep the requested scope and inclusion options explicit when they differ from the defaults.
4. For the general audit report `issues`, `byRule`, `byStory`, `protectedRegions`, `examples` and `pages`.
5. For the layout-aware audit report `actualLineEndOrphans`, `candidatesChecked`, `byStory`, `examples`, `pages` and the returned page/line locations.
6. State that the operation was read-only and did not save or modify the document.
7. Do not follow either audit with raw replacements, U+00A0 insertion, hidden joining characters, manual line breaks or formatting changes intended to repair the findings.
