# Polish academic spacing audit and visual-orphan repair

This reference defines what the two read-only audits report and the only supported way to repair actual one-letter visual-line orphans. An audit never changes the document. Repair is allowed only through `word_fix_polish_line_end_orphans` after an explicit user request.

Word Live exposes two distinct audits:

- `word_audit_polish_nonbreaking_spaces` reports all eligible rule candidates in the text, independent of the current visual line layout;
- `word_audit_polish_line_end_orphans` reports only standalone one-letter Polish words that Word actually places at the end of a visual line after repagination.

It also exposes one dedicated repair operation:

- `word_fix_polish_line_end_orphans` repairs only the actual line-ending findings from the layout-aware audit. It preserves the visible ordinary U+0020 space and inserts U+FEFF immediately after it as an invisible Word-compatible line-break guard. It never inserts U+00A0.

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

The layout-aware audit is narrower than the general audit. It checks only standalone `a`, `i`, `o`, `u`, `w`, `z` and uppercase equivalents followed by an ordinary space. It compares Word's physical page and visual line number for the one-letter word with the first character of the following word. A candidate is reported only when those locations differ. A location already protected by the repair guard is not a candidate.

Do not count extended conjunctions, titles, references, dates, units, years, initials or personal ordinals as one-letter line-end orphans. The tool returns the page and line of each detected orphan and the number of textual candidates it checked. Word must expose paginated line information; Print Layout is the recommended view.

## Protected content

Match complete words only. Never perform raw replacement of individual letters.

Do not inspect as candidates:

- URLs or email addresses;
- source code or code-like paragraphs;
- file paths or technical identifiers;
- Word fields, formulas or equations;
- the generated result of an automatic table of contents.

Hyperlink display text, field results and equations remain protected even if they visually contain an eligible sequence. Audits never update headings, the automatic table of contents or other Word fields.

## Safe repair

The repair operation must:

1. Repaginate and collect exact native Word positions only for verified visual-line findings.
2. Keep U+0020 as the visible space and append exactly one U+FEFF guard; never use U+00A0.
3. Apply positions from the end of each native story range toward its beginning, validating that the target is still an ordinary space before every edit.
4. Exclude footnotes/endnotes and headers/footers by default. Include them only when explicitly requested.
5. Group every pass into one custom Word undo record, repaginate after each pass and stop after the configured bounded number of passes.
6. Update an existing automatic table of contents when enabled, then repaginate again.
7. Require a final layout-aware audit with zero findings. On any ambiguity, remaining finding or Word error, undo the complete custom record and do not save.

Do not imitate this operation with `word_replace_text`, raw text substitution, manual line breaks, paragraph formatting or direct insertion of U+00A0/U+FEFF. The dedicated operation owns the position checks, reflow loop and rollback.

## Word Live workflow

1. Use `word_audit_polish_nonbreaking_spaces` for a general academic typography check, report or preview.
2. Use `word_audit_polish_line_end_orphans` when the request explicitly depends on actual visual line endings.
3. Use `word_fix_polish_line_end_orphans` only for an explicit request to repair the actual layout findings.
4. Keep the requested scope and inclusion options explicit when they differ from the defaults.
5. For the general audit report `issues`, `byRule`, `byStory`, `protectedRegions`, `examples` and `pages`.
6. For the layout-aware audit report `actualLineEndOrphans`, `candidatesChecked`, `byStory`, `examples`, `pages` and the returned page/line locations.
7. For repair report `replacements`, `zeroWidthNoBreakControlsInserted`, `layoutPasses`, `pagesBefore`, `pagesAfter`, `remainingIssues`, `tablesOfContentsUpdated` and `saved`. State explicitly that U+00A0 was not used.
8. State that an audit was read-only and did not save or modify the document.
