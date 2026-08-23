# Polish one-letter line-end orphan repair

This workflow repairs only standalone Polish one-letter words that Microsoft Word's current paginated layout actually places at the end of a visual line. It is not a document-wide spacing-normalization rule.

Eligible words are `a`, `i`, `o`, `u`, `w`, `z`, including uppercase forms. Match complete words only.

## Representation

Keep the visible separator as ordinary U+0020 SPACE so Word can expand or compress it during justification. Put one invisible U+FEFF ZERO WIDTH NO-BREAK SPACE immediately after the ordinary space:

`one-letter word` + `U+0020 SPACE` + `U+FEFF line-break guard` + `following word`

U+FEFF is used here only as a compatibility control for Microsoft Word's line-layout engine. Do not create U+00A0 or U+202F. Do not use U+2060 in this workflow: actual Word testing showed that it did not prevent the requested line break.

## Layout-aware eligibility

1. Repaginate the open document.
2. Find complete one-letter-word candidates in safe text.
3. For each candidate, compare the page and line number of the one-letter word with the page and line number of the following word using Word's own layout information.
4. Report or edit the candidate only when those positions differ.
5. After each correction pass, repaginate and repeat because moving one word may reflow later lines.
6. Stop after a bounded number of passes. If an already guarded location still breaks, roll back the entire operation.

Do not infer line endings from character counts, page text, paragraph width, or a regular expression alone.

## Default scope

- Include main document text, ordinary headings, captions, bibliography, lists, annexes and table-cell text.
- Exclude footnotes and endnotes by default.
- Exclude headers and footers by default.
- Do not include extended conjunctions, titles, references, units, dates, initials or numeric ranges in this operation. In particular, orphan repair must not alter `dr House`, `s. 33-55`, `s. 58–60` or similar references.

## Protected content

Never perform raw replacement of individual letters. Do not change:

- URLs or email addresses;
- source code or code-like paragraphs;
- file paths or technical identifiers;
- Word fields, formulas or equations;
- generated results of an automatic table of contents;
- hyperlinks.

Re-resolve each Word story and character position immediately before applying the change. Apply positions from the end toward the beginning within each story; do not retain live COM Range objects across earlier edits.

## Word Live workflow

1. Use `word_audit_polish_line_end_orphans` for a non-mutating layout audit.
2. Use `word_fix_polish_line_end_orphans` for an atomic correction. Keep `includeFootnotesEndnotes: false` and `includeHeadersFooters: false` unless the user explicitly requests those stories.
3. Keep `save: false` during the first pass.
4. Require the post-change layout audit to return `remainingIssues: 0`. A zero count means Word's actual line layout no longer has the detected orphan, not merely that a control character was inserted.
5. Inspect `actualLineEndOrphansBefore`, `replacements`, `layoutPasses`, `pagesBefore`, `pagesAfter`, `pageCountChanged`, `justifiedReplacements` and `visualReviewRecommended`.
6. If Word does not honor the guard, a position check fails, or the final layout audit finds unresolved cases, the operation must roll back as one native Word undo record. Do not fall back to raw replacements.
7. Save separately with `word_save` only after visual review.

## Final control

After correction:

1. repaginate the document;
2. confirm that the reported one-letter words moved together with their following words;
3. verify that ordinary spaces in justified text still expand consistently;
4. confirm that footnotes, references and numeric ranges were not modified by the default operation;
5. update the TOC and other fields only when source layout changes require it;
6. save only after the checks finish.
