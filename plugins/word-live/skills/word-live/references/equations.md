# Native Word equations

Use `word_insert_equation` to create an editable Word Office Math (`OMath`/OMML) object. The bridge inserts a native math zone and, by default, calls Word's professional build-up operation. Never substitute an image or ordinary formatted text.

## Input formats

- `latex` converts the supported LaTeX subset to Word UnicodeMath before creating the native equation. Optional delimiters `$...$`, `$$...$$`, `\(...\)` and `\[...\]` are removed.
- `unicode-math` passes Word's native linear equation notation directly to the math zone.
- `word-linear` is an alias for `unicode-math`.

Use `unicode-math` when the source already follows Word's linear notation or when a LaTeX command is outside the converter's supported subset.

## Supported LaTeX subset

The converter supports:

- fractions: `\frac`, `\dfrac`, `\tfrac`;
- roots: `\sqrt{...}` and `\sqrt[n]{...}`;
- subscripts and superscripts;
- sums, products, integrals and limits;
- common Greek letters, relation signs, arrows, set operators and arithmetic symbols;
- common functions such as `\sin`, `\cos`, `\log`, `\ln`, `\lim`, `\min`, `\max` and `\det`;
- accents such as `\vec`, `\hat`, `\bar`, `\overline`, `\underline`, `\dot` and `\ddot`;
- `\text{...}` and `\operatorname{...}`;
- matrices written as Word-compatible `\matrix{a & b \\ c & d}` or standard `\begin{matrix}`, `pmatrix`, `bmatrix`, `vmatrix` and `Vmatrix` environments;
- sizing markers such as `\left`, `\right`, `\big` and display-style markers, which Word handles through the resulting professional layout.

Formatting-only commands such as `\mathrm`, `\mathbf`, `\mathit`, `\mathcal` and `\mathbb` are normalized to their mathematical content and reported through `conversionFeatures`. User-defined macros, package commands and unsupported environments are rejected rather than inserted as misleading text.

## Placement

Available locations are `start`, `end`, `selection`, `position`, `before-paragraph`, `after-paragraph`, `before-text` and `after-text`. Use current positions from `word_get_pages`; do not reuse stale positions after pagination-changing edits.

- `numbered` is the default. It isolates the insertion point when needed and creates a borderless fixed-width 1×3 table across the text area. The equal narrow left and right columns keep the native equation geometrically centred in the wide middle column. The right cell contains a right-aligned Word field displayed as `(SEQ EQU)`, so Word generates and updates the sequence number automatically.
- `display` is retained as a compatibility alias for `numbered`; it no longer creates an unnumbered centred paragraph.
- `inline` replaces the selected range or inserts at the target point without changing paragraph alignment or adding a number. Use it only when inline mathematics was explicitly requested or is part of a sentence.

The numbered construction is created directly through Word's native table, field and Office Math objects. It does not rely on the name or availability of a locally saved Quick Part/building block.

For `before-text` or `after-text`, supply exact `anchorText`, plus `occurrence` when it is not unique. For paragraph placement use one-based `paragraph`.

## Existing equations

Use this workflow for corrections, migration to the numbered layout and deletion:

1. Call `word_list_equations`, optionally with `page`, immediately before editing. It returns document-order `equation` indexes, physical pages, exact range positions, normalized visible formula text, paragraph context and containing-table/`SEQ EQU` information.
2. Call `word_get_equation` with the selected index. Inspect `paragraphText`, `prefixText`, `suffixText` and `container` instead of assuming that everything visible beside an equation belongs to the native `OMath` range.
3. Call `word_replace_equation` or `word_delete_equation` with both `equation` and the returned `start` as `expectedStart`. If pagination or another edit moved the range, the mutation stops and requires a fresh list rather than targeting stale positions.

Selector alternatives are physical `page`, normalized `containsText`, `characterPosition` inside the native range, and an explicit `occurrence` for ambiguous matches. Mathematical alphabet characters are compatibility-normalized for matching, so displayed mathematical italic `𝐸=𝑚𝑐²` can be matched with ordinary `E=mc2`.

Target scopes:

- `auto` (default) selects `numbered-block` for a containing automatically numbered table and `equation` otherwise;
- `equation` removes only the native `OMath` range and preserves surrounding prose;
- `paragraph` removes the entire non-table paragraph. Use it only after inspection confirms a standalone malformed block with stray duplicated text, quotes or a manual number;
- `numbered-block` removes the containing table and its number, and fails if the equation is not in a table.

Do not request manual selection when these selectors identify the equation. Replacement and deletion run inside one custom Word undo record, update remaining `SEQ EQU` fields, repaginate and verify that the expected native equation count changed. Any failed verification rolls back without saving.

## Protection during academic formatting

`word_apply_academic_format` snapshots native equations before changing the document. It excludes each Office Math range and the complete containing table when the equation is in an automatically numbered block or a 1×3 equation table. After formatting it verifies equation text, native function structure and font as well as the table dimensions, text, cell paragraph formatting, parentheses and `SEQ EQU` value. A mismatch rolls back the entire academic-format operation without saving. Do not work around this by applying generic whole-document font or paragraph formatting afterward.

## Safety and reporting

Equation insertion, replacement and deletion each use one custom Word undo record. If Word cannot create exactly one replacement equation, professional conversion fails, a selector becomes stale or the final object-count verification fails, the entire operation is undone and the document is not saved.

Report `sourceFormat`, `wordLinearFormat`, `linearText`, `nativeFormat`, `professional`, `layout`, `position`, `page`, `editable` and `saved`. For numbered equations also report `container`, `table`, `automaticNumbering`, `sequenceIdentifier`, `equationNumber` and the three column widths. For management operations report the selected equation, target scope, number of removed equations, page-count change and atomic verification. State when formatting-only LaTeX commands were normalized.
