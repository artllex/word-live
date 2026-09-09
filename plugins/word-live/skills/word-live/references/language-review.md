# Persistent language-review workflow

## User instruction

At the start of language-review mode, give the user this concise process:

1. Word Live audits the requested text and creates numbered proposals without changing the prose.
2. Proposed fragments appear in red; comments explain them individually or by page.
3. Leaving red means approval. Manually removing red means rejection.
4. On the user's next command, Word Live applies only still-red proposals with Track Changes and one shared Undo step.

Call `word_get_language_review_guide` so the wording and comment policy stay discoverable in the active document session.

## Finding candidates

Call `word_get_proofing_errors` for Word's native spelling and grammar ranges. Its spelling items may include dictionary suggestions. Grammar items can represent an entire sentence and do not necessarily include a ready replacement.

Also inspect the requested text with model reasoning for:

- missing or transposed letters;
- accidental repeated words or phrases;
- punctuation and agreement;
- conspicuous ambiguity or stylistic failure;
- wording that is grammatically possible but unsuitable in context.

Do not treat Word's dictionary output as authoritative. Proper names, specialist terms, quotations and foreign-language passages can be valid. Do not silently normalize terminology or rewrite meaning.

For each proposal use one category: `spelling`, `missing-letter`, `repetition`, `grammar`, `punctuation`, `style`, `clarity` or `other`. Use `severity: certain` for mechanical corrections and `severity: review` for subjective or meaning-sensitive changes. Record `source: word` when the candidate originates from Word proofing and `source: model` otherwise.

## Creating the audit

Use `word_create_language_audit` once with all non-overlapping verified proposals. Prefer native `start` and `end` from a fresh Word result. When positions are unavailable, pass the exact `original` and a verified occurrence. Never derive native Word positions by counting characters in flattened text.

The audit persists in the `.docx` through hidden bookmarks and document variables. Red formatting and comments are visible; the metadata is not. Only one active audit is allowed in a document so approval states cannot overlap.

Marker choices:

- `font-red` is the default and resembles common academic supervisor markup;
- `highlight-red` is available when changing the text colour would conflict with the template.

Comment choices:

- `per-issue`: subjective or consequential feedback that deserves a separate discussion;
- `per-page`: numerous mechanical findings summarized on each page;
- `none`: red markers plus the returned numbered list are sufficient;
- `auto`: per issue for at most 12 proposals, otherwise per page.

After creation, stop and invite the user to inspect the document. Do not interpret lack of a reply as approval.

## Approval and application

Before applying anything, call `word_list_language_audits`. Its states are:

- `pending`: exact anchored text is unchanged and the Word Live red marker remains;
- `declined`: the exact text remains but the red marker was manually removed;
- `stale`: the bookmark disappeared or the anchored text changed.

Use `word_apply_language_fixes` with optional proposal numbers. The tool applies only selected `pending` items. It finalizes `declined` items by default, never recolours them, and leaves unselected red items pending.

Keep `trackChanges: true` unless the user opts out. The tool suppresses revision tracking while removing temporary red formatting, records only the textual replacements, verifies that Word created revisions, and restores the document's earlier Track Changes setting unless `leaveTrackChangesEnabled` is requested. All accepted replacements and audit cleanup belong to one native Undo record.

Do not force stale proposals. Re-read the text and create a fresh audit after the user decides how to handle them.

## Cancellation

Use `word_clear_language_audit` when the user wants to abandon the review. It does not change prose. It restores the original colour or highlighting only where the Word Live marker still exists, preserves manually unmarked text, and removes the audit's comments and internal metadata.
