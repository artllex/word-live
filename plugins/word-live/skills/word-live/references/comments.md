# Native Word comments

## Routing

Use these instructions for review comments, comment threads, replies, resolving or reopening discussions, editing comment text, and deletion. These operations create and modify Word's native comment objects; they do not insert visible bracketed notes into the document body.

## Inspect before mutation

Use `word_list_comments` immediately before any edit. The result reports each main thread and optional replies with:

- one-based `comment` and `reply` selectors;
- current comment text, author, initials and date when Word exposes them;
- `done` state;
- native anchor range, page, selected text and nearby context;
- reply count.

Pass `scopeStart` as `expectedStart` and the returned `text` as `expectedText` when replying, editing or deleting. Pass `replyCount` as `expectedReplyCount` when adding a reply. A mismatch means the thread changed since inspection; list it again instead of retrying with stale selectors.

## Creating comments

Use `word_insert_comment` with the smallest meaningful anchor:

- `selection` for the user's current selection;
- `text` for a verified exact occurrence;
- `range` for fresh Word character positions;
- `paragraph` for a complete paragraph without its final paragraph mark;
- `position` for a point comment.

For `location: text`, first call `word_find_text`, then pass `occurrence`, `expectedStart` and `expectedCount`. Do not guess which repeated sentence the user meant.

Word uses the current reviewer identity for newly created comments and replies. Word Live does not forge or rewrite authorship or dates.

## Threads, editing and status

Use `word_add_comment_reply` to continue an existing thread. Use `word_update_comment` with `text` to replace the body of a main comment or one reply. Use `done: true` or `done: false` only on a main comment to resolve or reopen the thread. The visual presentation of resolved comments depends on the installed Word comment experience.

All mutations are grouped into one native Word undo record and verified before saving. If a guard or verification fails, do not fall back to document-text replacement or mouse automation.

## Deletion

`word_delete_comment` with a `reply` selector removes only that response. Without `reply`, it removes the selected main comment and all replies recursively. Inspect and report the reply count before deleting a full thread.
