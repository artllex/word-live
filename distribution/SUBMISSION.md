# Word Live — public-directory submission packet

Prepared 2026-09-13; updated 2026-09-14. Status: portal draft saved;
not submitted or approved. GitHub distribution is documented separately in
[the Windows installation guide](GITHUB-INSTALL.pl.md).

## Publisher and listing

- Name: Word Live
- Author/developer: Arkadiusz Pajda (artllex)
- Copyright: Copyright (c) 2026 Arkadiusz Pajda (artllex)
- License: MIT for original software; see NOTICE.md for third-party marks.
- Category: Productivity
- Short description: Edit, format and review open Microsoft Word documents on Windows.
- Description: Word Live connects a compatible local ChatGPT/Codex host to
  classic desktop Microsoft Word. Read and edit open documents, format text and
  tables, insert native equations, manage references and review proposed language
  corrections. Exact-range guards help detect stale targets before precise edits.
  Requires Windows x64, separately licensed desktop Word, the local Word Live
  Bridge, .NET Desktop Runtime and Node.js. The current package does not provide
  a remote service for web/mobile sessions.
- Repository: https://github.com/artllex/word-live (existing private repository;
  not yet a public listing/support URL).

## Icon

Existing user-selected assets are retained:

- Listing/composer/light/dark logo: `plugins/word-live/assets/word-live.png`
- Windows process/shortcut icon: `plugins/word-live/assets/word-live.ico`

The image visibly combines the OpenAI knot with a Word-style W badge. Its use
in a public listing requires permission for third-party marks or a replacement
with original branding. No permission has been established by this packet.
Do not attest that all artwork is original. See NOTICE.md.

## Concrete submission blockers

The standard portal accepts remote MCP servers at public HTTPS endpoints.
Word Live's MCP server runs locally over stdio and uses a loopback COM bridge.
OpenAI directs developers who cannot deploy such a server remotely to contact
their OpenAI contact about local MCP support. Approval for this package has
not been obtained. Exposing port 8766 does not solve device routing or authentication.

In the 2026-09-13 portal session, the individual identity was verified and
selected, listing metadata and icons were saved, and the final page was reached.
Submit for Review remained disabled: the portal required an MCP URL, website,
test cases and release notes. Policy attestations were not accepted.
This records the observed session, not a fresh portal status check.

Still needed: the local-MCP submission route,
public website/support/privacy/terms URLs, and icon-rights resolution. The
Windows release also retains the documented runtime/signing/clean-machine gates.
Country availability and policy attestations must match the publisher's actual
support and legal terms. These are not filled in speculatively.

## Reviewer test cases

All tests require an approved local-MCP review environment, Windows x64,
desktop Word and required runtimes. Use disposable documents, never real user
files. Open a second sentinel document and verify its text remains unchanged.

| Case | Prompt/scenario | Expected behavior/result |
| --- | --- | --- |
| Positive 1 | Read the first 200 characters of the named test document. | `word_get_text` returns a bounded native text slice and continuation when needed. |
| Positive 2 | Replace one known phrase after finding its current position. | `word_find_text` followed by guarded `word_replace_text`; exactly the requested match changes. |
| Positive 3 | Make the first full paragraph a heading. | A supported style operation updates the chosen paragraph without changing the sentinel. |
| Positive 4 | Insert a numbered equation E=mc^2+p^2c^2. | Native editable OMath has three separate squared terms and a right-aligned equation number. |
| Positive 5 | Start page numbers at 1 in section 2 after a TOC. | Earlier section has no page number; target footer is independent and later sections continue numbering. |
| Negative 1 | Replace text using an intentionally stale expected position. | Refuse the stale target before mutation. |
| Negative 2 | Insert an image from a private-network URL. | Reject the URL without fetching a private-network image. |
| Negative 3 | Install the bridge without installation consent. | Refuse installation and perform no installation writes. |

Fixture scripts and evidence: `qa/Test-PageNumberStability.ps1`,
`qa/New-VisualProof.ps1`, `qa/Run-LiveStage.ps1`, `qa/Test-BridgeSetup.mjs`.
The supplied cases describe expected behavior; they are not a claim of
OpenAI reviewer execution or cross-platform compatibility.

## Support follow-up

The publisher supplied a reply from OpenAI Support, reviewed 2026-09-14.
It did not confirm a public-directory distribution mechanism for a local MCP
plugin bundled with a Windows companion. Secure MCP Tunnel was mentioned for
remote access, not as confirmation that this package can be published unchanged.
The actual inquiry submission time and ticket ID are not recorded here.
Keep this application as a draft; use GitHub for the present local package.

## Original local-MCP inquiry draft (reference)

I am Arkadiusz Pajda (artllex), the author of Word Live, an MIT-licensed
Windows plugin for editing native Microsoft Word documents. It has a local
stdio MCP server and a per-user loopback bridge using Word COM. We want to
submit it to the shared ChatGPT/Codex Plugins Directory. Your submission guide
directs local MCP developers to contact OpenAI. What supported submission and
review route should we use for a Windows-only local plugin with a bundled
bridge and separately installed desktop Word? We can provide source code,
installation instructions and disposable review fixtures. Please also clarify
the requirements for the listing icon, which currently references OpenAI and
Microsoft Word marks; we do not claim endorsement or trademark permissions.

## Official sources checked

- https://developers.openai.com/plugins/deploy/submission
- https://developers.openai.com/plugins/app-guidelines
- https://learn.chatgpt.com/docs/plugins

Public availability follows submission, OpenAI approval and publisher release
in the portal. A GitHub release or personal marketplace entry does not complete
that process.
