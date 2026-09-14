# Distribution and public marketplace

## Current architecture

Word Live has two required parts: a local MCP plugin and a Windows bridge
that controls classic desktop Word through COM. Installing only the plugin
does not install the bridge or Word. Once installed, the bridge starts on
demand; there is no need to stop it after every tool call.

The plugin can install its bundled bridge on first use after explicit consent;
that is a local setup tool, not a public-directory installation hook.

The repository includes a per-user script installer. For broad Windows
distribution, plan a signed installer with dependency checks, a supported
.NET runtime, clear uninstall behavior and clean-machine validation.

## OpenAI public directory

Checked against official submission documentation on 2026-09-14:

- The ordinary MCP submission path requires a stable public HTTPS endpoint.
  For an MCP server that must remain local, the submission guide directs
  developers to contact OpenAI for local MCP support.
- Skills-only submissions are also documented. Removing MCP from Word Live
  would not by itself give a skill access to desktop Word on a user's machine.

No supported public-directory route for the present local-only package has
been confirmed. A remote service would be a separate architectural project
with user authentication, secure device pairing, consent and privacy review;
merely publishing the bridge's localhost port is not an acceptable solution.

## Decision following support feedback

The publisher shared an OpenAI Support reply (reviewed 2026-09-14): it does
not document a directory mechanism that bundles a Windows companion and
per-user local MCP configuration. It points to Secure MCP Tunnel for remote
access, but does not confirm directory approval or companion installation
for Word Live. This is not a rejection of local Codex usage.

Keep local MCP and the bridge. Do not add a tunnel, hosted endpoint or claim
ChatGPT Web compatibility solely to satisfy the form. Plan/account statements
in the support email concern the described ChatGPT developer-mode flow; they
are not a verified compatibility matrix for this local Codex package.

A CLI/script adapter could technically call the same local bridge without
MCP in a host allowed to execute local code. That would require implementation
and tests, would still require local permissions and Word, and would not
establish a public-directory distribution route. No such replacement is shipped.

## GitHub distribution

Use the [Windows installation guide](distribution/GITHUB-INSTALL.pl.md) for
download, checksum verification, installation, update, removal and acceptance
testing on a second PC. GitHub access/visibility is separate from OpenAI approval.
The existing release is a pre-release; a documentation update does not replace
its immutable ZIP. Publish a new versioned archive when making a new release.

Sources:

- https://learn.chatgpt.com/docs/plugins
- https://developers.openai.com/plugins/deploy/submission

Before submission, complete qa/PUBLIC-RELEASE-CHECKLIST.md, resolve branding,
publish accurate platform requirements, and prepare privacy/support details
and reviewer test cases. GitHub publication is not marketplace approval.

The prepared [submission packet](distribution/SUBMISSION.md) identifies
Arkadiusz Pajda (Artllex), 2026, and records the existing PNG/ICO assets,
local-MCP blocker and materials still required from the publisher.
