# Distribution and public marketplace

## Current architecture

Word Live has two required parts: a local MCP plugin and a Windows bridge
that controls classic desktop Word through COM. Installing only the plugin
does not install the bridge or Word. Once installed, the bridge starts on
demand; there is no need to stop it after every tool call.

The repository includes a per-user script installer. For broad Windows
distribution, plan a signed installer with dependency checks, a supported
.NET runtime, clear uninstall behavior and clean-machine validation.

## OpenAI public directory

Checked against official documentation on 2026-09-13:

- ChatGPT and Codex share a universal plugin directory. Desktop-only plugins
  require the desktop app; availability in the directory is not universal
  compatibility with web/mobile.
- The ordinary MCP submission path requires a stable public HTTPS endpoint.
  For an MCP server that must remain local, the submission guide directs
  developers to contact OpenAI for local MCP support.

Word Live therefore needs local-MCP distribution approval/support for its
present design. A remote service would be a separate architectural project
with user authentication, secure device pairing, consent and privacy review;
merely publishing the bridge's localhost port is not an acceptable solution.

Sources:

- https://learn.chatgpt.com/docs/plugins
- https://developers.openai.com/plugins/deploy/submission

Before submission, complete qa/PUBLIC-RELEASE-CHECKLIST.md, resolve branding,
publish accurate platform requirements, and prepare privacy/support details
and reviewer test cases. GitHub publication is not marketplace approval.

The prepared [submission packet](distribution/SUBMISSION.md) identifies
Arkadiusz Pajda (Artllex), 2026, and records the existing PNG/ICO assets,
local-MCP blocker and materials still required from the publisher.
