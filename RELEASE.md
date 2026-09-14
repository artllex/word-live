# Word Live 0.1.0 — batch editing and visual QA pre-release

This is a development release candidate, not a signed or certified public
release. This pre-release is for testing in the existing private repository.
General-public distribution remains gated by the public-release checklist.

## Included

- Guarded text, font and paragraph/style batches (up to 100 targets), with
  preflight checks, one Undo/save and target-scoped verification.
- Bounded text reads and paginated object/audit results; compact edit responses
  preserve verification and warnings. Tool count remains 69.
- Bounded transport queues, timing diagnostics, deterministic compilation and
  no automatic replay of dispatched Word mutations.
- Visual-regression fixes: native footnote anchors after fields/TOCs, correct
  adjacent LaTeX superscripts and numbered equations constrained to column width.
- Stabilized page numbering after TOC/section changes using pre-pagination,
  active header/footer variants and verified idempotent link assignment.
- A four-page native Word visual specimen, rendered and inspected page by page.
  See qa/VISUAL-REVIEW.md for evidence, scope and known limitations.

- First-use installation from the plugin through `word_manage_bridge install`
  with explicit `consent: true`, independent of the bridge HTTP port.
- Local dependency diagnostics: missing Word or .NET does not prevent copying
  the bridge, but live editing still requires both.
- Verified staged copying, installation locking, token preservation and
  refusal to overwrite a different existing bridge.
- Fresh-install and missing-dependency regression coverage.

- Local MCP plugin and skill instructions for Windows desktop Word.
- 69 MCP tools, including document editing, native equations and numbering,
  academic formatting, images, charts, comments and language review.
- Background bridge with on-demand startup and graceful stop/replacement.
- Native .NET lifecycle control without PowerShell in the MCP start/stop path.
- Per-user Windows installation scripts, bridge binary, MIT license and QA suite.

## Installation and requirements

For the maintained step-by-step guide, see
[GitHub installation on another Windows PC](distribution/GITHUB-INSTALL.pl.md).
Documentation added after a release is not automatically present in that release's ZIP.

Extract the complete Windows archive and follow INSTALL.md. The included
"Install Word Live.cmd" is a script-based installer, not a signed EXE/MSI.
For a fresh installation after adding the local plugin, ask Word Live to
diagnose and install its bundled bridge. This path does not invoke PowerShell,
download dependencies or require administrator rights.
Keep the extracted repository available for local marketplace registration.
Requires Windows x64, classic desktop Microsoft Word, .NET 6 Desktop Runtime
x64 and a compatible local Codex environment with Node.js. Word web/mobile
and macOS are not supported by this bridge. Do not expose port 8766 publicly.

## Open release gates

- Move from the legacy .NET 6 target to a supported runtime.
- Sign the final binaries/installer and test with current antivirus protection.
  A previous Avast behavioral alert was reported; removing the PowerShell
  lifecycle command does not prove that every alert is a false positive.
- Verify clean-machine install, update and uninstall and complete the QA matrix.
- Resolve third-party logo/branding rights (see NOTICE.md).
- Obtain marketplace review/local-MCP support; uploading this repository alone
  does not make the plugin available to everyone.

See qa/PUBLIC-RELEASE-CHECKLIST.md for the complete acceptance gates.
No exceptions for general-public distribution are assumed accepted.
