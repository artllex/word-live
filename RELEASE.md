# Word Live 0.1.0 — draft release

This is a development release candidate, not a signed or certified public
release. The release remains a GitHub draft until the public-release checklist
is completed or the project owner explicitly accepts documented exceptions.

## Included

- Local MCP plugin and skill instructions for Windows desktop Word.
- 69 MCP tools, including document editing, native equations and numbering,
  academic formatting, images, charts, comments and language review.
- Background bridge with on-demand startup and graceful stop/replacement.
- Native .NET lifecycle control without PowerShell in the MCP start/stop path.
- Per-user Windows installation scripts, bridge binary, MIT license and QA suite.

## Installation and requirements

Extract the complete Windows archive and follow INSTALL.md. The included
"Install Word Live.cmd" is a script-based installer, not a signed EXE/MSI.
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
No exceptions are assumed accepted by this draft.
