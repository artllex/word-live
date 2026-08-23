# Word Live

Word Live is a local Codex plugin for reading, editing, formatting and structuring documents that are currently open in the classic Microsoft Word desktop application on Windows.

It uses a small local bridge instead of mouse automation, so edits can target an open document by filename without closing or reloading it.

## Capabilities

- read and replace document text or the current selection;
- apply character, paragraph, style and academic-document formatting;
- inspect physical pages and sections;
- insert page and section breaks;
- create and update native tables of contents, page numbers and footnotes;
- create, edit and format native Word tables;
- insert syntax-coloured Python code;
- audit Polish academic nonbreaking-space issues without modifying the document;
- detect only one-letter words that Word actually places at the ends of visual lines, with physical page and line numbers.

The general typography audit reports one-letter words, configured conjunctions, titles and references, dates, numbers with units, years, initials and personal ordinals. A separate layout-aware audit repaginates Word and checks which standalone one-letter words really end visual lines. Both can inspect notes, headers and footers while protecting fields, generated tables of contents, links, equations, code-like paragraphs and technical text. Word Live intentionally provides no automatic repair command for these findings.

## Requirements

- Windows;
- classic Microsoft Word desktop application;
- Codex desktop;
- .NET 6 Desktop Runtime;
- Node.js supplied by Codex or available in `PATH`.

Building the bridge from source additionally requires the Roslyn compiler from Visual Studio 2022 Build Tools and the .NET 6 reference packs.

## Install

1. Clone or download this repository.
2. Run `Install Word Live.cmd`.
3. On the Word Live plugin page opened in Codex, choose **Install**, **Update** or **Reinstall**.
4. Start a new Codex task so the updated tools are discovered.

The installer copies the bridge to `%LOCALAPPDATA%\WordLive\app`, adds a Start-menu shortcut and starts the bridge in the current desktop session. See [INSTALL.md](INSTALL.md) for detailed usage and troubleshooting.

## Build and test

From PowerShell:

```powershell
./plugins/word-live/scripts/build-bridge.ps1
dotnet ./plugins/word-live/bridge/publish/WordLiveBridge.dll --self-test
node --check ./plugins/word-live/mcp/server.mjs
```

The repository intentionally keeps the small `bridge/publish` runtime used by the turnkey installer. Intermediate `bin`, `obj` and local SDK directories are ignored.

## Repository layout

- `.agents/plugins/marketplace.json` — local Codex marketplace entry;
- `plugins/word-live/.codex-plugin/plugin.json` — plugin manifest;
- `plugins/word-live/bridge` — C# Word bridge;
- `plugins/word-live/mcp` — MCP server exposed to Codex;
- `plugins/word-live/skills` — Word Live operating instructions;
- `plugins/word-live/scripts` — build, install, test and uninstall scripts.

The bridge listens only on `127.0.0.1:8766` and authenticates requests using a random token stored outside the repository in the current Windows profile.
