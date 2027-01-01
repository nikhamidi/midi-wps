# midi-wps

Control WPS Office from Claude Code in natural language. This is an English adaptation of [wps-skills](https://github.com/lc2panda/wps-skills) by lc2panda, used under the MIT License.

It has two parts:

- **MCP server** (`wps-office-mcp`): the tools that read and change open WPS documents.
- **Skills** (`skills`): instructions that teach Claude when and how to use those tools.

On Windows the server controls WPS through PowerShell COM. On macOS and Linux a WPS add-in polls the server on `127.0.0.1:58891`.

## Requirements

- [WPS Office](https://www.wps.com/)
- Node.js 18 or later
- Claude Code, running on the same computer as WPS

## Install

Clone this repository, then run the installer from its root folder.

Windows:

```powershell
powershell -ExecutionPolicy Bypass -File scripts/auto-install.ps1
```

macOS:

```bash
chmod +x scripts/auto-install-mac.sh && ./scripts/auto-install-mac.sh
```

Linux: follow the manual steps in [INSTALL.md](INSTALL.md).

Restart Claude Code and WPS afterwards, then check the connection with `claude mcp list`.

## Tools

| App | Tools | What they cover |
|-----|-------|-----------------|
| Excel | 82 | Formulas, data, charts, pivot tables, sheets, formatting, workbooks, comments, image export |
| Word | 28 | Formatting, content, documents, headers and footers, comments, template filling |
| PPT | 112 | Slides, shapes, images, tables, design, animation, charts, 3D, image export |
| General | 9 | Save, connection check, text selection, format conversion |

The counts come from the original project.

## Changes from the original

- Everything translated to English: skills, documentation, installers, tool descriptions, messages and code comments.
- The Windows installer registers the server with `claude mcp add` and no longer edits `settings.json`.
- The Windows installer backs up existing `wps-*` skills to `~/.claude/skills-backup` instead of deleting them.

## Chinese text kept on purpose

- App name checks in `wps-claude-assistant/main.js`, which recognise the Chinese edition of WPS.
- Rules in `wps-office-mcp/src/tools/word/proofread.ts`. This tool only checks Chinese text.
- Full-width brackets and colons in template filling, which match Chinese templates.

WPS style names follow its display language, so use the name shown in your WPS, such as "Heading 1".

## License

MIT. Copyright (c) 2026 lc2panda. See [LICENSE](LICENSE).
