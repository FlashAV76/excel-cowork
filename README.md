# Excel Cowork

**English** | [简体中文](README.zh-CN.md)

Turn plain-language instructions into real Excel changes — inside Excel, on your own machine.

Excel Cowork is an open-source VSTO add-in that gives Excel a chat sidebar. It connects your **own** AI CLI (opencode, Claude Code, or Codex) to the live workbook through a local [MCP](https://modelcontextprotocol.io) server, so the model can read cells, write values, restyle ranges, and visually verify its own work — without uploading your spreadsheet anywhere.

> Sponsored by **[www.flashavconverter.com](https://www.flashavconverter.com)**.

---

## Highlights

- **Natural-language editing** — "highlight rows where sales dropped more than 20%", "turn D3:K21 into a clean bordered table". The assistant figures out the cells and does it.
- **See before you trust** — every turn can capture a range image before and after the edit, and the model is instructed to visually verify its own result.
- **Bring your own backend** — opencode, Claude Code, or Codex CLI, switchable from the panel. No API keys are stored by the add-in.
- **Image reference** — paste a screenshot or mock-up into the chat and ask the assistant to match the sheet to it.
- **Rich, readable chat** — Markdown answers, collapsible reasoning, live tool/todo status, and a status bar showing what the agent is doing.
- **Undo** — step back through the add-in's own snapshot stack.
- **Local by design** — the workbook never leaves your machine; all model traffic goes through the CLI you already use.

## How it works

```
┌───────────────────────────────────────────────────────────────┐
│ Excel (64-bit)                                                │
│                                                               │
│  ┌──────────────────────────┐   ┌──────────────────────────┐   │
│  │ Chat task pane           │   │ MCP server               │   │
│  │ WPF + WebView2           │   │ HttpListener             │   │
│  │                          │   │ localhost:52000/mcp      │   │
│  │ Orchestrator ────────────┼──▶│ read/write/format/image  │   │
│  └───────────┬──────────────┘   └────────────▲─────────────┘   │
└──────────────┼──────────────── ──────────────┼─────────────────┘
               │ drives the CLI                │ stdio → HTTP
               ▼                               │
      opencode / Claude Code / Codex  ─────────┘
                  (your machine, your account)
```

1. The add-in starts an MCP server on `localhost` and registers it as `excel-ai` in your CLI's config.
2. A prompt is sent to the selected CLI (opencode `serve` REST/SSE, Claude `--print` stream-json, Codex `app-server`).
3. The CLI's model calls the Excel MCP tools to inspect and modify the live sheet.
4. The add-in streams the agent's reasoning, tool calls and results into the chat pane.
5. Before/after images let you confirm the change; anything wrong is one **Undo** away.

## Requirements

| | |
|---|---|
| OS | Windows 10 / 11 (64-bit) |
| Office | Microsoft Excel 2016 or later (64-bit) |
| Runtime | .NET Framework 4.8 |
| Browser | WebView2 Runtime (the installer downloads it if missing) |
| AI backend | [opencode](https://opencode.ai), [Claude Code](https://claude.com/claude-code), or [Codex CLI](https://github.com/openai/codex) — installed and logged in |

## Install

### Option A — installer

```powershell
# Build output is produced by install/install_script.iss (Inno Setup)
start install\Output\ExcelAiAddin-1.0.0-setup.exe
```

The installer copies the add-in to `Program Files`, registers it with Excel, and makes sure the WebView2 Runtime is present. Restart Excel afterwards.

### Option B — from source

```powershell
git clone <this-repo>
cd ExcelAddin

# Build the VSTO add-in and the stdio→HTTP proxy
msbuild ExcelAiAddin\ExcelAiAddin.csproj /t:Rebuild /p:Configuration=Release
msbuild mcp-proxy\mcp-proxy.csproj     /t:Rebuild /p:Configuration=Release

# Register the add-in for Excel (writes the per-user Addins key)
powershell -ExecutionPolicy Bypass -File register-addin.ps1
```

Restart Excel, then open the **Excel Cowork** ribbon tab → **Cowork**.

## Quick start

1. Install and log in to one AI CLI (e.g. `npm i -g opencode-ai` then `opencode auth login`).
2. Open Excel → **Excel Cowork** tab → **Cowork**. The pane shows the detected backends in the **AI** selector.
3. If the backend reports the MCP server is not registered, click **Register MCP** (this writes `excel-ai` into that CLI's config).
4. Select a range, type your request, press **Send**. Paste a screenshot into the input box if you want the sheet to match an image.
5. Review the before/after images in the chat. Use **Undo** if the result is not what you wanted.

## MCP tools exposed to the model

| Tool | Description |
|---|---|
| `read_range` | Read cell values from the live sheet |
| `write_range` | Write values into the live sheet |
| `get_formats` | Read formatting (font, fill, borders, alignment, number format… ) |
| `apply_format` | Apply formatting to a range |
| `get_formulas` | Read formulas |
| `execute_actions` | Apply many operations in one batch |
| `get_range_image` | Render a range as PNG (base64 + file path) for visual checks |
| `undo` | Revert the last add-in modification |

All tools operate on the **in-memory** workbook through the Excel COM object model. The add-in never edits `.xlsx` files on disk.

## Configuration

| What | Where |
|---|---|
| MCP port | `ExcelAiAddin/app.config` → `McpPort` (default `52000`) |
| Discovery file | `%APPDATA%\ExcelAiAddin\mcp-config.json` |
| Logs | `%LOCALAPPDATA%\ExcelAiAddin\logs\log-YYYY-MM-DD.txt` |
| opencode config | `%USERPROFILE%\.config\opencode\opencode.jsonc` |
| Claude Code config | `%USERPROFILE%\.claude.json` |
| Codex config | `%USERPROFILE%\.codex\config.toml` |

Backend, model, and per-backend model choices are remembered per CLI by the add-in.

## Build

Prerequisites: Visual Studio 2022 with **Office/SharePoint development** workload (VSTO), .NET Framework 4.8 targeting pack.

```powershell
msbuild ExcelAiAddin\ExcelAiAddin.csproj /t:Rebuild /p:Configuration=Release
msbuild mcp-proxy\mcp-proxy.csproj     /t:Rebuild /p:Configuration=Release

# Optional: installer (Inno Setup 6)
iscc install\install_script.iss
```

## Project structure

```
ExcelAddin/
├── ExcelAiAddin/            # VSTO add-in (the product)
│   ├── ThisAddin.cs         # startup, task pane lifecycle, MCP server host
│   ├── Ribbon.cs/.xml       # ribbon tab + toggle button
│   ├── Mcp/                 # JSON-RPC MCP server over HTTP
│   ├── Interop/             # Excel reader/writer, selection tracker, undo
│   ├── Orchestrator/        # CLI backends (opencode / claude / codex)
│   ├── TaskPane/            # WPF chat pane, WebView2 host, dialogs
│   ├── Config/              # CLI discovery + config registration
│   └── Utils/               # logging, clipboard, STA helpers
├── mcp-proxy/               # stdio → HTTP bridge so CLIs can reach the add-in
├── excel-ai-mcp.cmd/.ps1    # script fallback for the proxy
└── install/                 # Inno Setup installer
```

## Troubleshooting

| Symptom | Fix |
|---|---|
| **Register MCP** button does nothing / Send stays disabled | The CLI must be on `PATH` or in a standard install location; check `%LOCALAPPDATA%\ExcelAiAddin\logs`. |
| `MCP Server port 52000 occupied` | Another Excel instance or a stale process holds the port. Close Excel, kill leftover `opencode` processes, or change `McpPort`. |
| Agent replies but never sees the sheet | The CLI config must contain `excel-ai`. Hit **Register MCP** again, then restart Excel. |
| Changed the working directory, now nothing arrives | The MCP server binds its CWD at startup — **restart Excel** after changing it. |
| `WebView2RuntimeNotFoundException` (0x80040C01) | Install the WebView2 Runtime, or drop a fixed-version runtime folder into `%LOCALAPPDATA%\ExcelAiAddin\WebView2Runtime`. |
| Ribbon tab missing after install | The VSTO Addins key was not written, or Excel's add-in is disabled — check `File → Options → Add-ins → Disabled Items`. |

## Contributing

Issues and pull requests are welcome. Please:

- keep the add-in thin — Excel logic in `Interop/`, transport in `Mcp/`, backend specifics in `Orchestrator/`;
- marshal every Excel COM call to the main STA thread;
- run a Release build before opening a PR and mention the backend(s) you tested.

## License

Released under the MIT License — see [LICENSE](LICENSE).

## Acknowledgements

- Sponsored by [FlashAV / www.flashavconverter.com](https://www.flashavconverter.com)
- Built on the [Model Context Protocol](https://modelcontextprotocol.io)
- Backends: [opencode](https://opencode.ai), [Claude Code](https://claude.com/claude-code), [Codex CLI](https://github.com/openai/codex)
