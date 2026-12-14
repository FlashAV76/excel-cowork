# Excel AI Addin — Design & Architecture

## Overview

VSTO-based Excel addin that uses MCP (Model Context Protocol) to integrate with external CLI tools (opencode, claude code, codex) for LLM-driven Excel analysis, format checking, and content processing.

## Status Summary (2026-06-09)

### Architecture
- Uses `opencode serve` mode (REST API + SSE) — NOT `opencode run`
- V1 `POST /session/{id}/prompt_async` for non-blocking prompt delivery (returns 204 immediately)
- Response text collected incrementally via SSE `message.part.updated` events
- Completion detected via `message.updated` with `role:"assistant"` + `finish` field (EXCEPT `"tool-calls"`)
- Permission interception via SSE `permission.asked` events + WPF overlay

### V1 Async Flow (confirmed working via Node.js test)
1. Create session: `POST /session` → sessionID
2. Subscribe SSE: `GET /api/event` → stream of V2 SSE events
3. Register per-session handler in `_sessionHandlers[sessionID]`
4. Send prompt: `POST /session/{id}/prompt_async` → `204 No Content`
5. Wait for completion: SSE `message.updated` with assistant role + finish != null AND finish != "tool-calls"
6. Collect text from: `message.part.updated` events (part.type=text, part.text)
7. Clean up: remove handler on completion/timeout/cancellation

### Fixed (2026-06-09)
1. **SSE event filtering by directory**: V2 SSE (`GET /api/event`) filters events by server CWD.
   Server CWD was hardcoded to `%USERPROFILE%` but session created at `WorkingDirectory`.
   Fix: server CWD = `WorkingDirectory` (if set), fallback to user profile; removed `?directory=` from session creation URL.
   (`CliOrchestrator.cs:146`, `CliOrchestrator.cs:357`)

2. **Premature completion on `finish: "tool-calls"`**: `message.updated` with `finish: "tool-calls"` is NOT final —
   the LLM is making tool calls and will continue. Caused handler to be removed before `permission.asked` events arrived.
   Fix: skip `finish == "tool-calls"` in `HandleMessageUpdated`; wait for `finish: "stop"` or `session.status: idle`.
   (`CliOrchestrator.cs:613-615`)

3. **Route sub-agent permissions through global callback**: opencode spawns sub-agents with different sessionIDs for
   multi-step prompts. `permission.asked` events from sub-sessions had no handler in `_sessionHandlers`.
   Fix: `DispatchSseEvent` now routes unknown-session permissions through a static `_globalPermissionCallback`
   (set via `OnPermissionPrompt` setter), showing the WPF overlay instead of silently dropping them.
   Falls back to "once" if no callback registered.
   (`CliOrchestrator.cs:44-55`, `CliOrchestrator.cs:326-370`)

### Open Issues (2026-06-09)
- `permission.asked` V2 event has `id` in `data.session.id` (nested inside `session` object)?
  Current auto-allow extracts `id` from top level of unwrapped `data` — needs V2 format verification.
- Session-level `deny` rules for `question`/`plan_enter`/`plan_exit` may conflict with auto-allow behavior.
- No UI progress display for tool call status (reasoning text, tool execution).
- Stale opencode processes may accumulate on port 52001 if Excel crashes without cleanup.

### Critical Context
- **V2 SSE delivers ALL global events** — including sessions created by other processes on the same server.
  The add-in must handle `permission.asked` for foreign sessions (auto-allow) or they hang forever.
- **`finish: "tool-calls"` ≠ completion** — it means "LLM is making tool calls, waiting for results, will continue."
  Only `finish: "stop"` (or `session.status: idle`) means the session is truly done.
- **Server CWD must match session directory** for V2 SSE to deliver session events. When WorkingDirectory changes,
  the server CWD is stale — user must restart Excel for the new directory to take effect.

## Architecture

```
opencode / claude code / codex (CLI tools as MCP Hosts)
        │
        │ MCP Protocol (HTTP localhost)
        ▼
┌─────────────────────────────────────┐
│ VSTO Addin (Excel.exe in-process)   │
│                                     │
│ ┌─────────────────────────────────┐ │
│ │ Excel MCP Server (HttpListener) │ │
│ │ Port: 52000 (configurable)      │ │
│ │                                 │ │
│ │ Tools:                          │ │
│ │ ├─ read_range    — read values  │ │
│ │ ├─ write_range   — write values │ │
│ │ ├─ get_formats   — get styles   │ │
│ │ ├─ apply_format  — apply styles │ │
│ │ ├─ get_formulas  — get formulas │ │
│ │ └─ execute_actions — batch ops  │ │
│ └─────────────────────────────────┘ │
│ ┌─────────────────────────────────┐ │
│ │ Orchestrator (thin routing)     │ │
│ │ - route request → CLI tool      │ │
│ │ - parse results → write to Excel│ │
│ └─────────────────────────────────┘ │
│ ┌─────────────────────────────────┐ │
│ │ WPF TaskPane                    │ │
│ │ - Chat interface                │ │
│ │ - Selection display             │ │
│ │ - Result view                   │ │
│ └─────────────────────────────────┘ │
└─────────────────────────────────────┘
```

## Tech Stack

- **VSTO Addin**: .NET Framework 4.8, C#, WPF
- **MCP Transport**: HTTP (localhost, HttpListener)
- **CLI Tools**: opencode, claude code, codex (as MCP Hosts)
- **No custom LLM layer** — all LLM calls handled by CLI tools

## Service Discovery

VSTO writes MCP Server address to `%APPDATA%\ExcelAiAddin\mcp-config.json`:
```json
{ "mcpServerUrl": "http://localhost:52000" }
```

## Data Flow

1. User selects range in Excel → TaskPane shows selection info
2. User enters prompt → Orchestrator chooses appropriate CLI tool
3. CLI tool connects to Excel MCP Server via HTTP
4. CLI's LLM calls `read_range` to get data, analyzes, returns results
5. Orchestrator displays results in TaskPane
6. User clicks Apply → MCP `execute_actions` applies changes

## Project Structure

```
ExcelAiAddin/
├── ThisAddin.cs             — Entry, MCP Server lifecycle
├── Ribbon.xml               — Ribbon menu
├── TaskPane/
│   ├── ChatPanel.xaml       — Chat UI
│   └── SelectionInfo.xaml   — Selection display
├── Mcp/
│   ├── ExcelMcpServer.cs    — MCP Server (HttpListener)
│   ├── ToolHandlers.cs      — tool/call dispatch
│   └── Protocol.cs          — JSON-RPC handling
├── Interop/
│   ├── ExcelReader.cs       — Read range values/formulas/styles
│   ├── ExcelWriter.cs       — Execute modifications
│   └── SelectionTracker.cs  — Track selection changes
├── Config/
│   ├── SettingsManager.cs   — Config management
│   └── BackendDiscovery.cs  — HTTP port management
└── Utils/
    └── LogManager.cs        — Logging
```

## Key Constraints

- All Excel COM calls must be marshaled to main STA thread via `Control.Invoke`
- MCP Server starts in `ThisAddIn_Startup`, stops in `ThisAddIn_Shutdown`
- Orchestrator is thin: CLI tool selection + arg construction + result parsing only
- No custom LLM orchestration layer — LLM managed entirely by CLI tools

## v0.1 MVP Scope

- Ribbon button + WPF TaskPane basic chat UI
- Excel MCP Server with core tools (read_range, write_range, get_formats, apply_format, get_formulas, execute_actions)
- Automatic selection tracking
- Manual configuration for opencode to connect to Excel MCP
- Apply button to execute LLM-suggested modifications

## Error Handling

- **Excel Interop**: Read failure returns empty, write failure collects errors
- **MCP Server**: Timeout retry, invalid params return error codes
- **CLI Tools**: Missing CLI prompts install command, timeout kills process
- **Config**: Invalid API Key prompts user to check settings
