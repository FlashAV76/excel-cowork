# Excel Cowork

[English](README.md) | **简体中文**

用大白话指挥 Excel，改动直接落在你本机的表格里。

Excel Cowork 是一个开源 VSTO 插件，为 Excel 增加一个对话侧边栏。它把你**自己的** AI CLI（opencode、Claude Code 或 Codex）通过本地 [MCP](https://modelcontextprotocol.io) 服务器连接到当前工作簿，让模型读取单元格、写入数值、设置格式，并对自己改完的结果做视觉核对——你的表格始终不上传。

> 本项目由 **[www.flashavconverter.com](https://www.flashavconverter.com)** 赞助。

---

## 特色

- **自然语言改表** —— 输入「把销售下降超过 20% 的行标红」「把 D3:K21 做成干净的实线边框表格」，助手自己定位单元格并完成修改。
- **看得见才放心** —— 每轮对话可对区域截图，修改前后各一张；提示词要求模型改完自行视觉核对。
- **自带你自己的后端** —— opencode、Claude Code、Codex CLI，面板内随时切换；插件不保存任何 API Key。
- **贴图照做** —— 把截图或设计稿粘贴进对话框，让助手把表格改成一样的样式。
- **清晰可读的对话** —— Markdown 回答、可折叠的思考过程、实时的工具/任务进度，状态栏显示 agent 正在做什么。
- **撤销** —— 在插件自己的快照栈中一键回退。
- **本地优先** —— 工作簿不出本机，所有模型流量都走你已登录的 CLI。

## 工作原理

```
┌───────────────────────────────────────────────────────────────┐
│ Excel（64 位）                                                │
│                                                               │
│  ┌──────────────────────────┐   ┌──────────────────────────┐  │
│  │ 对话任务窗格             │   │ MCP 服务器               │  │
│  │ WPF + WebView2           │   │ HttpListener             │  │
│  │                          │   │ localhost:52000/mcp      │  │
│  │ 编排器 ──────────────────┼──▶│ 读写 / 格式 / 截图       │  │
│  └───────────┬──────────────┘   └────────────▲─────────────┘  │
└──────────────┼───────────────────────────────┼────────────────┘
               │ 驱动 CLI                      │ stdio → HTTP
               ▼                               │
      opencode / Claude Code / Codex  ─────────┘
              （你自己的机器、你自己的账号）
```

1. 插件在 `localhost` 启动 MCP 服务器，并以 `excel-ai` 的名字写进你所选 CLI 的配置。
2. 提示词被发给所选 CLI（opencode `serve` 的 REST/SSE、Claude `--print` 的 stream-json、Codex `app-server`）。
3. CLI 中的模型调用 Excel MCP 工具，读取并修改活动表格。
4. 插件把 agent 的思考过程、工具调用与结果实时流式显示在对话面板。
5. 前后对比图帮你确认效果，不满意随时 **撤销**。

## 环境要求

| | |
|---|---|
| 操作系统 | Windows 10 / 11（64 位）|
| Office | Microsoft Excel 2016 或更高（64 位）|
| 运行时 | .NET Framework 4.8 |
| 浏览器组件 | WebView2 Runtime（安装程序会在缺失时自动下载）|
| AI 后端 | [opencode](https://opencode.ai)、[Claude Code](https://claude.com/claude-code) 或 [Codex CLI](https://github.com/openai/codex)——已安装并已登录 |

## 安装

### 方式一 —— 安装包

```powershell
# 由 install/install_script.iss（Inno Setup）生成
start install\Output\ExcelAiAddin-1.0.0-setup.exe
```

安装程序会把插件复制到 `Program Files`、注册到 Excel，并在需要时安装 WebView2 Runtime。完成后请重启 Excel。

### 方式二 —— 从源码编译

```powershell
git clone <本仓库地址>
cd ExcelAddin

# 编译 VSTO 插件与 stdio→HTTP 代理
msbuild ExcelAiAddin\ExcelAiAddin.csproj /t:Rebuild /p:Configuration=Release
msbuild mcp-proxy\mcp-proxy.csproj     /t:Rebuild /p:Configuration=Release

# 为 Excel 注册插件（写入当前用户的 Addins 键）
powershell -ExecutionPolicy Bypass -File register-addin.ps1
```

重启 Excel，打开 **Excel Cowork** 选项卡 → **Cowork**。

## 快速上手

1. 安装并登录任一 AI CLI（例如 `npm i -g opencode-ai`，然后 `opencode auth login`）。
2. 打开 Excel → **Excel Cowork** 选项卡 → **Cowork**，面板顶部的 **AI** 下拉框会列出检测到的后端。
3. 若提示 MCP 服务器未注册，点击 **Register MCP**（把 `excel-ai` 写入该 CLI 的配置文件）。
4. 选中一个区域，输入需求，点击 **Send**；想让表格匹配某张图，直接把截图粘贴到输入框。
5. 在对话里查看前后对比图，不满意点 **撤销**。

## 暴露给模型的 MCP 工具

| 工具 | 说明 |
|---|---|
| `read_range` | 读取活动表格的单元格数值 |
| `write_range` | 向活动表格写入数值 |
| `get_formats` | 读取格式（字体、填充、边框、对齐、数字格式等）|
| `apply_format` | 对区域应用格式 |
| `get_formulas` | 读取公式 |
| `execute_actions` | 一次批量执行多项操作 |
| `get_range_image` | 将区域渲染为 PNG（base64 + 文件路径），用于视觉核对 |
| `undo` | 撤销插件最近一次修改 |

所有工具都通过 Excel COM 对象模型操作**内存中**的工作簿；插件不会去改磁盘上的 `.xlsx` 文件。

## 配置

| 项目 | 位置 |
|---|---|
| MCP 端口 | `ExcelAiAddin/app.config` → `McpPort`（默认 `52000`）|
| 服务发现文件 | `%APPDATA%\ExcelAiAddin\mcp-config.json` |
| 日志 | `%LOCALAPPDATA%\ExcelAiAddin\logs\log-YYYY-MM-DD.txt` |
| opencode 配置 | `%USERPROFILE%\.config\opencode\opencode.jsonc` |
| Claude Code 配置 | `%USERPROFILE%\.claude.json` |
| Codex 配置 | `%USERPROFILE%\.codex\config.toml` |

后端、模型以及每个后端上次选用的模型，都由插件按 CLI 分别记住。

## 编译

前置条件：Visual Studio 2022，安装 **Office/SharePoint 开发**工作负载（VSTO）与 .NET Framework 4.8 Targeting Pack。

```powershell
msbuild ExcelAiAddin\ExcelAiAddin.csproj /t:Rebuild /p:Configuration=Release
msbuild mcp-proxy\mcp-proxy.csproj     /t:Rebuild /p:Configuration=Release

# 可选：生成安装包（Inno Setup 6）
iscc install\install_script.iss
```

## 目录结构

```
ExcelAddin/
├── ExcelAiAddin/            # VSTO 插件（主程序）
│   ├── ThisAddin.cs         # 启动、任务窗格生命周期、MCP 服务器宿主
│   ├── Ribbon.cs/.xml       # 功能区选项卡与开关按钮
│   ├── Mcp/                 # 基于 HTTP 的 JSON-RPC MCP 服务器
│   ├── Interop/             # Excel 读写、选区跟踪、撤销
│   ├── Orchestrator/        # CLI 后端（opencode / claude / codex）
│   ├── TaskPane/            # WPF 对话面板、WebView2 宿主、对话框
│   ├── Config/              # CLI 探测与配置写入
│   └── Utils/               # 日志、剪贴板、STA 辅助
├── mcp-proxy/               # stdio → HTTP 桥接，让 CLI 能访问插件
├── excel-ai-mcp.cmd/.ps1    # 代理的脚本备用实现
└── install/                 # Inno Setup 安装脚本
```

## 常见问题

| 现象 | 处理 |
|---|---|
| **Register MCP** 无反应 / Send 一直不可点 | CLI 需在 `PATH` 或标准安装路径中；查看 `%LOCALAPPDATA%\ExcelAiAddin\logs`。|
| 提示 `MCP Server port 52000 occupied` | 另一个 Excel 实例或残留进程占用了端口。关闭 Excel、结束残留的 `opencode` 进程，或修改 `McpPort`。|
| agent 有回复但读不到表格 | 该 CLI 配置里缺少 `excel-ai`。重新点 **Register MCP**，再重启 Excel。|
| 改了工作目录后就没反应 | MCP 服务器在启动时绑定工作目录，**改完请重启 Excel**。|
| `WebView2RuntimeNotFoundException`（0x80040C01）| 安装 WebView2 Runtime，或把固定版本运行时文件夹放到 `%LOCALAPPDATA%\ExcelAiAddin\WebView2Runtime`。|
| 安装后看不到功能区选项卡 | VSTO Addins 注册键未写入，或插件被 Excel 禁用——检查 `文件 → 选项 → 加载项 → 禁用项目`。|

## 参与贡献

欢迎提 Issue 和 Pull Request。请遵循：

- 保持插件「薄」——Excel 逻辑放在 `Interop/`，传输层放在 `Mcp/`，后端差异放在 `Orchestrator/`；
- 所有 Excel COM 调用必须封送到主 STA 线程；
- 提 PR 前先跑一次 Release 编译，并说明你在哪些后端上验证过。

## 许可证

基于 MIT 许可证开源，详见 [LICENSE](LICENSE)。

## 致谢

- 本项目由 [FlashAV / www.flashavconverter.com](https://www.flashavconverter.com) 赞助
- 基于 [Model Context Protocol](https://modelcontextprotocol.io) 构建
- 支持的后端：[opencode](https://opencode.ai)、[Claude Code](https://claude.com/claude-code)、[Codex CLI](https://github.com/openai/codex)
