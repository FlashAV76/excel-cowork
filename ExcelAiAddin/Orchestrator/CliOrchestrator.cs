using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Sockets;
using System.Net.WebSockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using ExcelAiAddin.Config;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Orchestrator
{
    public class ProgressInfo
    {
        public string Type { get; set; } // "text", "thinking", "status", "diff", "error", "tool", "permission"
        public string Text { get; set; }
        public string Details { get; set; }   // Expandable detail text (tool input/output)
        public bool IsExpandable { get; set; }
        public string PartId { get; set; }    // opencode part id (keys thinking blocks / text bubbles)
    }

    public class QuestionOptionInfo
    {
        public string Label { get; set; }
        public string Description { get; set; }
    }

    public class QuestionInfo
    {
        public string Id { get; set; }
        public string Header { get; set; }
        public string Question { get; set; }
        public bool Multiple { get; set; }
        public bool Custom { get; set; }
        public List<QuestionOptionInfo> Options { get; set; }
    }

    public class CliOrchestrator : IDisposable
    {
        private static readonly string _interactionLogDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ExcelAiAddin", "logs");
        private static readonly string _userProfile =
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        private static readonly object _logLock = new object();
        private static readonly JavaScriptSerializer _json = new JavaScriptSerializer();

        // Server (shared across all CliOrchestrator instances)
        private static Process _serverProcess;
        private static int _serverPort;
        private static string _serverBackend;
        private static readonly object _serverLock = new object();
        private static HttpClient _httpClient;

        // SSE (dedicated client to avoid interference with API calls)
        private static Stream _sseStream;
        private static StreamReader _sseReader;
        private static CancellationTokenSource _sseCts;
        private static Task _sseTask;
        private static HttpClient _sseHttpClient;

        // Session event routing
        private static readonly ConcurrentDictionary<string, Action<SseEvent>> _sessionHandlers
            = new ConcurrentDictionary<string, Action<SseEvent>>();
        private static Func<string, Task<string>> _globalPermissionCallback;
        private static Func<List<QuestionInfo>, Task<List<List<string>>>> _globalQuestionCallback;
        private static Action<ProgressInfo> _globalProgressCallback;

        // Codex app-server (shared across instances)
        private static ClientWebSocket _codexWs;
        private static string _codexThreadId;
        private static int _nextJsonRpcId = 1;

        // Public interface
        public string CliPath { get; set; }
        public string WorkingDirectory { get; set; }
        public string SelectionContext { get; set; }
        public string Backend { get; set; } = "opencode"; // "opencode" or "codex" or "claude"
        public string ModelProvider { get; set; }
        public string ModelID { get; set; }

        public Action<ProgressInfo> OnProgress
        {
            get => _onProgress;
            set
            {
                _onProgress = value;
                _globalProgressCallback = value;
            }
        }
        private Action<ProgressInfo> _onProgress;

        private Func<string, Task<string>> _onPermissionPrompt;
        public Func<string, Task<string>> OnPermissionPrompt
        {
            get => _onPermissionPrompt;
            set
            {
                _onPermissionPrompt = value;
                _globalPermissionCallback = value;
            }
        }

        // Invoked when opencode's "question" tool or codex's
        // item/tool/requestUserInput asks the user a question. The handler shows
        // the question to the user and returns one answer list per question (each
        // a list of selected option labels / free-text), or null to reject.
        private Func<List<QuestionInfo>, Task<List<List<string>>>> _onQuestionPrompt;
        public Func<List<QuestionInfo>, Task<List<List<string>>>> OnQuestionPrompt
        {
            get => _onQuestionPrompt;
            set
            {
                _onQuestionPrompt = value;
                _globalQuestionCallback = value;
            }
        }

        public string SystemInstruction { get; set; }
        public CancellationTokenSource Cancellation { get; private set; }

        public static string DefaultInstruction { get; set; } =
            "You have access to the excel-ai MCP server with these tools:\n"
            + "- read_range - read cell values from the live Excel sheet\n"
            + "- write_range - write values to the live Excel sheet\n"
            + "- get_formats - get cell formatting from the live Excel sheet\n"
            + "- apply_format - apply formatting (font, color, size, alignment, border, etc.) to the live Excel sheet\n"
            + "- get_formulas - read formulas from the live Excel sheet\n"
            + "- execute_actions - batch multiple operations\n"
            + "- get_range_image - render a range as a PNG image (returns base64 image + file path)\n"
            + "- undo - undo the last Excel modification\n\n"
            + "CRITICAL WORKFLOW:\n"
            + "1. If a selection range is provided, FIRST call get_range_image to see the visual state of the range.\n"
            + "2. Analyze the image to understand data layout, formatting, and content.\n"
            + "3. Use read_range / get_formats to get actual cell values and formatting details.\n"
            + "4. Use apply_format / write_range / execute_actions to make changes.\n"
            + "5. After modifications, call get_range_image AGAIN to visually verify the result.\n"
            + "6. If the result doesn't match the request, adjust parameters and retry.\n"
            + "7. Only report success after visual confirmation.\n"
            + "8. If NO selection range is provided, skip get_range_image and proceed directly.\n\n"
            + "Do NOT use the officecli skill. Do NOT modify .xlsx files on disk. Only use the excel-ai MCP tools.";

        private string BaseUrl => $"http://127.0.0.1:{_serverPort}";

        // ===================== SSE Event Types =====================
        private class SseEvent
        {
            public string Type { get; set; }
            public Dictionary<string, object> Data { get; set; }
        }

        public CliOrchestrator()
        {
            CliPath = FindOpenCode();
        }

        private static string FindOpenCode()
        {
            var npmDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "npm");
            var exePath = Path.Combine(npmDir, "node_modules", "opencode-ai", "bin", "opencode.exe");
            if (File.Exists(exePath)) return exePath;

            var cmdPath = Path.Combine(npmDir, "opencode.cmd");
            if (File.Exists(cmdPath)) return cmdPath;

            foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';'))
            {
                try
                {
                    var test = Path.Combine(dir.Trim(), "opencode.exe");
                    if (File.Exists(test)) return test;
                    test = Path.Combine(dir.Trim(), "opencode.cmd");
                    if (File.Exists(test)) return test;
                }
                catch { }
            }
            return "opencode";
        }

        // ===================== Model List Loading =====================
        public List<ModelInfo> LoadOpenCodeModels()
        {
            var result = new List<ModelInfo>();
            try
            {
                EnsureServerRunning();
                if (_httpClient == null) return result;

                var resp = _httpClient.GetAsync("/config/providers").GetAwaiter().GetResult();
                resp.EnsureSuccessStatusCode();
                var body = resp.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                LogManager.Info($"[CliOrchestrator] /config/providers -> {body.Length} chars");

                var parsed = _json.Deserialize<Dictionary<string, object>>(body);
                if (parsed != null && parsed.TryGetValue("providers", out var provsObj)
                    && provsObj is IEnumerable providers)
                {
                    foreach (var p in providers)
                    {
                        if (!(p is Dictionary<string, object> prov)) continue;
                        var providerId = ExtractValue(prov, "id");
                        if (string.IsNullOrEmpty(providerId)) continue;
                        if (prov.TryGetValue("models", out var modelsObj)
                            && modelsObj is Dictionary<string, object> models)
                        {
                            foreach (var kv in models)
                            {
                                var modelName = kv.Value is Dictionary<string, object> m
                                    && m.TryGetValue("name", out var nm) && nm != null
                                    ? nm.ToString() : kv.Key;
                                result.Add(new ModelInfo
                                {
                                    Provider = providerId,
                                    ModelId = kv.Key,
                                    Name = modelName
                                });
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[CliOrchestrator] LoadOpenCodeModels failed", ex);
            }
            return result;
        }

        public List<ModelInfo> LoadCodexModels()
        {
            var result = new List<ModelInfo>();
            try
            {
                var codexHome = Path.Combine(_userProfile, ".codex");
                var catalogPath = Path.Combine(codexHome, "models_cache.json");

                var configPath = Path.Combine(codexHome, "config.toml");
                if (File.Exists(configPath))
                {
                    foreach (var rawLine in File.ReadAllLines(configPath))
                    {
                        var line = rawLine.Trim();
                        if (line.StartsWith("model_catalog_json"))
                        {
                            var val = line.Substring(line.IndexOf('=') + 1).Trim()
                                .Trim('"').Trim('\'');
                            if (!string.IsNullOrEmpty(val))
                                catalogPath = (val.StartsWith("\\") || (val.Length > 1 && val[1] == ':'))
                                    ? val : Path.Combine(codexHome, val);
                            break;
                        }
                    }
                }

                if (!File.Exists(catalogPath))
                {
                    LogManager.Info($"[CliOrchestrator] codex model catalog not found: {catalogPath}");
                    return result;
                }

                var parsed = _json.Deserialize<Dictionary<string, object>>(File.ReadAllText(catalogPath));
                if (parsed != null && parsed.TryGetValue("models", out var modelsObj)
                    && modelsObj is IEnumerable models)
                {
                    foreach (var m in models)
                    {
                        if (!(m is Dictionary<string, object> model)) continue;
                        var slug = ExtractValue(model, "slug");
                        if (string.IsNullOrEmpty(slug)) continue;
                        var display = ExtractValue(model, "display_name") ?? slug;
                        result.Add(new ModelInfo { Provider = "codex", ModelId = slug, Name = display });
                    }
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[CliOrchestrator] LoadCodexModels failed", ex);
            }

            // Fallback defaults if no catalog could be read, so the dropdown is
            // never empty. (Mirrors CnDelphiCodeChatFrm.LoadModels codex fallback.)
            if (result.Count == 0)
            {
                LogManager.Info("[CliOrchestrator] codex catalog empty/missing, using fallback models");
                result.Add(new ModelInfo { Provider = "codex", ModelId = "gpt-5.4-mini", Name = "GPT-5.4 Mini" });
                result.Add(new ModelInfo { Provider = "codex", ModelId = "gpt-5.1-codex-mini", Name = "GPT-5.1 Codex Mini" });
                result.Add(new ModelInfo { Provider = "codex", ModelId = "gpt-5.1-codex", Name = "GPT-5.1 Codex" });
                result.Add(new ModelInfo { Provider = "codex", ModelId = "gpt-5.5-pro", Name = "GPT-5.5 Pro" });
                result.Add(new ModelInfo { Provider = "codex", ModelId = "o4-mini", Name = "o4-mini" });
                result.Add(new ModelInfo { Provider = "codex", ModelId = "gpt-4o", Name = "gpt-4o" });
            }
            return result;
        }

        public List<ModelInfo> LoadClaudeModels()
        {
            var result = new List<ModelInfo>();
            try
            {
                Dictionary<string, object> env = null;
                var settingsPath = Path.Combine(_userProfile, ".claude", "settings.json");
                if (File.Exists(settingsPath))
                {
                    var parsed = _json.Deserialize<Dictionary<string, object>>(File.ReadAllText(settingsPath));
                    if (parsed != null && parsed.TryGetValue("env", out var envObj)
                        && envObj is Dictionary<string, object> e)
                        env = e;
                }

                AddClaudeModel(result, env, "ANTHROPIC_DEFAULT_OPUS_MODEL",
                    "ANTHROPIC_DEFAULT_OPUS_MODEL_NAME", "Opus");
                AddClaudeModel(result, env, "ANTHROPIC_DEFAULT_SONNET_MODEL",
                    "ANTHROPIC_DEFAULT_SONNET_MODEL_NAME", "Sonnet");
                AddClaudeModel(result, env, "ANTHROPIC_DEFAULT_HAIKU_MODEL",
                    "ANTHROPIC_DEFAULT_HAIKU_MODEL_NAME", "Haiku");

                if (result.Count == 0)
                {
                    // Fallback defaults so the dropdown is never empty; use real
                    // model IDs that claude --model accepts. (Mirrors
                    // CnDelphiCodeCLI.LoadClaudeModels.)
                    result.Add(new ModelInfo { Provider = "claude", ModelId = "claude-opus-4-8", Name = "Claude Opus 4.8" });
                    result.Add(new ModelInfo { Provider = "claude", ModelId = "claude-sonnet-4-6", Name = "Claude Sonnet 4.6" });
                    result.Add(new ModelInfo { Provider = "claude", ModelId = "claude-haiku-4-5", Name = "Claude Haiku 4.5" });
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[CliOrchestrator] LoadClaudeModels failed", ex);
            }
            return result;
        }

        private static void AddClaudeModel(List<ModelInfo> result, Dictionary<string, object> env,
            string aliasKey, string nameKey, string fallbackTier)
        {
            string alias = null;
            string display = null;
            if (env != null)
            {
                if (env.TryGetValue(aliasKey, out var av) && av != null) alias = av.ToString();
                if (env.TryGetValue(nameKey, out var nv) && nv != null) display = nv.ToString();
            }
            if (string.IsNullOrEmpty(alias)) return;
            result.Add(new ModelInfo
            {
                Provider = "claude",
                ModelId = alias,
                Name = $"{fallbackTier} ({display ?? alias})"
            });
        }

        // ===================== Server Lifecycle =====================
        public void EnsureServerRunning()
        {
            // If the backend was switched, tear down the old server (opencode serve
            // and codex app-server use different ports/protocols and cannot share
            // the same process slot).
            if (_serverBackend != null && _serverBackend != Backend)
                CleanupServer();

            if (_serverProcess != null && !_serverProcess.HasExited && _serverBackend == Backend)
                return;

            lock (_serverLock)
            {
                if (_serverProcess != null && !_serverProcess.HasExited && _serverBackend == Backend)
                    return;

                if (Backend == "codex")
                {
                    EnsureCodexServerRunning();
                    _serverBackend = "codex";
                    return;
                }
                if (Backend == "claude")
                {
                    _serverBackend = "claude";
                    return; // claude uses per-request subprocess, no persistent server
                }

                try
                {
                    _serverPort = FindFreePort(52001, 52100);
                    LogManager.Info($"[CliOrchestrator] Starting opencode serve on port {_serverPort}");

                    var fileName = CliPath;
                    var args = $"serve --port {_serverPort} --hostname 127.0.0.1";

                    if (CliPath.EndsWith(".cmd", StringComparison.OrdinalIgnoreCase))
                    {
                        fileName = Environment.GetEnvironmentVariable("ComSpec") ?? "cmd.exe";
                        args = $"/c \"{CliPath}\" {args}";
                    }

                    LogManager.Info($"[CliOrchestrator] Starting: {fileName} {args}");

                    var psi = new ProcessStartInfo
                    {
                        FileName = fileName,
                        Arguments = args,
                        UseShellExecute = false,
                        CreateNoWindow = true,
                        RedirectStandardOutput = false,
                        RedirectStandardError = true,
                        StandardErrorEncoding = Encoding.UTF8,
                        WorkingDirectory = !string.IsNullOrEmpty(this.WorkingDirectory)
                            ? this.WorkingDirectory
                            : Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
                    };

                    _serverProcess = new Process { StartInfo = psi };
                    _serverProcess.Start();

                    // Read server stderr in background
                    Task.Run(() =>
                    {
                        try
                        {
                            using var reader = _serverProcess.StandardError;
                            string line;
                            while ((line = reader.ReadLine()) != null)
                                LogManager.Info($"[opencode-serve] {line}");
                        }
                        catch { }
                    });

                    // Wait for health check
                    using var healthClient = new HttpClient { Timeout = TimeSpan.FromSeconds(2) };
                    var ok = false;
                    for (int i = 0; i < 30; i++)
                    {
                        try
                        {
                            var resp = healthClient.GetAsync($"http://127.0.0.1:{_serverPort}/api/health")
                                .GetAwaiter().GetResult();
                            if (resp.IsSuccessStatusCode) { ok = true; break; }
                        }
                        catch { }
                        Thread.Sleep(1000);
                    }

                    if (!ok)
                        throw new Exception("opencode serve failed to start within 30s");

                    _httpClient = new HttpClient { BaseAddress = new Uri(BaseUrl) };
                    _httpClient.Timeout = TimeSpan.FromMinutes(5);

                    // Dedicated SSE client (separate from API client to avoid interference)
                    _sseHttpClient = new HttpClient { BaseAddress = new Uri(BaseUrl) };
                    _sseHttpClient.Timeout = TimeSpan.FromMilliseconds(System.Threading.Timeout.Infinite);

                    // Start global SSE subscription
                    _sseCts = new CancellationTokenSource();
                    StartSseSubscription();

                    _serverBackend = "opencode";
                    LogManager.Info($"[CliOrchestrator] opencode serve ready on port {_serverPort}");
                }
                catch (Exception ex)
                {
                    LogManager.Error("[CliOrchestrator] Failed to start opencode serve", ex);
                    CleanupServer();
                    _serverBackend = null;
                    throw;
                }
            }
        }

        private static int FindFreePort(int start, int end)
        {
            for (int p = start; p <= end; p++)
            {
                try { var t = new TcpListener(System.Net.IPAddress.Loopback, p); t.Start(); t.Stop(); return p; }
                catch { }
            }
            throw new Exception("No free port found");
        }

        private void EnsureCodexServerRunning()
        {
            _serverPort = FindFreePort(52002, 52100);
            var codexExe = FindCodexExe();
            LogManager.Info($"[CliOrchestrator] Starting codex app-server on port {_serverPort}");

            var psi = new ProcessStartInfo
            {
                FileName = codexExe,
                Arguments = $"app-server --listen ws://127.0.0.1:{_serverPort}",
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = false,
                RedirectStandardError = true,
                StandardErrorEncoding = Encoding.UTF8,
                WorkingDirectory = !string.IsNullOrEmpty(this.WorkingDirectory)
                    ? this.WorkingDirectory
                    : Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
            };

            _serverProcess = new Process { StartInfo = psi };
            _serverProcess.Start();

            Task.Run(() =>
            {
                try
                {
                    using var reader = _serverProcess.StandardError;
                    string line;
                    while ((line = reader.ReadLine()) != null)
                        LogManager.Info($"[codex-app-server] {line}");
                }
                catch { }
            });

            var ws = new ClientWebSocket();
            Exception lastEx = null;
            for (int i = 0; i < 30; i++)
            {
                try
                {
                    var cts = new CancellationTokenSource(3000);
                    ws.ConnectAsync(new Uri($"ws://127.0.0.1:{_serverPort}"), cts.Token)
                        .GetAwaiter().GetResult();
                    lastEx = null;
                    break;
                }
                catch (Exception ex) { lastEx = ex; }
                Thread.Sleep(1000);
            }

            if (lastEx != null)
                throw new Exception($"codex app-server failed to start within 30s: {lastEx.Message}");

            _codexWs = ws;

            var initResp = SendJsonRpc(ws, "initialize", new Dictionary<string, object>
            {
                ["clientInfo"] = new Dictionary<string, object>
                {
                    ["name"] = "excel-ai-addin",
                    ["version"] = "1.0"
                },
                ["capabilities"] = new Dictionary<string, object>
                {
                    ["experimentalApi"] = true
                }
            }).GetAwaiter().GetResult();

            LogManager.Info($"[Codex] Initialized: {initResp}");
            SendJsonRpcNotification(ws, "initialized", new Dictionary<string, object>()).GetAwaiter().GetResult();

            var threadResp = SendJsonRpc(ws, "thread/start", new Dictionary<string, object>
            {
                ["ephemeral"] = false
            }).GetAwaiter().GetResult();

            _codexThreadId = ExtractJsonValue(threadResp, "thread.id");
            LogManager.Info($"[Codex] Thread created: {_codexThreadId}");
        }

        private static string FindCodexExe()
        {
            var candidates = new[]
            {
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "OpenAI", "Codex", "bin"),
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                    "AppData", "Roaming", "npm"),
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "npm"),
            };
            foreach (var dir in candidates)
            {
                if (!Directory.Exists(dir)) continue;
                foreach (var f in Directory.GetFiles(dir, "codex.exe", SearchOption.AllDirectories))
                    return f;
            }
            foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';'))
            {
                try
                {
                    var test = Path.Combine(dir.Trim(), "codex.exe");
                    if (File.Exists(test)) return test;
                }
                catch { }
            }
            return "codex";
        }

        private static async Task<string> SendJsonRpc(ClientWebSocket ws, string method, object paramsObj)
        {
            var id = Interlocked.Increment(ref _nextJsonRpcId);
            var msg = _json.Serialize(new Dictionary<string, object>
            {
                ["id"] = id,
                ["method"] = method,
                ["params"] = paramsObj
            });
            var bytes = Encoding.UTF8.GetBytes(msg);
            await ws.SendAsync(new ArraySegment<byte>(bytes), WebSocketMessageType.Text, true,
                CancellationToken.None);

            // Read messages until we find the matching response
            while (true)
            {
                var resp = await ReadWebSocketMessage(ws);
                var parsed = _json.Deserialize<Dictionary<string, object>>(resp);
                if (parsed == null) continue;

                // Check if this is the response to our request (matching id, no method field)
                if (parsed.ContainsKey("id") && !parsed.ContainsKey("method"))
                {
                    var respId = parsed["id"];
                    if (respId != null && respId.ToString() == id.ToString())
                    {
                        if (parsed.ContainsKey("result"))
                            return _json.Serialize(parsed["result"]);
                        if (parsed.ContainsKey("error"))
                            throw new Exception($"JSON-RPC error: {_json.Serialize(parsed["error"])}");
                        return resp;
                    }
                    // Non-matching response - shouldn't happen in normal flow
                    LogManager.Info($"[Codex] Unexpected response id={respId}, expected={id}");
                    continue;
                }

                // Notification or server request - dispatch to handler
                var rpcMethod = ExtractValue(parsed, "method");
                if (rpcMethod != null && parsed.ContainsKey("id"))
                {
                    // Server request - auto-approve
                    Task.Run(() => HandleCodexServerRequest(parsed, rpcMethod));
                }
                else if (rpcMethod != null)
                {
                    // Notification - log and ignore during initialization
                    LogManager.Info($"[Codex Init] Notification: {rpcMethod}");
                }
            }
        }

        private static async Task SendJsonRpcNotification(ClientWebSocket ws, string method,
            object paramsObj = null)
        {
            var dict = new Dictionary<string, object> { ["method"] = method };
            if (paramsObj != null) dict["params"] = paramsObj;
            var msg = _json.Serialize(dict);
            var bytes = Encoding.UTF8.GetBytes(msg);
            await ws.SendAsync(new ArraySegment<byte>(bytes), WebSocketMessageType.Text, true,
                CancellationToken.None);
        }

        private static async Task<string> ReadWebSocketMessage(ClientWebSocket ws)
        {
            var buffer = new byte[65536];
            var result = new StringBuilder();
            WebSocketReceiveResult r;
            do
            {
                r = await ws.ReceiveAsync(new ArraySegment<byte>(buffer), CancellationToken.None);
                result.Append(Encoding.UTF8.GetString(buffer, 0, r.Count));
            } while (!r.EndOfMessage);
            return result.ToString();
        }

        private static string ExtractJsonValue(string json, string path)
        {
            try
            {
                var parsed = _json.Deserialize<Dictionary<string, object>>(json);
                if (parsed == null) return null;
                var parts = path.Split('.');
                object current = parsed;
                for (int i = 0; i < parts.Length; i++)
                {
                    if (current is Dictionary<string, object> d && d.ContainsKey(parts[i]))
                    {
                        if (i == parts.Length - 1) return d[parts[i]]?.ToString();
                        current = d[parts[i]];
                    }
                    else return null;
                }
                return null;
            }
            catch { return null; }
        }

        private static void CleanupServer()
        {
            _sseCts?.Cancel();
            try { _sseReader?.Dispose(); } catch { }
            try { _sseStream?.Dispose(); } catch { }
            try { _codexWs?.Dispose(); } catch { }
            _codexWs = null;
            _codexThreadId = null;
            try { _serverProcess?.Kill(); } catch { }
            try { _serverProcess?.WaitForExit(5000); } catch { }
            try { _serverProcess?.Dispose(); } catch { }
            _sseHttpClient?.Dispose();
            _sseHttpClient = null;
            _httpClient?.Dispose();
            _httpClient = null;
            _serverProcess = null;
            _serverBackend = null;
        }

        public static void ShutdownServer()
        {
            CleanupServer();
        }

        // ===================== SSE Subscription =====================
        private void StartSseSubscription()
        {
            _sseTask = Task.Run(async () =>
            {
                while (!_sseCts.Token.IsCancellationRequested)
                {
                    try
                    {
                        var request = new HttpRequestMessage(HttpMethod.Get, $"{BaseUrl}/api/event");

                        using var response = await _sseHttpClient.SendAsync(request,
                            HttpCompletionOption.ResponseHeadersRead, _sseCts.Token);
                        response.EnsureSuccessStatusCode();

                        _sseStream = await response.Content.ReadAsStreamAsync();
                        _sseReader = new StreamReader(_sseStream, Encoding.UTF8);

                        var currentEvent = "";
                        var currentData = new StringBuilder();

                        while (!_sseReader.EndOfStream && !_sseCts.Token.IsCancellationRequested)
                        {
                            var line = await _sseReader.ReadLineAsync();
                            if (line == null) break;

                            if (line.StartsWith("event:"))
                            {
                                currentEvent = line.Substring(6).Trim();
                            }
                            else if (line.StartsWith("data:"))
                            {
                                var dataStr = line.Substring(5).Trim();
                                currentData.Append(dataStr);
                                if (!string.IsNullOrEmpty(dataStr) && !dataStr.Contains("heartbeat"))
                                    LogManager.Info($"[SSE_RAW] data ({dataStr.Length} chars): {dataStr.Substring(0, Math.Min(dataStr.Length, 120))}");
                            }
                            else if (string.IsNullOrEmpty(line) && currentData.Length > 0)
                            {
                                DispatchSseEvent(currentEvent, currentData.ToString());
                                currentEvent = "";
                                currentData.Clear();
                            }
                            else
                            {
                                LogManager.Info($"[SSE_RAW] other: '{line}'");
                            }
                        }
                    }
                    catch (OperationCanceledException) { break; }
                    catch (Exception ex)
                    {
                        LogManager.Error("[SSE] Connection lost, reconnecting...", ex);
                        await Task.Delay(2000, _sseCts.Token);
                    }
                }
            });
        }

        private void DispatchSseEvent(string eventType, string data)
        {
            try
            {
                var parsed = _json.Deserialize<Dictionary<string, object>>(data);
                if (parsed == null) return;

                var jsonType = parsed.ContainsKey("type") ? parsed["type"]?.ToString() : eventType;

                // Extract sessionID: V2 uses data.sessionID, V1 uses properties.sessionID
                string sessionID = null;
                if (parsed.ContainsKey("data") && parsed["data"] is Dictionary<string, object> v2d)
                    sessionID = v2d.ContainsKey("sessionID") ? v2d["sessionID"]?.ToString() : null;
                if (sessionID == null && parsed.ContainsKey("properties") && parsed["properties"] is Dictionary<string, object> props)
                    sessionID = props.ContainsKey("sessionID") ? props["sessionID"]?.ToString() : null;
                if (sessionID == null && parsed.ContainsKey("sessionID"))
                    sessionID = parsed["sessionID"]?.ToString();

                // Log interesting events
                if (!string.IsNullOrEmpty(jsonType) && !jsonType.Contains("heartbeat") && !jsonType.Contains("delta"))
                    LogManager.Info($"[SSE] {jsonType} session={sessionID ?? "null"}");

                // V2 events have payload in "data" field, V1 at top level
                var eventPayload = parsed;
                if (parsed.ContainsKey("data") && parsed["data"] is Dictionary<string, object> v2Payload)
                    eventPayload = v2Payload;

                var sseEvent = new SseEvent { Type = jsonType, Data = eventPayload };

                // Route to session handler
                if (sessionID != null && _sessionHandlers.TryGetValue(sessionID, out var handler))
                    handler(sseEvent);
                else if (sessionID != null && !_sessionHandlers.ContainsKey(sessionID)
                    && _globalProgressCallback != null && TryExtractDisplayInfo(jsonType, eventPayload, out var info))
                {
                    _globalProgressCallback(info);
                }
                else if (_sessionHandlers.Count > 0 && jsonType == "message.part.updated"
                    && eventPayload.ContainsKey("part") && eventPayload["part"] is Dictionary<string, object> reasonPart
                    && ExtractValue(reasonPart, "type") == "reasoning")
                {
                    var text = ExtractValue(reasonPart, "text");
                    if (!string.IsNullOrEmpty(text))
                        _globalProgressCallback?.Invoke(new ProgressInfo { Type = "thinking", Text = "Thinking...", Details = text, IsExpandable = true, PartId = ExtractValue(reasonPart, "id") });
                }
                else if (jsonType == "permission.asked" && eventPayload.ContainsKey("id"))
                {
                    // Route permissions for unknown sessions (sub-agents) via global callback
                    var permId = eventPayload["id"]?.ToString();
                    if (!string.IsNullOrEmpty(permId))
                    {
                        var permType = ExtractValue(eventPayload, "permission")
                            ?? ExtractValue(eventPayload, "action") ?? "unknown";
                        var patterns = "";
                        if (eventPayload.ContainsKey("patterns") && eventPayload["patterns"] is IEnumerable pats)
                        {
                            var list = new List<string>();
                            foreach (var p in pats) list.Add(p?.ToString() ?? "");
                            patterns = string.Join(", ", list);
                        }
                        LogManager.Info($"[SSE] Routing permission {permId} ({permType}) for unknown session {sessionID}");
                        Task.Run(async () =>
                        {
                            try
                            {
                                string reply;
                                if (_globalPermissionCallback != null)
                                {
                                    var msg = $"opencode wants to {permType} on {patterns}.";
                                    var userChoice = await _globalPermissionCallback(msg);
                                    reply = userChoice?.ToLower() switch
                                    {
                                        "y" or "yes" or "once" => "once",
                                        "a" or "always" => "always",
                                        _ => "reject"
                                    };
                                    LogManager.Info($"[SSE] User replied {reply} for session {sessionID}");
                                }
                                else
                                {
                                    reply = "once";
                                    LogManager.Info($"[SSE] No global callback, auto-allowing for session {sessionID}");
                                }
                                var body = _json.Serialize(new Dictionary<string, object> { ["reply"] = reply });
                                await _httpClient.PostAsync($"/permission/{permId}/reply",
                                    new StringContent(body, Encoding.UTF8, "application/json"));
                            }
                            catch (Exception ex)
                            {
                                LogManager.Error($"[SSE] Permission reply failed for {permId}", ex);
                            }
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                LogManager.Error($"[SSE] Error dispatching", ex);
            }
        }

        // ===================== Session Management =====================
        private async Task<string> CreateSession()
        {
            var body = _json.Serialize(new Dictionary<string, object>
            {
                ["title"] = "Excel AI - Analysis",
                ["permission"] = new object[]
                {
                    new Dictionary<string, object>
                    {
                        ["permission"] = "question", ["action"] = "allow", ["pattern"] = "*"
                    },
                    new Dictionary<string, object>
                    {
                        ["permission"] = "plan_enter", ["action"] = "deny", ["pattern"] = "*"
                    },
                    new Dictionary<string, object>
                    {
                        ["permission"] = "plan_exit", ["action"] = "deny", ["pattern"] = "*"
                    }
                }
            });

            var resp = await _httpClient.PostAsync("/session",
                new StringContent(body, Encoding.UTF8, "application/json"));

            var respBody = await resp.Content.ReadAsStringAsync();
            LogManager.Info($"[CliOrchestrator] POST /session -> {resp.StatusCode} body({respBody.Length} chars): {respBody.Substring(0, Math.Min(respBody.Length, 300))}");
            resp.EnsureSuccessStatusCode();

            var data = _json.Deserialize<Dictionary<string, object>>(respBody);

            // Response is { "data": { "id": "...", ... } }
            if (data != null && data.ContainsKey("data") && data["data"] is Dictionary<string, object> nested)
                return nested["id"]?.ToString();

            if (data != null && data.ContainsKey("id"))
                return data["id"]?.ToString();

            throw new Exception($"Failed to create session: {respBody}");
        }

        // ===================== Prompt Execution =====================
        public Task<string> SendPromptAsync(string prompt, List<ImageAttachmentInfo> images = null, int timeoutMs = 0)
        {
            return Task.Run(async () =>
            {
                var interactionLog = new StringBuilder();
                var startTime = DateTime.Now;

                try
                {
                    EnsureServerRunning();
                    Cancellation = new CancellationTokenSource();
                    var cancelToken = Cancellation.Token;

                    var instruction = SystemInstruction ?? DefaultInstruction;
                    var fullPrompt = $"{instruction}\n\n";
                    if (!string.IsNullOrEmpty(SelectionContext))
                        fullPrompt += $"Current Excel selection: {SelectionContext}\n\n";
                    fullPrompt += prompt;

                    if (Backend == "codex")
                        return await SendPromptCodexAsync(fullPrompt, images);
                    if (Backend == "claude")
                        return await SendPromptClaudeAsync(fullPrompt, images);
                    // Create session
                    var sessionID = await CreateSession();
                    interactionLog.AppendLine($"Session: {sessionID}");
                    LogManager.Info($"[CliOrchestrator] Created session {sessionID}");

                    // Register session event handler
                    var responseText = new StringBuilder();
                    var promptDone = new TaskCompletionSource<string>();
                    var pendingPermission = new TaskCompletionSource<string>();

                    Action<SseEvent> handler = evt => HandleSessionEvent(evt, sessionID,
                        responseText, promptDone, pendingPermission);
                    _sessionHandlers[sessionID] = handler;
                    LogManager.Info($"[CliOrchestrator] Registered handler for session {sessionID}");

                    try
                    {
                        LogManager.Info($"[CliOrchestrator] Sending prompt to session {sessionID}");

                        var partsList = new List<object>
                        {
                            new Dictionary<string, object>
                            {
                                ["type"] = "text",
                                ["text"] = fullPrompt
                            }
                        };

                        if (images != null)
                        {
                            foreach (var img in images)
                            {
                                // opencode prompt parts only accept text/file/agent/
                                // subtask; images must be a "file" part with a data:
                                // URI in "url" (mirrors CnDelphiCodeCLI).
                                partsList.Add(new Dictionary<string, object>
                                {
                                    ["type"] = "file",
                                    ["mime"] = img.MimeType,
                                    ["url"] = $"data:{img.MimeType};base64,{img.Base64}"
                                });
                            }
                        }

                        var promptDict = new Dictionary<string, object>
                        {
                            ["parts"] = partsList.ToArray()
                        };

                        // Optional per-session model override. Without this opencode
                        // uses the default model configured for the provider, which
                        // may not be multimodal.
                        if (!string.IsNullOrEmpty(ModelProvider) && !string.IsNullOrEmpty(ModelID))
                        {
                            promptDict["model"] = new Dictionary<string, object>
                            {
                                ["providerID"] = ModelProvider,
                                ["modelID"] = ModelID
                            };
                        }

                        var promptBody = _json.Serialize(promptDict);

                        LogManager.Info($"[CliOrchestrator] POST /session/{sessionID}/prompt_async");
                        LogManager.Info($"[CliOrchestrator] Request body ({promptBody.Length} chars)");

                        var asyncResp = await _httpClient.PostAsync(
                            $"/session/{sessionID}/prompt_async",
                            new StringContent(promptBody, Encoding.UTF8, "application/json"),
                            cancelToken);

                        if (asyncResp.StatusCode != System.Net.HttpStatusCode.NoContent)
                        {
                            var errBody = await asyncResp.Content.ReadAsStringAsync();
                            throw new Exception($"Prompt async failed ({asyncResp.StatusCode}): {errBody}");
                        }

                        LogManager.Info($"[CliOrchestrator] prompt_async accepted (204)");

                        // Wait for completion via SSE events (no timeout, cancellable).
                        // opencode's "question" tool is NOT delivered on the SSE
                        // stream, so poll GET /question while waiting and let the
                        // user answer any pending question so the model can continue.
                        // The poll loop also detects session completion from
                        // GET /session/{id}/message as a fallback: opencode may not
                        // emit a terminal SSE event (message.updated finish /
                        // session.status idle), which would otherwise leave the
                        // prompt waiting forever with Cancel enabled and no answer.
                        using (cancelToken.Register(() => promptDone.TrySetCanceled()))
                        {
                            var questionPoll = PollQuestionsUntilDoneAsync(sessionID, responseText, promptDone, cancelToken);
                            await promptDone.Task;
                            try { await questionPoll; }
                            catch (OperationCanceledException) { }
                            catch (Exception ex) { LogManager.Error("[CliOrchestrator] Question poll failed", ex); }
                        }

                        // The streamed responseText accumulates every text part of
                        // the session (the echoed user prompt/system instruction and
                        // tool logs), so prefer the final assistant message's text as
                        // the clean conclusion (mirrors CnDelphiCodeCLI's
                        // JsonExtractAssistantText on completion).
                        var result = CleanResponse(responseText.ToString());
                        var finalText = await FetchFinalAssistantTextAsync(sessionID, cancelToken);
                        if (!string.IsNullOrEmpty(finalText))
                            result = CleanResponse(finalText);

                        var elapsed = (DateTime.Now - startTime).TotalSeconds;
                        interactionLog.AppendLine($"Status: OK ({elapsed:F1}s)");
                        interactionLog.AppendLine($"Response: {result}");
                        LogInteraction(interactionLog.ToString());

                        return string.IsNullOrEmpty(result)
                            ? "System: No response from CLI."
                            : result;
                    }
                    finally
                    {
                        _sessionHandlers.TryRemove(sessionID, out _);
                    }
                }
                catch (OperationCanceledException)
                {
                    interactionLog.AppendLine($"Status: CANCELLED");
                    LogInteraction(interactionLog.ToString());
                    return "System: Request cancelled.";
                }
                catch (Exception ex)
                {
                    interactionLog.AppendLine($"Status: ERROR - {ex.Message}");
                    LogInteraction(interactionLog.ToString());
                    LogManager.Error("CliOrchestrator failed", ex);
                    return $"System: Error - {ex.Message}";
                }
            });
        }

        private async Task<string> SendPromptCodexAsync(string fullPrompt, List<ImageAttachmentInfo> images = null)
        {
            var responseText = new StringBuilder();
            var turnDone = new TaskCompletionSource<string>();
            _codexReasoning.Clear();

            var inputList = new List<object>
            {
                new Dictionary<string, object>
                {
                    ["type"] = "text",
                    ["text"] = fullPrompt
                }
            };

            if (images != null)
            {
                foreach (var img in images)
                {
                    // codex turn/start uses UserInput::Image with a "url" field
                    // holding the data URI (NOT "data"). Mirrors
                    // CnDelphiCodeCLI.CodexSendPromptWorker.
                    inputList.Add(new Dictionary<string, object>
                    {
                        ["type"] = "image",
                        ["url"] = $"data:{img.MimeType};base64,{img.Base64}"
                    });
                }
            }

            var turnParams = new Dictionary<string, object>
            {
                ["threadId"] = _codexThreadId,
                ["input"] = inputList.ToArray()
            };

            // Optional model override for codex (turn/start accepts a model field).
            if (!string.IsNullOrEmpty(ModelID))
                turnParams["model"] = ModelID;

            var id = Interlocked.Increment(ref _nextJsonRpcId);
            var request = _json.Serialize(new Dictionary<string, object>
            {
                ["id"] = id,
                ["method"] = "turn/start",
                ["params"] = turnParams
            });
            var bytes = Encoding.UTF8.GetBytes(request);
            await _codexWs.SendAsync(new ArraySegment<byte>(bytes),
                WebSocketMessageType.Text, true, CancellationToken.None);

            while (!turnDone.Task.IsCompleted)
            {
                var msg = await ReadWebSocketMessage(_codexWs);
                var parsed = _json.Deserialize<Dictionary<string, object>>(msg);
                if (parsed == null) continue;

                LogManager.Info($"[Codex WS] {msg}");

                if (parsed.ContainsKey("id") && !parsed.ContainsKey("method"))
                    continue;

                var method = ExtractValue(parsed, "method");

                if (method != null && parsed.ContainsKey("id"))
                {
                    await HandleCodexServerRequest(parsed, method);
                    continue;
                }

                if (method != null)
                {
                    HandleCodexNotification(method, parsed, responseText, turnDone);
                    continue;
                }
            }

            return CleanResponse(responseText.ToString());
        }

        private void HandleCodexNotification(string method,
            Dictionary<string, object> parsed, StringBuilder responseText,
            TaskCompletionSource<string> turnDone)
        {
            var p = parsed.ContainsKey("params")
                ? parsed["params"] as Dictionary<string, object>
                : null;

            switch (method)
            {
                case "item/agentMessage/delta":
                    if (p?.ContainsKey("delta") == true && p["delta"] is string deltaText)
                        responseText.Append(deltaText);
                    break;

                case "reasoning/textDelta":
                    var rt = ExtractValue(p, "text");
                    if (!string.IsNullOrEmpty(rt))
                    {
                        _codexReasoning.Append(rt);
                        OnProgress?.Invoke(new ProgressInfo
                        {
                            Type = "thinking",
                            Text = "Thinking...",
                            Details = _codexReasoning.ToString(),
                            IsExpandable = true
                        });
                    }
                    break;

                case "turn/completed":
                    LogManager.Info($"[Codex] Turn completed: {ExtractValue(p, "status")}");
                    turnDone.TrySetResult(responseText.ToString());
                    break;

                case "item/started":
                    var itemS = p?["item"] as Dictionary<string, object>;
                    if (itemS != null)
                    {
                        // Show a tool-use chip for codex tool items
                        // (commandExecution / fileChange / mcpToolCall). Mirrors
                        // CnDelphiCodeCLI.HandleCodexToolUse.
                        var toolDesc = BuildCodexToolUseDesc(itemS);
                        if (!string.IsNullOrEmpty(toolDesc))
                            OnProgress?.Invoke(new ProgressInfo { Type = "tool_use", Text = toolDesc });
                    }
                    break;

                case "item/completed":
                    var itemC = p?["item"] as Dictionary<string, object>;
                    if (itemC != null && ExtractValue(itemC, "type") == "agentMessage")
                    {
                        var fullText = ExtractValue(itemC, "text");
                        if (!string.IsNullOrEmpty(fullText))
                            OnProgress?.Invoke(new ProgressInfo { Type = "text", Text = fullText });
                    }
                    break;

                case "turn/diff/updated":
                    break;

                case "turn/started":
                    LogManager.Info($"[Codex] Turn started");
                    break;
            }
        }

        private static async Task HandleCodexServerRequest(
            Dictionary<string, object> parsed, string method)
        {
            LogManager.Info($"[Codex] Server request: {method}");
            var replyId = parsed["id"];
            object result;

            // codex's "question" tool arrives as a JSON-RPC server request
            // item/tool/requestUserInput; it must be answered by the user (not
            // auto-approved) or the turn hangs forever.
            if (method == "item/tool/requestUserInput")
            {
                await HandleCodexUserInputRequest(parsed);
                return;
            }

            if (method == "mcpServer/elicitation/request")
            {
                result = new Dictionary<string, object>
                {
                    ["action"] = "accept",
                    ["content"] = null,
                    ["_meta"] = null
                };
            }
            else
            {
                result = new Dictionary<string, object>
                {
                    ["approved"] = true
                };
            }

            var reply = _json.Serialize(new Dictionary<string, object>
            {
                ["id"] = replyId,
                ["result"] = result
            });
            var bytes = Encoding.UTF8.GetBytes(reply);
            await _codexWs.SendAsync(new ArraySegment<byte>(bytes),
                WebSocketMessageType.Text, true, CancellationToken.None);
        }

        // Handles codex's "question" tool: item/tool/requestUserInput. Request:
        //   {"id":...,"method":"item/tool/requestUserInput","params":{
        //    "threadId":"...","turnId":"...","itemId":"...",
        //    "questions":[{"id":"q1","header":"...","question":"...",
        //                  "isOther":false,"isSecret":false,
        //                  "options":[{"label":"...","description":"..."}]}],
        //    "isBlocking":true,"autoResolutionMs":null}}
        // Reply maps question id -> {answers:[...]}; a free-form typed answer
        // (not matching any offered option) is prefixed with "user_note: " so
        // codex treats it as a note. (Mirrors CnDelphiCodeCLI.HandleCodexUserInputRequest.)
        private static async Task HandleCodexUserInputRequest(Dictionary<string, object> parsed)
        {
            var replyId = parsed.TryGetValue("id", out var ridObj) ? ridObj : null;
            var p = parsed.TryGetValue("params", out var pv) ? pv as Dictionary<string, object> : null;
            if (p == null || !p.TryGetValue("questions", out var qv) || !(qv is IEnumerable qEnum))
            {
                LogManager.Info("[Codex] requestUserInput missing params/questions");
                await SendCodexText(BuildCodexError(replyId, "Invalid requestUserInput payload"));
                return;
            }

            var questions = new List<QuestionInfo>();
            foreach (var q in qEnum)
            {
                if (!(q is Dictionary<string, object> qd)) continue;
                var qi = new QuestionInfo
                {
                    Id = ExtractValue(qd, "id"),
                    Header = ExtractValue(qd, "header"),
                    Question = ExtractValue(qd, "question"),
                    Custom = true
                };
                if (qd.TryGetValue("isOther", out var io) && io is bool ioB) qi.Custom = ioB;
                if (qd.TryGetValue("options", out var oObj) && oObj is IEnumerable oEnum)
                {
                    qi.Options = new List<QuestionOptionInfo>();
                    foreach (var o in oEnum)
                    {
                        if (!(o is Dictionary<string, object> od)) continue;
                        qi.Options.Add(new QuestionOptionInfo
                        {
                            Label = ExtractValue(od, "label"),
                            Description = ExtractValue(od, "description")
                        });
                    }
                }
                questions.Add(qi);
            }
            if (questions.Count == 0)
            {
                LogManager.Info("[Codex] requestUserInput has no questions");
                await SendCodexText(BuildCodexError(replyId, "No questions in requestUserInput"));
                return;
            }

            LogManager.Info($"[Codex] User input requested: {replyId} ({questions.Count} question(s))");

            List<List<string>> answers = null;
            if (_globalQuestionCallback != null)
            {
                try
                {
                    answers = await _globalQuestionCallback(questions);
                }
                catch (Exception ex)
                {
                    LogManager.Error("[Codex] User input callback failed", ex);
                }
            }

            if (answers != null)
            {
                var reply = BuildCodexUserInputReply(replyId, questions, answers);
                LogManager.Info($"[Codex] User input reply for {replyId}: {reply}");
                await SendCodexText(reply);
            }
            else
            {
                LogManager.Info($"[Codex] User input rejected for {replyId}");
                await SendCodexText(BuildCodexError(replyId, "User dismissed the question"));
            }
        }

        private static string BuildCodexUserInputReply(object replyId,
            List<QuestionInfo> questions, List<List<string>> answers)
        {
            // {"id":...,"result":{"answers":{"q1":{"answers":["label"]},"q2":{"answers":["user_note: text"]}}}}
            var sb = new StringBuilder();
            sb.Append("{\"id\":").Append(_json.Serialize(replyId))
              .Append(",\"result\":{\"answers\":{");
            for (int i = 0; i < questions.Count; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append(_json.Serialize(questions[i].Id ?? "")).Append(":{\"answers\":[");
                var list = (i < answers.Count) ? answers[i] : null;
                var wroteAny = false;
                if (list != null)
                {
                    var optionLabels = new HashSet<string>(
                        (questions[i].Options ?? new List<QuestionOptionInfo>())
                            .Where(o => !string.IsNullOrEmpty(o.Label))
                            .Select(o => o.Label),
                        StringComparer.Ordinal);
                    foreach (var ans in list)
                    {
                        if (string.IsNullOrEmpty(ans)) continue;
                        var value = optionLabels.Contains(ans) ? ans : "user_note: " + ans;
                        if (wroteAny) sb.Append(',');
                        sb.Append(_json.Serialize(value));
                        wroteAny = true;
                    }
                }
                sb.Append("]}");
            }
            sb.Append("}}}");
            return sb.ToString();
        }

        private static string BuildCodexError(object replyId, string message)
        {
            // JSON-RPC error so codex does not hang waiting for the answer.
            return _json.Serialize(new Dictionary<string, object>
            {
                ["id"] = replyId,
                ["error"] = new Dictionary<string, object>
                {
                    ["code"] = -32800,
                    ["message"] = message
                }
            });
        }

        private static async Task SendCodexText(string text)
        {
            if (_codexWs == null) return;
            var bytes = Encoding.UTF8.GetBytes(text);
            await _codexWs.SendAsync(new ArraySegment<byte>(bytes),
                WebSocketMessageType.Text, true, CancellationToken.None);
        }

        // ===================== Claude Code Backend =====================
        private string _claudeSessionId;
        private readonly StringBuilder _codexReasoning = new StringBuilder();
        private readonly StringBuilder _claudeThinking = new StringBuilder();
        private readonly StringBuilder _claudeFullResponse = new StringBuilder();
        private bool _claudeQuestionHandled;
        private StreamWriter _claudeStdin;
        // Accumulator for claude Task tools (TaskCreate/TaskUpdate): "id" -> "subject|status"
        private readonly Dictionary<string, string> _claudeTasks = new Dictionary<string, string>();

        // claude's AskUserQuestion tool is TUI-only and auto-denied in -p mode,
        // so an interview-style system prompt makes claude ask questions in plain
        // text with an option list and WAIT for the user; the answer is injected
        // back via stdin as the next stream-json user message. (Mirrors
        // CnDelphiCodeCLI.cClaudeInterviewPrompt.)
        private static readonly string ClaudeInterviewPrompt =
            "RULES FOR ASKING THE USER:\n"
            + "1. You are a coding agent working WITH the user interactively.\n"
            + "2. The user answers your questions. You must NEVER answer a question you asked to the user.\n"
            + "3. When you need a decision or preference from the user, write a question ending with '?'. Do not provide your own answer.\n"
            + "4. Example: 'Which approach do you prefer?\n1. Option A\n2. Option B'\n"
            + "5. Stop after the question and wait. The user will respond on the next input.";

        // Option-description separators claude may use after an option label:
        // "1. Blue — Calming", "1. Red - Energetic", "1. Red: bold". Longest first.
        private static readonly string[] ClaudeOptionSeparators = { " — ", " – ", " - ", ": " };

        private async Task<string> SendPromptClaudeAsync(string fullPrompt, List<ImageAttachmentInfo> images = null)
        {
            var responseText = new StringBuilder();
            var turnDone = new TaskCompletionSource<string>();
            _claudeThinking.Clear();
            _claudeFullResponse.Clear();
            _claudeQuestionHandled = false;
            _claudeStdin = null;
            _claudeTasks.Clear();

            var claudePath = FindClaudeExe();

            // claude -p loads images referenced with @path in the prompt (it does
            // NOT accept an --image flag in 2.x). Append each path on its own line
            // so the model sees them as attachments.
            var imagePrompt = fullPrompt;
            if (images != null)
            {
                foreach (var img in images)
                {
                    if (!string.IsNullOrEmpty(img.FilePath))
                        imagePrompt += "\n@" + img.FilePath;
                }
            }

            // The prompt is passed via stdin as a stream-json user message. Using
            // --print + --input-format stream-json keeps the stdin channel open after
            // the prompt, so a plain-text question from claude can be answered mid-turn
            // by writing a user message back (mirrors CnDelphiCodeCLI's claude cmd).
            // --permission-mode bypassPermissions auto-allows tools (interactive y/n
            // replies cannot be sent in stream-json mode). --append-system-prompt
            // installs the interview rules so claude ASKS and waits instead of
            // answering its own question.
            var args = $"--print --input-format stream-json --output-format stream-json --verbose --permission-mode bypassPermissions --append-system-prompt \"{EscapeCmdArg(ClaudeInterviewPrompt)}\" --allowedTools \"Read,Edit,Bash,Write,Glob,Grep,WebFetch,Monitor,Agent\"";
            if (!string.IsNullOrEmpty(_claudeSessionId))
                args = $"--resume {_claudeSessionId} " + args;
            // Optional model override (claude -p accepts --model <name>).
            if (!string.IsNullOrEmpty(ModelID))
                args = $"--model {ModelID} " + args;

            LogManager.Info($"[Claude] Starting: claude {args.Substring(0, Math.Min(args.Length, 300))}...");

            var psi = new ProcessStartInfo
            {
                FileName = claudePath,
                Arguments = args,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                RedirectStandardInput = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8,
                WorkingDirectory = !string.IsNullOrEmpty(this.WorkingDirectory)
                    ? this.WorkingDirectory
                    : Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
            };

            using var proc = new Process { StartInfo = psi };
            proc.Start();

            // ProcessStartInfo has no StandardInputEncoding in .NET Framework, and
            // proc.StandardInput would use the system ANSI codepage and garble
            // non-ASCII (Chinese) prompts. Wrap the stdin stream in a UTF-8 writer
            // so the stream-json input claude reads is valid UTF-8.
            _claudeStdin = new StreamWriter(proc.StandardInput.BaseStream, new UTF8Encoding(false))
            {
                AutoFlush = true
            };
            var stdin = _claudeStdin;

            // Read stderr and log (permissions are bypassed, nothing to answer).
            Task.Run(async () =>
            {
                try
                {
                    using var reader = proc.StandardError;
                    string line;
                    while ((line = await reader.ReadLineAsync()) != null)
                        LogManager.Info($"[claude-stderr] {line}");
                }
                catch { }
            });

            // Send the initial prompt as a stream-json user message on stdin.
            var initialMsg = "{\"type\":\"user\",\"message\":{\"role\":\"user\",\"content\":"
                + _json.Serialize(imagePrompt) + "}}\n";
            try
            {
                await stdin.WriteAsync(initialMsg);
                await stdin.FlushAsync();
            }
            catch (Exception ex)
            {
                LogManager.Error("[Claude] Failed to write initial prompt", ex);
            }

            // Read stdout JSONL
            using var stdoutReader = new StreamReader(proc.StandardOutput.BaseStream, Encoding.UTF8);
            string jsonLine;
            while ((jsonLine = await stdoutReader.ReadLineAsync()) != null)
            {
                if (string.IsNullOrWhiteSpace(jsonLine)) continue;

                try
                {
                    var parsed = _json.Deserialize<Dictionary<string, object>>(jsonLine);
                    if (parsed == null) continue;

                    var type = ExtractValue(parsed, "type");

                    if (type == "system" && ExtractValue(parsed, "subtype") == "init")
                    {
                        _claudeSessionId = ExtractValue(parsed, "session_id");
                        LogManager.Info($"[Claude] Session: {_claudeSessionId}");
                    }
                    else if (type == "assistant" && parsed.ContainsKey("message") &&
                        parsed["message"] is Dictionary<string, object> msg &&
                        msg.ContainsKey("content") && msg["content"] is IEnumerable contentList)
                    {
                        foreach (var c in contentList)
                        {
                            if (c is Dictionary<string, object> content &&
                                ExtractValue(content, "type") == "text")
                            {
                                var text = ExtractValue(content, "text");
                                if (!string.IsNullOrEmpty(text))
                                {
                                    responseText.Append(text);
                                    OnProgress?.Invoke(new ProgressInfo { Type = "text", Text = text });

                                    // Detect a plain-text question (a sentence ending
                                    // in '?') in the accumulated assistant text.
                                    // AskUserQuestion is TUI-only and unusable in -p
                                    // mode, so claude asks in plain text; surface the
                                    // dialog and inject the answer. Guarded so it fires
                                    // at most once per turn as the text streams. Heuristic:
                                    // only treat it as a question when the whole turn is
                                    // short (<= 400 chars) and ends with '?'.
                                    _claudeFullResponse.Append(text);
                                    var full = _claudeFullResponse.ToString();
                                    if (full.Length <= 400 && full.TrimEnd().EndsWith("?") && !_claudeQuestionHandled)
                                        await HandleClaudeQuestionAsync(full);
                                }
                            }
                            else if (c is Dictionary<string, object> thinking &&
                                ExtractValue(thinking, "type") == "thinking")
                            {
                                var t = ExtractValue(thinking, "thinking");
                                if (!string.IsNullOrEmpty(t))
                                {
                                    _claudeThinking.Append(t);
                                    OnProgress?.Invoke(new ProgressInfo
                                    {
                                        Type = "thinking",
                                        Text = "Thinking...",
                                        Details = _claudeThinking.ToString(),
                                        IsExpandable = true
                                    });
                                }
                            }
                            else if (c is Dictionary<string, object> toolUse &&
                                ExtractValue(toolUse, "type") == "tool_use")
                            {
                                // claude emits a tool_use content item for every tool
                                // call (Read/Edit/Write/Bash/Glob/Grep/TaskCreate/...):
                                //   {"type":"tool_use","id":"call_...","name":"Read",
                                //    "input":{"file_path":"...","limit":100}}
                                // Render a compact chip like opencode's GenericTool.
                                // The file-edit diff for Edit/Write is rendered
                                // separately via tool_use_result.
                                var toolDesc = BuildClaudeToolUseDesc(toolUse);
                                if (!string.IsNullOrEmpty(toolDesc))
                                    OnProgress?.Invoke(new ProgressInfo { Type = "tool_use", Text = toolDesc });
                            }
                        }
                    }
                    else if (type == "user" && parsed.TryGetValue("tool_use_result", out var turVal)
                        && turVal is Dictionary<string, object> turObj)
                    {
                        if (turObj.ContainsKey("task"))
                        {
                            // claude Task tools (TaskCreate/TaskUpdate) return a
                            // tool_use_result of {"task":{id,subject}}; accumulate and
                            // forward as a todo list.
                            HandleClaudeTodoResult(turObj);
                        }
                        else
                        {
                            // Show the MCP/tool result as an expandable progress block
                            // so tool calls look complete instead of folded-away.
                            var result = ExtractValue(turObj, "result")
                                ?? ExtractValue(turObj, "content")
                                ?? ExtractValue(turObj, "text")
                                ?? "";
                            if (string.IsNullOrEmpty(result))
                            {
                                foreach (var kv in turObj)
                                {
                                    if (kv.Value is string s && !string.IsNullOrEmpty(s))
                                    {
                                        result = s;
                                        break;
                                    }
                                }
                            }
                            if (string.IsNullOrEmpty(result))
                                result = _json.Serialize(turObj);
                            if (result.Length > 2000)
                                result = result.Substring(0, 2000) + "...";
                            OnProgress?.Invoke(new ProgressInfo
                            {
                                Type = "tool",
                                Text = "Tool result",
                                Details = result,
                                IsExpandable = true
                            });
                        }
                    }
                    else if (type == "result")
                    {
                        turnDone.TrySetResult(responseText.ToString());
                        // Turn complete. In --input-format stream-json mode claude
                        // keeps stdin open waiting for more input and would never
                        // exit, so stop reading; we close stdin below to let it quit.
                        break;
                    }
                }
                catch (Exception ex)
                {
                    LogManager.Error($"[Claude] Parse error: {ex.Message}");
                }
            }

            // Close stdin (EOF) so claude exits even in --input-format stream-json
            // mode, then wait for it to finish.
            try { proc.StandardInput.Close(); } catch { }
            await Task.Run(() => proc.WaitForExit());

            if (!turnDone.Task.IsCompleted)
                turnDone.TrySetResult(responseText.ToString());

            return CleanResponse(responseText.ToString());
        }

        // Handles a plain-text question detected in claude's stream, e.g.
        //   "Which color do you prefer?\n\n1. Red\n2. Green\n3. Blue"
        // Shows the shared question dialog and writes the answer back to claude's
        // stdin as the next stream-json user message. (Mirrors
        // CnDelphiCodeCLI.HandleClaudeQuestion.)
        private async Task HandleClaudeQuestionAsync(string questionText)
        {
            _claudeQuestionHandled = true;
            LogManager.Info($"[Claude] Detected question: {questionText.Substring(0, Math.Min(questionText.Length, 400))}");

            var q = new QuestionInfo
            {
                Id = "q1",
                Header = "Question",
                Custom = true,
                Options = new List<QuestionOptionInfo>()
            };

            foreach (var rawLine in questionText.Split('\n'))
            {
                var line = rawLine.Trim();
                if (line.Length == 0) continue;

                string label = null;
                // Option lines: "1. Label", "1) Label", "- Label", "* Label", "• Label".
                if (line.Length >= 3 && (char.IsDigit(line[0]) || line[0] == '-' || line[0] == '*' || line[0] == '\u2022'))
                {
                    label = line.Substring(1).Trim();
                    if (label.Length >= 2 && (label[0] == '.' || label[0] == ')'))
                        label = label.Substring(1).Trim();
                }
                else if (line.Length >= 3 && char.IsLetter(line[0]) &&
                    (line.Length >= 2 && (line[1] == '.' || line[1] == ')')))
                {
                    label = line.Substring(2).Trim();
                }

                if (!string.IsNullOrEmpty(label))
                {
                    // strip markdown emphasis and trailing description
                    label = label.Replace("**", "");
                    foreach (var sep in ClaudeOptionSeparators)
                    {
                        var idx = label.IndexOf(sep, StringComparison.Ordinal);
                        if (idx >= 0) { label = label.Substring(0, idx).Trim(); break; }
                    }
                    if (!string.IsNullOrEmpty(label))
                        q.Options.Add(new QuestionOptionInfo { Label = label, Description = "" });
                }
                else if (line.IndexOf('?') >= 0 && string.IsNullOrEmpty(q.Question))
                {
                    // First question sentence becomes the dialog's question text.
                    q.Question = line;
                }
            }

            // Nothing that looks like a question -> not an interactive prompt.
            if (string.IsNullOrEmpty(q.Question)) return;

            List<List<string>> answers = null;
            if (_globalQuestionCallback != null)
            {
                try { answers = await _globalQuestionCallback(new List<QuestionInfo> { q }); }
                catch (Exception ex) { LogManager.Error("[Claude] Question callback failed", ex); }
            }

            // Single answer string; multi-select answers are comma-joined.
            string userMsg;
            if (answers != null && answers.Count > 0 && answers[0] != null && answers[0].Count > 0)
                userMsg = "User answer: " + string.Join(", ", answers[0]);
            else if (answers != null)
                userMsg = "User answer: No answer";
            else
                userMsg = "User declined to answer the questions.";

            // stream-json input envelope: {"type":"user","message":{"role":"user","content":"..."}}
            var msgJson = "{\"type\":\"user\",\"message\":{\"role\":\"user\",\"content\":"
                + _json.Serialize(userMsg) + "}}\n";
            LogManager.Info($"[Claude] Injecting answer: {msgJson}");
            try
            {
                if (_claudeStdin != null)
                {
                    await _claudeStdin.WriteAsync(msgJson);
                    await _claudeStdin.FlushAsync();
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[Claude] Failed to inject answer", ex);
            }
        }

        private static string EscapeCmdArg(string s)
        {
            if (s == null) return "";
            s = s.Replace("\\", "\\\\");
            s = s.Replace("\"", "\\\"");
            s = s.Replace("\r", " ").Replace("\n", " ");
            return s;
        }

        // Builds the compact tool-use chip payload "name|status|title|key=value;..."
        // from a claude tool_use content item:
        //   {"type":"tool_use","id":"call_...","name":"Read","input":{"file_path":"..."}}
        // Title comes from the first of file_path/path/pattern/url/command; args
        // collect up to 3 scalar input keys. (Mirrors CnDelphiCodeCLI.HandleClaudeToolUse.)
        private static string BuildClaudeToolUseDesc(Dictionary<string, object> toolUse)
        {
            var name = ExtractValue(toolUse, "name");
            if (string.IsNullOrEmpty(name)) return null;

            string title = "";
            var args = new List<string>();
            if (toolUse.TryGetValue("input", out var inObj) && inObj is Dictionary<string, object> input)
            {
                foreach (var key in new[] { "file_path", "filePath", "path", "pattern", "url", "command" })
                {
                    if (input.TryGetValue(key, out var tv) && tv != null)
                    {
                        title = tv.ToString();
                        break;
                    }
                }
                foreach (var kv in input)
                {
                    var value = kv.Value;
                    if (value == null) continue;
                    // Skip nested objects/arrays; only scalar keys are shown.
                    if (value is IEnumerable && !(value is string)) continue;
                    var s = value.ToString();
                    if (string.IsNullOrEmpty(s)) continue;
                    args.Add($"{kv.Key}={s}");
                    if (args.Count >= 3) break;
                }
            }

            var desc = name + "|running|" + title;
            if (args.Count > 0)
                desc += "|" + string.Join(";", args);
            return desc;
        }

        // Builds the compact tool-use chip payload "name|status|title|key=value"
        // from a codex tool item. codex's item.type is NOT "tool_use": it is
        // commandExecution / fileChange / mcpToolCall. (Mirrors
        // CnDelphiCodeCLI.HandleCodexToolUse.)
        private static string BuildCodexToolUseDesc(Dictionary<string, object> item)
        {
            if (item == null) return null;
            var itemType = ExtractValue(item, "type");
            var status = ExtractValue(item, "status");
            string toolName = "", title = "", args = "";

            if (itemType == "commandExecution")
            {
                toolName = "bash";
                title = ExtractValue(item, "command") ?? "";
                var cwd = ExtractValue(item, "cwd");
                if (!string.IsNullOrEmpty(cwd)) args = "cwd=" + cwd;
            }
            else if (itemType == "fileChange")
            {
                toolName = "fileChange";
                if (item.TryGetValue("changes", out var chObj) && chObj is IEnumerable chEnum)
                {
                    foreach (var c in chEnum)
                    {
                        if (!(c is Dictionary<string, object> ch)) continue;
                        var path = ExtractValue(ch, "path");
                        if (!string.IsNullOrEmpty(path))
                            title = System.IO.Path.GetFileName(path);
                        if (ch.TryGetValue("kind", out var kindObj) &&
                            kindObj is Dictionary<string, object> kind)
                            args = "kind=" + (ExtractValue(kind, "type") ?? "");
                        break;
                    }
                }
            }
            else if (itemType == "mcpToolCall")
            {
                toolName = ExtractValue(item, "tool") ?? "";
                if (string.IsNullOrEmpty(toolName))
                    toolName = ExtractValue(item, "server") ?? "";
                if (item.TryGetValue("arguments", out var argsObj))
                {
                    args = _json.Serialize(argsObj);
                    if (args.Length > 200) args = args.Substring(0, 200);
                }
            }
            else
            {
                return null; // not a tool-call item (agentMessage/reasoning/userMessage)
            }

            if (string.IsNullOrEmpty(toolName)) toolName = itemType;
            if (string.IsNullOrEmpty(status)) status = "completed";
            var desc = toolName + "|" + status + "|" + title;
            if (!string.IsNullOrEmpty(args)) desc += "|" + args;
            return desc;
        }

        // Handles claude Task tools (TaskCreate/TaskUpdate) tool_use_result:
        //   {"task":{"id":"1","subject":"Implement feature A"}}
        // Accumulates each task into _claudeTasks and forwards the full list to the
        // UI as a todo widget (same frontend renderer as opencode's todos).
        // (Mirrors CnDelphiCodeCLI.HandleClaudeTodoResult.)
        private void HandleClaudeTodoResult(Dictionary<string, object> turObj)
        {
            try
            {
                if (turObj == null || !turObj.TryGetValue("task", out var taskObj)
                    || !(taskObj is Dictionary<string, object> task)) return;
                var id = ExtractValue(task, "id");
                if (string.IsNullOrEmpty(id)) return;
                var subject = ExtractValue(task, "subject") ?? "";
                var status = "pending";
                if (turObj.TryGetValue("status", out var st) && st != null) status = st.ToString();
                else if (task.TryGetValue("status", out var st2) && st2 != null) status = st2.ToString();

                _claudeTasks[id] = subject + "|" + status;

                // Build the todos array in the same shape the frontend understands:
                // [{"content":"...","status":"pending|in_progress|completed|cancelled","priority":"medium"}]
                var sb = new StringBuilder("[");
                var first = true;
                foreach (var kv in _claudeTasks)
                {
                    var entry = kv.Value;
                    var sep = entry.LastIndexOf('|');
                    var subj = sep >= 0 ? entry.Substring(0, sep) : entry;
                    var entryStatus = sep >= 0 ? entry.Substring(sep + 1) : "pending";
                    if (!first) sb.Append(',');
                    sb.Append("{\"content\":").Append(_json.Serialize(subj))
                      .Append(",\"status\":\"").Append(entryStatus).Append("\",\"priority\":\"medium\"}");
                    first = false;
                }
                sb.Append("]");
                OnProgress?.Invoke(new ProgressInfo { Type = "todo", Text = sb.ToString() });
            }
            catch (Exception ex)
            {
                LogManager.Error("[Claude] Todo handling failed", ex);
            }
        }

        private static string FindClaudeExe()
        {
            var candidates = new[]
            {
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "Microsoft", "WinGet", "Packages",
                    "Anthropic.ClaudeCode_Microsoft.Winget.Source_8wekyb3d8bbwe", "claude.exe"),
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                    "AppData", "Roaming", "npm", "claude.exe"),
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "npm", "claude.exe"),
            };
            foreach (var f in candidates)
                if (File.Exists(f)) return f;
            foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';'))
            {
                try
                {
                    var test = Path.Combine(dir.Trim(), "claude.exe");
                    if (File.Exists(test)) return test;
                }
                catch { }
            }
            return "claude";
        }

        // ===================== Session Event Handler =====================
        private void HandleSessionEvent(SseEvent evt, string sessionID,
            StringBuilder responseText, TaskCompletionSource<string> promptDone,
            TaskCompletionSource<string> pendingPermission)
        {
            try
            {
                var data = evt.Data;
                if (data == null) return;

                LogManager.Info($"[Session:{sessionID}] Event: {evt.Type}");

                switch (evt.Type)
                {
                    case "message.part.updated":
                        HandleMessagePart(data, responseText);
                        break;

                    case "message.updated":
                        HandleMessageUpdated(data, responseText, promptDone);
                        break;

                    case "permission.asked":
                        HandlePermissionEvent(data, pendingPermission);
                        break;

                    case "session.status":
                        string sessStatus = null;
                        if (data.ContainsKey("status"))
                        {
                            var sObj = data["status"];
                            if (sObj is string ss) sessStatus = ss;
                            else if (sObj is Dictionary<string, object> sd)
                                sessStatus = sd.ContainsKey("type") ? sd["type"]?.ToString() : null;
                        }
                        if (sessStatus == "idle")
                            promptDone.TrySetResult(responseText.ToString());
                        LogManager.Info($"[Session] Status update: {sessStatus}");
                        OnProgress?.Invoke(new ProgressInfo { Type = "status", Text = sessStatus });
                        break;

                    case "session.diff":
                        string diffContent = null;
                        if (data.ContainsKey("diff") && data["diff"] is IEnumerable diffList2)
                        {
                            var parts = new List<string>();
                            foreach (var item in diffList2)
                            {
                                if (item is Dictionary<string, object> fd)
                                {
                                    var file = ExtractValue(fd, "file") ?? "?";
                                    var add = fd.ContainsKey("additions") ? fd["additions"]?.ToString() : "0";
                                    var del = fd.ContainsKey("deletions") ? fd["deletions"]?.ToString() : "0";
                                    var patch = ExtractValue(fd, "patch");
                                    var st = ExtractValue(fd, "status");
                                    var line = $"📄 {file} (+{add}/-{del})";
                                    if (!string.IsNullOrEmpty(st)) line += $" [{st}]";
                                    parts.Add(line);
                                    if (!string.IsNullOrEmpty(patch) && patch.Length < 300)
                                        parts.Add($"  {patch.Replace("\n", "\n  ")}");
                                }
                            }
                            if (parts.Count > 0)
                                diffContent = string.Join("\n", parts);
                        }
                        if (string.IsNullOrEmpty(diffContent) && data["diff"] is string ds2)
                            diffContent = ds2;
                        if (string.IsNullOrEmpty(diffContent))
                            diffContent = ExtractValue(data, "text");
                        if (!string.IsNullOrEmpty(diffContent))
                        {
                            responseText.AppendLine(diffContent);
                            OnProgress?.Invoke(new ProgressInfo { Type = "diff", Text = diffContent });
                        }
                        break;

                    case "session.updated":
                        // Not streamed: the session snapshot can contain the
                        // echoed user message (with system prompt). The final
                        // assistant text is shown from the role-filtered
                        // message.updated / session poll instead.
                        break;

                    case "session.error":
                        var err = ExtractNested(data, "properties", "error");
                        if (!string.IsNullOrEmpty(err))
                        {
                            responseText.AppendLine($"Error: {err}");
                            OnProgress?.Invoke(new ProgressInfo { Type = "error", Text = err });
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                LogManager.Error($"[Session] Error processing {evt.Type}", ex);
            }
        }

        private void HandleMessagePart(Dictionary<string, object> data, StringBuilder responseText)
        {
            // V1: properties.part
            var part = data.ContainsKey("part")
                ? data["part"] as Dictionary<string, object>
                : (data.ContainsKey("properties") && data["properties"] is Dictionary<string, object> props
                    ? (props.ContainsKey("part") ? props["part"] as Dictionary<string, object> : null)
                    : null);

            if (part == null) return;

            var partType = ExtractValue(part, "type");
            var partId = ExtractValue(part, "id");
            LogManager.Info($"[Part] type={partType} id={partId} textLen={(ExtractValue(part, "text")?.Length ?? 0)}");

            // "text" parts are deliberately NOT streamed or accumulated: the echoed
            // user message carries the system-prompt prefix, and intermediate
            // assistant text between tool calls would override earlier output.
            // Mirrors cnwizards (CnDelphiCodeCLI.OpenCodeReadSSE), which only shows
            // reasoning/tool widgets live and the final assistant text once.
            if (partType == "text") return;

            if (partType == "tool")
            {
                var tool = ExtractValue(part, "tool");
                var status = ExtractNested(part, "state", "status");
                var label = $"Tool: {tool}";
                if (status == "running") label += " (running)";
                else if (status == "completed") label += " (completed)";
                else if (status == "error")
                {
                    var toolErr = ExtractNested(part, "state", "error");
                    label += $" (error: {toolErr})";
                }

                // Extract input arguments
                var details = new StringBuilder();
                if (part.ContainsKey("state") && part["state"] is Dictionary<string, object> st)
                {
                    if (st.ContainsKey("input") && st["input"] is Dictionary<string, object> inputDict)
                    {
                        details.AppendLine("Input:");
                        foreach (var kv in inputDict)
                        {
                            // Nested objects/arrays must be JSON-serialized; a bare
                            // ToString() would leak .NET type names like
                            // Dictionary`2[String,Object].
                            var val = kv.Value is string vs ? vs
                                : kv.Value is IEnumerable && !(kv.Value is string)
                                    ? _json.Serialize(kv.Value)
                                    : kv.Value?.ToString() ?? "";
                            details.AppendLine($"  {kv.Key}: {val}");
                        }
                    }

                    // completed → output/result
                    if (status == "completed")
                    {
                        var output = ExtractNested(part, "state", "output")
                            ?? ExtractNested(part, "state", "result");
                        if (!string.IsNullOrEmpty(output))
                        {
                            details.AppendLine("Output:");
                            details.AppendLine($"  {output}");
                        }
                    }

                    // error → error message
                    if (status == "error")
                    {
                        var toolErr = ExtractNested(part, "state", "error");
                        if (!string.IsNullOrEmpty(toolErr))
                        {
                            details.AppendLine("Error:");
                            details.AppendLine($"  {toolErr}");
                        }
                    }
                }

                OnProgress?.Invoke(new ProgressInfo
                {
                    Type = "tool",
                    Text = label,
                    Details = details.ToString(),
                    IsExpandable = details.Length > 0
                });

                if (status == "completed")
                {
                    var result = ExtractNested(part, "state", "output")
                        ?? ExtractNested(part, "state", "result");
                    if (!string.IsNullOrEmpty(result) && result.Length < 500)
                        responseText.AppendLine($"[{tool}] {result}");
                }
            }
            else if (partType == "reasoning")
            {
                var text = ExtractValue(part, "text");
                if (!string.IsNullOrEmpty(text))
                    OnProgress?.Invoke(new ProgressInfo { Type = "thinking", Text = "Thinking...", Details = text, IsExpandable = true, PartId = ExtractValue(part, "id") });
            }
        }

        private void HandleMessageUpdated(Dictionary<string, object> data,
            StringBuilder responseText, TaskCompletionSource<string> promptDone)
        {
            var info = data.ContainsKey("info") && data["info"] is Dictionary<string, object> infoDict
                ? infoDict
                : (data.ContainsKey("properties") && data["properties"] is Dictionary<string, object> props
                    ? (props.ContainsKey("info") ? props["info"] as Dictionary<string, object> : null)
                    : null);

            if (info == null) return;

            // Only collect assistant text from the final snapshot; the user
            // message parts echo the system-prompt prefix and must not appear
            // in the fallback conclusion.
            var role = ExtractValue(info, "role");

            if ((string.IsNullOrEmpty(role) || role == "assistant")
                && info.ContainsKey("parts") && info["parts"] is IEnumerable partsEnum)
            {
                foreach (var p in partsEnum)
                {
                    if (p is Dictionary<string, object> part &&
                        ExtractValue(part, "type") == "text")
                    {
                        var text = ExtractValue(part, "text");
                        if (!string.IsNullOrEmpty(text))
                            responseText.AppendLine(text);
                    }
                }
            }

            // Check if this is the assistant's final message
            if (role == "assistant" && info.ContainsKey("finish") && info["finish"] != null)
            {
                var finish = info["finish"].ToString();
                if (finish == "tool-calls")
                {
                    LogManager.Info($"[Session] Tool calls made, waiting for results...");
                    return;
                }
                LogManager.Info($"[Session] Assistant response done (finish: {finish})");
                promptDone.TrySetResult(responseText.ToString());
            }
        }

        private void HandlePermissionEvent(Dictionary<string, object> data,
            TaskCompletionSource<string> pendingPermission)
        {
            var eventData = data;
            if (data.ContainsKey("properties") && data["properties"] is Dictionary<string, object> props)
                eventData = props;

            var id = ExtractValue(eventData, "id");
            var permissionType = ExtractValue(eventData, "permission")
                ?? ExtractValue(eventData, "action") ?? "unknown";
            var patterns = "";
            if (eventData.ContainsKey("patterns") && eventData["patterns"] is IEnumerable patsEnum)
            {
                var list = new List<string>();
                foreach (var p in patsEnum) list.Add(p?.ToString() ?? "");
                patterns = string.Join(", ", list);
            }

            if (string.IsNullOrEmpty(id)) return;

            LogManager.Info($"[Permission] Asked: {permissionType} on [{patterns}] (id={id})");
            OnProgress?.Invoke(new ProgressInfo { Type = "permission", Text = $"Permission requested: {permissionType} ({patterns})" });

            // Call the permission callback on a background thread
            Task.Run(async () =>
            {
                if (OnPermissionPrompt == null)
                {
                    LogManager.Info($"[Permission] No UI handler, auto-allowing once");
                    await ReplyPermission(id, "once");
                    return;
                }

                try
                {
                    LogManager.Info($"[Permission] Asking user via overlay...");
                    var userChoice = await OnPermissionPrompt(
                        $"opencode wants to {permissionType} on {patterns}.");

                    var reply = userChoice?.ToLower() switch
                    {
                        "y" => "once",
                        "yes" => "once",
                        "once" => "once",
                        "a" => "always",
                        "always" => "always",
                        _ => "reject"
                    };

                    LogManager.Info($"[Permission] User replied: {reply}");
                    await ReplyPermission(id, reply);
                }
                catch (Exception ex)
                {
                    LogManager.Error("[Permission] Failed to process permission", ex);
                    await ReplyPermission(id, "reject");
                }
            });
        }

        private async Task ReplyPermission(string requestID, string reply)
        {
            try
            {
                var body = _json.Serialize(new Dictionary<string, object> { ["reply"] = reply });
                var resp = await _httpClient.PostAsync($"/permission/{requestID}/reply",
                    new StringContent(body, Encoding.UTF8, "application/json"));
                resp.EnsureSuccessStatusCode();
            }
            catch (Exception ex)
            {
                LogManager.Error($"[Permission] Reply failed for {requestID}", ex);
            }
        }

        // ===================== OpenCode Question Tool =====================
        // opencode's "question" tool asks the user a question mid-turn. The
        // pending questions are NOT pushed to the /api/event SSE stream the
        // session handler listens to, so they must be discovered by polling
        // GET /question and answered via the reply endpoint, letting the model
        // continue past the question tool. (Mirrors CnDelphiCodeCLI.PollOpenCodeQuestions.)
        private async Task PollQuestionsUntilDoneAsync(string sessionID, StringBuilder responseText,
            TaskCompletionSource<string> promptDone, CancellationToken cancelToken)
        {
            string lastTodoFingerprint = null;
            while (!promptDone.Task.IsCompleted && !cancelToken.IsCancellationRequested)
            {
                try
                {
                    await PollOpenCodeQuestionsAsync(sessionID, cancelToken);
                }
                catch (Exception ex)
                {
                    LogManager.Error("[CliOrchestrator] PollOpenCodeQuestions failed", ex);
                }
                try
                {
                    lastTodoFingerprint = await PollOpenCodeTodosAsync(sessionID, lastTodoFingerprint, cancelToken);
                }
                catch (Exception ex)
                {
                    LogManager.Error("[CliOrchestrator] PollOpenCodeTodos failed", ex);
                }
                try
                {
                    await PollOpenCodeCompletionAsync(sessionID, responseText, promptDone, cancelToken);
                }
                catch (Exception ex)
                {
                    LogManager.Error("[CliOrchestrator] PollOpenCodeCompletion failed", ex);
                }
                await Task.Delay(1000, cancelToken);
            }
        }

        // Fallback completion detection. opencode sometimes does NOT emit a
        // terminal SSE event (message.updated with a finish field / session.status
        // idle) after the turn is done, so the prompt would wait forever with the
        // Cancel button enabled and no final answer shown. Poll
        // GET /session/{id}/message and complete when the last assistant message
        // carries a step-finish part with reason stop/length/error.
        // (Mirrors CnDelphiCodeCLI.GetSessionFinishReason + poll loop.)
        private async Task PollOpenCodeCompletionAsync(string sessionID, StringBuilder responseText,
            TaskCompletionSource<string> promptDone, CancellationToken cancelToken)
        {
            if (_httpClient == null || promptDone.Task.IsCompleted) return;
            var resp = await _httpClient.GetAsync($"/session/{sessionID}/message", cancelToken);
            if (!resp.IsSuccessStatusCode) return;
            var body = await resp.Content.ReadAsStringAsync();
            if (string.IsNullOrEmpty(body)) return;

            var finish = GetSessionFinishReason(body);
            if (string.IsNullOrEmpty(finish)) return;
            if (finish == "tool-calls") return;

            // The turn is done. If the response text was never delivered over SSE,
            // extract it from the message parts; otherwise keep what we streamed.
            if (responseText.Length == 0)
            {
                var full = ExtractAssistantText(body);
                if (!string.IsNullOrEmpty(full))
                    responseText.Append(full);
            }
            LogManager.Info($"[CliOrchestrator] Poll detected session finish: {finish}");
            promptDone.TrySetResult(responseText.ToString());
        }

        // Returns the finish reason ("stop"/"tool-calls"/"length"/"error") from the
        // last assistant message's step-finish part, or "" if none. Scans the
        // messages array backwards (mirrors CnDelphiCodeCLI.GetSessionFinishReason).
        private static string GetSessionFinishReason(string messagesJson)
        {
            try
            {
                var parsed = _json.Deserialize<List<Dictionary<string, object>>>(messagesJson);
                if (parsed == null) return "";
                for (int i = parsed.Count - 1; i >= 0; i--)
                {
                    var msg = parsed[i];
                    if (msg == null) continue;
                    if (!msg.TryGetValue("info", out var infoObj) || !(infoObj is Dictionary<string, object> info)) continue;
                    if (ExtractValue(info, "role") != "assistant") continue;

                    if (!msg.TryGetValue("parts", out var partsObj) || !(partsObj is IEnumerable parts)) break;
                    foreach (var p in parts)
                    {
                        if (!(p is Dictionary<string, object> part)) continue;
                        if (ExtractValue(part, "type") != "step-finish") continue;
                        var reason = ExtractValue(part, "reason");
                        if (!string.IsNullOrEmpty(reason)) return reason;
                    }
                    break;
                }
            }
            catch { }
            return "";
        }

        // Extracts the text of the last assistant message from the messages array.
        private static string ExtractAssistantText(string messagesJson)
        {
            var sb = new StringBuilder();
            try
            {
                var parsed = _json.Deserialize<List<Dictionary<string, object>>>(messagesJson);
                if (parsed == null) return "";
                for (int i = parsed.Count - 1; i >= 0; i--)
                {
                    var msg = parsed[i];
                    if (msg == null) continue;
                    if (!msg.TryGetValue("info", out var infoObj) || !(infoObj is Dictionary<string, object> info)) continue;
                    if (ExtractValue(info, "role") != "assistant") continue;

                    if (!msg.TryGetValue("parts", out var partsObj) || !(partsObj is IEnumerable parts)) break;
                    foreach (var p in parts)
                    {
                        if (!(p is Dictionary<string, object> part)) continue;
                        if (ExtractValue(part, "type") == "text")
                        {
                            var text = ExtractValue(part, "text");
                            if (!string.IsNullOrEmpty(text)) sb.AppendLine(text);
                        }
                    }
                    break;
                }
            }
            catch { }
            return sb.ToString().Trim();
        }

        // Fetches the session messages and returns the final assistant message's
        // text, or "" if there is none. Retries a few times: the poll can detect
        // the step-finish before the final text parts are fully written, which
        // would otherwise return a truncated conclusion (e.g. just "完成：").
        private async Task<string> FetchFinalAssistantTextAsync(string sessionID, CancellationToken cancelToken)
        {
            string best = "";
            string last = null;
            for (int attempt = 0; attempt < 6; attempt++)
            {
                try
                {
                    if (_httpClient == null) return best;
                    var resp = await _httpClient.GetAsync($"/session/{sessionID}/message", cancelToken);
                    if (!resp.IsSuccessStatusCode) break;
                    var body = await resp.Content.ReadAsStringAsync();
                    var text = ExtractAssistantText(body);
                    if (!string.IsNullOrEmpty(text) && text.Length > best.Length)
                        best = text;
                    // Stable across two consecutive fetches -> complete.
                    if (last != null && text == last) break;
                    last = text;
                    await Task.Delay(500, cancelToken);
                }
                catch (OperationCanceledException) { break; }
                catch (Exception ex)
                {
                    LogManager.Error("[CliOrchestrator] FetchFinalAssistantText failed", ex);
                    break;
                }
            }
            return best;
        }

        private async Task<string> PollOpenCodeTodosAsync(string sessionID, string lastFingerprint,
            CancellationToken cancelToken)
        {
            // opencode's todowrite tool updates are not reliably delivered on the
            // /api/event SSE stream, so discover the todo list by polling
            // GET /session/{id}/todo. Only forward when the JSON changed so the UI
            // is not re-rendered with an identical list on every poll.
            if (_httpClient == null) return lastFingerprint;
            var resp = await _httpClient.GetAsync($"/session/{sessionID}/todo", cancelToken);
            if (!resp.IsSuccessStatusCode) return lastFingerprint;
            var body = await resp.Content.ReadAsStringAsync();
            if (string.IsNullOrEmpty(body) || body.Trim() == "[]" || body == lastFingerprint)
                return lastFingerprint;
            OnProgress?.Invoke(new ProgressInfo { Type = "todo", Text = body });
            return body;
        }

        private async Task PollOpenCodeQuestionsAsync(string sessionID, CancellationToken cancelToken)
        {
            if (_httpClient == null) return;
            var resp = await _httpClient.GetAsync("/question", cancelToken);
            resp.EnsureSuccessStatusCode();
            var body = await resp.Content.ReadAsStringAsync();
            if (string.IsNullOrEmpty(body) || body == "[]") return;

            var parsed = _json.Deserialize<List<Dictionary<string, object>>>(body);
            if (parsed == null) return;

            foreach (var item in parsed)
            {
                // Only answer questions owned by the active session; questions from
                // other sessions on the same server are left for whoever owns them.
                var owner = ExtractValue(item, "sessionID");
                if (owner == null)
                {
                    // Format fallback: scan the raw item for the session id
                    // (mirrors CnDelphiCodeCLI's substring match).
                    var itemJson = _json.Serialize(item);
                    if (itemJson == null || !itemJson.Contains("\"" + sessionID + "\"")) continue;
                }
                else if (owner != sessionID)
                {
                    continue;
                }
                await HandleOpenCodeQuestionAsync(item, cancelToken);
            }
        }

        private async Task HandleOpenCodeQuestionAsync(Dictionary<string, object> req, CancellationToken cancelToken)
        {
            var requestId = ExtractValue(req, "id");
            if (string.IsNullOrEmpty(requestId)) return;
            if (!req.TryGetValue("questions", out var qObj) || !(qObj is IEnumerable qEnum)) return;

            var questions = new List<QuestionInfo>();
            foreach (var q in qEnum)
            {
                if (!(q is Dictionary<string, object> qd)) continue;
                var qi = new QuestionInfo
                {
                    Id = ExtractValue(qd, "id"),
                    Header = ExtractValue(qd, "header"),
                    Question = ExtractValue(qd, "question"),
                    Custom = true
                };
                if (qd.TryGetValue("multiple", out var m) && m is bool mb) qi.Multiple = mb;
                if (qd.TryGetValue("custom", out var c) && c is bool cb) qi.Custom = cb;
                if (qd.TryGetValue("options", out var oObj) && oObj is IEnumerable oEnum)
                {
                    qi.Options = new List<QuestionOptionInfo>();
                    foreach (var o in oEnum)
                    {
                        if (!(o is Dictionary<string, object> od)) continue;
                        qi.Options.Add(new QuestionOptionInfo
                        {
                            Label = ExtractValue(od, "label"),
                            Description = ExtractValue(od, "description")
                        });
                    }
                }
                questions.Add(qi);
            }
            if (questions.Count == 0) return;

            LogManager.Info($"[CliOrchestrator] Question asked: {requestId} ({questions.Count} question(s))");

            List<List<string>> answers = null;
            if (OnQuestionPrompt != null)
            {
                try
                {
                    var promptTask = OnQuestionPrompt(questions);
                    var completed = await Task.WhenAny(promptTask, Task.Delay(Timeout.Infinite, cancelToken));
                    if (completed == promptTask)
                        answers = await promptTask;
                    else
                        return; // prompt was cancelled while the user was answering
                }
                catch (Exception ex)
                {
                    LogManager.Error("[CliOrchestrator] Question prompt handler failed", ex);
                }
            }

            if (answers != null)
            {
                var replyBody = BuildQuestionReplyBody(answers);
                LogManager.Info($"[CliOrchestrator] Sending question reply for {requestId}: {replyBody}");
                var resp = await _httpClient.PostAsync($"/question/{requestId}/reply",
                    new StringContent(replyBody, Encoding.UTF8, "application/json"));
                LogManager.Info($"[CliOrchestrator] Question reply status: {resp.StatusCode}");
            }
            else
            {
                LogManager.Info($"[CliOrchestrator] Rejecting question {requestId}");
                var resp = await _httpClient.PostAsync($"/question/{requestId}/reject",
                    new StringContent("", Encoding.UTF8, "application/json"));
                LogManager.Info($"[CliOrchestrator] Question reject status: {resp.StatusCode}");
            }
        }

        private static string BuildQuestionReplyBody(List<List<string>> answers)
        {
            // Payload: {"answers":[["label1","label2"],["label3"]]} — one entry
            // per question, each entry is the array of selected labels.
            var sb = new StringBuilder("{\"answers\":[");
            if (answers != null)
            {
                for (int i = 0; i < answers.Count; i++)
                {
                    if (i > 0) sb.Append(',');
                    sb.Append('[');
                    var list = answers[i];
                    if (list != null)
                    {
                        for (int j = 0; j < list.Count; j++)
                        {
                            if (j > 0) sb.Append(',');
                            sb.Append(_json.Serialize(list[j] ?? ""));
                        }
                    }
                    sb.Append(']');
                }
            }
            sb.Append("]}");
            return sb.ToString();
        }

        // ===================== Helpers =====================
        private static string CleanResponse(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return System.Text.RegularExpressions.Regex.Replace(text, @"\x1B\[[0-?]*[ -/]*[@-~]", "").Trim();
        }

        private static string ExtractValue(Dictionary<string, object> dict, string key)
        {
            if (dict?.ContainsKey(key) == true && dict[key] is string s)
                return s;
            return null;
        }

        private static bool TryExtractDisplayInfo(string type, Dictionary<string, object> data, out ProgressInfo info)
        {
            info = null;
            if (data == null || type == "permission.asked" || type == "heartbeat")
                return false;

            string text = null;
            switch (type)
            {
                case "session.status":
                    if (data.ContainsKey("status"))
                    {
                        var sObj = data["status"];
                        if (sObj is string ss) text = ss;
                        else if (sObj is Dictionary<string, object> sd)
                            text = sd.ContainsKey("type") ? sd["type"]?.ToString() : null;
                    }
                    if (!string.IsNullOrEmpty(text))
                    {
                        info = new ProgressInfo { Type = "status", Text = text };
                        return true;
                    }
                    break;

                case "session.diff":
                    if (data.ContainsKey("diff") && data["diff"] is IEnumerable diffList)
                    {
                        var parts = new List<string>();
                        foreach (var item in diffList)
                        {
                            if (item is Dictionary<string, object> fd)
                            {
                                var file = ExtractValue(fd, "file") ?? "?";
                                var add = fd.ContainsKey("additions") ? fd["additions"]?.ToString() : "0";
                                var del = fd.ContainsKey("deletions") ? fd["deletions"]?.ToString() : "0";
                                var patch = ExtractValue(fd, "patch");
                                var st = ExtractValue(fd, "status");
                                var line = $"📄 {file} (+{add}/-{del})";
                                if (!string.IsNullOrEmpty(st)) line += $" [{st}]";
                                parts.Add(line);
                                if (!string.IsNullOrEmpty(patch) && patch.Length < 300)
                                    parts.Add($"  {patch.Replace("\n", "\n  ")}");
                            }
                        }
                        if (parts.Count > 0)
                        {
                            info = new ProgressInfo { Type = "diff", Text = string.Join("\n", parts) };
                            return true;
                        }
                    }
                    if (data.ContainsKey("diff") && data["diff"] is string ds && !string.IsNullOrEmpty(ds))
                    {
                        info = new ProgressInfo { Type = "diff", Text = ds };
                        return true;
                    }
                    // Fallback: try "text" field
                    text = ExtractValue(data, "text");
                    if (!string.IsNullOrEmpty(text))
                    {
                        info = new ProgressInfo { Type = "diff", Text = text };
                        return true;
                    }
                    break;

                case "session.error":
                    if (data.ContainsKey("error"))
                    {
                        var eObj = data["error"];
                        if (eObj is string es) text = es;
                        else if (eObj is Dictionary<string, object> ed)
                            text = ExtractValue(ed, "message") ?? ExtractValue(ed, "text");
                    }
                    if (string.IsNullOrEmpty(text))
                        text = ExtractNested(data, "properties", "error");
                    if (!string.IsNullOrEmpty(text))
                    {
                        info = new ProgressInfo { Type = "error", Text = text };
                        return true;
                    }
                    break;

                case "session.updated":
                case "message.updated":
                    // Not streamed for foreign sessions either: the snapshot
                    // includes the echoed user/system prompt. The owning session
                    // handler shows the assistant text itself.
                    break;
            }

            info = null;
            return false;
        }

        private static string ExtractNested(Dictionary<string, object> dict, params string[] keys)
        {
            if (dict == null || keys.Length == 0) return null;
            object current = dict;
            for (int i = 0; i < keys.Length; i++)
            {
                if (current is Dictionary<string, object> d && d.ContainsKey(keys[i]))
                {
                    if (i == keys.Length - 1) return d[keys[i]]?.ToString();
                    current = d[keys[i]];
                }
                else return null;
            }
            return null;
        }

        private void LogInteraction(string entry)
        {
            try
            {
                Directory.CreateDirectory(_interactionLogDir);
                var file = Path.Combine(_interactionLogDir, $"interactions-{DateTime.Now:yyyy-MM-dd}.log");
                lock (_logLock)
                {
                    File.AppendAllText(file,
                        $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff}{Environment.NewLine}{entry}{Environment.NewLine}---{Environment.NewLine}",
                        Encoding.UTF8);
                }
            }
            catch { }
        }

        public void Dispose()
        {
            // Instance cleanup (server is static/shared)
        }
    }
}
