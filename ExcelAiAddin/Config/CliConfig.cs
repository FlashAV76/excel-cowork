using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Config
{
    public class CliInfo
    {
        public string Name { get; set; }
        public string DisplayName { get; set; }
        public string ExePath { get; set; }
        public string RunCommand { get; set; }
        public string McpConfigPath { get; set; }
        public string McpConfigFormat { get; set; } // "opencode" or "claude" or "codex"
        public bool Available => !string.IsNullOrEmpty(ExePath)
            && (File.Exists(ExePath) || ExePath.IndexOf(Path.DirectorySeparatorChar) < 0);
    }

    public class ModelInfo
    {
        public string Provider { get; set; }
        public string ModelId { get; set; }
        public string Name { get; set; }
        public override string ToString() => $"{Provider}/{ModelId} ({Name})";
    }

    public static class CliConfig
    {
        private static readonly string _configDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ExcelAiAddin");

        private static readonly string _configFile = Path.Combine(_configDir, "cli-config.json");
        private static readonly string _appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
        private static readonly string _localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        private static readonly string _userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);

        private static CliInfo _current;
        private static string _modelProvider;
        private static string _modelId;
        private static readonly Dictionary<string, string> _modelMap = new Dictionary<string, string>();
        private static readonly object _lock = new object();
        private static readonly JavaScriptSerializer _json = new JavaScriptSerializer();

        public static readonly CliInfo[] AvailableClis = new[]
        {
            new CliInfo
            {
                Name = "opencode",
                DisplayName = "opencode",
                ExePath = FindOpenCode(),
                RunCommand = "run",
                McpConfigPath = Path.Combine(_userProfile, ".config", "opencode", "opencode.jsonc"),
                McpConfigFormat = "opencode"
            },
            new CliInfo
            {
                Name = "claude",
                DisplayName = "Claude Code",
                ExePath = FindClaude(),
                RunCommand = "",
                McpConfigPath = Path.Combine(_userProfile, ".claude.json"),
                McpConfigFormat = "claude"
            },
            new CliInfo
            {
                Name = "codex",
                DisplayName = "Codex CLI",
                ExePath = FindCodex(),
                RunCommand = "",
                McpConfigPath = Path.Combine(_userProfile, ".codex", "config.toml"),
                McpConfigFormat = "codex"
            }
        };

        public static CliInfo Current
        {
            get
            {
                if (_current == null)
                    _current = Load();
                return _current;
            }
            set
            {
                _current = value;
                Save();
            }
        }

        public static string ModelProvider
        {
            get => _modelProvider;
            set { _modelProvider = value; Save(); }
        }

        public static string ModelID
        {
            get => _modelId;
            set { _modelId = value; Save(); }
        }

        private static CliInfo Load()
        {
            try
            {
                if (File.Exists(_configFile))
                {
                    var json = File.ReadAllText(_configFile);
                    var dict = _json.Deserialize<Dictionary<string, object>>(json);
                    if (dict != null)
                    {
                        if (dict.ContainsKey("cli"))
                        {
                            var name = dict["cli"]?.ToString();
                            foreach (var c in AvailableClis)
                                if (c.Name == name) { _current = c; break; }
                        }
                        if (dict.ContainsKey("model") && dict["model"] is Dictionary<string, object> modelObj)
                        {
                            _modelProvider = modelObj.ContainsKey("provider") ? modelObj["provider"]?.ToString() : null;
                            _modelId = modelObj.ContainsKey("id") ? modelObj["id"]?.ToString() : null;
                        }
                        if (dict.ContainsKey("models") && dict["models"] is Dictionary<string, object> modelsObj)
                        {
                            _modelMap.Clear();
                            foreach (var kv in modelsObj)
                                if (kv.Value != null)
                                    _modelMap[kv.Key] = kv.Value.ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[CliConfig] Load failed", ex);
            }
            return _current ?? AvailableClis[0];
        }

        private static void Save()
        {
            try
            {
                Directory.CreateDirectory(_configDir);
                var dict = new Dictionary<string, object>
                {
                    ["cli"] = _current?.Name ?? "opencode"
                };
                if (!string.IsNullOrEmpty(_modelProvider) || !string.IsNullOrEmpty(_modelId))
                {
                    dict["model"] = new Dictionary<string, object>
                    {
                        ["provider"] = _modelProvider ?? "",
                        ["id"] = _modelId ?? ""
                    };
                }
                if (_modelMap.Count > 0)
                {
                    var modelsObj = new Dictionary<string, object>();
                    foreach (var kv in _modelMap)
                        modelsObj[kv.Key] = kv.Value;
                    dict["models"] = modelsObj;
                }
                lock (_lock)
                {
                    File.WriteAllText(_configFile, _json.Serialize(dict));
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("[CliConfig] Save failed", ex);
            }
        }

        public static string GetModel(string backend, string provider)
        {
            if (string.IsNullOrEmpty(backend) || string.IsNullOrEmpty(provider)) return null;
            return _modelMap.TryGetValue(ModelKey(backend, provider), out var id) ? id : null;
        }

        public static void SetModel(string backend, string provider, string modelId)
        {
            if (string.IsNullOrEmpty(backend) || string.IsNullOrEmpty(provider) || string.IsNullOrEmpty(modelId))
                return;
            _modelMap[ModelKey(backend, provider)] = modelId;
            Save();
        }

        // Returns the last saved model entry for a backend as "provider=modelID",
        // or "" if none. Keys are "backend.provider"; the last matching key wins so
        // switching backends restores each backend's last model independently of the
        // global ModelProvider/ModelID (which only hold the most recent selection).
        public static string GetSavedModelEntry(string backend)
        {
            if (string.IsNullOrEmpty(backend)) return "";
            var prefix = backend + ".";
            string provider = null;
            string modelId = null;
            lock (_lock)
            {
                foreach (var kv in _modelMap)
                {
                    if (kv.Key.StartsWith(prefix, StringComparison.Ordinal))
                    {
                        provider = kv.Key.Substring(prefix.Length);
                        modelId = kv.Value;
                    }
                }
            }
            return string.IsNullOrEmpty(provider) ? "" : $"{provider}={modelId}";
        }

        private static string ModelKey(string backend, string provider) => $"{backend}.{provider}";

        // ===================== CLI Detection =====================
        private static string FindOpenCode()
        {
            var candidates = new[]
            {
                Path.Combine(_localAppData, "Programs", "opencode", "opencode.cmd"),
                Path.Combine(_appData, "npm", "opencode.cmd"),
                Path.Combine(_appData, "npm", "node_modules", "opencode-ai", "bin", "opencode.exe")
            };
            foreach (var c in candidates)
                if (File.Exists(c)) return c;
            return FindOnPath("opencode.cmd") ?? FindOnPath("opencode") ?? "opencode";
        }

        private static string FindClaude()
        {
            var candidates = new[]
            {
                Path.Combine(_localAppData, "Microsoft", "WinGet", "Packages",
                    "Anthropic.ClaudeCode_Microsoft.Winget.Source_8wekyb3d8bbwe", "claude.exe"),
                Path.Combine(_appData, "npm", "claude.exe"),
                Path.Combine(_userProfile, "AppData", "Roaming", "npm", "claude.exe")
            };
            foreach (var c in candidates)
                if (File.Exists(c)) return c;
            return FindOnPath("claude.exe") ?? "claude";
        }

        private static string FindCodex()
        {
            var candidates = new[]
            {
                Path.Combine(_userProfile, ".codex", "codex.exe"),
                Path.Combine(_userProfile, ".codex", "codex"),
                Path.Combine(_localAppData, "OpenAI", "Codex", "bin", "codex.exe"),
                Path.Combine(_localAppData, "Programs", "OpenAI", "Codex", "bin", "codex.exe"),
                Path.Combine(_appData, "Python", "Scripts", "codex.exe"),
                Path.Combine(_appData, "npm", "codex.exe")
            };
            foreach (var c in candidates)
                if (File.Exists(c)) return c;
            return FindOnPath("codex.exe") ?? "codex";
        }

        private static string FindOnPath(string exeName)
        {
            foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';'))
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(dir)) continue;
                    var test = Path.Combine(dir.Trim(), exeName);
                    if (File.Exists(test)) return test;
                }
                catch { }
            }
            return null;
        }

        // ===================== MCP proxy =====================
        // Resolves the stdio→HTTP bridge the CLIs launch to reach the in-process
        // Excel MCP server. Prefers the per-user copy
        // (%LOCALAPPDATA%\ExcelAiAddin\mcp-proxy.exe) so the command stored in the
        // CLI config survives upgrades; falls back to the copy shipped next to the
        // add-in (installed under Program Files) and seeds the per-user copy.
        public static string ResolveMcpProxyPath()
        {
            var userDir = Path.Combine(_localAppData, "ExcelAiAddin");
            var userProxy = Path.Combine(userDir, "mcp-proxy.exe");
            try
            {
                if (File.Exists(userProxy)) return userProxy;

                var installedDir = Path.GetDirectoryName(typeof(CliConfig).Assembly.Location);
                var installedProxy = string.IsNullOrEmpty(installedDir)
                    ? null
                    : Path.Combine(installedDir, "mcp-proxy.exe");
                if (installedProxy != null && File.Exists(installedProxy))
                {
                    Directory.CreateDirectory(userDir);
                    File.Copy(installedProxy, userProxy, true);
                    LogManager.Info($"[CliConfig] Copied MCP proxy to {userProxy}");
                    return userProxy;
                }

                LogManager.Warn($"[CliConfig] MCP proxy not found (checked {userProxy} and {installedProxy})");
            }
            catch (Exception ex)
            {
                LogManager.Error("[CliConfig] Failed to resolve MCP proxy", ex);
            }
            return userProxy;
        }

        // ===================== MCP Registration =====================
        public static string RegisterMcpWithCurrentCli(int port, string mcpProxyPath)
        {
            var cli = Current;
            try
            {
                switch (cli.McpConfigFormat)
                {
                    case "opencode":
                        RegisterWithOpenCode(cli.McpConfigPath, mcpProxyPath);
                        return $"opencode -> {cli.McpConfigPath}";
                    case "claude":
                        RegisterWithClaude(cli.ExePath, mcpProxyPath);
                        return $"claude -> {cli.McpConfigPath}";
                    case "codex":
                        RegisterWithCodex(cli.ExePath, mcpProxyPath);
                        return $"codex -> {cli.McpConfigPath}";
                }
            }
            catch (Exception ex)
            {
                LogManager.Error($"Failed to register MCP with {cli.DisplayName}", ex);
                throw;
            }
            return "";
        }

        public static bool IsMcpRegistered(CliInfo cli = null)
        {
            cli = cli ?? Current;
            try
            {
                if (!File.Exists(cli.McpConfigPath))
                    return false;
                var content = File.ReadAllText(cli.McpConfigPath);
                switch (cli.McpConfigFormat)
                {
                    case "opencode":
                        return content.Contains("excel-ai");
                    case "claude":
                        return content.Contains("mcpServers") && content.Contains("excel-ai");
                    case "codex":
                        return content.Contains("excel-ai");
                }
            }
            catch { }
            return false;
        }

        private static void RegisterWithOpenCode(string configPath, string proxyPath)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(configPath));
            lock (_lock)
            {
                var root = new Dictionary<string, object>();
                if (File.Exists(configPath))
                {
                    var raw = File.ReadAllText(configPath);
                    // opencode.jsonc is JSONC (comments). Strip comments before parsing.
                    var stripped = StripJsonComments(raw);
                    try
                    {
                        var existing = _json.Deserialize<Dictionary<string, object>>(stripped);
                        if (existing != null) root = existing;
                    }
                    catch (Exception ex)
                    {
                        LogManager.Warn($"[CliConfig] opencode.jsonc parse failed (falling back to fresh): {ex.Message}");
                    }
                }

                var command = proxyPath.EndsWith(".cmd", StringComparison.OrdinalIgnoreCase)
                    ? (object)new[] { "cmd", "/c", proxyPath }
                    : (object)new[] { proxyPath };

                if (root.TryGetValue("mcp", out var mcpVal) && mcpVal is Dictionary<string, object> mcp)
                    mcp["excel-ai"] = new Dictionary<string, object>
                    {
                        ["type"] = "local",
                        ["command"] = command,
                        ["timeout"] = 15000
                    };
                else
                    root["mcp"] = new Dictionary<string, object>
                    {
                        ["excel-ai"] = new Dictionary<string, object>
                        {
                            ["type"] = "local",
                            ["command"] = command,
                            ["timeout"] = 15000
                        }
                    };

                File.WriteAllText(configPath, BeautifyJson(_json.Serialize(root)));
            }
            LogManager.Info($"Registered MCP with opencode at {configPath}");
        }

        private static void RegisterWithClaude(string claudePath, string proxyPath)
        {
            // Claude Code has a native `claude mcp add` command (like codex).
            // `mcp add` fails with "already exists" if the server was added before,
            // so remove it first (ignore the result) then add.
            RunCliCommand(claudePath, "mcp remove excel-ai");
            var (exit, stdout, stderr) = RunCliCommand(claudePath,
                $"mcp add --scope user excel-ai -- cmd /c \"{proxyPath}\"");
            if (exit != 0)
                throw new Exception($"claude mcp add failed (exit={exit}): {TrimOutput(stderr + " " + stdout)}");
            LogManager.Info("Registered MCP with claude via `claude mcp add`");
        }

        private static void RegisterWithCodex(string codexPath, string proxyPath)
        {
            var (exit, stdout, stderr) = RunCliCommand(codexPath,
                $"mcp add excel-ai -- cmd /c \"{proxyPath}\"");
            if (exit != 0)
                throw new Exception($"codex mcp add failed (exit={exit}): {TrimOutput(stderr + " " + stdout)}");
            LogManager.Info("Registered MCP with codex via `codex mcp add`");
        }

        // Runs a CLI command, capturing stdout/stderr concurrently (avoids the
        // classic ReadToEnd pipe-buffer deadlock), with a timeout so registration
        // never hangs the UI forever.
        private static (int ExitCode, string Stdout, string Stderr) RunCliCommand(
            string exePath, string arguments, int timeoutMs = 30000)
        {
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = exePath,
                    Arguments = arguments,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };
                using (var proc = Process.Start(psi))
                {
                    var stdoutTask = proc.StandardOutput.ReadToEndAsync();
                    var stderrTask = proc.StandardError.ReadToEndAsync();

                    if (!proc.WaitForExit(timeoutMs))
                    {
                        try { proc.Kill(); } catch { }
                        LogManager.Warn($"[CliConfig] {exePath} {arguments} timed out after {timeoutMs}ms");
                        return (-1, stdoutTask.Result ?? "", stderrTask.Result ?? "");
                    }

                    Task.WaitAll(stdoutTask, stderrTask);
                    var stdout = stdoutTask.Result ?? "";
                    var stderr = stderrTask.Result ?? "";
                    LogManager.Info($"[CliConfig] {exePath} {arguments} -> exit={proc.ExitCode}");
                    if (proc.ExitCode != 0)
                        LogManager.Warn($"[CliConfig] stderr: {stderr}");
                    return (proc.ExitCode, stdout, stderr);
                }
            }
            catch (Exception ex)
            {
                LogManager.Error($"[CliConfig] Failed to run {exePath}", ex);
                return (-1, "", ex.Message);
            }
        }

        private static string TrimOutput(string s, int maxLen = 400)
        {
            s = (s ?? "").Trim();
            if (s.Length > maxLen)
                s = s.Substring(0, maxLen) + "...";
            return s;
        }

        // ===================== Helpers =====================
        /// <summary>
        /// Remove JSONC-style comments (// line and /* block */) from text.
        /// Respects string literals so "http://..." inside strings is not mangled.
        /// </summary>
        public static string StripJsonComments(string s)
        {
            var sb = new StringBuilder(s.Length);
            bool inString = false;
            int i = 0;
            int len = s.Length;
            while (i < len)
            {
                char c = s[i];
                if (inString)
                {
                    sb.Append(c);
                    if (c == '\\' && i + 1 < len) { sb.Append(s[i + 1]); i++; }
                    else if (c == '"') inString = false;
                    i++;
                    continue;
                }
                if (c == '/' && i + 1 < len && s[i + 1] == '/')
                {
                    while (i < len && s[i] != '\n' && s[i] != '\r') i++;
                }
                else if (c == '/' && i + 1 < len && s[i + 1] == '*')
                {
                    i += 2;
                    while (i + 1 < len && !(s[i] == '*' && s[i + 1] == '/')) i++;
                    i += 2;
                }
                else
                {
                    if (c == '"') inString = true;
                    sb.Append(c);
                    i++;
                }
            }
            return sb.ToString();
        }

        private static string BeautifyJson(string json)
        {
            int indent = 0;
            var result = "";
            var inString = false;
            for (int i = 0; i < json.Length; i++)
            {
                var c = json[i];
                if (c == '"' && (i == 0 || json[i - 1] != '\\')) inString = !inString;
                if (!inString)
                {
                    if (c == '{' || c == '[') { result += c + "\n" + new string(' ', (indent + 1) * 2); indent++; continue; }
                    if (c == '}' || c == ']') { indent--; result += "\n" + new string(' ', indent * 2) + c; continue; }
                    if (c == ',') { result += ",\n" + new string(' ', indent * 2); continue; }
                    if (c == ':') { result += ": "; continue; }
                }
                result += c;
            }
            return result;
        }
    }
}
