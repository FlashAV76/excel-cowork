using System;
using System.IO;
using System.Web.Script.Serialization;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Config
{
    public static class BackendDiscovery
    {
        private static readonly string _configDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "ExcelAiAddin");

        private static readonly string _configFile = Path.Combine(_configDir, "mcp-config.json");

        private static readonly string _opencodeConfigDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".config", "opencode");

        private static readonly string _opencodeConfigFile = Path.Combine(
            _opencodeConfigDir, "opencode.jsonc");

        private static readonly object _lock = new object();

        public static void WriteConfig(int port)
        {
            try
            {
                Directory.CreateDirectory(_configDir);
                var config = $"{{\"mcpServerUrl\":\"http://localhost:{port}\"}}";
                File.WriteAllText(_configFile, config);
            }
            catch (Exception ex)
            {
                LogManager.Error("Failed to write MCP config", ex);
            }
        }

        public static void RegisterWithOpenCode(int port)
        {
            try
            {
                if (!Directory.Exists(_opencodeConfigDir))
                {
                    LogManager.Info("opencode config directory not found, skipping MCP registration");
                    return;
                }

                lock (_lock)
                {
                    // The MCP proxy that bridges opencode's stdio to the in-process
                    // Excel MCP server (http://localhost:{port}/mcp). Must point to
                    // the compiled mcp-proxy.exe (not the old node mcp-proxy.js,
                    // which no longer exists) or opencode cannot launch it.
                    var proxyExe = CliConfig.ResolveMcpProxyPath();

                    var mcpEntry = new
                    {
                        mcp = new
                        {
                            excel_ai = new
                            {
                                type = "local",
                                command = new[] { proxyExe },
                                timeout = 10000
                            }
                        }
                    };

                    var serializer = new JavaScriptSerializer();
                    var json = serializer.Serialize(mcpEntry);
                    json = json.Replace("\"excel_ai\"", "\"excel-ai\"");
                    json = BeautifyJson(json);

                    string existingContent = "";
                    bool hasExisting = false;

                    if (File.Exists(_opencodeConfigFile))
                    {
                        existingContent = File.ReadAllText(_opencodeConfigFile).Trim();
                        if (existingContent.Length > 1)
                            hasExisting = true;
                    }

                    string newContent;
                    if (hasExisting && existingContent.StartsWith("{"))
                    {
                        var existingObj = serializer.Deserialize<System.Collections.Generic.Dictionary<string, object>>(existingContent);
                        existingObj["mcp"] = serializer.Deserialize<object>(
                            serializer.Serialize(mcpEntry.mcp));

                        newContent = serializer.Serialize(existingObj);
                        newContent = newContent.Replace("\"excel_ai\"", "\"excel-ai\"");
                        newContent = BeautifyJson(newContent);
                    }
                    else
                    {
                        newContent = json;
                    }

                    File.WriteAllText(_opencodeConfigFile, newContent);
                    LogManager.Info("Excel MCP server registered in opencode config");
                }
            }
            catch (Exception ex)
            {
                LogManager.Error("Failed to register MCP server with opencode", ex);
            }
        }

        private static string BeautifyJson(string json)
        {
            int indent = 0;
            var result = "";
            var inString = false;

            for (int i = 0; i < json.Length; i++)
            {
                var c = json[i];

                if (c == '"' && (i == 0 || json[i - 1] != '\\'))
                    inString = !inString;

                if (!inString)
                {
                    if (c == '{' || c == '[')
                    {
                        result += c + "\n" + new string(' ', (indent + 1) * 2);
                        indent++;
                        continue;
                    }
                    if (c == '}' || c == ']')
                    {
                        indent--;
                        result += "\n" + new string(' ', indent * 2) + c;
                        continue;
                    }
                    if (c == ',')
                    {
                        result += ",\n" + new string(' ', indent * 2);
                        continue;
                    }
                    if (c == ':')
                    {
                        result += ": ";
                        continue;
                    }
                }

                result += c;
            }

            return result;
        }
    }
}
