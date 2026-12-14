using System;
using System.Configuration;
using ExcelAiAddin.Utils;

namespace ExcelAiAddin.Config
{
    public static class SettingsManager
    {
        public static int LoadPort()
        {
            try
            {
                var portStr = ConfigurationManager.AppSettings["McpPort"];
                if (int.TryParse(portStr, out int port) && port > 0 && port < 65536)
                    return port;
            }
            catch (Exception ex)
            {
                LogManager.Warn($"Failed to load port from config: {ex.Message}");
            }
            return 52000;
        }
    }
}
