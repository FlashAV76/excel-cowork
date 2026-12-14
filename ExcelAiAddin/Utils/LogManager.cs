using System;
using System.IO;

namespace ExcelAiAddin.Utils
{
    public static class LogManager
    {
        private static readonly string _logDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ExcelAiAddin", "logs");

        private static readonly object _lock = new object();

        public static void Info(string message)
        {
            WriteLog("INFO", message);
        }

        public static void Error(string message, Exception ex = null)
        {
            WriteLog("ERROR", $"{message} {(ex != null ? ex.ToString() : "")}");
        }

        public static void Warn(string message)
        {
            WriteLog("WARN", message);
        }

        private static void WriteLog(string level, string message)
        {
            try
            {
                Directory.CreateDirectory(_logDir);
                var filePath = Path.Combine(_logDir, $"log-{DateTime.Now:yyyy-MM-dd}.txt");
                lock (_lock)
                {
                    File.AppendAllText(filePath,
                        $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [{level}] {message}{Environment.NewLine}");
                }
            }
            catch
            {
            }
        }
    }
}
