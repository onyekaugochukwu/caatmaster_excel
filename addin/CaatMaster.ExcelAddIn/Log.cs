using System;
using System.IO;

namespace CaatMaster.ExcelAddIn
{
    /// <summary>Plain-text logs under %LOCALAPPDATA%\CaatMaster\logs.</summary>
    internal static class Log
    {
        private static readonly object Gate = new object();

        public static string Folder
        {
            get
            {
                var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CaatMaster", "logs");
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        public static string AddInLogPath => Path.Combine(Folder, "addin.log");
        public static string EngineLogPath => Path.Combine(Folder, "engine.log");

        public static void Info(string message) => Write("INFO", message);
        public static void Error(string message, Exception ex = null) => Write("ERROR", ex == null ? message : message + Environment.NewLine + ex);

        public static void Engine(string line)
        {
            Append(EngineLogPath, line);
        }

        private static void Write(string level, string message)
        {
            Append(AddInLogPath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} {level} {message}");
        }

        private static void Append(string path, string line)
        {
            try
            {
                lock (Gate)
                {
                    File.AppendAllText(path, line + Environment.NewLine);
                }
            }
            catch
            {
                // Logging must never break Excel.
            }
        }
    }
}
