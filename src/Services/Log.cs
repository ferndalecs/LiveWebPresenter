using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace LiveWebPresenter.Services
{
    /// <summary>
    /// Optional diagnostic log (Settings → "Write diagnostic log"). Callers must pass URLs through
    /// <see cref="Security.UrlRedactor"/>; page contents, cookies and passwords are never logged.
    /// </summary>
    public static class Log
    {
        private const long MaxFileBytes = 2 * 1024 * 1024;
        private const int KeepFiles = 5;
        private static readonly object Gate = new object();

        public static bool Enabled { get; set; }
        /// <summary>Set LIVEWEB_LOG=1 to force logging on (support scenarios).</summary>
        public static bool ForcedByEnvironment => Environment.GetEnvironmentVariable("LIVEWEB_LOG") == "1";

        public static string CurrentFile => Path.Combine(AppPaths.Logs, "liveweb-" + DateTime.Now.ToString("yyyyMMdd") + ".log");

        public static void Info(string message) => Write("INFO ", message, null);
        public static void Warn(string message) => Write("WARN ", message, null);
        public static void Error(string message, Exception ex = null) => Write("ERROR", message, ex);

        private static void Write(string level, string message, Exception ex)
        {
            if (!Enabled) return;
            try
            {
                var sb = new StringBuilder();
                sb.Append(DateTime.Now.ToString("HH:mm:ss.fff")).Append(' ').Append(level).Append(" [T")
                  .Append(Thread.CurrentThread.ManagedThreadId).Append("] ").Append(message);
                if (ex != null) sb.Append(" | ").Append(ex.GetType().Name).Append(": ").Append(ex.Message).Append(Environment.NewLine).Append(ex.StackTrace);
                sb.AppendLine();
                lock (Gate)
                {
                    string file = CurrentFile;
                    var fi = new FileInfo(file);
                    if (fi.Exists && fi.Length > MaxFileBytes)
                        File.Move(file, Path.Combine(AppPaths.Logs, "liveweb-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".log"));
                    File.AppendAllText(file, sb.ToString(), Encoding.UTF8);
                }
                Prune();
            }
            catch { /* logging must never break the add-in */ }
        }

        private static DateTime _lastPrune;
        private static void Prune()
        {
            if ((DateTime.UtcNow - _lastPrune).TotalMinutes < 30) return;
            _lastPrune = DateTime.UtcNow;
            foreach (var f in new DirectoryInfo(AppPaths.Logs).GetFiles("liveweb-*.log").OrderByDescending(f => f.LastWriteTimeUtc).Skip(KeepFiles))
            {
                try { f.Delete(); } catch { }
            }
        }
    }
}
