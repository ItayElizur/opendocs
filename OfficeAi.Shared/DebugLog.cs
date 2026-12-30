using System;
using System.IO;

namespace OfficeAi.Shared
{
    // Plain-text, append-only log for manually reproducing bugs, written to a
    // fixed %TEMP% path. Deliberately not wired into every tool call - only
    // where a specific bug needs step-by-step COM call tracing. See
    // DebugLog.cs.md.
    public static class DebugLog
    {
        public static readonly string LogPath = Path.Combine(Path.GetTempPath(), "OpenDocsDebug.log");
        private static readonly object Lock = new object();

        // The log is deleted and started again once it passes this size, so it never grows without bound.
        private const long MaxBytes = 1000000;

        // Tool inputs contain document text, so they are logged only when OPENDOCS_DEBUG_INPUTS=1 is set.
        public static readonly bool LogToolInputs = Environment.GetEnvironmentVariable("OPENDOCS_DEBUG_INPUTS") == "1";

        public static void Write(string message)
        {
            try
            {
                lock (Lock)
                {
                    var info = new FileInfo(LogPath);
                    if (info.Exists && info.Length > MaxBytes) File.Delete(LogPath);
                    File.AppendAllText(LogPath, DateTime.Now.ToString("HH:mm:ss.fff") + " " + message + Environment.NewLine);
                }
            }
            catch { /* logging must never break the tool it's diagnosing */ }
        }

        // Logs an exception that nothing caught, then lets it carry on (this does not swallow it). One line pair per
        // crash, so it costs nothing until something goes wrong.
        public static void HookUnhandled() { AppDomain.CurrentDomain.UnhandledException += OnUnhandled; }
        public static void UnhookUnhandled() { AppDomain.CurrentDomain.UnhandledException -= OnUnhandled; }

        private static void OnUnhandled(object sender, UnhandledExceptionEventArgs e)
        {
            var ex = e.ExceptionObject as Exception;
            if (ex != null) WriteException("UnhandledException (terminating=" + e.IsTerminating + ")", ex);
            else Write("UnhandledException (terminating=" + e.IsTerminating + ") " + e.ExceptionObject);
        }

        public static void WriteException(string context, Exception ex)
        {
            Write(context + " FAILED: " + ex.GetType().FullName + " HResult=0x" + ex.HResult.ToString("X8") + " Message=" + ex.Message);
            if (ex.StackTrace != null) Write("  StackTrace: " + ex.StackTrace.Replace("\r", "").Replace("\n", " | "));
            if (ex.InnerException != null) WriteException(context + " (inner)", ex.InnerException);
        }
    }
}
