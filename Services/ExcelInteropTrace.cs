using System;
using System.Diagnostics;

namespace XlPilot.Services
{
    internal static class ExcelInteropTrace
    {
        [Conditional("DEBUG")]
        public static void TraceComError(string operation, Exception exception)
        {
            Debug.WriteLine($"[XL Pilot] {operation} failed: {exception}");
        }

        [Conditional("DEBUG")]
        public static void TraceDebug(string message)
        {
            Debug.WriteLine($"[XL Pilot] {message}");
        }
    }
}
