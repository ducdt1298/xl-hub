using System;
using System.Diagnostics;

namespace XlHub.Services
{
    internal static class ExcelInteropTrace
    {
        [Conditional("DEBUG")]
        public static void TraceComError(string operation, Exception exception)
        {
            Debug.WriteLine($"[XL Hub] {operation} failed: {exception}");
        }

        [Conditional("DEBUG")]
        public static void TraceDebug(string message)
        {
            Debug.WriteLine($"[XL Hub] {message}");
        }
    }
}
