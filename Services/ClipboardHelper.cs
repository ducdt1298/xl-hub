using System;

namespace XlHub.Services
{
    internal static class ClipboardHelper
    {
        public static void SetText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            try
            {
                System.Windows.Clipboard.SetText(text);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(SetText), exception);
            }
        }
    }
}
