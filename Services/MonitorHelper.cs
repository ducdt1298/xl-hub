using System;
using System.Globalization;
using System.Windows.Forms;

namespace XlPilot.Services
{
    internal static class MonitorHelper
    {
        public const string UnknownMonitorLabel = "Unknown monitor";

        public static string GetMonitorDeviceName(int windowHandle)
        {
            if (windowHandle == 0)
            {
                return null;
            }

            try
            {
                var screen = Screen.FromHandle(new IntPtr(windowHandle));
                return string.IsNullOrWhiteSpace(screen?.DeviceName)
                    ? null
                    : screen.DeviceName;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetMonitorDeviceName), exception);
                return null;
            }
        }

        public static string GetMonitorLabel(int windowHandle)
        {
            var deviceName = GetMonitorDeviceName(windowHandle);
            if (string.IsNullOrWhiteSpace(deviceName))
            {
                return UnknownMonitorLabel;
            }

            try
            {
                var screens = Screen.AllScreens;
                for (var index = 0; index < screens.Length; index++)
                {
                    var screen = screens[index];
                    if (!string.Equals(screen.DeviceName, deviceName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    var monitorNumber = TryGetDisplayNumber(screen.DeviceName) ?? index + 1;
                    var suffix = screen.Primary ? " (Primary)" : string.Empty;
                    return string.Format(
                        CultureInfo.InvariantCulture,
                        "Monitor {0}{1}",
                        monitorNumber,
                        suffix);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetMonitorLabel), exception);
            }

            return UnknownMonitorLabel;
        }

        private static int? TryGetDisplayNumber(string deviceName)
        {
            if (string.IsNullOrWhiteSpace(deviceName))
            {
                return null;
            }

            const string displayToken = "DISPLAY";
            var displayIndex = deviceName.LastIndexOf(displayToken, StringComparison.OrdinalIgnoreCase);
            if (displayIndex < 0)
            {
                return null;
            }

            var startIndex = displayIndex + displayToken.Length;
            if (startIndex >= deviceName.Length)
            {
                return null;
            }

            var length = 0;
            while (startIndex + length < deviceName.Length &&
                   char.IsDigit(deviceName[startIndex + length]))
            {
                length++;
            }

            if (length == 0)
            {
                return null;
            }

            return int.TryParse(
                deviceName.Substring(startIndex, length),
                NumberStyles.Integer,
                CultureInfo.InvariantCulture,
                out var displayNumber)
                ? (int?)displayNumber
                : null;
        }
    }
}
