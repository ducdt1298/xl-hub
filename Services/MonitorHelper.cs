using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace XlHub.Services
{
    internal static class MonitorHelper
    {
        public const string UnknownMonitorLabel = "Unknown monitor";
        private const uint GetWindowNext = 2;
        private const uint GetAncestorRoot = 2;
        private const int DwmCloakedAttribute = 14;
        private const int MinimumVisiblePixels = 2500;

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr GetTopWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out NativeRect lpRect);

        [DllImport("dwmapi.dll")]
        private static extern int DwmGetWindowAttribute(
            IntPtr hWnd,
            int dwAttribute,
            out int pvAttribute,
            int cbAttribute);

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

        public static bool IsPortraitMonitor(int windowHandle)
        {
            if (windowHandle == 0)
            {
                return false;
            }

            try
            {
                var screen = Screen.FromHandle(new IntPtr(windowHandle));
                return screen != null && screen.Bounds.Height > screen.Bounds.Width;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(IsPortraitMonitor), exception);
                return false;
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

        public static bool IsWindowVisibleToUser(int windowHandle)
        {
            if (windowHandle == 0)
            {
                return false;
            }

            try
            {
                var handle = GetRootWindowHandle(new IntPtr(windowHandle));
                if (!IsCandidateWindowVisible(handle) ||
                    string.IsNullOrWhiteSpace(GetMonitorDeviceName(windowHandle)) ||
                    !TryGetVisibleScreenRect(handle, out var targetRect))
                {
                    return false;
                }

                var visibleRects = new[] { targetRect };
                var zOrderWindow = GetTopWindow(IntPtr.Zero);
                while (zOrderWindow != IntPtr.Zero)
                {
                    var current = GetRootWindowHandle(zOrderWindow);
                    if (current == handle)
                    {
                        return TotalArea(visibleRects) >= MinimumVisiblePixels;
                    }

                    if (current == zOrderWindow &&
                        IsCandidateWindowVisible(current) &&
                        TryGetVisibleScreenRect(current, out var coveringRect))
                    {
                        visibleRects = Subtract(visibleRects, coveringRect);
                        if (visibleRects.Length == 0)
                        {
                            return false;
                        }
                    }

                    zOrderWindow = GetWindow(zOrderWindow, GetWindowNext);
                }

                return false;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(IsWindowVisibleToUser), exception);
                return false;
            }
        }

        private static IntPtr GetRootWindowHandle(IntPtr handle)
        {
            var root = GetAncestor(handle, GetAncestorRoot);
            return root == IntPtr.Zero ? handle : root;
        }

        private static bool IsCandidateWindowVisible(IntPtr handle)
        {
            return handle != IntPtr.Zero &&
                   IsWindowVisible(handle) &&
                   !IsIconic(handle) &&
                   !IsWindowCloaked(handle);
        }

        private static bool IsWindowCloaked(IntPtr handle)
        {
            try
            {
                return DwmGetWindowAttribute(
                    handle,
                    DwmCloakedAttribute,
                    out var cloaked,
                    sizeof(int)) == 0 &&
                    cloaked != 0;
            }
            catch (DllNotFoundException)
            {
                return false;
            }
            catch (EntryPointNotFoundException)
            {
                return false;
            }
        }

        private static bool TryGetVisibleScreenRect(IntPtr handle, out NativeRect rect)
        {
            rect = default;
            if (!GetWindowRect(handle, out var windowRect) || windowRect.IsEmpty)
            {
                return false;
            }

            var screenRect = new NativeRect(
                SystemInformation.VirtualScreen.Left,
                SystemInformation.VirtualScreen.Top,
                SystemInformation.VirtualScreen.Right,
                SystemInformation.VirtualScreen.Bottom);
            rect = windowRect.Intersect(screenRect);
            return !rect.IsEmpty;
        }

        private static NativeRect[] Subtract(NativeRect[] sources, NativeRect cover)
        {
            if (sources == null || sources.Length == 0 || cover.IsEmpty)
            {
                return sources ?? Array.Empty<NativeRect>();
            }

            var result = new System.Collections.Generic.List<NativeRect>(sources.Length + 2);
            foreach (var source in sources)
            {
                var intersection = source.Intersect(cover);
                if (intersection.IsEmpty)
                {
                    result.Add(source);
                    continue;
                }

                if (source.Top < intersection.Top)
                {
                    result.Add(new NativeRect(source.Left, source.Top, source.Right, intersection.Top));
                }

                if (intersection.Bottom < source.Bottom)
                {
                    result.Add(new NativeRect(source.Left, intersection.Bottom, source.Right, source.Bottom));
                }

                if (source.Left < intersection.Left)
                {
                    result.Add(new NativeRect(source.Left, intersection.Top, intersection.Left, intersection.Bottom));
                }

                if (intersection.Right < source.Right)
                {
                    result.Add(new NativeRect(intersection.Right, intersection.Top, source.Right, intersection.Bottom));
                }
            }

            return result
                .FindAll(item => !item.IsEmpty)
                .ToArray();
        }

        private static int TotalArea(NativeRect[] rects)
        {
            var total = 0;
            foreach (var rect in rects ?? Array.Empty<NativeRect>())
            {
                total += rect.Area;
            }

            return total;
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

        [StructLayout(LayoutKind.Sequential)]
        private readonly struct NativeRect
        {
            public NativeRect(int left, int top, int right, int bottom)
            {
                Left = left;
                Top = top;
                Right = right;
                Bottom = bottom;
            }

            public int Left { get; }

            public int Top { get; }

            public int Right { get; }

            public int Bottom { get; }

            public bool IsEmpty => Right <= Left || Bottom <= Top;

            public int Area => IsEmpty ? 0 : (Right - Left) * (Bottom - Top);

            public NativeRect Intersect(NativeRect other)
            {
                return new NativeRect(
                    Math.Max(Left, other.Left),
                    Math.Max(Top, other.Top),
                    Math.Min(Right, other.Right),
                    Math.Min(Bottom, other.Bottom));
            }
        }
    }
}
