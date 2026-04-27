using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using ExcelDna.Integration;

namespace XlHub.Services
{
    internal sealed class WorkbookShortcutHookService : IDisposable
    {
        private const int WhKeyboardLl = 13;
        private const int WmKeyDown = 0x0100;
        private const int WmKeyUp = 0x0101;
        private const int WmSysKeyDown = 0x0104;
        private const int WmSysKeyUp = 0x0105;

        private const int VkTab = 0x09;
        private const int VkShift = 0x10;
        private const int VkControl = 0x11;
        private const int VkMenu = 0x12;
        private const int VkSpace = 0x20;
        private const int VkPageUp = 0x21;
        private const int VkPageDown = 0x22;
        private const int VkEnd = 0x23;
        private const int VkHome = 0x24;
        private const int VkInsert = 0x2D;
        private const int VkDelete = 0x2E;
        private const int VkF1 = 0x70;
        private const int VkF24 = 0x87;
        private const int VkLeftShift = 0xA0;
        private const int VkRightShift = 0xA1;
        private const int VkLeftControl = 0xA2;
        private const int VkRightControl = 0xA3;
        private const int VkLeftMenu = 0xA4;
        private const int VkRightMenu = 0xA5;
        private const int VkOemSemicolon = 0xBA;
        private const int VkOemPlus = 0xBB;
        private const int VkOemComma = 0xBC;
        private const int VkOemMinus = 0xBD;
        private const int VkOemPeriod = 0xBE;
        private const int VkOemQuestion = 0xBF;
        private const int VkOemTilde = 0xC0;
        private const int VkOemOpenBrackets = 0xDB;
        private const int VkOemPipe = 0xDC;
        private const int VkOemCloseBrackets = 0xDD;
        private const int VkOemQuotes = 0xDE;

        private readonly object _syncRoot = new object();
        private readonly int _currentProcessId;
        private readonly Action<bool> _requestWorkbookSwitch;
        private readonly LowLevelKeyboardProc _hookProc;

        private IntPtr _hookHandle;
        private ShortcutGesture _nextShortcut;
        private ShortcutGesture _previousShortcut;
        private ShortcutDirection _activeDirection;
        private int _activeVirtualKey;
        private int _suspendCount;
        private bool _disposed;

        public WorkbookShortcutHookService(Action<bool> requestWorkbookSwitch)
        {
            _requestWorkbookSwitch = requestWorkbookSwitch ?? throw new ArgumentNullException(nameof(requestWorkbookSwitch));
            _currentProcessId = Process.GetCurrentProcess().Id;
            _hookProc = HookCallback;
            InstallHook();
        }

        private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        public void UpdateShortcuts(string nextKey, string previousKey)
        {
            TryParseShortcut(nextKey, out var nextShortcut);
            TryParseShortcut(previousKey, out var previousShortcut);

            if (nextShortcut.IsSameShortcut(previousShortcut))
            {
                previousShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Previous workbook shortcut was disabled because it matches the next workbook shortcut.");
            }

            lock (_syncRoot)
            {
                _nextShortcut = nextShortcut;
                _previousShortcut = previousShortcut;
                _activeDirection = ShortcutDirection.None;
                _activeVirtualKey = 0;
            }
        }

        public IDisposable Suspend()
        {
            Interlocked.Increment(ref _suspendCount);
            return new SuspendScope(this);
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            if (_hookHandle != IntPtr.Zero)
            {
                UnhookWindowsHookEx(_hookHandle);
                _hookHandle = IntPtr.Zero;
            }
        }

        private void InstallHook()
        {
            try
            {
                var moduleHandle = GetCurrentModuleHandle();
                _hookHandle = SetWindowsHookEx(WhKeyboardLl, _hookProc, moduleHandle, 0);
                if (_hookHandle == IntPtr.Zero)
                {
                    ExcelInteropTrace.TraceDebug(
                        $"Workbook shortcut hook could not be installed. Win32Error={Marshal.GetLastWin32Error()}.");
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(InstallHook), exception);
            }
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0)
                {
                    var message = wParam.ToInt32();
                    var hookData = Marshal.PtrToStructure<KeyboardHookData>(lParam);
                    if (TryHandleShortcut(message, hookData.VirtualKeyCode, out var direction))
                    {
                        if (direction != ShortcutDirection.None)
                        {
                            QueueWorkbookSwitch(direction == ShortcutDirection.Next);
                        }

                        return new IntPtr(1);
                    }
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(HookCallback), exception);
            }

            return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
        }

        private bool TryHandleShortcut(
            int message,
            int virtualKey,
            out ShortcutDirection requestedDirection)
        {
            requestedDirection = ShortcutDirection.None;

            if (IsKeyUpMessage(message))
            {
                ClearActiveShortcut(virtualKey);
                return false;
            }

            if (!IsKeyDownMessage(message) ||
                Volatile.Read(ref _suspendCount) > 0 ||
                !IsForegroundWindowInCurrentProcess())
            {
                return false;
            }

            ShortcutGesture nextShortcut;
            ShortcutGesture previousShortcut;
            lock (_syncRoot)
            {
                nextShortcut = _nextShortcut;
                previousShortcut = _previousShortcut;
            }

            var direction = ShortcutDirection.None;
            var matchedShortcut = ShortcutGesture.Empty;
            if (nextShortcut.MatchesCurrentInput(virtualKey))
            {
                direction = ShortcutDirection.Next;
                matchedShortcut = nextShortcut;
            }
            else if (previousShortcut.MatchesCurrentInput(virtualKey))
            {
                direction = ShortcutDirection.Previous;
                matchedShortcut = previousShortcut;
            }

            if (direction == ShortcutDirection.None)
            {
                return false;
            }

            lock (_syncRoot)
            {
                if (_activeDirection == direction &&
                    _activeVirtualKey == matchedShortcut.VirtualKey)
                {
                    return true;
                }

                _activeDirection = direction;
                _activeVirtualKey = matchedShortcut.VirtualKey;
            }

            requestedDirection = direction;
            return true;
        }

        private void ClearActiveShortcut(int virtualKey)
        {
            lock (_syncRoot)
            {
                if (_activeDirection == ShortcutDirection.None)
                {
                    return;
                }

                if (_activeVirtualKey == virtualKey || IsModifierVirtualKey(virtualKey))
                {
                    _activeDirection = ShortcutDirection.None;
                    _activeVirtualKey = 0;
                }
            }
        }

        private void QueueWorkbookSwitch(bool next)
        {
            try
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (_disposed)
                    {
                        return;
                    }

                    _requestWorkbookSwitch(next);
                });
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(QueueWorkbookSwitch), exception);
            }
        }

        private bool IsForegroundWindowInCurrentProcess()
        {
            var foregroundWindow = GetForegroundWindow();
            if (foregroundWindow == IntPtr.Zero)
            {
                return false;
            }

            GetWindowThreadProcessId(foregroundWindow, out var processId);
            return processId == _currentProcessId;
        }

        private static bool TryParseShortcut(string shortcut, out ShortcutGesture gesture)
        {
            gesture = ShortcutGesture.Empty;
            if (string.IsNullOrWhiteSpace(shortcut))
            {
                return false;
            }

            var index = 0;
            var control = false;
            var alt = false;
            var shift = false;
            while (index < shortcut.Length)
            {
                var modifier = shortcut[index];
                if (modifier == '^')
                {
                    control = true;
                }
                else if (modifier == '%')
                {
                    alt = true;
                }
                else if (modifier == '+')
                {
                    shift = true;
                }
                else
                {
                    break;
                }

                index++;
            }

            if ((!control && !alt && !shift) ||
                index >= shortcut.Length)
            {
                return false;
            }

            var keyToken = shortcut.Substring(index);
            if (!TryParseVirtualKey(keyToken, out var virtualKey))
            {
                return false;
            }

            gesture = new ShortcutGesture(virtualKey, control, alt, shift);
            return true;
        }

        private static bool TryParseVirtualKey(string keyToken, out int virtualKey)
        {
            virtualKey = 0;
            if (string.IsNullOrEmpty(keyToken))
            {
                return false;
            }

            if (keyToken.StartsWith("{", StringComparison.Ordinal) &&
                keyToken.EndsWith("}", StringComparison.Ordinal))
            {
                return TryParseSpecialVirtualKey(
                    keyToken.Substring(1, keyToken.Length - 2),
                    out virtualKey);
            }

            if (keyToken.Length != 1)
            {
                return false;
            }

            var key = keyToken[0];
            if (key >= '0' && key <= '9')
            {
                virtualKey = key;
                return true;
            }

            if (key >= 'a' && key <= 'z')
            {
                virtualKey = char.ToUpperInvariant(key);
                return true;
            }

            if (key >= 'A' && key <= 'Z')
            {
                virtualKey = key;
                return true;
            }

            switch (key)
            {
                case '`':
                    virtualKey = VkOemTilde;
                    return true;
                case '-':
                    virtualKey = VkOemMinus;
                    return true;
                case '=':
                    virtualKey = VkOemPlus;
                    return true;
                case '[':
                    virtualKey = VkOemOpenBrackets;
                    return true;
                case ']':
                    virtualKey = VkOemCloseBrackets;
                    return true;
                case '\\':
                    virtualKey = VkOemPipe;
                    return true;
                case ';':
                    virtualKey = VkOemSemicolon;
                    return true;
                case '\'':
                    virtualKey = VkOemQuotes;
                    return true;
                case ',':
                    virtualKey = VkOemComma;
                    return true;
                case '.':
                    virtualKey = VkOemPeriod;
                    return true;
                case '/':
                    virtualKey = VkOemQuestion;
                    return true;
                case ' ':
                    virtualKey = VkSpace;
                    return true;
                default:
                    return false;
            }
        }

        private static bool TryParseSpecialVirtualKey(string keyToken, out int virtualKey)
        {
            virtualKey = 0;
            if (string.IsNullOrWhiteSpace(keyToken))
            {
                return false;
            }

            var normalized = keyToken.Trim().ToUpperInvariant();
            if (normalized.Length > 1 &&
                normalized[0] == 'F' &&
                int.TryParse(normalized.Substring(1), out var functionKey) &&
                functionKey >= 1 &&
                functionKey <= 24)
            {
                virtualKey = VkF1 + functionKey - 1;
                return virtualKey <= VkF24;
            }

            switch (normalized)
            {
                case "TAB":
                    virtualKey = VkTab;
                    return true;
                case "DELETE":
                    virtualKey = VkDelete;
                    return true;
                case "INSERT":
                    virtualKey = VkInsert;
                    return true;
                case "HOME":
                    virtualKey = VkHome;
                    return true;
                case "END":
                    virtualKey = VkEnd;
                    return true;
                case "PGUP":
                    virtualKey = VkPageUp;
                    return true;
                case "PGDN":
                    virtualKey = VkPageDown;
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsKeyDownMessage(int message) =>
            message == WmKeyDown || message == WmSysKeyDown;

        private static bool IsKeyUpMessage(int message) =>
            message == WmKeyUp || message == WmSysKeyUp;

        private static bool IsModifierVirtualKey(int virtualKey) =>
            virtualKey == VkShift ||
            virtualKey == VkLeftShift ||
            virtualKey == VkRightShift ||
            virtualKey == VkControl ||
            virtualKey == VkLeftControl ||
            virtualKey == VkRightControl ||
            virtualKey == VkMenu ||
            virtualKey == VkLeftMenu ||
            virtualKey == VkRightMenu;

        private static bool IsModifierPressed(int virtualKey) =>
            (GetAsyncKeyState(virtualKey) & 0x8000) != 0;

        private static bool IsControlPressed() =>
            IsModifierPressed(VkControl) ||
            IsModifierPressed(VkLeftControl) ||
            IsModifierPressed(VkRightControl);

        private static bool IsAltPressed() =>
            IsModifierPressed(VkMenu) ||
            IsModifierPressed(VkLeftMenu) ||
            IsModifierPressed(VkRightMenu);

        private static bool IsShiftPressed() =>
            IsModifierPressed(VkShift) ||
            IsModifierPressed(VkLeftShift) ||
            IsModifierPressed(VkRightShift);

        private static IntPtr GetCurrentModuleHandle()
        {
            try
            {
                using (var process = Process.GetCurrentProcess())
                {
                    var moduleName = process.MainModule?.ModuleName;
                    return string.IsNullOrWhiteSpace(moduleName)
                        ? IntPtr.Zero
                        : GetModuleHandle(moduleName);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(GetCurrentModuleHandle), exception);
                return IntPtr.Zero;
            }
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(
            int idHook,
            LowLevelKeyboardProc lpfn,
            IntPtr hMod,
            uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(
            IntPtr hhk,
            int nCode,
            IntPtr wParam,
            IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(
            IntPtr hWnd,
            out int lpdwProcessId);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        private enum ShortcutDirection
        {
            None,
            Next,
            Previous
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct KeyboardHookData
        {
            public int VirtualKeyCode;
            public int ScanCode;
            public int Flags;
            public int Time;
            public IntPtr ExtraInfo;
        }

        private struct ShortcutGesture
        {
            public static readonly ShortcutGesture Empty = new ShortcutGesture(0, false, false, false);

            public ShortcutGesture(int virtualKey, bool control, bool alt, bool shift)
            {
                VirtualKey = virtualKey;
                Control = control;
                Alt = alt;
                Shift = shift;
            }

            public int VirtualKey { get; }

            private bool Control { get; }

            private bool Alt { get; }

            private bool Shift { get; }

            private bool IsValid => VirtualKey != 0;

            public bool MatchesCurrentInput(int virtualKey)
            {
                return IsValid &&
                       VirtualKey == virtualKey &&
                       Control == IsControlPressed() &&
                       Alt == IsAltPressed() &&
                       Shift == IsShiftPressed();
            }

            public bool IsSameShortcut(ShortcutGesture other)
            {
                return IsValid &&
                       other.IsValid &&
                       VirtualKey == other.VirtualKey &&
                       Control == other.Control &&
                       Alt == other.Alt &&
                       Shift == other.Shift;
            }
        }

        private sealed class SuspendScope : IDisposable
        {
            private WorkbookShortcutHookService _owner;

            public SuspendScope(WorkbookShortcutHookService owner)
            {
                _owner = owner;
            }

            public void Dispose()
            {
                var owner = Interlocked.Exchange(ref _owner, null);
                if (owner != null)
                {
                    Interlocked.Decrement(ref owner._suspendCount);
                }
            }
        }
    }
}
