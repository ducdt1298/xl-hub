using System;
using System.Runtime.InteropServices;
using System.Threading;
using ExcelDna.Integration;

namespace XlHub.Services
{
    internal sealed class WorkbookShortcutHookService : IDisposable
    {
        private const int WhKeyboard = 2;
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
        private readonly Action<bool> _requestWorkbookSwitch;
        private readonly Action _requestLinkedWorkbookSwitch;
        private readonly Action _requestGoTo;
        private readonly Action _requestSearch;
        private readonly Action _requestFitShapeText;
        private readonly Action _requestHubPanelToggle;
        private readonly Action _requestNavigatorTab;
        private readonly Action _requestVisualBookmark;
        private readonly KeyboardProc _hookProc;

        private IntPtr _hookHandle;
        private uint _hookThreadId;
        private ShortcutGesture _nextShortcut;
        private ShortcutGesture _previousShortcut;
        private ShortcutGesture _linkedShortcut;
        private ShortcutGesture _goToShortcut;
        private ShortcutGesture _searchShortcut;
        private ShortcutGesture _fitShapeTextShortcut;
        private ShortcutGesture _hubPanelShortcut;
        private ShortcutGesture _navigatorTabShortcut;
        private ShortcutGesture _visualBookmarkShortcut;
        private ShortcutAction _activeAction;
        private int _activeVirtualKey;
        private int _suspendCount;
        private bool _disposed;

        public WorkbookShortcutHookService(
            Action<bool> requestWorkbookSwitch,
            Action requestLinkedWorkbookSwitch,
            Action requestGoTo,
            Action requestSearch,
            Action requestFitShapeText,
            Action requestHubPanelToggle,
            Action requestNavigatorTab,
            Action requestVisualBookmark)
        {
            _requestWorkbookSwitch = requestWorkbookSwitch ?? throw new ArgumentNullException(nameof(requestWorkbookSwitch));
            _requestLinkedWorkbookSwitch = requestLinkedWorkbookSwitch ?? throw new ArgumentNullException(nameof(requestLinkedWorkbookSwitch));
            _requestGoTo = requestGoTo ?? throw new ArgumentNullException(nameof(requestGoTo));
            _requestSearch = requestSearch ?? throw new ArgumentNullException(nameof(requestSearch));
            _requestFitShapeText = requestFitShapeText ?? throw new ArgumentNullException(nameof(requestFitShapeText));
            _requestHubPanelToggle = requestHubPanelToggle ?? throw new ArgumentNullException(nameof(requestHubPanelToggle));
            _requestNavigatorTab = requestNavigatorTab ?? throw new ArgumentNullException(nameof(requestNavigatorTab));
            _requestVisualBookmark = requestVisualBookmark ?? throw new ArgumentNullException(nameof(requestVisualBookmark));
            _hookProc = HookCallback;
            InstallHook();
        }

        private delegate IntPtr KeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        public void UpdateShortcuts(string nextKey, string previousKey, string linkedKey, string goToKey, string searchKey, string fitShapeTextKey, string hubPanelKey, string navigatorTabKey, string visualBookmarkKey)
        {
            TryParseShortcut(nextKey, out var nextShortcut);
            TryParseShortcut(previousKey, out var previousShortcut);
            TryParseShortcut(linkedKey, out var linkedShortcut);
            TryParseShortcut(goToKey, out var goToShortcut);
            TryParseShortcut(searchKey, out var searchShortcut);
            TryParseShortcut(fitShapeTextKey, out var fitShapeTextShortcut);
            TryParseShortcut(hubPanelKey, out var hubPanelShortcut);
            TryParseShortcut(navigatorTabKey, out var navigatorTabShortcut);
            TryParseShortcut(visualBookmarkKey, out var visualBookmarkShortcut);

            if (nextShortcut.IsSameShortcut(previousShortcut))
            {
                previousShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Previous workbook shortcut was disabled because it matches the next workbook shortcut.");
            }

            if (linkedShortcut.IsSameShortcut(nextShortcut) ||
                linkedShortcut.IsSameShortcut(previousShortcut))
            {
                linkedShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Linked workbook shortcut was disabled because it matches another workbook shortcut.");
            }

            if (goToShortcut.IsSameShortcut(nextShortcut) ||
                goToShortcut.IsSameShortcut(previousShortcut) ||
                goToShortcut.IsSameShortcut(linkedShortcut))
            {
                goToShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Go To shortcut was disabled because it matches another workbook shortcut.");
            }

            if (searchShortcut.IsSameShortcut(nextShortcut) ||
                searchShortcut.IsSameShortcut(previousShortcut) ||
                searchShortcut.IsSameShortcut(linkedShortcut) ||
                searchShortcut.IsSameShortcut(goToShortcut))
            {
                searchShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Search shortcut was disabled because it matches another workbook shortcut.");
            }

            if (fitShapeTextShortcut.IsSameShortcut(nextShortcut) ||
                fitShapeTextShortcut.IsSameShortcut(previousShortcut) ||
                fitShapeTextShortcut.IsSameShortcut(linkedShortcut) ||
                fitShapeTextShortcut.IsSameShortcut(goToShortcut) ||
                fitShapeTextShortcut.IsSameShortcut(searchShortcut))
            {
                fitShapeTextShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Fit Shape Text shortcut was disabled because it matches another workbook shortcut.");
            }

            if (hubPanelShortcut.IsSameShortcut(nextShortcut) ||
                hubPanelShortcut.IsSameShortcut(previousShortcut) ||
                hubPanelShortcut.IsSameShortcut(linkedShortcut) ||
                hubPanelShortcut.IsSameShortcut(goToShortcut) ||
                hubPanelShortcut.IsSameShortcut(searchShortcut) ||
                hubPanelShortcut.IsSameShortcut(fitShapeTextShortcut))
            {
                hubPanelShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Hub Panel shortcut was disabled because it matches another workbook shortcut.");
            }

            if (navigatorTabShortcut.IsSameShortcut(nextShortcut) ||
                navigatorTabShortcut.IsSameShortcut(previousShortcut) ||
                navigatorTabShortcut.IsSameShortcut(linkedShortcut) ||
                navigatorTabShortcut.IsSameShortcut(goToShortcut) ||
                navigatorTabShortcut.IsSameShortcut(searchShortcut) ||
                navigatorTabShortcut.IsSameShortcut(fitShapeTextShortcut) ||
                navigatorTabShortcut.IsSameShortcut(hubPanelShortcut))
            {
                navigatorTabShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Navigator shortcut was disabled because it matches another workbook shortcut.");
            }

            if (visualBookmarkShortcut.IsSameShortcut(nextShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(previousShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(linkedShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(goToShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(searchShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(fitShapeTextShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(hubPanelShortcut) ||
                visualBookmarkShortcut.IsSameShortcut(navigatorTabShortcut))
            {
                visualBookmarkShortcut = ShortcutGesture.Empty;
                ExcelInteropTrace.TraceDebug("Visual Bookmark shortcut was disabled because it matches another workbook shortcut.");
            }

            lock (_syncRoot)
            {
                _nextShortcut = nextShortcut;
                _previousShortcut = previousShortcut;
                _linkedShortcut = linkedShortcut;
                _goToShortcut = goToShortcut;
                _searchShortcut = searchShortcut;
                _fitShapeTextShortcut = fitShapeTextShortcut;
                _hubPanelShortcut = hubPanelShortcut;
                _navigatorTabShortcut = navigatorTabShortcut;
                _visualBookmarkShortcut = visualBookmarkShortcut;
                _activeAction = ShortcutAction.None;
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
                _hookThreadId = GetCurrentThreadId();
                _hookHandle = SetWindowsHookEx(WhKeyboard, _hookProc, IntPtr.Zero, _hookThreadId);
                if (_hookHandle == IntPtr.Zero)
                {
                    ExcelInteropTrace.TraceDebug(
                        $"Workbook shortcut hook could not be installed on thread {_hookThreadId}. Win32Error={Marshal.GetLastWin32Error()}.");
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
                if (nCode == 0)
                {
                    var virtualKey = wParam.ToInt32();
                    var message = IsKeyboardHookKeyUp(lParam)
                        ? WmKeyUp
                        : WmKeyDown;
                    if (TryHandleShortcut(message, virtualKey, out var action))
                    {
                        if (action != ShortcutAction.None)
                        {
                            QueueWorkbookShortcut(action);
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
            out ShortcutAction requestedAction)
        {
            requestedAction = ShortcutAction.None;

            if (IsKeyUpMessage(message))
            {
                ClearActiveShortcut(virtualKey);
                return false;
            }

            if (!IsKeyDownMessage(message) ||
                Volatile.Read(ref _suspendCount) > 0)
            {
                return false;
            }

            ShortcutGesture nextShortcut;
            ShortcutGesture previousShortcut;
            ShortcutGesture linkedShortcut;
            ShortcutGesture goToShortcut;
            ShortcutGesture searchShortcut;
            ShortcutGesture fitShapeTextShortcut;
            ShortcutGesture hubPanelShortcut;
            ShortcutGesture navigatorTabShortcut;
            ShortcutGesture visualBookmarkShortcut;
            lock (_syncRoot)
            {
                nextShortcut = _nextShortcut;
                previousShortcut = _previousShortcut;
                linkedShortcut = _linkedShortcut;
                goToShortcut = _goToShortcut;
                searchShortcut = _searchShortcut;
                fitShapeTextShortcut = _fitShapeTextShortcut;
                hubPanelShortcut = _hubPanelShortcut;
                navigatorTabShortcut = _navigatorTabShortcut;
                visualBookmarkShortcut = _visualBookmarkShortcut;
            }

            var action = ShortcutAction.None;
            var matchedShortcut = ShortcutGesture.Empty;
            if (nextShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.Next;
                matchedShortcut = nextShortcut;
            }
            else if (previousShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.Previous;
                matchedShortcut = previousShortcut;
            }
            else if (linkedShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.Linked;
                matchedShortcut = linkedShortcut;
            }
            else if (goToShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.GoTo;
                matchedShortcut = goToShortcut;
            }
            else if (searchShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.Search;
                matchedShortcut = searchShortcut;
            }
            else if (fitShapeTextShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.FitShapeText;
                matchedShortcut = fitShapeTextShortcut;
            }
            else if (hubPanelShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.HubPanel;
                matchedShortcut = hubPanelShortcut;
            }
            else if (navigatorTabShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.NavigatorTab;
                matchedShortcut = navigatorTabShortcut;
            }
            else if (visualBookmarkShortcut.MatchesCurrentInput(virtualKey))
            {
                action = ShortcutAction.VisualBookmark;
                matchedShortcut = visualBookmarkShortcut;
            }

            if (action == ShortcutAction.None)
            {
                return false;
            }

            lock (_syncRoot)
            {
                if (_activeAction == action &&
                    _activeVirtualKey == matchedShortcut.VirtualKey)
                {
                    return true;
                }

                _activeAction = action;
                _activeVirtualKey = matchedShortcut.VirtualKey;
            }

            requestedAction = action;
            return true;
        }

        private void ClearActiveShortcut(int virtualKey)
        {
            lock (_syncRoot)
            {
                if (_activeAction == ShortcutAction.None)
                {
                    return;
                }

                if (_activeVirtualKey == virtualKey || IsModifierVirtualKey(virtualKey))
                {
                    _activeAction = ShortcutAction.None;
                    _activeVirtualKey = 0;
                }
            }
        }

        private void QueueWorkbookShortcut(ShortcutAction action)
        {
            try
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (_disposed)
                    {
                        return;
                    }

                    if (action == ShortcutAction.Linked)
                    {
                        _requestLinkedWorkbookSwitch();
                    }
                    else if (action == ShortcutAction.GoTo)
                    {
                        _requestGoTo();
                    }
                    else if (action == ShortcutAction.Search)
                    {
                        _requestSearch();
                    }
                    else if (action == ShortcutAction.FitShapeText)
                    {
                        _requestFitShapeText();
                    }
                    else if (action == ShortcutAction.HubPanel)
                    {
                        _requestHubPanelToggle();
                    }
                    else if (action == ShortcutAction.NavigatorTab)
                    {
                        _requestNavigatorTab();
                    }
                    else if (action == ShortcutAction.VisualBookmark)
                    {
                        _requestVisualBookmark();
                    }
                    else
                    {
                        _requestWorkbookSwitch(action == ShortcutAction.Next);
                    }
                });
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(QueueWorkbookShortcut), exception);
            }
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

        private static bool IsKeyboardHookKeyUp(IntPtr lParam) =>
            ((long)lParam & (1L << 31)) != 0;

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

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(
            int idHook,
            KeyboardProc lpfn,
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

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        private enum ShortcutAction
        {
            None,
            Next,
            Previous,
            Linked,
            GoTo,
            Search,
            FitShapeText,
            HubPanel,
            NavigatorTab,
            VisualBookmark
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
