using System;
using System.Collections.Generic;
using ExcelDna.Integration.CustomUI;
using XlHub.Services;
using XlHub.UI;
using ExcelCustomTaskPane = ExcelDna.Integration.CustomUI.CustomTaskPane;
using ExcelDockPosition = ExcelDna.Integration.CustomUI.MsoCTPDockPosition;

namespace XlHub
{
    internal static class CTPManager
    {
        private const string PaneTitle = "XL Hub";
        private const string MinimapPaneTitle = "XL Hub Map";
        private static readonly Dictionary<int, ExcelCustomTaskPane> PanesByHwnd = new Dictionary<int, ExcelCustomTaskPane>();
        private static readonly Dictionary<int, ExcelCustomTaskPane> MinimapPanesByHwnd = new Dictionary<int, ExcelCustomTaskPane>();
        private static bool _isInitialized;
        private static bool _isBulkVisibilityUpdate;
        private static bool _isShowingPaneForActiveWindow;
        private static bool _isApplyingSharedState;

        public static void Initialize()
        {
            if (_isInitialized)
            {
                return;
            }

            _isInitialized = true;
            AddInContext.ExcelService.ActiveWindowChanged += OnActiveWindowChanged;
            AddInContext.PaneStateService.StateChanged += OnPaneStateChanged;
        }

        public static void Shutdown()
        {
            if (!_isInitialized)
            {
                return;
            }

            AddInContext.ExcelService.ActiveWindowChanged -= OnActiveWindowChanged;
            AddInContext.PaneStateService.StateChanged -= OnPaneStateChanged;

            foreach (var entry in SnapshotPanes())
            {
                RetirePane(entry.Key, entry.Value, "Shutdown");
            }

            foreach (var entry in SnapshotMinimapPanes())
            {
                RetireMinimapPane(entry.Key);
            }

            PanesByHwnd.Clear();
            MinimapPanesByHwnd.Clear();
            _isInitialized = false;
        }

        public static void ShowForActiveWindow()
        {
            var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
            if (!hwnd.HasValue)
            {
                return;
            }

            CleanupInvalidPanes();
            var pane = GetOrCreatePane(hwnd.Value, out var isNewPane);

            _isShowingPaneForActiveWindow = true;
            try
            {
                var state = AddInContext.PaneStateService.CurrentState;
                var targetPosition = GetTargetDockPosition(state, hwnd.Value);
                if (TryGetPaneValue(hwnd.Value, pane, "Read pane dock position", candidate => candidate.DockPosition, out var dockPosition) &&
                    dockPosition != targetPosition)
                {
                    TryUsePane(hwnd.Value, pane, "Apply pane dock position", candidate => candidate.DockPosition = targetPosition);
                }

                if (isNewPane && state.PaneWidth > 0)
                {
                    ApplySharedWidthToPane(hwnd.Value, pane, state.PaneWidth);
                }

                if (!TrySetPaneVisible(hwnd.Value, pane, true, "Show active pane"))
                {
                    return;
                }
            }
            finally
            {
                _isShowingPaneForActiveWindow = false;
            }

            ApplyPendingSharedLayout(hwnd.Value, pane);
            AddInContext.PaneStateService.UpdatePaneVisible(true);
            SyncMinimapForWindow(hwnd.Value, true);
            NavigatorRibbon.InvalidateRibbon();
        }

        internal static void ActivateSearchForActiveWindow()
        {
            ShowForActiveWindow();

            var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
            if (!hwnd.HasValue)
            {
                return;
            }

            if (TryGetLivePane(hwnd.Value, out var pane) &&
                TryGetPaneHost(hwnd.Value, pane, out var host))
            {
                host.ActivateSearchTabAndFocus();
            }
        }

        internal static void ActivateNavigatorForActiveWindow()
        {
            ShowForActiveWindow();

            var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
            if (!hwnd.HasValue)
            {
                return;
            }

            if (TryGetLivePane(hwnd.Value, out var pane) &&
                TryGetPaneHost(hwnd.Value, pane, out var host))
            {
                host.ActivateNavigatorTab();
            }
        }

        internal static bool TryGetPaneWidthForWindow(int windowHandle, out int paneWidth)
        {
            paneWidth = 0;

            if (!TryGetLivePane(windowHandle, out var pane))
            {
                return false;
            }

            return TryGetPaneValue(windowHandle, pane, "Read pane width", candidate => candidate.Width, out paneWidth) &&
                   paneWidth > 0;
        }

        internal static bool TryApplySharedWidthForWindow(int windowHandle)
        {
            if (!TryGetLivePane(windowHandle, out var pane))
            {
                return false;
            }

            var paneWidth = AddInContext.PaneStateService.CurrentState.PaneWidth;
            if (paneWidth <= 0)
            {
                return false;
            }

            return ApplySharedWidthToPane(windowHandle, pane, paneWidth);
        }

        internal static bool TryGetPaneHost(int windowHandle, out TaskPaneHost host)
        {
            host = null;

            if (!TryGetLivePane(windowHandle, out var pane))
            {
                return false;
            }

            return TryGetPaneHost(windowHandle, pane, out host);
        }

        internal static void RetirePane(int windowHandle, ExcelCustomTaskPane pane, string reason)
        {
            var removed = false;
            if (PanesByHwnd.TryGetValue(windowHandle, out var trackedPane) &&
                ReferenceEquals(trackedPane, pane))
            {
                PanesByHwnd.Remove(windowHandle);
                removed = true;
            }

            if (!removed)
            {
                foreach (var entry in SnapshotPanes())
                {
                    if (ReferenceEquals(entry.Value, pane))
                    {
                        PanesByHwnd.Remove(entry.Key);
                        removed = true;
                        break;
                    }
                }
            }

            ExcelInteropTrace.TraceDebug($"Retiring task pane for hwnd {windowHandle}: {reason}");

            try
            {
                pane.VisibleStateChange -= OnPaneVisibleStateChange;
            }
            catch (Exception)
            {
            }

            try
            {
                pane.DockPositionStateChange -= OnPaneDockPositionStateChange;
            }
            catch (Exception)
            {
            }

            try
            {
                pane.Delete();
            }
            catch (Exception)
            {
            }
        }

        public static void SetVisible(bool isVisible)
        {
            var state = AddInContext.PaneStateService.CurrentState;
            if (state.PerMonitorVisibility)
            {
                var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
                var deviceName = hwnd.HasValue ? MonitorHelper.GetMonitorDeviceName(hwnd.Value) : null;
                AddInContext.PaneStateService.UpdateMonitorVisible(deviceName, isVisible, hwnd);

                if (isVisible)
                {
                    ShowForActiveWindow();
                }
                else if (!string.IsNullOrEmpty(deviceName))
                {
                    _isBulkVisibilityUpdate = true;
                    try
                    {
                        foreach (var entry in SnapshotPanes())
                        {
                            var entryDevice = MonitorHelper.GetMonitorDeviceName(entry.Key);
                            if (string.Equals(entryDevice, deviceName, StringComparison.OrdinalIgnoreCase))
                            {
                                TrySetPaneVisible(entry.Key, entry.Value, false, "Hide task pane for monitor");
                                HideMinimapPane(entry.Key);
                            }
                        }
                    }
                    finally
                    {
                        _isBulkVisibilityUpdate = false;
                    }
                }

                NavigatorRibbon.InvalidateRibbon();
                return;
            }

            AddInContext.PaneStateService.UpdatePaneVisible(isVisible);

            if (isVisible)
            {
                ShowForActiveWindow();
            }
            else
            {
                _isBulkVisibilityUpdate = true;

                try
                {
                    foreach (var entry in SnapshotPanes())
                    {
                        TrySetPaneVisible(entry.Key, entry.Value, false, "Hide task pane");
                        HideMinimapPane(entry.Key);
                    }
                }
                finally
                {
                    _isBulkVisibilityUpdate = false;
                }

                NavigatorRibbon.InvalidateRibbon();
            }
        }

        private static ExcelCustomTaskPane GetOrCreatePane(int hwnd, out bool isNewPane)
        {
            if (TryGetLivePane(hwnd, out var existingPane))
            {
                isNewPane = false;
                return existingPane;
            }

            var pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(TaskPaneHost), PaneTitle);
            if (pane.ContentControl is TaskPaneHost paneHost)
            {
                paneHost.AttachWindowHandle(hwnd);
            }

            pane.VisibleStateChange += OnPaneVisibleStateChange;
            pane.DockPositionStateChange += OnPaneDockPositionStateChange;
            PanesByHwnd[hwnd] = pane;
            isNewPane = true;
            return pane;
        }

        private static ExcelDockPosition GetTargetDockPosition(PaneState state, int windowHandle)
        {
            if (state.PanelPositionMode == PanelPositionMode.PerMonitor)
            {
                var deviceName = MonitorHelper.GetMonitorDeviceName(windowHandle);
                if (!string.IsNullOrEmpty(deviceName) &&
                    state.MonitorDockPositions.TryGetValue(deviceName, out var monitorPosition))
                {
                    return monitorPosition;
                }
            }

            return state.DockPosition;
        }

        private static void OnActiveWindowChanged(object sender, EventArgs e)
        {
            var state = AddInContext.PaneStateService.CurrentState;
            if (state.PerMonitorVisibility)
            {
                var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
                bool shouldShow;
                if (hwnd.HasValue)
                {
                    var deviceName = MonitorHelper.GetMonitorDeviceName(hwnd.Value);
                    if (!string.IsNullOrEmpty(deviceName) &&
                        state.MonitorVisibility.TryGetValue(deviceName, out var monitorVisible))
                    {
                        shouldShow = monitorVisible;
                    }
                    else
                    {
                        shouldShow = state.IsPaneVisible;
                    }
                }
                else
                {
                    shouldShow = false;
                }

                if (shouldShow)
                {
                    ShowForActiveWindow();
                }
                else if (hwnd.HasValue && TryGetLivePane(hwnd.Value, out var activePane))
                {
                    TrySetPaneVisible(hwnd.Value, activePane, false, "Hide task pane on monitor switch");
                    HideMinimapPane(hwnd.Value);
                }

                NavigatorRibbon.InvalidateRibbon();
                return;
            }

            if (state.IsPaneVisible)
            {
                ShowForActiveWindow();
            }
        }

        private static void OnPaneVisibleStateChange(ExcelCustomTaskPane customTaskPane)
        {
            if (_isShowingPaneForActiveWindow)
            {
                return;
            }

            if (!_isBulkVisibilityUpdate)
            {
                var state = AddInContext.PaneStateService.CurrentState;
                if (state.PerMonitorVisibility)
                {
                    var sourceHandle = GetPaneWindowHandle(customTaskPane);
                    if (sourceHandle.HasValue)
                    {
                        var deviceName = MonitorHelper.GetMonitorDeviceName(sourceHandle.Value);
                        if (!string.IsNullOrEmpty(deviceName))
                        {
                            AddInContext.PaneStateService.UpdateMonitorVisible(
                                deviceName,
                                HasAnyVisiblePaneOnMonitor(deviceName),
                                sourceHandle);
                        }
                    }
                }
                else
                {
                    AddInContext.PaneStateService.UpdatePaneVisible(HasAnyVisiblePane());
                }
            }

            NavigatorRibbon.InvalidateRibbon();
        }

        private static void OnPaneDockPositionStateChange(ExcelCustomTaskPane customTaskPane)
        {
            if (_isApplyingSharedState)
            {
                return;
            }

            var sourceWindowHandle = GetPaneWindowHandle(customTaskPane);
            if (!sourceWindowHandle.HasValue)
            {
                ExcelInteropTrace.TraceDebug("Ignoring dock position change for orphan task pane.");
                return;
            }

            if (!TryGetPaneValue(
                    sourceWindowHandle.Value,
                    customTaskPane,
                    "Read pane dock position during state change",
                    pane => pane.DockPosition,
                    out var position))
            {
                return;
            }

            var sourceHandle = sourceWindowHandle.Value;

            AddInContext.PaneStateService.UpdateDockPosition(position, sourceHandle);

            if (AddInContext.PaneStateService.CurrentState.PanelPositionMode == PanelPositionMode.PerMonitor)
            {
                var deviceName = MonitorHelper.GetMonitorDeviceName(sourceHandle);
                if (!string.IsNullOrEmpty(deviceName))
                {
                    AddInContext.PaneStateService.UpdateMonitorDockPosition(deviceName, position, sourceHandle);
                }
            }

            if (IsSidedPosition(position) &&
                TryGetPaneValue(
                    sourceHandle,
                    customTaskPane,
                    "Read pane width during dock position change",
                    pane => pane.Width,
                    out var paneWidth) &&
                paneWidth > 0)
            {
                AddInContext.PaneStateService.UpdatePaneWidth(paneWidth, sourceHandle);
            }
        }

        private static void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (_isApplyingSharedState)
            {
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.DockPosition ||
                e.ChangeKind == PaneStateChangeKind.MonitorDockPosition ||
                e.ChangeKind == PaneStateChangeKind.PanelPositionMode)
            {
                ApplySharedDockPosition(e);
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.PaneWidth)
            {
                ApplySharedPaneWidth(e);
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.ShowMinimap)
            {
                SyncMinimapVisibilityFromState();
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.MinimapWidth)
            {
                ApplyMinimapWidth(e);
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.PerMonitorVisibility)
            {
                var state = AddInContext.PaneStateService.CurrentState;
                if (state.PerMonitorVisibility)
                {
                    foreach (var entry in SnapshotPanes())
                    {
                        var deviceName = MonitorHelper.GetMonitorDeviceName(entry.Key);
                        if (string.IsNullOrEmpty(deviceName)) continue;
                        if (TryGetPaneValue(entry.Key, entry.Value, "Read pane visibility for monitor init",
                                pane => pane.Visible, out var isVisible))
                        {
                            AddInContext.PaneStateService.UpdateMonitorVisible(deviceName, isVisible, null);
                        }
                    }
                }
            }
        }

        private static void ApplySharedDockPosition(PaneStateChangedEventArgs e)
        {
            _isApplyingSharedState = true;
            try
            {
                var state = AddInContext.PaneStateService.CurrentState;
                string sourceMonitorDevice = null;
                if (state.PanelPositionMode == PanelPositionMode.PerMonitor && e.SourceWindowHandle.HasValue)
                {
                    sourceMonitorDevice = MonitorHelper.GetMonitorDeviceName(e.SourceWindowHandle.Value);
                }

                foreach (var entry in SnapshotPanes())
                {
                    if (e.SourceWindowHandle.HasValue && entry.Key == e.SourceWindowHandle.Value)
                    {
                        continue;
                    }

                    if (state.PanelPositionMode == PanelPositionMode.PerMonitor)
                    {
                        var entryDevice = MonitorHelper.GetMonitorDeviceName(entry.Key);
                        if (!string.Equals(entryDevice, sourceMonitorDevice, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }
                    }

                    var targetPosition = GetTargetDockPosition(state, entry.Key);
                    var pane = entry.Value;
                    if (TryGetPaneValue(
                            entry.Key,
                            pane,
                            "Read pane dock position for shared sync",
                            candidate => candidate.DockPosition,
                            out var dockPosition) &&
                        dockPosition != targetPosition)
                    {
                        TryUsePane(entry.Key, pane, "Apply shared dock position", candidate => candidate.DockPosition = targetPosition);
                    }
                }
            }
            finally
            {
                _isApplyingSharedState = false;
            }
        }

        private static void ApplySharedPaneWidth(PaneStateChangedEventArgs e)
        {
            var activeWindowHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
            foreach (var entry in SnapshotPanes())
            {
                if (e.SourceWindowHandle.HasValue &&
                    entry.Key == e.SourceWindowHandle.Value)
                {
                    continue;
                }

                if (activeWindowHandle.HasValue &&
                    entry.Key == activeWindowHandle.Value)
                {
                    TryApplySharedWidthForWindow(entry.Key);
                    continue;
                }

                if (TryGetPaneHost(entry.Key, entry.Value, out var host))
                {
                    host.MarkSharedWidthDirty();
                }
            }
        }

        private static int? GetPaneWindowHandle(ExcelCustomTaskPane customTaskPane)
        {
            foreach (var entry in PanesByHwnd)
            {
                if (ReferenceEquals(entry.Value, customTaskPane))
                {
                    return entry.Key;
                }
            }

            return null;
        }

        private static void ApplyPendingSharedLayout(int windowHandle, ExcelCustomTaskPane pane)
        {
            if (!TryGetPaneHost(windowHandle, pane, out var host))
            {
                return;
            }

            try
            {
                host.ApplySharedLayoutIfNeeded();
            }
            catch (Exception ex)
            {
                ExcelInteropTrace.TraceComError("ApplyPendingSharedLayout", ex);
            }
        }

        private static bool ApplySharedWidthToPane(int windowHandle, ExcelCustomTaskPane pane, int paneWidth)
        {
            if (pane == null || paneWidth <= 0)
            {
                return false;
            }

            TryGetPaneHost(windowHandle, pane, out var host);
            if (TryGetPaneValue(windowHandle, pane, "Read pane width for shared sync", candidate => candidate.Width, out var currentWidth) &&
                currentWidth == paneWidth)
            {
                host?.ClearPendingSharedWidthSync();
                host?.NotifyResizeInteractionCompleted();
                return true;
            }

            host?.BeginSharedWidthApply(paneWidth);
            if (!TryUsePane(windowHandle, pane, "Apply shared pane width", candidate => candidate.Width = paneWidth))
            {
                host?.EndSharedWidthApply(false);
                return false;
            }

            host?.EndSharedWidthApply(true);
            host?.NotifyResizeInteractionCompleted();
            return true;
        }

        private static bool TryGetPaneHost(int windowHandle, ExcelCustomTaskPane pane, out TaskPaneHost host)
        {
            host = null;
            if (pane == null)
            {
                return false;
            }

            return TryGetPaneValue(windowHandle, pane, "Read task pane host", candidate => candidate.ContentControl as TaskPaneHost, out host) &&
                   host != null;
        }

        private static bool HasAnyVisiblePane()
        {
            foreach (var entry in SnapshotPanes())
            {
                if (TryGetPaneValue(entry.Key, entry.Value, "Read pane visibility", pane => pane.Visible, out var isVisible) &&
                    isVisible)
                {
                    return true;
                }
            }

            return false;
        }

        private static bool HasAnyVisiblePaneOnMonitor(string deviceName)
        {
            foreach (var entry in SnapshotPanes())
            {
                var entryDevice = MonitorHelper.GetMonitorDeviceName(entry.Key);
                if (!string.Equals(entryDevice, deviceName, StringComparison.OrdinalIgnoreCase)) continue;
                if (TryGetPaneValue(entry.Key, entry.Value, "Read pane visibility for monitor", pane => pane.Visible, out var isVisible) &&
                    isVisible)
                {
                    return true;
                }
            }

            return false;
        }

        private static void CleanupInvalidPanes()
        {
            foreach (var entry in SnapshotPanes())
            {
                TryGetLivePane(entry.Key, out _);
            }
        }

        private static bool TryGetLivePane(int windowHandle, out ExcelCustomTaskPane pane)
        {
            pane = null;

            if (!PanesByHwnd.TryGetValue(windowHandle, out var trackedPane))
            {
                return false;
            }

            if (!TryUsePane(
                    windowHandle,
                    trackedPane,
                    "Validate task pane",
                    candidate =>
                    {
                        var isVisible = candidate.Visible;
                        var contentControl = candidate.ContentControl;
                    }))
            {
                return false;
            }

            pane = trackedPane;
            return true;
        }

        private static bool TrySetPaneVisible(int windowHandle, ExcelCustomTaskPane pane, bool isVisible, string operation)
        {
            return TryUsePane(windowHandle, pane, operation, candidate => candidate.Visible = isVisible);
        }

        private static bool TryUsePane(int windowHandle, ExcelCustomTaskPane pane, string operation, Action<ExcelCustomTaskPane> action)
        {
            try
            {
                action(pane);
                return true;
            }
            catch (Exception ex)
            {
                HandlePaneAccessException(windowHandle, pane, operation, ex);
                return false;
            }
        }

        private static bool TryGetPaneValue<T>(int windowHandle, ExcelCustomTaskPane pane, string operation, Func<ExcelCustomTaskPane, T> getter, out T value)
        {
            try
            {
                value = getter(pane);
                return true;
            }
            catch (Exception ex)
            {
                value = default(T);
                HandlePaneAccessException(windowHandle, pane, operation, ex);
                return false;
            }
        }

        private static void HandlePaneAccessException(int windowHandle, ExcelCustomTaskPane pane, string operation, Exception exception)
        {
            if (IsDeletedPaneException(exception))
            {
                ExcelInteropTrace.TraceDebug($"Task pane for hwnd {windowHandle} is no longer valid during '{operation}'.");
            }
            else
            {
                ExcelInteropTrace.TraceComError(operation, exception);
            }

            RetirePane(windowHandle, pane, operation);
        }

        private static bool IsDeletedPaneException(Exception exception)
        {
            while (exception != null)
            {
                if (exception is ObjectDisposedException)
                {
                    return true;
                }

                var message = exception.Message;
                if (!string.IsNullOrWhiteSpace(message) &&
                    (message.IndexOf("taskpane has been deleted", StringComparison.OrdinalIgnoreCase) >= 0 ||
                     message.IndexOf("no longer valid", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return true;
                }

                exception = exception.InnerException;
            }

            return false;
        }

        private static bool IsSidedPosition(ExcelDockPosition position) =>
            position == ExcelDockPosition.msoCTPDockPositionLeft ||
            position == ExcelDockPosition.msoCTPDockPositionRight;

        private static List<KeyValuePair<int, ExcelCustomTaskPane>> SnapshotPanes()
        {
            return new List<KeyValuePair<int, ExcelCustomTaskPane>>(PanesByHwnd);
        }

        private static List<KeyValuePair<int, ExcelCustomTaskPane>> SnapshotMinimapPanes()
        {
            return new List<KeyValuePair<int, ExcelCustomTaskPane>>(MinimapPanesByHwnd);
        }

        private static void SyncMinimapForWindow(int hwnd, bool mainPaneVisible)
        {
            if (mainPaneVisible && AddInContext.PaneStateService.CurrentState.ShowMinimap)
            {
                ShowMinimapPane(hwnd);
            }
            else
            {
                HideMinimapPane(hwnd);
            }
        }

        private static void SyncMinimapVisibilityFromState()
        {
            if (AddInContext.PaneStateService.CurrentState.ShowMinimap)
            {
                // Drop stale main-pane entries (e.g. windows closed without a retire) before fanning out,
                // so we don't try to mirror a minimap onto a window that no longer exists.
                CleanupInvalidPanes();

                foreach (var entry in SnapshotPanes())
                {
                    if (TryGetPaneValue(entry.Key, entry.Value, "Read main pane visibility for minimap", pane => pane.Visible, out var visible) &&
                        visible)
                    {
                        ShowMinimapPane(entry.Key);
                    }
                }
            }
            else
            {
                foreach (var entry in SnapshotMinimapPanes())
                {
                    HideMinimapPane(entry.Key);
                }
            }
        }

        private static void ShowMinimapPane(int hwnd)
        {
            if (!MinimapPanesByHwnd.TryGetValue(hwnd, out var pane))
            {
                // ExcelDna's CustomTaskPaneFactory.CreateCustomTaskPane attaches the new pane to the
                // currently ACTIVE Excel window (there is no per-window target argument). Creating a
                // minimap for a non-active window would therefore stack a duplicate pane onto the
                // active window. Because SyncMinimapVisibilityFromState fans out to every main-pane
                // hwnd, doing so produced N minimap panes piled on a single window. Only create for the
                // active window; other windows acquire their minimap lazily when they next activate
                // (ShowForActiveWindow -> SyncMinimapForWindow), mirroring how the main pane is created
                // in GetOrCreatePane.
                var activeHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
                if (!activeHandle.HasValue || activeHandle.Value != hwnd)
                {
                    return;
                }

                try
                {
                    pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(MinimapTaskPaneHost), MinimapPaneTitle);
                }
                catch (Exception ex)
                {
                    ExcelInteropTrace.TraceComError("Create minimap pane", ex);
                    return;
                }

                (pane.ContentControl as MinimapTaskPaneHost)?.AttachWindowHandle(hwnd);
                MinimapPanesByHwnd[hwnd] = pane;
            }

            MinimapTaskPaneHost host = null;
            try
            {
                host = pane.ContentControl as MinimapTaskPaneHost;
            }
            catch (Exception)
            {
            }

            var width = PaneState.ClampMinimapWidth(AddInContext.PaneStateService.CurrentState.MinimapWidth);

            host?.BeginApplyingWidth();
            try
            {
                // Apply each property only when it actually differs. Re-assigning DockPosition/Width/
                // Visible resizes the document window and emits fresh WindowResize/WindowActivate events,
                // which can re-enter OnActiveWindowChanged -> ShowForActiveWindow -> ShowMinimapPane.
                // Keeping this idempotent makes any such re-entry a cheap no-op so the chain terminates
                // instead of churning (the perceived "infinite loop").
                if (pane.DockPosition != ExcelDockPosition.msoCTPDockPositionRight)
                {
                    pane.DockPosition = ExcelDockPosition.msoCTPDockPositionRight;
                }

                if (pane.Width != width)
                {
                    pane.Width = width;
                }

                if (!pane.Visible)
                {
                    pane.Visible = true;
                }
            }
            catch (Exception ex)
            {
                ExcelInteropTrace.TraceComError("Show minimap pane", ex);
                RetireMinimapPane(hwnd);
            }
            finally
            {
                host?.EndApplyingWidth();
            }
        }

        private static void HideMinimapPane(int hwnd)
        {
            if (!MinimapPanesByHwnd.TryGetValue(hwnd, out var pane))
            {
                return;
            }

            try
            {
                pane.Visible = false;
            }
            catch (Exception ex)
            {
                ExcelInteropTrace.TraceComError("Hide minimap pane", ex);
                RetireMinimapPane(hwnd);
            }
        }

        private static void ApplyMinimapWidth(PaneStateChangedEventArgs e)
        {
            var width = PaneState.ClampMinimapWidth(AddInContext.PaneStateService.CurrentState.MinimapWidth);
            foreach (var entry in SnapshotMinimapPanes())
            {
                if (e.SourceWindowHandle.HasValue && entry.Key == e.SourceWindowHandle.Value)
                {
                    continue;
                }

                MinimapTaskPaneHost host = null;
                try
                {
                    host = entry.Value.ContentControl as MinimapTaskPaneHost;
                }
                catch (Exception)
                {
                }

                host?.BeginApplyingWidth();
                try
                {
                    entry.Value.Width = width;
                }
                catch (Exception ex)
                {
                    ExcelInteropTrace.TraceComError("Apply minimap width", ex);
                    RetireMinimapPane(entry.Key);
                }
                finally
                {
                    host?.EndApplyingWidth();
                }
            }
        }

        private static void RetireMinimapPane(int hwnd)
        {
            if (!MinimapPanesByHwnd.TryGetValue(hwnd, out var pane))
            {
                return;
            }

            MinimapPanesByHwnd.Remove(hwnd);

            try
            {
                pane.Delete();
            }
            catch (Exception)
            {
            }
        }
    }
}
