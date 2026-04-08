using System;
using System.Collections.Generic;
using ExcelDna.Integration.CustomUI;
using XlPilot.Services;
using XlPilot.UI;
using ExcelCustomTaskPane = ExcelDna.Integration.CustomUI.CustomTaskPane;
using ExcelDockPosition = ExcelDna.Integration.CustomUI.MsoCTPDockPosition;

namespace XlPilot
{
    internal static class CTPManager
    {
        private const string PaneTitle = "XL Pilot";
        private static readonly Dictionary<int, ExcelCustomTaskPane> PanesByHwnd = new Dictionary<int, ExcelCustomTaskPane>();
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

            foreach (var pane in PanesByHwnd.Values)
            {
                try
                {
                    pane.VisibleStateChange -= OnPaneVisibleStateChange;
                    pane.DockPositionStateChange -= OnPaneDockPositionStateChange;
                    pane.Visible = false;
                    pane.Delete();
                }
                catch (Exception)
                {
                }
            }

            PanesByHwnd.Clear();
            _isInitialized = false;
        }

        public static void ShowForActiveWindow()
        {
            var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
            if (!hwnd.HasValue)
            {
                return;
            }

            var pane = GetOrCreatePane(hwnd.Value, out var isNewPane);
            if (isNewPane)
            {
                ApplyStateToPane(pane);
            }

            _isShowingPaneForActiveWindow = true;
            try
            {
                pane.Visible = true;
            }
            finally
            {
                _isShowingPaneForActiveWindow = false;
            }

            ApplyPendingSharedLayout(pane);
            AddInContext.PaneStateService.UpdatePaneVisible(true);
            NavigatorRibbon.InvalidateRibbon();
        }

        internal static bool TryGetPaneWidth(int windowHandle, out int paneWidth)
        {
            paneWidth = 0;

            if (!PanesByHwnd.TryGetValue(windowHandle, out var pane))
            {
                return false;
            }

            try
            {
                paneWidth = pane.Width;
                return paneWidth > 0;
            }
            catch (Exception)
            {
                paneWidth = 0;
                return false;
            }
        }

        internal static void ApplySharedWidthForWindow(int windowHandle)
        {
            if (!PanesByHwnd.TryGetValue(windowHandle, out var pane))
            {
                return;
            }

            var paneWidth = AddInContext.PaneStateService.CurrentState.PaneWidth;
            if (paneWidth <= 0)
            {
                return;
            }

            var host = GetPaneHost(pane);
            try
            {
                if (pane.Width == paneWidth)
                {
                    host?.ClearPendingSharedWidthSync();
                    host?.NotifyResizeInteractionCompleted();
                    return;
                }

                host?.BeginSharedWidthApply(paneWidth);
                pane.Width = paneWidth;
                host?.EndSharedWidthApply(true);
                host?.NotifyResizeInteractionCompleted();
            }
            catch (Exception)
            {
                host?.EndSharedWidthApply(false);
            }
        }

        public static void SetVisible(bool isVisible)
        {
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
                    foreach (var pane in PanesByHwnd.Values)
                    {
                        try
                        {
                            pane.Visible = false;
                        }
                        catch (Exception)
                        {
                        }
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
            if (PanesByHwnd.TryGetValue(hwnd, out var existingPane))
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

        private static void ApplyStateToPane(ExcelCustomTaskPane pane)
        {
            var state = AddInContext.PaneStateService.CurrentState;
            pane.DockPosition = state.DockPosition;

            if (state.PaneWidth > 0)
            {
                ApplySharedWidthToPane(pane, state.PaneWidth);
            }
        }

        private static void OnActiveWindowChanged(object sender, EventArgs e)
        {
            if (AddInContext.PaneStateService.CurrentState.IsPaneVisible)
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
                AddInContext.PaneStateService.UpdatePaneVisible(HasAnyVisiblePane());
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
            var position = customTaskPane.DockPosition;
            AddInContext.PaneStateService.UpdateDockPosition(position, sourceWindowHandle);

            if (customTaskPane.Width > 0 &&
                (position == ExcelDockPosition.msoCTPDockPositionLeft ||
                 position == ExcelDockPosition.msoCTPDockPositionRight))
            {
                AddInContext.PaneStateService.UpdatePaneWidth(customTaskPane.Width, sourceWindowHandle);
            }
        }

        private static void OnPaneStateChanged(object sender, PaneStateChangedEventArgs e)
        {
            if (_isApplyingSharedState)
            {
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.DockPosition)
            {
                ApplySharedDockPosition(e);
                return;
            }

            if (e.ChangeKind == PaneStateChangeKind.PaneWidth)
            {
                ApplySharedPaneWidth(e);
            }
        }

        private static void ApplySharedDockPosition(PaneStateChangedEventArgs e)
        {
            _isApplyingSharedState = true;
            try
            {
                var state = AddInContext.PaneStateService.CurrentState;
                foreach (var entry in PanesByHwnd)
                {
                    if (e.SourceWindowHandle.HasValue &&
                        entry.Key == e.SourceWindowHandle.Value)
                    {
                        continue;
                    }

                    var pane = entry.Value;
                    try
                    {
                        if (pane.DockPosition != state.DockPosition)
                        {
                            pane.DockPosition = state.DockPosition;
                        }
                    }
                    catch (Exception)
                    {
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
            foreach (var entry in PanesByHwnd)
            {
                if (e.SourceWindowHandle.HasValue &&
                    entry.Key == e.SourceWindowHandle.Value)
                {
                    continue;
                }

                if (activeWindowHandle.HasValue &&
                    entry.Key == activeWindowHandle.Value)
                {
                    ApplySharedWidthForWindow(entry.Key);
                    continue;
                }

                GetPaneHost(entry.Value)?.MarkSharedWidthDirty();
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

        private static void ApplyPendingSharedLayout(ExcelCustomTaskPane pane)
        {
            GetPaneHost(pane)?.ApplySharedLayoutIfNeeded();
        }

        private static void ApplySharedWidthToPane(ExcelCustomTaskPane pane, int paneWidth)
        {
            if (pane == null || paneWidth <= 0)
            {
                return;
            }

            var host = GetPaneHost(pane);
            try
            {
                if (pane.Width == paneWidth)
                {
                    host?.ClearPendingSharedWidthSync();
                    host?.NotifyResizeInteractionCompleted();
                    return;
                }

                host?.BeginSharedWidthApply(paneWidth);
                pane.Width = paneWidth;
                host?.EndSharedWidthApply(true);
                host?.NotifyResizeInteractionCompleted();
            }
            catch (Exception)
            {
                host?.EndSharedWidthApply(false);
            }
        }

        private static TaskPaneHost GetPaneHost(ExcelCustomTaskPane pane)
        {
            return pane?.ContentControl as TaskPaneHost;
        }

        private static bool HasAnyVisiblePane()
        {
            foreach (var pane in PanesByHwnd.Values)
            {
                try
                {
                    if (pane.Visible)
                    {
                        return true;
                    }
                }
                catch (Exception)
                {
                }
            }

            return false;
        }
    }
}
