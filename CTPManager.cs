using System;
using System.Collections.Generic;
using ExcelDna.Integration.CustomUI;
using XlSpeedUp.UI;
using ExcelCustomTaskPane = ExcelDna.Integration.CustomUI.CustomTaskPane;
using ExcelDockPosition = ExcelDna.Integration.CustomUI.MsoCTPDockPosition;

namespace XlSpeedUp
{
    internal static class CTPManager
    {
        private const string PaneTitle = "XL SpeedUp";
        private static readonly Dictionary<int, ExcelCustomTaskPane> PanesByHwnd = new Dictionary<int, ExcelCustomTaskPane>();
        private static bool _isInitialized;

        public static void Initialize()
        {
            if (_isInitialized)
            {
                return;
            }

            _isInitialized = true;
            AddInContext.ExcelService.ActiveWindowChanged += OnActiveWindowChanged;
        }

        public static void Shutdown()
        {
            if (!_isInitialized)
            {
                return;
            }

            AddInContext.ExcelService.ActiveWindowChanged -= OnActiveWindowChanged;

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

            var pane = GetOrCreatePane(hwnd.Value);
            ApplyStateToPane(pane);
            pane.Visible = true;
            AddInContext.PaneStateService.UpdatePaneVisible(true);
            NavigatorRibbon.InvalidateRibbon();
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

                NavigatorRibbon.InvalidateRibbon();
            }
        }

        private static ExcelCustomTaskPane GetOrCreatePane(int hwnd)
        {
            if (PanesByHwnd.TryGetValue(hwnd, out var existingPane))
            {
                return existingPane;
            }

            var pane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(TaskPaneHost), PaneTitle);
            pane.VisibleStateChange += OnPaneVisibleStateChange;
            pane.DockPositionStateChange += OnPaneDockPositionStateChange;
            PanesByHwnd[hwnd] = pane;
            return pane;
        }

        private static void ApplyStateToPane(ExcelCustomTaskPane pane)
        {
            var state = AddInContext.PaneStateService.CurrentState;
            pane.DockPosition = state.DockPosition;

            if (state.PaneWidth > 0)
            {
                pane.Width = state.PaneWidth;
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
            AddInContext.PaneStateService.UpdatePaneVisible(customTaskPane.Visible);

            if (customTaskPane.Visible && customTaskPane.Width > 0)
            {
                AddInContext.PaneStateService.UpdatePaneWidth(customTaskPane.Width);
            }

            if (!customTaskPane.Visible)
            {
                foreach (var pane in PanesByHwnd.Values)
                {
                    if (ReferenceEquals(pane, customTaskPane))
                    {
                        continue;
                    }

                    try
                    {
                        pane.Visible = false;
                    }
                    catch (Exception)
                    {
                    }
                }
            }

            NavigatorRibbon.InvalidateRibbon();
        }

        private static void OnPaneDockPositionStateChange(ExcelCustomTaskPane customTaskPane)
        {
            var position = customTaskPane.DockPosition;
            AddInContext.PaneStateService.UpdateDockPosition(position);

            if (customTaskPane.Width > 0 &&
                (position == ExcelDockPosition.msoCTPDockPositionLeft ||
                 position == ExcelDockPosition.msoCTPDockPositionRight))
            {
                AddInContext.PaneStateService.UpdatePaneWidth(customTaskPane.Width);
            }

            foreach (var pane in PanesByHwnd.Values)
            {
                if (ReferenceEquals(pane, customTaskPane))
                {
                    continue;
                }

                try
                {
                    pane.DockPosition = position;
                    if (customTaskPane.Width > 0)
                    {
                        pane.Width = customTaskPane.Width;
                    }
                }
                catch (Exception)
                {
                }
            }
        }
    }
}
