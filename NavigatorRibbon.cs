using System;
using System.IO;
using System.Reflection;
using System.Text;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using System.Windows.Interop;
using ExcelDna.Integration.CustomUI;
using XlHub.Services;
using XlHub.UI;
using XlHub.ViewModels;
using IRibbonControl = ExcelDna.Integration.CustomUI.IRibbonControl;
using IRibbonUI = ExcelDna.Integration.CustomUI.IRibbonUI;

namespace XlHub
{
    public class NavigatorRibbon : ExcelRibbon
    {
        private static IRibbonUI _ribbon;
        private static Image _navigatorImage;
        private static Image _goToImage;
        private static Image _fitShapeTextImage;
        private static Image _workspacesImage;
        private static Image _settingsImage;
        private static Image _minimapImage;
        private static Image _highlightVersionImage;

        public override string GetCustomUI(string ribbonId)
        {
            var xml = LoadRibbonXml();
            if (string.IsNullOrEmpty(xml))
            {
                return string.Empty;
            }

            // The "Copy QA reference" cell-menu item is a static control rather than a
            // getVisible-driven one: dynamic getVisible callbacks are not reliably honoured
            // for context-menu controls on older Office builds (e.g. Office 2016), which left
            // the item permanently hidden there. Instead we include or omit the whole
            // <contextMenus> block when the ribbon UI is built, so the item always shows when
            // enabled. The toggle therefore takes effect the next time Excel starts.
            if (!IsCopyQaReferenceEnabled())
            {
                xml = RemoveContextMenusSection(xml);
            }

            return xml;
        }

        private static string LoadRibbonXml()
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("XlHub.NavigatorRibbon.xml"))
            {
                if (stream == null)
                {
                    return string.Empty;
                }

                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        private static bool IsCopyQaReferenceEnabled()
        {
            var state = AddInContext.PaneStateService?.CurrentState;
            if (state != null)
            {
                return state.ShowCopyQaReference;
            }

            // GetCustomUI can run before AddInContext is initialised; fall back to the
            // persisted value so the setting is still honoured at first load.
            try
            {
                var path = Path.Combine(AppStorageService.GetAppDataDirectory(), "pane-state.ini");
                return PaneState.Load(path).ShowCopyQaReference;
            }
            catch (Exception)
            {
                return true;
            }
        }

        private static string RemoveContextMenusSection(string xml)
        {
            const string startTag = "<contextMenus>";
            const string endTag = "</contextMenus>";

            var start = xml.IndexOf(startTag, StringComparison.OrdinalIgnoreCase);
            var end = xml.IndexOf(endTag, StringComparison.OrdinalIgnoreCase);
            if (start < 0 || end < 0 || end < start)
            {
                return xml;
            }

            end += endTag.Length;
            return xml.Remove(start, end - start);
        }

        public void OnRibbonLoaded(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
        }

        public bool GetNavigatorPressed(IRibbonControl control)
        {
            var state = AddInContext.PaneStateService?.CurrentState;
            if (state == null) return false;
            if (state.PerMonitorVisibility)
            {
                var hwnd = AddInContext.ExcelService?.GetActiveWindowHandle();
                if (hwnd.HasValue)
                {
                    var device = MonitorHelper.GetMonitorDeviceName(hwnd.Value);
                    if (!string.IsNullOrEmpty(device) &&
                        state.MonitorVisibility.TryGetValue(device, out var vis))
                    {
                        return vis;
                    }
                }
                return false;
            }
            return state.IsPaneVisible;
        }

        public void OnNavigatorToggle(IRibbonControl control, bool isPressed)
        {
            CTPManager.SetVisible(isPressed);
        }

        public bool GetMinimapPressed(IRibbonControl control)
        {
            return AddInContext.PaneStateService?.CurrentState.ShowMinimap ?? false;
        }

        public void OnMinimapToggle(IRibbonControl control, bool isPressed)
        {
            AddInContext.PaneStateService?.UpdateShowMinimap(isPressed);
        }

        public void OnNavigatorSettingsClicked(IRibbonControl control)
        {
            var paneStateService = AddInContext.PaneStateService;
            if (paneStateService == null)
            {
                return;
            }

            IDisposable shortcutScope = null;
            try
            {
                shortcutScope = AddInContext.ExcelService?.SuspendWorkbookShortcuts();
                var currentState = paneStateService.CurrentState;
                var snapshot = new NavigatorSettingsSnapshot
                {
                    WorkbookMonitorMode = currentState.WorkbookMonitorMode,
                    BookmarkThumbnailSize = currentState.BookmarkThumbnailSize,
                    BookmarkTrackCellPosition = currentState.BookmarkTrackCellPosition,
                    NextWorkbookKey = currentState.NextWorkbookKey,
                    PrevWorkbookKey = currentState.PrevWorkbookKey,
                    LinkedWorkbookKey = currentState.LinkedWorkbookKey,
                    GoToShortcutKey = currentState.GoToShortcutKey,
                    SearchShortcutKey = currentState.SearchShortcutKey,
                    FitShapeTextShortcutKey = currentState.FitShapeTextShortcutKey,
                    HubPanelShortcutKey = currentState.HubPanelShortcutKey,
                    NavigatorTabShortcutKey = currentState.NavigatorTabShortcutKey,
                    VisualBookmarkShortcutKey = currentState.VisualBookmarkShortcutKey,
                    WorkbookSyncClosePolicy = currentState.WorkbookSyncClosePolicy,
                    PanelPositionMode = currentState.PanelPositionMode,
                    PerMonitorVisibility = currentState.PerMonitorVisibility,
                    ShowPerformanceMonitor = currentState.ShowPerformanceMonitor,
                    PerformanceMonitorIntervalSeconds = currentState.PerformanceMonitorIntervalSeconds,
                    ShowBookmarksTab = currentState.ShowBookmarksTab,
                    ShowWorkspacesTab = currentState.ShowWorkspacesTab,
                    ShowCopyQaReference = currentState.ShowCopyQaReference
                };
                var dialog = new NavigatorSettingsWindow(snapshot);
                var ownerHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
                if (ownerHandle.HasValue)
                {
                    new WindowInteropHelper(dialog).Owner = new IntPtr(ownerHandle.Value);
                }

                if (dialog.ShowDialog() == true)
                {
                    var result = dialog.Result;
                    if (result == null)
                    {
                        return;
                    }

                    paneStateService.UpdateWorkbookMonitorMode(result.WorkbookMonitorMode);
                    paneStateService.UpdateBookmarkThumbnailSize(result.BookmarkThumbnailSize);
                    paneStateService.UpdateBookmarkTrackCellPosition(result.BookmarkTrackCellPosition);
                    if (!string.Equals(result.NextWorkbookKey, currentState.NextWorkbookKey, StringComparison.Ordinal) ||
                        !string.Equals(result.PrevWorkbookKey, currentState.PrevWorkbookKey, StringComparison.Ordinal) ||
                        !string.Equals(result.LinkedWorkbookKey, currentState.LinkedWorkbookKey, StringComparison.Ordinal) ||
                        !string.Equals(result.GoToShortcutKey, currentState.GoToShortcutKey, StringComparison.Ordinal) ||
                        !string.Equals(result.SearchShortcutKey, currentState.SearchShortcutKey, StringComparison.Ordinal) ||
                        !string.Equals(result.FitShapeTextShortcutKey, currentState.FitShapeTextShortcutKey, StringComparison.Ordinal) ||
                        !string.Equals(result.HubPanelShortcutKey, currentState.HubPanelShortcutKey, StringComparison.Ordinal) ||
                        !string.Equals(result.NavigatorTabShortcutKey, currentState.NavigatorTabShortcutKey, StringComparison.Ordinal) ||
                        !string.Equals(result.VisualBookmarkShortcutKey, currentState.VisualBookmarkShortcutKey, StringComparison.Ordinal))
                    {
                        paneStateService.UpdateWorkbookShortcutKeys(
                            result.NextWorkbookKey,
                            result.PrevWorkbookKey,
                            result.LinkedWorkbookKey,
                            result.GoToShortcutKey,
                            result.SearchShortcutKey,
                            result.FitShapeTextShortcutKey,
                            result.HubPanelShortcutKey,
                            result.NavigatorTabShortcutKey,
                            result.VisualBookmarkShortcutKey);
                    }

                    paneStateService.UpdateWorkbookSyncClosePolicy(result.WorkbookSyncClosePolicy);
                    paneStateService.UpdatePanelPositionMode(result.PanelPositionMode);
                    paneStateService.UpdatePerMonitorVisibility(result.PerMonitorVisibility);
                    paneStateService.UpdateShowPerformanceMonitor(result.ShowPerformanceMonitor);
                    paneStateService.UpdatePerformanceMonitorIntervalSeconds(result.PerformanceMonitorIntervalSeconds);
                    paneStateService.UpdateShowBookmarksTab(result.ShowBookmarksTab);
                    paneStateService.UpdateShowWorkspacesTab(result.ShowWorkspacesTab);
                    paneStateService.UpdateShowCopyQaReference(result.ShowCopyQaReference);
                    InvalidateRibbon();
                }
            }
            catch (Exception exception)
            {
                MessageBox.Show(
                    $"Unable to open Navigator settings.\r\n{exception.Message}",
                    "XL Hub",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                shortcutScope?.Dispose();
            }
        }

        public void OnWorkspacesClicked(IRibbonControl control)
        {
            IDisposable shortcutScope = null;
            try
            {
                shortcutScope = AddInContext.ExcelService?.SuspendWorkbookShortcuts();
                var dialog = new WorkspacesManagerDialog();
                var ownerHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
                if (ownerHandle.HasValue)
                {
                    var ownerPtr = new IntPtr(ownerHandle.Value);
                    new WindowInteropHelper(dialog).Owner = ownerPtr;
                    CenterOnMonitor(dialog, ownerPtr);
                }

                dialog.ShowDialog();
            }
            catch (Exception exception)
            {
                MessageBox.Show(
                    $"Unable to open Workspaces.\r\n{exception.Message}",
                    "XL Hub",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                shortcutScope?.Dispose();
            }
        }

        public void OnGoToClicked(IRibbonControl control)
        {
            AddInContext.ExcelService?.OpenGoToDialog();
        }

        public void OnPinBookmarkClicked(IRibbonControl control)
        {
            AddInContext.ExcelService?.CaptureVisualBookmarkFromShortcut();
        }

        public void OnFitShapeTextClicked(IRibbonControl control)
        {
            ExecuteFitShapeTextFlow();
        }

        public void OnHighlightVersionClicked(IRibbonControl control)
        {
            AddInContext.ExcelService?.OpenVersionHighlightDialog();
        }

        public void OnCopyQaReferenceClicked(IRibbonControl control)
        {
            AddInContext.ExcelService?.CopySelectionReferenceText();
        }

        internal static void ExecuteFitShapeTextFlow()
        {
            try
            {
                var activeSheetName = AddInContext.ExcelService?.GetActiveSheetName();
                var confirmationText = string.IsNullOrWhiteSpace(activeSheetName)
                    ? "Scan the active sheet and resize shapes to reveal hidden text?"
                    : $"Scan sheet '{activeSheetName}' and resize shapes to reveal hidden text?";
                var confirmationResult = MessageBox.Show(
                    confirmationText,
                    "XL Hub",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    MessageBoxDefaultButton.Button2);
                if (confirmationResult != DialogResult.Yes)
                {
                    return;
                }

                var summary = AddInContext.ExcelService?.FitActiveSheetShapeText();
                if (summary == null)
                {
                    return;
                }

                MessageBox.Show(
                    summary.BuildDisplayText(),
                    "XL Hub",
                    MessageBoxButtons.OK,
                    summary.Failed > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
            }
            catch (Exception exception)
            {
                MessageBox.Show(
                    $"Unable to fit shape text.\r\n{exception.Message}",
                    "XL Hub",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        public void OnAboutClicked(IRibbonControl control)
        {
            try
            {
                var assembly = Assembly.GetExecutingAssembly();
                var version = GetAboutDisplayVersion(assembly);
                var author = assembly.GetCustomAttribute<AssemblyCompanyAttribute>()?.Company;
                if (string.IsNullOrWhiteSpace(author))
                {
                    author = "ducdt1298";
                }

                var dialog = new AboutWindow(version, author);
                var ownerHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
                if (ownerHandle.HasValue)
                {
                    new WindowInteropHelper(dialog).Owner = new IntPtr(ownerHandle.Value);
                }

                dialog.ShowDialog();
            }
            catch (Exception exception)
            {
                MessageBox.Show(
                    $"Unable to open About.\r\n{exception.Message}",
                    "XL Hub",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        public object GetNavigatorImage(IRibbonControl control)
        {
            if (_navigatorImage != null)
            {
                return _navigatorImage;
            }

            _navigatorImage = CreateNavigatorImage();
            return _navigatorImage;
        }

        private static Image CreateNavigatorImage()
        {
            var green = Color.FromArgb(33, 115, 70);
            var bg = Color.FromArgb(248, 250, 248);
            var softGreen = Color.FromArgb(226, 239, 218);

            var image = new Bitmap(32, 32);
            using (var g = Graphics.FromImage(image))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                var frameRect = new RectangleF(4.5f, 5f, 23f, 22f);
                using (var framePath = CreateRoundedRectanglePath(frameRect, 3f))
                {
                    using (var bgBrush = new SolidBrush(bg))
                        g.FillPath(bgBrush, framePath);

                    g.SetClip(framePath);
                    using (var sideBgBrush = new SolidBrush(softGreen))
                        g.FillRectangle(sideBgBrush, 20f, 5f, 7.5f, 22f);
                    using (var paneBrush = new SolidBrush(green))
                        g.FillRectangle(paneBrush, 21.5f, 5f, 6f, 22f);
                    g.ResetClip();

                    using (var borderPen = new Pen(green, 1.8f))
                        g.DrawPath(borderPen, framePath);
                }

                using (var dividerPen = new Pen(green, 1.4f))
                    g.DrawLine(dividerPen, 20.5f, 6.5f, 20.5f, 25.5f);

                using (var linePen = new Pen(green, 2f))
                {
                    linePen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
                    linePen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                    g.DrawLine(linePen, 8f, 11f, 16.5f, 11f);
                    g.DrawLine(linePen, 8f, 16f, 16.5f, 16f);
                    g.DrawLine(linePen, 8f, 21f, 14.5f, 21f);
                }

                using (var togglePen = new Pen(Color.White, 1.8f))
                {
                    togglePen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
                    togglePen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                    g.DrawLine(togglePen, 24.5f, 12f, 22.5f, 16f);
                    g.DrawLine(togglePen, 22.5f, 16f, 24.5f, 20f);
                }
            }

            return image;
        }

        public object GetMinimapImage(IRibbonControl control)
        {
            if (_minimapImage != null)
            {
                return _minimapImage;
            }

            _minimapImage = CreateMinimapImage();
            return _minimapImage;
        }

        private static Image CreateMinimapImage()
        {
            var green = Color.FromArgb(33, 115, 70);
            var softGreen = Color.FromArgb(210, 230, 215);
            var bg = Color.FromArgb(248, 250, 248);

            var image = new Bitmap(32, 32);
            using (var g = Graphics.FromImage(image))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                // A page with miniature content rows, and a viewport box marking the visible region.
                var frame = new RectangleF(6.5f, 4.5f, 19f, 23f);
                using (var framePath = CreateRoundedRectanglePath(frame, 3f))
                {
                    using (var bgBrush = new SolidBrush(bg))
                        g.FillPath(bgBrush, framePath);

                    g.SetClip(framePath);

                    // Highlight band behind the viewport region.
                    using (var bandBrush = new SolidBrush(softGreen))
                        g.FillRectangle(bandBrush, 6.5f, 11f, 19f, 8.5f);

                    using (var linePen = new Pen(green, 2f))
                    {
                        linePen.StartCap = LineCap.Round;
                        linePen.EndCap = LineCap.Round;
                        g.DrawLine(linePen, 9.5f, 8f, 22f, 8f);
                        g.DrawLine(linePen, 9.5f, 12.5f, 23.5f, 12.5f);
                        g.DrawLine(linePen, 9.5f, 16.5f, 18f, 16.5f);
                        g.DrawLine(linePen, 9.5f, 23.5f, 22.5f, 23.5f);
                    }

                    g.ResetClip();

                    using (var borderPen = new Pen(green, 1.8f))
                        g.DrawPath(borderPen, framePath);
                }

                using (var viewportPen = new Pen(green, 1.7f))
                    g.DrawRectangle(viewportPen, 7.5f, 11f, 17f, 8.5f);
            }

            return image;
        }

        public object GetWorkspacesImage(IRibbonControl control)
        {
            if (_workspacesImage != null)
            {
                return _workspacesImage;
            }

            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("XlHub.Assets.Icons.WorkspaceRibbon32.png"))
            {
                if (stream == null)
                {
                    return null;
                }

                using (var sourceImage = Image.FromStream(stream))
                {
                    _workspacesImage = new Bitmap(sourceImage);
                }

                return _workspacesImage;
            }
        }

        public object GetGoToImage(IRibbonControl control)
        {
            if (_goToImage != null)
            {
                return _goToImage;
            }

            _goToImage = CreateGoToImage();
            return _goToImage;
        }

        public object GetSettingsImage(IRibbonControl control)
        {
            if (_settingsImage != null)
            {
                return _settingsImage;
            }

            _settingsImage = CreateSettingsImage();
            return _settingsImage;
        }

        public object GetFitShapeTextImage(IRibbonControl control)
        {
            if (_fitShapeTextImage != null)
            {
                return _fitShapeTextImage;
            }

            _fitShapeTextImage = CreateFitShapeTextImage();
            return _fitShapeTextImage;
        }

        public object GetHighlightVersionImage(IRibbonControl control)
        {
            if (_highlightVersionImage != null)
            {
                return _highlightVersionImage;
            }

            _highlightVersionImage = CreateHighlightVersionImage();
            return _highlightVersionImage;
        }

        private static Image CreateSettingsImage()
        {
            var image = new Bitmap(32, 32);
            using (var graphics = Graphics.FromImage(image))
            using (var gearBrush = new SolidBrush(Color.FromArgb(33, 115, 70)))
            using (var centerBrush = new SolidBrush(Color.White))
            using (var ringPen = new Pen(Color.FromArgb(33, 115, 70), 2f))
            {
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.Clear(Color.Transparent);

                for (var index = 0; index < 8; index++)
                {
                    graphics.ResetTransform();
                    graphics.TranslateTransform(16f, 16f);
                    graphics.RotateTransform(index * 45f);
                    graphics.FillRectangle(gearBrush, -2.5f, -14.5f, 5f, 6f);
                }

                graphics.ResetTransform();
                graphics.FillEllipse(gearBrush, 7f, 7f, 18f, 18f);
                graphics.FillEllipse(centerBrush, 12f, 12f, 8f, 8f);
                graphics.DrawEllipse(ringPen, 12f, 12f, 8f, 8f);
            }

            return image;
        }

        private static string GetAboutDisplayVersion(Assembly assembly)
        {
            var version = assembly?.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
            if (string.IsNullOrWhiteSpace(version))
            {
                version = assembly?.GetName().Version?.ToString() ?? "1.7.2";
            }

            var plusIndex = version.IndexOf('+');
            if (plusIndex >= 0)
            {
                version = version.Substring(0, plusIndex);
            }

            version = version.Trim();
            if (!version.StartsWith("v", StringComparison.OrdinalIgnoreCase))
            {
                version = "v" + version;
            }

            return version;
        }

        private static Image CreateFitShapeTextImage()
        {
            var green = Color.FromArgb(33, 115, 70);
            var softGreen = Color.FromArgb(226, 239, 218);
            var bg = Color.FromArgb(248, 250, 248);

            var image = new Bitmap(32, 32);
            using (var graphics = Graphics.FromImage(image))
            using (var borderPen = new Pen(green, 1.8f))
            using (var arrowPen = new Pen(green, 2f))
            using (var textPen = new Pen(green, 1.8f))
            using (var fillBrush = new SolidBrush(bg))
            using (var accentBrush = new SolidBrush(softGreen))
            {
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                graphics.Clear(Color.Transparent);

                var shapeRect = new RectangleF(6f, 8f, 20f, 16f);
                using (var shapePath = CreateRoundedRectanglePath(shapeRect, 3f))
                {
                    graphics.FillPath(fillBrush, shapePath);
                    graphics.FillRectangle(accentBrush, 10f, 11f, 12f, 10f);
                    graphics.DrawPath(borderPen, shapePath);
                }

                textPen.StartCap = LineCap.Round;
                textPen.EndCap = LineCap.Round;
                graphics.DrawLine(textPen, 11.5f, 14f, 20.5f, 14f);
                graphics.DrawLine(textPen, 11.5f, 18f, 18.5f, 18f);

                arrowPen.StartCap = LineCap.Round;
                arrowPen.EndCap = LineCap.Round;
                graphics.DrawLine(arrowPen, 4.5f, 16f, 8f, 16f);
                graphics.DrawLine(arrowPen, 8f, 16f, 6.1f, 14.1f);
                graphics.DrawLine(arrowPen, 8f, 16f, 6.1f, 17.9f);
                graphics.DrawLine(arrowPen, 27.5f, 16f, 24f, 16f);
                graphics.DrawLine(arrowPen, 24f, 16f, 25.9f, 14.1f);
                graphics.DrawLine(arrowPen, 24f, 16f, 25.9f, 17.9f);
            }

            return image;
        }

        private static Image CreateGoToImage()
        {
            var green = Color.FromArgb(33, 115, 70);
            var softGreen = Color.FromArgb(226, 239, 218);

            var image = new Bitmap(32, 32);
            using (var g = Graphics.FromImage(image))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                using (var fillBrush = new SolidBrush(softGreen))
                    g.FillEllipse(fillBrush, 10.5f, 10.5f, 11f, 11f);

                using (var ringPen = new Pen(green, 2f))
                using (var hairPen = new Pen(green, 2.2f))
                using (var centerBrush = new SolidBrush(green))
                {
                    ringPen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
                    ringPen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                    hairPen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
                    hairPen.EndCap = System.Drawing.Drawing2D.LineCap.Round;

                    g.DrawEllipse(ringPen, 8.5f, 8.5f, 15f, 15f);
                    g.DrawLine(hairPen, 16f, 4.5f, 16f, 9f);
                    g.DrawLine(hairPen, 16f, 23f, 16f, 27.5f);
                    g.DrawLine(hairPen, 4.5f, 16f, 9f, 16f);
                    g.DrawLine(hairPen, 23f, 16f, 27.5f, 16f);
                    g.FillEllipse(centerBrush, 14f, 14f, 4f, 4f);
                }
            }

            return image;
        }

        private static Image CreateHighlightVersionImage()
        {
            var green = Color.FromArgb(33, 115, 70);
            var highlight = Color.FromArgb(255, 235, 59);

            var image = new Bitmap(32, 32);
            using (var g = Graphics.FromImage(image))
            using (var highlightBrush = new SolidBrush(highlight))
            using (var linePen = new Pen(green, 2f))
            using (var fadePen = new Pen(Color.FromArgb(150, 33, 115, 70), 2f))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                linePen.StartCap = LineCap.Round;
                linePen.EndCap = LineCap.Round;
                fadePen.StartCap = LineCap.Round;
                fadePen.EndCap = LineCap.Round;

                // Rows of text, with the third row highlighted yellow.
                g.DrawLine(fadePen, 6f, 7f, 26f, 7f);
                g.DrawLine(fadePen, 6f, 13f, 22f, 13f);

                g.FillRectangle(highlightBrush, 4f, 17f, 24f, 6f);
                g.DrawLine(linePen, 6f, 20f, 26f, 20f);

                g.DrawLine(fadePen, 6f, 26f, 20f, 26f);
            }

            return image;
        }

        private static GraphicsPath CreateRoundedRectanglePath(RectangleF bounds, float radius)
        {
            var safeRadius = Math.Max(0f, radius);
            var diameter = safeRadius * 2f;
            var path = new GraphicsPath();

            if (diameter <= 0f)
            {
                path.AddRectangle(bounds);
                path.CloseFigure();
                return path;
            }

            path.AddArc(bounds.X, bounds.Y, diameter, diameter, 180, 90);
            path.AddArc(bounds.Right - diameter, bounds.Y, diameter, diameter, 270, 90);
            path.AddArc(bounds.Right - diameter, bounds.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void CenterOnMonitor(System.Windows.Window window, IntPtr ownerHwnd)
        {
            window.SourceInitialized += (s, e) =>
            {
                var source = HwndSource.FromHwnd(new WindowInteropHelper(window).Handle);
                if (source?.CompositionTarget == null)
                {
                    return;
                }

                var toWpf = source.CompositionTarget.TransformFromDevice;
                var screen = System.Windows.Forms.Screen.FromHandle(ownerHwnd);
                var wa = screen.WorkingArea;
                var topLeft = toWpf.Transform(new System.Windows.Point(wa.Left, wa.Top));
                var bottomRight = toWpf.Transform(new System.Windows.Point(wa.Right, wa.Bottom));
                var wpfWidth = bottomRight.X - topLeft.X;
                var wpfHeight = bottomRight.Y - topLeft.Y;
                window.Left = topLeft.X + (wpfWidth - window.Width) / 2.0;
                window.Top = topLeft.Y + (wpfHeight - window.Height) / 2.0;
            };
        }

        internal static void InvalidateRibbon()
        {
            try
            {
                _ribbon?.Invalidate();
            }
            catch (Exception)
            {
            }
        }

        internal static void DisposeResources()
        {
            _navigatorImage?.Dispose();
            _goToImage?.Dispose();
            _fitShapeTextImage?.Dispose();
            _workspacesImage?.Dispose();
            _settingsImage?.Dispose();
            _minimapImage?.Dispose();
            _highlightVersionImage?.Dispose();
            _navigatorImage = null;
            _goToImage = null;
            _fitShapeTextImage = null;
            _workspacesImage = null;
            _settingsImage = null;
            _minimapImage = null;
            _highlightVersionImage = null;
            _ribbon = null;
        }
    }
}
