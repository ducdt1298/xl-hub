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
using IRibbonControl = ExcelDna.Integration.CustomUI.IRibbonControl;
using IRibbonUI = ExcelDna.Integration.CustomUI.IRibbonUI;

namespace XlHub
{
    public class NavigatorRibbon : ExcelRibbon
    {
        private static IRibbonUI _ribbon;
        private static Image _navigatorImage;
        private static Image _goToImage;
        private static Image _workspacesImage;
        private static Image _settingsImage;

        public override string GetCustomUI(string ribbonId)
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

        public void OnRibbonLoaded(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
        }

        public bool GetNavigatorPressed(IRibbonControl control)
        {
            return AddInContext.PaneStateService?.CurrentState.IsPaneVisible ?? false;
        }

        public void OnNavigatorToggle(IRibbonControl control, bool isPressed)
        {
            CTPManager.SetVisible(isPressed);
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
                var dialog = new NavigatorSettingsWindow(
                    currentState.WorkbookMonitorMode,
                    currentState.NextWorkbookKey,
                    currentState.PrevWorkbookKey,
                    currentState.LinkedWorkbookKey,
                    currentState.GoToShortcutKey,
                    currentState.WorkbookSyncClosePolicy,
                    currentState.PanelPositionMode,
                    currentState.HorizontalLayoutOnPortrait,
                    currentState.ShowNotesTab,
                    currentState.ShowWorkspacesTab);
                var ownerHandle = AddInContext.ExcelService?.GetActiveWindowHandle();
                if (ownerHandle.HasValue)
                {
                    new WindowInteropHelper(dialog).Owner = new IntPtr(ownerHandle.Value);
                }

                if (dialog.ShowDialog() == true)
                {
                    paneStateService.UpdateWorkbookMonitorMode(dialog.SelectedMonitorMode);
                    if (!string.Equals(dialog.SelectedNextKey, currentState.NextWorkbookKey, StringComparison.Ordinal) ||
                        !string.Equals(dialog.SelectedPrevKey, currentState.PrevWorkbookKey, StringComparison.Ordinal) ||
                        !string.Equals(dialog.SelectedLinkedKey, currentState.LinkedWorkbookKey, StringComparison.Ordinal) ||
                        !string.Equals(dialog.SelectedGoToKey, currentState.GoToShortcutKey, StringComparison.Ordinal))
                    {
                        paneStateService.UpdateWorkbookShortcutKeys(
                            dialog.SelectedNextKey,
                            dialog.SelectedPrevKey,
                            dialog.SelectedLinkedKey,
                            dialog.SelectedGoToKey);
                    }

                    paneStateService.UpdateWorkbookSyncClosePolicy(dialog.SelectedSyncClosePolicy);
                    paneStateService.UpdatePanelPositionMode(dialog.SelectedPanelPositionMode);
                    paneStateService.UpdateHorizontalLayoutOnPortrait(dialog.SelectedHorizontalLayoutOnPortrait);
                    paneStateService.UpdateShowNotesTab(dialog.SelectedShowNotesTab);
                    paneStateService.UpdateShowWorkspacesTab(dialog.SelectedShowWorkspacesTab);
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

        public void OnAboutClicked(IRibbonControl control)
        {
            var assembly = Assembly.GetExecutingAssembly();
            var version = assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
            if (string.IsNullOrWhiteSpace(version))
            {
                version = assembly.GetName().Version?.ToString() ?? "1.3.2";
            }

            var author = assembly.GetCustomAttribute<AssemblyCompanyAttribute>()?.Company;
            if (string.IsNullOrWhiteSpace(author))
            {
                author = "ducdt1298";
            }

            if (!version.StartsWith("v", StringComparison.OrdinalIgnoreCase))
            {
                version = "v" + version;
            }

            MessageBox.Show(
                $"XL Hub\r\nVersion: {version}\r\nAuthor: {author}",
                "About XL Hub",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }

        public object GetNavigatorImage(IRibbonControl control)
        {
            if (_navigatorImage != null)
            {
                return _navigatorImage;
            }

            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("XlHub.Assets.Icons.NavigatorRibbon32.png"))
            {
                if (stream == null)
                {
                    return null;
                }

                using (var sourceImage = Image.FromStream(stream))
                {
                    _navigatorImage = new Bitmap(sourceImage);
                }

                return _navigatorImage;
            }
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

        private static Image CreateGoToImage()
        {
            var image = new Bitmap(32, 32);
            using (var g = Graphics.FromImage(image))
            using (var gridPen = new Pen(Color.FromArgb(150, 150, 150), 1f))
            using (var highlightBrush = new SolidBrush(Color.FromArgb(33, 115, 70)))
            using (var crosshairPen = new Pen(Color.FromArgb(33, 115, 70), 2f))
            using (var borderPen = new Pen(Color.FromArgb(100, 100, 100), 1.5f))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                const float gx = 3f, gy = 2f, gw = 23f, gh = 18f;
                var col1 = gx + gw / 3f;
                var col2 = gx + 2f * gw / 3f;
                var row1 = gy + gh / 3f;
                var row2 = gy + 2f * gh / 3f;

                g.FillRectangle(highlightBrush, col2, gy, gw - (col2 - gx), gh / 3f);

                g.DrawRectangle(borderPen, gx, gy, gw, gh);
                g.DrawLine(gridPen, col1, gy, col1, gy + gh);
                g.DrawLine(gridPen, col2, gy, col2, gy + gh);
                g.DrawLine(gridPen, gx, row1, gx + gw, row1);
                g.DrawLine(gridPen, gx, row2, gx + gw, row2);

                const float cx = 16f, cy = 27f, r = 3.5f;
                g.DrawEllipse(crosshairPen, cx - r, cy - r, r * 2, r * 2);
                g.DrawLine(crosshairPen, cx - r - 3f, cy, cx - r - 0.5f, cy);
                g.DrawLine(crosshairPen, cx + r + 0.5f, cy, cx + r + 3f, cy);
                g.DrawLine(crosshairPen, cx, cy - r - 3f, cx, cy - r - 0.5f);
                g.DrawLine(crosshairPen, cx, cy + r + 0.5f, cx, cy + r + 3f);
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
            _workspacesImage?.Dispose();
            _settingsImage?.Dispose();
            _navigatorImage = null;
            _goToImage = null;
            _workspacesImage = null;
            _settingsImage = null;
            _ribbon = null;
        }
    }
}
