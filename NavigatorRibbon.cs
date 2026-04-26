using System;
using System.IO;
using System.Reflection;
using System.Text;
using System.Drawing;
using System.Windows.Forms;
using ExcelDna.Integration.CustomUI;
using XlPilot.Services;
using IRibbonControl = ExcelDna.Integration.CustomUI.IRibbonControl;
using IRibbonUI = ExcelDna.Integration.CustomUI.IRibbonUI;

namespace XlPilot
{
    public class NavigatorRibbon : ExcelRibbon
    {
        private static IRibbonUI _ribbon;
        private static Image _navigatorImage;

        public override string GetCustomUI(string ribbonId)
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("XlPilot.NavigatorRibbon.xml"))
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

        public int GetMonitorModeIndex(IRibbonControl control)
        {
            return (int)(AddInContext.PaneStateService?.CurrentState.WorkbookMonitorMode ??
                         WorkbookMonitorMode.All);
        }

        public void OnMonitorModeChanged(IRibbonControl control, string selectedId, int selectedIndex)
        {
            AddInContext.PaneStateService?.UpdateWorkbookMonitorMode((WorkbookMonitorMode)selectedIndex);
            InvalidateRibbon();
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
                $"XL Pilot\r\nVersion: {version}\r\nAuthor: {author}",
                "About XL Pilot",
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
            using (var stream = assembly.GetManifestResourceStream("XlPilot.Assets.Icons.NavigatorRibbon32.png"))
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
            _navigatorImage = null;
            _ribbon = null;
        }
    }
}
