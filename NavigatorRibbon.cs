using System;
using System.IO;
using System.Reflection;
using System.Text;
using System.Drawing;
using ExcelDna.Integration.CustomUI;
using IRibbonControl = ExcelDna.Integration.CustomUI.IRibbonControl;
using IRibbonUI = ExcelDna.Integration.CustomUI.IRibbonUI;

namespace XlSpeedUp
{
    public class NavigatorRibbon : ExcelRibbon
    {
        private static IRibbonUI _ribbon;
        private static Image _navigatorImage;

        public override string GetCustomUI(string ribbonId)
        {
            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("XlSpeedUp.NavigatorRibbon.xml"))
            using (var reader = new StreamReader(stream, Encoding.UTF8))
            {
                return reader.ReadToEnd();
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

        public object GetNavigatorImage(IRibbonControl control)
        {
            if (_navigatorImage != null)
            {
                return _navigatorImage;
            }

            var assembly = Assembly.GetExecutingAssembly();
            using (var stream = assembly.GetManifestResourceStream("XlSpeedUp.Assets.Icons.NavigatorRibbon32.png"))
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
    }
}
