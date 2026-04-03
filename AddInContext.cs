using XlSpeedUp.Services;

namespace XlSpeedUp
{
    internal static class AddInContext
    {
        public static ExcelInteropService ExcelService { get; private set; }

        public static PaneStateService PaneStateService { get; private set; }

        public static void Initialize()
        {
            PaneStateService = new PaneStateService();
            ExcelService = new ExcelInteropService();
            CTPManager.Initialize();
        }

        public static void Shutdown()
        {
            CTPManager.Shutdown();
            NavigatorRibbon.DisposeResources();
            ExcelService?.Dispose();
            ExcelService = null;
            PaneStateService = null;
        }
    }
}
