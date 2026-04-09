using XlPilot.Services;

namespace XlPilot
{
    internal static class AddInContext
    {
        public static ExcelInteropService ExcelService { get; private set; }

        public static PaneStateService PaneStateService { get; private set; }

        public static void Initialize()
        {
            PaneStateService = new PaneStateService();
            ExcelService = new ExcelInteropService(PaneStateService);
            CTPManager.Initialize();
        }

        public static void Shutdown()
        {
            CTPManager.Shutdown();
            NavigatorRibbon.DisposeResources();
            ExcelService?.Dispose();
            PaneStateService?.Dispose();
            ExcelService = null;
            PaneStateService = null;
        }
    }
}
