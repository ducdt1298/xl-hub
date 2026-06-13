using XlHub.Services;

namespace XlHub
{
    internal static class AddInContext
    {
        public static ExcelInteropService ExcelService { get; private set; }

        public static PaneStateService PaneStateService { get; private set; }

        public static VisualBookmarkStoreService VisualBookmarkStoreService { get; private set; }

        public static VisualBookmarkCaptureService VisualBookmarkCaptureService { get; private set; }

        public static WorkspaceStoreService WorkspaceStoreService { get; private set; }

        public static void Initialize()
        {
            PaneStateService = new PaneStateService();
            VisualBookmarkStoreService = new VisualBookmarkStoreService();
            WorkspaceStoreService = new WorkspaceStoreService();
            ExcelService = new ExcelInteropService(PaneStateService);
            VisualBookmarkCaptureService = new VisualBookmarkCaptureService(ExcelService, VisualBookmarkStoreService);
            CTPManager.Initialize();
        }

        public static void Shutdown()
        {
            CTPManager.Shutdown();
            NavigatorRibbon.DisposeResources();
            VisualBookmarkCaptureService?.Dispose();
            ExcelService?.Dispose();
            PaneStateService?.Dispose();
            ExcelService = null;
            PaneStateService = null;
            VisualBookmarkCaptureService = null;
            VisualBookmarkStoreService = null;
            WorkspaceStoreService = null;
        }
    }
}
