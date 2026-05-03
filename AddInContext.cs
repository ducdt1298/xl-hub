using XlHub.Services;

namespace XlHub
{
    internal static class AddInContext
    {
        public static ExcelInteropService ExcelService { get; private set; }

        public static PaneStateService PaneStateService { get; private set; }

        public static WorkbookNotesStoreService NotesStoreService { get; private set; }

        public static WorkspaceStoreService WorkspaceStoreService { get; private set; }

        public static void Initialize()
        {
            PaneStateService = new PaneStateService();
            NotesStoreService = new WorkbookNotesStoreService();
            WorkspaceStoreService = new WorkspaceStoreService();
            ExcelService = new ExcelInteropService(PaneStateService, NotesStoreService);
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
            NotesStoreService = null;
            WorkspaceStoreService = null;
        }
    }
}
