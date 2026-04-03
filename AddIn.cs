using ExcelDna.Integration;

namespace XlSpeedUp
{
    public class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            AddInContext.Initialize();

            if (AddInContext.PaneStateService.CurrentState.IsPaneVisible)
            {
                CTPManager.ShowForActiveWindow();
            }
        }

        public void AutoClose()
        {
            AddInContext.Shutdown();
        }
    }
}
