using ExcelDna.Integration;

namespace XlHub
{
    public static class WorkbookShortcuts
    {
        [ExcelCommand]
        public static void SwitchToNextWorkbook()
        {
            AddInContext.ExcelService?.SwitchToAdjacentWorkbook(next: true);
        }

        [ExcelCommand]
        public static void SwitchToPreviousWorkbook()
        {
            AddInContext.ExcelService?.SwitchToAdjacentWorkbook(next: false);
        }
    }
}
