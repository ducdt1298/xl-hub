using ExcelDna.Integration;

namespace XlHub
{
    public static class VersionHighlightUndoCommand
    {
        public const string CommandName = "XLHUB_UNDO_HIGHLIGHT_VERSION";

        [ExcelCommand(Name = CommandName)]
        public static void Run()
        {
            AddInContext.ExcelService?.UndoLastVersionHighlight();
        }
    }
}
