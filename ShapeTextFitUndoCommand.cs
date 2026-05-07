using ExcelDna.Integration;

namespace XlHub
{
    public static class ShapeTextFitUndoCommand
    {
        public const string CommandName = "XLHUB_UNDO_FIT_SHAPE_TEXT";

        [ExcelCommand(Name = CommandName)]
        public static void Run()
        {
            AddInContext.ExcelService?.UndoLastShapeTextFit();
        }
    }
}
