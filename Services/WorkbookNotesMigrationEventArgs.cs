using System;

namespace XlPilot.Services
{
    internal sealed class WorkbookNotesMigrationEventArgs : EventArgs
    {
        public WorkbookNotesMigrationEventArgs(
            string sourceWorkbookKey,
            string destinationWorkbookKey,
            string workbookName,
            string fullPath)
        {
            SourceWorkbookKey = sourceWorkbookKey;
            DestinationWorkbookKey = destinationWorkbookKey;
            WorkbookName = workbookName;
            FullPath = fullPath;
        }

        public string SourceWorkbookKey { get; }

        public string DestinationWorkbookKey { get; }

        public string WorkbookName { get; }

        public string FullPath { get; }
    }
}
