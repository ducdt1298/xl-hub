using System;

namespace XlPilot.Services
{
    internal sealed class WorkbookNotesMigrationEventArgs : EventArgs
    {
        public WorkbookNotesMigrationEventArgs(
            string sourceNotesGroupKey,
            string destinationNotesGroupKey,
            string workbookName,
            string fullPath)
        {
            SourceNotesGroupKey = sourceNotesGroupKey;
            DestinationNotesGroupKey = destinationNotesGroupKey;
            WorkbookName = workbookName;
            FullPath = fullPath;
        }

        public string SourceNotesGroupKey { get; }

        public string DestinationNotesGroupKey { get; }

        public string WorkbookName { get; }

        public string FullPath { get; }
    }
}
