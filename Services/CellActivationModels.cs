using System;

namespace XlHub.Services
{
    internal sealed class CellActivationCompletion
    {
        public CellActivationCompletion(
            bool isSuccess,
            Exception error = null,
            string sheetName = null,
            string cellAddress = null)
        {
            IsSuccess = isSuccess;
            Error = error;
            SheetName = sheetName;
            CellAddress = cellAddress;
        }

        public bool IsSuccess { get; }

        public Exception Error { get; }

        public string SheetName { get; }

        public string CellAddress { get; }
    }

    internal enum NoteNamedRangeResolveStatus
    {
        NotRequested,
        Resolved,
        NotFound,
        InvalidReference,
        Failed
    }

    internal sealed class NoteCellLocation
    {
        public NoteCellLocation(
            NoteNamedRangeResolveStatus status,
            string sheetName = null,
            string cellAddress = null,
            Exception error = null)
        {
            Status = status;
            SheetName = sheetName;
            CellAddress = cellAddress;
            Error = error;
        }

        public NoteNamedRangeResolveStatus Status { get; }

        public bool IsResolved => Status == NoteNamedRangeResolveStatus.Resolved;

        public string SheetName { get; }

        public string CellAddress { get; }

        public Exception Error { get; }
    }

    internal sealed class NoteNamedRangeCreationResult
    {
        public NoteNamedRangeCreationResult(
            bool isSuccess,
            string namedRangeName = null,
            string sheetName = null,
            string cellAddress = null,
            Exception error = null)
        {
            IsSuccess = isSuccess;
            NamedRangeName = namedRangeName;
            SheetName = sheetName;
            CellAddress = cellAddress;
            Error = error;
        }

        public bool IsSuccess { get; }

        public string NamedRangeName { get; }

        public string SheetName { get; }

        public string CellAddress { get; }

        public Exception Error { get; }
    }
}
