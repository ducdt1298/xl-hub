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

    internal sealed class BookmarkCaptureResult
    {
        public BookmarkCaptureResult(
            bool success,
            string workbookKey = null,
            string workbookName = null,
            string workbookFullPath = null,
            string sheetName = null,
            string cellAddress = null,
            byte[] thumbnailPng = null,
            string failureReason = null,
            string namedRangeName = null)
        {
            Success = success;
            WorkbookKey = workbookKey;
            WorkbookName = workbookName;
            WorkbookFullPath = workbookFullPath;
            SheetName = sheetName;
            CellAddress = cellAddress;
            ThumbnailPng = thumbnailPng;
            FailureReason = failureReason;
            NamedRangeName = namedRangeName;
        }

        public bool Success { get; }

        public string WorkbookKey { get; }

        public string WorkbookName { get; }

        public string WorkbookFullPath { get; }

        public string SheetName { get; }

        public string CellAddress { get; }

        public byte[] ThumbnailPng { get; }

        public string FailureReason { get; }

        public string NamedRangeName { get; }

        public static BookmarkCaptureResult Failure(string reason)
        {
            return new BookmarkCaptureResult(false, failureReason: reason);
        }
    }
}
