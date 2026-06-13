using System;
using System.Globalization;
using XlHub.Models;

namespace XlHub.Services
{
    /// <summary>
    /// Application-level coordinator that captures the current selection and persists it as a
    /// visual bookmark. Lives for the whole add-in session so the shortcut and ribbon button work
    /// even when no task pane (and therefore no ViewModel) is currently open.
    /// </summary>
    internal sealed class VisualBookmarkCaptureService : IDisposable
    {
        private readonly ExcelInteropService _excelService;
        private readonly VisualBookmarkStoreService _store;
        private bool _disposed;

        public VisualBookmarkCaptureService(ExcelInteropService excelService, VisualBookmarkStoreService store)
        {
            _excelService = excelService ?? throw new ArgumentNullException(nameof(excelService));
            _store = store ?? throw new ArgumentNullException(nameof(store));
            _excelService.VisualBookmarkCaptureRequested += OnCaptureRequested;
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            _excelService.VisualBookmarkCaptureRequested -= OnCaptureRequested;
        }

        private void OnCaptureRequested(object sender, EventArgs e)
        {
            if (_disposed)
            {
                return;
            }

            _excelService.CaptureCurrentSelectionBookmark(result =>
            {
                if (_disposed || result == null || !result.Success)
                {
                    return;
                }

                var entry = new VisualBookmarkEntry
                {
                    Id = Guid.NewGuid().ToString(),
                    Title = string.Empty,
                    WorkbookKey = result.WorkbookKey,
                    WorkbookName = result.WorkbookName,
                    WorkbookFullPath = result.WorkbookFullPath,
                    SheetName = result.SheetName,
                    CellAddress = result.CellAddress,
                    NamedRangeName = result.NamedRangeName,
                    CreatedAtUtc = DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture)
                };

                _store.Add(entry, result.ThumbnailPng);
            });
        }
    }
}
