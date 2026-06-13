using System.Globalization;
using XlHub.ViewModels;

namespace XlHub.Models
{
    internal sealed class VisualBookmarkItem : BaseViewModel
    {
        private string _id;
        private string _title;
        private string _workbookKey;
        private string _workbookName;
        private string _workbookFullPath;
        private string _sheetName;
        private string _cellAddress;
        private string _thumbnailFilePath;
        private string _namedRangeName;
        private bool _isDragSource;
        private bool _isDropInsertBefore;
        private bool _isDropInsertAfter;

        public string Id
        {
            get => _id;
            set => SetProperty(ref _id, value);
        }

        public string Title
        {
            get => _title;
            set
            {
                if (SetProperty(ref _title, value))
                {
                    OnPropertyChanged(nameof(DisplayTitle));
                }
            }
        }

        public string WorkbookKey
        {
            get => _workbookKey;
            set => SetProperty(ref _workbookKey, value);
        }

        public string WorkbookName
        {
            get => _workbookName;
            set
            {
                if (SetProperty(ref _workbookName, value))
                {
                    OnPropertyChanged(nameof(LocationText));
                }
            }
        }

        public string WorkbookFullPath
        {
            get => _workbookFullPath;
            set => SetProperty(ref _workbookFullPath, value);
        }

        public string SheetName
        {
            get => _sheetName;
            set
            {
                if (SetProperty(ref _sheetName, value))
                {
                    OnPropertyChanged(nameof(LocationText));
                    OnPropertyChanged(nameof(DisplayTitle));
                }
            }
        }

        public string CellAddress
        {
            get => _cellAddress;
            set
            {
                if (SetProperty(ref _cellAddress, value))
                {
                    OnPropertyChanged(nameof(LocationText));
                    OnPropertyChanged(nameof(DisplayTitle));
                }
            }
        }

        public bool IsDragSource
        {
            get => _isDragSource;
            set => SetProperty(ref _isDragSource, value);
        }

        public bool IsDropInsertBefore
        {
            get => _isDropInsertBefore;
            set => SetProperty(ref _isDropInsertBefore, value);
        }

        public bool IsDropInsertAfter
        {
            get => _isDropInsertAfter;
            set => SetProperty(ref _isDropInsertAfter, value);
        }

        public string ThumbnailFilePath
        {
            get => _thumbnailFilePath;
            set
            {
                if (SetProperty(ref _thumbnailFilePath, value))
                {
                    OnPropertyChanged(nameof(HasThumbnail));
                }
            }
        }

        public string NamedRangeName
        {
            get => _namedRangeName;
            set => SetProperty(ref _namedRangeName, value);
        }

        public bool HasThumbnail => !string.IsNullOrEmpty(ThumbnailFilePath);

        public string CellReference
        {
            get
            {
                var sheetName = string.IsNullOrWhiteSpace(SheetName) ? "Unknown sheet" : SheetName;
                var cellAddress = string.IsNullOrWhiteSpace(CellAddress) ? "-" : CellAddress;
                return string.Format(CultureInfo.CurrentCulture, "{0}!{1}", sheetName, cellAddress);
            }
        }

        public string LocationText
        {
            get
            {
                var workbookName = string.IsNullOrWhiteSpace(WorkbookName) ? "Unknown workbook" : WorkbookName;
                return string.Format(CultureInfo.CurrentCulture, "{0} — {1}", workbookName, CellReference);
            }
        }

        public string DisplayTitle =>
            string.IsNullOrWhiteSpace(Title) ? CellReference : Title.Trim();
    }
}
