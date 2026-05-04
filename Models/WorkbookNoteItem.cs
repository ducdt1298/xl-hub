using System;
using System.Globalization;
using XlHub.ViewModels;

namespace XlHub.Models
{
    internal sealed class WorkbookNoteItem : BaseViewModel
    {
        private string _id;
        private string _title;
        private string _body;
        private string _workbookKey;
        private string _workbookName;
        private string _sheetName;
        private string _cellAddress;
        private string _namedRangeName;
        private DateTime _createdAtUtc;
        private DateTime _updatedAtUtc;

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

        public string Body
        {
            get => _body;
            set => SetProperty(ref _body, value);
        }

        public string WorkbookKey
        {
            get => _workbookKey;
            set => SetProperty(ref _workbookKey, value);
        }

        public string WorkbookName
        {
            get => _workbookName;
            set => SetProperty(ref _workbookName, value);
        }

        public string SheetName
        {
            get => _sheetName;
            set
            {
                if (SetProperty(ref _sheetName, value))
                {
                    OnPropertyChanged(nameof(LocationText));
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
                }
            }
        }

        public string NamedRangeName
        {
            get => _namedRangeName;
            set => SetProperty(ref _namedRangeName, value);
        }

        public DateTime CreatedAtUtc
        {
            get => _createdAtUtc;
            set => SetProperty(ref _createdAtUtc, value);
        }

        public DateTime UpdatedAtUtc
        {
            get => _updatedAtUtc;
            set
            {
                if (SetProperty(ref _updatedAtUtc, value))
                {
                    OnPropertyChanged(nameof(UpdatedAtDisplayText));
                }
            }
        }

        public string DisplayTitle =>
            string.IsNullOrWhiteSpace(Title)
                ? "Untitled note"
                : Title.Trim();

        public string LocationText
        {
            get
            {
                var sheetName = string.IsNullOrWhiteSpace(SheetName) ? "Unknown sheet" : SheetName;
                var cellAddress = string.IsNullOrWhiteSpace(CellAddress) ? "-" : CellAddress;
                return string.Format(CultureInfo.CurrentCulture, "{0}!{1}", sheetName, cellAddress);
            }
        }

        public string UpdatedAtDisplayText =>
            UpdatedAtUtc == DateTime.MinValue
                ? string.Empty
                : UpdatedAtUtc.ToLocalTime().ToString("g", CultureInfo.CurrentCulture);
    }
}
