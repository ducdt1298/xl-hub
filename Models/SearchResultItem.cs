using System.Collections.ObjectModel;
using XlSpeedUp.ViewModels;

namespace XlSpeedUp.Models
{
    public sealed class SearchResultItem : BaseViewModel
    {
        private bool _isSelected;
        private bool _isValueTextSelectable;

        public string WorkbookName { get; set; }

        public string SheetName { get; set; }

        public string CellAddress { get; set; }

        public int RowNumber { get; set; }

        public string Value { get; set; }

        public bool IsWorkbookScope { get; set; }

        public ObservableCollection<SearchResultSegment> ValueSegments { get; } =
            new ObservableCollection<SearchResultSegment>();

        public bool IsSelected
        {
            get => _isSelected;
            set => SetProperty(ref _isSelected, value);
        }

        public bool IsValueTextSelectable
        {
            get => _isValueTextSelectable;
            set => SetProperty(ref _isValueTextSelectable, value);
        }
    }
}
