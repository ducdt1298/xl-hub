using System;
using System.Collections.Generic;
using XlPilot.ViewModels;

namespace XlPilot.Models
{
    public sealed class SearchResultItem : BaseViewModel
    {
        private bool _isSelected;
        private bool _isValueTextSelectable;
        private string _valueText = string.Empty;
        private IReadOnlyList<SearchTextSpan> _matchSpans = Array.Empty<SearchTextSpan>();

        public string WorkbookName { get; set; }

        public string SheetName { get; set; }

        public string CellAddress { get; set; }

        public int RowNumber { get; set; }

        public string ValueText
        {
            get => _valueText;
            set => SetProperty(ref _valueText, value ?? string.Empty);
        }

        public IReadOnlyList<SearchTextSpan> MatchSpans
        {
            get => _matchSpans;
            set => SetProperty(ref _matchSpans, value ?? Array.Empty<SearchTextSpan>());
        }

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
