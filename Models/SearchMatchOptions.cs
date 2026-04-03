namespace XlSpeedUp.Models
{
    public enum SearchScope
    {
        Sheet,
        Workbook
    }

    public sealed class SearchMatchOptions
    {
        public string Query { get; set; }

        public bool IsMatchCase { get; set; }

        public bool IsAccentInsensitive { get; set; } = true;

        public SearchScope Scope { get; set; } = SearchScope.Sheet;
    }
}
