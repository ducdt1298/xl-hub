namespace XlPilot.Models
{
    public sealed class SearchTextSpan
    {
        public SearchTextSpan(int startIndex, int length)
        {
            StartIndex = startIndex;
            Length = length;
        }

        public int StartIndex { get; }

        public int Length { get; }
    }
}
