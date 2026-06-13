using System;
using System.Runtime.Serialization;

namespace XlHub.Models
{
    [DataContract]
    internal sealed class VisualBookmarkEntry
    {
        [DataMember(Order = 0)]
        public string Id { get; set; } = Guid.NewGuid().ToString();

        [DataMember(Order = 1)]
        public string Title { get; set; } = string.Empty;

        [DataMember(Order = 2)]
        public string WorkbookKey { get; set; } = string.Empty;

        [DataMember(Order = 3)]
        public string WorkbookName { get; set; } = string.Empty;

        [DataMember(Order = 4, EmitDefaultValue = false)]
        public string WorkbookFullPath { get; set; }

        [DataMember(Order = 5)]
        public string SheetName { get; set; } = string.Empty;

        [DataMember(Order = 6)]
        public string CellAddress { get; set; } = string.Empty;

        [DataMember(Order = 7, EmitDefaultValue = false)]
        public string ThumbnailFileName { get; set; }

        [DataMember(Order = 8)]
        public string CreatedAtUtc { get; set; }

        [DataMember(Order = 9, EmitDefaultValue = false)]
        public string NamedRangeName { get; set; }
    }
}
