using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace XlHub.Models
{
    [DataContract]
    internal sealed class WorkspaceEntry
    {
        [DataMember(Order = 0)]
        public string Id { get; set; } = Guid.NewGuid().ToString();

        [DataMember(Order = 1)]
        public string Name { get; set; } = string.Empty;

        [DataMember(Order = 2)]
        public string CreatedAtUtc { get; set; }

        [DataMember(Order = 3)]
        public List<WorkspaceWorkbookRef> Workbooks { get; set; } = new List<WorkspaceWorkbookRef>();
    }

    [DataContract]
    internal sealed class WorkspaceWorkbookRef
    {
        [DataMember(Order = 0)]
        public string Name { get; set; } = string.Empty;

        [DataMember(Order = 1)]
        public string FullPath { get; set; } = string.Empty;
    }
}
