using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace XlHub.Services
{
    internal static class WorkbookNotesMarkdownService
    {
        private const string HeaderLine = "# XL Hub Notes";
        private const string NoteStartMarker = "<!-- xl-hub-note-v1";
        private const string LegacyHeaderLine = "# XL Pilot Notes";
        private const string LegacyNoteStartMarker = "<!-- xl-pilot-note-v1";
        private const string LegacyBodyMarker = "<!-- xl-pilot-note-body -->";
        private const string LegacyNoteEndMarker = "<!-- xl-pilot-note-end -->";
        private const string CommentEndMarker = "-->";
        private const string BodyMarker = "<!-- xl-hub-note-body -->";
        private const string NoteEndMarker = "<!-- xl-hub-note-end -->";

        private static readonly DataContractJsonSerializer MetadataSerializer =
            new DataContractJsonSerializer(typeof(WorkbookNoteMarkdownMetadata));

        public static string ExportNotes(
            IEnumerable<WorkbookNoteRecord> notes,
            string workbookName)
        {
            var builder = new StringBuilder();
            builder.AppendLine(HeaderLine);
            builder.AppendLine();
            builder.AppendLine(string.Format(
                CultureInfo.InvariantCulture,
                "Workbook: {0}",
                string.IsNullOrWhiteSpace(workbookName) ? "Unknown workbook" : workbookName));
            builder.AppendLine(string.Format(
                CultureInfo.InvariantCulture,
                "Exported: {0}",
                DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture)));

            foreach (var note in notes ?? Array.Empty<WorkbookNoteRecord>())
            {
                if (note == null)
                {
                    continue;
                }

                builder.AppendLine();
                builder.AppendLine(NoteStartMarker);
                builder.AppendLine(SerializeMetadata(note));
                builder.AppendLine(CommentEndMarker);
                builder.Append("## ");
                builder.AppendLine(SanitizeTitleLine(note.Title));
                builder.AppendLine();
                builder.AppendLine(BodyMarker);

                var body = NormalizeLineEndings(note.Body ?? string.Empty);
                if (body.Length > 0)
                {
                    builder.Append(body);
                    if (!body.EndsWith("\n", StringComparison.Ordinal))
                    {
                        builder.AppendLine();
                    }
                }

                builder.AppendLine(NoteEndMarker);
            }

            return builder.ToString();
        }

        public static IReadOnlyList<WorkbookNoteRecord> ImportNotes(string markdown)
        {
            if (string.IsNullOrWhiteSpace(markdown))
            {
                throw new FormatException("The Markdown file is empty.");
            }

            var text = NormalizeLineEndings(markdown).TrimStart('\uFEFF');
            var markers = ResolveMarkers(text);
            if (markers == null)
            {
                throw new FormatException("The Markdown file is not an XL Hub notes export.");
            }

            var records = new List<WorkbookNoteRecord>();
            var searchIndex = markers.HeaderLine.Length;

            while (true)
            {
                var noteStartIndex = text.IndexOf(markers.NoteStartMarker, searchIndex, StringComparison.Ordinal);
                if (noteStartIndex < 0)
                {
                    break;
                }

                var noteStartLineEnd = FindLineEnd(text, noteStartIndex);
                var metadataStart = NextLineStart(text, noteStartLineEnd);
                var commentEndIndex = text.IndexOf(CommentEndMarker, metadataStart, StringComparison.Ordinal);
                if (commentEndIndex < 0)
                {
                    throw new FormatException("A note metadata block is missing its closing marker.");
                }

                var metadataJson = text.Substring(metadataStart, commentEndIndex - metadataStart).Trim();
                var metadata = DeserializeMetadata(metadataJson);

                var headingSearchStart = NextLineStart(text, FindLineEnd(text, commentEndIndex));
                var headingLineStart = SkipBlankLines(text, headingSearchStart);
                var headingLineEnd = FindLineEnd(text, headingLineStart);
                var headingLine = text.Substring(headingLineStart, headingLineEnd - headingLineStart);
                if (!headingLine.StartsWith("##", StringComparison.Ordinal))
                {
                    throw new FormatException("A note is missing its title heading.");
                }

                var title = headingLine.Length >= 3 && headingLine[2] == ' '
                    ? headingLine.Substring(3)
                    : string.Empty;

                var bodyMarkerIndex = text.IndexOf(markers.BodyMarker, headingLineEnd, StringComparison.Ordinal);
                if (bodyMarkerIndex < 0)
                {
                    throw new FormatException("A note is missing its body marker.");
                }

                var bodyStart = NextLineStart(text, FindLineEnd(text, bodyMarkerIndex));
                var noteEndIndex = text.IndexOf(markers.NoteEndMarker, bodyStart, StringComparison.Ordinal);
                if (noteEndIndex < 0)
                {
                    throw new FormatException("A note is missing its end marker.");
                }

                var body = text.Substring(bodyStart, noteEndIndex - bodyStart);
                if (body.EndsWith("\n", StringComparison.Ordinal))
                {
                    body = body.Substring(0, body.Length - 1);
                }

                records.Add(new WorkbookNoteRecord
                {
                    Id = metadata.Id,
                    Title = title,
                    Body = body,
                    SheetName = metadata.SheetName ?? string.Empty,
                    CellAddress = metadata.CellAddress ?? string.Empty,
                    NamedRangeName = metadata.NamedRangeName ?? string.Empty,
                    CreatedAtUtc = metadata.CreatedAtUtc,
                    UpdatedAtUtc = metadata.UpdatedAtUtc
                });

                searchIndex = NextLineStart(text, FindLineEnd(text, noteEndIndex));
            }

            if (records.Count == 0)
            {
                throw new FormatException("The Markdown file does not contain any XL Hub note blocks.");
            }

            return records;
        }

        private static MarkdownMarkers ResolveMarkers(string text)
        {
            if (text.StartsWith(HeaderLine, StringComparison.Ordinal))
            {
                return new MarkdownMarkers(HeaderLine, NoteStartMarker, BodyMarker, NoteEndMarker);
            }

            return text.StartsWith(LegacyHeaderLine, StringComparison.Ordinal)
                ? new MarkdownMarkers(LegacyHeaderLine, LegacyNoteStartMarker, LegacyBodyMarker, LegacyNoteEndMarker)
                : null;
        }

        private static string SerializeMetadata(WorkbookNoteRecord note)
        {
            var metadata = new WorkbookNoteMarkdownMetadata
            {
                Id = note.Id ?? string.Empty,
                SheetName = note.SheetName ?? string.Empty,
                CellAddress = note.CellAddress ?? string.Empty,
                NamedRangeName = note.NamedRangeName ?? string.Empty,
                CreatedAtUtc = note.CreatedAtUtc ?? DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture),
                UpdatedAtUtc = note.UpdatedAtUtc ?? DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture)
            };

            using (var stream = new MemoryStream())
            {
                MetadataSerializer.WriteObject(stream, metadata);
                return Encoding.UTF8.GetString(stream.ToArray());
            }
        }

        private static WorkbookNoteMarkdownMetadata DeserializeMetadata(string metadataJson)
        {
            try
            {
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(metadataJson ?? string.Empty)))
                {
                    var metadata = MetadataSerializer.ReadObject(stream) as WorkbookNoteMarkdownMetadata;
                    ValidateMetadata(metadata);
                    return metadata;
                }
            }
            catch (Exception exception) when (
                exception is SerializationException ||
                exception is ArgumentException ||
                exception is InvalidDataException ||
                exception is FormatException)
            {
                throw new FormatException("A note metadata block is invalid.", exception);
            }
        }

        private static void ValidateMetadata(WorkbookNoteMarkdownMetadata metadata)
        {
            if (metadata == null ||
                string.IsNullOrWhiteSpace(metadata.Id) ||
                !IsValidUtcDate(metadata.CreatedAtUtc) ||
                !IsValidUtcDate(metadata.UpdatedAtUtc))
            {
                throw new FormatException("A note metadata block is incomplete.");
            }
        }

        private static bool IsValidUtcDate(string value)
        {
            return DateTime.TryParse(
                value,
                CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
                out _);
        }

        private static string SanitizeTitleLine(string title)
        {
            return NormalizeLineEndings(title ?? string.Empty)
                .Replace("\n", " ")
                .TrimEnd();
        }

        private static string NormalizeLineEndings(string value)
        {
            return (value ?? string.Empty)
                .Replace("\r\n", "\n")
                .Replace("\r", "\n");
        }

        private static int FindLineEnd(string text, int startIndex)
        {
            var lineEnd = text.IndexOf('\n', startIndex);
            return lineEnd < 0 ? text.Length : lineEnd;
        }

        private static int NextLineStart(string text, int lineEndIndex)
        {
            return lineEndIndex < text.Length && text[lineEndIndex] == '\n'
                ? lineEndIndex + 1
                : lineEndIndex;
        }

        private static int SkipBlankLines(string text, int startIndex)
        {
            var index = startIndex;
            while (index < text.Length)
            {
                var lineEnd = FindLineEnd(text, index);
                var line = text.Substring(index, lineEnd - index);
                if (!string.IsNullOrWhiteSpace(line))
                {
                    return index;
                }

                index = NextLineStart(text, lineEnd);
            }

            return index;
        }
    }

    [DataContract]
    internal sealed class WorkbookNoteMarkdownMetadata
    {
        [DataMember(Name = "id", Order = 0)]
        public string Id { get; set; }

        [DataMember(Name = "sheetName", Order = 1)]
        public string SheetName { get; set; }

        [DataMember(Name = "cellAddress", Order = 2)]
        public string CellAddress { get; set; }

        [DataMember(Name = "createdAtUtc", Order = 3)]
        public string CreatedAtUtc { get; set; }

        [DataMember(Name = "updatedAtUtc", Order = 4)]
        public string UpdatedAtUtc { get; set; }

        [DataMember(Name = "namedRangeName", Order = 5, EmitDefaultValue = false)]
        public string NamedRangeName { get; set; }
    }

    internal sealed class MarkdownMarkers
    {
        public MarkdownMarkers(
            string headerLine,
            string noteStartMarker,
            string bodyMarker,
            string noteEndMarker)
        {
            HeaderLine = headerLine;
            NoteStartMarker = noteStartMarker;
            BodyMarker = bodyMarker;
            NoteEndMarker = noteEndMarker;
        }

        public string HeaderLine { get; }

        public string NoteStartMarker { get; }

        public string BodyMarker { get; }

        public string NoteEndMarker { get; }
    }
}
