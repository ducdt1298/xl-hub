using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;

namespace XlHub.Services
{
    internal sealed class WorkbookNotesStoreService
    {
        private static readonly DataContractJsonSerializer Serializer =
            new DataContractJsonSerializer(typeof(WorkbookNotesDocument));

        private readonly object _syncRoot = new object();
        private readonly string _notesDirectoryPath;

        public WorkbookNotesStoreService()
        {
            var stateDirectory = AppStorageService.GetAppDataDirectory();
            _notesDirectoryPath = Path.Combine(stateDirectory, "notes");
            Directory.CreateDirectory(_notesDirectoryPath);
        }

        public WorkbookNotesLoadResult LoadWorkbookNotes(
            string notesGroupKey,
            string legacyWorkbookKey,
            string workbookName,
            string fullPath)
        {
            lock (_syncRoot)
            {
                var normalizedGroupKey = ExcelWorkbookIdentity.NormalizeKey(notesGroupKey);
                var normalizedLegacyKey = ExcelWorkbookIdentity.NormalizeKey(legacyWorkbookKey);
                var document = CreateDocument(normalizedGroupKey, workbookName, fullPath);
                var hadReadError = false;

                if (string.IsNullOrWhiteSpace(normalizedGroupKey))
                {
                    return new WorkbookNotesLoadResult(document, false);
                }

                var groupPath = GetDocumentPath(normalizedGroupKey);
                if (File.Exists(groupPath))
                {
                    try
                    {
                        document = NormalizeDocument(ReadDocument(groupPath) ?? document);
                        document.WorkbookKey = normalizedGroupKey;
                        ApplyWorkbookMetadata(document, workbookName, fullPath);
                    }
                    catch (Exception exception)
                    {
                        ExcelInteropTrace.TraceComError(nameof(LoadWorkbookNotes), exception);
                        hadReadError = true;
                    }
                }

                if (!string.IsNullOrWhiteSpace(normalizedLegacyKey) &&
                    !ExcelWorkbookIdentity.EqualsKey(normalizedLegacyKey, normalizedGroupKey))
                {
                    hadReadError |= TryMergeLegacyWorkbookNotes(
                        document,
                        normalizedLegacyKey,
                        workbookName,
                        fullPath);
                }

                document.WorkbookKey = normalizedGroupKey;
                ApplyWorkbookMetadata(document, workbookName, fullPath);
                document.Notes = SanitizeRecords(document.Notes);
                return new WorkbookNotesLoadResult(document, hadReadError);
            }
        }

        private bool TryMergeLegacyWorkbookNotes(
            WorkbookNotesDocument destinationDocument,
            string legacyWorkbookKey,
            string workbookName,
            string fullPath)
        {
            var legacyPath = GetDocumentPath(legacyWorkbookKey);
            if (!File.Exists(legacyPath))
            {
                return false;
            }

            try
            {
                var legacyDocument = NormalizeDocument(
                    ReadDocument(legacyPath) ?? CreateDocument(legacyWorkbookKey, workbookName, fullPath));
                if (legacyDocument.Notes.Count == 0)
                {
                    TryDeleteFile(legacyPath);
                    return false;
                }

                ApplyWorkbookMetadata(destinationDocument, workbookName, fullPath);
                destinationDocument.Notes = MergeNotes(destinationDocument.Notes, legacyDocument.Notes);

                SaveWorkbookNotes(destinationDocument);
                TryDeleteFile(legacyPath);
                return false;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryMergeLegacyWorkbookNotes), exception);
                return true;
            }
        }

        public void SaveWorkbookNotes(WorkbookNotesDocument document)
        {
            if (document == null)
            {
                return;
            }

            lock (_syncRoot)
            {
                var normalizedDocument = NormalizeDocument(document);
                if (string.IsNullOrWhiteSpace(normalizedDocument.WorkbookKey))
                {
                    return;
                }

                if (normalizedDocument.Notes.Count == 0)
                {
                    DeleteWorkbookNotes(normalizedDocument.WorkbookKey);
                    return;
                }

                var filePath = GetDocumentPath(normalizedDocument.WorkbookKey);
                var tempPath = filePath + ".tmp";

                try
                {
                    using (var stream = File.Create(tempPath))
                    {
                        Serializer.WriteObject(stream, normalizedDocument);
                    }

                    File.Copy(tempPath, filePath, true);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(SaveWorkbookNotes), exception);
                    throw;
                }
                finally
                {
                    TryDeleteFile(tempPath);
                }
            }
        }

        public void DeleteWorkbookNotes(string workbookKey)
        {
            lock (_syncRoot)
            {
                var normalizedKey = ExcelWorkbookIdentity.NormalizeKey(workbookKey);
                if (string.IsNullOrWhiteSpace(normalizedKey))
                {
                    return;
                }

                TryDeleteFile(GetDocumentPath(normalizedKey));
            }
        }

        public void MigrateWorkbookNotes(
            string sourceNotesGroupKey,
            string destinationNotesGroupKey,
            string workbookName,
            string fullPath)
        {
            lock (_syncRoot)
            {
                var sourceKey = ExcelWorkbookIdentity.NormalizeKey(sourceNotesGroupKey);
                var destinationKey = ExcelWorkbookIdentity.NormalizeKey(destinationNotesGroupKey);
                if (string.IsNullOrWhiteSpace(sourceKey) ||
                    string.IsNullOrWhiteSpace(destinationKey) ||
                    ExcelWorkbookIdentity.EqualsKey(sourceKey, destinationKey))
                {
                    return;
                }

                var sourcePath = GetDocumentPath(sourceKey);
                if (!File.Exists(sourcePath))
                {
                    return;
                }

                try
                {
                    var sourceDocument = NormalizeDocument(ReadDocument(sourcePath) ?? CreateDocument(sourceKey, workbookName, fullPath));
                    if (sourceDocument.Notes.Count == 0)
                    {
                        TryDeleteFile(sourcePath);
                        return;
                    }

                    var destinationPath = GetDocumentPath(destinationKey);
                    var destinationDocument = File.Exists(destinationPath)
                        ? NormalizeDocument(ReadDocument(destinationPath) ?? CreateDocument(destinationKey, workbookName, fullPath))
                        : CreateDocument(destinationKey, workbookName, fullPath);

                    destinationDocument.WorkbookKey = destinationKey;
                    destinationDocument.WorkbookName = workbookName ?? destinationDocument.WorkbookName;
                    destinationDocument.FullPath = fullPath;
                    destinationDocument.Notes = MergeNotes(destinationDocument.Notes, sourceDocument.Notes);

                    SaveWorkbookNotes(destinationDocument);
                    TryDeleteFile(sourcePath);
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(MigrateWorkbookNotes), exception);
                }
            }
        }

        private WorkbookNotesDocument CreateDocument(string workbookKey, string workbookName, string fullPath)
        {
            return new WorkbookNotesDocument
            {
                WorkbookKey = ExcelWorkbookIdentity.NormalizeKey(workbookKey),
                WorkbookName = workbookName ?? string.Empty,
                FullPath = fullPath,
                Notes = new List<WorkbookNoteRecord>()
            };
        }

        private static WorkbookNotesDocument ReadDocument(string filePath)
        {
            using (var stream = File.OpenRead(filePath))
            {
                return Serializer.ReadObject(stream) as WorkbookNotesDocument;
            }
        }

        private WorkbookNotesDocument NormalizeDocument(WorkbookNotesDocument document)
        {
            var normalizedDocument = CreateDocument(
                document.WorkbookKey,
                document.WorkbookName,
                document.FullPath);

            normalizedDocument.Notes = SanitizeRecords(document.Notes);
            return normalizedDocument;
        }

        private static void ApplyWorkbookMetadata(
            WorkbookNotesDocument document,
            string workbookName,
            string fullPath)
        {
            if (document == null)
            {
                return;
            }

            if (!string.IsNullOrWhiteSpace(workbookName))
            {
                document.WorkbookName = workbookName;
            }

            document.FullPath = fullPath;
        }

        private static List<WorkbookNoteRecord> SanitizeRecords(IEnumerable<WorkbookNoteRecord> records)
        {
            return (records ?? Array.Empty<WorkbookNoteRecord>())
                .Where(record => record != null && !string.IsNullOrWhiteSpace(record.Id))
                .Select(record => new WorkbookNoteRecord
                {
                    Id = record.Id,
                    Title = record.Title ?? string.Empty,
                    Body = record.Body ?? string.Empty,
                    WorkbookKey = ExcelWorkbookIdentity.NormalizeKey(record.WorkbookKey),
                    WorkbookName = record.WorkbookName ?? string.Empty,
                    SheetName = record.SheetName ?? string.Empty,
                    CellAddress = record.CellAddress ?? string.Empty,
                    NamedRangeName = record.NamedRangeName ?? string.Empty,
                    CreatedAtUtc = record.CreatedAtUtc ?? DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture),
                    UpdatedAtUtc = record.UpdatedAtUtc ?? DateTime.UtcNow.ToString("o", CultureInfo.InvariantCulture)
                })
                .OrderByDescending(record => record.UpdatedAtUtc, StringComparer.Ordinal)
                .ToList();
        }

        private static List<WorkbookNoteRecord> MergeNotes(
            IEnumerable<WorkbookNoteRecord> destinationRecords,
            IEnumerable<WorkbookNoteRecord> sourceRecords)
        {
            var mergedById = new Dictionary<string, WorkbookNoteRecord>(StringComparer.OrdinalIgnoreCase);

            foreach (var record in SanitizeRecords(destinationRecords))
            {
                mergedById[record.Id] = record;
            }

            foreach (var record in SanitizeRecords(sourceRecords))
            {
                if (!mergedById.TryGetValue(record.Id, out var existingRecord))
                {
                    mergedById[record.Id] = record;
                    continue;
                }

                if (string.CompareOrdinal(record.UpdatedAtUtc, existingRecord.UpdatedAtUtc) > 0)
                {
                    mergedById[record.Id] = record;
                }
            }

            return mergedById.Values
                .OrderByDescending(record => record.UpdatedAtUtc, StringComparer.Ordinal)
                .ToList();
        }

        private string GetDocumentPath(string workbookKey)
        {
            return Path.Combine(_notesDirectoryPath, GetHashedFileName(workbookKey));
        }

        private static string GetHashedFileName(string workbookKey)
        {
            using (var sha256 = SHA256.Create())
            {
                var hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(workbookKey));
                var builder = new StringBuilder(hashBytes.Length * 2);
                foreach (var hashByte in hashBytes)
                {
                    builder.Append(hashByte.ToString("x2", CultureInfo.InvariantCulture));
                }

                return builder.Append(".json").ToString();
            }
        }

        private static void TryDeleteFile(string filePath)
        {
            try
            {
                if (File.Exists(filePath))
                {
                    File.Delete(filePath);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TryDeleteFile), exception);
            }
        }
    }

    internal sealed class WorkbookNotesLoadResult
    {
        public WorkbookNotesLoadResult(WorkbookNotesDocument document, bool hadReadError)
        {
            Document = document ?? new WorkbookNotesDocument();
            HadReadError = hadReadError;
        }

        public WorkbookNotesDocument Document { get; }

        public bool HadReadError { get; }
    }

    [DataContract]
    internal sealed class WorkbookNotesDocument
    {
        [DataMember(Order = 0)]
        public string WorkbookKey { get; set; }

        [DataMember(Order = 1)]
        public string WorkbookName { get; set; }

        [DataMember(Order = 2, EmitDefaultValue = false)]
        public string FullPath { get; set; }

        [DataMember(Order = 3)]
        public List<WorkbookNoteRecord> Notes { get; set; } = new List<WorkbookNoteRecord>();
    }

    [DataContract]
    internal sealed class WorkbookNoteRecord
    {
        [DataMember(Order = 0)]
        public string Id { get; set; }

        [DataMember(Order = 1)]
        public string Title { get; set; }

        [DataMember(Order = 2)]
        public string Body { get; set; }

        [DataMember(Order = 3)]
        public string WorkbookKey { get; set; }

        [DataMember(Order = 4)]
        public string WorkbookName { get; set; }

        [DataMember(Order = 5)]
        public string SheetName { get; set; }

        [DataMember(Order = 6)]
        public string CellAddress { get; set; }

        [DataMember(Order = 7)]
        public string CreatedAtUtc { get; set; }

        [DataMember(Order = 8)]
        public string UpdatedAtUtc { get; set; }

        [DataMember(Order = 9, EmitDefaultValue = false)]
        public string NamedRangeName { get; set; }
    }
}
