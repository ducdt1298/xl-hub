using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using XlHub.Models;

namespace XlHub.Services
{
    internal sealed class VisualBookmarkStoreService
    {
        private const int MaxBookmarks = 50;

        private static readonly DataContractJsonSerializer Serializer =
            new DataContractJsonSerializer(typeof(List<VisualBookmarkEntry>));

        private readonly object _syncRoot = new object();
        private readonly string _filePath;
        private readonly string _thumbnailDir;

        public VisualBookmarkStoreService()
        {
            var appDataDir = AppStorageService.GetAppDataDirectory();
            _filePath = Path.Combine(appDataDir, "bookmarks.json");
            _thumbnailDir = Path.Combine(appDataDir, "bookmarks", "thumbnails");

            try
            {
                Directory.CreateDirectory(_thumbnailDir);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(VisualBookmarkStoreService), exception);
            }
        }

        public event EventHandler StoreChanged;

        // Raised (outside the lock) when entries are evicted by the MaxBookmarks cap, so a coordinator
        // can clean up their hidden workbook named ranges (the store itself has no Excel access).
        public event Action<IReadOnlyList<VisualBookmarkEntry>> BookmarksEvicted;

        public List<VisualBookmarkEntry> LoadAll()
        {
            lock (_syncRoot)
            {
                return LoadAllUnsafe();
            }
        }

        public string GetThumbnailPath(string thumbnailFileName)
        {
            return string.IsNullOrWhiteSpace(thumbnailFileName)
                ? null
                : Path.Combine(_thumbnailDir, thumbnailFileName);
        }

        public void Add(VisualBookmarkEntry entry, byte[] pngBytes)
        {
            if (entry == null)
            {
                return;
            }

            List<VisualBookmarkEntry> trimmed;
            lock (_syncRoot)
            {
                if (pngBytes != null && pngBytes.Length > 0)
                {
                    var fileName = entry.Id + ".png";
                    if (TrySaveThumbnail(fileName, pngBytes))
                    {
                        entry.ThumbnailFileName = fileName;
                    }
                }

                var list = LoadAllUnsafe();
                list.RemoveAll(b => string.Equals(b.Id, entry.Id, StringComparison.OrdinalIgnoreCase));
                list.Insert(0, entry);

                trimmed = TrimToMaxBookmarks(list);
                WriteAll(list);
            }

            RaiseStoreChanged();
            RaiseBookmarksEvicted(trimmed);
        }

        public void Delete(string id)
        {
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            var changed = false;
            lock (_syncRoot)
            {
                var list = LoadAllUnsafe();
                var removed = list.Where(b => string.Equals(b.Id, id, StringComparison.OrdinalIgnoreCase)).ToList();
                if (removed.Count == 0)
                {
                    return;
                }

                list.RemoveAll(b => string.Equals(b.Id, id, StringComparison.OrdinalIgnoreCase));
                foreach (var entry in removed)
                {
                    DeleteThumbnail(entry.ThumbnailFileName);
                }

                WriteAll(list);
                changed = true;
            }

            if (changed)
            {
                RaiseStoreChanged();
            }
        }

        public void Rename(string id, string title)
        {
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            var changed = false;
            lock (_syncRoot)
            {
                var list = LoadAllUnsafe();
                var entry = list.FirstOrDefault(b => string.Equals(b.Id, id, StringComparison.OrdinalIgnoreCase));
                if (entry == null)
                {
                    return;
                }

                entry.Title = title ?? string.Empty;
                WriteAll(list);
                changed = true;
            }

            if (changed)
            {
                RaiseStoreChanged();
            }
        }

        public void UpdateLocation(string id, string sheetName, string cellAddress)
        {
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            var changed = false;
            lock (_syncRoot)
            {
                var list = LoadAllUnsafe();
                var entry = list.FirstOrDefault(b => string.Equals(b.Id, id, StringComparison.OrdinalIgnoreCase));
                if (entry == null ||
                    (string.Equals(entry.SheetName, sheetName, StringComparison.Ordinal) &&
                     string.Equals(entry.CellAddress, cellAddress, StringComparison.Ordinal)))
                {
                    return;
                }

                entry.SheetName = sheetName ?? entry.SheetName;
                entry.CellAddress = cellAddress ?? entry.CellAddress;
                WriteAll(list);
                changed = true;
            }

            if (changed)
            {
                RaiseStoreChanged();
            }
        }

        public void Reorder(IReadOnlyList<string> orderedIds)
        {
            if (orderedIds == null || orderedIds.Count == 0)
            {
                return;
            }

            lock (_syncRoot)
            {
                var list = LoadAllUnsafe();
                var rank = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (var index = 0; index < orderedIds.Count; index++)
                {
                    var id = orderedIds[index];
                    if (!string.IsNullOrEmpty(id) && !rank.ContainsKey(id))
                    {
                        rank[id] = index;
                    }
                }

                // Stable sort by requested rank; ids not listed keep their relative order at the end.
                var ordered = list
                    .Select((entry, index) => new { entry, index })
                    .OrderBy(x => rank.TryGetValue(x.entry.Id ?? string.Empty, out var r) ? r : int.MaxValue)
                    .ThenBy(x => x.index)
                    .Select(x => x.entry)
                    .ToList();

                if (ordered.Select(e => e.Id).SequenceEqual(list.Select(e => e.Id), StringComparer.OrdinalIgnoreCase))
                {
                    return;
                }

                WriteAll(ordered);
            }

            RaiseStoreChanged();
        }

        private List<VisualBookmarkEntry> LoadAllUnsafe()
        {
            if (!File.Exists(_filePath))
            {
                return new List<VisualBookmarkEntry>();
            }

            try
            {
                using (var stream = File.OpenRead(_filePath))
                {
                    var list = Serializer.ReadObject(stream) as List<VisualBookmarkEntry>
                               ?? new List<VisualBookmarkEntry>();
                    return list
                        .Where(b => b != null)
                        .ToList();
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(LoadAll), exception);
                return new List<VisualBookmarkEntry>();
            }
        }

        private List<VisualBookmarkEntry> TrimToMaxBookmarks(List<VisualBookmarkEntry> list)
        {
            if (list.Count <= MaxBookmarks)
            {
                return new List<VisualBookmarkEntry>();
            }

            var trimmed = list.GetRange(MaxBookmarks, list.Count - MaxBookmarks);
            list.RemoveRange(MaxBookmarks, list.Count - MaxBookmarks);
            foreach (var entry in trimmed)
            {
                DeleteThumbnail(entry.ThumbnailFileName);
            }

            return trimmed;
        }

        private bool TrySaveThumbnail(string fileName, byte[] pngBytes)
        {
            try
            {
                Directory.CreateDirectory(_thumbnailDir);
                File.WriteAllBytes(Path.Combine(_thumbnailDir, fileName), pngBytes);
                return true;
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(TrySaveThumbnail), exception);
                return false;
            }
        }

        private void DeleteThumbnail(string thumbnailFileName)
        {
            if (string.IsNullOrWhiteSpace(thumbnailFileName))
            {
                return;
            }

            try
            {
                var path = Path.Combine(_thumbnailDir, thumbnailFileName);
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(DeleteThumbnail), exception);
            }
        }

        private void WriteAll(List<VisualBookmarkEntry> list)
        {
            var tmpPath = _filePath + ".tmp";
            try
            {
                using (var stream = File.Create(tmpPath))
                {
                    Serializer.WriteObject(stream, list);
                }

                File.Copy(tmpPath, _filePath, true);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(WriteAll), exception);
                throw;
            }
            finally
            {
                try
                {
                    if (File.Exists(tmpPath))
                    {
                        File.Delete(tmpPath);
                    }
                }
                catch { }
            }
        }

        private void RaiseStoreChanged()
        {
            try
            {
                StoreChanged?.Invoke(this, EventArgs.Empty);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(RaiseStoreChanged), exception);
            }
        }

        private void RaiseBookmarksEvicted(List<VisualBookmarkEntry> trimmed)
        {
            if (trimmed == null || trimmed.Count == 0)
            {
                return;
            }

            var withNames = trimmed
                .Where(e => e != null && !string.IsNullOrWhiteSpace(e.NamedRangeName))
                .ToList();
            if (withNames.Count == 0)
            {
                return;
            }

            try
            {
                BookmarksEvicted?.Invoke(withNames);
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(RaiseBookmarksEvicted), exception);
            }
        }
    }
}
