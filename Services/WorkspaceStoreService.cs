using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization.Json;
using XlHub.Models;

namespace XlHub.Services
{
    internal sealed class WorkspaceStoreService
    {
        private static readonly DataContractJsonSerializer Serializer =
            new DataContractJsonSerializer(typeof(List<WorkspaceEntry>));

        private readonly object _syncRoot = new object();
        private readonly string _filePath;

        public WorkspaceStoreService()
        {
            _filePath = Path.Combine(AppStorageService.GetAppDataDirectory(), "workspaces.json");
        }

        public event EventHandler StoreChanged;

        public List<WorkspaceEntry> LoadAll()
        {
            lock (_syncRoot)
            {
                if (!File.Exists(_filePath))
                {
                    return new List<WorkspaceEntry>();
                }

                try
                {
                    using (var stream = File.OpenRead(_filePath))
                    {
                        return Serializer.ReadObject(stream) as List<WorkspaceEntry>
                               ?? new List<WorkspaceEntry>();
                    }
                }
                catch (Exception exception)
                {
                    ExcelInteropTrace.TraceComError(nameof(LoadAll), exception);
                    return new List<WorkspaceEntry>();
                }
            }
        }

        public void Save(WorkspaceEntry entry)
        {
            if (entry == null)
            {
                return;
            }

            var shouldNotify = false;
            lock (_syncRoot)
            {
                var list = LoadAll();
                var existingIndex = list.FindIndex(w =>
                    string.Equals(w.Id, entry.Id, StringComparison.OrdinalIgnoreCase));
                if (existingIndex >= 0)
                {
                    list[existingIndex] = entry;
                }
                else
                {
                    list.Add(entry);
                }

                WriteAll(list);
                shouldNotify = true;
            }

            if (shouldNotify)
            {
                RaiseStoreChanged();
            }
        }

        public void Delete(string id)
        {
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            var shouldNotify = false;
            lock (_syncRoot)
            {
                var list = LoadAll();
                var removedCount = list.RemoveAll(w => string.Equals(w.Id, id, StringComparison.OrdinalIgnoreCase));
                if (removedCount == 0)
                {
                    return;
                }

                WriteAll(list);
                shouldNotify = true;
            }

            if (shouldNotify)
            {
                RaiseStoreChanged();
            }
        }

        private void WriteAll(List<WorkspaceEntry> list)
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
    }
}
