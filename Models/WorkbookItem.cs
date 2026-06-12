using System;
using System.Collections.Generic;
using XlHub.ViewModels;

namespace XlHub.Models
{
    public class WorkbookItem : BaseViewModel
    {
        private string _name;
        private string _fullPath;
        private string _key;
        private int? _windowHandle;
        private string _monitorLabel;
        private bool _isActive;
        private bool _isMonitorActive;
        private bool _isDragSource;
        private bool _isDropInsertBefore;
        private bool _isDropInsertAfter;
        private int? _syncGroupIndex;
        private bool _isSyncPending;

        public string Name
        {
            get => _name;
            set => SetProperty(ref _name, value);
        }

        public string FullPath
        {
            get => _fullPath;
            set
            {
                if (SetProperty(ref _fullPath, value))
                {
                    OnPropertyChanged(nameof(HasFilePath));
                }
            }
        }

        public bool HasFilePath =>
            !string.IsNullOrWhiteSpace(FullPath) && System.IO.Path.IsPathRooted(FullPath);

        public string Key
        {
            get => _key;
            set => SetProperty(ref _key, value);
        }

        public int? WindowHandle
        {
            get => _windowHandle;
            set => SetProperty(ref _windowHandle, value);
        }

        public string MonitorLabel
        {
            get => _monitorLabel;
            set => SetProperty(ref _monitorLabel, value);
        }

        public IReadOnlyList<int> WindowHandles { get; set; } = Array.Empty<int>();

        public bool IsActive
        {
            get => _isActive;
            set => SetProperty(ref _isActive, value);
        }

        public bool IsMonitorActive
        {
            get => _isMonitorActive;
            set => SetProperty(ref _isMonitorActive, value);
        }

        public bool IsDragSource
        {
            get => _isDragSource;
            set => SetProperty(ref _isDragSource, value);
        }

        public bool IsDropInsertBefore
        {
            get => _isDropInsertBefore;
            set => SetProperty(ref _isDropInsertBefore, value);
        }

        public bool IsDropInsertAfter
        {
            get => _isDropInsertAfter;
            set => SetProperty(ref _isDropInsertAfter, value);
        }

        public int? SyncGroupIndex
        {
            get => _syncGroupIndex;
            set
            {
                if (SetProperty(ref _syncGroupIndex, value))
                {
                    OnPropertyChanged(nameof(IsSynced));
                }
            }
        }

        public bool IsSynced => SyncGroupIndex.HasValue;

        public bool IsSyncPending
        {
            get => _isSyncPending;
            set => SetProperty(ref _isSyncPending, value);
        }
    }
}
