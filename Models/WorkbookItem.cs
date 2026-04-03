using XlSpeedUp.ViewModels;

namespace XlSpeedUp.Models
{
    public class WorkbookItem : BaseViewModel
    {
        private string _name;
        private string _fullPath;
        private bool _isActive;
        private bool _isSaved;
        private bool _isDragSource;
        private bool _isDropInsertBefore;
        private bool _isDropInsertAfter;

        public string Name
        {
            get => _name;
            set => SetProperty(ref _name, value);
        }

        public string FullPath
        {
            get => _fullPath;
            set => SetProperty(ref _fullPath, value);
        }

        public bool IsActive
        {
            get => _isActive;
            set => SetProperty(ref _isActive, value);
        }

        public bool IsSaved
        {
            get => _isSaved;
            set => SetProperty(ref _isSaved, value);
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
    }
}
