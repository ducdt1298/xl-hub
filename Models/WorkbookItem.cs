using XlSpeedUp.ViewModels;

namespace XlSpeedUp.Models
{
    public class WorkbookItem : BaseViewModel
    {
        private string _name;
        private string _fullPath;
        private bool _isActive;
        private bool _isSaved;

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
    }
}
