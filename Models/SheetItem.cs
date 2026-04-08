using XlPilot.ViewModels;

namespace XlPilot.Models
{
    public class SheetItem : BaseViewModel
    {
        private string _name;
        private string _editName;
        private string _workbookKey;
        private int _index;
        private bool _isActive;
        private bool _isVisible;
        private bool _isEditing;
        private bool _isDragSource;
        private bool _isDropInsertBefore;
        private bool _isDropInsertAfter;
        private bool _isContextTarget;
        private string _renameError;

        public string Name
        {
            get => _name;
            set
            {
                if (SetProperty(ref _name, value) && !IsEditing)
                {
                    EditName = value;
                }
            }
        }

        public string EditName
        {
            get => _editName;
            set => SetProperty(ref _editName, value);
        }

        public string WorkbookKey
        {
            get => _workbookKey;
            set => SetProperty(ref _workbookKey, value);
        }

        public int Index
        {
            get => _index;
            set => SetProperty(ref _index, value);
        }

        public bool IsActive
        {
            get => _isActive;
            set => SetProperty(ref _isActive, value);
        }

        public bool IsVisible
        {
            get => _isVisible;
            set => SetProperty(ref _isVisible, value);
        }

        public bool IsEditing
        {
            get => _isEditing;
            set => SetProperty(ref _isEditing, value);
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

        public bool IsContextTarget
        {
            get => _isContextTarget;
            set => SetProperty(ref _isContextTarget, value);
        }

        public string RenameError
        {
            get => _renameError;
            set
            {
                if (SetProperty(ref _renameError, value))
                {
                    OnPropertyChanged(nameof(HasRenameError));
                }
            }
        }

        public bool HasRenameError => !string.IsNullOrWhiteSpace(RenameError);
    }
}
