using XlSpeedUp.ViewModels;

namespace XlSpeedUp.Models
{
    public enum SheetType
    {
        Worksheet,
        Chart,
        Other
    }

    public class SheetItem : BaseViewModel
    {
        private string _name;
        private string _editName;
        private int _index;
        private bool _isActive;
        private bool _isVisible;
        private bool _isEditing;
        private bool _isDragSource;
        private bool _isDropTarget;
        private bool _isDropInsertBefore;
        private bool _isDropInsertAfter;
        private bool _isContextTarget;
        private string _renameError;
        private SheetType _type;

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

        public bool IsDropTarget
        {
            get => _isDropTarget;
            set => SetProperty(ref _isDropTarget, value);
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

        public SheetType Type
        {
            get => _type;
            set => SetProperty(ref _type, value);
        }
    }
}
