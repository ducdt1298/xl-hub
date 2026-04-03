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
        private int _index;
        private bool _isActive;
        private bool _isVisible;
        private SheetType _type;

        public string Name
        {
            get => _name;
            set => SetProperty(ref _name, value);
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

        public SheetType Type
        {
            get => _type;
            set
            {
                if (SetProperty(ref _type, value))
                {
                    OnPropertyChanged(nameof(TypeGlyph));
                }
            }
        }

        public string TypeGlyph => Type == SheetType.Chart ? "◫" : "▦";
    }
}
