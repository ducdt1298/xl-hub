using System;
using System.Globalization;
using System.Windows;
using System.Windows.Data;
using System.Windows.Media;

namespace XlHub.UI.Converters
{
    public sealed class SyncGroupIndexToBrushConverter : IValueConverter
    {
        private static readonly string[] BrushKeys =
        {
            "SyncColor0",
            "SyncColor1",
            "SyncColor2",
            "SyncColor3",
            "SyncColor4",
            "SyncColor5",
            "SyncColor6",
            "SyncColor7"
        };

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is int index)
            {
                var key = BrushKeys[Math.Abs(index) % BrushKeys.Length];
                return Application.Current?.TryFindResource(key) as Brush ?? Brushes.Transparent;
            }

            return Brushes.Transparent;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
            DependencyProperty.UnsetValue;
    }
}
