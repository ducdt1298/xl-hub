using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Windows.Data;
using System.Windows.Media.Imaging;

namespace XlHub.UI.Converters
{
    public sealed class ThumbnailPathToImageConverter : IValueConverter
    {
        private const int ThumbnailDecodeWidth = 240;
        private const int MaxCacheEntries = 200;

        // Decoded thumbnails are cached (keyed by path + last-write-time) so re-binding the same
        // bookmark item — e.g. when the list refreshes — doesn't re-decode the PNG every time.
        // Converters run on the UI/dispatcher thread, so a plain dictionary needs no locking.
        private static readonly Dictionary<string, CachedThumbnail> Cache =
            new Dictionary<string, CachedThumbnail>(StringComparer.OrdinalIgnoreCase);

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            var path = value as string;
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                return null;
            }

            try
            {
                var writeTimeUtc = File.GetLastWriteTimeUtc(path);
                if (Cache.TryGetValue(path, out var cached) && cached.WriteTimeUtc == writeTimeUtc)
                {
                    return cached.Image;
                }

                var bitmap = new BitmapImage();
                bitmap.BeginInit();
                bitmap.CacheOption = BitmapCacheOption.OnLoad;
                bitmap.CreateOptions = BitmapCreateOptions.IgnoreImageCache;
                bitmap.DecodePixelWidth = ThumbnailDecodeWidth;
                bitmap.UriSource = new Uri(path, UriKind.Absolute);
                bitmap.EndInit();
                bitmap.Freeze();

                if (Cache.Count >= MaxCacheEntries)
                {
                    Cache.Clear();
                }

                Cache[path] = new CachedThumbnail(writeTimeUtc, bitmap);
                return bitmap;
            }
            catch (Exception)
            {
                return null;
            }
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotSupportedException();
        }

        private sealed class CachedThumbnail
        {
            public CachedThumbnail(DateTime writeTimeUtc, BitmapImage image)
            {
                WriteTimeUtc = writeTimeUtc;
                Image = image;
            }

            public DateTime WriteTimeUtc { get; }

            public BitmapImage Image { get; }
        }
    }
}
