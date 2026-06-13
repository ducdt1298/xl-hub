using System.Collections.Generic;
using System.Collections.ObjectModel;

namespace XlHub.ViewModels
{
    public sealed class RangeObservableCollection<T> : ObservableCollection<T>
    {
        public void AddRange(IEnumerable<T> items)
        {
            if (items == null)
            {
                return;
            }

            // Add with individual Add notifications (CollectionView-safe and incremental) so the
            // bound list grows in place instead of fully re-rendering on a Reset — important for
            // search results, which stream in batch by batch. (A single range-Add notification is
            // not used because WPF's CollectionView throws on multi-item ranges.)
            foreach (var item in items)
            {
                Add(item);
            }
        }
    }
}
