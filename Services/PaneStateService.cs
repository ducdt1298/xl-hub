using System;
using System.Globalization;
using System.IO;
using System.Text;
using ExcelDna.Integration.CustomUI;

namespace XlSpeedUp.Services
{
    internal sealed class PaneStateService
    {
        private readonly string _stateFilePath;
        private readonly object _syncRoot = new object();

        public PaneStateService()
        {
            var stateDirectory = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "XL SpeedUp");

            Directory.CreateDirectory(stateDirectory);
            _stateFilePath = Path.Combine(stateDirectory, "pane-state.ini");
            CurrentState = PaneState.Load(_stateFilePath);
        }

        public event EventHandler StateChanged;

        public PaneState CurrentState { get; private set; }

        public void UpdatePaneVisible(bool isVisible)
        {
            UpdateState(state => state.IsPaneVisible = isVisible);
        }

        public void UpdateDockPosition(MsoCTPDockPosition dockPosition)
        {
            UpdateState(state => state.DockPosition = dockPosition);
        }

        public void UpdatePaneWidth(int paneWidth)
        {
            UpdateState(state => state.PaneWidth = Math.Max(220, paneWidth));
        }

        public void UpdateShowHiddenSheets(bool showHiddenSheets)
        {
            UpdateState(state => state.ShowHiddenSheets = showHiddenSheets);
        }

        public void UpdateWorkbookPaneRatio(double workbookPaneRatio)
        {
            UpdateState(state => state.WorkbookPaneRatio = Math.Max(0.15, Math.Min(0.85, workbookPaneRatio)));
        }

        private void UpdateState(Action<PaneState> mutator)
        {
            lock (_syncRoot)
            {
                var clone = CurrentState.Clone();
                mutator(clone);

                if (clone.EqualsState(CurrentState))
                {
                    return;
                }

                clone.Save(_stateFilePath);
                CurrentState = clone;
            }

            StateChanged?.Invoke(this, EventArgs.Empty);
        }
    }

    internal sealed class PaneState
    {
        public bool IsPaneVisible { get; set; }

        public bool ShowHiddenSheets { get; set; }

        public MsoCTPDockPosition DockPosition { get; set; } = MsoCTPDockPosition.msoCTPDockPositionLeft;

        public int PaneWidth { get; set; } = 320;

        public double WorkbookPaneRatio { get; set; } = 0.4;

        public PaneState Clone()
        {
            return new PaneState
            {
                IsPaneVisible = IsPaneVisible,
                ShowHiddenSheets = ShowHiddenSheets,
                DockPosition = DockPosition,
                PaneWidth = PaneWidth,
                WorkbookPaneRatio = WorkbookPaneRatio
            };
        }

        public bool EqualsState(PaneState other)
        {
            return other != null &&
                   IsPaneVisible == other.IsPaneVisible &&
                   ShowHiddenSheets == other.ShowHiddenSheets &&
                   DockPosition == other.DockPosition &&
                   PaneWidth == other.PaneWidth &&
                   Math.Abs(WorkbookPaneRatio - other.WorkbookPaneRatio) < 0.0001;
        }

        public static PaneState Load(string path)
        {
            var state = new PaneState();

            if (!File.Exists(path))
            {
                return state;
            }

            foreach (var line in File.ReadAllLines(path, Encoding.UTF8))
            {
                if (string.IsNullOrWhiteSpace(line))
                {
                    continue;
                }

                var parts = line.Split(new[] { '=' }, 2);
                if (parts.Length != 2)
                {
                    continue;
                }

                var key = parts[0].Trim();
                var value = parts[1].Trim();

                if (key.Equals(nameof(IsPaneVisible), StringComparison.OrdinalIgnoreCase) &&
                    bool.TryParse(value, out var visible))
                {
                    state.IsPaneVisible = visible;
                }
                else if (key.Equals(nameof(ShowHiddenSheets), StringComparison.OrdinalIgnoreCase) &&
                         bool.TryParse(value, out var showHidden))
                {
                    state.ShowHiddenSheets = showHidden;
                }
                else if (key.Equals(nameof(DockPosition), StringComparison.OrdinalIgnoreCase) &&
                         Enum.TryParse(value, out MsoCTPDockPosition dockPosition))
                {
                    state.DockPosition = dockPosition;
                }
                else if (key.Equals(nameof(PaneWidth), StringComparison.OrdinalIgnoreCase) &&
                         int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var width))
                {
                    state.PaneWidth = Math.Max(220, width);
                }
                else if (key.Equals(nameof(WorkbookPaneRatio), StringComparison.OrdinalIgnoreCase) &&
                         double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var ratio))
                {
                    state.WorkbookPaneRatio = Math.Max(0.15, Math.Min(0.85, ratio));
                }
            }

            return state;
        }

        public void Save(string path)
        {
            var content = new StringBuilder()
                .AppendLine($"{nameof(IsPaneVisible)}={IsPaneVisible}")
                .AppendLine($"{nameof(ShowHiddenSheets)}={ShowHiddenSheets}")
                .AppendLine($"{nameof(DockPosition)}={DockPosition}")
                .AppendLine($"{nameof(PaneWidth)}={PaneWidth.ToString(CultureInfo.InvariantCulture)}")
                .AppendLine($"{nameof(WorkbookPaneRatio)}={WorkbookPaneRatio.ToString(CultureInfo.InvariantCulture)}")
                .ToString();

            File.WriteAllText(path, content, Encoding.UTF8);
        }
    }
}
