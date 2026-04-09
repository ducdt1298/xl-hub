using System.Windows.Controls;
using System.Windows.Input;
using XlPilot.ViewModels;

namespace XlPilot.UI.Controls
{
    public partial class NotesPanel : UserControl
    {
        public NotesPanel()
        {
            InitializeComponent();
        }

        private void NotesListBox_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (DataContext is NotesViewModel viewModel &&
                viewModel.GoToSelectedNoteCommand.CanExecute(null))
            {
                viewModel.GoToSelectedNoteCommand.Execute(null);
                e.Handled = true;
            }
        }

        private void NotesListBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter ||
                DataContext is not NotesViewModel viewModel ||
                !viewModel.GoToSelectedNoteCommand.CanExecute(null))
            {
                return;
            }

            viewModel.GoToSelectedNoteCommand.Execute(null);
            e.Handled = true;
        }
    }
}
