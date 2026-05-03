using System;
using System.Windows;
using XlHub.ViewModels;

namespace XlHub.UI
{
    public partial class WorkspacesManagerDialog : Window
    {
        private readonly WorkspacesViewModel _viewModel;

        internal WorkspacesManagerDialog()
        {
            InitializeComponent();

            _viewModel = new WorkspacesViewModel(
                AddInContext.ExcelService,
                AddInContext.WorkspaceStoreService);
            _viewModel.WorkspaceOpened += ViewModel_WorkspaceOpened;
            DataContext = _viewModel;

            Closed += WorkspacesManagerDialog_Closed;
        }

        private void ViewModel_WorkspaceOpened(object sender, EventArgs e)
        {
            Close();
        }

        private void WorkspacesManagerDialog_Closed(object sender, EventArgs e)
        {
            Closed -= WorkspacesManagerDialog_Closed;
            _viewModel.WorkspaceOpened -= ViewModel_WorkspaceOpened;
            _viewModel.Dispose();
        }
    }
}
