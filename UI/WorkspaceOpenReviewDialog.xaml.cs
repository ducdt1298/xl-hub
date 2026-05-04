using System.Collections.Generic;
using System.Collections;
using System.Linq;
using System.Windows;
using XlHub.ViewModels;

namespace XlHub.UI
{
    internal enum WorkspaceOpenReviewDecision
    {
        Cancel = 0,
        ApplySuggestedChanges = 1,
        KeepCurrentWorkspace = 2
    }

    public partial class WorkspaceOpenReviewDialog : Window
    {
        internal WorkspaceOpenReviewDialog(
            string workspaceName,
            IReadOnlyList<WorkspacesViewModel.WorkspaceOpenReviewItem> reviewItems)
        {
            InitializeComponent();

            var reviewItemList = (reviewItems ?? new List<WorkspacesViewModel.WorkspaceOpenReviewItem>())
                .ToList();
            Decision = WorkspaceOpenReviewDecision.Cancel;
            TitleText = $"Review \"{workspaceName ?? "Workspace"}\"";
            ReviewItems = reviewItemList;
            SummaryText = reviewItemList.Count == 1
                ? "XL Hub found one workbook reference that can be updated or removed before opening."
                : $"XL Hub found {reviewItemList.Count} workbook references that can be updated or removed before opening.";

            DataContext = this;
        }

        internal WorkspaceOpenReviewDecision Decision { get; private set; }

        public string TitleText { get; }

        public string SummaryText { get; }

        public IEnumerable ReviewItems { get; }

        private void ApplyAllButton_Click(object sender, RoutedEventArgs e)
        {
            Decision = WorkspaceOpenReviewDecision.ApplySuggestedChanges;
            DialogResult = true;
        }

        private void KeepCurrentButton_Click(object sender, RoutedEventArgs e)
        {
            Decision = WorkspaceOpenReviewDecision.KeepCurrentWorkspace;
            DialogResult = true;
        }

        private void CancelButton_Click(object sender, RoutedEventArgs e)
        {
            Decision = WorkspaceOpenReviewDecision.Cancel;
            DialogResult = false;
        }
    }
}
