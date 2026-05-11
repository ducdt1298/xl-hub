using System;
using System.Windows;

namespace XlHub.UI
{
    public partial class AboutWindow : Window
    {
        public AboutWindow(string version, string author)
        {
            InitializeComponent();
            VersionTextBlock.Text = string.IsNullOrWhiteSpace(version) ? "v1.7.1" : version;
            AuthorTextBlock.Text = string.IsNullOrWhiteSpace(author) ? "ducdt1298" : author;
            Loaded += AboutWindow_Loaded;
        }

        private void AboutWindow_Loaded(object sender, RoutedEventArgs e)
        {
            OkButton.Focus();
        }

        private void OkButton_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }
    }
}
