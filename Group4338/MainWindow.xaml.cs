using System.Windows;

namespace Group4338
{
    public partial class MainWindow : Window
    {
        public MainWindow()
            => InitializeComponent();

        private void About_Click(object sender, RoutedEventArgs e)
        {
            AuthorWindow window = new AuthorWindow();
            window.Show();
        }
    }
}