using System.Windows;

namespace Group4338
{
	public partial class MainWindow : Window
	{
		public MainWindow()
		{
			InitializeComponent();
		}

		private void btnStudent2_Click(object sender, RoutedEventArgs e)
		{
			_4338_Valitova studentWindow = new _4338_Valitova();
			studentWindow.Show();
		}
	}
}