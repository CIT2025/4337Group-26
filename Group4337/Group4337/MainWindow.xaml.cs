using System.Windows;

namespace Group4337
{
    public partial class MainWindow : Window
    {
        public MainWindow()
            => InitializeComponent();
    }
    private void AuthorButton_Click(object sender, RoutedEventArgs e)
    {
        var window = new _4337_Ivanov();
        window.Show();
    }
}