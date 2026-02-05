using System.Windows;

namespace Group4337
{
    public partial class MainWindow : Window
    {
        public MainWindow()
            => InitializeComponent();

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            MessageBox.Show("Галиев Данис, группа 4337, 3 курс");
        }
    }
}