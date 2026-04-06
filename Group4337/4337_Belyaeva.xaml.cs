using System;
using System.Windows;

namespace Group4337
{
    /// <summary>
    /// Логика взаимодействия для Window1.xaml
    /// </summary>
    public partial class Window2 : Window
    {
        private readonly ImportExport importExportWindow;

        public Window2()
        {
            InitializeComponent();
            importExportWindow = new ImportExport();
        }

        private void ImportData_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                importExportWindow.ImportData();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при импорте: {ex.Message}");
            }
        }

        private void ExportToExcel_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                importExportWindow.ExportToExcel();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте: {ex.Message}");
            }
        }
    }
}
