using ClosedXML.Excel;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Numeric;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace Group4337
{
    /// <summary>
    /// Логика взаимодействия для CreaterWindow.xaml
    /// </summary>
    public partial class CreaterWindow : Window
    {
        public CreaterWindow()
        {
            InitializeComponent();
        }

        private void ImportDataButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Microsoft.Win32.OpenFileDialog dialog = new Microsoft.Win32.OpenFileDialog();
                dialog.Filter = "Excel файлы|*.xlsx";

                if (dialog.ShowDialog() == true)
                {
                    List<Human> humans = new List<Human>();

                    using (var package = new ExcelPackage(new FileInfo(dialog.FileName)))
                    {
                        var sheet = package.Workbook.Worksheets[0];

                        for (int row = 2; row <= sheet.Dimension.Rows; row++)
                        {
                            if (sheet.Cells[row, 1].Value != null)
                            {
                                Human c = new Human();

                                c.FIO = sheet.Cells[row, 1].Text;

                                int code;
                                int.TryParse(sheet.Cells[row, 2].Text, out code);
                                c.ClientCode = code;
                                c.BirthDate = sheet.Cells[row, 3].GetValue<DateTime>();
                                c.Index = sheet.Cells[row, 4].Text;
                                c.City = sheet.Cells[row, 5].Text;
                                c.Street = sheet.Cells[row, 6].Text;
                                c.House = sheet.Cells[row, 7].Text;
                                c.Apartment = sheet.Cells[row, 8].Text;
                                c.Email = sheet.Cells[row, 9].Text;

                                humans.Add(c);
                            }
                        }
                    }

                    using (var db = new AppDbContext())
                    {
                        db.Database.EnsureDeleted();

                        db.Database.EnsureCreated();

                        db.Humans.AddRange(humans);
                        db.SaveChanges();
                    }

                    MessageBox.Show($"Загружено {humans.Count} записей");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка: " + ex.Message);
            }
        }

        private void ExportDataButton_Click(object sender, RoutedEventArgs e)
        {
            
        }
    }
}
