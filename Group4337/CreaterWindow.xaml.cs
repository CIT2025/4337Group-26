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
                                var val = sheet.Cells[row, 2].Value;
                                c.ClientCode = val != null ? Convert.ToInt32(val) : 0;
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
            try
            {
                List<Human> clients = new List<Human>();

                using (var db = new AppDbContext())
                {
                    if (db.Database.CanConnect())
                    {
                        clients = db.Humans.ToList();
                    }
                }

                if (clients.Count == 0)
                {
                    MessageBox.Show("Нет данных для экспорта. Сначала сделайте импорт.");
                    return;
                }

                var groups = clients.GroupBy(c => c.Street).ToList();

                string fileName = "People_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".xlsx";
                string filePath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), fileName);

                using (var workbook = new XLWorkbook())
                {
                    foreach (var group in groups)
                    {
                        string sheetName = string.IsNullOrEmpty(group.Key) ? "Без улицы" : group.Key;
                        if (sheetName.Length > 31) sheetName = sheetName.Substring(0, 31);

                        var worksheet = workbook.Worksheets.Add(sheetName);

                        worksheet.Cell(1, 1).Value = "Код клиента";
                        worksheet.Cell(1, 2).Value = "ФИО";
                        worksheet.Cell(1, 3).Value = "Email";
                        worksheet.Range("A1:C1").Style.Font.Bold = true;

                        int row = 2;
                        foreach (var client in group.OrderBy(c => c.FIO))
                        {
                            worksheet.Cell(row, 1).Value = client.ClientCode;
                            worksheet.Cell(row, 2).Value = client.FIO;
                            worksheet.Cell(row, 3).Value = client.Email;
                            row++;
                        }

                        worksheet.Columns().AdjustToContents();
                    }

                    workbook.SaveAs(filePath);
                }

                MessageBox.Show($"Экспорт выполнен успешно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}");
            }
        }
    }
}
