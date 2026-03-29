using ClosedXML.Excel;
using OfficeOpenXml;
using OfficeOpenXml.FormulaParsing.Excel.Functions.Numeric;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using Xceed.Document.NET;
using Xceed.Words.NET;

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
                                c.ClientCode = sheet.Cells[row, 2].GetValue<int>();
                                c.BirthDate = sheet.Cells[row, 3].GetValue<DateTime>();
                                c.Index = sheet.Cells[row, 4].GetValue<int>();
                                c.City = sheet.Cells[row, 5].Text;
                                c.Street = sheet.Cells[row, 6].Text;
                                c.House = sheet.Cells[row, 7].GetValue<int>();
                                c.Apartment = sheet.Cells[row, 8].GetValue<int>();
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

                    MessageBox.Show($"Импорт данных выполнен успешно!");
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
                            worksheet.Cell(row, 1).Value = client.ClientCode.ToString();
                            worksheet.Cell(row, 2).Value = client.FIO;
                            worksheet.Cell(row, 3).Value = client.Email;
                            row++;
                        }

                        worksheet.Columns().AdjustToContents();
                    }

                    workbook.SaveAs(filePath);
                }

                MessageBox.Show($"Экспорт в Exel выполнен успешно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка: {ex.Message}");
            }
        }

        private void ImportJsonDataButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Microsoft.Win32.OpenFileDialog dialog = new Microsoft.Win32.OpenFileDialog();
                dialog.Filter = "JSON файлы|*.json";
                dialog.Title = "Выберите файл 3.json";

                if (dialog.ShowDialog() == true)
                {
                    string jsonText = File.ReadAllText(dialog.FileName);

                    var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                    List<Human> humans = JsonSerializer.Deserialize<List<Human>>(jsonText, options);

                    if (humans == null || humans.Count == 0)
                    {
                        MessageBox.Show("Файл пустой или неправильный формат");
                        return;
                    }

                    using (var db = new AppDbContext())
                    {
                        db.Database.EnsureDeleted();
                        db.Database.EnsureCreated();

                        db.Humans.AddRange(humans);
                        db.SaveChanges();
                    }

                    MessageBox.Show($"Импорт JSON данных выполнен успешно!");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка: " + ex.Message);
            }
        }

        private void ExportDataWordButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                List<Human> clients;
                using (var db = new AppDbContext())
                {
                    if (!db.Database.CanConnect())
                    {
                        MessageBox.Show("Нет данных. Сначала сделайте импорт.");
                        return;
                    }
                    clients = db.Humans.ToList();
                }

                if (clients.Count == 0)
                {
                    MessageBox.Show("Нет данных для экспорта. Сначала сделайте импорт.");
                    return;
                }

                var groups = clients.GroupBy(c => c.Street).ToList();

                string fileName = "Clients_by_street_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".docx";
                string desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string filePath = System.IO.Path.Combine(desktopPath, fileName);

                using (var doc = DocX.Create(filePath))
                {
                    int groupIndex = 0;
                    foreach (var group in groups)
                    {
                        if (groupIndex > 0)
                        {
                            var pageBreak = doc.InsertParagraph();
                            pageBreak.InsertPageBreakAfterSelf();
                        }

                        string streetName = string.IsNullOrEmpty(group.Key) ? "Без улицы" : group.Key!;
                        var title = doc.InsertParagraph(streetName);
                        title.FontSize(18);
                        title.Bold();
                        title.Alignment = Alignment.center;

                        doc.InsertParagraph("");

                        var table = doc.AddTable(1, 3);
                        table.Design = TableDesign.TableGrid;
                        table.AutoFit = AutoFit.Contents;

                        table.Rows[0].Cells[0].Paragraphs.First().Append("Код клиента");
                        table.Rows[0].Cells[1].Paragraphs.First().Append("ФИО");
                        table.Rows[0].Cells[2].Paragraphs.First().Append("Email");

                        foreach (var client in group.OrderBy(c => c.FIO))
                        {
                            var row = table.InsertRow();
                            row.Cells[0].Paragraphs.First().Append(client.ClientCode.ToString());
                            row.Cells[1].Paragraphs.First().Append(client.FIO);
                            row.Cells[2].Paragraphs.First().Append(client.Email);
                        }

                        doc.InsertTable(table);
                        doc.InsertParagraph(""); 

                        groupIndex++;
                    }

                    doc.Save();
                }

                MessageBox.Show($"Экспорт в Word выполнен успешно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка: " + ex.Message);
            }
        }
    }
}
