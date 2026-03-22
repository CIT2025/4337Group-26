using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml;
using Newtonsoft.Json;
using OfficeOpenXml;
using System.Windows;
using System.IO;

namespace Group4337
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();

            ExcelPackage.License.SetNonCommercialPersonal("Student");

            using (var db = new AppDbContext())
            {
                db.Database.EnsureCreated();
            }
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            Abdulhaeva_4337 win = new Abdulhaeva_4337();
            win.Show();
            Close();
        }

        private void ImportExcel_Click(object sender, RoutedEventArgs e)
        {
            using (var db = new AppDbContext())
            {
                var list = new List<Service>();

                using (var package = new ExcelPackage(new FileInfo("1.xlsx")))
                {
                    var sheet = package.Workbook.Worksheets[0];

                    for (int i = 2; i <= sheet.Dimension.Rows; i++)
                    {
                        list.Add(new Service
                        {
                            Name = sheet.Cells[i, 2].Text,
                            Type = sheet.Cells[i, 3].Text,
                            Cost = decimal.Parse(sheet.Cells[i, 4].Text)
                        });
                    }
                }

                db.Services.RemoveRange(db.Services);
                db.Services.AddRange(list);
                db.SaveChanges();
            }

            MessageBox.Show("MS SQL готов");
        }

        private void ExportExcel_Click(object sender, RoutedEventArgs e)
        {
            using (var db = new AppDbContext())
            {
                var data = db.Services
                    .OrderBy(x => x.Cost)
                    .ToList();

                var grouped = data.GroupBy(x => x.Type);

                using (var package = new ExcelPackage())
                {
                    foreach (var group in grouped)
                    {
                        var sheet = package.Workbook.Worksheets.Add(group.Key);

                        int row = 1;

                        foreach (var item in group)
                        {
                            sheet.Cells[row, 1].Value = item.Id;
                            sheet.Cells[row, 2].Value = item.Name;
                            sheet.Cells[row, 3].Value = item.Cost;
                            row++;
                        }
                    }

                    File.WriteAllBytes("result.xlsx", package.GetAsByteArray());
                }
            }

            MessageBox.Show("Excel готов");
        }

        private void ImportJson_Click(object sender, RoutedEventArgs e)
        {
            using (var db = new AppDbContext())
            {
                var json = File.ReadAllText("1.json");

                var data = JsonConvert.DeserializeObject<List<Service>>(json);

                db.Services.RemoveRange(db.Services);
                db.Services.AddRange(data);
                db.SaveChanges();
            }

            MessageBox.Show("MS SQL готов");
        }

        private void ExportWord_Click(object sender, RoutedEventArgs e)
        {
            using (var db = new AppDbContext())
            {
                var grouped = db.Services.GroupBy(x => x.Type);

                using (var word =
                    WordprocessingDocument.Create("result.docx", WordprocessingDocumentType.Document))
                {
                    var mainPart = word.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    var body = mainPart.Document.AppendChild(new Body());

                    foreach (var group in grouped)
                    {
                        body.Append(new Paragraph(new Run(new Text("Категория: " + group.Key))));

                        foreach (var item in group)
                        {
                            body.Append(new Paragraph(
                                new Run(new Text($"{item.Id} {item.Name} {item.Cost}"))));
                        }

                        body.Append(new Paragraph(new Run(new Break() { Type = BreakValues.Page })));
                    }
                }
            }

            MessageBox.Show("Word готов");
        }

    }
}