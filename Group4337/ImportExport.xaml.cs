using Group4337.Models;
using Microsoft.EntityFrameworkCore;
using OfficeOpenXml;
using System.IO;
using System.Linq;
using System.Windows;

namespace Group4337
{
    public partial class ImportExport : Window
    {
        private List<Student> students = new();
        private readonly StudentsDbContext db = new StudentsDbContext();

        public ImportExport()
        {
            InitializeComponent();

        }

        public void ImportData()
        {
            var dialog = new Microsoft.Win32.OpenFileDialog { Filter = "Excel|*.xlsx" };

            if (dialog.ShowDialog() != true) return;

            try
            {
                students.Clear();

                using (var package = new ExcelPackage(new FileInfo(dialog.FileName)))
                {
                    var sheet = package.Workbook.Worksheets[0];
                    int rows = sheet.Dimension.Rows;

                    for (int row = 2; row <= rows; row++)
                    {
                        if (string.IsNullOrWhiteSpace(sheet.Cells[row, 1].Text))
                            continue;

                        students.Add(new Student
                        {
                            Id = int.Parse(sheet.Cells[row, 1].Text),
                            Name = sheet.Cells[row, 2].Text,
                            Type = sheet.Cells[row, 3].Text,
                            Code = sheet.Cells[row, 4].Text,
                            Cost = decimal.Parse(sheet.Cells[row, 5].Text)
                        });
                    }
                }

                db.Students.RemoveRange(db.Students); 
                db.Students.AddRange(students);       
                db.SaveChanges();

                MessageBox.Show($"Импорт завершен: {students.Count}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка импорта: {ex.Message}");
            }
        }

        public void ExportToExcel()
        {
            if (!students.Any())
                students = db.Students.OrderBy(s => s.Cost).ToList();

            if (!students.Any())
            {
                MessageBox.Show("Нет данных");
                return;
            }

            var dialog = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "Excel|*.xlsx",
                FileName = "Экспорт.xlsx"
            };

            if (dialog.ShowDialog() != true) return;

            try
            {
                var cat1 = students.Where(s => s.Cost < 350).OrderBy(s => s.Cost).ToList();
                var cat2 = students.Where(s => s.Cost >= 350 && s.Cost <= 800).OrderBy(s => s.Cost).ToList();
                var cat3 = students.Where(s => s.Cost > 800).OrderBy(s => s.Cost).ToList();

                using var package = new ExcelPackage();

                void FillSheet(string name, List<Student> data)
                {
                    if (!data.Any()) return;

                    var sheet = package.Workbook.Worksheets.Add(name);

                    sheet.Cells[1, 1].Value = "Id";
                    sheet.Cells[1, 2].Value = "Name";
                    sheet.Cells[1, 3].Value = "Type";
                    sheet.Cells[1, 4].Value = "Cost";

                    for (int i = 0; i < data.Count; i++)
                    {
                        sheet.Cells[i + 2, 1].Value = data[i].Id;
                        sheet.Cells[i + 2, 2].Value = data[i].Name;
                        sheet.Cells[i + 2, 3].Value = data[i].Type;
                        sheet.Cells[i + 2, 4].Value = data[i].Cost;
                    }

                    sheet.Cells[sheet.Dimension.Address].AutoFitColumns();
                }

                FillSheet("0-350", cat1);
                FillSheet("350-800", cat2);
                FillSheet("800+", cat3);

                package.SaveAs(new FileInfo(dialog.FileName));

                MessageBox.Show("Экспорт завершен");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}");
            }
        }

        private void Window_Closed(object sender, EventArgs e)
        {
            db?.Dispose();
            base.OnClosed(e);
        }
    }
}