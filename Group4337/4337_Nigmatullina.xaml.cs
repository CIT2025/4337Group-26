using ClosedXML.Excel;
using Microsoft.Data.SqlClient;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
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
using Excel = Microsoft.Office.Interop.Excel;


namespace Group4337
{
    /// <summary>
    /// Логика взаимодействия для _4337_Nigmatullina.xaml
    /// </summary>

    public partial class _4337_Nigmatullina : Window
    {
        private static readonly string connectionString = "Server=LAPTOP-ACGU5NH0;Database=trizbdNailyaTRUE;Trusted_Connection=True;TrustServerCertificate=True;";
        private static readonly JsonSerializerOptions JsonOptions = new()
        {
            PropertyNameCaseInsensitive = true
        };
        public _4337_Nigmatullina()
        {
            InitializeComponent();
        }

        private void Import_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Filter = "Excel|*.xlsx", FileName = "4.xlsx" };
            if (dlg.ShowDialog() != true) return;
            try
            {
                var list = ReadExcel(dlg.FileName);
                SaveToDB(list);
                MessageBox.Show($"Импортировано: {list.Count}");
            }
            catch (Exception ex) { MessageBox.Show($"❌ {ex.Message}"); }
        }

        private void Export_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var list = LoadFromDB();
                if (list.Count == 0) { MessageBox.Show("Нет данных"); return; }
                SaveExcel(list);
                MessageBox.Show("Экспортировано");
            }
            catch (Exception ex) { MessageBox.Show($"❌ {ex.Message}"); }
        }

        private void Import2_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Filter = "JSON|*.json", FileName = "data.json" };
            if (dlg.ShowDialog() != true) return;
            try
            {
                var json = File.ReadAllText(dlg.FileName); 
                var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
                var list = JsonSerializer.Deserialize<List<Employee>>(json, options);
                if (list == null || list.Count == 0) { MessageBox.Show("Пустой файл"); return; }
                SaveToDB(list);
                MessageBox.Show($"Импортировано из JSON: {list.Count}");
            }
            catch (Exception ex) { MessageBox.Show($"Ошибка {ex.Message}"); }
        }

        private void Export2_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var list = LoadFromDB();
                if (list.Count == 0) { MessageBox.Show("Нет данных"); return; }
                SaveWord(list);
                MessageBox.Show("Экспорт в Word выполнен");
            }
            catch (Exception ex) { MessageBox.Show($"Ошибка {ex.Message}"); }
        }

        private static List<Employee> ReadExcel(string path)
        {
            var list = new List<Employee>();
            using var wb = new XLWorkbook(path);
            var ws = wb.Worksheet(1);
            int row = 2;

            while (!ws.Cell(row, 1).IsEmpty())
            {
                list.Add(new Employee
                {
                    EmployeeCode = ws.Cell(row, 1).GetValue<string>(),
                    Position = ws.Cell(row, 2).GetValue<string>(),
                    FullName = ws.Cell(row, 3).GetValue<string>(),
                    Login = ws.Cell(row, 4).GetValue<string>(),
                    Password = ws.Cell(row, 5).GetValue<string>(),
                    // ← Читаем как STRING, не парсим!
                    LastLogin = ws.Cell(row, 6).GetValue<string>(),
                    LoginType = ws.Cell(row, 7).GetValue<string>()
                });
                row++;
            }
            return list;
        }
        private void SaveToDB(List<Employee> list)
        {
            using var c = new SqlConnection(connectionString);
            c.Open();

            foreach (var emp in list)
            {
                // ← Парсим строку "15:05:2022 13:13:00" в DateTime?
                DateTime? dbDate = null;
                if (!string.IsNullOrWhiteSpace(emp.LastLogin))
                {
                    if (DateTime.TryParseExact(emp.LastLogin, "dd:MM:yyyy HH:mm:ss",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
                    {
                        dbDate = parsed;
                    }
                }

                var cmd = new SqlCommand(@"INSERT INTO Employee 
            (EmployeeCode, Position, FullName, Login, Password, LastLogin, LoginType) 
            VALUES (@c, @p, @f, @l, @pass, @d, @t)", c);

                cmd.Parameters.AddWithValue("@c", emp.EmployeeCode ?? (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@p", emp.Position ?? (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@f", emp.FullName ?? (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@l", emp.Login ?? (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@pass", emp.Password ?? (object)DBNull.Value);
                cmd.Parameters.AddWithValue("@d", dbDate ?? (object)DBNull.Value);  // ← DateTime?
                cmd.Parameters.AddWithValue("@t", emp.LoginType ?? (object)DBNull.Value);

                cmd.ExecuteNonQuery();
            }
        }

        private static List<Employee> LoadFromDB()
        {
            var list = new List<Employee>();
            using var c = new SqlConnection(connectionString);
            c.Open();

            var r = new SqlCommand("SELECT EmployeeCode, Position, FullName, Login, LastLogin FROM Employee", c)
                .ExecuteReader();

            while (r.Read())
            {
                list.Add(new Employee
                {
                    EmployeeCode = r["EmployeeCode"] as string,
                    Position = r["Position"] as string,
                    FullName = r["FullName"] as string,
                    Login = r["Login"] as string,
                    // ← DateTime из БД → строка для модели
                    LastLogin = r["LastLogin"] == DBNull.Value
                        ? null
                        : ((DateTime)r["LastLogin"]).ToString("dd:MM:yyyy HH:mm:ss")
                });
            }
            return list;
        }
        private static void SaveExcel(List<Employee> list)
        {
            var dlg = new SaveFileDialog { Filter = "Excel|*.xlsx", FileName = "Export_Variant8" };
            if (dlg.ShowDialog() != true) return;
            using (var wb = new XLWorkbook())
            {
                var groups = list.GroupBy(x => x.Position).OrderBy(g => g.Key);
                foreach (var group in groups)
                {
                    var sheetName = group.Key ?? "Unknown";
                    var ws = wb.Worksheets.Add(sheetName);
                    ws.Cell(1, 1).Value = "Код сотрудника";
                    ws.Cell(1, 2).Value = "ФИО";
                    ws.Cell(1, 3).Value = "Логин";
                    int row = 2;
                    foreach (var emp in group.OrderBy(s => s.FullName))
                    {
                        ws.Cell(row, 1).Value = emp.EmployeeCode ?? "";
                        ws.Cell(row, 2).Value = emp.FullName ?? "";
                        ws.Cell(row, 3).Value = emp.Login ?? "";
                        row++;
                    }
                    ws.Columns().AdjustToContents();
                }
                wb.SaveAs(dlg.FileName);
            }
        }

        private void SaveWord(List<Employee> list)
        {
            var dlg = new SaveFileDialog { Filter = "Word|*.docx", FileName = "Export_Word" };
            if (dlg.ShowDialog() != true) return;

            var groups = list.GroupBy(x => x.Position).OrderBy(g => g.Key).ToList();

            using (var doc = DocX.Create(dlg.FileName))
            {
                doc.InsertParagraph("Отчёт по сотрудникам")
                    .FontSize(16).Bold().Alignment = Alignment.center;
                doc.InsertParagraph();

                int num = 0;
                foreach (var group in groups)
                {
                    num++;
                    if (num > 1) doc.InsertParagraph("\f");

                    doc.InsertParagraph($"Должность: {group.Key ?? "Не указана"}")
                        .FontSize(14).Bold();
                    doc.InsertParagraph();

                    // Просто текст с табуляцией
                    foreach (var emp in group.OrderBy(s => s.FullName))
                    {
                        doc.InsertParagraph($"{emp.EmployeeCode}\t{emp.FullName}\t{emp.Login}");
                    }
                    doc.InsertParagraph();
                }

                doc.Save();
            }

            MessageBox.Show("✅ Готово!");
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
           this.Close();
        }
    }

    public class Employee
    {
        [JsonPropertyName("Id")]
        public int Id { get; set; }
        [JsonPropertyName("CodeStaff")]
        public string? EmployeeCode { get; set; }
        [JsonPropertyName("Position")]
        public string? Position { get; set; }
        [JsonPropertyName("FullName")]
        public string? FullName { get; set; }
        [JsonPropertyName("Log")]
        public string? Login { get; set; }
        [JsonPropertyName("Password")]
        public string? Password { get; set; }
        [JsonPropertyName("LastEnter")]
        public string? LastLogin { get; set; }
        [JsonPropertyName("TypeEnter")]
        public string? LoginType { get; set; }
    }
}