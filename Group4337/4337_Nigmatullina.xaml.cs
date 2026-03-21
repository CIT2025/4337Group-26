using ClosedXML.Excel;
using Microsoft.Data.SqlClient;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Globalization;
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
using Excel = Microsoft.Office.Interop.Excel;


namespace Group4337
{
    /// <summary>
    /// Логика взаимодействия для _4337_Nigmatullina.xaml
    /// </summary>

    public partial class _4337_Nigmatullina : Window
    {
        private string connectionString = "Server=LAPTOP-ACGU5NH0;Database=trizbdNailyaTRUE;Trusted_Connection=True;TrustServerCertificate=True;";

        public _4337_Nigmatullina()
        {
            InitializeComponent();
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }

        private void Import_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Filter = "Excel|*.xlsx", FileName = "4.xlsx" };
            if (dlg.ShowDialog() != true) return;

            try
            {
                var list = ReadExcel(dlg.FileName);
                SaveToDB(list);
                MessageBox.Show($"Импортировано: {list.Count} записей");
            }
            catch (Exception ex) { MessageBox.Show($" {ex.Message}"); }
        }

        private void Export_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var list = LoadFromDB();
                if (list.Count == 0) { MessageBox.Show("Нет данных для экспорта"); return; }
                SaveExcel(list);
                MessageBox.Show("Экспортировано");
            }
            catch (Exception ex) { MessageBox.Show($"Ошибка {ex.Message}"); }
        }
        private List<Employee> ReadExcel(string path)
        {
            var list = new List<Employee>();
            using (var wb = new XLWorkbook(path))
            {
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
                        LastLogin = DateTime.ParseExact(ws.Cell(row, 6).GetValue<string>(), "dd:MM:yyyy HH:mm:ss", CultureInfo.InvariantCulture),
                        LoginType = ws.Cell(row, 7).GetValue<string>()
                    });
                    row++;
                }
            }
            return list;
        }
        private void SaveToDB(List<Employee> list)
        {
            using (var c = new SqlConnection(connectionString))
            {
                c.Open();
                foreach (var emp in list)
                {
                    var cmd = new SqlCommand(@"INSERT INTO Employee 
                        (EmployeeCode, Position, FullName, Login, Password, LastLogin, LoginType) 
                        VALUES (@c, @p, @f, @l, @pass, @d, @t)", c);
                    cmd.Parameters.AddWithValue("@c", emp.EmployeeCode ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@p", emp.Position ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@f", emp.FullName ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@l", emp.Login ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@pass", emp.Password ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@d", emp.LastLogin ?? (object)DBNull.Value);
                    cmd.Parameters.AddWithValue("@t", emp.LoginType ?? (object)DBNull.Value);
                    cmd.ExecuteNonQuery();
                }
            }
        }
        private List<Employee> LoadFromDB()
        {
            var list = new List<Employee>();
            using (var c = new SqlConnection(connectionString))
            {
                c.Open();
                var r = new SqlCommand("SELECT EmployeeCode, Position, FullName, Login FROM Employee", c).ExecuteReader();
                while (r.Read())
                {
                    list.Add(new Employee
                    {
                        EmployeeCode = r["EmployeeCode"] as string,
                        Position = r["Position"] as string,
                        FullName = r["FullName"] as string,
                        Login = r["Login"] as string
                    });
                }
            }
            return list;
        }
        private void SaveExcel(List<Employee> list)
        {
            var dlg = new SaveFileDialog
            {
                Filter = "Excel|*.xlsx",
                Title = "Сохранить данные",
                FileName = "Export_Variant8"
            };

            if (dlg.ShowDialog() != true) return;

            using (var wb = new XLWorkbook())
            {
                var groups = list.GroupBy(x => x.Position).OrderBy(g => g.Key);

                foreach (var group in groups)
                {
                    var ws = wb.Worksheets.Add(group.Key); 
                    ws.Cell(1, 1).Value = "Код сотрудника";
                    ws.Cell(1, 2).Value = "ФИО";
                    ws.Cell(1, 3).Value = "Логин";
                    int row = 2;
                    foreach (var emp in group.OrderBy(s => s.FullName))
                    {
                        ws.Cell(row, 1).Value = emp.EmployeeCode;
                        ws.Cell(row, 2).Value = emp.FullName;
                        ws.Cell(row, 3).Value = emp.Login;
                        row++;
                    }

                    ws.Columns().AdjustToContents();
                }
                wb.SaveAs(dlg.FileName);
            }
        }
    }

    public class Employee
    {
        public string? EmployeeCode { get; set; }
        public string? Position { get; set; }
        public string? FullName { get; set; }
        public string? Login { get; set; }
        public string? Password { get; set; }
        public DateTime? LastLogin { get; set; }
        public string? LoginType { get; set; }
    }
}