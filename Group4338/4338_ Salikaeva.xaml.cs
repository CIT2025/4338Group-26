using Microsoft.Data.Sqlite;  // Вместо System.Data.SQLite
using System.IO;
using System.Windows;

namespace Group4338
{
    public partial class _4338_Salikaeva : Window
    {
        string dbPath = "orders.db";
        DatabaseHelper dbHelper = new DatabaseHelper();
        ExcelHelper excelHelper = new ExcelHelper();

        public _4338_Salikaeva()
        {
            InitializeComponent();
            CreateDatabase();
            this.Title = "4338_Salikaeva";
        }

        void CreateDatabase()
        {
            try
            {
                using (var conn = new SqliteConnection($"Data Source={dbPath}"))
                {
                    conn.Open();
                    string sql = @"CREATE TABLE IF NOT EXISTS orders (
                        id INTEGER PRIMARY KEY,
                        order_code TEXT,
                        date_created TEXT,
                        client_id INTEGER,
                        services TEXT)";
                    using (var cmd = new SqliteCommand(sql, conn))
                        cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка БД: {ex.Message}");
            }
        }

        private void btnImport_Click_1(object sender, RoutedEventArgs e)
        {
            var orders = excelHelper.ImportFromExcel();
            if (orders != null)
            {
                dbHelper.InsertOrders(orders, dbPath);
                MessageBox.Show($"Импортировано {orders.Count} записей");
            }
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            var orders = dbHelper.GetAllOrders(dbPath);
            excelHelper.ExportToExcel(orders);
        }
    }
}