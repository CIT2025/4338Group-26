using System;
using System.Windows;
using Microsoft.Data.Sqlite;
using System.IO;
using Microsoft.Win32;
using ClosedXML.Excel;
using System.Linq;
using System.Collections.Generic;

namespace Group4338
{
    public partial class _4338_Salikaeva : Window
    {
        string dbPath = "orders.db";
        DatabaseHelper dbHelper = new DatabaseHelper();
        ExcelHelper excelHelper = new ExcelHelper();
        JsonHelper jsonHelper = new JsonHelper();
        WordHelper wordHelper = new WordHelper();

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

        // Кнопка Импорт из Excel (Лаб 3)
        private void BtnImport_Click(object sender, RoutedEventArgs e)
        {
            var orders = excelHelper.ImportFromExcel();
            if (orders != null)
            {
                dbHelper.InsertOrders(orders, dbPath);
                MessageBox.Show($"Импортировано {orders.Count} записей из Excel");
            }
        }

        // Кнопка Экспорт в Excel (Лаб 3)
        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            var orders = dbHelper.GetAllOrders(dbPath);
            excelHelper.ExportToExcel(orders);
        }

        // Кнопка Импорт JSON (Лаб 4)
        private void BtnImportJson_Click(object sender, RoutedEventArgs e)
        {
            var jsonOrders = jsonHelper.ImportFromJson();
            if (jsonOrders != null)
            {
                dbHelper.InsertOrdersFromJson(jsonOrders, dbPath);
                MessageBox.Show($"Импортировано {jsonOrders.Count} записей из JSON");
            }
        }

        // Кнопка Экспорт в Word (Лаб 4)
        private void BtnExportWord_Click(object sender, RoutedEventArgs e)
        {
            var orders = dbHelper.GetAllOrders(dbPath);
            wordHelper.ExportToWord(orders);
        }
    }
}