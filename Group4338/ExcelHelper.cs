using System;
using System.Collections.Generic;
using System.Windows;
using Microsoft.Win32;
using ClosedXML.Excel;
using System.Linq;
using System.IO;

namespace Group4338
{
    public class ExcelHelper
    {
        public List<Order> ImportFromExcel()
        {
            var dialog = new OpenFileDialog
            {
                Filter = "Excel files|*.xlsx",
                Title = "Выберите файл 2.xlsx"
            };

            if (dialog.ShowDialog() != true)
                return null;

            var orders = new List<Order>();

            try
            {
                string tempFile = Path.GetTempFileName() + ".xlsx";
                File.Copy(dialog.FileName, tempFile, true);

                using (var wb = new XLWorkbook(tempFile))
                {
                    var ws = wb.Worksheet(1);
                    int row = 2;

                    while (!ws.Cell(row, 1).IsEmpty())
                    {
                        orders.Add(new Order
                        {
                            Id = ws.Cell(row, 1).GetValue<int>(),
                            OrderCode = ws.Cell(row, 2).GetValue<string>(),
                            // Исправлено: получаем дату как DateTime и преобразуем в строку
                            DateCreated = ws.Cell(row, 3).GetDateTime().ToString("yyyy-MM-dd"),
                            ClientId = ws.Cell(row, 4).GetValue<int>(),
                            Services = ws.Cell(row, 5).GetValue<string>()
                        });
                        row++;
                    }
                }

                if (File.Exists(tempFile))
                    File.Delete(tempFile);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при чтении файла: {ex.Message}");
                return null;
            }

            return orders;
        }

        public void ExportToExcel(List<Order> orders)
        {
            if (orders == null || orders.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта!");
                return;
            }

            var saveDialog = new SaveFileDialog
            {
                Filter = "Excel files|*.xlsx",
                FileName = "export_variant3.xlsx"
            };

            if (saveDialog.ShowDialog() != true)
                return;

            try
            {
                using (var wb = new XLWorkbook())
                {
                    // Группировка по дате создания заказа (Вариант 3)
                    var grouped = orders.GroupBy(o => o.DateCreated);

                    foreach (var group in grouped)
                    {
                        // Исправлено: убираем Replace, используем просто дату
                        string sheetName = group.Key.Replace("-", "");
                        if (sheetName.Length > 31)
                            sheetName = sheetName.Substring(0, 31);

                        var ws = wb.Worksheets.Add(sheetName);

                        ws.Cell(1, 1).Value = "Id";
                        ws.Cell(1, 2).Value = "Код заказа";
                        ws.Cell(1, 3).Value = "Дата создания";
                        ws.Cell(1, 4).Value = "Код клиента";
                        ws.Cell(1, 5).Value = "Услуги";

                        int row = 2;
                        foreach (var order in group)
                        {
                            ws.Cell(row, 1).Value = order.Id;
                            ws.Cell(row, 2).Value = order.OrderCode;
                            ws.Cell(row, 3).Value = order.DateCreated;
                            ws.Cell(row, 4).Value = order.ClientId;
                            ws.Cell(row, 5).Value = order.Services;
                            row++;
                        }

                        ws.Columns().AdjustToContents();
                    }

                    wb.SaveAs(saveDialog.FileName);
                    MessageBox.Show($"Экспорт в Excel успешен!\nЛистов: {wb.Worksheets.Count}");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте в Excel: {ex.Message}");
            }
        }
    }
}