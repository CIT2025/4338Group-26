using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Windows;
using Microsoft.Win32;

namespace Group4338
{
    public class JsonHelper
    {
        public List<OrderJson>? ImportFromJson()
        {
            var dialog = new OpenFileDialog
            {
                Filter = "JSON files|*.json",
                Title = "Выберите файл 2.json"
            };

            if (dialog.ShowDialog() != true)
                return null;

            try
            {
                string jsonContent = File.ReadAllText(dialog.FileName);
                var options = new JsonSerializerOptions
                {
                    PropertyNameCaseInsensitive = true
                };

                var orders = JsonSerializer.Deserialize<List<OrderJson>>(jsonContent, options);
                return orders ?? new List<OrderJson>();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при чтении JSON: {ex.Message}");
                return null;
            }
        }
    }
}