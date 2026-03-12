
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace Group4338
{
	public partial class _4338_Valitova : Window
	{
		private MSSQLHelper dbHelper;
		private List<Service> importedServices;

		public _4338_Valitova()
		{
			InitializeComponent();
			dbHelper = new MSSQLHelper();
			importedServices = new List<Service>();
			int count = dbHelper.GetCount();
			txtStatus.Text = $"Готов. В БД {count} записей.";
		}

		private void btnImport_Click(object sender, RoutedEventArgs e)
		{
			try
			{
				OpenFileDialog openFileDialog = new OpenFileDialog();
				openFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx";
				openFileDialog.Title = "Выберите файл Excel для импорта";
				openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

				if (openFileDialog.ShowDialog() == true)
				{
					string filePath = openFileDialog.FileName;
					txtStatus.Text = "Импорт данных...";

					importedServices = LoadFromExcel(filePath);
					dbHelper.SaveServices(importedServices);

					int count = dbHelper.GetCount();
					txtStatus.Text = $"Импорт завершен! В БД {count} записей.";

					MessageBox.Show($"Успешно импортировано {importedServices.Count} записей!\nДанные сохранены в MS SQL Server.", "Импорт завершен", MessageBoxButton.OK, MessageBoxImage.Information);
				}
			}
			catch (Exception ex)
			{
				txtStatus.Text = "Ошибка импорта!";
				MessageBox.Show($"Ошибка при импорте: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
			}
		}

		private void btnExport_Click(object sender, RoutedEventArgs e)
		{
			try
			{
				var services = dbHelper.GetAllServices();

				if (services.Count == 0)
				{
					MessageBox.Show("Сначала импортируйте данные в MS SQL!", "Нет данных", MessageBoxButton.OK, MessageBoxImage.Warning);
					return;
				}

				txtStatus.Text = "Экспорт данных...";

				SaveFileDialog saveFileDialog = new SaveFileDialog();
				saveFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx";
				saveFileDialog.FileName = $"Services_Categorized_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";
				saveFileDialog.Title = "Сохранить экспортированные данные";
				saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

				if (saveFileDialog.ShowDialog() == true)
				{
					ExportToExcel(services, saveFileDialog.FileName);

					int count1 = services.Count(s => s.Cost >= 0 && s.Cost <= 350);
					int count2 = services.Count(s => s.Cost >= 250 && s.Cost <= 800);
					int count3 = services.Count(s => s.Cost >= 800);

					txtStatus.Text = $"Экспорт завершен! Кат1:{count1}, Кат2:{count2}, Кат3:{count3}";

					MessageBox.Show($"Данные экспортированы в:\n{saveFileDialog.FileName}\n\nКатегория 1 (0-350): {count1} записей\nКатегория 2 (250-800): {count2} записей\nКатегория 3 (800+): {count3} записей", "Экспорт завершен", MessageBoxButton.OK, MessageBoxImage.Information);
				}
			}
			catch (Exception ex)
			{
				txtStatus.Text = "Ошибка экспорта!";
				MessageBox.Show($"Ошибка при экспорте: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
			}
		}

		private List<Service> LoadFromExcel(string filePath)
		{
			var services = new List<Service>();
			Excel.Application excelApp = null;
			Excel.Workbook workbook = null;
			Excel.Worksheet worksheet = null;
			Excel.Range range = null;

			try
			{
				excelApp = new Excel.Application();
				excelApp.Visible = false;
				workbook = excelApp.Workbooks.Open(filePath);
				worksheet = workbook.Worksheets[1];
				range = worksheet.UsedRange;

				int rowCount = range.Rows.Count;

				for (int row = 2; row <= rowCount; row++)
				{
					if (range.Cells[row, 1].Value2 != null)
					{
						services.Add(new Service
						{
							Id = Convert.ToInt32(range.Cells[row, 1].Value2),
							Name = range.Cells[row, 2].Value2?.ToString() ?? "",
							Type = range.Cells[row, 3].Value2?.ToString() ?? "",
							Cost = Convert.ToDecimal(range.Cells[row, 4].Value2)
						});
					}
				}
			}
			finally
			{
				if (range != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(range);
				if (worksheet != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(worksheet);
				if (workbook != null)
				{
					workbook.Close(false);
					System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
				}
				if (excelApp != null)
				{
					excelApp.Quit();
					System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);
				}
			}

			return services;
		}

		private void ExportToExcel(List<Service> services, string filePath)
		{
			var category1 = services.Where(s => s.Cost >= 0 && s.Cost <= 350).OrderBy(s => s.Cost).ToList();
			var category2 = services.Where(s => s.Cost >= 250 && s.Cost <= 800).OrderBy(s => s.Cost).ToList();
			var category3 = services.Where(s => s.Cost >= 800).OrderBy(s => s.Cost).ToList();

			Excel.Application excelApp = null;
			Excel.Workbook workbook = null;

			try
			{
				excelApp = new Excel.Application();
				excelApp.Visible = false;
				workbook = excelApp.Workbooks.Add();

				if (category1.Any())
				{
					Excel.Worksheet worksheet = workbook.Worksheets.Add();
					worksheet.Name = "Категория 1 (0-350)";
					FillWorksheet(worksheet, category1);
				}

				if (category2.Any())
				{
					Excel.Worksheet worksheet = workbook.Worksheets.Add();
					worksheet.Name = "Категория 2 (250-800)";
					FillWorksheet(worksheet, category2);
				}

				if (category3.Any())
				{
					Excel.Worksheet worksheet = workbook.Worksheets.Add();
					worksheet.Name = "Категория 3 (800+)";
					FillWorksheet(worksheet, category3);
				}

				Excel.Worksheet allSheet = workbook.Worksheets.Add();
				allSheet.Name = "Все услуги";
				FillWorksheet(allSheet, services.OrderBy(s => s.Cost).ToList());

				workbook.SaveAs(filePath);
			}
			finally
			{
				if (workbook != null)
				{
					workbook.Close(false);
					System.Runtime.InteropServices.Marshal.ReleaseComObject(workbook);
				}
				if (excelApp != null)
				{
					excelApp.Quit();
					System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);
				}
			}
		}

		private void FillWorksheet(Excel.Worksheet worksheet, List<Service> services)
		{
			worksheet.Cells[1, 1] = "Название";
			worksheet.Cells[1, 2] = "Вид услуги";
			worksheet.Cells[1, 3] = "Id";
			worksheet.Cells[1, 4] = "Стоимость";

			((Excel.Range)worksheet.Cells[1, 1]).Font.Bold = true;
			((Excel.Range)worksheet.Cells[1, 2]).Font.Bold = true;
			((Excel.Range)worksheet.Cells[1, 3]).Font.Bold = true;
			((Excel.Range)worksheet.Cells[1, 4]).Font.Bold = true;

			for (int i = 0; i < services.Count; i++)
			{
				int row = i + 2;
				worksheet.Cells[row, 1] = services[i].Name;
				worksheet.Cells[row, 2] = services[i].Type;
				worksheet.Cells[row, 3] = services[i].Id;
				worksheet.Cells[row, 4] = services[i].Cost;
				((Excel.Range)worksheet.Cells[row, 4]).NumberFormat = "#,##0.00";
			}

			Excel.Range headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[1, 4]];
			headerRange.Columns.AutoFit();

			int lastRow = services.Count + 2;
			worksheet.Cells[lastRow, 1] = "ИТОГО:";
			((Excel.Range)worksheet.Cells[lastRow, 1]).Font.Bold = true;
			worksheet.Cells[lastRow, 4] = services.Sum(s => s.Cost);
			((Excel.Range)worksheet.Cells[lastRow, 4]).Font.Bold = true;
			((Excel.Range)worksheet.Cells[lastRow, 4]).NumberFormat = "#,##0.00";
		}
	}
}