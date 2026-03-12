using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using Microsoft.Win32;
using Newtonsoft.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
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

		// Импорт из Excel (ЛР3)
		private void btnImportExcel_Click(object sender, RoutedEventArgs e)
		{
			try
			{
				OpenFileDialog openFileDialog = new OpenFileDialog();
				openFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx";
				openFileDialog.Title = "Выберите файл Excel для импорта";

				if (openFileDialog.ShowDialog() == true)
				{
					string filePath = openFileDialog.FileName;
					txtStatus.Text = "Импорт данных из Excel...";

					importedServices = LoadFromExcel(filePath);
					dbHelper.SaveServices(importedServices);

					int count = dbHelper.GetCount();
					txtStatus.Text = $"Импорт завершен! В БД {count} записей.";

					MessageBox.Show($"Успешно импортировано {importedServices.Count} записей!", "Импорт завершен", MessageBoxButton.OK, MessageBoxImage.Information);
				}
			}
			catch (Exception ex)
			{
				txtStatus.Text = "Ошибка импорта!";
				MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
			}
		}

		// Экспорт в Excel (ЛР3)
		private void btnExportExcel_Click(object sender, RoutedEventArgs e)
		{
			try
			{
				var services = dbHelper.GetAllServices();

				if (services.Count == 0)
				{
					MessageBox.Show("Сначала импортируйте данные!", "Нет данных", MessageBoxButton.OK, MessageBoxImage.Warning);
					return;
				}

				txtStatus.Text = "Экспорт в Excel...";

				SaveFileDialog saveFileDialog = new SaveFileDialog();
				saveFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx";
				saveFileDialog.FileName = $"Services_Categorized_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";

				if (saveFileDialog.ShowDialog() == true)
				{
					ExportToExcel(services, saveFileDialog.FileName);
					txtStatus.Text = $"Экспорт завершен!";

					MessageBox.Show($"Данные экспортированы в:\n{saveFileDialog.FileName}", "Экспорт завершен", MessageBoxButton.OK, MessageBoxImage.Information);
				}
			}
			catch (Exception ex)
			{
				txtStatus.Text = "Ошибка экспорта!";
				MessageBox.Show($"Ошибка: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
			}
		}

		// ИМПОРТ ИЗ JSON (ЛР4)
		private void btnImportJson_Click(object sender, RoutedEventArgs e)
		{
			try
			{
				OpenFileDialog openFileDialog = new OpenFileDialog();
				openFileDialog.Filter = "JSON files (*.json)|*.json";
				openFileDialog.Title = "Выберите файл JSON для импорта";
				openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

				if (openFileDialog.ShowDialog() == true)
				{
					string filePath = openFileDialog.FileName;
					txtStatus.Text = "Импорт данных из JSON...";

					// Загрузка и десериализация JSON
					importedServices = LoadFromJson(filePath);

					// Сохранение в БД
					dbHelper.SaveServices(importedServices);

					int count = dbHelper.GetCount();
					txtStatus.Text = $"Импорт JSON завершен! В БД {count} записей.";

					MessageBox.Show($"Успешно импортировано {importedServices.Count} записей из JSON!",
								   "Импорт JSON завершен",
								   MessageBoxButton.OK,
								   MessageBoxImage.Information);
				}
			}
			catch (Exception ex)
			{
				txtStatus.Text = "Ошибка импорта JSON!";
				MessageBox.Show($"Ошибка при импорте JSON: {ex.Message}",
							   "Ошибка",
							   MessageBoxButton.OK,
							   MessageBoxImage.Error);
			}
		}

		// ЭКСПОРТ В WORD (ЛР4)
		private void btnExportWord_Click(object sender, RoutedEventArgs e)
		{
			try
			{
				var services = dbHelper.GetAllServices();

				if (services.Count == 0)
				{
					MessageBox.Show("Сначала импортируйте данные!",
								   "Нет данных",
								   MessageBoxButton.OK,
								   MessageBoxImage.Warning);
					return;
				}

				txtStatus.Text = "Экспорт в Word...";

				SaveFileDialog saveFileDialog = new SaveFileDialog();
				saveFileDialog.Filter = "Word files (*.docx)|*.docx";
				saveFileDialog.FileName = $"Services_Word_{DateTime.Now:yyyyMMdd_HHmmss}.docx";
				saveFileDialog.Title = "Сохранить документ Word";
				saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);

				if (saveFileDialog.ShowDialog() == true)
				{
					ExportToWord(services, saveFileDialog.FileName);

					int count1 = services.Count(s => s.Cost >= 0 && s.Cost <= 350);
					int count2 = services.Count(s => s.Cost >= 250 && s.Cost <= 800);
					int count3 = services.Count(s => s.Cost >= 800);

					txtStatus.Text = $"Экспорт в Word завершен! Кат1:{count1}, Кат2:{count2}, Кат3:{count3}";

					MessageBox.Show($"Документ Word сохранен в:\n{saveFileDialog.FileName}",
								   "Экспорт завершен",
								   MessageBoxButton.OK,
								   MessageBoxImage.Information);
				}
			}
			catch (Exception ex)
			{
				txtStatus.Text = "Ошибка экспорта в Word!";
				MessageBox.Show($"Ошибка при экспорте в Word: {ex.Message}",
							   "Ошибка",
							   MessageBoxButton.OK,
							   MessageBoxImage.Error);
			}
		}

		// Загрузка из JSON
		private List<Service> LoadFromJson(string filePath)
		{
			string jsonContent = File.ReadAllText(filePath);
			var jsonData = JsonConvert.DeserializeObject<JsonData>(jsonContent);

			var services = new List<Service>();

			if (jsonData?.Services != null)
			{
				foreach (var jsonService in jsonData.Services)
				{
					services.Add(new Service
					{
						Id = jsonService.Id,
						Name = jsonService.Name,
						Type = jsonService.Type,
						Cost = jsonService.Cost
					});
				}
			}

			return services;
		}

		// Загрузка из Excel (из ЛР3)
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

		// Экспорт в Excel (из ЛР3)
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
					FillExcelWorksheet(worksheet, category1);
				}

				if (category2.Any())
				{
					Excel.Worksheet worksheet = workbook.Worksheets.Add();
					worksheet.Name = "Категория 2 (250-800)";
					FillExcelWorksheet(worksheet, category2);
				}

				if (category3.Any())
				{
					Excel.Worksheet worksheet = workbook.Worksheets.Add();
					worksheet.Name = "Категория 3 (800+)";
					FillExcelWorksheet(worksheet, category3);
				}

				Excel.Worksheet allSheet = workbook.Worksheets.Add();
				allSheet.Name = "Все услуги";
				FillExcelWorksheet(allSheet, services.OrderBy(s => s.Cost).ToList());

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

		private void FillExcelWorksheet(Excel.Worksheet worksheet, List<Service> services)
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

		// ЭКСПОРТ В WORD
		private void ExportToWord(List<Service> services, string filePath)
		{
			var category1 = services.Where(s => s.Cost >= 0 && s.Cost <= 350).OrderBy(s => s.Cost).ToList();
			var category2 = services.Where(s => s.Cost >= 250 && s.Cost <= 800).OrderBy(s => s.Cost).ToList();
			var category3 = services.Where(s => s.Cost >= 800).OrderBy(s => s.Cost).ToList();

			using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(filePath, WordprocessingDocumentType.Document))
			{
				MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
				mainPart.Document = new Document();
				Body body = mainPart.Document.AppendChild(new Body());

				// Заголовок документа
				Paragraph titleParagraph = body.AppendChild(new Paragraph());
				Run titleRun = titleParagraph.AppendChild(new Run());
				titleRun.AppendChild(new Text("ОТЧЕТ ПО УСЛУГАМ"));
				titleRun.RunProperties = new RunProperties();
				titleRun.RunProperties.AppendChild(new Bold());
				titleRun.RunProperties.AppendChild(new FontSize() { Val = "36" });
				titleParagraph.ParagraphProperties = new ParagraphProperties();
				titleParagraph.ParagraphProperties.Justification = new Justification() { Val = JustificationValues.Center };

				body.AppendChild(new Paragraph(new Run(new Text("")))); // Пустая строка

				// Категория 1
				body.AppendChild(CreateCategoryParagraph("Категория 1: от 0 до 350 руб.", category1.Count));
				if (category1.Any())
				{
					body.AppendChild(CreateTable(category1));
				}
				else
				{
					body.AppendChild(new Paragraph(new Run(new Text("Нет услуг в этой категории"))));
				}

				body.AppendChild(new Paragraph(new Run(new Text("")))); // Разделитель
				body.AppendChild(new Paragraph(new Run(new Text("")))); // Новая страница

				// Категория 2
				body.AppendChild(CreateCategoryParagraph("Категория 2: от 250 до 800 руб.", category2.Count));
				if (category2.Any())
				{
					body.AppendChild(CreateTable(category2));
				}
				else
				{
					body.AppendChild(new Paragraph(new Run(new Text("Нет услуг в этой категории"))));
				}

				body.AppendChild(new Paragraph(new Run(new Text(""))));
				body.AppendChild(new Paragraph(new Run(new Text(""))));

				// Категория 3
				body.AppendChild(CreateCategoryParagraph("Категория 3: от 800 руб.", category3.Count));
				if (category3.Any())
				{
					body.AppendChild(CreateTable(category3));
				}
				else
				{
					body.AppendChild(new Paragraph(new Run(new Text("Нет услуг в этой категории"))));
				}

				body.AppendChild(new Paragraph(new Run(new Text(""))));
				body.AppendChild(new Paragraph(new Run(new Text(""))));

				// Все услуги
				body.AppendChild(CreateCategoryParagraph("ВСЕ УСЛУГИ", services.Count));
				body.AppendChild(CreateTable(services.OrderBy(s => s.Cost).ToList()));
			}
		}

		private Paragraph CreateCategoryParagraph(string title, int count)
		{
			Paragraph p = new Paragraph();
			Run r = p.AppendChild(new Run());
			r.AppendChild(new Text($"{title} (количество: {count})"));
			r.RunProperties = new RunProperties();
			r.RunProperties.AppendChild(new Bold());
			r.RunProperties.AppendChild(new FontSize() { Val = "28" });
			return p;
		}

		private Table CreateTable(List<Service> services)
		{
			Table table = new Table();

			// Настройка таблицы
			TableProperties tableProperties = new TableProperties();
			TableBorders borders = new TableBorders();

			borders.TopBorder = new TopBorder() { Val = BorderValues.Single, Size = 1 };
			borders.BottomBorder = new BottomBorder() { Val = BorderValues.Single, Size = 1 };
			borders.LeftBorder = new LeftBorder() { Val = BorderValues.Single, Size = 1 };
			borders.RightBorder = new RightBorder() { Val = BorderValues.Single, Size = 1 };
			borders.InsideHorizontalBorder = new InsideHorizontalBorder() { Val = BorderValues.Single, Size = 1 };
			borders.InsideVerticalBorder = new InsideVerticalBorder() { Val = BorderValues.Single, Size = 1 };

			tableProperties.AppendChild(borders);
			table.AppendChild(tableProperties);

			// Заголовки
			TableRow headerRow = new TableRow();

			headerRow.AppendChild(CreateCell("Название", true));
			headerRow.AppendChild(CreateCell("Вид услуги", true));
			headerRow.AppendChild(CreateCell("Id", true));
			headerRow.AppendChild(CreateCell("Стоимость", true));

			table.AppendChild(headerRow);

			// Данные
			foreach (var service in services)
			{
				TableRow dataRow = new TableRow();

				dataRow.AppendChild(CreateCell(service.Name, false));
				dataRow.AppendChild(CreateCell(service.Type, false));
				dataRow.AppendChild(CreateCell(service.Id.ToString(), false));
				dataRow.AppendChild(CreateCell(service.Cost.ToString("F2"), false));

				table.AppendChild(dataRow);
			}

			// Итоговая строка
			TableRow totalRow = new TableRow();

			TableCell totalLabelCell = new TableCell();
			totalLabelCell.AppendChild(new Paragraph(new Run(new Text("ИТОГО:"))));
			totalLabelCell.TableCellProperties = new TableCellProperties();
			totalLabelCell.TableCellProperties.AppendChild(new TableCellWidth() { Width = "0", Type = TableWidthUnitValues.Auto });

			TableCell totalValueCell = new TableCell();
			totalValueCell.AppendChild(new Paragraph(new Run(new Text(services.Sum(s => s.Cost).ToString("F2")))));
			totalValueCell.TableCellProperties = new TableCellProperties();
			totalValueCell.TableCellProperties.AppendChild(new TableCellWidth() { Width = "0", Type = TableWidthUnitValues.Auto });

			totalRow.AppendChild(totalLabelCell);
			totalRow.AppendChild(CreateCell("", false));
			totalRow.AppendChild(CreateCell("", false));
			totalRow.AppendChild(totalValueCell);

			table.AppendChild(totalRow);

			return table;
		}

		private TableCell CreateCell(string text, bool isHeader)
		{
			TableCell cell = new TableCell();
			Paragraph paragraph = new Paragraph();
			Run run = paragraph.AppendChild(new Run());
			run.AppendChild(new Text(text));

			if (isHeader)
			{
				run.RunProperties = new RunProperties();
				run.RunProperties.AppendChild(new Bold());
			}

			cell.AppendChild(paragraph);

			TableCellProperties cellProperties = new TableCellProperties();
			cellProperties.AppendChild(new TableCellWidth() { Width = "0", Type = TableWidthUnitValues.Auto });
			cell.AppendChild(cellProperties);

			return cell;
		}
	}
}