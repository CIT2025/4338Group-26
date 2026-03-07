using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Win32;

namespace Group4338
{
    public class WordHelper
    {
        public void ExportToWord(List<Order> orders)
        {
            if (orders == null || orders.Count == 0)
            {
                MessageBox.Show("Нет данных для экспорта!");
                return;
            }

            var saveDialog = new SaveFileDialog
            {
                Filter = "Word Document|*.docx",
                FileName = "export_variant3.docx"
            };

            if (saveDialog.ShowDialog() != true)
                return;

            try
            {
                using (WordprocessingDocument wordDocument = WordprocessingDocument.Create(saveDialog.FileName, WordprocessingDocumentType.Document))
                {
                    MainDocumentPart mainPart = wordDocument.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    Body body = mainPart.Document.AppendChild(new Body());

                    // Группировка по дате создания заказа (Вариант 3)
                    var grouped = orders.GroupBy(o => o.DateCreated).OrderBy(g => g.Key);

                    bool firstGroup = true;
                    foreach (var group in grouped)
                    {
                        // Добавляем разрыв страницы (кроме первой группы)
                        if (!firstGroup)
                        {
                            body.AppendChild(new Paragraph(
                                new Run(new Break { Type = BreakValues.Page })
                            ));
                        }
                        firstGroup = false;

                        // Заголовок с датой
                        Paragraph headingPara = new Paragraph(
                            new Run(
                                new Text($"Дата заказа: {group.Key}")
                            )
                        );
                        // Исправлено: используем ParagraphProperties для стиля
                        ParagraphProperties paraProps = new ParagraphProperties();
                        paraProps.AppendChild(new ParagraphStyleId { Val = "Heading1" });
                        headingPara.InsertAt(paraProps, 0);
                        body.AppendChild(headingPara);

                        // Создаем таблицу
                        Table table = CreateTable();
                        body.AppendChild(table);

                        // Добавляем данные
                        foreach (var order in group)
                        {
                            TableRow row = new TableRow();

                            row.AppendChild(CreateTableCell(order.Id.ToString()));
                            row.AppendChild(CreateTableCell(order.OrderCode));
                            row.AppendChild(CreateTableCell(order.ClientId.ToString()));
                            row.AppendChild(CreateTableCell(order.Services));

                            table.AppendChild(row);
                        }
                    }

                    mainPart.Document.Save();
                }

                MessageBox.Show("Экспорт в Word выполнен успешно!");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при экспорте в Word: {ex.Message}");
            }
        }

        private Table CreateTable()
        {
            Table table = new Table();

            TableProperties tblProps = new TableProperties(
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 4 },
                    new BottomBorder { Val = BorderValues.Single, Size = 4 },
                    new LeftBorder { Val = BorderValues.Single, Size = 4 },
                    new RightBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 }
                )
            );
            table.AppendChild(tblProps);

            // Заголовки таблицы
            TableRow headerRow = new TableRow();
            headerRow.AppendChild(CreateHeaderCell("Id"));
            headerRow.AppendChild(CreateHeaderCell("Код заказа"));
            headerRow.AppendChild(CreateHeaderCell("Код клиента"));
            headerRow.AppendChild(CreateHeaderCell("Услуги"));

            table.AppendChild(headerRow);

            return table;
        }

        private TableCell CreateTableCell(string text)
        {
            return new TableCell(
                new Paragraph(
                    new Run(
                        new Text(text)
                    )
                )
            );
        }

        private TableCell CreateHeaderCell(string text)
        {
            // Исправлено: используем правильный способ добавления затенения
            TableCell cell = new TableCell(
                new Paragraph(
                    new Run(
                        new Text(text)
                    )
                )
            );

            // Добавляем затенение через TableCellProperties
            TableCellProperties cellProps = new TableCellProperties();
            Shading shading = new Shading { Fill = "D3D3D3", Val = ShadingPatternValues.Clear };
            cellProps.AppendChild(shading);
            cell.InsertAt(cellProps, 0);

            return cell;
        }
    }
}