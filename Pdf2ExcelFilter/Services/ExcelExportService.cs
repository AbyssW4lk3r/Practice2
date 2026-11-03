using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using OfficeOpenXml;
using ClosedXML.Excel;
using Pdf2ExcelFilter.Models;
using System.Drawing;

namespace Pdf2ExcelFilter.Services
{
    public class ExcelExportService
    {
        public ExcelExportService()
        {
            ExcelPackage.License.SetNonCommercialOrganization("Practice");
        }

        public void ExportToExcel(List<PdfDocument> documents, string outputPath)
        {
            using (var package = new ExcelPackage())
            {
                foreach (var document in documents)
                {
                    var sheetName = GetValidSheetName(document.FileName);
                    var worksheet = package.Workbook.Worksheets.Add(sheetName);
                    FormatWorksheet(worksheet);
                    WriteDocumentContent(worksheet, document);
                }

                if (package.Workbook.Worksheets.Count == 0)
                {
                    package.Workbook.Worksheets.Add("Empty");
                }

                package.SaveAs(new FileInfo(outputPath));
            }
        }

        public async Task ExportToExcelAsync(List<PdfDocument> documents, string outputPath)
        {
            await Task.Run(() => ExportToExcel(documents, outputPath));
        }

        public void ExportToMultipleExcel(List<PdfDocument> documents, string outputDirectory)
        {
            foreach (var document in documents)
            {
                var documentsList = new List<PdfDocument> { document };
                var outputPath = Path.Combine(outputDirectory,
                    $"{Path.GetFileNameWithoutExtension(document.FileName)}.xlsx");
                ExportToExcel(documentsList, outputPath);
            }
        }

        private string GetValidSheetName(string fileName)
        {
            var name = Path.GetFileNameWithoutExtension(fileName);
            var invalidChars = new char[] { '\\', '/', '*', '?', ':', '[', ']' };
            foreach (var c in invalidChars)
            {
                name = name.Replace(c.ToString(), "_");
            }
            return name.Length > 31 ? name.Substring(0, 31) : name;
        }

        private void FormatWorksheet(ExcelWorksheet worksheet)
        {
            // Настройка ширины колонок
            worksheet.Column(1).Width = 10;   // № строки
            worksheet.Column(2).Width = 10;   // Страница
            worksheet.Column(3).Width = 30;   // Документ
            worksheet.Column(4).Width = 100;  // Текст

            // Заголовки
            worksheet.Cells[1, 1].Value = "№ строки";
            worksheet.Cells[1, 2].Value = "Страница";
            worksheet.Cells[1, 3].Value = "Документ";
            worksheet.Cells[1, 4].Value = "Текст";

            // Стиль заголовков
            using (var headerRange = worksheet.Cells[1, 1, 1, 4])
            {
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Font.Size = 11;
                headerRange.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                headerRange.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(42, 157, 143));
                headerRange.Style.Font.Color.SetColor(Color.White);
                headerRange.Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
                headerRange.Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Center;
                worksheet.Row(1).Height = 25;
            }

            worksheet.View.FreezePanes(2, 1);
        }

        private void WriteDocumentContent(ExcelWorksheet worksheet, PdfDocument document)
        {
            var pages = document.Text.Split(new[] { "[PAGE_" }, StringSplitOptions.RemoveEmptyEntries);
            var row = 2;
            var lineNumber = 1;

            foreach (var page in pages)
            {
                if (string.IsNullOrWhiteSpace(page)) continue;

                var pageMatch = Regex.Match(page, @"^(\d+)\]\n");
                var pageNumber = pageMatch.Success ? pageMatch.Groups[1].Value : "?";
                var content = pageMatch.Success ? page.Substring(pageMatch.Length) : page;

                var lines = content.Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);

                foreach (var line in lines)
                {
                    var cleanLine = line.Trim();
                    if (string.IsNullOrEmpty(cleanLine)) continue;

                    worksheet.Cells[row, 1].Value = lineNumber;
                    worksheet.Cells[row, 2].Value = pageNumber;
                    worksheet.Cells[row, 3].Value = document.FileName;
                    worksheet.Cells[row, 4].Value = cleanLine;

                    ApplyCellStyle(worksheet, row);
                    worksheet.Row(row).Height = Math.Max(20, (cleanLine.Length / 80 + 1) * 20);

                    lineNumber++;
                    row++;
                }
            }

            ApplyBorderStyle(worksheet, row);
        }

        private void ApplyCellStyle(ExcelWorksheet worksheet, int row)
        {
            for (int col = 1; col <= 4; col++)
            {
                worksheet.Cells[row, col].Style.VerticalAlignment = OfficeOpenXml.Style.ExcelVerticalAlignment.Top;
                worksheet.Cells[row, 4].Style.WrapText = true;
                worksheet.Cells[row, col].Style.Font.Size = col == 4 ? 11 : 10;
            }
            worksheet.Cells[row, 1].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet.Cells[row, 2].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
            worksheet.Cells[row, 3].Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center;
        }

        private void ApplyBorderStyle(ExcelWorksheet worksheet, int lastRow)
        {
            using (var dataRange = worksheet.Cells[2, 1, lastRow - 1, 4])
            {
                dataRange.Style.Border.BorderAround(OfficeOpenXml.Style.ExcelBorderStyle.Thin);
                dataRange.Style.Border.Bottom.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                dataRange.Style.Border.Top.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                dataRange.Style.Border.Left.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
                dataRange.Style.Border.Right.Style = OfficeOpenXml.Style.ExcelBorderStyle.Thin;
            }
        }
    }
}