using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Pdf2ExcelFilter.Models;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument; 

namespace Pdf2ExcelFilter.Services
{
    public class PdfExtractionService : IPdfExtractionService
    {
        public List<PdfDocument> ExtractTextFromPdfs(List<string> filePaths)
        {
            var documents = new List<PdfDocument>();

            foreach (var filePath in filePaths)
            {
                var document = new PdfDocument
                {
                    FileName = Path.GetFileName(filePath),
                    Text = ExtractTextFromPdf(filePath)
                };
                documents.Add(document);
            }

            return documents;
        }

        public async Task<List<PdfDocument>> ExtractTextFromPdfsAsync(List<string> filePaths)
        {
            return await Task.Run(() => ExtractTextFromPdfs(filePaths));
        }

        private string ExtractTextFromPdf(string filePath)
        {
            var textParts = new List<string>();

            try
            {
                using (var pdfDocument = PdfPigDocument.Open(filePath))
                {
                    for (int i = 0; i < pdfDocument.NumberOfPages; i++)
                    {
                        try
                        {
                            var page = pdfDocument.GetPage(i + 1);
                            var pageText = page.Text;

                            if (!string.IsNullOrWhiteSpace(pageText))
                            {
                                textParts.Add($"[PAGE_{i + 1}]\n{pageText}");
                            }
                            else
                            {
                                textParts.Add($"[PAGE_{i + 1}]\n[Пустая страница]");
                            }
                        }
                        catch (Exception ex)
                        {
                            textParts.Add($"[PAGE_{i + 1}]\n[Ошибка: {ex.Message}]");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                textParts.Add($"[Ошибка открытия PDF]\n{ex.Message}");
            }

            return string.Join("\n", textParts);
        }
    }
}