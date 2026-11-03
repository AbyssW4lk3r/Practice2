using System.Collections.Generic;
using Pdf2ExcelFilter.Models;

namespace Pdf2ExcelFilter.Services
{
    public interface IExcelExportService
    {
        void ExportToExcel(List<PdfDocument> documents, string outputPath);
        void ExportToMultipleExcel(List<PdfDocument> documents, string outputDirectory);
        Task ExportToExcelAsync(List<PdfDocument> documents, string outputPath);
    }
}