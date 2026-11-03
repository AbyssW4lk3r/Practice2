using System;
using System.Collections.Generic;
using System.Text;
using Pdf2ExcelFilter.Models;

namespace Pdf2ExcelFilter.Services
{
    public interface IPdfExtractionService
    {
        List<PdfDocument> ExtractTextFromPdfs(List<string> filePaths);
        Task<List<PdfDocument>> ExtractTextFromPdfsAsync(List<string> filePaths);
    }
}
