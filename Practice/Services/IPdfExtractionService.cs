using System;
using System.Collections.Generic;
using System.Text;
using Practice.Models;

namespace Practice.Services
{
    public interface IPdfExtractionService
    {
        List<PdfDocument> ExtractTextFromPdfs(List<string> filePaths);
        Task<List<PdfDocument>> ExtractTextFromPdfsAsync(List<string> filePaths);
    }
}
