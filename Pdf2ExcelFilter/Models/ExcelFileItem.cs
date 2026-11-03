using System;
using System.Collections.Generic;
using System.Text;

namespace Pdf2ExcelFilter.Models
{
    public class ExcelFileItem
    {
        public string FileName { get; set; }
        public string FullPath { get; set; }
        public string CreationDate { get; set; }
        public string SizeKB { get; set; }
    }
}
