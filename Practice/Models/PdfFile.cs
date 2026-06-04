using System;
using System.Collections.Generic;
using System.Text;

namespace Practice.Models
{
    public class PdfFile
    {
        public string FilePath { get; set; }
        public string FileName => System.IO.Path.GetFileName(FilePath);
        public bool IsSelected { get; set; }
    }
}
