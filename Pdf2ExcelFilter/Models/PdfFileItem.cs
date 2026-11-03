using System;
using System.Collections.Generic;
using System.Text;

namespace Pdf2ExcelFilter.Models
{
    public class PdfFileItem
    {
        public string FileName { get; set; }
        public string FullPath { get; set; }
        public string Status { get; set; } = "Ожидает";

        private bool _isSelected;
        public bool IsSelected
        {
            get => _isSelected;
            set
            {
                _isSelected = value;

            }
        }
    }
}
