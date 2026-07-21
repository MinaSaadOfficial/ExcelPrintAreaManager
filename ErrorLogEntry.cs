using System;

namespace ExcelPrintAreaManager.Models
{
    public class ErrorLogEntry
    {
        public DateTime Timestamp { get; set; } = DateTime.Now;
        public string FileName { get; set; } = string.Empty;
        public string FullPath { get; set; } = string.Empty;
        public string Worksheet { get; set; } = string.Empty;
        public string Operation { get; set; } = string.Empty;
        public string ErrorMessage { get; set; } = string.Empty;
    }
}
