using System;

namespace ExcelPrintAreaManager.Models
{
    public class FileProcessingResult
    {
        public int Index { get; set; }
        public string FileName { get; set; } = string.Empty;
        public string FullPath { get; set; } = string.Empty;
        public string Status { get; set; } = "Pending"; // Pending, Processing, Completed, Skipped, Failed, Cancelled
        public int TotalWorksheets { get; set; }
        public int ProcessedWorksheets { get; set; }
        public int SkippedWorksheets { get; set; }
        public string Details { get; set; } = "Pending";
        public DateTime? ProcessedTime { get; set; }
    }
}
