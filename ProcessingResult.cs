using System;

namespace ExcelPrintAreaManager.Models
{
    public class ProcessingResult
    {
        public int TotalFiles { get; set; }
        public int SuccessfullyProcessed { get; set; }
        public int Failed { get; set; }
        public int Skipped { get; set; }
        public int WorksheetsProcessed { get; set; }
        public int BlankSheetsSkipped { get; set; }
        public TimeSpan ElapsedTime { get; set; }
    }
}
