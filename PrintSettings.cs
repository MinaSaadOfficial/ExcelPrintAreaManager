using System;

namespace ExcelPrintAreaManager.Models
{
    public enum PrintAreaMode
    {
        ManualRange,
        AutoDetectUsedRange
    }

    public enum PrintOrientationMode
    {
        Automatic,
        Portrait,
        Landscape
    }

    public class PrintSettings
    {
        public string LastFolder { get; set; } = string.Empty;
        public PrintAreaMode PrintAreaMode { get; set; } = PrintAreaMode.AutoDetectUsedRange;
        public bool StartFromA1 { get; set; } = true;
        public string StartColumn { get; set; } = "A";
        public int StartRow { get; set; } = 1;
        public string EndColumn { get; set; } = "CU";
        public int EndRow { get; set; } = 49;
        public bool SkipBlankSheets { get; set; } = true;
        public string PaperSize { get; set; } = "A4"; // A3, A4, Letter, etc.
        public PrintOrientationMode Orientation { get; set; } = PrintOrientationMode.Automatic;
        
        // Advanced Page Setup
        public bool CenterHorizontally { get; set; } = true;
        public bool CenterVertically { get; set; } = true;
        public bool PrintGridlines { get; set; } = false;
        public bool PrintHeadings { get; set; } = false;
        public int FitToPagesWide { get; set; } = 1;
        public int FitToPagesTall { get; set; } = 1;

        // Custom Margins (in inches)
        public double LeftMargin { get; set; } = 0.25;
        public double RightMargin { get; set; } = 0.25;
        public double TopMargin { get; set; } = 0.25;
        public double BottomMargin { get; set; } = 0.25;
        public double HeaderMargin { get; set; } = 0.15;
        public double FooterMargin { get; set; } = 0.15;

        // Flags
        public bool CreateBackup { get; set; } = false;
        public bool PreviewOnly { get; set; } = false;
    }
}
