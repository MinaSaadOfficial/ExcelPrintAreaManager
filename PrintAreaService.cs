using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class PrintAreaService
    {
        /// <summary>
        /// Detects if a worksheet is completely blank (no values or formulas).
        /// </summary>
        public bool IsSheetBlank(Excel._Worksheet sheet)
        {
            Excel.Range? lastRowRange = null;
            Excel.Range? cells = null;
            try
            {
                cells = sheet.Cells;
                // Search for any value or formula
                lastRowRange = cells.Find(
                    What: "*",
                    After: Type.Missing,
                    LookIn: Excel.XlFindLookIn.xlFormulas,
                    LookAt: Excel.XlLookAt.xlPart,
                    SearchOrder: Excel.XlSearchOrder.xlByRows,
                    SearchDirection: Excel.XlSearchDirection.xlPrevious,
                    MatchCase: false,
                    MatchByte: Type.Missing,
                    SearchFormat: Type.Missing
                );

                return lastRowRange == null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error checking blank sheet: {ex.Message}");
                return false; // Safely assume not blank if error, so we don't accidentally skip data
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(lastRowRange);
                ExcelInteropHelper.SafeReleaseComObject(cells);
            }
        }

        /// <summary>
        /// Detects the actual used range boundary (last non-empty cell).
        /// Returns 1-based indices for start and end cell.
        /// </summary>
        public bool DetectUsedRange(Excel._Worksheet sheet, string startCol, int startRow, out int lastCol, out int lastRow)
        {
            lastCol = ColumnHelper.ColumnNameToNumber(startCol);
            lastRow = startRow;

            Excel.Range? lastRowRange = null;
            Excel.Range? lastColRange = null;
            Excel.Range? cells = null;
            try
            {
                cells = sheet.Cells;
                
                // Find last row containing actual data or formula
                lastRowRange = cells.Find(
                    What: "*",
                    After: Type.Missing,
                    LookIn: Excel.XlFindLookIn.xlFormulas,
                    LookAt: Excel.XlLookAt.xlPart,
                    SearchOrder: Excel.XlSearchOrder.xlByRows,
                    SearchDirection: Excel.XlSearchDirection.xlPrevious,
                    MatchCase: false,
                    MatchByte: Type.Missing,
                    SearchFormat: Type.Missing
                );

                // Find last column containing actual data or formula
                lastColRange = cells.Find(
                    What: "*",
                    After: Type.Missing,
                    LookIn: Excel.XlFindLookIn.xlFormulas,
                    LookAt: Excel.XlLookAt.xlPart,
                    SearchOrder: Excel.XlSearchOrder.xlByColumns,
                    SearchDirection: Excel.XlSearchDirection.xlPrevious,
                    MatchCase: false,
                    MatchByte: Type.Missing,
                    SearchFormat: Type.Missing
                );

                if (lastRowRange != null)
                {
                    lastRow = Math.Max(startRow, lastRowRange.Row);
                }
                
                if (lastColRange != null)
                {
                    int startColNum = ColumnHelper.ColumnNameToNumber(startCol);
                    lastCol = Math.Max(startColNum, lastColRange.Column);
                }

                return (lastRowRange != null || lastColRange != null);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error detecting used range: {ex.Message}");
                return false;
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(lastRowRange);
                ExcelInteropHelper.SafeReleaseComObject(lastColRange);
                ExcelInteropHelper.SafeReleaseComObject(cells);
            }
        }

        /// <summary>
        /// Calculates the best-fitting paper orientation based on print area dimensions.
        /// Aspect Ratio comparison: Portrait (210/297 = ~0.707) vs Landscape (297/210 = ~1.414).
        /// </summary>
        public Excel.XlPageOrientation CalculateOptimalOrientation(Excel._Worksheet sheet, string rangeAddress, string paperSizeName)
        {
            Excel.Range? range = null;
            try
            {
                range = sheet.Range[rangeAddress];
                double width = (double)range.Width;
                double height = (double)range.Height;

                if (width <= 0 || height <= 0)
                {
                    return Excel.XlPageOrientation.xlPortrait;
                }

                double aspect = width / height;

                // Let's determine the standard target aspect ratio.
                // We'll estimate paper aspect ratio:
                double paperAspect = 1.0;
                switch (paperSizeName.ToUpperInvariant())
                {
                    case "A3":
                        paperAspect = 297.0 / 420.0; // Portrait: 0.707
                        break;
                    case "A5":
                        paperAspect = 148.0 / 210.0; // Portrait: 0.705
                        break;
                    case "LETTER":
                        paperAspect = 8.5 / 11.0; // Portrait: 0.773
                        break;
                    case "LEGAL":
                        paperAspect = 8.5 / 14.0; // Portrait: 0.607
                        break;
                    case "EXECUTIVE":
                        paperAspect = 7.25 / 10.5; // Portrait: 0.69
                        break;
                    case "TABLOID":
                        paperAspect = 11.0 / 17.0; // Portrait: 0.647
                        break;
                    case "A4":
                    default:
                        paperAspect = 210.0 / 297.0; // Portrait: 0.707
                        break;
                }

                double paperAspectPortrait = paperAspect;
                double paperAspectLandscape = 1.0 / paperAspect;

                // How well does it fit? We compare ratios:
                double diffPortrait = Math.Abs(aspect - paperAspectPortrait);
                double diffLandscape = Math.Abs(aspect - paperAspectLandscape);

                if (diffLandscape < diffPortrait)
                {
                    return Excel.XlPageOrientation.xlLandscape;
                }
                else
                {
                    return Excel.XlPageOrientation.xlPortrait;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to calculate optimal orientation: {ex.Message}");
                // Fallback
                return Excel.XlPageOrientation.xlPortrait;
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(range);
            }
        }

        /// <summary>
        /// Converts simple paper size strings to Excel's XlPaperSize enums.
        /// </summary>
        public Excel.XlPaperSize MapPaperSize(string name)
        {
            return name.ToUpperInvariant() switch
            {
                "A3" => Excel.XlPaperSize.xlPaperA3,
                "A4" => Excel.XlPaperSize.xlPaperA4,
                "A5" => Excel.XlPaperSize.xlPaperA5,
                "LETTER" => Excel.XlPaperSize.xlPaperLetter,
                "LEGAL" => Excel.XlPaperSize.xlPaperLegal,
                "EXECUTIVE" => Excel.XlPaperSize.xlPaperExecutive,
                "TABLOID" => Excel.XlPaperSize.xlPaperTabloid,
                "B4" => Excel.XlPaperSize.xlPaperB4,
                "B5" => Excel.XlPaperSize.xlPaperB5,
                _ => Excel.XlPaperSize.xlPaperA4
            };
        }
    }
}
