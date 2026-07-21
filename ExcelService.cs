using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class ExcelService
    {
        private Excel.Application? _excelApp;
        private readonly PrintAreaService _printAreaService;

        // original Excel application settings
        private bool _originalScreenUpdating;
        private bool _originalDisplayAlerts;
        private bool _originalEnableEvents;
        private Excel.XlCalculation _originalCalculation;
        private bool _originalAskToUpdateLinks;

        public ExcelService(PrintAreaService printAreaService)
        {
            _printAreaService = printAreaService;
        }

        /// <summary>
        /// Initializes the Excel background application instance and stores its original state.
        /// </summary>
        public void StartExcel()
        {
            if (_excelApp != null) return;

            try
            {
                _excelApp = new Excel.Application();
                
                // Store original application state
                _originalScreenUpdating = _excelApp.ScreenUpdating;
                _originalDisplayAlerts = _excelApp.DisplayAlerts;
                _originalEnableEvents = _excelApp.EnableEvents;
                _originalCalculation = _excelApp.Calculation;
                _originalAskToUpdateLinks = _excelApp.AskToUpdateLinks;

                // Set optimized state for batch processing
                _excelApp.ScreenUpdating = false;
                _excelApp.DisplayAlerts = false;
                _excelApp.EnableEvents = false;
                _excelApp.Calculation = Excel.XlCalculation.xlCalculationManual;
                _excelApp.AskToUpdateLinks = false;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Could not start Excel. Ensure Microsoft Excel is installed correctly. Error: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Restores original Excel state and terminates the application instance.
        /// </summary>
        public void StopExcel()
        {
            if (_excelApp == null) return;

            try
            {
                // Restore settings safely
                _excelApp.ScreenUpdating = _originalScreenUpdating;
                _excelApp.DisplayAlerts = _originalDisplayAlerts;
                _excelApp.EnableEvents = _originalEnableEvents;
                _excelApp.Calculation = _originalCalculation;
                _excelApp.AskToUpdateLinks = _originalAskToUpdateLinks;
            }
            catch
            {
                // Suppress errors during restoration if Excel is already closed
            }

            try
            {
                _excelApp.Quit();
            }
            catch
            {
                // Suppress quit errors
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(_excelApp);
                _excelApp = null;
                ExcelInteropHelper.ForceGarbageCollection();
            }
        }

        /// <summary>
        /// Processes a single Excel workbook, modifying Print Setup parameters on each eligible worksheet.
        /// </summary>
        public void ProcessWorkbook(
            string filePath,
            string rootFolder,
            PrintSettings settings,
            FileProcessingResult fileResult,
            List<ErrorLogEntry> errorLog,
            Action<string, int, int> onWorksheetProgress)
        {
            if (_excelApp == null)
            {
                throw new InvalidOperationException("Excel application is not initialized.");
            }

            // 1. File Safety Checks
            if (!File.Exists(filePath))
            {
                fileResult.Status = "Failed";
                fileResult.Details = "File does not exist.";
                return;
            }

            var fileInfo = new FileInfo(filePath);
            if (fileInfo.IsReadOnly)
            {
                fileResult.Status = "Failed";
                fileResult.Details = "File is read-only.";
                return;
            }

            if (IsFileLocked(fileInfo))
            {
                fileResult.Status = "Failed";
                fileResult.Details = "File is currently in use or locked by another process.";
                return;
            }

            // 2. Backup management
            if (settings.CreateBackup && !settings.PreviewOnly)
            {
                try
                {
                    CreateBackup(filePath, rootFolder);
                }
                catch (Exception ex)
                {
                    fileResult.Status = "Failed";
                    fileResult.Details = $"Failed to create backup: {ex.Message}";
                    return;
                }
            }

            Excel.Workbooks? workbooks = null;
            Excel._Workbook? workbook = null;
            Excel.Sheets? sheets = null;

            try
            {
                workbooks = _excelApp.Workbooks;
                workbook = workbooks.Open(
                    Filename: filePath,
                    UpdateLinks: 0,
                    ReadOnly: settings.PreviewOnly,
                    Format: Type.Missing,
                    Password: Type.Missing,
                    WriteResPassword: Type.Missing,
                    IgnoreReadOnlyRecommended: true
                );

                sheets = workbook.Worksheets;
                int totalSheets = sheets.Count;
                fileResult.TotalWorksheets = totalSheets;
                fileResult.ProcessedWorksheets = 0;
                fileResult.SkippedWorksheets = 0;

                List<string> processedDetails = new List<string>();

                for (int i = 1; i <= totalSheets; i++)
                {
                    Excel._Worksheet? sheet = null;
                    Excel.PageSetup? pageSetup = null;

                    try
                    {
                        sheet = (Excel._Worksheet)sheets[i];
                        string sheetName = sheet.Name;
                        onWorksheetProgress?.Invoke(sheetName, i, totalSheets);

                        // 3. Skip Blank sheets checks
                        bool isBlank = _printAreaService.IsSheetBlank(sheet);
                        if (isBlank && settings.SkipBlankSheets)
                        {
                            fileResult.SkippedWorksheets++;
                            processedDetails.Add($"{sheetName}: Skipped (Blank)");
                            continue;
                        }

                        // 4. Determine Print Area Range
                        string printAreaRange = string.Empty;
                        if (settings.PrintAreaMode == PrintAreaMode.ManualRange)
                        {
                            printAreaRange = $"{settings.StartColumn}{settings.StartRow}:{settings.EndColumn}{settings.EndRow}";
                        }
                        else
                        {
                            // Auto detect used range
                            string startCol = settings.StartFromA1 ? "A" : settings.StartColumn;
                            int startRow = settings.StartFromA1 ? 1 : settings.StartRow;

                            bool detected = _printAreaService.DetectUsedRange(sheet, startCol, startRow, out int lastColNum, out int lastRowNum);
                            
                            if (!detected)
                            {
                                fileResult.SkippedWorksheets++;
                                processedDetails.Add($"{sheetName}: Skipped (No Data)");
                                continue;
                            }

                            string lastColName = ColumnHelper.ColumnNumberToName(lastColNum);
                            printAreaRange = $"{startCol}{startRow}:{lastColName}{lastRowNum}";
                        }

                        // 5. Determine Orientation
                        Excel.XlPageOrientation orientationToApply;
                        if (settings.Orientation == PrintOrientationMode.Automatic)
                        {
                            orientationToApply = _printAreaService.CalculateOptimalOrientation(sheet, printAreaRange, settings.PaperSize);
                        }
                        else if (settings.Orientation == PrintOrientationMode.Portrait)
                        {
                            orientationToApply = Excel.XlPageOrientation.xlPortrait;
                        }
                        else
                        {
                            orientationToApply = Excel.XlPageOrientation.xlLandscape;
                        }

                        string orientLabel = orientationToApply == Excel.XlPageOrientation.xlLandscape ? "Landscape" : "Portrait";
                        processedDetails.Add($"{sheetName}: {printAreaRange} ({orientLabel}, {settings.PaperSize})");

                        // 6. Page setup assignment
                        if (!settings.PreviewOnly)
                        {
                            pageSetup = sheet.PageSetup;
                            
                            // Map Paper Size
                            try
                            {
                                pageSetup.PaperSize = _printAreaService.MapPaperSize(settings.PaperSize);
                            }
                            catch (Exception ex)
                            {
                                LogException(errorLog, filePath, sheetName, "Setting Paper Size", ex);
                            }

                            // Apply Print Area & Orientation
                            pageSetup.PrintArea = printAreaRange;
                            pageSetup.Orientation = orientationToApply;

                            // Apply Margins (in inches convert to points)
                            pageSetup.LeftMargin = _excelApp.InchesToPoints(settings.LeftMargin);
                            pageSetup.RightMargin = _excelApp.InchesToPoints(settings.RightMargin);
                            pageSetup.TopMargin = _excelApp.InchesToPoints(settings.TopMargin);
                            pageSetup.BottomMargin = _excelApp.InchesToPoints(settings.BottomMargin);
                            pageSetup.HeaderMargin = _excelApp.InchesToPoints(settings.HeaderMargin);
                            pageSetup.FooterMargin = _excelApp.InchesToPoints(settings.FooterMargin);

                            // Layout Configuration
                            pageSetup.Zoom = false; // Zoom MUST be false to use FitToPages properties
                            pageSetup.FitToPagesWide = settings.FitToPagesWide;
                            pageSetup.FitToPagesTall = settings.FitToPagesTall;
                            
                            pageSetup.CenterHorizontally = settings.CenterHorizontally;
                            pageSetup.CenterVertically = settings.CenterVertically;

                            pageSetup.PrintGridlines = settings.PrintGridlines;
                            pageSetup.PrintHeadings = settings.PrintHeadings;
                        }

                        fileResult.ProcessedWorksheets++;
                    }
                    catch (Exception ex)
                    {
                        LogException(errorLog, filePath, sheet?.Name ?? $"Sheet #{i}", "Processing Sheet Setup", ex);
                        fileResult.SkippedWorksheets++; // Or count as error, we increment skips so it bypasses gracefully
                    }
                    finally
                    {
                        ExcelInteropHelper.SafeReleaseComObject(pageSetup);
                        ExcelInteropHelper.SafeReleaseComObject(sheet);
                    }
                }

                // 7. Save and Close Workbooks
                if (!settings.PreviewOnly)
                {
                    workbook.Save();
                }

                fileResult.Status = "Completed";
                fileResult.Details = string.Join("; ", processedDetails);
                fileResult.ProcessedTime = DateTime.Now;
            }
            catch (Exception ex)
            {
                fileResult.Status = "Failed";
                fileResult.Details = $"Workbook Error: {ex.Message}";
                LogException(errorLog, filePath, "", "Opening or Saving Workbook", ex);
            }
            finally
            {
                if (workbook != null)
                {
                    try
                    {
                        workbook.Close(SaveChanges: false);
                    }
                    catch
                    {
                        // Ignore close error
                    }
                }

                ExcelInteropHelper.SafeReleaseComObject(sheets);
                ExcelInteropHelper.SafeReleaseComObject(workbook);
                ExcelInteropHelper.SafeReleaseComObject(workbooks);
            }
        }

        private bool IsFileLocked(FileInfo file)
        {
            FileStream? stream = null;
            try
            {
                stream = file.Open(FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            }
            catch (IOException)
            {
                return true;
            }
            finally
            {
                stream?.Close();
            }
            return false;
        }

        private void CreateBackup(string sourceFilePath, string rootFolder)
        {
            string fileName = Path.GetFileName(sourceFilePath);
            string relativePath = Path.GetRelativePath(rootFolder, sourceFilePath);
            
            // Backup root directory is Parent_Backup
            string backupRoot = rootFolder + "_Backup";
            string backupPath = Path.Combine(backupRoot, relativePath);

            string? backupDir = Path.GetDirectoryName(backupPath);
            if (backupDir != null && !Directory.Exists(backupDir))
            {
                Directory.CreateDirectory(backupDir);
            }

            File.Copy(sourceFilePath, backupPath, overwrite: true);
        }

        private void LogException(List<ErrorLogEntry> errorLog, string filePath, string worksheetName, string operation, Exception ex)
        {
            lock (errorLog)
            {
                errorLog.Add(new ErrorLogEntry
                {
                    Timestamp = DateTime.Now,
                    FileName = Path.GetFileName(filePath),
                    FullPath = filePath,
                    Worksheet = worksheetName,
                    Operation = operation,
                    ErrorMessage = ex.Message
                });
            }
        }
    }
}
