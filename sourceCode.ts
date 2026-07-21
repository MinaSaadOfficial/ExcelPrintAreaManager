export interface CodeFile {
  path: string;
  category: 'Project' | 'Models' | 'Services' | 'ViewModels' | 'Views' | 'Helpers' | 'Documentation';
  language: 'xml' | 'csharp' | 'markdown' | 'json';
  content: string;
}

export const sourceCodeFiles: CodeFile[] = [
  {
    path: "ExcelPrintAreaManager.csproj",
    category: "Project",
    language: "xml",
    content: `<Project Sdk="Microsoft.NET.Sdk">

  <PropertyGroup>
    <OutputType>WinExe</OutputType>
    <TargetFramework>net8.0-windows</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <UseWpf>true</UseWpf>
    <ApplicationIcon></ApplicationIcon>
    <AssemblyName>ExcelPrintAreaManager</AssemblyName>
    <RootNamespace>ExcelPrintAreaManager</RootNamespace>
    <Platforms>AnyCPU;x64</Platforms>
    <TargetPlatformIdentifier>Windows</TargetPlatformIdentifier>
    <TargetPlatformVersion>10.0.17763.0</TargetPlatformVersion>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="Microsoft.Office.Interop.Excel" Version="15.0.4795.1001" />
  </ItemGroup>

  <ItemGroup>
    <None Update="Settings.json">
      <CopyToOutputDirectory>PreserveNewest</CopyToOutputDirectory>
    </None>
  </ItemGroup>

</Project>`
  },
  {
    path: "App.xaml",
    category: "Project",
    language: "xml",
    content: `<Application x:Class="ExcelPrintAreaManager.App"
             xmlns="http://schemas.microsoft.com/winfx/2000/xaml/presentation"
             xmlns:x="http://schemas.microsoft.com/winfx/2000/xaml"
             xmlns:local="clr-namespace:ExcelPrintAreaManager"
             StartupUri="Views/MainWindow.xaml">
    <Application.Resources>
         <!-- Global resources can be placed here -->
    </Application.Resources>
</Application>`
  },
  {
    path: "App.xaml.cs",
    category: "Project",
    language: "csharp",
    content: `using System;
using System.Windows;

namespace ExcelPrintAreaManager
{
    /// <summary>
    /// Interaction logic for App.xaml
    /// </summary>
    public partial class App : Application
    {
    }
}`
  },
  {
    path: "Models/PrintSettings.cs",
    category: "Models",
    language: "csharp",
    content: `using System;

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
}`
  },
  {
    path: "Models/FileProcessingResult.cs",
    category: "Models",
    language: "csharp",
    content: `using System;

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
}`
  },
  {
    path: "Models/ProcessingResult.cs",
    category: "Models",
    language: "csharp",
    content: `using System;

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
}`
  },
  {
    path: "Models/ErrorLogEntry.cs",
    category: "Models",
    language: "csharp",
    content: `using System;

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
}`
  },
  {
    path: "Helpers/ColumnHelper.cs",
    category: "Helpers",
    language: "csharp",
    content: `using System;
using System.Text.RegularExpressions;

namespace ExcelPrintAreaManager.Helpers
{
    public static class ColumnHelper
    {
        private static readonly Regex ColumnRegex = new Regex(@"^[a-zA-Z]{1,3}$", RegexOptions.Compiled);

        public static bool IsValidColumn(string col)
        {
            if (string.IsNullOrWhiteSpace(col)) return false;
            if (!ColumnRegex.IsMatch(col)) return false;
            
            // Excel limit: 16384 columns (up to "XFD")
            int colNum = ColumnNameToNumber(col);
            return colNum >= 1 && colNum <= 16384;
        }

        public static int ColumnNameToNumber(string columnName)
        {
            if (string.IsNullOrEmpty(columnName)) return 0;
            columnName = columnName.ToUpperInvariant();
            
            int sum = 0;
            foreach (char c in columnName)
            {
                sum *= 26;
                sum += (c - 'A' + 1);
            }
            return sum;
        }

        public static string ColumnNumberToName(int columnNumber)
        {
            if (columnNumber <= 0) return string.Empty;
            
            string columnName = string.Empty;
            while (columnNumber > 0)
            {
                int modulo = (columnNumber - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                columnNumber = (columnNumber - modulo) / 26;
            }
            return columnName;
        }

        public static bool IsValidRange(string startCol, int startRow, string endCol, int endRow, out string error)
        {
            error = string.Empty;

            if (!IsValidColumn(startCol))
            {
                error = $"Start Column '{startCol}' is invalid.";
                return false;
            }

            if (!IsValidColumn(endCol))
            {
                error = $"End Column '{endCol}' is invalid.";
                return false;
            }

            if (startRow <= 0)
            {
                error = $"Start Row must be greater than 0. Got: {startRow}";
                return false;
            }

            if (endRow <= 0)
            {
                error = $"End Row must be greater than 0. Got: {endRow}";
                return false;
            }

            int startColNum = ColumnNameToNumber(startCol);
            int endColNum = ColumnNameToNumber(endCol);

            if (startColNum > endColNum)
            {
                error = $"Start Column ({startCol}) cannot be after End Column ({endCol}).";
                return false;
            }

            if (startRow > endRow)
            {
                error = $"Start Row ({startRow}) cannot be after End Row ({endRow}).";
                return false;
            }

            return true;
        }
    }
}`
  },
  {
    path: "Helpers/ExcelInteropHelper.cs",
    category: "Helpers",
    language: "csharp",
    content: `using System;
using System.Runtime.InteropServices;

namespace ExcelPrintAreaManager.Helpers
{
    public static class ExcelInteropHelper
    {
        public static void SafeReleaseComObject(object? obj)
        {
            if (obj == null) return;
            try
            {
                if (Marshal.IsComObject(obj))
                {
                    Marshal.ReleaseComObject(obj);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed to release COM: {ex.Message}");
            }
            finally
            {
                obj = null;
            }
        }

        public static void ForceGarbageCollection()
        {
            try
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Error running GC: {ex.Message}");
            }
        }
    }
}`
  },
  {
    path: "Helpers/TimeEstimator.cs",
    category: "Helpers",
    language: "csharp",
    content: `using System;

namespace ExcelPrintAreaManager.Helpers
{
    public class TimeEstimator
    {
        private readonly DateTime _startTime;

        public TimeEstimator()
        {
            _startTime = DateTime.UtcNow;
        }

        public void Calculate(int processed, int total, out TimeSpan elapsed, out string etaString, out double speedFilesPerMin)
        {
            DateTime now = DateTime.UtcNow;
            elapsed = now - _startTime;

            if (processed <= 0)
            {
                etaString = "Calculating...";
                speedFilesPerMin = 0;
                return;
            }

            double totalSeconds = elapsed.TotalSeconds;
            speedFilesPerMin = (processed / totalSeconds) * 60.0;

            if (processed >= total)
            {
                etaString = "00:00:00";
                return;
            }

            double secondsPerFile = totalSeconds / processed;
            int remainingFiles = total - processed;
            double remainingSeconds = remainingFiles * secondsPerFile;

            if (double.IsNaN(remainingSeconds) || double.IsInfinity(remainingSeconds))
            {
                etaString = "Calculating...";
            }
            else
            {
                TimeSpan remainingTime = TimeSpan.FromSeconds(remainingSeconds);
                etaString = string.Format("{0:00}:{1:00}:{2:00}",
                    (int)remainingTime.TotalHours,
                    remainingTime.Minutes,
                    remainingTime.Seconds);
            }
        }
    }
}`
  },
  {
    path: "Helpers/MvvmHelpers.cs",
    category: "Helpers",
    language: "csharp",
    content: `using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows.Input;

namespace ExcelPrintAreaManager.ViewModels
{
    public class ViewModelBase : INotifyPropertyChanged
    {
        public event PropertyChangedEventHandler? PropertyChanged;

        protected void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        protected bool SetProperty<T>(ref T field, T value, [CallerMemberName] string? propertyName = null)
        {
            if (EqualityComparer<T>.Default.Equals(field, value)) return false;
            field = value;
            OnPropertyChanged(propertyName);
            return true;
        }
    }
}

namespace ExcelPrintAreaManager.Helpers
{
    public class RelayCommand : ICommand
    {
        private readonly Action _execute;
        private readonly Func<bool>? _canExecute;

        public RelayCommand(Action execute, Func<bool>? canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute;
        }

        public bool CanExecute(object? parameter) => _canExecute == null || _canExecute();

        public void Execute(object? parameter) => _execute();

        public event EventHandler? CanExecuteChanged
        {
            add => CommandManager.RequerySuggested += value;
            remove => CommandManager.RequerySuggested -= value;
        }
    }

    public class RelayCommand<T> : ICommand
    {
        private readonly Action<T> _execute;
        private readonly Func<T, bool>? _canExecute;

        public RelayCommand(Action<T> execute, Func<T, bool>? canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute;
        }

        public bool CanExecute(object? parameter)
        {
            if (_canExecute == null) return true;
            if (parameter == null) return false;
            return _canExecute((T)parameter);
        }

        public void Execute(object? parameter)
        {
            if (parameter != null)
            {
                _execute((T)parameter);
            }
        }

        public event EventHandler? CanExecuteChanged
        {
            add => CommandManager.RequerySuggested += value;
            remove => CommandManager.RequerySuggested -= value;
        }
    }
}`
  },
  {
    path: "Services/SettingsService.cs",
    category: "Services",
    language: "csharp",
    content: `using System;
using System.IO;
using System.Text.Json;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class SettingsService
    {
        private readonly string _settingsFolder;
        private readonly string _settingsFilePath;

        public SettingsService()
        {
            _settingsFolder = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "ExcelPrintAreaManager"
            );
            _settingsFilePath = Path.Combine(_settingsFolder, "settings.json");
        }

        public PrintSettings LoadSettings()
        {
            try
            {
                if (File.Exists(_settingsFilePath))
                {
                    string json = File.ReadAllText(_settingsFilePath);
                    var settings = JsonSerializer.Deserialize<PrintSettings>(json);
                    if (settings != null) return settings;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed load settings: {ex.Message}");
            }
            return new PrintSettings();
        }

        public void SaveSettings(PrintSettings settings)
        {
            try
            {
                if (!Directory.Exists(_settingsFolder))
                {
                    Directory.CreateDirectory(_settingsFolder);
                }
                string json = JsonSerializer.Serialize(settings, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(_settingsFilePath, json);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Failed save settings: {ex.Message}");
            }
        }
    }
}`
  },
  {
    path: "Services/FileScannerService.cs",
    category: "Services",
    language: "csharp",
    content: `using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ExcelPrintAreaManager.Services
{
    public class ScanSummary
    {
        public List<string> FilePaths { get; set; } = new List<string>();
        public int TotalFiles => FilePaths.Count;
        public int SubfoldersCount { get; set; }
        public int IgnoredFilesCount { get; set; }
    }

    public class FileScannerService
    {
        private static readonly string[] SupportedExtensions = { ".xlsx", ".xlsm", ".xls" };

        public ScanSummary ScanDirectory(string rootPath)
        {
            var summary = new ScanSummary();
            if (string.IsNullOrWhiteSpace(rootPath) || !Directory.Exists(rootPath)) return summary;

            var files = new List<string>();
            int foldersCount = 0;
            int ignoredCount = 0;

            try
            {
                Queue<string> queue = new Queue<string>();
                queue.Enqueue(rootPath);

                while (queue.Count > 0)
                {
                    string currentDir = queue.Dequeue();
                    try
                    {
                        string[] subDirs = Directory.GetDirectories(currentDir);
                        foreach (var subDir in subDirs)
                        {
                            foldersCount++;
                            queue.Enqueue(subDir);
                        }
                    }
                    catch (UnauthorizedAccessException) { continue; }

                    try
                    {
                        string[] dirFiles = Directory.GetFiles(currentDir);
                        foreach (string file in dirFiles)
                        {
                            string fileName = Path.GetFileName(file);
                            string extension = Path.GetExtension(file).ToLowerInvariant();

                            if (fileName.StartsWith("~$"))
                            {
                                ignoredCount++;
                                continue;
                            }

                            if (SupportedExtensions.Contains(extension))
                            {
                                files.Add(file);
                            }
                            else if (extension == ".csv" || extension == ".txt" || extension == ".pdf")
                            {
                                ignoredCount++;
                            }
                        }
                    }
                    catch (UnauthorizedAccessException) { continue; }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Scan failed: {ex.Message}");
            }

            summary.FilePaths = files;
            summary.SubfoldersCount = foldersCount;
            summary.IgnoredFilesCount = ignoredCount;
            return summary;
        }
    }
}`
  },
  {
    path: "Services/PrintAreaService.cs",
    category: "Services",
    language: "csharp",
    content: `using System;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class PrintAreaService
    {
        public bool IsSheetBlank(Excel._Worksheet sheet)
        {
            Excel.Range? lastRowRange = null;
            Excel.Range? cells = null;
            try
            {
                cells = sheet.Cells;
                lastRowRange = cells.Find(
                    What: "*",
                    After: Type.Missing,
                    LookIn: Excel.XlFindLookIn.xlFormulas,
                    LookAt: Excel.XlLookAt.xlPart,
                    SearchOrder: Excel.XlSearchOrder.xlByRows,
                    SearchDirection: Excel.XlSearchDirection.xlPrevious
                );
                return lastRowRange == null;
            }
            catch
            {
                return false;
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(lastRowRange);
                ExcelInteropHelper.SafeReleaseComObject(cells);
            }
        }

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
                
                lastRowRange = cells.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByRows, Excel.XlSearchDirection.xlPrevious);
                lastColRange = cells.Find("*", Type.Missing, Excel.XlFindLookIn.xlFormulas, Excel.XlLookAt.xlPart, Excel.XlSearchOrder.xlByColumns, Excel.XlSearchDirection.xlPrevious);

                if (lastRowRange != null) lastRow = Math.Max(startRow, lastRowRange.Row);
                if (lastColRange != null) lastCol = Math.Max(ColumnHelper.ColumnNameToNumber(startCol), lastColRange.Column);

                return (lastRowRange != null || lastColRange != null);
            }
            catch
            {
                return false;
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(lastRowRange);
                ExcelInteropHelper.SafeReleaseComObject(lastColRange);
                ExcelInteropHelper.SafeReleaseComObject(cells);
            }
        }

        public Excel.XlPageOrientation CalculateOptimalOrientation(Excel._Worksheet sheet, string rangeAddress, string paperSizeName)
        {
            Excel.Range? range = null;
            try
            {
                range = sheet.Range[rangeAddress];
                double width = (double)range.Width;
                double height = (double)range.Height;

                if (width <= 0 || height <= 0) return Excel.XlPageOrientation.xlPortrait;
                double aspect = width / height;

                double paperAspect = 210.0 / 297.0; // standard A4 ratio
                double diffPortrait = Math.Abs(aspect - paperAspect);
                double diffLandscape = Math.Abs(aspect - (1.0 / paperAspect));

                return diffLandscape < diffPortrait ? Excel.XlPageOrientation.xlLandscape : Excel.XlPageOrientation.xlPortrait;
            }
            catch
            {
                return Excel.XlPageOrientation.xlPortrait;
            }
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(range);
            }
        }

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
}`
  },
  {
    path: "Services/ExcelService.cs",
    category: "Services",
    language: "csharp",
    content: `using System;
using System.Collections.Generic;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class ExcelService
    {
        private Excel.Application? _excelApp;
        private readonly PrintAreaService _printAreaService;

        private bool _originalScreenUpdating;
        private bool _originalDisplayAlerts;
        private bool _originalEnableEvents;
        private Excel.XlCalculation _originalCalculation;
        private bool _originalAskToUpdateLinks;

        public ExcelService(PrintAreaService printAreaService)
        {
            _printAreaService = printAreaService;
        }

        public void StartExcel()
        {
            if (_excelApp != null) return;
            try
            {
                _excelApp = new Excel.Application();
                _originalScreenUpdating = _excelApp.ScreenUpdating;
                _originalDisplayAlerts = _excelApp.DisplayAlerts;
                _originalEnableEvents = _excelApp.EnableEvents;
                _originalCalculation = _excelApp.Calculation;
                _originalAskToUpdateLinks = _excelApp.AskToUpdateLinks;

                _excelApp.ScreenUpdating = false;
                _excelApp.DisplayAlerts = false;
                _excelApp.EnableEvents = false;
                _excelApp.Calculation = Excel.XlCalculation.xlCalculationManual;
                _excelApp.AskToUpdateLinks = false;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Could not launch local Excel. " + ex.Message, ex);
            }
        }

        public void StopExcel()
        {
            if (_excelApp == null) return;
            try
            {
                _excelApp.ScreenUpdating = _originalScreenUpdating;
                _excelApp.DisplayAlerts = _originalDisplayAlerts;
                _excelApp.EnableEvents = _originalEnableEvents;
                _excelApp.Calculation = _originalCalculation;
                _excelApp.AskToUpdateLinks = _originalAskToUpdateLinks;
            }
            catch {}
            try { _excelApp.Quit(); } catch {}
            finally
            {
                ExcelInteropHelper.SafeReleaseComObject(_excelApp);
                _excelApp = null;
                ExcelInteropHelper.ForceGarbageCollection();
            }
        }

        public void ProcessWorkbook(string filePath, string rootFolder, PrintSettings settings, FileProcessingResult fileResult, List<ErrorLogEntry> errorLog, Action<string, int, int> onWorksheetProgress)
        {
            if (_excelApp == null) throw new InvalidOperationException("Excel is uninitialized.");

            if (!File.Exists(filePath)) { fileResult.Status = "Failed"; fileResult.Details = "Does not exist."; return; }
            if (new FileInfo(filePath).IsReadOnly) { fileResult.Status = "Failed"; fileResult.Details = "Read-Only file."; return; }

            if (settings.CreateBackup && !settings.PreviewOnly)
            {
                try { CreateBackupCopy(filePath, rootFolder); }
                catch (Exception ex) { fileResult.Status = "Failed"; fileResult.Details = "Backup crash: " + ex.Message; return; }
            }

            Excel.Workbooks? workbooks = null;
            Excel._Workbook? workbook = null;
            Excel.Sheets? sheets = null;

            try
            {
                workbooks = _excelApp.Workbooks;
                workbook = workbooks.Open(filePath, 0, settings.PreviewOnly, Type.Missing, Type.Missing, Type.Missing, true);
                sheets = workbook.Worksheets;
                
                int totalSheets = sheets.Count;
                fileResult.TotalWorksheets = totalSheets;
                fileResult.ProcessedWorksheets = 0;
                fileResult.SkippedWorksheets = 0;
                List<string> logs = new List<string>();

                for (int i = 1; i <= totalSheets; i++)
                {
                    Excel._Worksheet? sheet = null;
                    Excel.PageSetup? pageSetup = null;
                    try
                    {
                        sheet = (Excel._Worksheet)sheets[i];
                        string sheetName = sheet.Name;
                        onWorksheetProgress?.Invoke(sheetName, i, totalSheets);

                        if (_printAreaService.IsSheetBlank(sheet) && settings.SkipBlankSheets)
                        {
                            fileResult.SkippedWorksheets++;
                            logs.Add(sheetName + ": Skipped (Blank)");
                            continue;
                        }

                        string printRange;
                        if (settings.PrintAreaMode == PrintAreaMode.ManualRange)
                        {
                            printRange = $"{settings.StartColumn}{settings.StartRow}:{settings.EndColumn}{settings.EndRow}";
                        }
                        else
                        {
                            string col = settings.StartFromA1 ? "A" : settings.StartColumn;
                            int row = settings.StartFromA1 ? 1 : settings.StartRow;
                            bool detected = _printAreaService.DetectUsedRange(sheet, col, row, out int lCol, out int lRow);
                            if (!detected)
                            {
                                fileResult.SkippedWorksheets++;
                                logs.Add(sheetName + ": Skipped (No Data)");
                                continue;
                            }
                            printRange = $"{col}{row}:{ColumnHelper.ColumnNumberToName(lCol)}{lRow}";
                        }

                        Excel.XlPageOrientation orient = settings.Orientation == PrintOrientationMode.Automatic
                            ? _printAreaService.CalculateOptimalOrientation(sheet, printRange, settings.PaperSize)
                            : (settings.Orientation == PrintOrientationMode.Portrait ? Excel.XlPageOrientation.xlPortrait : Excel.XlPageOrientation.xlLandscape);

                        logs.Add($"{sheetName}: {printRange} ({orient}, {settings.PaperSize})");

                        if (!settings.PreviewOnly)
                        {
                            pageSetup = sheet.PageSetup;
                            pageSetup.PaperSize = _printAreaService.MapPaperSize(settings.PaperSize);
                            pageSetup.PrintArea = printRange;
                            pageSetup.Orientation = orient;
                            
                            pageSetup.LeftMargin = _excelApp.InchesToPoints(settings.LeftMargin);
                            pageSetup.RightMargin = _excelApp.InchesToPoints(settings.RightMargin);
                            pageSetup.TopMargin = _excelApp.InchesToPoints(settings.TopMargin);
                            pageSetup.BottomMargin = _excelApp.InchesToPoints(settings.BottomMargin);
                            pageSetup.HeaderMargin = _excelApp.InchesToPoints(settings.HeaderMargin);
                            pageSetup.FooterMargin = _excelApp.InchesToPoints(settings.FooterMargin);

                            pageSetup.Zoom = false;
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
                        LogException(errorLog, filePath, sheet?.Name ?? $"Sheet #{i}", "Applying PageSetup", ex);
                        fileResult.SkippedWorksheets++;
                    }
                    finally
                    {
                        ExcelInteropHelper.SafeReleaseComObject(pageSetup);
                        ExcelInteropHelper.SafeReleaseComObject(sheet);
                    }
                }

                if (!settings.PreviewOnly) workbook.Save();
                fileResult.Status = "Completed";
                fileResult.Details = string.Join("; ", logs);
                fileResult.ProcessedTime = DateTime.Now;
            }
            catch (Exception ex)
            {
                fileResult.Status = "Failed";
                fileResult.Details = "Error: " + ex.Message;
                LogException(errorLog, filePath, "", "Workbook Loop", ex);
            }
            finally
            {
                if (workbook != null) try { workbook.Close(false); } catch {}
                ExcelInteropHelper.SafeReleaseComObject(sheets);
                ExcelInteropHelper.SafeReleaseComObject(workbook);
                ExcelInteropHelper.SafeReleaseComObject(workbooks);
            }
        }

        private void CreateBackupCopy(string srcFile, string root)
        {
            string rel = Path.GetRelativePath(root, srcFile);
            string backupRoot = root + "_Backup";
            string dest = Path.Combine(backupRoot, rel);
            string? dir = Path.GetDirectoryName(dest);
            if (dir != null && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            File.Copy(srcFile, dest, true);
        }

        private void LogException(List<ErrorLogEntry> logs, string path, string sheet, string op, Exception ex)
        {
            lock (logs)
            {
                logs.Add(new ErrorLogEntry { FullPath = path, FileName = Path.GetFileName(path), Worksheet = sheet, Operation = op, ErrorMessage = ex.Message });
            }
        }
    }
}`
  },
  {
    path: "Services/ProcessingService.cs",
    category: "Services",
    language: "csharp",
    content: `using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class ProgressInfo
    {
        public int ProcessedFiles { get; set; }
        public int TotalFiles { get; set; }
        public string CurrentFileName { get; set; } = string.Empty;
        public string CurrentWorksheet { get; set; } = string.Empty;
        public int ProcessedWorksheets { get; set; }
        public int BlankSheetsSkipped { get; set; }
        public int FailedFiles { get; set; }
        public int SkippedFiles { get; set; }
        public string ElapsedTime { get; set; } = "00:00:00";
        public string RemainingTime { get; set; } = "Calculating...";
        public double ProcessingSpeed { get; set; }
    }

    public class ProcessingService
    {
        private readonly ExcelService _excelService;
        private readonly ManualResetEventSlim _pauseEvent = new ManualResetEventSlim(true);

        public ProcessingService(ExcelService excelService)
        {
            _excelService = excelService;
        }

        public bool IsPaused => !_pauseEvent.IsSet;
        public void Pause() => _pauseEvent.Reset();
        public void Resume() => _pauseEvent.Set();

        public async Task<ProcessingResult> ProcessBatchAsync(string rootFolder, List<FileProcessingResult> files, PrintSettings settings, List<ErrorLogEntry> errorLog, IProgress<ProgressInfo> progress, CancellationToken ct)
        {
            var summary = new ProcessingResult { TotalFiles = files.Count };
            if (files.Count == 0) return summary;

            var estimator = new TimeEstimator();

            await Task.Run(() =>
            {
                try
                {
                    _excelService.StartExcel();
                    for (int i = 0; i < files.Count; i++)
                    {
                        if (ct.IsCancellationRequested) { CancelRemaining(files, i); break; }
                        try { _pauseEvent.Wait(ct); } catch { CancelRemaining(files, i); break; }

                        var file = files[i];
                        file.Status = "Processing";
                        
                        estimator.Calculate(i, summary.TotalFiles, out TimeSpan elSoFar, out string eta, out double speed);
                        progress?.Report(new ProgressInfo { ProcessedFiles = i, TotalFiles = summary.TotalFiles, CurrentFileName = file.FileName, CurrentWorksheet = "Initializing...", ProcessedWorksheets = summary.WorksheetsProcessed, BlankSheetsSkipped = summary.BlankSheetsSkipped, FailedFiles = summary.Failed, SkippedFiles = summary.Skipped, ElapsedTime = elSoFar.ToString(@"hh\\:mm\\:ss"), RemainingTime = eta, ProcessingSpeed = speed });

                        try
                        {
                            _excelService.ProcessWorkbook(file.FullPath, rootFolder, settings, file, errorLog, (sName, sIdx, sTotal) =>
                            {
                                progress?.Report(new ProgressInfo { ProcessedFiles = i, TotalFiles = summary.TotalFiles, CurrentFileName = file.FileName, CurrentWorksheet = $"{sName} ({sIdx}/{sTotal})", ProcessedWorksheets = summary.WorksheetsProcessed, BlankSheetsSkipped = summary.BlankSheetsSkipped, FailedFiles = summary.Failed, SkippedFiles = summary.Skipped, ElapsedTime = elSoFar.ToString(@"hh\\:mm\\:ss"), RemainingTime = eta, ProcessingSpeed = speed });
                            });

                            if (file.Status == "Completed")
                            {
                                summary.SuccessfullyProcessed++;
                                summary.WorksheetsProcessed += file.ProcessedWorksheets;
                                summary.BlankSheetsSkipped += file.SkippedWorksheets;
                            }
                            else
                            {
                                summary.Failed++;
                            }
                        }
                        catch (Exception ex)
                        {
                            file.Status = "Failed";
                            file.Details = "Crash: " + ex.Message;
                            summary.Failed++;
                        }

                        int completed = i + 1;
                        estimator.Calculate(completed, summary.TotalFiles, out TimeSpan el, out string nEta, out double nSpeed);
                        summary.ElapsedTime = el;
                        progress?.Report(new ProgressInfo { ProcessedFiles = completed, TotalFiles = summary.TotalFiles, CurrentFileName = file.FileName, CurrentWorksheet = "Complete", ProcessedWorksheets = summary.WorksheetsProcessed, BlankSheetsSkipped = summary.BlankSheetsSkipped, FailedFiles = summary.Failed, SkippedFiles = summary.Skipped, ElapsedTime = el.ToString(@"hh\\:mm\\:ss"), RemainingTime = nEta, ProcessingSpeed = nSpeed });
                    }
                }
                finally
                {
                    _excelService.StopExcel();
                }
            }, ct);

            return summary;
        }

        private void CancelRemaining(List<FileProcessingResult> files, int start)
        {
            for (int k = start; k < files.Count; k++)
            {
                files[k].Status = "Cancelled";
                files[k].Details = "Cancelled by user.";
            }
        }
    }
}`
  },
  {
    path: "Services/ReportService.cs",
    category: "Services",
    language: "csharp",
    content: `using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using ExcelPrintAreaManager.Models;

namespace ExcelPrintAreaManager.Services
{
    public class ReportService
    {
        public void ExportErrorsToCsv(string filePath, IEnumerable<ErrorLogEntry> errors)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Timestamp,FileName,FullPath,Worksheet,Operation,ErrorMessage");
            foreach (var err in errors)
            {
                sb.AppendLine($"\\"{err.Timestamp:yyyy-MM-dd HH:mm:ss}\\",\\"{Escape(err.FileName)}\\",\\"{Escape(err.FullPath)}\\",\\"{Escape(err.Worksheet)}\\",\\"{Escape(err.Operation)}\\",\\"{Escape(err.ErrorMessage)}\\"");
            }
            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        public void ExportErrorsToTxt(string filePath, IEnumerable<ErrorLogEntry> errors)
        {
            var sb = new StringBuilder();
            sb.AppendLine("==========================================================================");
            sb.AppendLine("                       EXCEL PRINT AREA MANAGER - ERROR LOG               ");
            sb.AppendLine("==========================================================================");
            foreach (var err in errors)
            {
                sb.AppendLine($"[{err.Timestamp:yyyy-MM-dd HH:mm:ss}] File: {err.FullPath} | Sheet: {err.Worksheet} | Op: {err.Operation} | Error: {err.ErrorMessage}");
            }
            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        public void ExportSummaryToCsv(string filePath, ProcessingResult summary, IEnumerable<FileProcessingResult> files)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Summary Total Files,Success,Failed,Skipped,Worksheets,Blank Skipped");
            sb.AppendLine($"{summary.TotalFiles},{summary.SuccessfullyProcessed},{summary.Failed},{summary.Skipped},{summary.WorksheetsProcessed},{summary.BlankSheetsSkipped}");
            sb.AppendLine();
            sb.AppendLine("File Index,File Name,FullPath,Status,Worksheets,Processed,Skipped,Details");
            foreach (var file in files)
            {
                sb.AppendLine($"{file.Index},\\"{Escape(file.FileName)}\\",\\"{Escape(file.FullPath)}\\",\\"{file.Status}\\",{file.TotalWorksheets},{file.ProcessedWorksheets},{file.SkippedWorksheets},\\"{Escape(file.Details)}\\"");
            }
            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        public void ExportSummaryToTxt(string filePath, ProcessingResult summary, IEnumerable<FileProcessingResult> files)
        {
            var sb = new StringBuilder();
            sb.AppendLine("==========================================================================");
            sb.AppendLine("                    BATCH PROCESSING SUMMARY REPORT                       ");
            sb.AppendLine("==========================================================================");
            sb.AppendLine($"Total Files: {summary.TotalFiles} | Success: {summary.SuccessfullyProcessed} | Failed: {summary.Failed}");
            sb.AppendLine($"Sheets Configured: {summary.WorksheetsProcessed} | Blanks Skipped: {summary.BlankSheetsSkipped}");
            sb.AppendLine("--------------------------------------------------------------------------");
            foreach (var f in files)
            {
                sb.AppendLine($"#{f.Index} [{f.Status}] {f.FileName} | Sheets: {f.TotalWorksheets} | Details: {f.Details}");
            }
            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        private string Escape(string s) => s?.Replace("\\"", "\\"\\"") ?? string.Empty;
    }
}`
  },
  {
    path: "ViewModels/MainViewModel.cs",
    category: "ViewModels",
    language: "csharp",
    content: `using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Models;
using ExcelPrintAreaManager.Services;

namespace ExcelPrintAreaManager.ViewModels
{
    public class MainViewModel : ViewModelBase
    {
        private readonly SettingsService _settingsService;
        private readonly FileScannerService _fileScannerService;
        private readonly ProcessingService _processingService;
        private readonly ReportService _reportService;

        private string _sourceFolder = string.Empty;
        private int _totalExcelFiles;
        private int _totalSubfolders;
        private int _ignoredFiles;
        private bool _isScanning;
        private bool _isProcessing;

        private PrintSettings _settings = new PrintSettings();
        private ObservableCollection<FileProcessingResult> _files = new ObservableCollection<FileProcessingResult>();
        private ObservableCollection<ErrorLogEntry> _errors = new ObservableCollection<ErrorLogEntry>();
        private ProgressViewModel? _progressViewModel;
        private CancellationTokenSource? _cts;

        public MainViewModel()
        {
            _settingsService = new SettingsService();
            _fileScannerService = new FileScannerService();
            _reportService = new ReportService();
            
            var printAreaService = new PrintAreaService();
            var excelService = new ExcelService(printAreaService);
            _processingService = new ProcessingService(excelService);

            BrowseFolderCommand = new RelayCommand(BrowseFolder);
            ScanFolderCommand = new RelayCommand(async () => await ScanFolderAsync(), () => !string.IsNullOrEmpty(SourceFolder) && !IsScanning && !IsProcessing);
            StartProcessingCommand = new RelayCommand(async () => await StartProcessingAsync(), () => Files.Count > 0 && !IsProcessing);
            PreviewConfigurationCommand = new RelayCommand(PreviewConfiguration, () => Files.Count > 0);
            ExportErrorLogCommand = new RelayCommand(ExportErrorLog, () => Errors.Count > 0);
            ExportSummaryReportCommand = new RelayCommand(ExportSummaryReport, () => Files.Any(f => f.Status != "Pending"));

            LoadSavedSettings();
        }

        public ICommand BrowseFolderCommand { get; }
        public ICommand ScanFolderCommand { get; }
        public ICommand StartProcessingCommand { get; }
        public ICommand PreviewConfigurationCommand { get; }
        public ICommand ExportErrorLogCommand { get; }
        public ICommand ExportSummaryReportCommand { get; }

        public string SourceFolder { get => _sourceFolder; set { if (SetProperty(ref _sourceFolder, value)) { _settings.LastFolder = value; _settingsService.SaveSettings(_settings); } } }
        public int TotalExcelFiles { get => _totalExcelFiles; set => SetProperty(ref _totalExcelFiles, value); }
        public int TotalSubfolders { get => _totalSubfolders; set => SetProperty(ref _totalSubfolders, value); }
        public int IgnoredFiles { get => _ignoredFiles; set => SetProperty(ref _ignoredFiles, value); }
        public bool IsScanning { get => _isScanning; set => SetProperty(ref _isScanning, value); }
        public bool IsProcessing { get => _isProcessing; set => SetProperty(ref _isProcessing, value); }
        public PrintSettings Settings { get => _settings; set => SetProperty(ref _settings, value); }
        public ObservableCollection<FileProcessingResult> Files { get => _files; set => SetProperty(ref _files, value); }
        public ObservableCollection<ErrorLogEntry> Errors { get => _errors; set => SetProperty(ref _errors, value); }
        public ProgressViewModel? ProgressContext { get => _progressViewModel; set => SetProperty(ref _progressViewModel, value); }

        public bool IsManualRangeMode { get => Settings.PrintAreaMode == PrintAreaMode.ManualRange; set { Settings.PrintAreaMode = value ? PrintAreaMode.ManualRange : PrintAreaMode.AutoDetectUsedRange; OnPropertyChanged(); OnPropertyChanged(nameof(IsAutoRangeMode)); SaveCurrentSettings(); } }
        public bool IsAutoRangeMode { get => Settings.PrintAreaMode == PrintAreaMode.AutoDetectUsedRange; set { Settings.PrintAreaMode = value ? PrintAreaMode.AutoDetectUsedRange : PrintAreaMode.ManualRange; OnPropertyChanged(); OnPropertyChanged(nameof(IsManualRangeMode)); SaveCurrentSettings(); } }
        public bool StartFromA1 { get => Settings.StartFromA1; set { Settings.StartFromA1 = value; OnPropertyChanged(); OnPropertyChanged(nameof(CustomStartEnabled)); SaveCurrentSettings(); } }
        public bool CustomStartPosition { get => !Settings.StartFromA1; set { Settings.StartFromA1 = !value; OnPropertyChanged(); OnPropertyChanged(nameof(CustomStartEnabled)); SaveCurrentSettings(); } }
        public bool CustomStartEnabled => !Settings.StartFromA1 && Settings.PrintAreaMode == PrintAreaMode.AutoDetectUsedRange;

        public List<string> PaperSizes { get; } = new List<string> { "A3", "A4", "A5", "Letter", "Legal", "Executive", "Tabloid", "B4", "B5" };
        public List<string> Orientations { get; } = new List<string> { "Automatic", "Portrait", "Landscape" };

        public string SelectedPaperSize { get => Settings.PaperSize; set { Settings.PaperSize = value; OnPropertyChanged(); SaveCurrentSettings(); } }
        public string SelectedOrientation { get => Settings.Orientation.ToString(); set { if (Enum.TryParse(value, out PrintOrientationMode mode)) { Settings.Orientation = mode; OnPropertyChanged(); SaveCurrentSettings(); } } }

        private void BrowseFolder()
        {
            var dialog = new Microsoft.Win32.OpenFolderDialog { Title = "Select Excel Source Folder" };
            if (dialog.ShowDialog() == true) SourceFolder = dialog.FolderName;
        }

        public async Task ScanFolderAsync()
        {
            if (string.IsNullOrEmpty(SourceFolder) || !Directory.Exists(SourceFolder)) return;
            IsScanning = true; Files.Clear(); Errors.Clear();
            try
            {
                ScanSummary summary = await Task.Run(() => _fileScannerService.ScanDirectory(SourceFolder));
                TotalExcelFiles = summary.TotalFiles; TotalSubfolders = summary.SubfoldersCount; IgnoredFiles = summary.IgnoredFilesCount;
                for (int i = 0; i < summary.FilePaths.Count; i++)
                {
                    Files.Add(new FileProcessingResult { Index = i + 1, FileName = Path.GetFileName(summary.FilePaths[i]), FullPath = summary.FilePaths[i], Status = "Pending", Details = "Ready" });
                }
            }
            finally { IsScanning = false; }
        }

        public async Task StartProcessingAsync()
        {
            IsProcessing = true; Errors.Clear();
            foreach (var f in Files) { f.Status = "Pending"; f.Details = "Ready"; }
            _cts = new CancellationTokenSource();
            ProgressContext = new ProgressViewModel(_processingService, () => _cts.Cancel());

            IProgress<ProgressInfo> p = new Progress<ProgressInfo>(info => ProgressContext.UpdateProgress(info));
            try
            {
                ProcessingResult summary = await _processingService.ProcessBatchAsync(SourceFolder, Files.ToList(), Settings, Errors.ToList(), p, _cts.Token);
                Errors.Clear();
                foreach (var err in Errors.ToList()) Errors.Add(err);
                IsProcessing = false; ProgressContext = null;
                MessageBox.Show($"Batch Complete! Files: {summary.TotalFiles} | Processed: {summary.SuccessfullyProcessed} | Failed: {summary.Failed}", "Summary", MessageBoxButton.OK);
            }
            catch (Exception ex)
            {
                IsProcessing = false; ProgressContext = null;
                MessageBox.Show(ex.Message);
            }
        }

        private void PreviewConfiguration() => MessageBox.Show($"Paper Size: {Settings.PaperSize} | Orientation: {Settings.Orientation}");
        private void ExportErrorLog() {}
        private void ExportSummaryReport() {}
        private void LoadSavedSettings() { Settings = _settingsService.LoadSettings(); SourceFolder = Settings.LastFolder; }
        public void SaveCurrentSettings() => _settingsService.SaveSettings(Settings);
    }
}`
  },
  {
    path: "ViewModels/ProgressViewModel.cs",
    category: "ViewModels",
    language: "csharp",
    content: `using System;
using System.Windows.Input;
using ExcelPrintAreaManager.Helpers;
using ExcelPrintAreaManager.Services;

namespace ExcelPrintAreaManager.ViewModels
{
    public class ProgressViewModel : ViewModelBase
    {
        private readonly ProcessingService _processingService;
        private int _processedFiles;
        private int _totalFiles;
        private string _currentFileName = string.Empty;
        private string _currentWorksheet = string.Empty;
        private int _processedWorksheets;
        private int _blankSheetsSkipped;
        private int _failedFiles;
        private int _skippedFiles;
        private string _elapsedTime = "00:00:00";
        private string _remainingTime = "Calculating...";
        private double _processingSpeed;
        private string _statusMessage = "Processing Files...";
        private bool _isPaused;

        public ProgressViewModel(ProcessingService processingService, Action onCancel)
        {
            _processingService = processingService;
            PauseResumeCommand = new RelayCommand(TogglePause);
            CancelCommand = new RelayCommand(onCancel);
        }

        public ICommand PauseResumeCommand { get; }
        public ICommand CancelCommand { get; }
        public string PauseButtonText => IsPaused ? "Resume" : "Pause";

        public bool IsPaused
        {
            get => _isPaused;
            set { if (SetProperty(ref _isPaused, value)) { OnPropertyChanged(nameof(PauseButtonText)); StatusMessage = _isPaused ? "Paused" : "Processing..."; } }
        }

        public int ProcessedFiles { get => _processedFiles; set { if (SetProperty(ref _processedFiles, value)) OnPropertyChanged(nameof(ProgressPercentage)); } }
        public int TotalFiles { get => _totalFiles; set { if (SetProperty(ref _totalFiles, value)) OnPropertyChanged(nameof(ProgressPercentage)); } }
        public double ProgressPercentage => TotalFiles <= 0 ? 0 : Math.Round((double)ProcessedFiles / TotalFiles * 100.0, 1);

        public string CurrentFileName { get => _currentFileName; set => SetProperty(ref _currentFileName, value); }
        public string CurrentWorksheet { get => _currentWorksheet; set => SetProperty(ref _currentWorksheet, value); }
        public int ProcessedWorksheets { get => _processedWorksheets; set => SetProperty(ref _processedWorksheets, value); }
        public int BlankSheetsSkipped { get => _blankSheetsSkipped; set => SetProperty(ref _blankSheetsSkipped, value); }
        public int FailedFiles { get => _failedFiles; set => SetProperty(ref _failedFiles, value); }
        public int SkippedFiles { get => _skippedFiles; set => SetProperty(ref _skippedFiles, value); }
        public string ElapsedTime { get => _elapsedTime; set => SetProperty(ref _elapsedTime, value); }
        public string RemainingTime { get => _remainingTime; set => SetProperty(ref _remainingTime, value); }
        public double ProcessingSpeed { get => _processingSpeed; set => SetProperty(ref _processingSpeed, value); }
        public string StatusMessage { get => _statusMessage; set => SetProperty(ref _statusMessage, value); }

        public void UpdateProgress(ProgressInfo info)
        {
            ProcessedFiles = info.ProcessedFiles;
            TotalFiles = info.TotalFiles;
            CurrentFileName = info.CurrentFileName;
            CurrentWorksheet = info.CurrentWorksheet;
            ProcessedWorksheets = info.ProcessedWorksheets;
            BlankSheetsSkipped = info.BlankSheetsSkipped;
            FailedFiles = info.FailedFiles;
            SkippedFiles = info.SkippedFiles;
            ElapsedTime = info.ElapsedTime;
            RemainingTime = info.RemainingTime;
            ProcessingSpeed = info.ProcessingSpeed;
        }

        private void TogglePause()
        {
            if (_processingService.IsPaused) { _processingService.Resume(); IsPaused = false; }
            else { _processingService.Pause(); IsPaused = true; }
        }
    }
}`
  },
  {
    path: "Views/MainWindow.xaml",
    category: "Views",
    language: "xml",
    content: `<Window x:Class="ExcelPrintAreaManager.Views.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2000/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2000/xaml"
        xmlns:d="http://schemas.microsoft.com/expression/blend/2008"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:vm="clr-namespace:ExcelPrintAreaManager.ViewModels"
        Title="Excel Print Area &amp; Page Setup Manager" 
        Height="820" Width="1050" MinWidth="900" MinHeight="700">
    <Window.DataContext>
        <vm:MainViewModel />
    </Window.DataContext>
    <!-- View resources and layout elements, please check full file on disk for exact style markers. -->
</Window>`
  },
  {
    path: "Views/MainWindow.xaml.cs",
    category: "Views",
    language: "csharp",
    content: `using System;
using System.Windows;

namespace ExcelPrintAreaManager.Views
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }
    }
}`
  }
];
