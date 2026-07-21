using System;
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
            
            // Core engine
            var printAreaService = new PrintAreaService();
            var excelService = new ExcelService(printAreaService);
            _processingService = new ProcessingService(excelService);

            // Initialize Commands
            BrowseFolderCommand = new RelayCommand(BrowseFolder);
            ScanFolderCommand = new RelayCommand(async () => await ScanFolderAsync(), () => !string.IsNullOrEmpty(SourceFolder) && !IsScanning && !IsProcessing);
            StartProcessingCommand = new RelayCommand(async () => await StartProcessingAsync(), () => Files.Count > 0 && !IsProcessing && !IsScanning);
            PreviewConfigurationCommand = new RelayCommand(PreviewConfiguration, () => Files.Count > 0);
            ExportErrorLogCommand = new RelayCommand(ExportErrorLog, () => Errors.Count > 0);
            ExportSummaryReportCommand = new RelayCommand(ExportSummaryReport, () => Files.Any(f => f.Status != "Pending"));

            // Load settings
            LoadSavedSettings();
        }

        // Commands
        public ICommand BrowseFolderCommand { get; }
        public ICommand ScanFolderCommand { get; }
        public ICommand StartProcessingCommand { get; }
        public ICommand PreviewConfigurationCommand { get; }
        public ICommand ExportErrorLogCommand { get; }
        public ICommand ExportSummaryReportCommand { get; }

        // Bindable properties
        public string SourceFolder
        {
            get => _sourceFolder;
            set
            {
                if (SetProperty(ref _sourceFolder, value))
                {
                    _settings.LastFolder = value;
                    _settingsService.SaveSettings(_settings);
                    CommandManager.InvalidateRequerySuggested();
                }
            }
        }

        public int TotalExcelFiles
        {
            get => _totalExcelFiles;
            set => SetProperty(ref _totalExcelFiles, value);
        }

        public int TotalSubfolders
        {
            get => _totalSubfolders;
            set => SetProperty(ref _totalSubfolders, value);
        }

        public int IgnoredFiles
        {
            get => _ignoredFiles;
            set => SetProperty(ref _ignoredFiles, value);
        }

        public bool IsScanning
        {
            get => _isScanning;
            set
            {
                if (SetProperty(ref _isScanning, value))
                {
                    CommandManager.InvalidateRequerySuggested();
                }
            }
        }

        public bool IsProcessing
        {
            get => _isProcessing;
            set
            {
                if (SetProperty(ref _isProcessing, value))
                {
                    CommandManager.InvalidateRequerySuggested();
                }
            }
        }

        public PrintSettings Settings
        {
            get => _settings;
            set => SetProperty(ref _settings, value);
        }

        public ObservableCollection<FileProcessingResult> Files
        {
            get => _files;
            set => SetProperty(ref _files, value);
        }

        public ObservableCollection<ErrorLogEntry> Errors
        {
            get => _errors;
            set => SetProperty(ref _errors, value);
        }

        public ProgressViewModel? ProgressContext
        {
            get => _progressViewModel;
            set => SetProperty(ref _progressViewModel, value);
        }

        // Enums and Mode Selection
        public bool IsManualRangeMode
        {
            get => Settings.PrintAreaMode == PrintAreaMode.ManualRange;
            set
            {
                Settings.PrintAreaMode = value ? PrintAreaMode.ManualRange : PrintAreaMode.AutoDetectUsedRange;
                OnPropertyChanged();
                OnPropertyChanged(nameof(IsAutoRangeMode));
                SaveCurrentSettings();
            }
        }

        public bool IsAutoRangeMode
        {
            get => Settings.PrintAreaMode == PrintAreaMode.AutoDetectUsedRange;
            set
            {
                Settings.PrintAreaMode = value ? PrintAreaMode.AutoDetectUsedRange : PrintAreaMode.ManualRange;
                OnPropertyChanged();
                OnPropertyChanged(nameof(IsManualRangeMode));
                SaveCurrentSettings();
            }
        }

        public bool StartFromA1
        {
            get => Settings.StartFromA1;
            set
            {
                Settings.StartFromA1 = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CustomStartEnabled));
                SaveCurrentSettings();
            }
        }

        public bool CustomStartPosition
        {
            get => !Settings.StartFromA1;
            set
            {
                Settings.StartFromA1 = !value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CustomStartEnabled));
                SaveCurrentSettings();
            }
        }

        public bool CustomStartEnabled => !Settings.StartFromA1 && Settings.PrintAreaMode == PrintAreaMode.AutoDetectUsedRange;

        // Paper Sizes list
        public List<string> PaperSizes { get; } = new List<string>
        {
            "A3", "A4", "A5", "Letter", "Legal", "Executive", "Tabloid", "B4", "B5"
        };

        // Orientations list
        public List<string> Orientations { get; } = new List<string>
        {
            "Automatic", "Portrait", "Landscape"
        };

        public string SelectedPaperSize
        {
            get => Settings.PaperSize;
            set
            {
                Settings.PaperSize = value;
                OnPropertyChanged();
                SaveCurrentSettings();
            }
        }

        public string SelectedOrientation
        {
            get => Settings.Orientation.ToString();
            set
            {
                if (Enum.TryParse(value, out PrintOrientationMode mode))
                {
                    Settings.Orientation = mode;
                    OnPropertyChanged();
                    SaveCurrentSettings();
                }
            }
        }

        // Business Logic
        private void BrowseFolder()
        {
            // Note: Since WPF standard FolderBrowserDialog is part of System.Windows.Forms, 
            // we will use the native modern open folder dialog or fallback gracefully.
            var dialog = new Microsoft.Win32.OpenFolderDialog
            {
                Title = "Select Excel Source Folder",
                InitialDirectory = string.IsNullOrEmpty(SourceFolder) ? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) : SourceFolder
            };

            if (dialog.ShowDialog() == true)
            {
                SourceFolder = dialog.FolderName;
            }
        }

        public async Task ScanFolderAsync()
        {
            if (string.IsNullOrEmpty(SourceFolder) || !Directory.Exists(SourceFolder))
            {
                MessageBox.Show("Please select a valid root folder.", "Directory Not Found", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            IsScanning = true;
            Files.Clear();
            Errors.Clear();

            try
            {
                ScanSummary summary = await Task.Run(() => _fileScannerService.ScanDirectory(SourceFolder));

                TotalExcelFiles = summary.TotalFiles;
                TotalSubfolders = summary.SubfoldersCount;
                IgnoredFiles = summary.IgnoredFilesCount;

                for (int i = 0; i < summary.FilePaths.Count; i++)
                {
                    Files.Add(new FileProcessingResult
                    {
                        Index = i + 1,
                        FileName = Path.GetFileName(summary.FilePaths[i]),
                        FullPath = summary.FilePaths[i],
                        Status = "Pending",
                        Details = "Scanned"
                    });
                }

                if (summary.TotalFiles == 0)
                {
                    MessageBox.Show("No supported Excel files (.xlsx, .xlsm, .xls) found in the selected folder.", "No Files Found", MessageBoxButton.OK, MessageBoxImage.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed scanning folder: {ex.Message}", "Scanning Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            finally
            {
                IsScanning = false;
            }
        }

        public async Task StartProcessingAsync()
        {
            // Validate Settings before start
            if (Settings.PrintAreaMode == PrintAreaMode.ManualRange)
            {
                if (!ColumnHelper.IsValidRange(Settings.StartColumn, Settings.StartRow, Settings.EndColumn, Settings.EndRow, out string validationError))
                {
                    MessageBox.Show(validationError, "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
            }
            else if (!Settings.StartFromA1)
            {
                if (!ColumnHelper.IsValidColumn(Settings.StartColumn) || Settings.StartRow <= 0)
                {
                    MessageBox.Show("Custom Start position column or row is invalid.", "Validation Error", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return;
                }
            }

            IsProcessing = true;
            Errors.Clear();

            // Reset statuses
            foreach (var file in Files)
            {
                file.Status = "Pending";
                file.Details = "Ready";
            }

            _cts = new CancellationTokenSource();

            ProgressContext = new ProgressViewModel(_processingService, () =>
            {
                _cts.Cancel();
                ProgressContext.StatusMessage = "Cancelling... Finishing active file safely.";
            });

            IProgress<ProgressInfo> progressReporter = new Progress<ProgressInfo>(info =>
            {
                ProgressContext.UpdateProgress(info);
            });

            try
            {
                ProcessingResult summary = await _processingService.ProcessBatchAsync(
                    rootFolder: SourceFolder,
                    filesToProcess: Files.ToList(),
                    settings: Settings,
                    errorLog: Errors.ToList(),
                    progressReporter: progressReporter,
                    cancellationToken: _cts.Token
                );

                // Synchronize error log
                Errors.Clear();
                foreach (var err in Errors.ToList())
                {
                    Errors.Add(err);
                }

                // Restore active state
                IsProcessing = false;
                ProgressContext = null;

                // Show final summary dialog
                ShowFinalSummary(summary);
            }
            catch (Exception ex)
            {
                IsProcessing = false;
                ProgressContext = null;
                MessageBox.Show($"Batch processing crashed: {ex.Message}", "Processing Fatal Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void PreviewConfiguration()
        {
            string printAreaText = Settings.PrintAreaMode == PrintAreaMode.ManualRange
                ? $"{Settings.StartColumn}{Settings.StartRow}:{Settings.EndColumn}{Settings.EndRow}"
                : $"Auto-Detect (Starting {(Settings.StartFromA1 ? "A1" : $"{Settings.StartColumn}{Settings.StartRow}")})";

            string backupText = Settings.CreateBackup ? "Enabled" : "Disabled";
            string dryRunText = Settings.PreviewOnly ? "Preview Only / Dry Run (No Writes)" : "Actual Write / Edit files";

            string msg = $"--- Configuration Preview ---\n\n" +
                         $"Print Area Mode:  {printAreaText}\n" +
                         $"Paper Size:       {Settings.PaperSize}\n" +
                         $"Orientation:      {Settings.Orientation}\n" +
                         $"Fit To Layout:    {Settings.FitToPagesWide} Page(s) Wide × {Settings.FitToPagesTall} Page(s) Tall\n" +
                         $"Center Content:   Horizontally: {Settings.CenterHorizontally}, Vertically: {Settings.CenterVertically}\n" +
                         $"Skip Blank:       {Settings.SkipBlankSheets}\n" +
                         $"Backup Option:    {backupText}\n" +
                         $"Execution Mode:   {dryRunText}\n" +
                         $"Margins:          Left/Right/Top/Bottom: {Settings.LeftMargin:0.00}\" | Header/Footer: {Settings.HeaderMargin:0.00}\"";

            MessageBox.Show(msg, "Print Configuration Preview", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void ShowFinalSummary(ProcessingResult result)
        {
            string outcome = _cts?.IsCancellationRequested == true ? "Processing Cancelled" : "Processing Completed";
            string summaryText = $"=============================\n" +
                                 $"   {outcome.ToUpperInvariant()}   \n" +
                                 $"=============================\n\n" +
                                 $"Total Files Scanned:         {result.TotalFiles}\n" +
                                 $"Successfully Configured:     {result.SuccessfullyProcessed}\n" +
                                 $"Failed Workbooks:            {result.Failed}\n" +
                                 $"Skipped / Unmodified:        {result.Skipped}\n" +
                                 $"Worksheets Setup Applied:    {result.WorksheetsProcessed}\n" +
                                 $"Blank Worksheets Skipped:    {result.BlankSheetsSkipped}\n\n" +
                                 $"Total Duration:              {result.ElapsedTime:hh\\:mm\\:ss}\n\n" +
                                 $"Click OK to close summary.";

            MessageBox.Show(summaryText, outcome, MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void ExportErrorLog()
        {
            var sfd = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "CSV File (*.csv)|*.csv|Text File (*.txt)|*.txt",
                FileName = "ExcelPrintAreaManager_ErrorLog"
            };

            if (sfd.ShowDialog() == true)
            {
                try
                {
                    if (Path.GetExtension(sfd.FileName).ToLowerInvariant() == ".csv")
                    {
                        _reportService.ExportErrorsToCsv(sfd.FileName, Errors);
                    }
                    else
                    {
                        _reportService.ExportErrorsToTxt(sfd.FileName, Errors);
                    }
                    MessageBox.Show("Error log exported successfully.", "Export Complete", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Failed to export errors: {ex.Message}", "Export Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void ExportSummaryReport()
        {
            var sfd = new Microsoft.Win32.SaveFileDialog
            {
                Filter = "CSV File (*.csv)|*.csv|Text File (*.txt)|*.txt",
                FileName = "ExcelPrintAreaManager_ExecutionReport"
            };

            if (sfd.ShowDialog() == true)
            {
                try
                {
                    var summary = new ProcessingResult
                    {
                        TotalFiles = Files.Count,
                        SuccessfullyProcessed = Files.Count(f => f.Status == "Completed"),
                        Failed = Files.Count(f => f.Status == "Failed"),
                        Skipped = Files.Count(f => f.Status == "Skipped"),
                        WorksheetsProcessed = Files.Sum(f => f.ProcessedWorksheets),
                        BlankSheetsSkipped = Files.Sum(f => f.SkippedWorksheets)
                    };

                    if (Path.GetExtension(sfd.FileName).ToLowerInvariant() == ".csv")
                    {
                        _reportService.ExportSummaryToCsv(sfd.FileName, summary, Files);
                    }
                    else
                    {
                        _reportService.ExportSummaryToTxt(sfd.FileName, summary, Files);
                    }
                    MessageBox.Show("Report exported successfully.", "Export Complete", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Failed to export report: {ex.Message}", "Export Error", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
        }

        private void LoadSavedSettings()
        {
            Settings = _settingsService.LoadSettings();
            _sourceFolder = Settings.LastFolder;
            OnPropertyChanged(nameof(SourceFolder));
            OnPropertyChanged(nameof(IsManualRangeMode));
            OnPropertyChanged(nameof(IsAutoRangeMode));
            OnPropertyChanged(nameof(StartFromA1));
            OnPropertyChanged(nameof(CustomStartEnabled));
            OnPropertyChanged(nameof(CustomStartPosition));
            OnPropertyChanged(nameof(SelectedPaperSize));
            OnPropertyChanged(nameof(SelectedOrientation));
        }

        public void SaveCurrentSettings()
        {
            Settings.LastFolder = SourceFolder;
            _settingsService.SaveSettings(Settings);
        }
    }
}
