using System;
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
        public double ProcessingSpeed { get; set; } // files/min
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

        public void Pause()
        {
            _pauseEvent.Reset();
        }

        public void Resume()
        {
            _pauseEvent.Set();
        }

        public async Task<ProcessingResult> ProcessBatchAsync(
            string rootFolder,
            List<FileProcessingResult> filesToProcess,
            PrintSettings settings,
            List<ErrorLogEntry> errorLog,
            IProgress<ProgressInfo> progressReporter,
            CancellationToken cancellationToken)
        {
            var summary = new ProcessingResult
            {
                TotalFiles = filesToProcess.Count,
                SuccessfullyProcessed = 0,
                Failed = 0,
                Skipped = 0,
                WorksheetsProcessed = 0,
                BlankSheetsSkipped = 0
            };

            if (filesToProcess.Count == 0)
            {
                return summary;
            }

            var timeEstimator = new TimeEstimator();

            // Run on background thread
            await Task.Run(() =>
            {
                try
                {
                    _excelService.StartExcel();

                    for (int i = 0; i < filesToProcess.Count; i++)
                    {
                        // 1. Check for Cancellation
                        if (cancellationToken.IsCancellationRequested)
                        {
                            MarkRemainingAsCancelled(filesToProcess, i);
                            break;
                        }

                        // 2. Handle Pause/Resume (respects Cancellation too)
                        try
                        {
                            _pauseEvent.Wait(cancellationToken);
                        }
                        catch (OperationCanceledException)
                        {
                            MarkRemainingAsCancelled(filesToProcess, i);
                            break;
                        }

                        var fileResult = filesToProcess[i];
                        fileResult.Status = "Processing";
                        fileResult.Details = "Opening workbook...";

                        // Report starting of file
                        timeEstimator.Calculate(i, summary.TotalFiles, out TimeSpan elapsedSoFar, out string eta, out double speed);
                        progressReporter?.Report(new ProgressInfo
                        {
                            ProcessedFiles = i,
                            TotalFiles = summary.TotalFiles,
                            CurrentFileName = fileResult.FileName,
                            CurrentWorksheet = "Starting...",
                            ProcessedWorksheets = summary.WorksheetsProcessed,
                            BlankSheetsSkipped = summary.BlankSheetsSkipped,
                            FailedFiles = summary.Failed,
                            SkippedFiles = summary.Skipped,
                            ElapsedTime = FormatTimeSpan(elapsedSoFar),
                            RemainingTime = eta,
                            ProcessingSpeed = speed
                        });

                        try
                        {
                            _excelService.ProcessWorkbook(
                                filePath: fileResult.FullPath,
                                rootFolder: rootFolder,
                                settings: settings,
                                fileResult: fileResult,
                                errorLog: errorLog,
                                onWorksheetProgress: (sheetName, idx, total) =>
                                {
                                    // Report sheet progress
                                    progressReporter?.Report(new ProgressInfo
                                    {
                                        ProcessedFiles = i,
                                        TotalFiles = summary.TotalFiles,
                                        CurrentFileName = fileResult.FileName,
                                        CurrentWorksheet = $"{sheetName} ({idx}/{total})",
                                        ProcessedWorksheets = summary.WorksheetsProcessed,
                                        BlankSheetsSkipped = summary.BlankSheetsSkipped,
                                        FailedFiles = summary.Failed,
                                        SkippedFiles = summary.Skipped,
                                        ElapsedTime = FormatTimeSpan(elapsedSoFar),
                                        RemainingTime = eta,
                                        ProcessingSpeed = speed
                                    });
                                }
                            );

                            if (fileResult.Status == "Completed")
                            {
                                summary.SuccessfullyProcessed++;
                                summary.WorksheetsProcessed += fileResult.ProcessedWorksheets;
                                summary.BlankSheetsSkipped += fileResult.SkippedWorksheets;
                            }
                            else if (fileResult.Status == "Failed")
                            {
                                summary.Failed++;
                            }
                        }
                        catch (Exception ex)
                        {
                            fileResult.Status = "Failed";
                            fileResult.Details = $"Processing Crash: {ex.Message}";
                            summary.Failed++;

                            lock (errorLog)
                            {
                                errorLog.Add(new ErrorLogEntry
                                {
                                    Timestamp = DateTime.Now,
                                    FileName = fileResult.FileName,
                                    FullPath = fileResult.FullPath,
                                    Worksheet = "",
                                    Operation = "File Level Loop Exception",
                                    ErrorMessage = ex.Message
                                });
                            }
                        }

                        // Report ending of current file
                        int completedCount = i + 1;
                        timeEstimator.Calculate(completedCount, summary.TotalFiles, out TimeSpan elapsed, out string nextEta, out double finalSpeed);
                        
                        summary.ElapsedTime = elapsed;

                        progressReporter?.Report(new ProgressInfo
                        {
                            ProcessedFiles = completedCount,
                            TotalFiles = summary.TotalFiles,
                            CurrentFileName = fileResult.FileName,
                            CurrentWorksheet = "Done",
                            ProcessedWorksheets = summary.WorksheetsProcessed,
                            BlankSheetsSkipped = summary.BlankSheetsSkipped,
                            FailedFiles = summary.Failed,
                            SkippedFiles = summary.Skipped,
                            ElapsedTime = FormatTimeSpan(elapsed),
                            RemainingTime = nextEta,
                            ProcessingSpeed = finalSpeed
                        });
                    }
                }
                finally
                {
                    _excelService.StopExcel();
                }
            }, cancellationToken);

            return summary;
        }

        private void MarkRemainingAsCancelled(List<FileProcessingResult> files, int startIndex)
        {
            for (int k = startIndex; k < files.Count; k++)
            {
                if (files[k].Status == "Pending" || files[k].Status == "Processing")
                {
                    files[k].Status = "Cancelled";
                    files[k].Details = "Processing cancelled by user.";
                }
            }
        }

        private string FormatTimeSpan(TimeSpan ts)
        {
            return string.Format("{0:00}:{1:00}:{2:00}", (int)ts.TotalHours, ts.Minutes, ts.Seconds);
        }
    }
}
