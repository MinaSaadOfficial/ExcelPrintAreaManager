using System;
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
                string timestamp = err.Timestamp.ToString("yyyy-MM-dd HH:mm:ss");
                string file = EscapeCsvField(err.FileName);
                string path = EscapeCsvField(err.FullPath);
                string sheet = EscapeCsvField(err.Worksheet);
                string op = EscapeCsvField(err.Operation);
                string msg = EscapeCsvField(err.ErrorMessage);

                sb.AppendLine($"{timestamp},{file},{path},{sheet},{op},{msg}");
            }

            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        public void ExportErrorsToTxt(string filePath, IEnumerable<ErrorLogEntry> errors)
        {
            var sb = new StringBuilder();
            sb.AppendLine("==========================================================================");
            sb.AppendLine("                       EXCEL PRINT AREA MANAGER - ERROR LOG               ");
            sb.AppendLine("==========================================================================");
            sb.AppendLine($"Generated: {DateTime.Now}");
            sb.AppendLine();

            foreach (var err in errors)
            {
                sb.AppendLine($"[{err.Timestamp:yyyy-MM-dd HH:mm:ss}]");
                sb.AppendLine($"File:      {err.FullPath}");
                if (!string.IsNullOrEmpty(err.Worksheet)) sb.AppendLine($"Sheet:     {err.Worksheet}");
                sb.AppendLine($"Operation: {err.Operation}");
                sb.AppendLine($"Error:     {err.ErrorMessage}");
                sb.AppendLine("--------------------------------------------------------------------------");
            }

            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        public void ExportSummaryToCsv(string filePath, ProcessingResult summary, IEnumerable<FileProcessingResult> fileResults)
        {
            var sb = new StringBuilder();
            sb.AppendLine("EXCEL PRINT AREA MANAGER - BATCH PROCESSING SUMMARY");
            sb.AppendLine($"Exported,{DateTime.Now}");
            sb.AppendLine($"Total Files,{summary.TotalFiles}");
            sb.AppendLine($"Successes,{summary.SuccessfullyProcessed}");
            sb.AppendLine($"Failures,{summary.Failed}");
            sb.AppendLine($"Skipped,{summary.Skipped}");
            sb.AppendLine($"Sheets Processed,{summary.WorksheetsProcessed}");
            sb.AppendLine($"Blank Sheets Skipped,{summary.BlankSheetsSkipped}");
            sb.AppendLine($"Elapsed Duration,{summary.ElapsedTime:hh\\:mm\\:ss}");
            sb.AppendLine();
            sb.AppendLine("File Index,File Name,Full Path,Status,Worksheets,Processed,Skipped,Details");

            foreach (var file in fileResults)
            {
                string idx = file.Index.ToString();
                string name = EscapeCsvField(file.FileName);
                string path = EscapeCsvField(file.FullPath);
                string status = EscapeCsvField(file.Status);
                string sheets = file.TotalWorksheets.ToString();
                string proc = file.ProcessedWorksheets.ToString();
                string skip = file.SkippedWorksheets.ToString();
                string det = EscapeCsvField(file.Details);

                sb.AppendLine($"{idx},{name},{path},{status},{sheets},{proc},{skip},{det}");
            }

            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        public void ExportSummaryToTxt(string filePath, ProcessingResult summary, IEnumerable<FileProcessingResult> fileResults)
        {
            var sb = new StringBuilder();
            sb.AppendLine("==========================================================================");
            sb.AppendLine("                EXCEL PRINT AREA MANAGER - PROCESSING REPORT               ");
            sb.AppendLine("==========================================================================");
            sb.AppendLine($"Export Date: {DateTime.Now}");
            sb.AppendLine($"Elapsed:     {summary.ElapsedTime:hh\\:mm\\:ss}");
            sb.AppendLine();
            sb.AppendLine($"Total Files:             {summary.TotalFiles}");
            sb.AppendLine($"Successfully Processed:  {summary.SuccessfullyProcessed}");
            sb.AppendLine($"Failed:                  {summary.Failed}");
            sb.AppendLine($"Skipped:                 {summary.Skipped}");
            sb.AppendLine($"Worksheets Processed:    {summary.WorksheetsProcessed}");
            sb.AppendLine($"Blank Sheets Skipped:    {summary.BlankSheetsSkipped}");
            sb.AppendLine();
            sb.AppendLine("FILE DETAILS:");
            sb.AppendLine("--------------------------------------------------------------------------");

            foreach (var file in fileResults)
            {
                sb.AppendLine($"#{file.Index} [{file.Status}] - {file.FileName}");
                sb.AppendLine($"  Path:         {file.FullPath}");
                sb.AppendLine($"  Worksheets:   Total: {file.TotalWorksheets} | Processed: {file.ProcessedWorksheets} | Skipped: {file.SkippedWorksheets}");
                sb.AppendLine($"  Details:      {file.Details}");
                sb.AppendLine();
            }

            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }

        private string EscapeCsvField(string field)
        {
            if (string.IsNullOrEmpty(field)) return string.Empty;
            
            // If field contains comma, quote, or newline, escape it
            if (field.Contains(",") || field.Contains("\"") || field.Contains("\n") || field.Contains("\r"))
            {
                return "\"" + field.Replace("\"", "\"\"") + "\"";
            }
            return field;
        }
    }
}
