using System;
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
            if (string.IsNullOrWhiteSpace(rootPath) || !Directory.Exists(rootPath))
            {
                return summary;
            }

            var files = new List<string>();
            int foldersCount = 0;
            int ignoredCount = 0;

            try
            {
                // Recursive Scan
                Queue<string> queue = new Queue<string>();
                queue.Enqueue(rootPath);

                while (queue.Count > 0)
                {
                    string currentDir = queue.Dequeue();

                    try
                    {
                        // Count subfolders
                        string[] subDirs = Directory.GetDirectories(currentDir);
                        foreach (var subDir in subDirs)
                        {
                            foldersCount++;
                            queue.Enqueue(subDir);
                        }
                    }
                    catch (UnauthorizedAccessException)
                    {
                        // Skip folder if access denied
                        continue;
                    }

                    try
                    {
                        string[] dirFiles = Directory.GetFiles(currentDir);
                        foreach (string file in dirFiles)
                        {
                            string fileName = Path.GetFileName(file);
                            string extension = Path.GetExtension(file).ToLowerInvariant();

                            // Filter temporary or non-excel files
                            if (fileName.StartsWith("~$"))
                            {
                                ignoredCount++;
                                continue;
                            }

                            if (SupportedExtensions.Contains(extension))
                            {
                                files.Add(file);
                            }
                            else if (extension == ".csv" || extension == ".txt" || extension == ".pdf" || extension == ".docx")
                            {
                                ignoredCount++;
                            }
                        }
                    }
                    catch (UnauthorizedAccessException)
                    {
                        continue;
                    }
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
}
