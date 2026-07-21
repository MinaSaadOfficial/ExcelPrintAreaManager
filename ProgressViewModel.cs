using System;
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
            set
            {
                if (SetProperty(ref _isPaused, value))
                {
                    OnPropertyChanged(nameof(PauseButtonText));
                    StatusMessage = _isPaused ? "Processing paused after current file finishes." : "Processing Files...";
                }
            }
        }

        public int ProcessedFiles
        {
            get => _processedFiles;
            set
            {
                if (SetProperty(ref _processedFiles, value))
                {
                    OnPropertyChanged(nameof(ProgressPercentage));
                }
            }
        }

        public int TotalFiles
        {
            get => _totalFiles;
            set
            {
                if (SetProperty(ref _totalFiles, value))
                {
                    OnPropertyChanged(nameof(ProgressPercentage));
                }
            }
        }

        public double ProgressPercentage
        {
            get
            {
                if (TotalFiles <= 0) return 0;
                return Math.Round((double)ProcessedFiles / TotalFiles * 100.0, 1);
            }
        }

        public string CurrentFileName
        {
            get => _currentFileName;
            set => SetProperty(ref _currentFileName, value);
        }

        public string CurrentWorksheet
        {
            get => _currentWorksheet;
            set => SetProperty(ref _currentWorksheet, value);
        }

        public int ProcessedWorksheets
        {
            get => _processedWorksheets;
            set => SetProperty(ref _processedWorksheets, value);
        }

        public int BlankSheetsSkipped
        {
            get => _blankSheetsSkipped;
            set => SetProperty(ref _blankSheetsSkipped, value);
        }

        public int FailedFiles
        {
            get => _failedFiles;
            set => SetProperty(ref _failedFiles, value);
        }

        public int SkippedFiles
        {
            get => _skippedFiles;
            set => SetProperty(ref _skippedFiles, value);
        }

        public string ElapsedTime
        {
            get => _elapsedTime;
            set => SetProperty(ref _elapsedTime, value);
        }

        public string RemainingTime
        {
            get => _remainingTime;
            set => SetProperty(ref _remainingTime, value);
        }

        public double ProcessingSpeed
        {
            get => _processingSpeed;
            set => SetProperty(ref _processingSpeed, value);
        }

        public string StatusMessage
        {
            get => _statusMessage;
            set => SetProperty(ref _statusMessage, value);
        }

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
            if (_processingService.IsPaused)
            {
                _processingService.Resume();
                IsPaused = false;
            }
            else
            {
                _processingService.Pause();
                IsPaused = true;
            }
        }
    }
}
