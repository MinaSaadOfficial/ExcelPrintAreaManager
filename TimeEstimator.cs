using System;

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
                // Format HH:mm:ss
                etaString = string.Format("{0:00}:{1:00}:{2:00}",
                    (int)remainingTime.TotalHours,
                    remainingTime.Minutes,
                    remainingTime.Seconds);
            }
        }
    }
}
