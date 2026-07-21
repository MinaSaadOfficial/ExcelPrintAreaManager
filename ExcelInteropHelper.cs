using System;
using System.Runtime.InteropServices;

namespace ExcelPrintAreaManager.Helpers
{
    public static class ExcelInteropHelper
    {
        /// <summary>
        /// Safely releases a COM reference and sets it to null.
        /// </summary>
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
                System.Diagnostics.Debug.WriteLine($"Failed to release COM object: {ex.Message}");
            }
            finally
            {
                obj = null;
            }
        }

        /// <summary>
        /// Forcefully triggers full garbage collection to clean up outstanding COM wrappers.
        /// </summary>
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
}
