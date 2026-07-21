using System;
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
}
