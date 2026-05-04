using System;
using System.Globalization;
using System.Text;

namespace XlHub.Services
{
    internal sealed class GoToTarget
    {
        public GoToTarget(string sheetName, int rowNumber, int? columnNumber, bool usesActiveColumn)
        {
            SheetName = string.IsNullOrWhiteSpace(sheetName) ? null : sheetName.Trim();
            RowNumber = rowNumber;
            ColumnNumber = columnNumber;
            UsesActiveColumn = usesActiveColumn;
        }

        public string SheetName { get; }

        public int RowNumber { get; }

        public int? ColumnNumber { get; }

        public bool UsesActiveColumn { get; }
    }

    internal static class GoToParser
    {
        internal const int MaxExcelRow = 1048576;
        internal const int MaxExcelColumn = 16384;

        public static bool TryParse(string input, out GoToTarget target, out string error)
        {
            target = null;
            error = null;

            if (string.IsNullOrWhiteSpace(input))
            {
                error = "Hãy nhập dòng, dòng:cột hoặc địa chỉ ô.";
                return false;
            }

            if (!TrySplitSheetPrefix(input.Trim(), out var sheetName, out var referenceText, out error))
            {
                return false;
            }

            if (string.IsNullOrWhiteSpace(referenceText))
            {
                error = "Thiếu vị trí cần đi tới sau tên sheet.";
                return false;
            }

            if (TryParseLineAndColumn(referenceText, out var rowNumber, out var columnNumber, out error))
            {
                target = new GoToTarget(sheetName, rowNumber, columnNumber, usesActiveColumn: false);
                return true;
            }

            if (TryParseA1Reference(referenceText, out rowNumber, out columnNumber, out error))
            {
                target = new GoToTarget(sheetName, rowNumber, columnNumber, usesActiveColumn: false);
                return true;
            }

            if (TryParseRowOnly(referenceText, out rowNumber, out error))
            {
                target = new GoToTarget(sheetName, rowNumber, null, usesActiveColumn: true);
                return true;
            }

            if (string.IsNullOrWhiteSpace(error))
            {
                error = "Cú pháp Go To không hợp lệ.";
            }

            return false;
        }

        private static bool TrySplitSheetPrefix(
            string input,
            out string sheetName,
            out string referenceText,
            out string error)
        {
            sheetName = null;
            referenceText = input ?? string.Empty;
            error = null;

            if (string.IsNullOrWhiteSpace(input))
            {
                return true;
            }

            if (input[0] == '\'')
            {
                var builder = new StringBuilder();
                var index = 1;
                while (index < input.Length)
                {
                    var current = input[index];
                    if (current == '\'')
                    {
                        if (index + 1 < input.Length && input[index + 1] == '\'')
                        {
                            builder.Append('\'');
                            index += 2;
                            continue;
                        }

                        index++;
                        if (index >= input.Length || input[index] != '!')
                        {
                            error = "Tên sheet có dấu nháy chưa đúng cú pháp.";
                            return false;
                        }

                        sheetName = builder.ToString().Trim();
                        referenceText = input.Substring(index + 1).Trim();
                        return ValidateSheetName(sheetName, out error);
                    }

                    builder.Append(current);
                    index++;
                }

                error = "Tên sheet có dấu nháy chưa đúng cú pháp.";
                return false;
            }

            var bangIndex = input.IndexOf('!');
            if (bangIndex < 0)
            {
                return true;
            }

            sheetName = input.Substring(0, bangIndex).Trim();
            referenceText = input.Substring(bangIndex + 1).Trim();
            return ValidateSheetName(sheetName, out error);
        }

        private static bool ValidateSheetName(string sheetName, out string error)
        {
            error = null;
            if (!string.IsNullOrWhiteSpace(sheetName))
            {
                return true;
            }

            error = "Tên sheet không được để trống.";
            return false;
        }

        private static bool TryParseRowOnly(string input, out int rowNumber, out string error)
        {
            error = null;
            return TryParsePositiveInteger(input, MaxExcelRow, "Số dòng", out rowNumber, out error);
        }

        private static bool TryParseLineAndColumn(
            string input,
            out int rowNumber,
            out int columnNumber,
            out string error)
        {
            rowNumber = 0;
            columnNumber = 0;
            error = null;

            var separatorIndex = input.IndexOf(':');
            if (separatorIndex < 0 || input.IndexOf(':', separatorIndex + 1) >= 0)
            {
                return false;
            }

            var rowText = input.Substring(0, separatorIndex).Trim();
            var columnText = input.Substring(separatorIndex + 1).Trim();
            if (!TryParsePositiveInteger(rowText, MaxExcelRow, "Số dòng", out rowNumber, out error))
            {
                return false;
            }

            return TryParsePositiveInteger(columnText, MaxExcelColumn, "Số cột", out columnNumber, out error);
        }

        private static bool TryParseA1Reference(
            string input,
            out int rowNumber,
            out int columnNumber,
            out string error)
        {
            rowNumber = 0;
            columnNumber = 0;
            error = null;

            var normalized = (input ?? string.Empty).Trim().Replace("$", string.Empty);
            if (normalized.Length == 0)
            {
                return false;
            }

            var index = 0;
            while (index < normalized.Length && IsColumnCharacter(normalized[index]))
            {
                index++;
            }

            if (index <= 0 || index >= normalized.Length)
            {
                return false;
            }

            var columnToken = normalized.Substring(0, index).ToUpperInvariant();
            var rowToken = normalized.Substring(index);
            if (!TryConvertColumnName(columnToken, out columnNumber))
            {
                error = "Địa chỉ ô có cột không hợp lệ.";
                return false;
            }

            if (columnNumber > MaxExcelColumn)
            {
                error = $"Số cột không được lớn hơn {MaxExcelColumn.ToString(CultureInfo.InvariantCulture)}.";
                return false;
            }

            if (!TryParsePositiveInteger(rowToken, MaxExcelRow, "Số dòng", out rowNumber, out error))
            {
                return false;
            }

            for (var characterIndex = index; characterIndex < normalized.Length; characterIndex++)
            {
                if (!char.IsDigit(normalized[characterIndex]))
                {
                    error = "Địa chỉ ô không hợp lệ.";
                    return false;
                }
            }

            return true;
        }

        private static bool TryParsePositiveInteger(
            string input,
            int maxValue,
            string label,
            out int value,
            out string error)
        {
            value = 0;
            error = null;

            if (!int.TryParse(input, NumberStyles.None, CultureInfo.InvariantCulture, out value) || value <= 0)
            {
                error = $"{label} phải là số nguyên dương.";
                return false;
            }

            if (value > maxValue)
            {
                error = $"{label} không được lớn hơn {maxValue.ToString(CultureInfo.InvariantCulture)}.";
                return false;
            }

            return true;
        }

        private static bool TryConvertColumnName(string columnName, out int columnNumber)
        {
            columnNumber = 0;
            if (string.IsNullOrWhiteSpace(columnName))
            {
                return false;
            }

            long currentColumnNumber = 0;
            foreach (var character in columnName)
            {
                if (!IsColumnCharacter(character))
                {
                    return false;
                }

                currentColumnNumber = (currentColumnNumber * 26L) + (char.ToUpperInvariant(character) - 'A' + 1);
                if (currentColumnNumber > int.MaxValue)
                {
                    return false;
                }
            }

            columnNumber = (int)currentColumnNumber;
            return columnNumber > 0;
        }

        private static bool IsColumnCharacter(char character)
        {
            var upper = char.ToUpperInvariant(character);
            return upper >= 'A' && upper <= 'Z';
        }
    }
}
