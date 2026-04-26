using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlPilot.Services
{
    internal static class ExcelWorkbookIdentity
    {
        private const string TemporaryNotesGroupPrefix = "temporary:";
        private const string FileNotesGroupPrefix = "file:";

        // Matches version suffixes to strip: _v1, _ver2.1, _version3, _2024, _20240426
        private static readonly Regex NotesGroupSuffixRegex = new Regex(
            @"_(?:(?:v|ver|version)\d+(?:\.\d+)*|\d{4}|\d{8})$",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        public static string BuildKey(string workbookName, string fullPath)
        {
            return NormalizeKey(
                string.IsNullOrWhiteSpace(fullPath)
                    ? workbookName
                    : fullPath);
        }

        public static string BuildNotesGroupKey(string workbookName, string fullPath)
        {
            if (string.IsNullOrWhiteSpace(fullPath))
            {
                if (string.IsNullOrWhiteSpace(workbookName))
                {
                    return null;
                }

                return NormalizeNotesGroupKey(TemporaryNotesGroupPrefix + (workbookName ?? string.Empty));
            }

            var directoryPath = Path.GetDirectoryName(fullPath) ?? string.Empty;
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(fullPath);
            if (string.IsNullOrWhiteSpace(fileNameWithoutExtension))
            {
                return NormalizeNotesGroupKey(FileNotesGroupPrefix + fullPath);
            }

            var canonicalBaseName = StripFinalNotesGroupSuffix(fileNameWithoutExtension);
            var canonicalPath = string.IsNullOrWhiteSpace(directoryPath)
                ? canonicalBaseName
                : Path.Combine(directoryPath, canonicalBaseName);

            return NormalizeNotesGroupKey(FileNotesGroupPrefix + canonicalPath);
        }

        public static string ResolveFullPath(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                return null;
            }

            return string.IsNullOrWhiteSpace(workbook.Path)
                ? workbook.Name
                : workbook.FullName;
        }

        public static string ResolveKey(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                return null;
            }

            return BuildKey(workbook.Name, ResolveFullPath(workbook));
        }

        public static string NormalizeKey(string value)
        {
            return string.IsNullOrEmpty(value)
                ? value
                : value.Normalize(NormalizationForm.FormC);
        }

        public static bool EqualsKey(string left, string right)
        {
            return string.Equals(
                NormalizeKey(left),
                NormalizeKey(right),
                StringComparison.OrdinalIgnoreCase);
        }

        private static string StripFinalNotesGroupSuffix(string fileNameWithoutExtension)
        {
            return string.IsNullOrEmpty(fileNameWithoutExtension)
                ? fileNameWithoutExtension
                : NotesGroupSuffixRegex.Replace(fileNameWithoutExtension, string.Empty, 1);
        }

        private static string NormalizeNotesGroupKey(string value)
        {
            var normalized = NormalizeKey(value);
            return string.IsNullOrEmpty(normalized)
                ? normalized
                : normalized.ToUpperInvariant();
        }
    }
}
