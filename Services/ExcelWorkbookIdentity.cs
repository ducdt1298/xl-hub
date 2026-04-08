using System;
using System.Text;
using Excel = Microsoft.Office.Interop.Excel;

namespace XlPilot.Services
{
    internal static class ExcelWorkbookIdentity
    {
        public static string BuildKey(string workbookName, string fullPath)
        {
            return NormalizeKey(
                string.IsNullOrWhiteSpace(fullPath)
                    ? workbookName
                    : fullPath);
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
    }
}
