using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace XlHub.Services
{
    internal enum WorkbookVersionKind
    {
        None = 0,
        Semantic = 1,
        Year = 2,
        Date = 3
    }

    internal sealed class WorkbookVersionFileInfo
    {
        public string FullPath { get; set; }

        public string NormalizedFullPath { get; set; }

        public string DirectoryPath { get; set; }

        public string FileName { get; set; }

        public string Extension { get; set; }

        public string FamilyBaseName { get; set; }

        public string FamilyDisplayName { get; set; }

        public string FamilyKey { get; set; }

        public string VersionToken { get; set; }

        public string VersionDisplayName { get; set; }

        public WorkbookVersionKind VersionKind { get; set; }

        public int[] SemanticParts { get; set; } = Array.Empty<int>();

        public int NumericValue { get; set; }
    }

    internal static class WorkbookVersionFamilyResolver
    {
        private static readonly Regex SemanticTokenRegex = new Regex(
            @"^(?:v|ver|version)(\d+(?:\.\d+)*)$",
            RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        private static readonly Regex DateTokenRegex = new Regex(
            @"^\d{8}$",
            RegexOptions.CultureInvariant);

        private static readonly Regex YearTokenRegex = new Regex(
            @"^\d{4}$",
            RegexOptions.CultureInvariant);

        public static bool TryParseFile(string fullPath, out WorkbookVersionFileInfo fileInfo)
        {
            fileInfo = null;
            if (string.IsNullOrWhiteSpace(fullPath))
            {
                return false;
            }

            var normalizedFullPath = NormalizePath(fullPath);
            var fileName = Path.GetFileName(normalizedFullPath);
            if (string.IsNullOrWhiteSpace(fileName) ||
                fileName.StartsWith("~$", StringComparison.Ordinal))
            {
                return false;
            }

            var extension = Path.GetExtension(fileName);
            var fileNameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);
            if (string.IsNullOrWhiteSpace(extension) ||
                string.IsNullOrWhiteSpace(fileNameWithoutExtension))
            {
                return false;
            }

            var segments = fileNameWithoutExtension.Split(new[] { '_' }, StringSplitOptions.RemoveEmptyEntries);
            if (segments.Length == 0)
            {
                return false;
            }

            var versionSegmentIndexes = new List<int>();
            WorkbookVersionKind versionKind = WorkbookVersionKind.None;
            string versionToken = null;
            var semanticParts = Array.Empty<int>();
            var numericValue = 0;

            for (var index = 0; index < segments.Length; index++)
            {
                if (!TryParseVersionToken(
                        segments[index],
                        out var candidateKind,
                        out var candidateToken,
                        out var candidateSemanticParts,
                        out var candidateNumericValue))
                {
                    continue;
                }

                versionSegmentIndexes.Add(index);
                versionKind = candidateKind;
                versionToken = candidateToken;
                semanticParts = candidateSemanticParts;
                numericValue = candidateNumericValue;
            }

            if (versionSegmentIndexes.Count != 1)
            {
                return false;
            }

            var familySegments = segments
                .Where((segment, index) => index != versionSegmentIndexes[0])
                .ToArray();
            if (familySegments.Length == 0)
            {
                return false;
            }

            var familyBaseName = string.Join("_", familySegments);
            var directoryPath = Path.GetDirectoryName(normalizedFullPath) ?? string.Empty;
            fileInfo = new WorkbookVersionFileInfo
            {
                FullPath = fullPath,
                NormalizedFullPath = normalizedFullPath,
                DirectoryPath = directoryPath,
                FileName = fileName,
                Extension = extension,
                FamilyBaseName = familyBaseName,
                FamilyDisplayName = familyBaseName + extension,
                FamilyKey = BuildFamilyKey(directoryPath, extension, familyBaseName),
                VersionToken = versionToken,
                VersionDisplayName = versionToken,
                VersionKind = versionKind,
                SemanticParts = semanticParts,
                NumericValue = numericValue
            };
            return true;
        }

        public static bool TryCompareVersions(
            WorkbookVersionFileInfo left,
            WorkbookVersionFileInfo right,
            out int comparison)
        {
            comparison = 0;
            if (left == null ||
                right == null ||
                left.VersionKind == WorkbookVersionKind.None ||
                right.VersionKind == WorkbookVersionKind.None ||
                left.VersionKind != right.VersionKind)
            {
                return false;
            }

            if (left.VersionKind == WorkbookVersionKind.Semantic)
            {
                comparison = CompareSemanticParts(left.SemanticParts, right.SemanticParts);
                return true;
            }

            comparison = left.NumericValue.CompareTo(right.NumericValue);
            return true;
        }

        public static string NormalizePath(string fullPath)
        {
            if (string.IsNullOrWhiteSpace(fullPath))
            {
                return string.Empty;
            }

            try
            {
                return Path.GetFullPath(fullPath);
            }
            catch
            {
                return fullPath;
            }
        }

        private static bool TryParseVersionToken(
            string segment,
            out WorkbookVersionKind versionKind,
            out string versionToken,
            out int[] semanticParts,
            out int numericValue)
        {
            versionKind = WorkbookVersionKind.None;
            versionToken = null;
            semanticParts = Array.Empty<int>();
            numericValue = 0;

            if (string.IsNullOrWhiteSpace(segment))
            {
                return false;
            }

            var semanticMatch = SemanticTokenRegex.Match(segment.Trim());
            if (semanticMatch.Success)
            {
                var parts = semanticMatch.Groups[1].Value
                    .Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(part => int.Parse(part, NumberStyles.None, CultureInfo.InvariantCulture))
                    .ToArray();
                if (parts.Length == 0)
                {
                    return false;
                }

                versionKind = WorkbookVersionKind.Semantic;
                versionToken = segment;
                semanticParts = parts;
                return true;
            }

            if (DateTokenRegex.IsMatch(segment))
            {
                versionKind = WorkbookVersionKind.Date;
                versionToken = segment;
                numericValue = int.Parse(segment, NumberStyles.None, CultureInfo.InvariantCulture);
                return true;
            }

            if (YearTokenRegex.IsMatch(segment))
            {
                versionKind = WorkbookVersionKind.Year;
                versionToken = segment;
                numericValue = int.Parse(segment, NumberStyles.None, CultureInfo.InvariantCulture);
                return true;
            }

            return false;
        }

        private static int CompareSemanticParts(IReadOnlyList<int> left, IReadOnlyList<int> right)
        {
            var maxCount = Math.Max(left?.Count ?? 0, right?.Count ?? 0);
            for (var index = 0; index < maxCount; index++)
            {
                var leftValue = index < (left?.Count ?? 0) ? left[index] : 0;
                var rightValue = index < (right?.Count ?? 0) ? right[index] : 0;
                var comparison = leftValue.CompareTo(rightValue);
                if (comparison != 0)
                {
                    return comparison;
                }
            }

            return 0;
        }

        private static string BuildFamilyKey(string directoryPath, string extension, string familyBaseName)
        {
            var builder = new StringBuilder();
            builder.Append(ExcelWorkbookIdentity.NormalizeKey(directoryPath)?.ToUpperInvariant() ?? string.Empty);
            builder.Append('|');
            builder.Append((extension ?? string.Empty).ToUpperInvariant());
            builder.Append('|');
            builder.Append(ExcelWorkbookIdentity.NormalizeKey(familyBaseName)?.ToUpperInvariant() ?? string.Empty);
            return builder.ToString();
        }
    }
}
