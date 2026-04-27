using System;
using System.IO;

namespace XlHub.Services
{
    internal static class AppStorageService
    {
        private const string AppDataDirectoryName = "XL Hub";
        private const string LegacyAppDataDirectoryName = "XL Pilot";

        public static string GetAppDataDirectory()
        {
            var appDataDirectory = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            var currentDirectory = Path.Combine(appDataDirectory, AppDataDirectoryName);
            var legacyDirectory = Path.Combine(appDataDirectory, LegacyAppDataDirectoryName);

            MigrateLegacyAppDataDirectory(legacyDirectory, currentDirectory);
            Directory.CreateDirectory(currentDirectory);
            return currentDirectory;
        }

        private static void MigrateLegacyAppDataDirectory(string legacyDirectory, string currentDirectory)
        {
            if (string.IsNullOrWhiteSpace(legacyDirectory) ||
                string.IsNullOrWhiteSpace(currentDirectory) ||
                Directory.Exists(currentDirectory) ||
                !Directory.Exists(legacyDirectory))
            {
                return;
            }

            try
            {
                Directory.CreateDirectory(currentDirectory);
                CopyFileIfMissing(
                    Path.Combine(legacyDirectory, "pane-state.ini"),
                    Path.Combine(currentDirectory, "pane-state.ini"));
                CopyDirectoryIfMissing(
                    Path.Combine(legacyDirectory, "notes"),
                    Path.Combine(currentDirectory, "notes"));
            }
            catch (Exception exception)
            {
                ExcelInteropTrace.TraceComError(nameof(MigrateLegacyAppDataDirectory), exception);
            }
        }

        private static void CopyDirectoryIfMissing(string sourceDirectory, string destinationDirectory)
        {
            if (!Directory.Exists(sourceDirectory) ||
                Directory.Exists(destinationDirectory))
            {
                return;
            }

            Directory.CreateDirectory(destinationDirectory);
            foreach (var sourceFilePath in Directory.GetFiles(sourceDirectory))
            {
                CopyFileIfMissing(
                    sourceFilePath,
                    Path.Combine(destinationDirectory, Path.GetFileName(sourceFilePath)));
            }
        }

        private static void CopyFileIfMissing(string sourceFilePath, string destinationFilePath)
        {
            if (!File.Exists(sourceFilePath) ||
                File.Exists(destinationFilePath))
            {
                return;
            }

            File.Copy(sourceFilePath, destinationFilePath, overwrite: false);
        }
    }
}
