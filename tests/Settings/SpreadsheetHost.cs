using System;

// Portable export tests must not use a real editor, user settings or credentials.
namespace Microsoft.VisualStudio.Shell
{
    internal static class ThreadHelper
    {
        public static void ThrowIfNotOnUIThread() => throw new InvalidOperationException("Unexpected SSMS dependency.");
    }
}

namespace AxialSqlTools
{
    internal static class ScriptFactoryAccess
    {
        public static string GetActiveQueryWindowText() => throw new InvalidOperationException("Unexpected editor access.");
    }

    public static class SettingsManager
    {
        public sealed class ExcelExportSettings
        {
            public bool includeSourceQuery, addAutofilter, exportBoolsAsNumbers;
        }

        public sealed class GoogleSheetsSettings
        {
            public string clientId, clientSecret, refreshToken;
            public bool includeSourceQuery, exportBoolsAsNumbers;
            public string GetSpreadsheetTitle() => "Example";
        }

        public static string LastSaveError => "Unexpected settings access.";
        public static ExcelExportSettings GetExcelExportSettings() => throw new InvalidOperationException(LastSaveError);
        public static GoogleSheetsSettings GetGoogleSheetsSettings() => throw new InvalidOperationException(LastSaveError);
        public static bool SaveGoogleSheetsSettings(GoogleSheetsSettings _) => throw new InvalidOperationException(LastSaveError);
    }
}
