// The portable tests run without a live SSMS instance. Fail if the mail export
// unexpectedly reaches into the active editor or the user's Excel preferences.
using System;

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

    internal static class SettingsManager
    {
        internal sealed class ExcelExportSettings
        {
            public bool includeSourceQuery = false;
            public bool addAutofilter = false;
            public bool exportBoolsAsNumbers = false;
        }

        internal sealed class SmtpSettings
        {
            public bool hasBeenConfiguredAndTested = false;
            public string ServerName = null;
            public int Port = 587;
            public bool EnableSsl = true;
            public string Username = null;
            public string Password = null;
        }

        public static ExcelExportSettings GetExcelExportSettings() => throw new InvalidOperationException("Unexpected settings access.");
    }
}
