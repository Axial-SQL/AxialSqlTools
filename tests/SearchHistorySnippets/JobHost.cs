// Minimum SSMS surface for exercising the production selection and copy logic.
// The stub constructs a closed connection. No test connects to a server.
namespace Microsoft.SqlServer.Management.Common
{
    internal sealed class SqlConnectionInfo
    {
        public string ServerName, DatabaseName, UserName;
        public int Authentication { get; set; }
        public SqlConnectionInfo Copy() => (SqlConnectionInfo)MemberwiseClone();
        public System.IDisposable CreateConnectionObject() => new Data.SqlClient.SqlConnection(
            new Data.SqlClient.SqlConnectionStringBuilder { DataSource = ServerName, InitialCatalog = DatabaseName }.ConnectionString);
    }
}

namespace Microsoft.SqlServer.Management.UI.VSIntegration.ObjectExplorer
{
    internal interface INodeInformation
    {
        object Connection { get; }
        string UrnPath { get; }
        string NavigationContext { get; }
        string Context { get; }
        string InvariantName { get; }
    }
}

namespace Microsoft.VisualStudio.Shell
{
    internal static class ThreadHelper
    {
        public static void ThrowIfNotOnUIThread() { }
    }
}
