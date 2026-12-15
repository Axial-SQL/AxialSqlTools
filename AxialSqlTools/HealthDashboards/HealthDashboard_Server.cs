using Microsoft.VisualStudio.Shell;
using System;
using System.Runtime.InteropServices;

namespace AxialSqlTools
{
    [Guid("dd71d961-c184-4f59-b9fa-bc523472ad04")]
    public sealed class HealthDashboard_Server : ToolWindowPane
    {
        private readonly HealthDashboard_ServerControl dashboard = new HealthDashboard_ServerControl();

        public HealthDashboard_Server() : base(null)
        {
            Caption = "Server Health";
            Content = dashboard;
        }

        internal void Initialize(ScriptFactoryAccess.ConnectionInfo connection)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            Caption = "Server Health | " + connection.ServerName;
            dashboard.StartMonitoring(connection);
        }

        protected override void OnClose()
        {
            dashboard.Dispose();
            base.OnClose();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) dashboard.Dispose();
            base.Dispose(disposing);
        }
    }
}
