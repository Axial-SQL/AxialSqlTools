using Microsoft.VisualStudio.Shell;
using System.Runtime.InteropServices;

namespace AxialSqlTools
{
    [Guid("ecec194e-699a-4e17-9a13-b49aa44d44a0")]
    public sealed class DistributedAgDashboardWindow : ToolWindowPane
    {
        public DistributedAgDashboardWindow() : base(null)
        {
            Caption = "AG Health Dashboard";
            var dashboard = new DistributedAgDashboardControl();
            dashboard.GroupSelected += SetCaption;
            Content = dashboard;
        }

        public void Initialize(ScriptFactoryAccess.ConnectionInfo connection, string availabilityGroupName)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            ((DistributedAgDashboardControl)Content).Initialize(connection, availabilityGroupName);
            SetCaption(availabilityGroupName ?? connection.ServerName);
        }

        private void SetCaption(string name)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            Caption = "AG Health Dashboard | " + name;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && Content is DistributedAgDashboardControl dashboard)
            {
                dashboard.GroupSelected -= SetCaption;
                dashboard.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
