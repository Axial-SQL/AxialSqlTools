using Microsoft.VisualStudio.Shell;
using System.Runtime.InteropServices;

namespace AxialSqlTools
{
    [Guid("5fea9371-d34b-40d7-a46d-7d23eda03d9c")]
    public class ToolWindowGridToEmail : ToolWindowPane
    {
        public ToolWindowGridToEmail() : base(null)
        {
            Caption = "Grid to Email";
            Content = new ToolWindowGridToEmailControl();
        }

        protected override void OnClose()
        {
            (Content as ToolWindowGridToEmailControl)?.Dispose();
            base.OnClose();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) (Content as ToolWindowGridToEmailControl)?.Dispose();
            base.Dispose(disposing);
        }
    }
}
