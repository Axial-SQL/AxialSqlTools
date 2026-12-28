using Microsoft.VisualStudio;
using Microsoft.VisualStudio.Shell.Interop;
using System;
using System.Runtime.InteropServices;
using Microsoft.VisualStudio.Shell;

namespace AxialSqlTools
{
    [Guid("a7b2c3d4-e5f6-4789-abcd-ef0123456789")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public class SnippetManagerWindow : ToolWindowPane, IVsWindowFrameNotify3
    {
        public SnippetManagerWindow() : base(null)
        {
            this.Caption = "Snippet Manager";
            this.Content = new SnippetManagerWindowControl();
        }

        public override void OnToolWindowCreated()
        {
            base.OnToolWindowCreated();
            ThreadHelper.ThrowIfNotOnUIThread();
            ErrorHandler.ThrowOnFailure(((IVsWindowFrame)Frame).SetProperty((int)__VSFPROPID.VSFPROPID_ViewHelper, this));
        }

        public int OnClose(ref uint saveOptions)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (!(Content is SnippetManagerWindowControl control) || control.CanClose()) return VSConstants.S_OK;
            ((IVsWindowFrame)Frame).Show();
            return VSConstants.E_ABORT;
        }

        public int OnShow(int show) => VSConstants.S_OK;
        public int OnMove(int x, int y, int width, int height) => VSConstants.S_OK;
        public int OnSize(int x, int y, int width, int height) => VSConstants.S_OK;
        public int OnDockableChange(int dockable, int x, int y, int width, int height) => VSConstants.S_OK;
    }
}
