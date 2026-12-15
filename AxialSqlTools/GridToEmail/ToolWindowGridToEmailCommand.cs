using System;
using System.ComponentModel.Design;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using Task = System.Threading.Tasks.Task;

namespace AxialSqlTools
{
    /// <summary>
    /// Command handler
    /// </summary>
    internal sealed class ToolWindowGridToEmailCommand
    {
        /// <summary>
        /// Command ID.
        /// </summary>
        public const int CommandId = 4139;

        /// <summary>
        /// Command menu group (command set GUID).
        /// </summary>
        public static readonly Guid CommandSet = new Guid("45457e02-6dec-4a4d-ab22-c9ee126d23c5");

        /// <summary>
        /// VS Package that provides this command, not null.
        /// </summary>
        private readonly AxialSqlToolsPackage package;

        /// <summary>
        /// Initializes a new instance of the <see cref="ToolWindowGridToEmailCommand"/> class.
        /// Adds our command handlers for menu (commands must exist in the command table file)
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        /// <param name="commandService">Command service to add command to, not null.</param>
        private ToolWindowGridToEmailCommand(AxialSqlToolsPackage package, OleMenuCommandService commandService)
        {
            this.package = package ?? throw new ArgumentNullException(nameof(package));
            commandService = commandService ?? throw new ArgumentNullException(nameof(commandService));

            var menuCommandID = new CommandID(CommandSet, CommandId);
            var menuItem = new MenuCommand(this.Execute, menuCommandID);
            commandService.AddCommand(menuItem);
        }

        /// <summary>
        /// Gets the instance of the command.
        /// </summary>
        public static ToolWindowGridToEmailCommand Instance
        {
            get;
            private set;
        }

        /// <summary>
        /// Initializes the singleton instance of the command.
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        public static async Task InitializeAsync(AxialSqlToolsPackage package)
        {
            // Switch to the main thread - the call to AddCommand in ToolWindowGridToEmailCommand's constructor requires
            // the UI thread.
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(package.DisposalToken);

            OleMenuCommandService commandService = await package.GetServiceAsync((typeof(IMenuCommandService))) as OleMenuCommandService;
            Instance = new ToolWindowGridToEmailCommand(package, commandService);
        }

        /// <summary>
        /// Shows the tool window when the menu item is clicked.
        /// </summary>
        /// <param name="sender">The event sender.</param>
        /// <param name="e">The event args.</param>
        private void Execute(object sender, EventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();

            try
            {
                // Capture only once, while the original editor still owns the selection.
                var tables = GridAccess.GetDataTables(failOnError: true);
                if (tables.Count == 0)
                {
                    Warn("No result sets are available for email export.");
                    return;
                }

                var connection = ScriptFactoryAccess.GetCurrentConnectionInfo();
                var query = ScriptFactoryAccess.GetActiveQueryWindowText();
                // One transient document per draft, just like Quick Manage.
                var pane = package.FindToolWindow(typeof(ToolWindowGridToEmail), package.GetNextToolWindowId(), true);
                if (!(pane?.Content is ToolWindowGridToEmailControl composer) || pane.Frame == null)
                    throw new NotSupportedException("Cannot create the Grid to Email window.");

                try
                {
                    composer.PrepareDraft(tables, connection, query);
                    ToolWindowDisplay.ShowAsDocument(pane);
                }
                catch
                {
                    composer.Dispose();
                    throw;
                }
            }
            catch (Exception ex)
            {
                AxialSqlToolsPackage._logger?.Error(ex, "Could not open Grid to Email.");
                Warn("Could not prepare the export. Check that all result grids have finished loading and try again.");
            }
        }

        private void Warn(string message)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            VsShellUtilities.ShowMessageBox(package, message, "Grid to Email", OLEMSGICON.OLEMSGICON_WARNING,
                OLEMSGBUTTON.OLEMSGBUTTON_OK, OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
        }
    }
}
