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
    internal sealed class HealthDashboard_ServerCommand
    {
        /// <summary>
        /// Command ID.
        /// </summary>
        public const int CommandId = 4140;

        /// <summary>
        /// Command menu group (command set GUID).
        /// </summary>
        public static readonly Guid CommandSet = new Guid("45457e02-6dec-4a4d-ab22-c9ee126d23c5");

        /// <summary>
        /// VS Package that provides this command, not null.
        /// </summary>
        private readonly AsyncPackage package;

        /// <summary>
        /// Initializes a new instance of the <see cref="HealthDashboard_ServerCommand"/> class.
        /// Adds our command handlers for menu (commands must exist in the command table file)
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        /// <param name="commandService">Command service to add command to, not null.</param>
        private HealthDashboard_ServerCommand(AsyncPackage package, OleMenuCommandService commandService)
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
        public static HealthDashboard_ServerCommand Instance
        {
            get;
            private set;
        }

        /// <summary>
        /// Gets the service provider from the owner package.
        /// </summary>
        private Microsoft.VisualStudio.Shell.IAsyncServiceProvider ServiceProvider
        {
            get
            {
                return this.package;
            }
        }

        /// <summary>
        /// Initializes the singleton instance of the command.
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        public static async Task InitializeAsync(AsyncPackage package)
        {
            // Switch to the main thread - the call to AddCommand in HealthDashboard_ServerCommand's constructor requires
            // the UI thread.
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(package.DisposalToken);

            OleMenuCommandService commandService = await package.GetServiceAsync((typeof(IMenuCommandService))) as OleMenuCommandService;
            Instance = new HealthDashboard_ServerCommand(package, commandService);
        }

        private void ShowConnectionWarning(string message)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            VsShellUtilities.ShowMessageBox(package, message, "Server Health", OLEMSGICON.OLEMSGICON_WARNING,
                OLEMSGBUTTON.OLEMSGBUTTON_OK, OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
        }

        /// <summary>
        /// Shows the tool window when the menu item is clicked.
        /// </summary>
        /// <param name="sender">The event sender.</param>
        /// <param name="e">The event args.</param>
        private void Execute(object sender, EventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();

            // Capture before creating the document. Focus changes during Show must not
            // silently redirect polling or a diagnostic editor to another connection.
            ScriptFactoryAccess.ConnectionInfo target;
            try
            {
                target = ScriptFactoryAccess.GetCurrentConnectionInfoFromObjectExplorer(inMaster: true);
            }
            catch (Exception ex)
            {
                ShowConnectionWarning("Cannot read the selected connection. " + MetricsService.ErrorMessage(ex));
                return;
            }
            if (string.IsNullOrWhiteSpace(target?.FullConnectionString))
            {
                ShowConnectionWarning("Select a connected SQL Server in Object Explorer.");
                return;
            }

            int id = ((AxialSqlToolsPackage)package).GetNextToolWindowId();
            var window = package.FindToolWindow(typeof(HealthDashboard_Server), id, true) as HealthDashboard_Server;
            if (window?.Frame == null) throw new NotSupportedException("Cannot create the Server Health window.");
            window.Initialize(target);
            ToolWindowDisplay.ShowAsDocument(window);
        }
    }
}
