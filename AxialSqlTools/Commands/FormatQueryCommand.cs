using System;
using System.ComponentModel.Design;
using System.Windows.Input;
using EnvDTE;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using Task = System.Threading.Tasks.Task;

namespace AxialSqlTools
{
    /// <summary>
    /// Command handler
    /// </summary>
    internal sealed class FormatQueryCommand
    {
        /// <summary>
        /// Command ID.
        /// </summary>
        public const int CommandId = 4131;

        /// <summary>
        /// Command menu group (command set GUID).
        /// </summary>
        public static readonly Guid CommandSet = new Guid("45457e02-6dec-4a4d-ab22-c9ee126d23c5");

        /// <summary>
        /// VS Package that provides this command, not null.
        /// </summary>
        private readonly AsyncPackage package;

        /// <summary>
        /// Initializes a new instance of the <see cref="FormatQueryCommand"/> class.
        /// Adds our command handlers for menu (commands must exist in the command table file)
        /// </summary>
        /// <param name="package">Owner package, not null.</param>
        /// <param name="commandService">Command service to add command to, not null.</param>
        private FormatQueryCommand(AsyncPackage package, OleMenuCommandService commandService)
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
        public static FormatQueryCommand Instance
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
            // Switch to the main thread - the call to AddCommand in FormatQueryCommand's constructor requires
            // the UI thread.
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(package.DisposalToken);

            OleMenuCommandService commandService = await package.GetServiceAsync((typeof(IMenuCommandService))) as OleMenuCommandService;
            Instance = new FormatQueryCommand(package, commandService);
        }

        /// <summary>
        /// This function is the callback used to execute the command when the menu item is clicked.
        /// See the constructor to see how the menu item is associated with this function using
        /// OleMenuCommandService service and MenuCommand class.
        /// </summary>
        /// <param name="sender">Event sender.</param>
        /// <param name="e">Event args.</param>
        private void Execute(object sender, EventArgs e)
        {
                       
            ThreadHelper.ThrowIfNotOnUIThread();
            DTE dte = Package.GetGlobalService(typeof(DTE)) as DTE;            

            var document = dte?.ActiveDocument;
            if (document == null) return;
            try
            {
                if (!(document.Selection is TextSelection selection)) return;
                var textDoc = document.Object("TextDocument") as TextDocument;
                bool selected = !string.IsNullOrWhiteSpace(selection.Text);
                if (!selected && textDoc == null) return;
                string ReadSql() => selected ? selection.Text : textDoc.StartPoint.CreateEditPoint().GetText(textDoc.EndPoint);
                int selectionOffset = selection.TopPoint.AbsoluteCharOffset;
                string original = ReadSql();
                if (string.IsNullOrWhiteSpace(original)) return;

                var options = SettingsManager.GetTSqlCodeFormatSettings();
                if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
                {
                    var dialog = new FormatOptionsDialog(options, original.Trim(), selected, SsmsFormatterHost.GetActiveBuffer());
                    if (dialog.ShowModal() != true) return;
                    options = dialog.Settings;
                }

                var formatter = SsmsFormatterHost.Create(options.disregardSsmsFormatterSettings);
                // Both the preview dialog and formatter initialization can yield to the shell.
                if (!ReferenceEquals(document, dte.ActiveDocument) || selected != !string.IsNullOrWhiteSpace(selection.Text)
                    || (selected && selection.TopPoint.AbsoluteCharOffset != selectionOffset)
                    || !string.Equals(original, ReadSql(), StringComparison.Ordinal))
                    throw new InvalidOperationException("The active SQL changed. Try Format again.");
                string result = TSqlFormatter.FormatCode(original.Trim(), options, formatter.Parser, formatter.Generator);
                if (selected)
                {
                    selection.Delete();
                    selection.Insert(result);
                }
                else
                {
                    textDoc.StartPoint.CreateEditPoint().ReplaceText(textDoc.EndPoint, result,
                        (int)vsEPReplaceTextOptions.vsEPReplaceTextKeepMarkers);
                }
            }
            catch (Exception ex)
            {
                VsShellUtilities.ShowMessageBox(package, ex.Message, "Unable to format SQL",
                    OLEMSGICON.OLEMSGICON_WARNING, OLEMSGBUTTON.OLEMSGBUTTON_OK,
                    OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST);
            }
        }
    }
}
