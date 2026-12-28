using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Threading;

namespace AxialSqlTools
{
    public partial class FormatOptionsControl : UserControl
    {
        private readonly ToolWindowThemeController theme;
        private readonly DispatcherTimer timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
        private CancellationTokenSource activePreview;
        private object buffer;

        internal const string Example = @"while (1=0) 
begin -- inline comment
select distinct top 10
    c.CustomerID, getDate(),
    CASE WHEN o.TotalAmount > 1000 THEN 'High' ELSE 'Low' END AS OrderSize
FROM Customers c
JOIN Orders o ON c.CustomerID = o.CustomerID CROSS JOIN Regions r
WHERE c.IsActive = 1; /* multi-line 
comment */
SELECT dbo.func(p.ProductID), p.ProductName FROM Products p; EXEC dbo.test @a = 0, @b = 1;
end
if 1=0 begin select 1; declare @a int, @b varchar(10) = ''
end
go
create procedure dbo.test @a int, @b int = 0
as select 1;
";

        public FormatOptionsControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, ApplyTheme);
            AddHandler(ToggleButton.CheckedEvent, new RoutedEventHandler(QueuePreview));
            AddHandler(ToggleButton.UncheckedEvent, new RoutedEventHandler(QueuePreview));
            Loaded += QueuePreview;
            Unloaded += (s, e) => { timer.Stop(); activePreview?.Cancel(); };
            timer.Tick += Preview;
        }

        private void ApplyTheme()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            SqlEditorSupport.ApplyTheme(SourcePreview, this, useHostColors: true);
            SqlEditorSupport.ApplyTheme(FormattedPreview, this, useHostColors: true);
        }

        internal void LoadOptions(SettingsManager.TSqlCodeFormatSettings options, string source, object textBuffer = null)
        {
            buffer = textBuffer;
            SourcePreview.Text = source;
            DisregardSsmsFormatterSettings.IsChecked = options.disregardSsmsFormatterSettings;
            PreserveComments.IsChecked = options.preserveComments;
            RemoveNewLineAfterJoin.IsChecked = options.removeNewLineAfterJoin;
            AddTabAfterJoinOn.IsChecked = options.addTabAfterJoinOn;
            MoveCrossJoinToNewLine.IsChecked = options.moveCrossJoinToNewLine;
            FormatCaseAsMultiline.IsChecked = options.formatCaseAsMultiline;
            AddNewLineBetweenStatementsInBlocks.IsChecked = options.addNewLineBetweenStatementsInBlocks;
            BreakSprocParametersPerLine.IsChecked = options.breakSprocParametersPerLine;
            UppercaseBuiltInFunctions.IsChecked = options.uppercaseBuiltInFunctions;
            UnindentBeginEndBlocks.IsChecked = options.unindentBeginEndBlocks;
            BreakVariableDefinitionsPerLine.IsChecked = options.breakVariableDefinitionsPerLine;
            BreakSprocDefinitionParametersPerLine.IsChecked = options.breakSprocDefinitionParametersPerLine;
            BreakSelectFieldsAfterTopAndUnindent.IsChecked = options.breakSelectFieldsAfterTopAndUnindent;
            QueuePreview(this, null);
        }

        private void QueuePreview(object sender, RoutedEventArgs e)
        {
            timer.Stop();
            activePreview?.Cancel();
            if (IsLoaded) timer.Start();
        }

        private async void Preview(object sender, EventArgs e)
        {
            timer.Stop();
            if (!IsLoaded) return;
            var options = ReadOptions();
            string sql = SourcePreview.Text;
            using (var request = new CancellationTokenSource())
            {
                activePreview = request;
                try
                {
                    FormattedPreview.Text = "Formatting...";
                    var context = await SsmsFormatterHost.CreateAsync(buffer, request.Token, options.disregardSsmsFormatterSettings);
                    request.Token.ThrowIfCancellationRequested();
                    string formatted = await Task.Run(() => TSqlFormatter.FormatCode(sql, options, context.Parser, context.Generator), request.Token);
                    if (!request.IsCancellationRequested) FormattedPreview.Text = formatted;
                }
                catch (Exception ex)
                {
                    if (!request.IsCancellationRequested) FormattedPreview.Text = "Preview unavailable. " + ex.Message;
                }
                finally
                {
                    if (ReferenceEquals(activePreview, request)) activePreview = null;
                }
            }
        }

        private void SetAllFormatOptions(bool value)
        {
            PreserveComments.IsChecked = value;
            RemoveNewLineAfterJoin.IsChecked = value;
            AddTabAfterJoinOn.IsChecked = value;
            MoveCrossJoinToNewLine.IsChecked = value;
            FormatCaseAsMultiline.IsChecked = value;
            AddNewLineBetweenStatementsInBlocks.IsChecked = value;
            BreakSprocParametersPerLine.IsChecked = value;
            UppercaseBuiltInFunctions.IsChecked = value;
            UnindentBeginEndBlocks.IsChecked = value;
            BreakVariableDefinitionsPerLine.IsChecked = value;
            BreakSprocDefinitionParametersPerLine.IsChecked = value;
            BreakSelectFieldsAfterTopAndUnindent.IsChecked = value;
        }

        private void CheckAllOptions_Click(object sender, RoutedEventArgs e)
        {
            SetAllFormatOptions(true);
        }

        private void UncheckAllOptions_Click(object sender, RoutedEventArgs e)
        {
            SetAllFormatOptions(false);
        }

        internal SettingsManager.TSqlCodeFormatSettings ReadOptions()
        {
            return new SettingsManager.TSqlCodeFormatSettings
            {
                disregardSsmsFormatterSettings = DisregardSsmsFormatterSettings.IsChecked.GetValueOrDefault(false),
                preserveComments = PreserveComments.IsChecked.GetValueOrDefault(false),
                removeNewLineAfterJoin = RemoveNewLineAfterJoin.IsChecked.GetValueOrDefault(false),
                addTabAfterJoinOn = AddTabAfterJoinOn.IsChecked.GetValueOrDefault(false),
                moveCrossJoinToNewLine = MoveCrossJoinToNewLine.IsChecked.GetValueOrDefault(false),
                formatCaseAsMultiline = FormatCaseAsMultiline.IsChecked.GetValueOrDefault(false),
                addNewLineBetweenStatementsInBlocks = AddNewLineBetweenStatementsInBlocks.IsChecked.GetValueOrDefault(false),
                breakSprocParametersPerLine = BreakSprocParametersPerLine.IsChecked.GetValueOrDefault(false),
                uppercaseBuiltInFunctions = UppercaseBuiltInFunctions.IsChecked.GetValueOrDefault(false),
                unindentBeginEndBlocks = UnindentBeginEndBlocks.IsChecked.GetValueOrDefault(false),
                breakVariableDefinitionsPerLine = BreakVariableDefinitionsPerLine.IsChecked.GetValueOrDefault(false),
                breakSprocDefinitionParametersPerLine = BreakSprocDefinitionParametersPerLine.IsChecked.GetValueOrDefault(false),
                breakSelectFieldsAfterTopAndUnindent = BreakSelectFieldsAfterTopAndUnindent.IsChecked.GetValueOrDefault(false)
            };

        }

        private void SsmsFormatterSettings_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new SsmsFormatterSettingsDialog(
                DisregardSsmsFormatterSettings.IsChecked == true))
            {
                // The shell supplies the SSMS owner and the correct modal state.
                dialog.ShowModal();
            }
        }

    }
}
