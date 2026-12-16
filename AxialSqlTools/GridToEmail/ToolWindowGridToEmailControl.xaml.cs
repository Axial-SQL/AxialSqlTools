using Microsoft.Data.SqlClient;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using Task = System.Threading.Tasks.Task;

namespace AxialSqlTools
{
    public partial class ToolWindowGridToEmailControl : UserControl, IDisposable
    {
        private sealed class ResultChoice
        {
            public DataTable Table { get; }
            public bool Selected { get; set; }
            public string Name => Table.TableName;
            public string Rows => $"{Table.Rows.Count:N0} {(Table.Rows.Count == 1 ? "row" : "rows")}";
            public string Columns => string.Join(", ", Table.Columns.Cast<DataColumn>()
                .Select(c => c.ExtendedProperties["columnName"] as string ?? c.ColumnName));

            internal ResultChoice(DataTable table, bool selected)
            {
                Table = table;
                Selected = selected;
            }
        }

        private readonly ToolWindowThemeController theme;
        private readonly List<ResultChoice> results = new List<ResultChoice>();
        private SettingsManager.ExcelExportSettings settings;
        private CancellationTokenSource profiles;
        private CancellationTokenSource build;
        private EmailExportPlan plan;
        private string attachmentPath;
        private string source;
        private string myAddress;
        private bool resetting = true;
        private bool updating;
        private string defaultSubject;
        private bool sent;
        private bool disposed;
        private bool sending;

        public ToolWindowGridToEmailControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            RowLimit.ItemsSource = new[] { 3, 5, 10, 20, 50 };
            DataObject.AddPastingHandler(Message, PastePlainText);
            Message.IsKeyboardFocusWithinChanged += (s, e) => UpdateMessageHint();
            Message.TextChanged += (s, e) => UpdateMessageHint();
            Headers.SizeChanged += Composer_SizeChanged;
            AttachmentCard.SizeChanged += Composer_SizeChanged;
            OptionsStack.SizeChanged += Composer_SizeChanged;
            Senders.SelectionChanged += (s, e) => UpdateSendButton();
            ToRecipients.AddressesChanged += (s, e) => UpdateSendButton();
            Subject.TextChanged += (s, e) => UpdateSendButton();
        }

        internal void PrepareDraft(List<DataTable> tables, ScriptFactoryAccess.ConnectionInfo connection, string editorText)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (!resetting || disposed) throw new InvalidOperationException("This draft has already been initialized.");
            settings = SettingsManager.GetExcelExportSettings();
            source = editorText;
            myAddress = EmailAddresses.SingleMailbox(SettingsManager.GetMyEmail());
            var history = SettingsManager.GetFrequentlyUsedEmails().Select(x => x?.EmailAddress)
                .Prepend(myAddress).Where(a => !string.IsNullOrWhiteSpace(a)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            ToRecipients.Reset(history);
            CcRecipients.Reset(history);
            BccRecipients.Reset(history);
            CopySelf.IsEnabled = !string.IsNullOrWhiteSpace(myAddress);
            CopySelf.ToolTip = myAddress;
            Server.Text = connection?.ServerName ?? string.Empty;
            Database.Text = connection?.Database ?? string.Empty;
            ServerInfo.Visibility = string.IsNullOrEmpty(Server.Text) ? Visibility.Collapsed : Visibility.Visible;
            DatabaseInfo.Visibility = string.IsNullOrEmpty(Database.Text) ? Visibility.Collapsed : Visibility.Visible;
            IncludeFooter.IsEnabled = connection != null;
            IncludeFooter.IsChecked = connection != null;
            IncludeSource.IsEnabled = !string.IsNullOrWhiteSpace(source);

            defaultSubject = DefaultSubject();
            Subject.Text = defaultSubject;
            FileName.Text = ExcelExport.ExpandDateWildcards(settings.GetDefaultFileName());
            Message.Document = new FlowDocument(new Paragraph()) { PagePadding = new Thickness(0), FontSize = 14 };
            Delivery.SelectedIndex = 0;
            RowLimit.SelectedItem = 20;

            int focused = EmailExportPlan.InitialSelection(tables);
            for (int i = 0; i < tables.Count; i++)
            {
                tables[i].TableName = "Result " + (i + 1);
                results.Add(new ResultChoice(tables[i], i == focused));
            }
            Results.ItemsSource = results;
            var smtp = EmailSender.ForSmtp(myAddress, SettingsManager.GetSmtpSettings());
            if (smtp != null)
            {
                Senders.Items.Add(smtp);
                Senders.SelectedIndex = 0;
            }
            resetting = false;
            RefreshExport();
            profiles = new CancellationTokenSource();
            _ = DiscoverSendersAsync(connection?.FullConnectionString, profiles);
        }

        private async Task DiscoverSendersAsync(string connectionString, CancellationTokenSource request)
        {
            SenderNotice.Text = "Looking up Database Mail profiles...";
            SenderNotice.Visibility = Senders.Items.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            try
            {
                // Use master for mail discovery without replacing the database shown in the draft.
                string mailConnection = string.IsNullOrEmpty(connectionString) ? null
                    : new SqlConnectionStringBuilder(connectionString) { InitialCatalog = "master" }.ConnectionString;
                var available = await EmailSender.LoadProfilesAsync(mailConnection, request.Token);
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (request.IsCancellationRequested) return;
                foreach (var sender in available)
                    Senders.Items.Add(sender);
                if (Senders.SelectedIndex < 0 && Senders.Items.Count > 0)
                    Senders.SelectedIndex = 0;
                SenderNotice.Text = "No sender available. Configure SMTP in Axial SQL Tools settings or select a server with Database Mail.";
                SenderNotice.Visibility = Senders.Items.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            }
            catch (Exception ex)
            {
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (request.IsCancellationRequested) return;
                AxialSqlToolsPackage._logger?.Warn(ex, "Unable to load Database Mail profiles.");
                SenderNotice.Text = "Database Mail profiles could not be loaded. Check server access or configure SMTP.";
                SenderNotice.Visibility = Visibility.Visible;
            }
            finally
            {
                if (profiles == request) profiles = null;
                request.Dispose();
            }
        }

        private static void PastePlainText(object sender, DataObjectPastingEventArgs e)
        {
            if (e.DataObject.GetDataPresent(DataFormats.UnicodeText))
                e.FormatToApply = DataFormats.UnicodeText;
            else
                e.CancelCommand();
        }

        // Keep the hint outside the document so it can never be copied into a preview or sent.
        private void UpdateMessageHint()
        {
            bool empty = !Message.IsKeyboardFocusWithin && Message.Document.Blocks.FirstBlock is Paragraph paragraph &&
                paragraph.NextBlock == null && new TextRange(paragraph.ContentStart, paragraph.ContentEnd).Text.Length == 0;
            MessageHint.Visibility = empty ? Visibility.Visible : Visibility.Collapsed;
        }

        private void ShowCc_Click(object sender, RoutedEventArgs e)
        {
            ShowCc.Visibility = Visibility.Collapsed;
            CcRow.Visibility = Visibility.Visible;
            CcRecipients.FocusInput();
        }

        private void ShowBcc_Click(object sender, RoutedEventArgs e)
        {
            ShowBcc.Visibility = Visibility.Collapsed;
            BccRow.Visibility = Visibility.Visible;
            BccRecipients.FocusInput();
        }

        private string DefaultSubject() =>
            string.Join(" | ", new[] { "Data export", FooterServer, FooterDatabase }.Where(t => !string.IsNullOrEmpty(t)));

        private EmailDelivery Mode => (EmailDelivery)Enum.Parse(typeof(EmailDelivery), (string)((ComboBoxItem)Delivery.SelectedItem).Tag);

        private void Export_Changed(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (resetting || updating || sending || sent || disposed) return;
            if (sender == IncludeFooter)
            {
                string next = DefaultSubject();
                if (Subject.Text == defaultSubject) Subject.Text = next;
                defaultSubject = next;
            }
            RefreshExport();
        }

        private void RefreshExport()
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            updating = true;
            try { ApplyExport(); }
            finally { updating = false; }
        }

        private void ApplyExport()
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            var mode = Mode;
            var selection = results.Where(r => r.Selected).Select(r => r.Table).ToList();
            SelectionSummary.Text = $"{selection.Count} of {results.Count} selected";
            bool inline = mode == EmailDelivery.Inline || mode == EmailDelivery.ExcelWithPreview;
            LimitRow.Visibility = inline ? Visibility.Visible : Visibility.Collapsed;
            bool canIncludeSql = EmailExportPlan.SupportsSource(mode);
            IncludeSource.Visibility = canIncludeSql ? Visibility.Visible : Visibility.Collapsed;
            if (!canIncludeSql) IncludeSource.IsChecked = false;
            bool sql = IncludeSource.IsChecked == true;
            SourcePanel.Visibility = sql ? Visibility.Visible : Visibility.Collapsed;
            SourceText.Text = sql ? source : string.Empty;
            AttachmentCard.Visibility = selection.Count > 0 && mode != EmailDelivery.Inline ? Visibility.Visible : Visibility.Collapsed;
            RowSummary.Text = "0 rows";
            var previous = plan;
            plan = null;
            SetNotice(null);
            try
            {
                plan = new EmailExportPlan(selection, mode, (int)RowLimit.SelectedItem, FileName.Text, sql ? source : null);
                long rows = plan.HasAttachment ? plan.RowCount : plan.InlineRowCount;
                RowSummary.Text = $"{rows:N0} {(rows == 1 ? "row" : "rows")}";
                if (plan.HasAttachment) FileName.Text = plan.FileName;
            }
            catch (ArgumentException ex)
            {
                SetNotice(ex.Message, true);
                FileDetails.Text = string.Empty;
            }

            DeliveryHint.Text = plan?.DeliverySummary ?? string.Empty;
            DeliveryHint.Visibility = DeliveryHint.Text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;

            if (plan == null || !plan.SameAttachment(previous) || (attachmentPath == null && build == null))
            {
                ResetAttachment();
                if (plan != null && plan.HasAttachment)
                {
                    StartAttachment();
                }
            }
            UpdateView();
            UpdateSendButton();
            FitDraft();
        }

        private void StartAttachment()
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            build = new CancellationTokenSource();
            _ = PrepareAttachmentAsync(plan, settings, build);
        }

        private async Task PrepareAttachmentAsync(EmailExportPlan export, SettingsManager.ExcelExportSettings excel,
            CancellationTokenSource request)
        {
            FileDetails.Text = export.AttachmentSummary + "  ·  Preparing...";
            string path = null;
            try
            {
                // Coalesce rapid changes to selection before starting a large export.
                await Task.Delay(180, request.Token);
                path = await Task.Run(() => EmailAttachment.Build(export.Tables, export.Mode, export.Source,
                    excel, export.FileName, request.Token), request.Token);
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (request.IsCancellationRequested) return;
                long bytes = new FileInfo(path).Length;
                FileDetails.Text = export.AttachmentSummary + "  ·  " +
                    (bytes < 1024 * 1024 ? $"{Math.Ceiling(bytes / 1024d):N0} KB" : $"{bytes / 1048576d:N1} MB");
                attachmentPath = path;
                path = null;
            }
            catch (OperationCanceledException) when (request.IsCancellationRequested) { }
            catch (Exception ex)
            {
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (request.IsCancellationRequested) return;
                AxialSqlToolsPackage._logger?.Warn(ex, "Grid to Email attachment preparation failed.");
                FileDetails.Text = "Attachment unavailable";
                SetNotice(ex is InvalidOperationException ? ex.Message : "Could not prepare the attachment. Check its name and available temporary storage.", true);
            }
            finally
            {
                EmailAttachment.Delete(path);
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (build == request)
                {
                    build = null;
                    UpdateSendButton();
                }
                request.Dispose();
            }
        }

        private void ResetAttachment()
        {
            build?.Cancel();
            build = null;
            EmailAttachment.Delete(attachmentPath);
            attachmentPath = null;
            CloseFilePreview();
        }

        private void Rename_Click(object sender, RoutedEventArgs e)
        {
            FileName.IsReadOnly = false;
            FileName.Focus();
            FileName.Select(0, Math.Max(0, FileName.Text.LastIndexOf('.')));
        }

        private void FileName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter && e.Key != Key.Escape) return;
            e.Handled = true;
            if (e.Key == Key.Escape && plan != null) FileName.Text = plan.FileName;
            Rename.Focus();
        }

        private void FileName_Commit(object sender, KeyboardFocusChangedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (FileName.IsReadOnly || resetting || disposed || sent) return;
            FileName.IsReadOnly = true;
            RefreshExport();
        }

        private void View_Changed(object sender, RoutedEventArgs e)
        {
            if (resetting || disposed) return;
            CloseFilePreview();
            UpdateView();
        }

        private string FooterServer => IncludeFooter.IsChecked == true ? Server.Text : null;
        private string FooterDatabase => IncludeFooter.IsChecked == true ? Database.Text : null;

        private void UpdateView()
        {
            bool file = FilePreview.Visibility == Visibility.Visible;
            bool preview = Preview.IsChecked == true;
            ComposeArea.Visibility = FormatBar.Visibility = !preview && !file ? Visibility.Visible : Visibility.Collapsed;
            Rendered.Visibility = preview && !file ? Visibility.Visible : Visibility.Collapsed;
            if (preview && !file)
            {
                try
                {
                    Rendered.Document = plan == null ? new FlowDocument() : EmailBodyRenderer.Preview(Message.Document,
                        plan.InlineTables, plan.RowLimit, plan.HasAttachment, FooterServer, FooterDatabase);
                    Rendered.ScrollToHome();
                }
                catch (Exception ex)
                {
                    AxialSqlToolsPackage._logger?.Warn(ex, "Unable to render the message preview.");
                    Rendered.Document = new FlowDocument(new Paragraph(new Run("Unable to preview this message. Try fewer inline rows.")));
                }
            }
        }

        private void CloseFilePreview()
        {
            FilePreview.Visibility = Visibility.Collapsed;
            OpenAttachment.Content = "Open";
            Sheets.Items.Clear();
            SheetGrid.ItemsSource = null;
            SheetGrid.Columns.Clear();
            SheetSql.Clear();
        }

        private void OpenAttachment_Click(object sender, RoutedEventArgs e)
        {
            if (FilePreview.Visibility == Visibility.Visible)
                CloseFilePreview();
            else if (plan != null && plan.HasAttachment)
            {
                FilePreview.Visibility = Visibility.Visible;
                OpenAttachment.Content = "Close";
                foreach (var table in plan.Tables) Sheets.Items.Add(table.TableName);
                if (plan.Source != null) Sheets.Items.Add("Source");
                Sheets.SelectedIndex = 0;
            }
            UpdateView();
        }

        private void Sheets_Changed(object sender, SelectionChangedEventArgs e)
        {
            int index = Sheets.SelectedIndex;
            if (plan == null || index < 0) return;
            bool sql = index == plan.Tables.Count;
            SheetSql.Visibility = sql ? Visibility.Visible : Visibility.Collapsed;
            SheetGrid.Visibility = sql ? Visibility.Collapsed : Visibility.Visible;
            SheetGrid.ItemsSource = null;
            SheetGrid.Columns.Clear();
            if (sql)
            {
                SheetSql.Text = plan.Source;
                return;
            }
            var table = plan.Tables[index];
            foreach (DataColumn column in table.Columns)
            {
                SheetGrid.Columns.Add(new DataGridTextColumn
                {
                    Header = column.ExtendedProperties["columnName"] as string ?? column.ColumnName,
                    Binding = new Binding("[" + column.ColumnName + "]") { Mode = BindingMode.OneWay }
                });
            }
            SheetGrid.ItemsSource = table.DefaultView;
        }

        private void UpdateSendButton()
        {
            Send.IsEnabled = !resetting && !disposed && !sending && !sent && Senders.SelectedItem != null &&
                ToRecipients.HasInput && !string.IsNullOrWhiteSpace(Subject.Text) &&
                plan != null && (!plan.HasAttachment || attachmentPath != null);
            OpenAttachment.IsEnabled = plan != null && plan.HasAttachment;
        }

        private void Composer_KeyDown(object sender, KeyEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (e.Key != Key.Enter || Keyboard.Modifiers != ModifierKeys.Control) return;
            e.Handled = true;
            if (!e.IsRepeat && Send.IsEnabled && FileName.IsReadOnly)
                Send_Click(sender, e);
        }

        private void Send_Click(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (!Send.IsEnabled || sending || disposed || sent) return;
            _ = SubmitAsync();
        }

        private async Task SubmitAsync()
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
            if (!Send.IsEnabled || sending || disposed || sent) return;
            var senderAccount = (EmailSender)Senders.SelectedItem;
            var subject = Subject.Text.Trim();
            List<string> to, cc, bcc;
            string html;
            try
            {
                // Never submit an older prepared file after a binding or keyboard change.
                var current = new EmailExportPlan(results.Where(r => r.Selected).Select(r => r.Table),
                    Mode, (int)RowLimit.SelectedItem, FileName.Text, IncludeSource.IsChecked == true ? source : null);
                if (!current.SameAttachment(plan) || current.RowLimit != plan.RowLimit)
                {
                    RefreshExport();
                    SetNotice("The export changed. Review the updated selection before sending.", true);
                    return;
                }
                if (plan.HasAttachment && !File.Exists(attachmentPath))
                {
                    ResetAttachment();
                    StartAttachment();
                    UpdateSendButton();
                    SetNotice("The temporary file was removed. Check the rebuilt attachment before sending.", true);
                    return;
                }
                to = ToRecipients.GetAddresses();
                if (to.Count == 0)
                {
                    ToRecipients.FocusInput();
                    SetNotice("Add a To recipient.", true);
                    return;
                }
                cc = CcRecipients.GetAddresses();
                bcc = BccRecipients.GetAddresses();
                if (CopySelf.IsChecked == true && myAddress != null) cc.Add(myAddress);
                EmailAddresses.Deduplicate(to, cc, bcc);
                if (subject.Length == 0 || subject.Length > 255)
                {
                    Subject.Focus();
                    SetNotice("Enter a subject of up to 255 characters.", true);
                    return;
                }
                html = EmailBodyRenderer.ToHtml(Message.Document, plan.InlineTables, plan.RowLimit,
                    plan.HasAttachment, FooterServer, FooterDatabase);
            }
            catch (Exception ex)
            {
                SetNotice(ex is FormatException || ex is ArgumentException ? ex.Message : "Unable to prepare the message. Check the recipients and contents.", true);
                return;
            }

            // The send owns the attachment until the transport has closed its stream.
            string path = attachmentPath;
            attachmentPath = null;
            sending = true;
            Draft.IsEnabled = false;
            UpdateSendButton();
            SendText.Text = "Sending...";
            SetNotice("Submitting message...");
            try
            {
                string status = await senderAccount.SendAsync(to, cc, bcc, subject, html, path, CancellationToken.None);
                sent = true;
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (disposed) return;
                SetNotice(status);
                try
                {
                    SettingsManager.SaveFrequentlyUsedEmails(to.Concat(cc).ToList());
                }
                catch (Exception ex)
                {
                    AxialSqlToolsPackage._logger?.Warn(ex, "Could not save recent recipients.");
                }
            }
            catch (Exception ex)
            {
                await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
                if (disposed || sent) return;
                AxialSqlToolsPackage._logger?.Warn(ex, "Grid to Email submission failed.");
                SetNotice("Unable to confirm submission. " + ex.Message, true);
                if (File.Exists(path))
                {
                    attachmentPath = path;
                    path = null;
                }
                else if (plan.HasAttachment)
                    StartAttachment();
            }
            finally
            {
                EmailAttachment.Delete(path);
                sending = false;
                if (!disposed)
                {
                    Draft.IsEnabled = !sent;
                    SendText.Text = sent ? "Submitted" : "Send";
                    UpdateSendButton();
                }
            }
        }

        private void SetNotice(string message, bool error = false)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            Notice.Text = message ?? string.Empty;
            Notice.Visibility = string.IsNullOrEmpty(message) ? Visibility.Collapsed : Visibility.Visible;
            Notice.SetResourceReference(ForegroundProperty, error ? "AxialThemeStatusErrorBrush" : "AxialThemeForegroundBrush");
            if (string.IsNullOrEmpty(message)) return;
            try
            {
                var status = ServiceProvider.GlobalProvider.GetService(typeof(SVsStatusbar)) as IVsStatusbar;
                status?.SetText("Grid to Email - " + message.Replace('\r', ' ').Replace('\n', ' '));
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(ex.Message);
            }
        }

        private void Composer_SizeChanged(object sender, SizeChangedEventArgs e) => FitDraft();

        private void DraftScroll_Changed(object sender, ScrollChangedEventArgs e)
        {
            if (e.OriginalSource == DraftScroll && (e.ViewportWidthChange != 0 || e.ViewportHeightChange != 0))
                FitDraft();
        }

        // Keep the editor finite inside the scrolling shell, even in a narrow SSMS document group.
        private void FitDraft()
        {
            if (DraftScroll == null || DraftScroll.ViewportWidth <= 0) return;
            bool stack = DraftScroll.ViewportWidth < 720;
            Grid.SetColumn(Options, stack ? 0 : 1);
            Grid.SetRow(Options, stack ? 1 : 0);
            Options.Width = stack ? double.NaN : 264;
            Options.BorderThickness = stack ? new Thickness(0, 1, 0, 0) : new Thickness(1, 0, 0, 0);
            Shortcut.Visibility = stack ? Visibility.Collapsed : Visibility.Visible;
            double minEditor = Headers.ActualHeight + MessageRow.MinHeight + AttachmentCard.DesiredSize.Height
                + EditorPanel.Margin.Top + EditorPanel.Margin.Bottom;
            double sidebar = OptionsStack.ActualHeight + Options.Padding.Top + Options.Padding.Bottom
                + Options.BorderThickness.Top + Options.BorderThickness.Bottom;
            Draft.Width = Math.Max(Draft.MinWidth, DraftScroll.ViewportWidth);
            Draft.Height = Math.Max(DraftScroll.ViewportHeight, stack ? minEditor + sidebar : Math.Max(minEditor, sidebar));
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            profiles?.Cancel();
            ResetAttachment();
            plan = null;
            source = null;
            Senders.Items.Clear();
            Results.ItemsSource = null;
            results.Clear();
            theme.Dispose();
        }
    }
}
