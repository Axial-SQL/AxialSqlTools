using Aurora;
using EnvDTE;
using EnvDTE80;
using Microsoft.VisualStudio.CommandBars;
using Microsoft.VisualStudio;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using System;
using System.Collections.Generic;
using System.ComponentModel.Design;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Threading;
using Task = System.Threading.Tasks.Task;

namespace AxialSqlTools
{
    public sealed partial class AxialSqlToolsPackage
    {
        private Plugin m_plugin;
        private CommandRegistry m_commandRegistry;
        private CommandBar m_commandBarQueryTemplates;
        private ImageList _templateIcons;
        private readonly QueryTemplateRefreshCoordinator _templateRefreshCoordinator = new QueryTemplateRefreshCoordinator();
        private Task _templateStartupTask;
        private Microsoft.VisualStudio.Threading.JoinableTask _templateRefreshWorker;
        private IVsShell _templateShell;
        private bool _templatesWaitingForUi;

        internal string TemplateRefreshMessage { get; private set; }

        private void StartQueryTemplatesInitialization()
        {
            _logger?.Info("Query templates: startup requested.");
            _templateStartupTask = InitializeQueryTemplatesOnStartupAsync();
        }

        private async Task InitializeQueryTemplatesOnStartupAsync()
        {
            try
            {
                await RefreshTemplatesListAsync();
            }
            catch (OperationCanceledException) when (DisposalToken.IsCancellationRequested) { }
            catch (Exception ex) { _logger?.Error(ex, "Query templates startup failed. Use Refresh Templates to retry."); }
        }

        public async Task<bool> RefreshTemplatesListAsync()
        {
            await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
            // Publish the shared task before the scheduled worker can re-enter
            // native UI code. Repeated requests share one run, without a rerun loop.
            try
            {
                // The explicit NormalPriority uses the dispatcher queue, not the
                // shell's idle queue, despite this SDK helper's name. The helper
                // posts asynchronously and detaches package-initialization relevance.
                return await _templateRefreshCoordinator.RequestAsync(RefreshTemplatesCoreAsync,
                    work => _templateRefreshWorker = JoinableTaskFactory.StartOnIdle(work, VsTaskRunContext.UIThreadNormalPriority));
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
                TemplateRefreshMessage = "Could not schedule query templates refresh: " + ex.Message;
                _logger?.Error(ex, "Query templates refresh could not be scheduled.");
                SetTemplateStatus(TemplateRefreshMessage);
                return false;
            }
        }

        private async Task WaitForTemplatesUiAccessAsync(bool yieldFirst = false)
        {
            await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
            if (_templateShell == null)
            {
                var shell = await GetServiceAsync(typeof(SVsShell)) as IVsShell;
                if (shell == null)
                    throw new InvalidOperationException("The SSMS shell is not ready for query templates.");

                await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
                _templateShell = shell;
            }
            // Service acquisition and discovery already ran asynchronously.
            // Only a batch boundary needs to give up another dispatcher turn.
            if (!yieldFirst && CanAccessTemplatesUi()) return;
            await QueryTemplateUiGate.WaitAsync(YieldToTemplateUiAsync, CanAccessTemplatesUi,
                token => Task.Delay(250, token), DisposalToken);
        }

        private async Task YieldToTemplateUiAsync()
        {
            DisposalToken.ThrowIfCancellationRequested();
            // Give queued input and painting a turn without paying a Windows
            // timer tick for every batch. Never create a dispatcher on a worker.
            await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
            var dispatcher = Dispatcher.FromThread(System.Threading.Thread.CurrentThread);
            if (dispatcher != null)
                await dispatcher.InvokeAsync(() => { }, DispatcherPriority.Input, DisposalToken).Task;
            else
                await Task.Delay(1, DisposalToken);
            await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
        }

        private bool CanAccessTemplatesUi()
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            ErrorHandler.ThrowOnFailure(_templateShell.GetProperty((int)__VSSPROPID4.VSSPROPID_ShellInitialized, out object initialized));
            ErrorHandler.ThrowOnFailure(_templateShell.GetProperty((int)__VSSPROPID4.VSSPROPID_IsModal, out object modal));
            if (!(initialized is bool ready) || !(modal is bool isModal))
                throw new InvalidOperationException("SSMS did not report its initialization and modal state.");
            bool canAccess = ready && !isModal;
            if (!canAccess && !_templatesWaitingForUi)
                _logger?.Info("Query templates: waiting for UI access (shell initialized: {0}; modal: {1}).", ready, isModal);
            else if (canAccess && _templatesWaitingForUi)
                _logger?.Info("Query templates: UI access restored; resuming loading.");
            _templatesWaitingForUi = !canAccess;
            return canAccess;
        }

        private async Task<bool> RefreshTemplatesCoreAsync()
        {
            var elapsed = System.Diagnostics.Stopwatch.StartNew();
            _logger?.Info("Query templates: normal-priority UI worker started.");
            try
            {
                // Settings and filesystem access need no shell services. Use the
                // time while Connect is open to discover scripts in the background.
                var token = DisposalToken;
                string folder = null;
                QueryTemplateCatalog catalog;
                try
                {
                    catalog = await Task.Run(() =>
                    {
                        folder = SettingsManager.GetTemplatesFolder();
                        _logger?.Info("Query templates: discovery started for {0}.", folder);
                        return QueryTemplateCatalog.Load(folder, token);
                    }, token);
                    _logger?.Info("Query templates: discovered {0} scripts in {1} ms.", catalog.FileCount, elapsed.ElapsedMilliseconds);
                }
                finally
                {
                    // A discovery error also needs safe access to publish status.
                    // Cancellation must never wait for a modal window to close.
                    await WaitForTemplatesUiAccessAsync();
                }
                if (!string.Equals(folder, SettingsManager.GetTemplatesFolder(), StringComparison.OrdinalIgnoreCase))
                {
                    TemplateRefreshMessage = "The templates folder changed during discovery. Use Refresh Templates to load the new folder.";
                    SetTemplateStatus(TemplateRefreshMessage);
                    return false;
                }

                await EnsureTemplatesMenuAsync();
                var uiBatcher = new QueryTemplateUiBatcher(CanAccessTemplatesUi,
                    cancellation => WaitForTemplatesUiAccessAsync(yieldFirst: true), () => elapsed.ElapsedMilliseconds);
                Func<Task> beforeUiOperation = () => uiBatcher.CheckpointAsync(DisposalToken);
                var warnings = new List<string>(catalog.Warnings);
                int failures = 0;
                long menuStartedAt = elapsed.ElapsedMilliseconds;
                _logger?.Info("Query templates: reconciling existing menu controls.");
                var menuResult = await QueryTemplateMenuControls.ReconcileAsync(catalog.Root, m_commandBarQueryTemplates,
                    m_plugin, m_commandRegistry,
                    file => new CommandProcessor(m_plugin, file.CommandName, file.Name, file.FullPath)
                    {
                        package = this,
                        FullFileName = file.FullPath
                    },
                    new CommandID(RefreshTemplatesCommand.CommandSet, RefreshTemplatesCommand.CommandId),
                    new CommandID(OpenTemplatesFolderCommand.CommandSet, OpenTemplatesFolderCommand.CommandId),
                    warnings, beforeUiOperation, DisposalToken,
                    () => _logger?.Info("Query templates: root menu processed in {0} ms, including {1} ms of menu work.",
                        elapsed.ElapsedMilliseconds, elapsed.ElapsedMilliseconds - menuStartedAt));
                // Prune handlers only after reconciliation. An unreadable branch
                // contributes its retained registrations to the active set.
                try
                {
                    await m_commandRegistry.RemoveUnusedCommandsAsync(menuResult.ActiveCommandNames,
                        beforeUiOperation, DisposalToken);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    failures++;
                    warnings.Add("Could not remove an old template command: " + ex.Message);
                }
                int loaded = menuResult.Loaded;
                failures += menuResult.Failures;
                if (menuResult.HasChanges)
                {
                    await beforeUiOperation();
                    await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
                    var shell = GetGlobalService(typeof(SVsUIShell)) as IVsUIShell;
                    // Request deferred status only after a change. A no-change
                    // refresh must not trigger SSMS-wide command queries either.
                    if (shell != null) ErrorHandler.ThrowOnFailure(shell.UpdateCommandUI(0));
                }
                _logger?.Info("Query templates: retained {0}, added {1}, removed {2}, repaired {3} menu items.",
                    menuResult.Retained, menuResult.Added, menuResult.Removed, menuResult.Repaired);
                _logger?.Info("Query templates: menu work took {0} ms, including {1} batch waits totaling {2} ms.",
                    elapsed.ElapsedMilliseconds - menuStartedAt, uiBatcher.YieldCount, uiBatcher.WaitMilliseconds);
                foreach (string warning in warnings)
                    _logger?.Warn("Query templates: {0}", warning);

                TemplateRefreshMessage = "Loaded " + loaded + " of " + catalog.FileCount + " query templates."
                    + (warnings.Count == 0 ? string.Empty : " " + warnings.Count + " warning(s); see the extension log.");
                _logger?.Info("Query templates: {0} Folder: {1}; elapsed {2} ms.", TemplateRefreshMessage, folder, elapsed.ElapsedMilliseconds);
                SetTemplateStatus(TemplateRefreshMessage);
                return failures == 0;
            }
            catch (OperationCanceledException) when (DisposalToken.IsCancellationRequested)
            {
                return false;
            }
            catch (Exception ex)
            {
                await JoinableTaskFactory.SwitchToMainThreadAsync();
                if (DisposalToken.IsCancellationRequested) return false;
                TemplateRefreshMessage = "Could not refresh query templates: " + ex.Message;
                _logger?.Error(ex, "Query templates refresh failed after {0} ms.", elapsed.ElapsedMilliseconds);
                SetTemplateStatus(TemplateRefreshMessage);
                return false;
            }
        }

        private async Task EnsureTemplatesMenuAsync()
        {
            await JoinableTaskFactory.SwitchToMainThreadAsync(DisposalToken);
            if (m_plugin == null)
            {
                var application = await GetServiceAsync(typeof(DTE)) as DTE2;
                var proffer = await GetServiceAsync(typeof(SVsProfferCommands)) as IVsProfferCommands3;
                var menuService = await GetServiceAsync(typeof(IMenuCommandService)) as OleMenuCommandService;
                await WaitForTemplatesUiAccessAsync();
                if (application == null || proffer == null || menuService == null)
                    throw new InvalidOperationException("The SSMS command services are not ready. Use Refresh Templates to retry.");
                _templateIcons = new ImageList();
                _templateIcons.Images.Add(Properties.Resources.script);
                m_plugin = new Plugin(application, proffer, _templateIcons, menuService, "AxialSqlTools", "Aurora.Connect",
                    (ex, message) => _logger?.Warn(ex, message));
            }

            // Resolve the VSCT-owned root on every attempt. A detached replacement
            // or an old COM reference cannot populate the visible toolbar menu.
            m_commandBarQueryTemplates = m_plugin.GetCommandBar(RefreshTemplatesCommand.CommandSet, 0x1100);
            if (m_commandRegistry == null)
                m_commandRegistry = new CommandRegistry(m_plugin, m_commandBarQueryTemplates,
                    new Guid(PackageGuidString), new Guid(PackageGuidGroup));
        }

        private static void SetTemplateStatus(string message)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            try
            {
                var statusBar = GetGlobalService(typeof(SVsStatusbar)) as IVsStatusbar;
                statusBar?.SetText(message.Replace('\r', ' ').Replace('\n', ' '));
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                _logger?.Warn(ex, "Could not update the SSMS status bar for query templates.");
            }
        }
    }
}
