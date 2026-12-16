using EnvDTE;
using Microsoft.VisualStudio.CommandBars;
using Microsoft.VisualStudio.Shell;
using System;
using System.Collections.Generic;
using System.ComponentModel.Design;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Task = System.Threading.Tasks.Task;

namespace AxialSqlTools
{
    internal sealed class QueryTemplateMenuResult
    {
        internal QueryTemplateMenuResult(int loaded, int failures) { Loaded = loaded; Failures = failures; }
        internal int Loaded { get; }
        internal int Failures { get; }
    }

    internal sealed class QueryTemplateReconcileResult
    {
        internal int Loaded { get; set; }
        internal int Added { get; set; }
        internal int Removed { get; set; }
        internal int Repaired { get; set; }
        internal int Retained { get; set; }
        internal int Failures { get; set; }
        internal int AttachedHandlers { get; set; }
        internal bool HasChanges => Added != 0 || Removed != 0 || Repaired != 0 || AttachedHandlers != 0;
        internal ISet<string> ActiveCommandNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    }

    internal static class QueryTemplateMenuControls
    {
        private const int MaximumMenuDepth = 64;
        private const int MaximumControlsPerMenu = 50000;

        private sealed class ChildMenu
        {
            internal ChildMenu(QueryTemplateFolder folder, CommandBarPopup popup, CommandBar bar)
            {
                Folder = folder;
                Popup = popup;
                Bar = bar;
            }

            internal QueryTemplateFolder Folder { get; }
            internal CommandBarPopup Popup { get; }
            internal CommandBar Bar { get; }
            internal bool IsNew { get; set; }
            internal bool Repaired { get; set; }
        }

        internal static bool TryGetCommandId(Commands commands, CommandBarControl control, out CommandID id)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            return TryReadCommandIdentity(commands, control, out id) && id != null;
        }

        private static bool TryReadCommandIdentity(Commands commands, CommandBarControl control, out CommandID id)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            id = null;
            if (commands == null || control == null) return false;
            try
            {
                commands.CommandInfo(control, out string nativeGuid, out int nativeId);
                if (nativeId > 0 && Guid.TryParse(nativeGuid, out var group)) id = new CommandID(group, nativeId);
                // A successful query with no binding is different from a COM
                // lookup failure: only the latter leaves ownership uncertain.
                return true;
            }
            catch (COMException) { return false; }
            catch (ArgumentException) { return false; }
        }

        internal static async Task ClearAsync(CommandBar root, Commands commands, CommandID refreshCommand,
            CommandID openFolderCommand, Action<Exception> cleanupWarning, Func<Task> beforeUiOperation,
            CancellationToken cancellationToken)
        {
            if (root == null) throw new ArgumentNullException(nameof(root));
            if (commands == null) throw new ArgumentNullException(nameof(commands));
            if (refreshCommand == null) throw new ArgumentNullException(nameof(refreshCommand));
            if (openFolderCommand == null) throw new ArgumentNullException(nameof(openFolderCommand));
            if (refreshCommand.Equals(openFolderCommand))
                throw new ArgumentException("The two built-in template actions must have distinct command identities.");

            var snapshot = await SnapshotAsync(root, beforeUiOperation, cancellationToken);
            // Classify before any mutation, and retain that decision throughout
            // deletion even if a subsequent native identity query fails.
            var dynamicControls = await GetDynamicControlsAsync(snapshot, commands, refreshCommand,
                openFolderCommand, beforeUiOperation, cancellationToken);
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            var ancestors = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { root.Name };
            for (int i = dynamicControls.Count - 1; i >= 0; i--)
                await DeleteControlAsync(dynamicControls[i], cleanupWarning, ancestors, 0,
                    beforeUiOperation, cancellationToken);

            var remaining = await SnapshotAsync(root, beforeUiOperation, cancellationToken);
            if ((await GetDynamicControlsAsync(remaining, commands, refreshCommand, openFolderCommand,
                beforeUiOperation, cancellationToken)).Count != 0)
                throw new InvalidOperationException("SSMS could not remove an existing template menu item. Refresh was stopped to avoid duplicate scripts.");
        }

        internal static Task<QueryTemplateMenuResult> PopulateAsync(QueryTemplateFolder folder, CommandBar bar,
            Aurora.Plugin plugin, Aurora.CommandRegistry registry, Func<QueryTemplateFile, Aurora.CommandBase> createHandler,
            List<string> warnings, Func<Task> beforeUiOperation, CancellationToken cancellationToken)
        {
            return PopulateFolderAsync(folder, bar, plugin, registry, createHandler, warnings,
                beforeUiOperation, cancellationToken, 0);
        }

        private static async Task<QueryTemplateMenuResult> PopulateFolderAsync(QueryTemplateFolder folder,
            CommandBar bar, Aurora.Plugin plugin, Aurora.CommandRegistry registry,
            Func<QueryTemplateFile, Aurora.CommandBase> createHandler, List<string> warnings,
            Func<Task> beforeUiOperation, CancellationToken cancellationToken, int depth)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (depth > MaximumMenuDepth)
            {
                warnings.Add("Templates menu nesting exceeds the supported depth: " + folder.FullPath);
                return new QueryTemplateMenuResult(0, 1);
            }
            int loaded = 0;
            int failures = 0;
            var childMenus = new List<ChildMenu>();
            foreach (var child in folder.Folders)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try
                {
                    var popup = plugin.AddCommandBarMenuPopup(child.CommandName, bar, appendOnly: true);
                    popup.Caption = child.Name;
                    popup.Visible = true;
                    popup.Enabled = false;
                    childMenus.Add(new ChildMenu(child, popup, popup.CommandBar));
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    failures++;
                    warnings.Add("Could not create templates menu '" + child.FullPath + "': " + ex.Message);
                }
            }

            foreach (var file in folder.Files)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try
                {
                    // ClearAsync has already removed all dynamic controls. Avoid
                    // rescanning the preceding buttons for every added script.
                    registry.RegisterCommand(false, createHandler(file), true, bar, appendOnly: true);
                    loaded++;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    failures++;
                    warnings.Add("Could not register template '" + file.FullPath + "': " + ex.Message);
                }
            }
            foreach (var child in childMenus)
            {
                var result = await PopulateFolderAsync(child.Folder, child.Bar, plugin, registry, createHandler,
                    warnings, beforeUiOperation, cancellationToken, depth + 1);
                loaded += result.Loaded;
                failures += result.Failures;
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try
                {
                    // Publish this branch's state directly. Opening a submenu or
                    // a global command-status refresh must not activate its scripts.
                    child.Popup.Enabled = result.Loaded > 0;
                    child.Popup.Visible = true;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    failures++;
                    warnings.Add("Could not enable templates menu '" + child.Folder.FullPath + "': " + ex.Message);
                }
            }
            return new QueryTemplateMenuResult(loaded, failures);
        }

        private static async Task<List<CommandBarControl>> GetDynamicControlsAsync(List<CommandBarControl> controls,
            Commands commands, CommandID refreshCommand, CommandID openFolderCommand,
            Func<Task> beforeUiOperation, CancellationToken cancellationToken)
        {
            bool hasRefresh = false;
            bool hasOpenFolder = false;
            var dynamicControls = new List<CommandBarControl>();
            foreach (var control in controls)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                if (TryGetCommandId(commands, control, out var id) && refreshCommand.Equals(id))
                    hasRefresh = true;
                else if (id != null && openFolderCommand.Equals(id))
                    hasOpenFolder = true;
                else
                    dynamicControls.Add(control);
            }
            if (!hasRefresh || !hasOpenFolder)
                throw new InvalidOperationException("The Query Templates menu is not ready: its built-in actions could not be verified.");
            return dynamicControls;
        }

        private static async Task<List<CommandBarControl>> SnapshotAsync(CommandBar bar,
            Func<Task> beforeUiOperation, CancellationToken cancellationToken)
        {
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            int count = bar.Controls.Count;
            if (count < 0 || count > MaximumControlsPerMenu)
                throw new InvalidOperationException("The templates menu contains an unexpected number of controls.");
            var controls = new List<CommandBarControl>(count);
            // Capture Count once. Never follow a growing native COM enumerator.
            for (int index = 1; index <= count; index++)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                controls.Add(bar.Controls[index]);
            }
            return controls;
        }

        private static async Task DeleteControlAsync(CommandBarControl control, Action<Exception> cleanupWarning,
            HashSet<string> ancestors, int depth, Func<Task> beforeUiOperation, CancellationToken cancellationToken)
        {
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            CommandBar child = null;
            string childName = null;
            bool enteredChild = false;
            if (control is CommandBarPopup popup)
            {
                try
                {
                    child = popup.CommandBar;
                    childName = child.Name;
                    if (depth >= MaximumMenuDepth || ancestors.Contains(childName))
                    {
                        // Remove only the cyclic/deep popup, never its ancestor
                        // bar (which may be the root containing Refresh).
                        child = null;
                        cleanupWarning?.Invoke(new InvalidOperationException("Skipped cyclic or excessively nested templates menu: " + childName));
                    }
                    else
                    {
                        enteredChild = ancestors.Add(childName);
                        var children = await SnapshotAsync(child, beforeUiOperation, cancellationToken);
                        for (int i = children.Count - 1; i >= 0; i--)
                            await DeleteControlAsync(children[i], cleanupWarning, ancestors, depth + 1,
                                beforeUiOperation, cancellationToken);
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { cleanupWarning?.Invoke(ex); }
                finally { if (enteredChild) ancestors.Remove(childName); }
            }
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            try { control.Delete(); }
            catch (Exception ex) { cleanupWarning?.Invoke(ex); }
            if (child != null)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try { child.Delete(); }
                catch (Exception ex) { cleanupWarning?.Invoke(ex); }
            }
        }

        private sealed class NativeTemplateItem
        {
            internal CommandBarControl Control;
            internal CommandBar ChildBar;
            internal string ChildName;
            internal CommandID Identity;
            internal bool IdentityUnavailable;
            internal bool Retained;
        }

        private sealed class DesiredTemplateItem
        {
            internal QueryTemplateFolder Folder;
            internal QueryTemplateFile File;
            internal Aurora.TemplateCommandRegistration Registration;
            internal NativeTemplateItem Existing;
            internal bool RegistrationFailed;
            internal CommandBarControl NextRetained;
        }

        // Native insertion positions are one-based. Track changes in a small
        // prefix-sum tree so a large batch inserted before a retained neighbor
        // never rescans native siblings or repeatedly shifts an index table.
        private sealed class MenuPositions
        {
            private readonly Dictionary<CommandBarControl, int> _original = new Dictionary<CommandBarControl, int>();
            private readonly int[] _counts;
            private readonly int _appendSlot;
            internal MenuPositions(List<NativeTemplateItem> items)
            {
                _appendSlot = items.Count + 1;
                _counts = new int[items.Count + 2];
                for (int i = 0; i < items.Count; i++) { _original.Add(items[i].Control, i + 1); Add(i + 1, 1); }
            }
            private void Add(int index, int amount)
            { for (; index < _counts.Length; index += index & -index) _counts[index] += amount; }
            private int Sum(int index)
            { int sum = 0; for (; index > 0; index -= index & -index) sum += _counts[index]; return sum; }
            internal int Before(CommandBarControl next)
            { return next == null ? Sum(_appendSlot) + 1 : Sum(_original[next]); }
            internal void InsertBefore(CommandBarControl next) { Add(next == null ? _appendSlot : _original[next], 1); }
            internal void Remove(CommandBarControl control) { Add(_original[control], -1); }
        }

        internal static async Task<QueryTemplateReconcileResult> ReconcileAsync(QueryTemplateFolder folder,
            CommandBar root, Aurora.Plugin plugin, Aurora.CommandRegistry registry,
            Func<QueryTemplateFile, Aurora.CommandBase> createHandler, CommandID refreshCommand,
            CommandID openFolderCommand, List<string> warnings, Func<Task> beforeUiOperation,
            CancellationToken cancellationToken, Action rootProcessed = null)
        {
            if (folder == null) throw new ArgumentNullException(nameof(folder));
            if (root == null) throw new ArgumentNullException(nameof(root));
            if (refreshCommand == null || openFolderCommand == null || refreshCommand.Equals(openFolderCommand))
                throw new ArgumentException("The two built-in template actions must have distinct command identities.");
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(cancellationToken);
            var result = new QueryTemplateReconcileResult();
            var protectedBars = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            CollectDesiredState(folder, protectedBars, result.ActiveCommandNames, registry);
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            var native = await CaptureItemsAsync(root, plugin.Commands, beforeUiOperation, cancellationToken);
            bool refreshFound = false, openFound = false;
            foreach (var item in native)
            {
                if (refreshCommand.Equals(item.Identity)) { refreshFound = true; item.Retained = true; }
                if (openFolderCommand.Equals(item.Identity)) { openFound = true; item.Retained = true; }
            }
            // Validate both built-ins before changing commands or native controls.
            if (!refreshFound || !openFound)
                throw new InvalidOperationException("The Query Templates menu is not ready: its built-in actions could not be verified.");
            var ancestors = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { root.Name };
            await ReconcileFolderAsync(folder, root, native, protectedBars, ancestors,
                plugin, registry, createHandler, warnings, result, beforeUiOperation, cancellationToken, 0, rootProcessed);
            return result;
        }

        private static void CollectDesiredState(QueryTemplateFolder folder, HashSet<string> names,
            ISet<string> activeCommands, Aurora.CommandRegistry registry)
        {
            // Cleanup uses the complete filesystem snapshot, even if a native
            // subtree fails to open or reconciliation is depth-limited later.
            foreach (var file in folder.Files) activeCommands.Add(file.CommandName);
            if (!folder.IsAvailable)
                foreach (var name in registry.GetCommandNamesUnderFolder(folder.FullPath)) activeCommands.Add(name);
            foreach (var child in folder.Folders)
            {
                names.Add(child.CommandName);
                CollectDesiredState(child, names, activeCommands, registry);
            }
        }

        private static async Task<List<NativeTemplateItem>> CaptureItemsAsync(CommandBar bar, Commands commands,
            Func<Task> beforeUiOperation, CancellationToken cancellationToken)
        {
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(cancellationToken);
            var controls = bar.Controls;
            int count = controls.Count;
            if (count < 0 || count > MaximumControlsPerMenu)
                throw new InvalidOperationException("The templates menu contains an unexpected number of controls.");
            // Read each control and its binding in the same bounded pass.
            // No mutation starts before this parent's snapshot is complete.
            var items = new List<NativeTemplateItem>(count);
            for (int index = 1; index <= count; index++)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                var control = controls[index];
                var item = new NativeTemplateItem { Control = control };
                if (control is CommandBarPopup popup)
                {
                    item.ChildBar = popup.CommandBar;
                    item.ChildName = item.ChildBar.Name;
                }
                else if (commands != null)
                {
                    item.IdentityUnavailable = !TryReadCommandIdentity(commands, control, out var identity);
                    item.Identity = identity;
                }
                items.Add(item);
            }
            return items;
        }

        private static async Task<int> ReconcileFolderAsync(QueryTemplateFolder folder, CommandBar bar,
            List<NativeTemplateItem> native, HashSet<string> protectedBars, HashSet<string> ancestors,
            Aurora.Plugin plugin, Aurora.CommandRegistry registry, Func<QueryTemplateFile, Aurora.CommandBase> createHandler,
            List<string> warnings, QueryTemplateReconcileResult result, Func<Task> beforeUiOperation,
            CancellationToken cancellationToken, int depth, Action rootProcessed = null)
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(cancellationToken);
            if (depth > MaximumMenuDepth)
            {
                result.Failures++;
                warnings.Add("Templates menu nesting exceeds the supported depth: " + folder.FullPath);
                result.ActiveCommandNames.UnionWith(registry.GetCommandNamesUnderFolder(folder.FullPath));
                return 0;
            }

            var popups = new Dictionary<string, NativeTemplateItem>(StringComparer.OrdinalIgnoreCase);
            var buttons = new Dictionary<CommandID, NativeTemplateItem>();
            bool hasUnidentifiedButtons = false;
            foreach (var item in native)
            {
                if (item.Retained) continue; // The two verified VSCT actions.
                if (item.ChildName != null && !popups.ContainsKey(item.ChildName)) popups.Add(item.ChildName, item);
                else if (item.Control is CommandBarButton)
                {
                    if (item.IdentityUnavailable) hasUnidentifiedButtons = true;
                    else if (item.Identity != null && !buttons.ContainsKey(item.Identity)) buttons.Add(item.Identity, item);
                }
            }
            if (hasUnidentifiedButtons)
            {
                result.Failures++;
                warnings.Add("Could not verify all template button identities in '" + folder.FullPath + "'; unidentified buttons were retained for retry.");
            }

            var desired = new List<DesiredTemplateItem>(folder.Folders.Count + folder.Files.Count);
            foreach (var child in folder.Folders)
            {
                popups.TryGetValue(child.CommandName, out var existing);
                desired.Add(new DesiredTemplateItem { Folder = child, Existing = existing });
                if (existing != null) existing.Retained = true;
            }

            int loaded = 0;
            bool preserveUnknownButtons = false;
            foreach (var file in folder.Files)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var item = new DesiredTemplateItem { File = file };
                desired.Add(item);
                // With no possible match, register the command when inserting
                // its button. This also bounds unfinished work on cancellation.
                if (buttons.Count == 0 && !hasUnidentifiedButtons) continue;
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try
                {
                    item.Registration = registry.EnsureTemplateCommand(file, createHandler, out bool attached);
                    if (attached) result.AttachedHandlers++;
                    buttons.TryGetValue(item.Registration.Identity, out item.Existing);
                    if (!attached && item.Existing == null)
                    {
                        // A missing cached binding may have been replaced by SSMS.
                        item.Registration = registry.EnsureTemplateCommand(file, createHandler, out _, forceLookup: true);
                        buttons.TryGetValue(item.Registration.Identity, out item.Existing);
                    }
                    if (item.Existing == null) continue;
                    item.Existing.Retained = true;
                    result.Retained++;
                    if (item.Registration.Handler.RepairTemplateControl((CommandBarButton)item.Existing.Control,
                        item.Registration.Command)) result.Repaired++;
                    loaded++;
                    result.Loaded++;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    item.RegistrationFailed = true;
                    if (item.Existing == null) preserveUnknownButtons = true;
                    result.Failures++;
                    warnings.Add("Could not reconcile template '" + file.FullPath + "': " + ex.Message);
                }
            }

            // Only allocate the position index when inserting before a retained
            // neighbor. A cold load and an append-only delta need just the count.
            CommandBarControl nextRetained = null;
            MenuPositions positions = null;
            for (int i = desired.Count - 1; i >= 0; i--)
            {
                var item = desired[i];
                if (item.Existing != null) nextRetained = item.Existing.Control;
                else if (nextRetained != null)
                {
                    item.NextRetained = nextRetained;
                    if (positions == null) positions = new MenuPositions(native);
                }
            }
            int nextPosition = native.Count + 1;
            for (int index = native.Count - 1; index >= 0; index--)
            {
                var item = native[index];
                if (item.Retained || (item.Control is CommandBarButton && (preserveUnknownButtons || item.IdentityUnavailable)))
                    continue;
                if (await DeleteObsoleteItemAsync(item, protectedBars, ancestors, warnings, result,
                    beforeUiOperation, cancellationToken, depth))
                {
                    positions?.Remove(item.Control);
                    nextPosition--;
                }
            }

            // Publish the complete current level in display order before any
            // expensive child traversal. Root scripts are immediately usable.
            var children = new List<ChildMenu>(folder.Folders.Count);
            foreach (var item in desired)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (item.File != null && (item.Existing != null || item.RegistrationFailed || hasUnidentifiedButtons))
                    continue;
                if (item.Folder != null && !item.Folder.IsAvailable)
                {
                    if (item.Existing != null) result.Retained++;
                    continue;
                }
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try
                {
                    bool isNew = item.Existing == null;
                    int position = item.NextRetained == null ? nextPosition : positions.Before(item.NextRetained);
                    if (item.Folder != null)
                    {
                        var child = item.Folder;
                        CommandBarPopup popup;
                        if (isNew)
                        {
                            popup = plugin.InsertCommandBarMenuPopup(child.CommandName, bar, position);
                            positions?.InsertBefore(item.NextRetained);
                            nextPosition++;
                            result.Added++;
                            popup.Enabled = false;
                            popup.Caption = child.Name;
                            popup.Visible = true;
                        }
                        else
                        {
                            popup = (CommandBarPopup)item.Existing.Control;
                            result.Retained++;
                        }
                        var childMenu = new ChildMenu(child, popup, isNew ? popup.CommandBar : item.Existing.ChildBar)
                        {
                            IsNew = isNew
                        };
                        if (!isNew)
                        {
                            if (!string.Equals(popup.Caption, child.Name, StringComparison.Ordinal))
                            {
                                popup.Caption = child.Name;
                                childMenu.Repaired = true;
                            }
                            if (!popup.Visible) { popup.Visible = true; childMenu.Repaired = true; }
                        }
                        children.Add(childMenu);
                    }
                    else
                    {
                        if (item.Registration == null)
                        {
                            item.Registration = registry.EnsureTemplateCommand(item.File, createHandler,
                                out bool attached, forceLookup: true);
                            if (attached) result.AttachedHandlers++;
                        }
                        var button = registry.InsertTemplateControl(item.Registration, bar, position);
                        positions?.InsertBefore(item.NextRetained);
                        nextPosition++;
                        result.Added++;
                        item.Registration.Handler.InitializeTemplateControl(button, item.Registration.Command);
                        loaded++;
                        result.Loaded++;
                    }
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    result.Failures++;
                    if (item.Folder != null)
                        result.ActiveCommandNames.UnionWith(registry.GetCommandNamesUnderFolder(item.Folder.FullPath));
                    warnings.Add("Could not reconcile template '" + (item.Folder?.FullPath ?? item.File.FullPath) + "': " + ex.Message);
                }
            }
            rootProcessed?.Invoke();

            foreach (var child in children)
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    var name = child.Folder.CommandName;
                    if (!ancestors.Add(name))
                        throw new InvalidOperationException("Skipped cyclic templates submenu: " + child.Folder.FullPath);
                    int failuresBeforeChild = result.Failures;
                    int childLoaded;
                    try
                    {
                        var childNative = await CaptureItemsAsync(child.Bar, plugin.Commands, beforeUiOperation, cancellationToken);
                        childLoaded = await ReconcileFolderAsync(child.Folder, child.Bar, childNative, protectedBars, ancestors,
                            plugin, registry, createHandler, warnings, result, beforeUiOperation, cancellationToken, depth + 1);
                    }
                    finally { ancestors.Remove(name); }
                    loaded += childLoaded;
                    await CheckpointAsync(beforeUiOperation, cancellationToken);
                    // Unknown contents must not disable a previously working branch.
                    bool incomplete = result.Failures > failuresBeforeChild || child.Folder.HasUnavailableFolder;
                    bool wasEnabled = child.Popup.Enabled;
                    bool enabled = childLoaded > 0 || (incomplete && wasEnabled);
                    if (wasEnabled != enabled) { child.Popup.Enabled = enabled; child.Repaired = true; }
                    if (child.Repaired && !child.IsNew) result.Repaired++;
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    result.Failures++;
                    result.ActiveCommandNames.UnionWith(registry.GetCommandNamesUnderFolder(child.Folder.FullPath));
                    warnings.Add("Could not reconcile templates menu '" + child.Folder.FullPath + "': " + ex.Message);
                }
            }
            return loaded;
        }

        private static async Task<bool> DeleteObsoleteItemAsync(NativeTemplateItem item,
            HashSet<string> protectedBars, HashSet<string> ancestors, List<string> warnings,
            QueryTemplateReconcileResult result, Func<Task> beforeUiOperation,
            CancellationToken cancellationToken, int depth)
        {
            CommandBar child = item.ChildBar;
            bool deleteChild = child != null && !protectedBars.Contains(item.ChildName)
                && !ancestors.Contains(item.ChildName) && depth < MaximumMenuDepth;
            if (deleteChild)
            {
                ancestors.Add(item.ChildName);
                try
                {
                    var children = await CaptureItemsAsync(child, null, beforeUiOperation, cancellationToken);
                    for (int i = children.Count - 1; i >= 0; i--)
                        await DeleteObsoleteItemAsync(children[i], protectedBars, ancestors, warnings,
                            result, beforeUiOperation, cancellationToken, depth + 1);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { result.Failures++; warnings.Add("Could not inspect obsolete templates submenu: " + ex.Message); }
                finally { ancestors.Remove(item.ChildName); }
            }
            await CheckpointAsync(beforeUiOperation, cancellationToken);
            try { item.Control.Delete(); result.Removed++; }
            catch (Exception ex)
            {
                result.Failures++;
                warnings.Add("Could not remove obsolete template menu item: " + ex.Message);
                return false;
            }
            if (deleteChild)
            {
                await CheckpointAsync(beforeUiOperation, cancellationToken);
                try { child.Delete(); }
                catch (Exception ex) { result.Failures++; warnings.Add("Could not remove obsolete templates submenu: " + ex.Message); }
            }
            return true;
        }

        private static async Task CheckpointAsync(Func<Task> beforeUiOperation, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await beforeUiOperation();
            cancellationToken.ThrowIfCancellationRequested();
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(cancellationToken);
        }
    }
}
