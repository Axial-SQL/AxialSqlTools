namespace AxialSqlTools
{
    using System;
    using System.ComponentModel;
    using System.Diagnostics;
    using System.Threading;
    using System.Windows;
    using System.Windows.Controls;
    using System.Windows.Controls.Primitives;
    using System.Windows.Media;
    using System.Windows.Navigation;
    using Microsoft.VisualStudio.PlatformUI;
    using Microsoft.VisualStudio.Shell;
    using Microsoft.Win32;

    internal static class VsThemeBrushResolver
    {
        public static Brush ResolveBrush(FrameworkElement scope, object resourceKey)
        {
            if (resourceKey == null)
            {
                return null;
            }

            return scope?.TryFindResource(resourceKey) as Brush
                ?? Application.Current?.TryFindResource(resourceKey) as Brush;
        }

        public static Brush ReadableBrush(Brush candidate, Brush background, Brush foreground)
        {
            if (!(candidate is SolidColorBrush solid) || !(background is SolidColorBrush bg)
                || !(foreground is SolidColorBrush fg)) return foreground;
            Color color = EnsureTextContrast(solid.Color, bg.Color, fg.Color);
            return solid.Color == color && solid.Opacity == 1 ? solid : new SolidColorBrush(color);
        }

        public static Color GetBrushColor(Brush brush, Color fallback)
        {
            if (brush is SolidColorBrush solidBrush)
            {
                return solidBrush.Color;
            }

            return fallback;
        }

        public static double GetRelativeLuminance(Color color)
        {
            double r = color.R / 255.0;
            double g = color.G / 255.0;
            double b = color.B / 255.0;

            double rLinear = r <= 0.03928 ? r / 12.92 : Math.Pow((r + 0.055) / 1.055, 2.4);
            double gLinear = g <= 0.03928 ? g / 12.92 : Math.Pow((g + 0.055) / 1.055, 2.4);
            double bLinear = b <= 0.03928 ? b / 12.92 : Math.Pow((b + 0.055) / 1.055, 2.4);

            return 0.2126 * rLinear + 0.7152 * gLinear + 0.0722 * bLinear;
        }

        public static Color BlendColors(Color baseColor, Color blendColor, double blendAmount)
        {
            blendAmount = Math.Max(0.0, Math.Min(1.0, blendAmount));
            byte r = (byte)Math.Round((baseColor.R * (1.0 - blendAmount)) + (blendColor.R * blendAmount));
            byte g = (byte)Math.Round((baseColor.G * (1.0 - blendAmount)) + (blendColor.G * blendAmount));
            byte b = (byte)Math.Round((baseColor.B * (1.0 - blendAmount)) + (blendColor.B * blendAmount));
            return Color.FromRgb(r, g, b);
        }

        // Preserve a semantic color where possible, including on custom themes.
        public static Color EnsureTextContrast(Color color, Color background, Color fallback)
        {
            double backgroundLuminance = GetRelativeLuminance(background);
            for (int step = 0; step <= 20; step++)
            {
                Color candidate = BlendColors(color, fallback, step / 20.0);
                double luminance = GetRelativeLuminance(candidate);
                double contrast = (Math.Max(luminance, backgroundLuminance) + 0.05)
                    / (Math.Min(luminance, backgroundLuminance) + 0.05);
                if (contrast >= 4.5) return candidate;
            }
            return fallback;
        }
    }

    internal static class ToolWindowThemeResources
    {
        public static void ApplySharedTheme(FrameworkElement control)
        {
            if (SystemParameters.HighContrast)
                ApplyHighContrast(control);
            else
                ApplyHostBrushes(control);

            ApplyHostControlStyles(control);
        }

        private static void ApplyHostBrushes(FrameworkElement control)
        {
            ResourceDictionary resources = control.Resources;
            Brush Find(object key) => VsThemeBrushResolver.ResolveBrush(control, key);

            // A custom theme may supply only one side of a pair. Never use that
            // half against an unrelated foreground or surface from another theme.
            void Pair(string surface, string text, object surfaceKey, object textKey, Brush fallbackSurface, Brush fallbackText)
            {
                Brush background = Find(surfaceKey);
                Brush foreground = Find(textKey);
                bool complete = background != null && foreground != null;
                resources[surface] = complete ? background : fallbackSurface;
                resources[text] = complete ? foreground : fallbackText;
            }

            Pair("AxialThemeBackgroundBrush", "AxialThemeForegroundBrush",
                EnvironmentColors.ToolWindowBackgroundBrushKey, EnvironmentColors.ToolWindowTextBrushKey,
                SystemColors.WindowBrush, SystemColors.WindowTextBrush);
            var bg = (Brush)resources["AxialThemeBackgroundBrush"];
            var fg = (Brush)resources["AxialThemeForegroundBrush"];
            var border = Find(EnvironmentColors.ToolWindowBorderBrushKey) ?? SystemColors.ActiveBorderBrush;
            var link = VsThemeBrushResolver.ReadableBrush(Find(EnvironmentColors.ControlLinkTextBrushKey), bg, fg);
            var accent = Find(EnvironmentColors.MainWindowActiveDefaultBorderBrushKey) ?? link;

            resources["AxialThemeBorderBrush"] = border;
            resources["AxialThemeSubtleBorderBrush"] = Find(EnvironmentColors.PanelSeparatorBrushKey) ?? border;
            resources["AxialThemeLinkBrush"] = link;
            resources["AxialThemeAccentBrush"] = VsThemeBrushResolver.ReadableBrush(accent, bg, link);
            resources["AxialThemeDisabledForegroundBrush"] = Find(EnvironmentColors.SystemGrayTextBrushKey) ?? SystemColors.GrayTextBrush;
            resources["AxialThemeMutedForegroundBrush"] = VsThemeBrushResolver.ReadableBrush(Find(CommonDocumentColors.SupportTextBrushKey), bg, fg);

            // Decorative colors are intended for graphics. Use the host foreground
            // to correct contrast when the same color labels a status or a series.
            Brush Status(object key, object fallbackKey) =>
                VsThemeBrushResolver.ReadableBrush(Find(key) ?? Find(fallbackKey), bg, fg);
            var success = Status(DecorativeColors.GreenPrimaryBrushKey, CommonDocumentColors.StatusBannerSuccessTextBrushKey);
            var error = Status(EnvironmentColors.ToolWindowValidationErrorTextBrushKey, DecorativeColors.RedPrimaryBrushKey);
            resources["AxialThemeStatusSuccessBrush"] = success;
            resources["AxialThemeStatusErrorBrush"] = error;
            resources["AxialThemeStatusWarningBrush"] = Status(DecorativeColors.OrangePrimaryBrushKey, CommonDocumentColors.StatusBannerWarningTextBrushKey);
            resources["AxialThemeChartBrush"] = resources["AxialThemeAccentBrush"];
            resources["AxialThemeChartSecondaryBrush"] = Status(DecorativeColors.PurplePrimaryBrushKey, DecorativeColors.TealPrimaryBrushKey);

            Pair("AxialThemeGridHeaderBackgroundBrush", "AxialThemeGridHeaderForegroundBrush",
                EnvironmentColors.GridHeadingBackgroundBrushKey, EnvironmentColors.GridHeadingTextBrushKey, bg, fg);
            Pair("AxialThemeGridSelectionBrush", "AxialThemeGridSelectionTextBrush",
                EnvironmentColors.SystemHighlightBrushKey, EnvironmentColors.SystemHighlightTextBrushKey,
                SystemColors.HighlightBrush, SystemColors.HighlightTextBrush);
            Pair("AxialThemeInputBackgroundBrush", "AxialThemeInputForegroundBrush",
                CommonControlsColors.TextBoxBackgroundBrushKey, CommonControlsColors.TextBoxTextBrushKey, bg, fg);
            Pair("AxialThemeButtonBackgroundBrush", "AxialThemeButtonForegroundBrush",
                CommonControlsColors.ButtonBrushKey, CommonControlsColors.ButtonTextBrushKey, bg, fg);
            Pair("AxialThemeButtonHoverBrush", "AxialThemeButtonHoverTextBrush",
                CommonControlsColors.ButtonHoverBrushKey, CommonControlsColors.ButtonHoverTextBrushKey, bg, fg);
            Pair("AxialThemeButtonPressedBrush", "AxialThemeButtonPressedTextBrush",
                CommonControlsColors.ButtonPressedBrushKey, CommonControlsColors.ButtonPressedTextBrushKey, bg, fg);
            Pair("AxialThemePrimaryButtonBackgroundBrush", "AxialThemePrimaryButtonForegroundBrush",
                CommonControlsColors.ButtonDefaultBrushKey, CommonControlsColors.ButtonDefaultTextBrushKey,
                (Brush)resources["AxialThemeGridSelectionBrush"], (Brush)resources["AxialThemeGridSelectionTextBrush"]);
            Pair("AxialThemeDangerButtonBackgroundBrush", "AxialThemeDangerButtonForegroundBrush",
                CommonDocumentColors.StatusBannerErrorBrushKey, CommonDocumentColors.StatusBannerErrorTextBrushKey, bg, error);
            Pair("AxialThemeTabHeaderBackgroundBrush", "AxialThemeTabHeaderTextBrush",
                CommonControlsColors.InnerTabInactiveBackgroundBrushKey, CommonControlsColors.InnerTabInactiveTextBrushKey, bg, fg);
            Pair("AxialThemeTabHeaderHoverBrush", "AxialThemeTabHeaderHoverTextBrush",
                CommonControlsColors.InnerTabInactiveHoverBackgroundBrushKey, CommonControlsColors.InnerTabInactiveHoverTextBrushKey, bg, fg);
            Pair("AxialThemeTabHeaderSelectedBrush", "AxialThemeTabHeaderSelectedTextBrush",
                CommonControlsColors.InnerTabActiveBackgroundBrushKey, CommonControlsColors.InnerTabActiveTextBrushKey, bg, fg);
            Pair("AxialThemeToolTipBackgroundBrush", "AxialThemeToolTipForegroundBrush",
                EnvironmentColors.ToolTipBrushKey, EnvironmentColors.ToolTipTextBrushKey, bg, fg);

            // These surfaces host the normal tool-window foreground and have no
            // dedicated color pair. Tint the actual host background very slightly.
            Color bgColor = VsThemeBrushResolver.GetBrushColor(bg, SystemColors.WindowColor);
            Color fgColor = VsThemeBrushResolver.GetBrushColor(fg, SystemColors.WindowTextColor);
            resources["AxialThemeHeaderBackgroundBrush"] = new SolidColorBrush(VsThemeBrushResolver.BlendColors(bgColor, fgColor, .04));
            resources["AxialThemeGridAlternateRowBrush"] = new SolidColorBrush(VsThemeBrushResolver.BlendColors(bgColor, fgColor, .02));
            ApplyComparisonBrushes(resources, bgColor, fgColor,
                VsThemeBrushResolver.GetBrushColor(success, fgColor), VsThemeBrushResolver.GetBrushColor(error, fgColor));
        }

        private static void ApplyComparisonBrushes(ResourceDictionary resources, Color bgColor, Color fgColor, Color successColor, Color errorColor)
        {
            bool isLightTheme = VsThemeBrushResolver.GetRelativeLuminance(bgColor) > 0.6;
            Color diffInsertedBackgroundColor = isLightTheme
                ? VsThemeBrushResolver.BlendColors(bgColor, successColor, 0.20)
                : VsThemeBrushResolver.BlendColors(bgColor, successColor, 0.36);
            Color diffDeletedBackgroundColor = isLightTheme
                ? VsThemeBrushResolver.BlendColors(bgColor, errorColor, 0.20)
                : VsThemeBrushResolver.BlendColors(bgColor, errorColor, 0.36);
            Color diffModifiedBackgroundColor = isLightTheme
                ? VsThemeBrushResolver.BlendColors(bgColor, fgColor, 0.10)
                : VsThemeBrushResolver.BlendColors(bgColor, fgColor, 0.20);
            Color diffInsertedForegroundColor = VsThemeBrushResolver.GetRelativeLuminance(diffInsertedBackgroundColor) > 0.179
                ? Colors.Black
                : Colors.White;
            Color diffDeletedForegroundColor = VsThemeBrushResolver.GetRelativeLuminance(diffDeletedBackgroundColor) > 0.179
                ? Colors.Black
                : Colors.White;
            Color diffModifiedForegroundColor = VsThemeBrushResolver.GetRelativeLuminance(diffModifiedBackgroundColor) > 0.179
                ? Colors.Black
                : Colors.White;

            resources["AxialThemeDiffInsertedBackgroundBrush"] = new SolidColorBrush(diffInsertedBackgroundColor);
            resources["AxialThemeDiffInsertedForegroundBrush"] = new SolidColorBrush(diffInsertedForegroundColor);
            resources["AxialThemeDiffDeletedBackgroundBrush"] = new SolidColorBrush(diffDeletedBackgroundColor);
            resources["AxialThemeDiffDeletedForegroundBrush"] = new SolidColorBrush(diffDeletedForegroundColor);
            resources["AxialThemeDiffModifiedBackgroundBrush"] = new SolidColorBrush(diffModifiedBackgroundColor);
            resources["AxialThemeDiffModifiedForegroundBrush"] = new SolidColorBrush(diffModifiedForegroundColor);
        }

        private static void ApplyHighContrast(FrameworkElement scope)
        {
            // Do not blend, dim or invent semantic colors in a high-contrast theme.
            foreach (string name in new[] { "Background", "HeaderBackground", "InputBackground", "GridHeaderBackground",
                "GridAlternateRow", "TabHeaderBackground", "TabHeaderHover", "ButtonBackground",
                "DiffInsertedBackground", "DiffDeletedBackground", "DiffModifiedBackground", "ToolTipBackground" })
                scope.Resources["AxialTheme" + name + "Brush"] = SystemColors.WindowBrush;
            foreach (string name in new[] { "Foreground", "InputForeground", "ButtonForeground",
                "GridHeaderForeground", "MutedForeground", "StatusWarning", "Chart", "ChartSecondary",
                "TabHeaderText", "TabHeaderHoverText", "Border", "SubtleBorder", "Accent", "StatusError", "StatusSuccess",
                "DiffInsertedForeground", "DiffDeletedForeground", "DiffModifiedForeground", "ToolTipForeground" })
                scope.Resources["AxialTheme" + name + "Brush"] = SystemColors.WindowTextBrush;
            foreach (string name in new[] { "GridSelection", "ButtonHover", "ButtonPressed", "TabHeaderSelected", "PrimaryButtonBackground",
                "DangerButtonBackground" })
                scope.Resources["AxialTheme" + name + "Brush"] = SystemColors.HighlightBrush;
            foreach (string name in new[] { "GridSelectionText", "ButtonHoverText", "ButtonPressedText", "TabHeaderSelectedText", "PrimaryButtonForeground", "DangerButtonForeground" })
                scope.Resources["AxialTheme" + name + "Brush"] = SystemColors.HighlightTextBrush;
            scope.Resources["AxialThemeLinkBrush"] = SystemColors.HotTrackBrush;
            scope.Resources["AxialThemeDisabledForegroundBrush"] = SystemColors.GrayTextBrush;
        }

        private static void ApplyHostControlStyles(FrameworkElement scope)
        {
            // The shell templates cover focus, disabled, hover, popup and editable
            // states that cannot be themed by setting Background/Foreground alone.
            // Keep shared XAML styles as a fallback for hosts missing a resource.
            UseHostStyle(scope, typeof(Button), VsResourceKeys.ThemedDialogButtonStyleKey);
            UseHostStyle(scope, typeof(CheckBox), VsResourceKeys.ThemedDialogCheckBoxStyleKey);
            UseHostStyle(scope, typeof(RadioButton), VsResourceKeys.ThemedDialogRadioButtonStyleKey);
            UseHostStyle(scope, typeof(ToggleButton), VsResourceKeys.ThemedDialogToggleButtonStyleKey);
            UseHostStyle(scope, typeof(TextBox), VsResourceKeys.ThemedDialogTextBoxStyleKey);
            UseHostStyle(scope, typeof(ComboBox), VsResourceKeys.ThemedDialogComboBoxStyleKey);
            UseHostStyle(scope, typeof(ComboBoxItem), VsResourceKeys.ComboBoxItemStyleKey);
            UseHostStyle(scope, typeof(ListBox), VsResourceKeys.ThemedDialogListBoxStyleKey);
            UseHostStyle(scope, typeof(ListView), VsResourceKeys.ThemedDialogListViewStyleKey);
            UseHostStyle(scope, typeof(ListViewItem), VsResourceKeys.ThemedDialogListViewItemStyleKey);
            UseHostStyle(scope, typeof(GridViewColumnHeader), VsResourceKeys.ThemedDialogGridViewColumnHeaderStyleKey);
            UseHostStyle(scope, typeof(TreeView), VsResourceKeys.ThemedDialogTreeViewStyleKey);
            UseHostStyle(scope, typeof(TreeViewItem), VsResourceKeys.ThemedDialogTreeViewItemStyleKey);
            UseHostStyle(scope, typeof(ScrollBar), VsResourceKeys.ScrollBarStyleKey);
            UseHostStyle(scope, typeof(ScrollViewer), VsResourceKeys.ScrollViewerStyleKey);
            UseHostStyle(scope, typeof(ProgressBar), VsResourceKeys.ProgressBarStyleKey);
        }

        private static void UseHostStyle(FrameworkElement scope, Type targetType, object key)
        {
            var defaults = scope.TryFindResource(VsResourceKeys.ThemedDialogDefaultStylesKey) as ResourceDictionary;
            var style = scope.TryFindResource(key) as Style ?? defaults?[targetType] as Style;
            if (style != null && style.TargetType.IsAssignableFrom(targetType) && !ReferenceEquals(scope.Resources[targetType], style))
                scope.Resources[targetType] = style;
        }
    }

    internal sealed class ToolWindowThemeController : IDisposable
    {
        private readonly FrameworkElement control;
        private readonly Action applyTheme;
        private bool isThemeSubscribed;
        private int refreshPending;
        private bool disposed;

        public ToolWindowThemeController(FrameworkElement control, Action applyTheme)
        {
            this.control = control ?? throw new ArgumentNullException(nameof(control));
            this.applyTheme = applyTheme ?? throw new ArgumentNullException(nameof(applyTheme));

            this.control.Loaded += OnLoaded;
            this.control.Unloaded += OnUnloaded;
            this.control.IsVisibleChanged += OnIsVisibleChanged;
            if (control is Window window) window.Closed += OnClosed;

            this.applyTheme();
        }

        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();

            if (disposed) return;
            applyTheme();
            SubscribeToThemeChanges();
        }

        private void OnUnloaded(object sender, RoutedEventArgs e)
        {
            UnsubscribeFromThemeChanges();
        }

        private void OnIsVisibleChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();

            if (!disposed && control.IsVisible)
            {
                applyTheme();
            }
        }

        private void SubscribeToThemeChanges()
        {
            if (isThemeSubscribed)
            {
                return;
            }

            VSColorTheme.ThemeChanged += OnVsThemeChanged;
            SystemParameters.StaticPropertyChanged += OnSystemParametersChanged;
            SystemEvents.UserPreferenceChanged += OnUserPreferenceChanged;
            isThemeSubscribed = true;
        }

        private void UnsubscribeFromThemeChanges()
        {
            if (!isThemeSubscribed)
            {
                return;
            }

            VSColorTheme.ThemeChanged -= OnVsThemeChanged;
            SystemParameters.StaticPropertyChanged -= OnSystemParametersChanged;
            SystemEvents.UserPreferenceChanged -= OnUserPreferenceChanged;
            isThemeSubscribed = false;
        }

        private void OnVsThemeChanged(ThemeChangedEventArgs e)
        {
            QueueThemeRefresh();
        }

        private void OnSystemParametersChanged(object sender, PropertyChangedEventArgs e)
        {
            if (string.IsNullOrEmpty(e.PropertyName) || e.PropertyName == nameof(SystemParameters.HighContrast)) QueueThemeRefresh();
        }

        private void OnUserPreferenceChanged(object sender, UserPreferenceChangedEventArgs e)
        {
            // Switching between contrast schemes can change the system brushes
            // without changing the HighContrast flag.
            if (e.Category == UserPreferenceCategory.Color || e.Category == UserPreferenceCategory.Accessibility)
                QueueThemeRefresh();
        }

        private void QueueThemeRefresh()
        {
            if (disposed || control.Dispatcher.HasShutdownStarted || Interlocked.Exchange(ref refreshPending, 1) != 0) return;
            // Wait until the shell has replaced its WPF resources. Ignore queued
            // work after unloading or closing the window.
            _ = control.Dispatcher.BeginInvoke(new Action(() =>
            {
                Interlocked.Exchange(ref refreshPending, 0);
                if (!disposed && isThemeSubscribed) applyTheme();
            }), System.Windows.Threading.DispatcherPriority.Loaded);
        }

        private void OnClosed(object sender, EventArgs e) => Dispose();

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            control.Loaded -= OnLoaded;
            control.Unloaded -= OnUnloaded;
            control.IsVisibleChanged -= OnIsVisibleChanged;
            if (control is Window window) window.Closed -= OnClosed;
            UnsubscribeFromThemeChanges();
        }
    }

    internal static class ToolWindowNavigation
    {
        public static bool OpenExternalUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                return false;
            }

            Process.Start(new ProcessStartInfo(url)
            {
                UseShellExecute = true,
            });

            return true;
        }

        public static void HandleRequestNavigate(RequestNavigateEventArgs e)
        {
            if (e == null)
            {
                return;
            }

            if (OpenExternalUrl(e.Uri?.AbsoluteUri))
            {
                e.Handled = true;
            }
        }
    }
}
