"""Source-level WPF theme checks. See README.md for live SSMS verification."""
from pathlib import Path
import re
import unittest
import xml.etree.ElementTree as ET

APP = Path(__file__).resolve().parents[2] / "AxialSqlTools"
WPF = "{http://schemas.microsoft.com/winfx/2006/xaml/presentation}"
KEY = "{http://schemas.microsoft.com/winfx/2006/xaml}Key"
SHARED = "Themes/SharedToolWindowTheme.xaml"
AG = "HealthDashboards/DistributedAgDashboardControl.xaml"
AG_DETAILS = "HealthDashboards/DistributedAgDashboardDetails.cs"
SERVER = "HealthDashboards/HealthDashboard_ServerControl.xaml"
JOBS = "JobQuickView/JobQuickViewWindow.xaml"
JOB_STYLES = "JobQuickView/JobQuickViewStyles.xaml"
PIVOT = "PivotGrid/PivotGridWindowControl.xaml"
VIEWS = (AG, SERVER, JOBS, PIVOT, "GridToEmail/ToolWindowGridToEmailControl.xaml",
         "PivotGrid/PivotBuilderControl.xaml", "PivotGrid/PivotFilterWindow.xaml",
         "PivotGrid/PivotDetailsWindow.xaml")
PAGES = {name: ET.parse(APP / name).getroot()
         for name in (*VIEWS, JOB_STYLES, "GridToEmail/RecipientEditor.xaml", SHARED)}


def source(path):
    return (APP / path).read_text(encoding="utf-8-sig")


def dynamic(key):
    return "{DynamicResource AxialTheme" + key + "Brush}"


def setters(element):
    return {s.get("Property"): s.get("Value") for s in element.findall(WPF + "Setter")}


def theme_callback(path):
    # Match the method's closing brace at its original indentation level.
    match = re.search(r"^([ \t]*)private\s+void\s+ApplyTheme\(\)\s*\{(.*?)^\1}", source(path), re.M | re.S)
    if not match:
        raise AssertionError(f"No ApplyTheme callback in {path}")
    return match[2]


class ThemeChecks(unittest.TestCase):
    def test_live_theme_on_each_surface(self):
        for name in VIEWS:
            with self.subTest(view=name):
                root = PAGES[name]
                for prop in ("Background", "Foreground"):
                    self.assertEqual(root.get(prop), dynamic(prop))
                # Quick Manage merges the shell styles through its own dictionary.
                chain = (JOBS, JOB_STYLES, SHARED) if name == JOBS else (name, SHARED)
                for page, dependency in zip(chain, chain[1:]):
                    dictionaries = PAGES[page].iter(WPF + "ResourceDictionary")
                    self.assertTrue(any(d.get("Source", "").endswith(dependency) for d in dictionaries),
                                    f"{page} must merge {dependency}")
                code = source(name + ".cs")
                self.assertRegex(code, r"new\s+ToolWindowThemeController\s*\(\s*this\s*,")
                self.assertIn("ApplySharedTheme(this)", source(AG_DETAILS) if name == AG else code)

    def test_shared_brush_references(self):
        known = {item.get(KEY) for item in PAGES[SHARED] if item.get(KEY)}
        for name, root in PAGES.items():
            with self.subTest(page=name):
                for node in root.iter():
                    for attr, value in node.attrib.items():
                        prop = node.get("Property") if attr == "Value" else attr
                        if prop in {"Background", "Foreground", "BorderBrush", "Fill", "Stroke",
                                    "Color", "CaretBrush", "RowBackground", "AlternatingRowBackground"}:
                            self.assertTrue(value == "Transparent" or value.startswith("{"),
                                            f"Fixed {prop}: {value}")
                        for key in re.findall(r"\{DynamicResource\s+(AxialTheme\w+Brush)\}", value):
                            self.assertTrue(key in known, f"Missing shared brush {key}")
                        self.assertNotRegex(value, r"\{StaticResource\s+AxialTheme\w+Brush\}")

        # Custom drawings and generated columns have no XAML for their brush references.
        for folder in {Path(view).parent for view in VIEWS}:
            for path in (APP / folder).glob("*.cs"):
                used = set(re.findall(r'"(AxialTheme\w+Brush)"', source(path)))
                self.assertFalse(used - known, f"{path.name} references unknown brushes {used - known}")

    def test_selection_and_header_text_match_their_surfaces(self):
        shared = PAGES[SHARED]
        for target in ("DataGridColumnHeader", "DataGridRowHeader"):
            style = shared.find(f"{WPF}Style[@TargetType='{target}']")
            self.assertEqual(setters(style)["Background"], dynamic("GridHeaderBackground"))
            self.assertEqual(setters(style)["Foreground"], dynamic("GridHeaderForeground"))
        for target in ("TextBox", "RichTextBox"):
            style = shared.find(f"{WPF}Style[@TargetType='{target}']")
            self.assertEqual(setters(style)["SelectionBrush"], dynamic("GridSelection"))
            self.assertEqual(setters(style)["SelectionTextBrush"], dynamic("GridSelectionText"))
        for target in ("ListBoxItem", "DataGridCell", "DataGridRow"):
            style = shared.find(f"{WPF}Style[@TargetType='{target}']")
            trigger = style.find(f".//{WPF}Trigger[@Property='IsSelected'][@Value='True']")
            self.assertEqual(setters(trigger)["Background"], dynamic("GridSelection"))
        pairs = {dynamic("GridSelection"): dynamic("GridSelectionText"),
                 dynamic("TabHeaderSelected"): dynamic("TabHeaderSelectedText"),
                 dynamic("TabHeaderHover"): dynamic("TabHeaderHoverText"),
                 dynamic("GridHeaderBackground"): dynamic("GridHeaderForeground")}
        for name, root in PAGES.items():
            with self.subTest(page=name):
                for node in root.iter():
                    values = setters(node)
                    background = values.get("Background")
                    if background in pairs:
                        self.assertEqual(values.get("Foreground"), pairs[background], str(node.attrib))

    def test_high_contrast_covers_the_entire_shared_palette(self):
        # A key missing from either path leaves a stale local override after switching.
        expected = {item.get(KEY) for item in PAGES[SHARED] if item.tag == WPF + "SolidColorBrush"}
        code = source("Modules/ToolWindowThemeSupport.cs")
        regular, contrast = code.split("private static void ApplyHighContrast", 1)
        contrast = contrast.split("private static void ApplyHostControlStyles", 1)[0]
        self.assertEqual(set(re.findall(r'"(AxialTheme\w+Brush)"', regular)), expected)
        assigned = set(re.findall(r'"(AxialTheme\w+Brush)"', contrast))
        for group in re.findall(r'new\[\]\s*\{([^}]+)\}', contrast):
            assigned.update("AxialTheme" + name + "Brush" for name in re.findall(r'"(\w+)"', group))
        self.assertEqual(assigned, expected)
        self.assertNotIn("BlendColors", contrast)

    def test_generated_headers_use_both_brushes(self):
        # The message preview and pivot bands draw headers outside DataGrid styles.
        for path in ("GridToEmail/EmailBodyRenderer.cs", "PivotGrid/PivotGridWindowControl.Table.cs"):
            with self.subTest(path=path):
                code = source(path)
                self.assertIn("AxialThemeGridHeaderBackgroundBrush", code)
                self.assertIn("AxialThemeGridHeaderForegroundBrush", code)

    def test_live_pivot_high_contrast(self):
        callback = theme_callback(PIVOT + ".cs")
        self.assertIn("SystemParameters.HighContrast", callback)
        self.assertIn("Visibility.Collapsed", callback)
        self.assertIn("Visibility.Visible", callback)
        self.assertIn('Resources["PivotEmphasisVisibility"]', callback)
        self.assertIn("{DynamicResource PivotEmphasisVisibility}", source(PIVOT))

    def test_quick_manage_tab_spacing_stays_inside_headers(self):
        # WPF TabPanel excludes the outer margin from the space it arranges for each tab.
        tab_control = PAGES[JOBS].find(f".//{WPF}TabControl")
        self.assertEqual(tab_control.get("ItemContainerStyle"), "{StaticResource NavTab}")
        style = PAGES[JOB_STYLES].find(f"{WPF}Style[@{KEY}='NavTab']")
        margin = setters(style).get("Margin", "0")
        self.assertTrue(all(float(v) == 0 for v in margin.split(",")), margin)
        self.assertIsNotNone(style.find(f".//{WPF}ContentPresenter[@ContentSource='Header']"))
        for border in style.iter(WPF + "Border"):
            self.assertNotIn("Height", border.attrib)
            self.assertNotIn("Width", border.attrib)
        for setter in style.iter(WPF + "Setter"):
            if not setter.get("TargetName"):
                self.assertNotIn(setter.get("Property"), ("Height", "Width", "FontWeight"))

    def test_email_icons_do_not_depend_on_private_font_glyphs(self):
        for view in ("GridToEmail/ToolWindowGridToEmailControl.xaml", "GridToEmail/RecipientEditor.xaml"):
            with self.subTest(view=view):
                # Parse character references before checking for private-use glyphs.
                for node in PAGES[view].iter():
                    for value in (*node.attrib.values(), node.text or ""):
                        self.assertNotRegex(value, r"[\ue000-\uf8ff]")

    def test_job_editor_refreshes_host_highlighting(self):
        self.assertIn("ApplyEditorTheme", theme_callback(JOBS + ".cs"))
        editor = source("JobQuickView/JobCommandEditorSupport.cs")
        self.assertRegex(editor, r"SqlEditorSupport\.ApplyTheme\([^;]*useHostColors:\s*true")
        self.assertIn("SqlEditorSupport.ApplyHighlightingTheme", editor)
        self.assertNotRegex(editor, r"<Color\b[^>]*foreground=")
        self.assertNotRegex(source(JOB_STYLES) + source(JOBS) + source(JOBS + ".cs"),
                            r"QuickManage\w+Brush|ApplySemanticColors")

    def test_no_independent_ag_palette_or_switch(self):
        dashboard = source(AG) + source(AG + ".cs") + source(AG_DETAILS)
        self.assertNotRegex(dashboard, r"\b(?:manualDark|ThemeClick|ThemeIcon)\b")
        self.assertNotRegex(dashboard, r'Resources\s*\[\s*"(?:Ag|AxialTheme)')

    def test_theme_changes_repaint_existing_charts(self):
        # Inspect the actual theme callbacks. A redraw on the next data poll
        # alone would leave the previous colors on paused and pinned charts.
        ag = theme_callback(AG_DETAILS)
        self.assertIn("Chart.InvalidateVisual", ag)
        server = theme_callback(SERVER + ".cs")
        self.assertIn("Chart.RefreshTheme", server)
        self.assertIn("ShowLegend", server)
        self.assertGreaterEqual(server.count(".RefreshTheme"), 2, "Also refresh the sparklines")
        for chart in ("DistributedAgQueueChart", "ServerHealthCharts"):
            with self.subTest(chart=chart):
                code = source(f"HealthDashboards/{chart}.cs")
                self.assertIn("AxialThemeChartBrush", code)
                self.assertIn("SystemParameters.HighContrast", code)
                self.assertNotRegex(code, r"\b(?:Color\.FromRgb|Palette)\s*\(\s*(?:0x|\d)")


if __name__ == "__main__":
    unittest.main(verbosity=2)
