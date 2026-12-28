"""Portable checks of the SSMS dialog defaults, bindings, and shared theme resources."""
import re
import unittest
from pathlib import Path
import xml.etree.ElementTree as ET

APP = Path(__file__).resolve().parents[2] / "AxialSqlTools"
XAML = "{http://schemas.microsoft.com/winfx/2006/xaml}"
WPF = "{http://schemas.microsoft.com/winfx/2006/xaml/presentation}"


def source(relative):
    return (APP / relative).read_text(encoding="utf-8-sig")


class DialogChecks(unittest.TestCase):
    def test_safety_default(self):
        path = "QuerySafety/FatalActionWarningDialog.xaml"
        root = ET.parse(APP / path)
        buttons = [item for item in root.iter(WPF + "Button") if item.get("IsDefault") == "True"]
        self.assertEqual([item.get(XAML + "Name") for item in buttons], ["CancelButton"])
        self.assertEqual(buttons[0].get("IsCancel"), "True")
        code = source(path + ".cs")
        self.assertIn("CancelButton.Focus()", code)
        self.assertNotIn("RepeatButton.Focus()", code)
        self.assertNotIn("RepeatButton.IsDefault", code)
        self.assertIn("if (!RepeatButton.IsEnabled) return;", code)

    def test_searchable_categories(self):
        tabs = list(ET.parse(APP / "WindowSettings/SettingsWindowControl.xaml").iter(WPF + "TabItem"))
        visible = [tab for tab in tabs if tab.get("Visibility", "Visible") == "Visible"]
        self.assertTrue(all(tab.get("Tag") for tab in visible))
        self.assertTrue(all(not tab.get("Tag") for tab in tabs if tab not in visible))
        self.assertIn("Connection Colors", [tab.get("Header") for tab in visible])
        self.assertNotIn("GitHub Integration", [tab.get("Header") for tab in visible])

    def test_category_revert_uses_the_same_loader_as_initial_display(self):
        view = ET.parse(APP / "WindowSettings/SettingsWindowControl.xaml")
        code = source("WindowSettings/SettingsWindowControl.xaml.cs")
        for tab in view.iter(WPF + "TabItem"):
            if tab.get("Tag"):
                self.assertIn("only == " + tab.get(XAML + "Name") + ")", code)
        revert = code[code.index("private void RevertCategory"):code.index("private void ClearMatch")]
        self.assertIn("LoadCategories(category)", revert)
        self.assertIn("ClearChanged(category)", revert)
        self.assertNotIn("LoadSavedSettings()", revert)

    def test_color_test_uses_production_priority_and_draft_rules(self):
        code = source("WindowSettings/SettingsWindowControl.xaml.cs")
        preview = code[code.index("private void TestRules"):code.index("private void SubscribeToUpdateResultChanges")]
        self.assertIn("GridAccess.FindMatchingConnectionColor(", preview)
        self.assertIn("_connectionColorRules, out int position", preview)
        self.assertIn("FindMatchingConnectionColor(serverName, databaseName, SettingsManager.GetConnectionColorRules(), out _)",
                      source("Modules/GridAccess.cs"))

    def test_snippets_keep_shared_trigger_and_external_edits(self):
        for path, name in (("WindowSettings/SettingsWindowControl.xaml", "SnippetReplaceMode"),
                           ("SnippetManager/SnippetManagerWindowControl.xaml", "TriggerKey")):
            box = next(item for item in ET.parse(APP / path).iter(WPF + "ComboBox")
                       if (item.get(XAML + "Name") or item.get("Name")) == name)
            self.assertEqual({item.get("Tag") for item in box}, {"Tab", "Enter", "ShiftEnter", "CtrlSpace"})
        code = source("WindowSettings/SettingsWindowControl.xaml.cs")
        self.assertIn("var latest = SettingsManager.GetSnippetSettings();", code)
        for field in ("useSnippets", "replaceKey", "snippetFolder"):
            self.assertIn(f"!= _snippetsAtLoad.{field}) latest.{field} =", code)
        self.assertIn("DisplaySnippets(settings.Snippets);", code)

    def test_sheets_snapshot_precedes_worker(self):
        code = source("Modules/GoogleSheetsExport.cs")
        point = code.index("string sourceQuery = includeSource")
        self.assertLess(point, code.index("await Task.Run(", point))
        self.assertEqual(1, code.count("ScriptFactoryAccess.GetActiveQueryWindowText()"))
        self.assertNotIn("USER_ENTERED", code)

    def test_rule_priority(self):
        code = source("WindowSettings/SettingsWindowControl.xaml.cs")
        self.assertIn("_connectionColorRules.Move(from, to)", code)
        self.assertEqual(code.count("_connectionColorRules.Remove("), 1)
        self.assertNotIn("ButtonEditColorRule_Click", code)
        view = source("WindowSettings/SettingsWindowControl.xaml")
        self.assertIn('CanUserSortColumns="False"', view)
        for field in ("ServerNamePattern", "DatabaseNamePattern"):
            self.assertIn("{Binding " + field + ", UpdateSourceTrigger=PropertyChanged}", view)

    def test_shared_formatter_roundtrip(self):
        for path in ("WindowSettings/SettingsWindowControl.xaml", "Commands/Dialogs/FormatOptionsDialog.xaml"):
            self.assertIn("<local:FormatOptionsControl ", source(path))
        fields = source("Modules/SettingsManager.cs").split("class TSqlCodeFormatSettings", 1)[1]
        fields = re.findall(r"public bool (\w+) =", fields.split("HasAnyFormattingEnabled", 1)[0])
        code = source("WindowSettings/FormatOptionsControl.xaml.cs")
        self.assertGreaterEqual(len(fields), 13)
        for field in fields:
            control = field[0].upper() + field[1:]
            self.assertIn(control + ".IsChecked = options." + field, code)
            self.assertIn(field + " = " + control + ".IsChecked", code)
        self.assertNotIn("SaveTSqlCodeFormatSettings", source("Commands/FormatQueryCommand.cs"))

    def test_theme_and_events(self):
        shared = ET.parse(APP / "Themes/SharedToolWindowTheme.xaml")
        known = {element.get(XAML + "Key") for element in shared.getroot()}
        for folder in ("WindowSettings", "WindowAbout", "Commands/Dialogs", "QuerySafety"):
            for path in (APP / folder).glob("*.xaml"):
                with self.subTest(path=path):
                    view = path.read_text(encoding="utf-8-sig")
                    root = ET.parse(path).getroot()
                    code = Path(str(path) + ".cs").read_text(encoding="utf-8-sig")
                    self.assertIn("SharedToolWindowTheme.xaml", view)
                    self.assertIn("ToolWindowThemeController", code)
                    self.assertIn("ApplySharedTheme(this)", code)
                    for key in re.findall(r"{DynamicResource (Axial\w+)}", view):
                        self.assertIn(key, known)
                    for element in root.iter():
                        for attr in ("Click", "Checked", "Unchecked", "TextChanged", "Handler", "SelectionChanged", "RequestNavigate", "PasswordChanged"):
                            name = element.get(attr, "")
                            if name:
                                self.assertIn(name + "(", code)


if __name__ == "__main__":
    unittest.main()
