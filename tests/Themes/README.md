# SSMS theme checks

From the repository root, run the source checks with Python 3 and its standard library.

```sh
python3 tests/Themes/test_themes.py
```

These checks inspect WPF markup, shared brush references and the theme callbacks for custom drawings. They do not render SSMS or measure contrast.

## Manual verification in SSMS 22

Keep the windows open while switching from Light to Dark, Blue, a custom theme and back. Choose a custom theme with a different selection color and a similar window background so a stale chart is easy to spot. Turn Windows High Contrast on and off during the same session. Open modal dialogs again after each change.

| Surface | What to verify |
| --- | --- |
| Pivot Grid | Expand a group, select a total and open the context menu, filter and underlying rows. Check headers and selected text. High Contrast hides cell shading and leaving it restores the chosen emphasis. |
| SQL Agent Quick Manage | Select a failed run, inspect the steps and try the command editor search. Check selection, line numbers, status glyphs and the split menu. A draft and the selected step should survive a theme change. |
| Grid to Email | Compose a draft, open recipient suggestions and compare the message and attachment previews. Check headers, recipient chips, the attachment icon, validation and disabled Send. Leave the draft unsent. |
| Server Health | Pin a sample and hide a wait category. Check sparklines, bars, legend and tooltip before the next poll. Categories should remain distinguishable in High Contrast. The sample and hidden category should stay pinned and hidden. |
| AG Dashboard | Inspect a database queue and a replica. Check topology links, status text, row selection and queue chart without refreshing. The dashboard follows SSMS without a local theme toggle. |

On each surface, tab through controls and check focus, hover, pressed and disabled states. Switch document tabs, restore a hidden window, then close and reopen it. Verify the current theme appears without a stale popup or a lost selection when returning to an open tab.
