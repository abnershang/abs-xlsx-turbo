# ABS XLSX Turbo for Excel on Mac

Format selected cells and adjust zoom in desktop Excel for Mac. [**Download the latest add-in**](https://github.com/abnershang/abs-xlsx-turbo/releases/latest)

## Install or update

1. Download the versioned `.xlam` under **Assets** on the release page.
2. Quit Excel. In Finder, press **Command + Shift + G** and open this folder.

   ```text
   ~/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Excel
   ```

3. Copy the add-in there, replacing any previous ABS copy. Reopen Excel. If prompted, enable macros for ABS.

To uninstall, quit Excel and remove the ABS file from that folder.

## Use ABS

Use the **ABS** ribbon tab or hold **Control + Shift** and press a key below. **Home → ABS** opens the shortcut guide.

| Key | Command |
| --- | --- |
| T | Cycle font color |
| V | Cycle cell fill |
| R | Cycle top and right borders |
| N | Cycle grouped number, currency, percentage, and multiple formats |
| M | Cycle alignment, including Center Across Selection |
| 9 / 0 | Show more / fewer decimal places |
| K / L | Zoom in / out by five percentage points |

Formatting preserves values and formulas. Cycling alignment on an entire merged range also unmerges it.

For build, testing, and release instructions, see [Contributing](CONTRIBUTING.md).
