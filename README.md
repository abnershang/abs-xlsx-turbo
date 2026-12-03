# ABS XLSX Turbo for Excel on Mac

Cycle through cell formats and adjust zoom with keyboard shortcuts in desktop Excel for Mac. This independent add-in adapts the formatting workflow from Training The Street’s TTS Turbo Macros. [**Download the latest ABS add-in**](https://github.com/abnershang/abs-xlsx-turbo/releases/latest)

<picture>
  <source media="(prefers-reduced-motion: reduce) and (max-width: 600px)" srcset="docs/images/decrease-decimal-compact.png">
  <source media="(prefers-reduced-motion: reduce)" srcset="docs/images/decrease-decimal.png">
  <source media="(max-width: 600px)" srcset="docs/images/decrease-decimal-compact.gif">
  <img src="docs/images/decrease-decimal.gif" width="720" alt="In Excel for Mac, Control + Shift + 0 changes cell B4 from 12.34% to 12.3%. The formula bar shows =B3/B2 throughout.">
</picture>

Training The Street offers TTS Turbo Macros as a paid subscription on Microsoft Marketplace. If these shortcuts help you build financial models, please consider subscribing to support Training The Street’s years of work teaching Excel and financial modeling. [Subscribe to TTS Turbo Macros](https://marketplace.microsoft.com/en-us/product/saas/trainingthestreetllc1714397318263.ttesturbos_test?tab=Overview)

## Install or update

Download the versioned `.xlam` under **Assets** on the release page. Choose one of the two installation methods below.

### From the Developer tab

1. Save the `.xlam` in a folder where you can leave it. In Excel, open **Developer → Excel Add-ins**.
2. Click **Browse…**, select the downloaded `.xlam`, and click **Open**.
3. In **Add-ins available**, check the ABS entry and click **OK**. If prompted, enable macros for ABS. The **ABS** tab should appear on the ribbon.

![Excel for Mac showing the Developer tab and the Add-ins dialog with ABS checked, alongside the Browse and OK buttons.](docs/images/excel-add-ins-mac.png)

If **Developer** is hidden, open **Excel → Preferences → Ribbon & Toolbar**, check **Developer** under **Main Tabs**, and click **Save**. [Microsoft’s Developer tab guide](https://support.microsoft.com/en-us/excel/use-the-developer-tab-to-create-or-delete-a-macro-in-excel-for-mac)

To update, uncheck the old ABS entry before browsing to the new file. To disable ABS, uncheck its entry and click **OK**.

### From the Startup folder

1. Quit Excel. In Finder, press **Command + Shift + G** and open this folder.

   ```text
   ~/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Excel
   ```

2. Copy the add-in there, replacing any previous ABS copy. Reopen Excel. If prompted, enable macros for ABS.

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
| Z | Hide gridlines on the active worksheet |

Formatting preserves values and formulas. Cycling alignment on an entire merged range also unmerges it.

For build, testing, and release instructions, see [Contributing](CONTRIBUTING.md).
