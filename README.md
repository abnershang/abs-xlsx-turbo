# <img src="docs/brand/app/ribbon.svg" width="40" height="40" align="absmiddle" alt=""> ABS XLSX Turbo for Excel on Mac

Cycle through cell formats and adjust zoom with keyboard shortcuts in desktop Excel for Mac. This independent add-in adapts the formatting workflow from Training The Street’s TTS Turbo Macros. [**Download the latest ABS add-in**](https://github.com/abnershang/abs-xlsx-turbo/releases/latest)

<picture>
  <source media="(prefers-reduced-motion: reduce) and (max-width: 600px)" srcset="docs/images/decrease-decimal-compact.png">
  <source media="(prefers-reduced-motion: reduce)" srcset="docs/images/decrease-decimal.png">
  <source media="(max-width: 600px)" srcset="docs/images/decrease-decimal-compact.gif">
  <img src="docs/images/decrease-decimal.gif" width="720" alt="In Excel for Mac, Control + Shift + Comma changes cell B4 from 12.34% to 12.3%. The formula bar shows =B3/B2 throughout.">
</picture>

Training The Street offers TTS Turbo Macros as a paid subscription on Microsoft Marketplace. If these shortcuts help you build financial models, please consider subscribing to support Training The Street’s years of work teaching Excel and financial modeling. [Subscribe to TTS Turbo Macros](https://marketplace.microsoft.com/en-us/product/saas/trainingthestreetllc1714397318263.ttesturbos_test?tab=Overview)

## Install or update

Download the versioned `.xlam` under **Assets** on the release page. Use one installation method per Mac. If you enable ABS through the Developer tab, installation is complete and you can skip the Startup folder steps.

### From the Developer tab

1. Save the `.xlam` in a folder where you can leave it. Excel loads it from that location each time it starts. In Excel, open **Developer → Excel Add-ins**.
2. Click **Browse…**, select the downloaded `.xlam`, and click **Open**.
3. In **Add-ins available**, check the ABS entry and click **OK**. If prompted, enable macros for ABS. The **ABS** tab should appear on the ribbon.

![Excel for Mac showing the Developer tab and the Add-ins dialog with ABS checked, alongside the Browse and OK buttons.](docs/images/excel-add-ins-mac.png)

If **Developer** is hidden, open **Excel → Preferences → Ribbon & Toolbar**, check **Developer** under **Main Tabs**, and click **Save**. [Microsoft’s Developer tab guide](https://support.microsoft.com/en-us/excel/use-the-developer-tab-to-create-or-delete-a-macro-in-excel-for-mac)

**To update**, unload the old version before enabling the new one so its shortcuts register correctly.

1. Open **Developer → Excel Add-ins**, uncheck the old ABS entry, and click **OK**.
2. Reopen **Excel Add-ins**, click **Browse…**, and open the new `.xlam`. Check the new entry and click **OK**.

To disable ABS, uncheck its entry and click **OK**. If shortcuts stop working after an update, disable the current version this way, then reopen **Excel Add-ins**, check that same entry, and click **OK** again.

### From the Startup folder

1. Quit Excel. In Finder, press **Command + Shift + G** and open this folder.

   ```text
   ~/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Excel
   ```

2. Copy the add-in there, replacing any previous ABS copy. Reopen Excel. If prompted, enable macros for ABS.

To uninstall or switch to the Developer-tab method, quit Excel and move the ABS file out of the Startup folder.

## Use ABS

Use the **ABS** ribbon tab or hold **Control + Shift** and press a key below. **Home → ABS** opens the shortcut guide.

| Key | Command |
| --- | --- |
| T | Cycle font color |
| A | Auto font color by cell content |
| V | Cycle cell fill |
| R | Cycle top and right borders |
| N | Cycle grouped number, currency, percentage, and multiple formats |
| M | Cycle alignment, including Center Across Selection |
| Period (`.`) / Comma (`,`) | Show more / fewer decimal places |
| K / L | Zoom in / out by five percentage points |
| Z | Hide gridlines on the active worksheet |

If the decimal shortcuts don’t respond while Pinyin is active, switch macOS to the U.S. input source.

**Auto Font Color** colors selected numeric inputs blue, including dates and percentages. Formulas are black, explicit sheet references are green, and workbook links are red. Red takes priority over green. Text labels and blank cells keep their colors. Run the command again after editing cells to refresh the colors.

Formatting preserves values and formulas. Cycling alignment on an entire merged range also unmerges it.

For build, testing, and release instructions, see [Contributing](CONTRIBUTING.md).

The [logo kit](docs/brand/README.md) includes artwork, icons and usage guidelines.
