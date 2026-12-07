# Changelog

## 2026.12.13

- Look for the new white A on an emerald background on the **Home → ABS** and **ABS → About** buttons. Both still open the shortcut guide.
- The README now links to the logo kit, including artwork, icons and usage guidelines.

## 2026.12.12

- Press **Ctrl+Shift+Period** to show more decimal places and **Ctrl+Shift+Comma** to show fewer. Ctrl+Shift+9 and Ctrl+Shift+0 are available for Excel’s Unhide Rows and Unhide Columns commands.

## 2026.12.11

- Press **Ctrl+Shift+A** or choose **ABS → Auto Font Color** to color selected cells. Numeric inputs turn blue, formulas black, sheet links green, and workbook links red. Workbook links take priority. Text labels and blanks keep their colors.
- Run the command again after editing to refresh the colors. **Ctrl+Shift+T** still cycles colors manually.

## 2026.12.10

- Press **Ctrl+Shift+Z** or choose **ABS → View → Hide Gridlines** to hide gridlines on the active worksheet. Pressing the shortcut again keeps them hidden.

## 2026.12.9

- Download the add-in as `abs-xlsx-turbo-2026.12.9.xlam`. The filename now includes the package name and version. It contains the same Excel add-in as v2026.12.8.

## 2026.12.8

- Ship ABS as a single local Excel add-in for Mac. Excel loads the Home button, ABS ribbon, and nine Control + Shift shortcuts directly from `ABS.xlam`.
- Replace the web task pane with a native shortcut guide. The existing formatting cycles and five-point zoom controls are available without a localhost server or certificate.

## 2026.12.7

- Add an ABS button to Excel’s Home ribbon that opens the shortcut pane in one click.
- Load ABS for the Excel session using a hidden, macro-free local startup workbook.

## 2026.12.5

- All nine Mac shortcuts now use Control + Shift. When Excel offers a choice, selecting the ABS action assigns that shortcut to the add-in.

## 2026.12.2

### Changes

- Port the ABS formatting commands, five-point zoom controls and About pane to a shared TypeScript and Office.js runtime. The distributable uses the Microsoft 365 unified JSON manifest.
- Generate a local Excel development registration from the same manifest. The local add-in uses HTTPS on loopback and can be tested without a Microsoft 365 developer registration.
- Preserve Excel's Mac shortcuts and expose the active ABS bindings in About. Numeric formatting preserves the cell's formula or value, including mixed currency and percentage formats.

## 2026.12.1

### Highlights

- **abs_xlsx_turbo** is an Excel add-in for color, fill, borders, number formats, alignment, decimals, and zoom. Current Excel for Mac loads it as an `.xlam`, with those commands on an ABS ribbon tab and the original Control-Shift shortcuts.

### Changes

- **Workbook open** registers those shortcuts even when the legacy worksheet menu bar is unavailable. On Windows the ABS menu is still created.

### Fixes

- **Add-in open** no longer asks Visual Basic for a forms library that is not on this Mac.
- **Add-in open** keeps each form's files inside the workbook. Visual Basic was looking for those files and reporting that they were not found.
