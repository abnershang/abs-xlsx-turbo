# Changelog

## 2026.12.1

### Highlights

- **abs_xlsx_turbo** is an Excel add-in for color, fill, borders, number formats, alignment, decimals, and zoom. Current Excel for Mac loads it as an `.xlam`, with those commands on an ABS ribbon tab and the original Control-Shift shortcuts.

### Changes

- **Workbook open** registers those shortcuts even when the legacy worksheet menu bar is unavailable. On Windows the ABS menu is still created.

### Fixes

- **Add-in open** no longer asks Visual Basic for a forms library that is not on this Mac.
- **Add-in open** keeps each form's files inside the workbook. Visual Basic was looking for those files and reporting that they were not found.
