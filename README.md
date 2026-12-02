# ABS XLSX Turbo for Excel on Mac

Open a workbook, select cells, and hold **Control + Shift** while pressing one of the keys below. Click **Home → ABS** to see the shortcuts inside Excel. The **ABS** tab has a button for each command.

| Key | Command | What changes |
| --- | --- | --- |
| T | Font Color | Blue → green → red → black |
| V | Fill | No fill → pale yellow → pale cyan → gray → no fill |
| R | Border | Neither edge → top → right → both → neither |
| N | Number Format | Grouped number → dollar currency → percentage → multiple with an x suffix |
| M | Alignment | General → Center Across Selection → left → right → General. Selecting a merged range exactly also unmerges it. |
| 9 | Increase Decimal | Show one more decimal place |
| 0 | Decrease Decimal | Show one fewer decimal place |
| K | Zoom In | Increase the workbook window zoom by five points |
| L | Zoom Out | Decrease the workbook window zoom by five points |

The commands format the selected cells and preserve their values and formulas. Decimals can be changed on up to 100,000 selected cells at a time. Each cell retains its currency or percentage format. Zoom ranges from 10% to 400%.

## Install

Download the versioned add-in, for example `abs-xlsx-turbo-2026.12.9.xlam`. It runs inside desktop Excel without a web server, a localhost certificate, or a Microsoft developer registration. [Latest private release](https://github.com/abnershang/abs-xlsx-turbo/releases/latest)

1. Quit Excel. In Finder, press **Command + Shift + G** and paste the folder path below.

   ```text
   ~/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Excel
   ```

2. Copy the downloaded `.xlam` there. For an update, replace the previous ABS add-in so Excel loads only one copy. If your installed file is named `ABS.xlam`, you can keep that name.
3. Open Excel and create or open a workbook. If Excel asks whether to enable macros for ABS, choose **Enable Macros** for this file.
4. Look for **ABS** on the **Home** ribbon. Excel loads the add-in for workbooks on this Mac each time it starts.

To uninstall, quit Excel and remove the ABS add-in file from that folder. [Microsoft’s guide to the Excel startup folder](https://support.microsoft.com/en-us/excel/customize-how-excel-starts-in-excel-for-mac)

## Build and check

Excel writes the native VBA project. The Python builder attaches the Home button, custom ABS tab, and icon to that project. Python is only used for development.

To change commands, import `native/AbsCommands.bas` into a new blank workbook in Excel's Visual Basic Editor. Use **Debug → Compile VBAProject**, then save the workbook as **Excel Add-In (.xlam)** in a temporary folder. Build the repository copy from that file.

```sh
python3 scripts/build_xlam.py --template /path/to/Excel-saved.xlam
```

For ribbon-only changes, edit `native/customUI14.xml` or `native/icon.png` and run `python3 scripts/build_xlam.py`. The builder preserves the workbook's embedded VBA.

```sh
python3 scripts/build_xlam.py --check
python3 -m unittest discover -s tests -p 'test_*.py'
uv run --no-project --with oletools==0.60.2 python scripts/verify_vba.py
```

The last check compares the VBA embedded in the add-in with the reviewed source. For a quick check in Excel, enter `=1+2` in an unfilled cell. Click **ABS → Fill** once for pale yellow and press **Control + Shift + V** once for pale cyan. Confirm the formula bar still shows `=1+2` and the cell still displays **3**.

## Release on GitHub

Release versions use `YYYY.M.PATCH`. Put the version and its release notes at the top of `CHANGELOG.md`. Push the tested `ABS.xlam` and its matching source to `main`, then wait for **Validate ABS XLSX Turbo** to pass.

In GitHub, open **Actions → Release ABS XLSX Turbo → Run workflow**. Select `main`, enter the changelog version without the `v` prefix, and copy the full commit SHA from the successful validation run. Leave **Publish** unchecked for a rehearsal. This checks the release against GitHub without creating a tag or release.

When ready to distribute that revision, run the workflow again with **Publish** checked. The `vYYYY.M.PATCH` release includes one download named `abs-xlsx-turbo-YYYY.M.PATCH.xlam`. The release notes include its SHA-256 checksum.

If publication stops after creating a draft, inspect the error and use **Re-run failed jobs** on that same workflow run. It can resume its own draft and verify an existing upload before publishing.
