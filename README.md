# ABS XLSX Turbo

Use the **ABS** ribbon tab in Excel to cycle cell formatting, adjust displayed decimals, or change desktop zoom. **About** shows the keyboard shortcuts, including overrides reported by Excel. The commands work with the pane closed.

## Run on your Mac

Use Microsoft 365 Excel for Mac 16.103 or later for the unified manifest, and Node.js 22.12 or later with npm.

1. Run `npm ci`.
2. Run `npm run certs:verify`. If this checkout needs a certificate, run `npm run certs:install` and approve the macOS trust prompt. The certificate is valid for 30 days and trusted for SSL on localhost in your user keychain. To renew, run `npm run certs:remove` and then `npm run certs:install`. Alternatively, supply your own trusted localhost certificate and matching key in `ABS_TLS_CERT` and `ABS_TLS_KEY`.
3. Run `npm run sideload:local`, then `npm start`. Keep the HTTPS server running while using the local add-in.
4. Restart Excel, open a disposable workbook, and select **Home → Add-ins → ABS XLSX Turbo (Local Test)**. Close the task pane and select **ABS → Fill** on a cell containing `=1+2`. The first click should turn an unfilled cell pale yellow. The Fill shortcut should turn it pale cyan and the cell should still display 3.
5. The local developer entry stays in **Home → Add-ins** after restarting Excel. Select it again if the ABS tab is hidden. To uninstall, close the test workbook, run `npm run unsideload:local`, and stop the server with Control+C. Use `npm run certs:remove` to remove the checkout's certificate and key.

**How local testing works.** Excel's on-disk developer catalog uses an add-in-only XML manifest. The local command generates that test manifest and its shortcut mappings from `manifest.json`, with a separate test ID. It loads the same JavaScript, icons, actions, and task pane as the unified package. No developer account is needed for this route. Microsoft's sideload for the unified ZIP requires an account registration. [Mac developer catalog](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac) · [Unified package sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-add-in-with-unified-manifest)

## Build and check

```sh
npm ci
npm run typecheck
npm test
npm run validate
npm run build
```

Validation downloads the versioned JSON schema from Microsoft. The build writes the HTTPS web assets to `dist/public/` and the installable **unified manifest and icons** to `dist/abs-xlsx-turbo.zip`. The manifest targets `https://localhost:3000` for this local build. The application formats cells through Office.js and loads Office.js from Microsoft's production CDN.

For Microsoft's implementation examples, see the [Excel quickstart](https://learn.microsoft.com/en-us/office/dev/add-ins/quickstarts/excel-quickstart-jquery), [shared runtime sample](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/excel-shared-runtime-scenario), and [keyboard shortcut sample](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/office-keyboard-shortcuts).

## Command behavior

| Command | Cycle or action |
| --- | --- |
| Font Color | Blue → green → red → black |
| Fill | No fill → pale yellow → pale cyan → gray → no fill |
| Border | No top or right edge → top → right → both → neither |
| Number Format | Grouped number → US currency → percentage → multiple with an `x` suffix |
| Alignment | General → Center Across Selection → left → right → General. Selecting a merged range exactly also unmerges it. |
| Increase / Decrease Decimal | Adjust the numeric format in each cell. Preserve stored values and formulas, including mixed currency and percentage selections. |
| Zoom In / Out | Change the desktop window zoom by five percentage points, within Excel's 10–400% range. Requires `ExcelApiDesktop 1.1`. |

The manifest owns the ribbon, shortcut defaults and permissions. The shared runtime in `src/main.ts` sends ribbon and keyboard actions through the same queue. `src/formatting.ts` reads and updates the selected Excel ranges. `src/formats.ts` defines the formatting cycles and decimal rules.

On Mac, hold **Control + Shift** and press **T** for text (font) color, **V** for fill, **R** for borders, **N** for number format, or **M** for alignment. Use **9 / 0** for more / fewer decimals and **K / L** for zoom in / out.

If Excel asks which command to run, select the named **ABS XLSX Turbo** action and click **OK**. Excel remembers the choice. For example, selecting **Fill** assigns Control + Shift + V to ABS. See **ABS → About** for your active shortcuts.

After updating the local add-in, fully quit and reopen Excel to load the new bindings. If the first shortcut in a fresh workbook shows “This add-in is no longer available,” dismiss it and use the intended command from the **ABS** ribbon once. You can then continue with the task pane closed.

Number and decimal formatting currently accept up to 100,000 selected cells on desktop and 4,000 on the web.
