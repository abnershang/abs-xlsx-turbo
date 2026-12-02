# ABS XLSX Turbo

Click **Home → ABS** to open the shortcut pane. Use the **ABS** ribbon tab to cycle cell formatting, adjust displayed decimals, or change desktop zoom. Formatting commands work with the pane closed.

## Run on your Mac

Use Microsoft 365 Excel for Mac 16.103 or later for the unified manifest, and Node.js 22.12 or later with npm.

1. Run `npm ci`.
2. Run `npm run certs:verify`. If this checkout needs a certificate, run `npm run certs:install` and approve the macOS trust prompt. The certificate is valid for 30 days and trusted for SSL on localhost in your user keychain. To renew, run `npm run certs:remove` and then `npm run certs:install`. Alternatively, supply your own trusted localhost certificate and matching key in `ABS_TLS_CERT` and `ABS_TLS_KEY`.
3. Run `npm run sideload:local`, then `npm run startup:install`. Run `npm start` and keep the HTTPS server running while using the add-in.
4. Fully quit and reopen Excel. Open a workbook and click **ABS** on the **Home** tab. To check formatting, close the pane and enter `=1+2` in an unfilled cell in a disposable workbook. Press **Control + Shift + V** once for pale yellow and again for pale cyan. The cell should still display 3.
5. To turn off automatic loading, quit Excel and run `npm run startup:remove`. You can still activate ABS through **Home → Add-ins → ABS XLSX Turbo (Local Test)**. To uninstall the local add-in and startup workbook together, quit Excel and run `npm run unsideload:local`. Stop the server with Control+C. Use `npm run certs:remove` to remove the checkout’s certificate and key.

**How the Home button appears at startup.** The startup installer adds a hidden, blank, macro-free workbook named `ABS XLSX Turbo Startup.xlsx` to Excel’s per-user Startup folder. It asks Excel to load the local Office.js add-in in the background. Your workbooks can then use the Home button without embedding the add-in in each file. Run the sideload and startup install commands again after updating the manifest.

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

After updating the local add-in, fully quit and reopen Excel to load the new bindings. If you use a shortcut before activating ABS and Excel says “This add-in is no longer available,” dismiss the message, click **Home → ABS**, close the pane, and retry the shortcut.

Number and decimal formatting currently accept up to 100,000 selected cells on desktop and 4,000 on the web.
