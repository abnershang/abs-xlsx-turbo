# Contributing to ABS XLSX Turbo

## Build and test

Run these commands from a clean checkout.

```sh
python3 scripts/build_xlam.py
python3 scripts/build_xlam.py --check
python3 -m unittest discover -s tests -p 'test_*.py'
uv run --no-project --with oletools==0.60.2 python scripts/verify_vba.py
```

The build downloads the Excel-authored workbook identified by `native/template.json`, checks its SHA-256, and packages it with `native/customUI14.xml` and `native/icon.png`. The output is `dist/ABS.xlam`. The final check compares the embedded VBA with `native/AbsCommands.bas`. Only development needs Python. Excel users install the versioned file from Releases.

### Change the ribbon or macros

For ribbon layout changes, edit `native/customUI14.xml` and rebuild. For icon changes, update the [ribbon artwork](docs/brand/app/ribbon.svg), refresh the exports in the [logo kit](docs/brand/README.md), copy `docs/brand/app/ribbon-80.png` to `native/icon.png`, and rebuild. When changing VBA, use Excel to compile the updated module.

1. Edit `native/AbsCommands.bas`. Import it into a blank workbook in Excel for Mac's Visual Basic Editor. Choose **Debug → Compile VBAProject** and save the workbook in a temporary folder as **Excel Add-In (.xlam)**.
2. Build with `python3 scripts/build_xlam.py --template /path/to/Excel-saved.xlam`. Run the checks above starting with `--check`, so you test the new build. In a disposable workbook, try the changed commands from both the ribbon and the keyboard. For a Fill smoke test, enter `=1+2` in an unfilled cell. **ABS → Fill** followed by **Control + Shift + V** should take it from pale yellow to cyan while the cell displays **3**.
3. To make that VBA build reproducible in CI, a maintainer uploads the tested `dist/ABS.xlam` as a template asset on a dedicated GitHub **prerelease** in this repository. Use the prerelease tag, asset name, and uploaded file's SHA-256 in `native/template.json`. Commit the updated pin alongside the reviewed VBA source. Keep that asset available to builds of this revision.

### Test Auto Font Color in Excel

In a disposable workbook, select a number, a local formula, a reference to another sheet, and a formula that references both another sheet and another open workbook. Include a text label, a blank cell, and the formula `="[Book]Sheet!"`. Give all cells a distinctive starting font color.

Press **Control + Shift + A**. Expect blue, black, green, and red for the first four cells. The label and blank should retain their color, and the quoted text formula should turn black. Check that values and formulas are unchanged. Reset the number's color, select only that cell, and choose **ABS → Auto Font Color**. Only that cell should change to blue.

### Offline builds

With an existing template on disk, `--template /path/to/file.xlam` also supports an offline build. Generated add-ins belong in `dist/` locally and in GitHub Releases for distribution.

## Publish a release

1. Add a `YYYY.M.PATCH` entry to the top of `CHANGELOG.md` and push the source to `main`. Wait for **Validate ABS XLSX Turbo** to pass. Copy the full commit SHA from the successful run.
2. Open **Actions → Release ABS XLSX Turbo → Run workflow**. Select `main` and enter the version without the `v` prefix and the full SHA. Leave **Publish** unchecked for a read-only rehearsal.
3. To publish, run the workflow with **Publish** checked for the same revision. It builds the candidate, verifies the uploaded file's SHA-256, and publishes `abs-xlsx-turbo-YYYY.M.PATCH.xlam` under the matching `vYYYY.M.PATCH` tag.

If the workflow stops after creating a draft, inspect the error and select **Re-run failed jobs** on that same run. It can resume its own draft and verify the uploaded file before publishing.
