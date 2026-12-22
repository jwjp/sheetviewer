# Sheetview

**English** | [한국어](README.ko.md)

Sheetview is an open-source, read-only viewer for CSV, Excel, and HanCell spreadsheets. Use it in a browser or as an installable Windows app. Files are processed on your device and are never uploaded to a server.

The app opens in Korean and can switch to English. That choice stays on this device. This README also has a [Korean translation](README.ko.md).

## Use Sheetview

Download the Windows installer from [GitHub Releases](https://github.com/jwjp/sheetviewer/releases), or open `docs/index.html` or the [online viewer](https://jwjp.github.io/sheetviewer/) in a browser. Choose a file or drag it onto the window. The installed app works offline and requires WebView2, which is usually present on Windows 10/11. The installer can prompt for WebView2 if it is missing.

The Windows installer registers Sheetview as an **Open with** option for `.csv`, `.tsv`, `.xlsx`, `.xls`, `.xlsm`, `.xlsb`, `.ods`, and `.cell`. To open a document by double-clicking it, right-click the file, choose **Open with → Choose another app → Sheetview**, and select **Always** if you want Sheetview to be the default for that extension. Installation keeps the existing default app. Opening a file this way starts a new Sheetview window.

| Format | Support |
| --- | --- |
| `.csv`, `.tsv`, `.txt` | UTF-8, UTF-16, and Korean EUC-KR/CP949-family encodings |
| `.xlsx`, `.xls`, `.xlsm`, `.xlsb`, `.ods` | Cell values and formulas |
| HanCell `.cell` | Cell values, formulas, solid fills, embedded images, and text in drawing objects; layout and formatting are simplified |

If a `.cell` file does not open, use **File → Save As → Excel Workbook (.xlsx)** or CSV in HanCell, then open the converted file. [Hancom's HanCell help](https://help.hancom.com/hoffice/webhelp/9.0/en_us/hcell/file/save_as/save_as.htm) describes these export options. HanCell-specific typography and drawing placement are not reproduced exactly.

We audited 95 valid `.cell` documents in a HanCell 2016 folder. Every document's sheets opened, including templates without cell values. Pixel art made with cell fills is also visible. One hidden temporary file in the folder was excluded because it was not a workbook. This audit does not guarantee identical results for every HanCell version. None of the user-provided documents are included in the repository or app.

## Features

- Switch sheets, select cells, and inspect formulas
- Drag a column or row header divider to resize it, or double-click the divider to fit its contents
- Click or drag across column and row headers to select their data, or press Ctrl+A to select the sheet's data range
- Drag across cells or use Shift+click / Shift+arrow keys to select a range; press Ctrl+C to copy displayed values as a table into Excel or another spreadsheet
- View embedded images and drawing text for HanCell, XLSX, and XLSM documents, both in a list and approximately on the grid. Drawing text keeps a stored size, bold, and color. A chart shows its saved preview image when the file has one, and otherwise draws a bar, line, or pie chart from cached values, including cached axis titles
- Show XLSX/XLSM cell formatting: number formats, rich text, fonts, colors, patterned and gradient fills, borders, alignment, merged cells, row/column sizes, common conditional formatting, and formula rules the viewer can read; show solid fills in HanCell files
- Search every sheet and move between matches, opening a result on another sheet. Match case, whole cell, or the current sheet only
- Export the displayed values of the current sheet as CSV, or print the used range in pages
- Filter rows in this view without changing the file
- Remember the last sheet, zoom, and view filter for recent files on this device. The Windows app reopens a file it recorded. The browser asks you to choose the file again
- Show the count, sum, and average of a selected range
- Keep frozen panes visible while scrolling, or freeze the rows above and columns to the left of the selected cell
- Go to a cell, range, sheet, or defined name, and zoom the sheet from 50% to 200%
- Jump along filled cells with Ctrl+arrow, and move to the first or last used cell with Ctrl+Home and Ctrl+End
- Open web and email links, follow links to other cells, and read cell notes and comment threads
- Say when a sheet contains a pivot table, and keep its saved values on the grid
- Scroll large sheets with virtualized rows and columns
- Keep rows and columns hidden in the file off the grid, and show them again without changing the file
- Mark hidden and very hidden sheets on their tabs, and show a cell's data-validation rule when that cell is selected
- Expand and collapse row and column groups without changing the file
- Name the kept values when a filter is hiding rows, and show those rows again without changing the file
- Show stored formulas on the grid for the current sheet without changing the file
- Calculate stored formulas for this session without changing the file. Saved values stay on screen until Calculate is turned on, and that choice is not remembered
- Detect common CSV delimiters and Korean text encodings
- Use the web version without installing anything, or use the Windows app offline
- Open a supported file from Windows Explorer with Sheetview
- Download verified app updates automatically and install them from the app

Files are limited to 30 MB. Workbooks display up to the first 100,000 rows and 1,024 columns. CSV, TSV, and TXT files display up to the first 1,000,000 rows and 1,024 columns. The grid shows the values saved in the file until Calculate is turned on. Calculate recomputes stored formulas for the current session from the saved inputs. It does not change the file or those saved values, and the next time the file opens the saved values are shown again. A formula the viewer cannot calculate keeps its saved value, and the app says so. While Calculate is on and Formulas is off, the grid, find, copy, export, and the view filter use the calculated text, and selection statistics use the calculated numbers. Formulas shows the stored formula text on the current sheet for this session and does not change the file. Find and copy then use that formula text, while selection statistics still use the saved numbers. Find searches every sheet, starting on the current one, unless Find options limits it to this sheet, a whole cell, or the same case. It opens a match on another sheet without changing the file. Rows and columns hidden in the file stay off the grid. Collapsed row and column groups stay collapsed, and expanding a group leaves rows and columns that were hidden on their own still hidden. If a filter is hiding rows, the sheet says how many and names the kept values, such as Name is Keep. A long list shows the first values and how many more. Show hidden brings every concealed row and column back for the current session and does not change the file. Selection statistics and copied values still include those cells. Frozen panes saved in XLSX, XLSM, XLS, ODS, and HanCell files stay fixed while scrolling, and Freeze pins panes for the current session without changing the file. Up to 80 rows and 40 columns stay frozen. Zoom only changes the current view. Links open in a browser when they are http, https, or mailto addresses; other links, including links to local files, stay closed. Cell notes and threaded comments are shown as stored in the file. Replies stay in order, and a resolved thread is marked. The file is not changed. Charts show a saved preview image when the file contains one. Otherwise a bar, line, or pie chart is drawn from cached series values, and a bar or line chart shows a cached axis title when the file stores one; 3D and doughnut charts are drawn flat. Other chart types, and charts without those cached values, stay a labeled box. Chart formulas are not calculated. A sheet with a pivot table names the pivot, its range, and its source. The grid keeps the saved pivot values. The pivot is not rebuilt and the file is not changed. Formula conditional formatting is applied when the formula is a comparison, `AND`, `OR`, `NOT`, `ISBLANK`, `LEN`, `EXACT`, or arithmetic the viewer can read. Relative references move with the formatted cell, and absolute references stay fixed. Other formulas, textless shapes, a full Excel page layout, and exact Excel rendering are not supported. Print view prints the visible used range in pages of 32 rows and 8 columns, up to 40 pages, and says when later pages are left out. Export CSV writes the displayed values of visible cells in pieces and does not write formatting. The Windows app stops an export at 512 MB. Pattern fills and conditional icon sets are approximations. Formatting in XLS, XLSB, ODS, and HanCell files depends on what the bundled parser exposes; HanCell layout remains simplified. XLS and XLSB keep notes and hidden columns that the parser stores. Hidden rows in XLS, and hidden rows, hidden columns, and frozen panes in ODS, are read from the file when the parser leaves them out. A view filter hides rows that do not contain the typed text for this session and does not change the file. Recent files on this device remember the last sheet, zoom, and that filter. The Windows app stores only the path of a file it opened and reads that path again from the recent list. The browser stores the same view as a hint and asks you to choose the file again. Macros are never executed.

Copying is limited to 500,000 cells at a time because clipboard text must be assembled synchronously; larger ranges could freeze the app or use excessive memory. Selection itself is not limited to 500,000 cells. Copy smaller ranges in multiple passes when needed. Clipboard output contains displayed values and positions, not cell formatting.

## Run locally

The web version needs no build or dependency installation. Open `docs/index.html` directly, or start a local server:

```sh
python -m http.server 8000 --directory docs
```

Then visit `http://localhost:8000`.

## Build the Windows app

The build machine needs Node.js and the [Rust MSVC toolchain, Microsoft C++ Build Tools, and WebView2](https://tauri.app/start/prerequisites/). Run these commands from the repository root:

```sh
npm ci
npm run desktop:build
```

The Windows installer (`-setup.exe`) is written to `src-tauri/target/release/bundle/nsis/`. This local build does not create update signatures; use the release script below for a signed update. The app embeds the same `docs` files as the web version. To regenerate the icons, install Pillow and run `python scripts/generate_icons.py`.

The NSIS installer uses a template based on Tauri CLI 2.13.1 at `src-tauri/windows/installer.nsi`. It keeps the original uninstall registry identity while using the English display name. Review this template when upgrading the Tauri CLI. Dependabot may open npm and Cargo updates; those pull requests stay for review, especially when the Tauri CLI changes.

The installed app checks GitHub Releases when it starts. If a newer version exists, it downloads and verifies the update, then offers an **Install update** button. You can also select **Check for updates** in the app. The first updater-enabled release must be installed manually by users of version 0.1.3 or earlier.

## Publish a Windows update

Tauri update signatures are separate from Windows code signing. The updater public key is committed in `src-tauri/tauri.conf.json`. The matching private key is stored as the `TAURI_SIGNING_PRIVATE_KEY` secret in the GitHub Actions `release` environment, with a separate secure backup. Keep using this key for later releases; losing it prevents existing installations from accepting new updates. Never commit the private key.

To prepare a release, update the version in `package.json`, `src-tauri/Cargo.toml`, and `src-tauri/tauri.conf.json`, then commit and push to `main`. In GitHub Actions, run **Windows release** on `main`. Leave **Publish** off for a signed test build, or turn it on to publish the installer, `.sig`, `latest.json`, and SHA-256 checksum as the latest GitHub release. The app reads `latest.json` from that release. The signing key is only provided to the Windows release job; it is not needed on a maintainer's PC.

For a local release build with a temporary copy of the existing key, run `./scripts/build-release.ps1 -SigningKeyPath <path>`. The script checks the key fingerprint before signing and writes the release assets to `.release/v<version>/`. Do not generate a replacement key for this purpose.

Authenticode signing is separate from the updater signature. Store the PFX as base64 in the `WINDOWS_CERTIFICATE` secret and its password in `WINDOWS_CERTIFICATE_PASSWORD` on the GitHub Actions `release` environment. The release script imports that certificate, signs the installer, and removes the certificate from the build machine. When those secrets are absent, the installer stays unsigned and Windows SmartScreen may show a warning. Check the publisher and file hash on GitHub Releases before installing.

## Web deployment

GitHub Pages serves the `docs` directory from `main`. Pushing changes to `docs` publishes a new web version.

## Development

The interface uses static HTML, CSS, and JavaScript with a Tauri 2 desktop shell. `docs/index.html` defines the page, `docs/style.css` styles it, and `docs/app.js` handles file parsing and grid rendering. Shared address, copy, outline, filter, and pivot helpers live in `docs/sheet-logic.js`. Windows app settings are in `src-tauri/tauri.conf.json`. Check both the web and installed app after changing the interface.

Write code comments and primary documentation in English. Keep Korean translations in the corresponding `.ko.md` files.

Run `npm test` before submitting a change. The tests build small spreadsheet packages and check formatting, formula conditional rules, drawings, filters, frozen panes, validation, and sheet visibility. They also check the shared address, copy, outline, filter, and pivot helpers, plus search indexing, print pages, the view filter, and XLS, XLSB, and ODS hints. `npm run test:browser` opens a workbook, searches it, freezes a cell, and filters rows. To audit a directory of HanCell files, run `node scripts/audit-cell.mjs "path/to/folder"`. The report includes document, sheet, and formula counts and open errors without printing cell values.

Spreadsheet parsing uses [SheetJS Community Edition 0.20.3](https://docs.sheetjs.com/docs/miscellany/formats/). Its browser bundle is included at `docs/vendor/xlsx.full.min.js`, with the Apache-2.0 license at `docs/vendor/LICENSE.sheetjs.txt`.

See the [changelog](CHANGELOG.md) for release notes.

## Contributing

For reproducible bugs, attach a sample with sensitive information removed. HanCell compatibility issues are easier to investigate when the sample and expected cell values are available. Pull requests are welcome.

## License

Sheetview is released under the [MIT license](LICENSE). The bundled SheetJS code is licensed under Apache-2.0.
