# Sheetview

**English** | [한국어](README.ko.md)

Sheetview is an open-source, read-only viewer for CSV, Excel, and HanCell spreadsheets. Use it in a browser or as an installable Windows app. Files are processed on your device and are never uploaded to a server.

The app opens in Korean and can switch to English. That choice stays on this device. This README also has a [Korean translation](README.ko.md).

## Use Sheetview

Download the Windows installer from [GitHub Releases](https://github.com/jwjp/sheetviewer/releases), or open `docs/index.html` or the [online viewer](https://jiwon.io/sheetviewer/) in a browser. Choose a file or drag it onto the window. The installed app works offline and requires WebView2, which is usually present on Windows 10/11. The installer can prompt for WebView2 if it is missing.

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
- View embedded images, shapes, drawing text, and charts of the workbook formats, both in a list and approximately on the grid. Shapes include all preset shapes of Office, freeforms, arrowheads, gradients, and shapes with depth. Drawing text keeps a stored size, bold, and color. A chart shows its saved preview image when the file has one, and otherwise is drawn from its values as a bar, line, area, pie, scatter, bubble, or radar chart, with a second axis where it has one
- Show XLSX, XLSM, and XLSB cell formatting: number formats, rich text, fonts, colors, patterned and gradient fills, borders, alignment, merged cells, row/column sizes, conditional formatting, and table styles, and sparklines; show fonts, colors, fills, borders, alignment, and conditional formatting in XLS and ODS files, and solid fills in HanCell files
- Search every sheet and move between matches, opening a result on another sheet. Match case, whole cell, or the current sheet only
- Export the displayed values of the current sheet as CSV, or print the used range in pages
- Filter rows in this view without changing the file
- Remember the last sheet, zoom, and view filter for recent files on this device. The Windows app reopens a file it recorded. The browser asks you to choose the file again
- Show the count, sum, and average of a selected range, including numbers in CSV files, with the minimum and maximum in its tooltip
- Keep frozen panes visible while scrolling, or freeze the rows above and columns to the left of the selected cell
- Go to a cell, range, sheet, or defined name, and zoom the sheet from 50% to 200%
- Jump along filled cells with Ctrl+arrow, move to the first or last used cell with Ctrl+Home and Ctrl+End, and move by a screen with Page Up and Page Down
- Open web and email links, follow links to other cells, and read cell notes and comment threads
- Say when a sheet contains a pivot table, and keep its saved values on the grid
- Scroll large sheets with virtualized rows and columns
- Keep rows and columns hidden in the file off the grid, and show them again without changing the file
- Mark hidden and very hidden sheets on their tabs, and show a cell's data-validation rule when that cell is selected
- Expand and collapse row and column groups without changing the file
- Name the kept values when a filter is hiding rows, and show those rows again without changing the file
- Show stored formulas on the grid for the current sheet without changing the file
- Calculate stored formulas for this session without changing the file. Saved values stay on screen until Calculate is turned on, and that choice is not remembered
- Detect common CSV delimiters and Korean text encodings, or choose them by hand
- Read a file again after it has changed on disk, with F5 in the Windows app
- Use the web version without installing anything, also offline after the first visit, or use the Windows app
- Open a supported file from Windows Explorer with Sheetview
- Download verified app updates automatically and install them from the app

## Limits and behavior

**Size**

- Files up to 30 MB. Workbooks show the first 100,000 rows and 1,024 columns. CSV, TSV, and TXT files show the first 1,000,000 rows and 1,024 columns.
- Copy takes up to 500,000 cells at a time, because the clipboard text is built in one step. Selecting more is fine. Copied text holds displayed values, not formatting.
- Export CSV writes the displayed values of visible cells without formatting. The Windows app stops at 512 MB, and replaces an existing file only when the export is complete.
- Print covers the visible used range in pages of 32 rows and 8 columns, up to 40 pages, and says when later pages are left out.

**Formulas**

- The grid shows the values saved in the file until Calculate is turned on. Calculate works from the saved inputs for the current session only, and turning it on again after reopening the file is up to you.
- A formula the viewer cannot calculate keeps its saved value, and the app says so. This includes circular references, links to other files, volatile functions such as `RAND`, and results that depend on regional settings. `SUBTOTAL` keeps its saved value when the file does not say whether a filter hid the rows.
- While Calculate is on and Formulas is off, the grid, find, copy, export, the row filter, and selection statistics use the calculated results. While Formulas is on, statistics use the saved numbers.

**Hidden rows, filters, and panes**

- Rows and columns hidden in the file, and collapsed groups, stay off the grid until you show them. Copy and statistics still include them.
- The row filter hides rows that do not contain the typed text in this view only.
- Up to 80 rows and 40 columns stay frozen.

**Formatting, charts, and links**

- Charts use the saved preview image, or a flat drawing of their values. Trend lines, error bars, and data labels are left out. Surface charts and charts without values are a labeled box.
- Formula rules in conditional formatting use the same functions as Calculate. A rule that cannot be calculated changes nothing. Pattern fills and icon sets are approximations.
- XLS (Excel 97 and later) and ODS files show their formatting, pictures, text boxes, and charts, but not the number format that a conditional format adds.
- Shapes with depth are drawn in perspective with light on them, but the exact shades differ from those of Excel. Bent WordArt uses the fonts of this computer. XLS files that LibreOffice made from newer shapes may have lost their arcs; those shapes become a rectangle when they have text and are left out otherwise. Formatting in HanCell files depends on what the bundled parser exposes.
- Only http, https, and mailto links open. Macros never run. Files that need a password open with it, except files with rights management. HanCell files open when they are protected in the way of Office; the protection of HanCell itself is not published and not supported. The password stays in memory only.

**CSV files**

- The encoding and delimiter are detected, and can be chosen by hand when the guess is wrong. A first line such as `sep=;` is read as a setting.
- Values stay as text exactly as stored. Statistics read plain numbers such as `1,234.5`.

**Recent files**

- The last sheet, zoom, and row filter of the eight most recent files are kept on this device, and Clear list removes them. The Windows app stores the paths of files it opened and reads only those paths again. The browser asks you to choose the file again.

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

The installed app checks GitHub Releases when it starts. If a newer version exists, it downloads and verifies the update, then offers an **Install update** button. You can also select **Check for updates** in the app. The files of every window are opened again afterwards. The first updater-enabled release must be installed manually by users of version 0.1.3 or earlier.

## Publish a Windows update

Tauri update signatures are separate from Windows code signing. The updater public key is committed in `src-tauri/tauri.conf.json`. The matching private key is stored as the `TAURI_SIGNING_PRIVATE_KEY` secret in the GitHub Actions `release` environment, with a separate secure backup. Keep using this key for later releases; losing it prevents existing installations from accepting new updates. Never commit the private key.

To prepare a release, update the version in `package.json`, `src-tauri/Cargo.toml`, and `src-tauri/tauri.conf.json`, then commit and push to `main`. In GitHub Actions, run **Windows release** on `main`. Leave **Publish** off for a signed test build, or turn it on to publish the installer, `.sig`, `latest.json`, and SHA-256 checksum as the latest GitHub release. The app reads `latest.json` from that release. The signing key is only provided to the Windows release job; it is not needed on a maintainer's PC.

For a local release build with a temporary copy of the existing key, run `./scripts/build-release.ps1 -SigningKeyPath <path>`. The script checks the key fingerprint before signing and writes the release assets to `.release/v<version>/`. Do not generate a replacement key for this purpose.

Authenticode signing is separate from the updater signature. Store the PFX as base64 in the `WINDOWS_CERTIFICATE` secret and its password in `WINDOWS_CERTIFICATE_PASSWORD` on the GitHub Actions `release` environment. The release script imports that certificate, signs the installer, and removes the certificate from the build machine. When those secrets are absent, the installer stays unsigned and Windows SmartScreen may show a warning. Check the publisher and file hash on GitHub Releases before installing.

## Web deployment

The web version adds a page for every format in English and Korean, a sitemap, and offline use. Its texts are in `site/pages.mjs`, and `npm run site` builds it from `docs/` and `site/` into `dist/`. A push to `main` runs the tests and deploys it to GitHub Pages.

## Development

The interface uses static HTML, CSS, and JavaScript with a Tauri 2 desktop shell. `docs/index.html` defines the page, `docs/style.css` styles it, and `docs/app.js` handles file parsing and grid rendering. Shared address, copy, outline, filter, and pivot helpers live in `docs/sheet-logic.js`. `docs/formula-parser.js` reads formulas, `docs/formula-calc.js` evaluates them, and `docs/formula-functions.js` holds the worksheet functions. `docs/xls-objects.js`, `docs/xls-rules.js`, `docs/xlsb-parts.js`, and `docs/ods-parts.js` read the formatting and drawings of the older and binary formats, `docs/ods-cells.js` and `docs/xls-cells.js` read the plain cells of large ODS and XLS files, `docs/mend-file.js` helps with files that SheetJS refuses for no good reason, `docs/cell-pack.js` hands cells from the worker to the page, `docs/cell-rules.js` applies conditional formats, `docs/table-styles.js` holds the looks of tables, `docs/shape-view.js` draws shapes with the forms in `docs/shape-presets.js` (built by `scripts/build-shape-presets.mjs`), `docs/shape-effects.js` adds their fills and shadows, `docs/shape-depth.js` their depth, light, and rounded edges, `docs/word-art.js` bends words, and `docs/chart-view.js` draws charts and sparklines. `unlock/` opens files with a password and `metafile/` draws WMF and EMF pictures; run `npm run vendor` after changing them, which rebuilds `docs/vendor/unlock.js` and `docs/vendor/metafile.js`. Windows app settings are in `src-tauri/tauri.conf.json`. Check both the web and installed app after changing the interface.

Write code comments and primary documentation in English. Keep Korean translations in the corresponding `.ko.md` files.

Run `npm test` before submitting a change. The tests build small spreadsheet packages and check formatting, formula conditional rules, drawings, filters, frozen panes, validation, and sheet visibility. They also check the shared address, copy, outline, filter, and pivot helpers, plus search indexing, print pages, the view filter, and XLS, XLSB, and ODS hints. `npm run test:browser` drives the page in Chromium, including a million-row file. It needs `npx playwright install chromium` once. To audit a directory of HanCell files, run `node scripts/audit-cell.mjs "path/to/folder"`. The report includes document, sheet, and formula counts and open errors without printing cell values.

Spreadsheet parsing uses [SheetJS Community Edition 0.20.3](https://docs.sheetjs.com/docs/miscellany/formats/). Its browser bundle is included at `docs/vendor/xlsx.full.min.js`, with the Apache-2.0 license at `docs/vendor/LICENSE.sheetjs.txt`.

See the [changelog](CHANGELOG.md) for release notes.

## Contributing

For reproducible bugs, attach a sample with sensitive information removed. HanCell compatibility issues are easier to investigate when the sample and expected cell values are available. Pull requests are welcome.

## License

Sheetview is released under the [MIT license](LICENSE). The bundled SheetJS code is licensed under Apache-2.0. The libraries in `docs/vendor/unlock.js` are under MIT, with their texts in `docs/vendor/LICENSE.unlock.txt`. The shape definitions in `docs/shape-presets.js` come from the ECMA-376 standard, in the copy that Apache POI distributes under Apache-2.0.
