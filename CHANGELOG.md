# Changelog

**English** | [한국어](CHANGELOG.ko.md)

## Unreleased

## 0.1.40 — Real depth, more XLS shapes, and files that did not open

- Draw shapes with depth in perspective: what is far away is smaller, every side has its own light, and the text lies on the front. Rounded edges follow their form and material, and light rigs, contours, and the angle of the camera count.
- Draw XLS shapes whose form is written as formulas, with their arcs, adjustments, and the place of their text. They were rectangles or missing.
- Show the soft edges, rounded edges, and depth of shapes in XLS files that Excel 2007 or later saved. Excel keeps them next to the older form.
- Open files that were refused or never finished loading: XLSX files with empty parts of unknown length, ODS files without styles, XLSB files with records of other programs, and XLS files with unusual themes or formulas.
- Open ODS files with the Blowfish protection of OpenOffice before 3.4, and Office files protected with DES, Triple DES, RC2, or MD5, when you know the password.
- Stop reading a file on the page itself after the background worker has run out of memory with it.
- Place the points of sparklines by their dates when the file asks for it, in XLSX, XLSM, and XLSB files, and read the limits of XLSB sparklines that ONLYOFFICE wrote.

## 0.1.39 — Files stay open through an update

- Open the files of every window again after an update. This works for updates installed from this version on.
- List files that were dropped on the Windows app in the recent files, and let **F5** read them again.
- Keep the list of recent files whole when several windows open at once.

## 0.1.38 — Shape effects, WordArt, and faster XLS files

- Draw shadows, glows, soft edges, reflections, bevels, and shapes with depth in XLSX, XLSM, and XLSB files. XLS and ODS files show the effects that they can hold.
- Fill shapes with their pattern, hatch, or picture instead of one color.
- Draw bent WordArt in its form.
- Show sparklines in XLSB files.
- Open large XLS and ODS files faster. An XLS file with 720,000 cells took about 4 seconds and now takes about 1.4, and an ODS file took about 2.9 and now takes about 1.9.
- Show the text of shapes in its real size, and let shapes and their text grow with the zoom.
- Keep shapes that are placed apart from the cells in their place. They all lay on the first cell.
- Draw the exact form of ODS shapes that also keep a simpler one, center their text, and stop hiding cells behind pictures with clear parts.
- Show an empty sheet for a tab without cells, such as a macro module. The page kept the sheet before it.
- Center the text of flat shapes, and read XLS freeforms that other programs saved.

## 0.1.37 — All shapes, exact table colors, and faster ODS files

- Draw all 187 preset shapes of Office with their adjusted proportions, freeforms, arrowheads, and gradients in XLSX, XLSM, XLSB, XLS, and ODS files. Put the text of a shape where the shape leaves room for it.
- Show turned shapes of ODS files in their place.
- Take the built-in table styles from the standard instead of approximating them, and make colors lighter and darker exactly as Excel does. Show table styles in XLSB files too, and count only visible rows for the stripes.
- Draw sparklines with the colors of their high, low, first, last, and negative points, shared limits, line weight, and right-to-left order.
- Open large ODS files much faster. A file with 720,000 cells took about 13 seconds and now takes about 3. XLS files of that size open in about 4.5 seconds instead of 7.
- Stop showing shapes twice that a file also keeps in a simpler form for older programs.

## 0.1.36 — Shapes, table styles, sparklines, and faster opening

- Draw rectangles, ellipses, lines, arrows, and other common shapes of XLSX, XLSM, XLS, and ODS files with their fill, line, and rotation, and put the text of a shape on it.
- Show the style of Excel tables, built in or made in the workbook, in XLSX and XLSM files.
- Draw sparklines, the small charts inside cells, in XLSX and XLSM files.
- Open large XLSX files much faster. A file with 720,000 cells took 18.5 seconds and now takes about 4.
- Show the formatting and drawings of files saved as "Strict Open XML Spreadsheet".
- Let text that ends with a line break run over the empty cells next to it too.

## 0.1.35 — Pictures, charts, and conditional formats in every format

- Show the pictures, text boxes, and charts of XLS and ODS files, also WMF and EMF pictures, cropped pictures, and pictures in groups.
- Apply the conditional formats of XLS, XLSB, and ODS files.
- Show fonts, colors, fills, borders, alignment, and column widths of XLSB files.
- Draw area, scatter, bubble, radar, and doughnut charts, and charts with a second axis. Colors come from the file, and up to 1,000 points of 30 series are drawn.
- Read formulas in conditional formats with the same engine as Calculate, so that rules with functions such as `COUNTIF` or `WEEKDAY` apply too.
- Place grouped and cropped pictures of XLSX files correctly, and keep the lines of a text box apart.
- Open HanCell files that are protected with a password in the way of Office. Say so when a HanCell file uses another kind of protection.

## 0.1.34 — Formatting of XLS and ODS files

- Show fonts, colors, fills, borders, alignment, and rotation of XLS and ODS files, and the column widths and row heights of ODS files. XLS colors are the exact ones Excel stored, not the nearest of the old palette.
- Fix hidden rows, hidden columns, and frozen panes of ODS files. They were read only when the page was opened from disk, so the Windows app and the website showed every row.
- Let long text run over the empty cells next to it, as in Excel, and keep text in low rows from being cut off.
- Web version: use the viewer without a connection after the first visit, install it like an app, and find a page for each format in English and Korean. The first page follows the language of the browser.

## 0.1.33 — A new formula engine and files with a password

- Replace the formula engine. In 0.1.32 and earlier, Calculate could show wrong results: an empty cell was not equal to `""`, `"a"="A"` was `FALSE`, `SUMPRODUCT((A1:A3>1)*A1:A3)` gave 0, defined names gave `#NAME?`, a missing sheet counted as 0, `EDATE` ran past the end of a month, and `ROUND(1.005,2)` gave 1. If you relied on calculated values, open the file again with this version. The saved values were never affected.
- Follow defined names, table columns, ranges across sheets, and array formulas. Calculate `SUBTOTAL`, `AGGREGATE`, `OFFSET`, `INDIRECT`, `FILTER`, `SORT`, `UNIQUE`, `NETWORKDAYS`, and other functions, about 200 in all. A formula that cannot be calculated with certainty keeps its saved value.
- Open XLSX, XLSM, XLSB, XLS, and ODS files that need a password. The password is checked on this device and is not stored.
- Open files that Excel encrypts without asking for a password.
- Hide the rows that a filter hides in ODS files.

## 0.1.32 — Correct calculation and reliable large files

- Fix Calculate. `SUM(A2:A100)` no longer picks up A1 when the data ends before row 100, functions can read cells that are formulas themselves, error cells are no longer added as numbers, long chains are followed to the end, and very small results are not shown as 0.
- Calculate `MAX`, `MIN`, `COUNTA`, `MATCH`, `XLOOKUP`, `SUMIFS`, `COUNTIFS`, `MEDIAN`, `RANK`, `SUBSTITUTE`, `TEXTJOIN`, and about 30 other functions that used to keep their saved values. Calculation runs in short steps, so the window keeps responding, and pressing the button again stops it.
- Reach every row of a tall file. A CSV file with a million rows used to stop near row 987,000, or half of that at 200% zoom.
- Keep the scroll area in step with the row filter, and show how many rows it leaves.
- Go to the first match when Enter is pressed right after typing, and ignore the results of an earlier search.
- Keep the file chosen last when an earlier one finishes loading after it, and keep your place when formatting arrives.
- Choose the encoding and delimiter of a CSV file, read UTF-16 without a byte order mark and `sep=` lines, and show the sum and average of CSV numbers.
- Open the sheet that was active when the file was saved, and skip a hidden first sheet.
- Move by a screen with Page Up and Page Down, switch sheets with Ctrl+Page Up and Ctrl+Page Down, open with Ctrl+O, and print pages with Ctrl+P.
- Say when a file is password protected, show filter and validation descriptions in Korean, and wrap the toolbar in a narrow window.
- Windows app: restore the view of recent files and list each file once, read a changed file again with F5, clear the recent list, show the file name in the title bar, and keep an existing file when an export does not finish.

## 0.1.31 — Calculated formulas and a Korean interface

- Add Calculate. It recomputes stored formulas for this session from the saved inputs and does not change the file. The grid starts with the saved values, and that choice is not remembered.
- A formula the viewer cannot calculate, including a circular reference, keeps its saved value. The app says when some formulas still show saved values.
- While Calculate is on and Formulas is off, the grid, find, copy, export, view filter, and selection statistics use the calculated results.
- Open the interface in Korean, and switch to English from the top bar. The choice stays on this device.

## 0.1.30 — Faster open and fuller sheets

- Show the sheet before its search index is built, then index that sheet when you search.
- Draw a bar, line, or pie chart from cached series values when a chart has no preview image, and show cached axis titles on bar and line charts. The workbook is not recalculated.
- Keep size, bold, and color on drawing text when the file stores them.
- Read hidden rows, hidden columns, notes, and frozen panes from XLS, XLSB, and ODS when the file stores them.
- Read CSV, TSV, and TXT files past 100,000 rows, up to the first 1,000,000 rows. The rows are parsed without building a workbook cell for each value. Excel files still show the first 100,000 rows.
- Export CSV in pieces. The Windows app stops an export at 512 MB.
- Print the visible used range in pages of 32 rows and 8 columns, up to 40 pages.
- Filter rows in this view without changing the file.
- Remember the last sheet, zoom, and view filter for recent files on this device. The Windows app reopens a file it recorded. The browser asks you to choose the file again.

## 0.1.29 — Clearer sheets

- Keep column formatting past column 200, and apply conditional formatting formulas the viewer can read.
- Show XLSX and XLSM pictures, drawing text, and chart preview images on the grid as well as in the object list.
- Parse workbooks off the UI thread when the browser allows it, index sheet text for search, and reuse visible rows while scrolling.
- Add match case, whole cell, and current-sheet find options. Keep a sheet's truncation notice on screen.
- Mark hidden and very hidden sheets, and show the selected cell's data-validation rule.
- Export the displayed values of the current sheet as CSV, and print the current view.
- Sign the Windows installer when `WINDOWS_CERTIFICATE` and `WINDOWS_CERTIFICATE_PASSWORD` are configured. Unsigned builds stay available.

## 0.1.28 — Pivot notice

- Say when the current sheet has a pivot table, including its name, range, and source.
- Keep the saved pivot values on the grid. The pivot is not rebuilt and the file is not changed.

## 0.1.27 — Comment threads

- Show a cell's comment thread, including replies, without changing the file.
- Keep a legacy note when the cell has no thread. A thread replaces the duplicate compatibility note.
- Mark a resolved thread. The comment can still be opened when its row is hidden.

## 0.1.26 — Filter conditions

- Name the filter condition, such as Name is Keep, when a filter is hiding rows.
- A long value list shows the first values and how many more.

## 0.1.25 — Filter notice

- Say when a filter is hiding rows on the current sheet.
- Show hidden still reveals them for this session and does not change the file.
- Going to a filtered cell explains that a filter is hiding it.

## 0.1.24 — Outline groups

- Expand or collapse row and column groups for this session. The file is not changed.
- Expanding a group leaves rows and columns that were hidden on their own still hidden. Show hidden still reveals both.
- Level buttons collapse every group at that level and deeper.

## 0.1.23 — Workbook search

- Find text on every sheet, starting from the current sheet.
- Keep the current sheet while typing. Next, Enter, or F3 opens a match on another sheet and shows its location, such as Sheet!A1.
- Sheets in formula view match formula text. Other sheets match saved values.

## 0.1.22 — Formula view

- Show stored formulas on the grid for the current sheet. The file is not changed or recalculated.
- Find and copy follow the formula text while that view is on. Selection statistics keep using saved numbers.
- Turn the view on or off with the Formulas button or Ctrl+`.

## 0.1.21 — Edge navigation

- Jump along filled cells with Ctrl+arrow. Concealed rows and columns are skipped.
- Move to the first cell with Ctrl+Home and the last used cell with Ctrl+End.
- Home moves to the first visible column of the current row.

## 0.1.20 — Hidden rows and columns

- Keep rows and columns marked hidden in the file off the grid.
- Show them again for the current session without changing the file.
- Mark the boundary beside a concealed row or column.

## 0.1.19 — Column virtualization

- Render only the columns near the viewport, so wide sheets scroll smoothly.
- Show the first 1,024 columns instead of 200.

## 0.1.18 — Go to, zoom, links, and notes

- Go to a cell, range, another sheet, or a defined name with Ctrl+G.
- Zoom the sheet from 50% to 200% without changing the file.
- Open web and email links, and follow links that point at another cell.
- Show notes stored on cells.

## 0.1.17 — Selection statistics and frozen panes

- Show the count, sum, and average of a multi-cell selection in the sheet footer.
- Keep frozen panes from XLSX, XLSM, and HanCell files visible while scrolling.
- Freeze or unfreeze rows and columns from the toolbar without changing the file.

## 0.1.16 — Sheet search shortcuts

- Send Ctrl+F to Find in sheet instead of the WebView find bar.
- Use F3 and Shift+F3 to move to the next and previous sheet search results, while keeping Enter and Shift+Enter in the search field.

## 0.1.15 — Security updates

- Update the in-app updater and network libraries to versions with security fixes.

## 0.1.14 — Spreadsheet formatting

- Display common XLSX/XLSM cell formatting when a file opens, including rich text, fills, borders, alignment, merged cells, row and column sizes, and conditional formatting.
- Preserve formatting when selecting cells and switching sheets; clear it when another file opens.

## 0.1.13 — Installed app publisher

- Show Sheetview instead of github as the publisher in Windows Installed apps.

## 0.1.12 — Column header selection after resizing

- Keep the resize handle at its intended width when a column is resized or fitted to its contents.
- Restore normal column selection across the header after resizing.

## 0.1.11 — Header resize fix

- Release header resizing after double-clicking a divider to fit its contents.
- Recover if the pointer release event is missed, so normal grid interaction resumes.

## 0.1.10 — Header range selection

- Drag across column headers to select all data in those columns.
- Drag across row numbers to select all data in those rows.
- Keep header divider dragging for resizing separate from range selection.

## 0.1.9 — Row sizing and whole-data selection

- Keep cell selections when the horizontal scrollbar is clicked.
- Select column or row data from its header; Ctrl+A selects the sheet's data range.
- Resize individual rows by dragging their number dividers, or double-click to fit wrapped content.
- Explain the 500,000-cell copy limit in the app and documentation.

## 0.1.8 — Grid resizing and range copy

- Resize individual columns by dragging header dividers, or double-click to fit their contents.
- Select rectangular cell ranges with the mouse or Shift+arrow keys and copy displayed values as tab-separated rows.
- Preserve blank cells, tabs, quotes, and line breaks when copying a range.

## 0.1.7 — English Windows app identity

- Use "Sheetview" for the executable, installer, and shortcut display names.
- Preserve the existing NSIS registry identity so earlier installations can still update.
- Migrate earlier Start menu and desktop shortcuts to the English name.

## 0.1.6 — English Windows app choice

- Show "Sheetview" in the Windows **Open with** and installed apps lists while preserving the existing installation identity for updates.

## 0.1.5 — English interface

- Display app controls, notices, errors, update messages, and accessibility labels in English.
- Show an English window title and installer descriptions while retaining the existing Windows installation identity for updates.

## 0.1.4 — In-app updates

- Check GitHub Releases for new desktop versions at startup and on demand.
- Download and verify signed updates automatically, then offer in-app installation.
- Add a release script that prepares the NSIS installer, update signature, manifest, and checksum.

## 0.1.3 — Windows file associations

- Registered supported spreadsheet formats as Windows **Open with** options in the installer.
- Opened a file passed by Windows Explorer automatically when Sheetview starts.
- Left default app selection to the user in Windows settings.

## 0.1.2 — HanCell cell fills

- Read styled cells without values and display solid fills.
- Use a compact grid for documents built from colored cells.
- Re-audited all 95 valid documents in the HanCell 2016 folder, including styled cells.

## 0.1.1 — Broader HanCell previews

- Audited all 95 valid `.cell` documents in the HanCell 2016 folder and opened templates without cell values.
- Added a per-sheet panel for embedded images and text in drawing objects.
- Distinguished temporary files from valid workbooks.

## 0.1.0 — First Windows app

- Added an installable Windows app that works offline.
- Opened CSV, TSV, TXT, XLSX, XLS, XLSM, XLSB, ODS, and HanCell `.cell` files.
- Added file selection, drag and drop, sheet navigation, search, and formula display.
- Kept file processing on the user's device without uploading documents.

Exact HanCell formatting and layout, rendered charts, and formula recalculation are not supported. The file size limit is 30 MB. The current installer is unsigned and may trigger a Windows SmartScreen warning.
