# Changelog

## 0.59.0

### Printing and PDF

- **PDF from the command line.** `vgrid convert report.xlsx -t pdf -o report.pdf` writes the same pages as **File > Export PDF**, without opening the app. Every visible sheet goes into one document; sheets the file marks hidden and empty sheets are left out, and `--sheet NAME` prints one sheet, hidden or not. `--paper a4|letter|legal`, `--landscape` and `--scale fit-columns|actual|fit-sheet` override the page setup. A sheet with no saved setup gets page numbers and the first layout that keeps text at 8pt or larger. Notes name cells whose text is cut off; `-q` silences them. [#222](https://github.com/VisiGrid/VisiGrid/pull/222)
- **Excel page setup is read and written.** Opening an `.xlsx` brings in each sheet's print area, repeated header rows, paper size (Letter, Legal, A4), orientation, fit-to-page scaling and printed gridlines, so Export PDF and `vgrid convert -t pdf` start from what the author chose. Exporting to Excel writes them back. Settings with no equivalent (other paper sizes, custom percentages, repeated columns, several print areas) are reported as import warnings, never silently dropped. Headers and footers are not read yet. [#225](https://github.com/VisiGrid/VisiGrid/pull/225)
- **A column wider than the page wraps instead of shrinking the sheet.** At actual size, a column too wide for the page is printed as wide as the page with its text wrapped and its rows grown to fit; the other columns keep their widths. Before, the only way to print such a sheet was to shrink all of it. Sheets that already printed are unchanged. [#226](https://github.com/VisiGrid/VisiGrid/pull/226)

### Formulas

- **Criteria functions match Excel.** SUMIF, COUNTIF, AVERAGEIF, their -S forms, MINIFS and MAXIFS now tell the number 23 from the text "23" and a blank from zero. They skip numbers stored as text in a sum range, and return an error when a matched cell holds one. [#160](https://github.com/VisiGrid/VisiGrid/pull/160)
- **COUNTUNIQUEIFS.** Counts the distinct values in a range whose rows meet every criterion, with the same criteria rules as COUNTIFS. [#161](https://github.com/VisiGrid/VisiGrid/pull/161)

### Under the hood

- **GPUI 0.3.** VisiGrid now uses the standalone GPUI 0.3 from crates.io instead of a pinned Zed release. If the only window fails to open, VisiGrid logs the error and quits instead of crashing. [#227](https://github.com/VisiGrid/VisiGrid/pull/227)

## 0.58.0

- **Excel export.** Set a password when exporting a workbook to Excel, or change the password when re-exporting a protected workbook. [#207](https://github.com/VisiGrid/VisiGrid/pull/207)
- **Conditional formatting.** Move the caret and edit anywhere in a rule, including long rules. Choose bold, text color, and fill color independently and see the combined style in the preview. [#215](https://github.com/VisiGrid/VisiGrid/pull/215) · [#216](https://github.com/VisiGrid/VisiGrid/pull/216)
- **Sheet navigation.** Switching back to a sheet restores its scroll position. Quick Open can be remapped in `keybindings.json`. [#205](https://github.com/VisiGrid/VisiGrid/pull/205) · [#206](https://github.com/VisiGrid/VisiGrid/pull/206)
- **Number and Currency display.** Large values retain their magnitude when formatted with decimal places. For example, one billion with ten decimal places now displays as `1,000,000,000.0000000000`. [#219](https://github.com/VisiGrid/VisiGrid/pull/219)
- **Collaboration host.** The host can skip a workbook checksum when the server does not request one for the current edit. [#218](https://github.com/VisiGrid/VisiGrid/pull/218)

## 0.57.0

### Keyboard

- **A searchable list of keyboard shortcuts.** **Help > Keyboard Shortcuts** and the command palette's **Show Keyboard Shortcuts** now open a window listing every shortcut. Type to search by name or by key, and use the sidebar (or Tab and Shift+Tab) to narrow the list to one group such as Edit, Format or Data. Shortcuts you set in `keybindings.json` are listed first, and the link at the bottom opens that file. Before, the palette command only wrote four shortcuts into the status bar and the menu item opened the key tips instead. ([#198](https://github.com/VisiGrid/VisiGrid/issues/198))
- **Enter and Tab move within a selected range.** With several cells selected, Enter moves down through the range and Tab moves across it, wrapping at the end and keeping the range selected, as in Excel and LibreOffice. Shift+Enter and Shift+Tab go the other way. Hidden and filtered rows are skipped and a merged area is one stop. An edit is written to the active cell only; Ctrl+Enter still fills every selected cell. ([#173](https://github.com/VisiGrid/VisiGrid/issues/173))

### Grid

- **Dragging a selected row's edge resizes every selected row.** All selected rows take the dragged row's new height, and one undo restores them. Dragging an unselected row still resizes only that row. When the selection runs to the bottom of the sheet (Ctrl+A or a whole column), only the rows down to the last one with content, an existing height or on screen are changed, and the status bar says so; empty rows below keep the default height. ([#173](https://github.com/VisiGrid/VisiGrid/issues/173))

### Fixed

- **Row resizing follows the pointer when zoomed.** At 200% zoom a row edge used to move twice as far as the drag.

## 0.56.1

### Fixed

- **The Linux x86_64 app runs on glibc 2.39 and later again.** The 0.56.0 build needed glibc 2.43, so it did not start on Debian 13 and similar systems. Releases are built on Ubuntu 24.04 again, and the build now fails if the requirement rises. The `vgrid` CLI and the aarch64 builds were not affected. ([#183](https://github.com/VisiGrid/VisiGrid/issues/183))
- **Paste starts at the top-left of the selection.** Pasting into a range selected by dragging up or to the left used to start at the cell where the drag began. Paste, Paste Values, Paste Formulas and Paste Formats now all start at the selection's top-left corner, and the pasted range is selected afterwards. Table view is unchanged. ([#173](https://github.com/VisiGrid/VisiGrid/issues/173), partial fix)
- **Ctrl+Shift+Arrow extends along the row or column where the selection started.** Extending a multi-row or multi-column selection to the edge of the data used to follow the moving corner's row or column instead. ([#173](https://github.com/VisiGrid/VisiGrid/issues/173), partial fix)

### Excel files

- **Export a password-protected workbook with its password.** After opening a protected Excel file, **File > Export to Excel** asks whether to **Keep Password** or **Export Unprotected**. Keep Password is the default and writes the file encrypted with the password it was opened with (AES-256, SHA-512). The password is held in memory for that window only and is dropped when you close it, load another file, or save to `.sheet`. ([#184](https://github.com/VisiGrid/VisiGrid/issues/184))
- **Command line:** `vgrid convert` from a protected workbook to `.xlsx` now keeps the password; it used to write an unprotected copy. `--no-encrypt` writes an unprotected copy on purpose. `--encrypt` protects output from an unprotected source, taking the password from `VISIGRID_XLSX_OUTPUT_PASSWORD` or a hidden prompt. Setting that variable when converting a protected workbook changes its password. `vgrid recipe run` accepts the same flags.

Setting or changing a password from the desktop app is not supported yet; use the command line. Protected files written by this version have been checked in LibreOffice and with msoffcrypto-tool, but not yet in Microsoft Excel. If one does not open in Excel with the right password, please report it. `.sheet` files are not encrypted.

## 0.56.0

### Excel files

- **Open password-protected Excel workbooks.** Opening an encrypted `.xlsx`, `.xlsm` or `.xlsb` now asks for the password instead of failing. The file is decrypted in memory; nothing unencrypted is written to disk unless you save or export. Both encryption schemes Excel has used since 2007 are supported, and a wrong password or a damaged file gets its own message. ([#174](https://github.com/VisiGrid/VisiGrid/issues/174))
- **VisiGrid asks before writing an unencrypted copy.** Save As, export (Excel, CSV, TSV, JSON, PDF) and Print confirm first when the workbook came from a password-protected file. Move to Cloud is unavailable until you save a `.sheet` copy, and the file is left out of session restore.
- **Command line:** `vgrid` reads the password from the `VISIGRID_XLSX_PASSWORD` environment variable, or prompts for it in a terminal without echoing. There is no `--password` flag, so the password never appears in the process list or shell history. `vgrid serve` does not accept passwords.

Password-protected legacy `.xls` files are not supported; re-save them as `.xlsx`. Saving a workbook with a password is not supported yet. This has been tested most against files encrypted by current tools. If a workbook from Excel 2007 or 2010 does not open with the right password, please report it.

### Grid

- **Limited Grid (optional).** **View → Toggle Limited Grid** shows each sheet as a bounded grid instead of the endless one. A new sheet starts at 20 rows by 11 columns. **+** strips on the bottom and right edges add a row or a column; right-click a strip to add several or to **Shrink to data**. Pressing Enter or Down on a last row that has content adds the next row. Content is never hidden: a paste, fill or spill that runs past the edge grows the grid. This is a view setting only. Formulas, references and exported files are identical with it on or off, and it is off by default. Desktop only for now. ([#175](https://github.com/VisiGrid/VisiGrid/discussions/175))
- **Insert several rows or columns at once.** The row and column header menus now offer **Insert rows above… / below…** and **Insert columns left… / right…**, which ask how many. The count starts at the number of rows or columns selected, so selecting three and pressing Enter inserts three. **Ctrl+Shift+Enter** (Cmd+Shift+Enter with Mac modifiers) opens the same picker from the keyboard. The whole insert is one undo step.

## 0.55.2

### Fixed

- **Totals report formula errors instead of silently omitting failed cells.** `SUM`, `AVERAGE`, `MIN`, `MAX` and related numeric aggregates now propagate errors from referenced cells, including named ranges, other sheets and spilled values. `COUNT` continues to ignore errors in ranges.
- **`MROUND` is supported.** Formulas such as `=MROUND(tons_over*89.2,0.01)` round fees to the nearest cent and work during workbook conversion.
- **Reopening a file cannot restore an old partial total over an unsupported-function error.** Saved error messages also remain errors instead of becoming ordinary text. Valid stored custom-function results are still preserved.
- **Workbook conversion to `.sheet` keeps every sheet, named ranges and supported layout settings** when no sheet-selection or reshaping options are supplied.
- **Delete removes the character after the cursor while editing**, and clears selected cell contents in navigation mode. ([#173](https://github.com/VisiGrid/VisiGrid/issues/173), partial fix)
- **Dragging a selected column's boundary resizes the selected columns together.** Width changes account for zoom and undo as one action, restoring each column's original width. ([#173](https://github.com/VisiGrid/VisiGrid/issues/173), partial fix)

If a workbook was converted with missing `MROUND` results or incomplete totals, reconvert the original workbook with this version. Value-only exports cannot recover missing calculations by themselves.


## 0.55.1

### Fixed

- **CLI commands that read values no longer round them to two decimals.** `vgrid diff` reported 0.062 and 0.064 as matching, `vgrid calc '=1/8'` printed `0.12`, and `sheet inspect` and `convert -t json` gave 0.06 for 0.062. The stored values were always exact; these commands read the grid's on-screen text instead. `diff`, `calc` (including `--spill`), `sheet inspect`, `convert -t json` and `-t lines`, and `--where` filters now see every digit, as CSV export has since #65.

## 0.55.0

### Sheets

- **Reorder sheets.** Drag a sheet tab onto another tab to move the sheet there; a marker shows where it will land. **Move Left** and **Move Right** are in the tab's right-click menu and the command palette, and `sheet.move_left` / `sheet.move_right` can be bound in `keybindings.json`. Each move is one undo step, the sheet you are on stays active, formulas keep pointing at the same sheets, and named ranges follow their sheet. ([#38](https://github.com/VisiGrid/VisiGrid/issues/38), [#164](https://github.com/VisiGrid/VisiGrid/pull/164))

### Google Sheets compatibility

- **`QUERY`.** Google's query language over a range or array: `select`, `where`, `group by`, `pivot`, `order by`, `limit`, `offset` and `label`, with `sum`, `avg`, `count`, `min` and `max`. The `format` and `options` clauses and functions VisiGrid lacks are refused with a `#VALUE!` message that names them. ([#157](https://github.com/VisiGrid/VisiGrid/pull/157))
- **26 more Sheets functions:** `SORTN`, `FLATTEN`, `ARRAY_CONSTRAIN`, `JOIN`, `ISBETWEEN`, `ISEMAIL`, `ISURL`, `EPOCHTODATE`, the `TO_TEXT` / `TO_DATE` / `TO_PERCENT` / `TO_DOLLARS` / `TO_PURE_NUMBER` conversions, and the operator functions `ADD`, `MINUS`, `MULTIPLY`, `DIVIDE`, `EQ`, `NE`, `GT`, `GTE`, `LT`, `LTE`, `UMINUS`, `UPLUS` and `UNARY_PERCENT`. ([#155](https://github.com/VisiGrid/VisiGrid/pull/155))
- **Google Sheets .xlsx exports calculate again.** Sheets writes formulas Excel can't run as frozen `__xludf.DUMMYFUNCTION` values, which showed `#ERR` in 0.54. Import now restores the original formula, so `FILTER`, `QUERY`, `REGEXMATCH`, `SPLIT`, `UNIQUE` and the rest recalculate and spill as they did in Sheets. Formulas VisiGrid can't run, such as `IMPORTRANGE` and `GOOGLEFINANCE`, keep Google's last value and are listed in the import report. ([#154](https://github.com/VisiGrid/VisiGrid/pull/154), [#156](https://github.com/VisiGrid/VisiGrid/pull/156))

### Fixed

- **Clicking a menu no longer also clicks the grid behind it.** Choosing **Rename** from a sheet tab's menu over the grid confirmed the rename straight away, and over the row headers it selected a row too. Every popup, the format bar's dropdowns and formula autocomplete now keep their clicks. ([#162](https://github.com/VisiGrid/VisiGrid/issues/162), [#163](https://github.com/VisiGrid/VisiGrid/pull/163))
- **Dates with a two-digit year work in formulas.** Arithmetic on a date stored as text, such as `10/8/26`, gave an error; two-digit years now read as Excel reads them (00–29 is 20xx, 30–99 is 19xx). Arithmetic on text that is not a number or a date is `#VALUE!`, as in Excel, instead of a "Cannot convert" message in the cell. ([#166](https://github.com/VisiGrid/VisiGrid/pull/166))
- **`vgrid sheet verify` accepts what `vgrid sheet fingerprint` prints.** Verifying a file against its own `v1:` fingerprint reported it as drifted. ([#159](https://github.com/VisiGrid/VisiGrid/pull/159))

### Under the hood

- **GPUI updated to Zed v1.27.0.** ([#165](https://github.com/VisiGrid/VisiGrid/pull/165))
- **Cell notes sync in live sessions** (engine side): adding, editing and removing a note is a collaboration operation that follows its cell through inserts, deletes and sorts, and undo brings notes back. ([#153](https://github.com/VisiGrid/VisiGrid/pull/153))

## 0.54.0

### Import recipes

- **PostgreSQL and Supabase sources.** A recipe can read a table, a view or a single `SELECT` from PostgreSQL, Supabase included, into a Table, and **Refresh** reads it again. Run **New Recipe from PostgreSQL…**, type the host, user and password, and press **Connect**. The password goes to the system keychain, never the recipe.
- **Read-only, enforced by the database.** The recipe connects as a role that holds `SELECT` and nothing else. Before every read, VisiGrid checks the role's privileges and tries a write that must be refused. A role that could write is refused, with the privilege named: a write grant on a table or a single column, a sequence it can advance, a callable `SECURITY DEFINER` function that can change data, `CREATE`, membership in another role, superuser or `BYPASSRLS`.
- **Always verified TLS.** Connections are checked against the public web authorities, plus Supabase's own root certificate (built in) for Supabase hosts. Only a server on this computer may go without TLS.
- **Exact values.** Large `bigint`s and long `numeric`s stay text with every digit, dates are dates, `timestamptz` is shown in UTC, and `NULL` is empty. A table that row-level security hides entirely says so, with the policy to add.
- **`vgrid postgres password | check | tables`** saves the password, runs the read-only check on its own, and lists what a role can read. In CI, `PGHOST`/`PGUSER`/`PGPASSWORD` work when they match the recipe.

### Collaboration

- **Conditional formats and data validation sync in live sessions.** Rule changes made by one person reach everyone in the room, undo puts back the previous rules, and copying a sheet into a room keeps its rules. Two people changing the same sheet's rules at once, or rules changing while rows or columns move, is refused and the person is told, never silently overwritten.
- **Named styles draw on the web.** Error, Warning, Success, Input, Note and Total cells now show their colours in the web grid, the same colours the .xlsx export writes. Cells whose value breaks their data validation are listed so the web grid can mark them.

### CLI

- **`vgrid convert -t json-full --banded -o DIR`** writes a workbook as VisiGrid stores large sheets: `manifest.json` plus row bands in `bands/`, each named by the SHA-256 of its bytes. app.visigrid.app uses it to import files whose inline document would be tens of MB.

### Fixed

- **A large script plan from an agent no longer freezes the window.** Plans are prepared in the background, and Review Mode opens when the plan is ready.
- **Opening some .xlsx files no longer crashes VisiGrid.** A workbook with values at far corners of a sheet, such as XFD2 and A1048576, made the import ask for 512 GB of memory and quit. .xlsx and .xlsb sheets are now read cell by cell.
- **`WORKDAY` and `NETWORKDAYS` no longer hang on huge day counts.** `=WORKDAY(A1, 1E15)` never returned. Dates and results outside 1900–9999 are now `#NUM!`, as in Excel, and a fractional day count rounds down.

## 0.53.0

### Functions

- **17 new functions, most of them from Google Sheets.** `SPLIT`, `COUNTUNIQUE` and `ARRAYFORMULA`; the LAMBDA helpers `MAP`, `REDUCE`, `SCAN`, `BYROW` and `BYCOL`, which also accept a function's name, as in `=BYROW(A1:C3, SUM)`; and `RANK.AVG`, `CORREL`, `CHAR`, `CODE`, `CLEAN`, `FIXED`, `DOLLAR`, `ISOWEEKNUM` and `YEARFRAC`. As in Sheets, `SPLIT` turns a piece that reads as a number into a number, so `"007"` becomes 7. ([#137](https://github.com/VisiGrid/VisiGrid/pull/137))

### Fixed

- **Large agent plans keep the window responsive.** MCP `plan_script` prepares and validates its proposal in the background. If the workbook, calculation settings or review state changes while it runs, the result is refused. Host and client allow up to ten minutes for preparation; changes still require approval in Review Mode. (#107)
- Excel Table formulas import single-column `[[#This Row],[Amount]]` references as `[@Amount]`, retaining explicit Table names and escaped column headers. Calculated-column rules and appended rows use the same concise form. ([#140](https://github.com/VisiGrid/VisiGrid/issues/140))

## 0.52.1

### Fixed

- **`INDIRECT` of text that isn't a reference is `#REF!` again.** `=INDIRECT("nope")`, or any text that is neither an address nor a defined name, showed `#NAME?` in 0.52.0. It is `#REF!`, as in Excel and 0.51.0. ([#135](https://github.com/VisiGrid/VisiGrid/pull/135))

## 0.52.0

### Tables

- **Totals row.** Show a footer under a Table from the Table bar and pick, for each column, Sum, Average, Count, Count numbers, Minimum, Maximum, standard deviation, variance, a label or your own formula. Totals follow the Table's filter, and stay with the Table when you add records, resize it, insert or delete rows and columns around it, rename it or its columns, copy its sheet or convert it to a range. A formula that points at the footer, such as `=Sales[[#Totals],[Amount]]`, follows it too. Excel Table totals rows open and save with their labels, functions and custom formulas. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Saved views.** **Views…** saves a Table's sort and filter under a name, so you can switch between setups. Excel has no equivalent, so .xlsx export leaves them out and says so. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Keep working while a Table is sorted or filtered.** Formatting, Format Painter, conditional formatting, data validation, comments, freeze panes, hiding and unhiding records, Find & Replace, named ranges (including Extract Named Range), and adding, deleting or renaming sheets no longer ask you to clear the Table's sort or filter first. They change only the records you can see, and each is one undo step. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Find follows the rows as shown.** Find moves in displayed order and skips filtered-out and hidden rows; Replace keeps leading zeros and spacing in what it doesn't replace. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Hidden rows stay hidden.** Rows you hide by hand survive saving as .sheet, JSON and .xlsx, and `SUBTOTAL` leaves them out the same way everywhere. Ctrl+Arrow and reference picking skip them. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Large Tables.** Adding a row to a large Table recalculates only the formulas that read it. Converting a very large Table to a range now says how long it will take and what undo will cost first, and works past the old 100,000-cell limit. Undo history is capped at about 1 GB; when History rewind can't keep its starting point within that, it says so instead of using more memory. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))

Files with a totals row or saved views use a newer Table format. VisiGrid 0.51 and earlier open them read-only rather than drop those settings.

### Data validation

- **Validation rules are saved.** .sheet files now keep data-validation rules and exclusions, and .xlsx keeps date, time, text-length and custom rules, input and error messages, alert styles and dropdown settings both ways. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Dropdowns from formulas.** A dropdown's list can come from `OFFSET`, `INDIRECT`, a name, a Table column or another sheet. A source that's broken is reported instead of allowing anything. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Checks use the value, not the display.** Formatted percentages, dates and rounded numbers are validated as the numbers they are. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))

### Excel files

- **Conditional formatting exports to .xlsx**, with its order, ranges and styles, and imports more faithfully. Rules Excel can't represent are listed when you export. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Named ranges and their descriptions** open and save. A name whose sheet was deleted is saved as `#REF!`, as Excel does. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Spills round-trip.** An exported array formula keeps its whole spill range and results, and reopening it gives a live spill again. `#SPILL!` and `#CALC!` from Excel files open as those errors. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Saved results for other readers.** Formulas carry their calculated values, typed as numbers, text, TRUE/FALSE or errors, so pandas and file previews read the same results. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **LET, LAMBDA and newer functions open in Excel.** Excel offered to repair an .xlsx containing LET or LAMBDA, and a newer function typed in lowercase, such as `=xlookup(...)`, showed `#NAME?`. Export now writes them as Excel stores them, and import reads Excel's form back. ([#89](https://github.com/VisiGrid/VisiGrid/issues/89), [#132](https://github.com/VisiGrid/VisiGrid/pull/132))

### Formulas

- **Named ranges evaluate on the sheet they're defined on**, wherever the formula that uses them is. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **`INDIRECT` and `OFFSET` follow their targets.** When the cell an `INDIRECT` or `OFFSET` points at changes, or the formula starts pointing somewhere else, everything downstream recalculates. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Clearing what blocks a spill brings the spill back.** ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))

### Import recipes

- **Open a JSON export with File → Open.** Opening a `.json`, `.jsonl` or `.ndjson` file (File → Open, the command line, or dragging it onto the window) starts an import recipe on it, as **New Import Recipe…** does. It used to say "Unknown file type: json" and open an empty workbook. ([#134](https://github.com/VisiGrid/VisiGrid/pull/134), closes [#133](https://github.com/VisiGrid/VisiGrid/issues/133))
- **Change a column's type from the recipe preview.** The type under each preview column (`Text ›`) is now a button, like the CSV import dialog's: click it for the next type, right-click for the previous one. It edits the selected **Set types** step, or adds one. ([#134](https://github.com/VisiGrid/VisiGrid/pull/134))
- **The recipe preview scrolls sideways.** Columns past the right edge of the preview could not be reached; scroll with a trackpad, a tilting wheel or Shift+wheel. ([#134](https://github.com/VisiGrid/VisiGrid/pull/134))

### Full-workbook JSON

- **Named ranges, comments, validation exclusions and frozen panes** now survive a full-workbook JSON save. Files with named ranges use JSON version 5, which older readers refuse rather than open without the names. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))

### Fixed

- **A near-zero total takes a custom format's zero section.** With an accounting format such as `#,##0.00;(#,##0.00);"-"`, a total that rounds to zero now shows `-`, as an exact 0 does, instead of `0.00` (since 0.51.0). ([#129](https://github.com/VisiGrid/VisiGrid/pull/129))
- **Hide and Unhide after sorting** hid or showed the wrong records. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))
- **Sorting and filtering on small imported sheets**, including CSV files, showed the wrong rows. ([#111](https://github.com/VisiGrid/VisiGrid/pull/111))

## 0.51.0

### Import recipes

- **JSON files as a source.** A recipe can read a `.json` export or a JSON Lines file (`.jsonl`, `.ndjson`) into a Table that Refresh updates. In a `.json` file the records are found by themselves (the top-level array, or the largest array of records inside, such as `invoices`), or read from a path you choose under **Records at**. Nested objects become dotted columns (`customer.name`) in the order they first appear; a column of JSON numbers is a number column, and IDs too large to be exact stay text with every digit. A file pattern reads the newest match or appends every match, as for CSV. A new recipe saves the array it found, so a later export with a larger array elsewhere still reads the same records; a key repeated in one object, or two fields that make the same column, are noted in the run report (the last value is kept); and JSON Lines are read one record at a time, so a large `.jsonl` needs about as much memory as the same data as CSV. ([#125](https://github.com/VisiGrid/VisiGrid/pull/125), [#127](https://github.com/VisiGrid/VisiGrid/pull/127))

### Fixed

- **A total that rounds to zero no longer shows "-0.00".** A negative value too small to show at the displayed decimals (a few billionths left over from floating-point arithmetic, or -0.004 at two decimals) now displays as `0.00`: no minus sign, no parentheses, and not red under a red-negatives format. This applies to General, Number, Currency, Percent and custom formats such as `#,##0.00`; anything that shows a nonzero digit keeps its sign. ([#128](https://github.com/VisiGrid/VisiGrid/pull/128))
- **Formulas on large cloud sheets follow edits again.** A sheet loaded in row bands stayed in manual calculation after loading, so editing a cell left every formula over it at its loaded value (a `=SUM` over the column didn't move) until a full recalculation. Since 0.50.0. ([#126](https://github.com/VisiGrid/VisiGrid/pull/126))

## 0.50.1

### Fixed

- **Large cloud workbooks load about 3× faster again.** Since 0.50.0, each 16,384-row block of a large shared sheet was checked cell by cell with several costly conversions before loading, so a 1,000,000 × 20 sheet took about 7 minutes in the browser instead of about 80 seconds. Plain cells and ordinary numbers now take a fast path that reaches the same decision; anything unusual still gets the full check, so unsupported content is refused exactly as before. ([#124](https://github.com/VisiGrid/VisiGrid/pull/124))

## 0.50.0

### Workbook content protection

- Workbooks containing unsupported content open read-only and retain their complete original document, including stored formula results. Protected native copies carry an upgrade marker so VisiGrid 0.42 and later refuses to overwrite the preview with missing content; use an updated client to open the protected original. Versions before 0.42 do not recognize this marker. ([#120](https://github.com/VisiGrid/VisiGrid/pull/120))

### Import recipes

- **VisiBooks reports as a source.** A recipe can read the trial balance, general ledger, or AR/AP aging of a VisiBooks entity into a Table that Refresh updates, with dates that move with the calendar (last month end, year start). The read-only API key is saved in the system keychain for one server with `vgrid visibooks key`, never in the recipe or workbook; `vgrid visibooks entities` lists what it can read. Run **New Recipe from VisiBooks…**. ([#118](https://github.com/VisiGrid/VisiGrid/pull/118))
- **Merge step.** Join the rows so far with another recipe's result on key columns (left, inner, full, or only the rows with no match), like Merge Queries or a VLOOKUP over a whole column. Keys compare as their columns are typed, a key twice in the other table fails the run instead of multiplying rows, and every run counts what matched. In the builder: **Merge with a recipe**. ([#119](https://github.com/VisiGrid/VisiGrid/pull/119))

## 0.49.2

### Merged cells and Center Across

- **"Press Ctrl+Alt+C" means what it says for as long as it's showing.** After a sort or filter is refused because of merged cells, Ctrl+Alt+C converts them while that message is on screen and the cursor hasn't moved. It used to stop working after 30 seconds, and pressing it later centered the selected cell instead. ([#116](https://github.com/VisiGrid/VisiGrid/pull/116))
- **The refusal names the first merged cell in the way**, in sheet order (it could name A7:B7 when A6:B6 came first). ([#116](https://github.com/VisiGrid/VisiGrid/pull/116))
- **"Convert Merged Cells to Center Across" fits in the Format menu**; the menus are a little wider. ([#116](https://github.com/VisiGrid/VisiGrid/pull/116))
- **Print and PDF export no longer warn "Clipped text" for a large title that prints whole.** A 16pt title in a default-height row was flagged because the check counted line spacing as text. ([#116](https://github.com/VisiGrid/VisiGrid/pull/116))

### Grid drawing

- **Borders on merged cells keep their colour.** A merged cell drew its borders in the theme colour, so a grey header rule came out black under a merged header and grey beside it. ([#117](https://github.com/VisiGrid/VisiGrid/pull/117))
- **Lines next to merged cells line up.** A merged block drew its bottom and right edges inside itself while the cells beside it drew theirs on the shared line, so a header rule stepped by a pixel or two at a merged cell, and the gridline at a merge's right edge was doubled. Merged cells now share edges with their neighbours the same way ordinary cells do. ([#117](https://github.com/VisiGrid/VisiGrid/pull/117))
- **Borders stay where they belong after sorting or filtering.** A cell's top edge was taken from the row above it in storage rather than the row shown above it, so a header's bottom rule could reappear above whichever row had been under it before sorting. Merged cells (a merged title or total) are also placed where their rows are displayed under a filter. ([#117](https://github.com/VisiGrid/VisiGrid/pull/117))


## 0.49.1

### Formulas

- Fixed Group by totals showing float noise on large files (`186318331.08999842` instead of `186318331.09`; since 0.48.0). Group by, SUM, AVERAGE, SUMIF(S), AVERAGEIF(S), pivot totals and the status bar's Sum now add without drift and agree with each other, so `=SUM(...)` equals the exact total. Recipe totals keep 15 significant digits, as the sheet shows them and as Excel does, so a 16-digit integer total (an ID column summed by mistake) loses its last digit. ([#108](https://github.com/VisiGrid/VisiGrid/pull/108))

### Import recipes

- Fixed the window freezing while an AI agent refreshed a large recipe-linked Table (MCP `refresh_table`): the recipe now runs in the background, as Alt+F5 does, and nothing is published if you open a plan to review before it finishes. ([#106](https://github.com/VisiGrid/VisiGrid/pull/106))
- An AI agent's recipe refresh that runs past its 10-minute wait now reports that it may still finish (`still_running`) instead of a communication failure, since the refresh still updates the Table when it's done. ([#109](https://github.com/VisiGrid/VisiGrid/pull/109))

## 0.49.0

### Import recipes

- **Sort rows** step: order rows by one or more columns, ascending or descending. Each column sorts as its type (numbers as numbers, dates as dates, text ignoring case; IDs such as `007` stay text); values that don't fit, then empty values, go last either way, and ties keep their order. ([#104](https://github.com/VisiGrid/VisiGrid/pull/104))
- **Fill down** step: empty cells take the value above, for reports that print a group's name once. Never fills across appended files. ([#104](https://github.com/VisiGrid/VisiGrid/pull/104))
- **Replace values** step: replace a whole cell (ignoring case by default; an empty Find fills empty cells, such as with 0) or text inside cells, in chosen columns or all of them. ([#104](https://github.com/VisiGrid/VisiGrid/pull/104))
- **Split column** step: split a column at a delimiter into named columns that take its place; the last keeps the rest of the value, so nothing is lost. A split wider than a sheet is refused before it runs. ([#104](https://github.com/VisiGrid/VisiGrid/pull/104))

## 0.48.0

### Import recipes

- **Append a folder of files.** Set **Each refresh reads** to **All matching files** to read every file a pattern matches and stack them, columns lined up by name, with a **Source file** column. A file missing a column is noted, not dropped, and errors name the file as well as the line. CSV, Excel and Parquet sources; at most 1,000 files and 512 MB in all. ([#101](https://github.com/VisiGrid/VisiGrid/pull/101))
- **Group by** step: one row per group with named totals (sum, count, count rows, average, min, max, distinct count, first, last). A sum of something that isn't a number fails the run and says where. ([#101](https://github.com/VisiGrid/VisiGrid/pull/101))
- **Unpivot** step: keep some columns and turn every other column into rows, so a column added to next month's file is unpivoted too. A result too large for a sheet is refused before it is built. ([#101](https://github.com/VisiGrid/VisiGrid/pull/101))
- **Agents can run recipes.** Two MCP tools: `run_recipe` runs a recipe headlessly and returns a preview and the run report (and writes `output`, a new file only, if every check passes); `refresh_table` refreshes a recipe-linked Table in an open window, as one undo step. Both refuse a recipe whose source you haven't approved in VisiGrid, and a refresh waits while you review a plan. ([#103](https://github.com/VisiGrid/VisiGrid/pull/103))
- Fixes saved into a recipe (from the blocked banner, Choose file or the builder) keep the file's comments and layout; only what changed is rewritten. ([#102](https://github.com/VisiGrid/VisiGrid/pull/102))
- A workbook saves a linked recipe's path relative to itself when the recipe is in the same folder or below, so they can be moved together; Save As to another folder keeps the link. ([#102](https://github.com/VisiGrid/VisiGrid/pull/102))
- Fixed the session list (MCP, `vgrid session`) naming documents opened after start-up "Book1" with no path. ([#102](https://github.com/VisiGrid/VisiGrid/pull/102))

## 0.47.0

### Import recipes

- **Recipes read Parquet files and DuckDB tables.** Columns keep the types the file declares (numbers, dates, date-times, times, text), and the values come through exactly as when opening the file. The builder shows the settings each source has, with a Table setting for DuckDB. Start one with **New Import Recipe…** from an open Parquet file or by choosing a `.parquet` or `.duckdb` file. ([#93](https://github.com/VisiGrid/VisiGrid/pull/93))
- **Recipes read Excel sheets.** Choose the sheet (kept by name, so reordering sheets is safe) and the header row below any title rows, which VisiGrid guesses. A recipe reads the values Excel saved and never recalculates formulas; Excel date formats come through as dates. Start one with **New Import Recipe…** from an open `.xlsx`, `.xlsm` or `.xls` file. ([#98](https://github.com/VisiGrid/VisiGrid/pull/98))
- Fixed a recipe named like a function (`db`, `sum`, `date`) failing to create its Table; the Table is named `db_table` instead. ([#93](https://github.com/VisiGrid/VisiGrid/pull/93))

### Formulas

- **INDIRECT and OFFSET results stay current.** A cell reading through `INDIRECT` or `OFFSET` used to keep its old value when the cell it pointed at changed; it now updates on every edit, as in Excel. `NOW`, `TODAY`, `RAND` and `RANDBETWEEN` also refresh on every recalculation instead of only on a full recompute. Workbooks that don't use these functions recalculate as fast as before. ([#88](https://github.com/VisiGrid/VisiGrid/issues/88), ([#99](https://github.com/VisiGrid/VisiGrid/pull/99)))
- **INDIRECT can reach other sheets**, for example `=INDIRECT("Data!B5")` or `=INDIRECT("'My Data'!A1:A2")`; these returned `#REF!` before. ([#99](https://github.com/VisiGrid/VisiGrid/pull/99))
- **Spills behave like Excel.** Typing into a cell a spilled formula covers turns the formula into `#SPILL!`, and clearing that value lets it spill again, including for formulas that were already blocked when the file opened. Rewriting or clearing a spilling formula empties every cell it filled. ([#91](https://github.com/VisiGrid/VisiGrid/issues/91), ([#99](https://github.com/VisiGrid/VisiGrid/pull/99)))
- Fixed inserting or deleting rows or columns next to a spilled formula leaving stale values behind and blanking the rest of the spill. ([#99](https://github.com/VisiGrid/VisiGrid/pull/99))

## 0.46.1

### Fixed

- **Circular references no longer delete your formulas.** When an edit closed a reference cycle (for example `=B1+1` in A1 and `=A1+1` in B1), every formula in the cycle was replaced by the text `#CYCLE!` and could only be recovered with undo. The formulas now stay; `#CYCLE!` is shown as their result, as in Excel, and they calculate again as soon as the cycle is broken. Saving to `.sheet`, JSON and `.xlsx` keeps them. Files that already contain the `#CYCLE!` text from earlier versions still show it as a cycle error, but the lost formulas can't be recovered. ([#97](https://github.com/VisiGrid/VisiGrid/pull/97), [#95](https://github.com/VisiGrid/VisiGrid/issues/95))

### Excel interchange

- **Exported formulas keep their results.** Excel files saved by VisiGrid stored 0 as every formula's result; Excel recalculated on open, but pandas, file previews and other tools that read saved results saw zeros. Each formula now carries its computed value. ([#100](https://github.com/VisiGrid/VisiGrid/pull/100))
- Fixed Excel files with a large sheet (over 32 MB of sheet data) dropping every Table in the workbook with an "XLSX part … is too large" warning, even when the large sheet had no Tables. A problem reading one sheet's Tables now affects only that sheet. ([#96](https://github.com/VisiGrid/VisiGrid/pull/96))

## 0.46.0

### Formulas

- **21 more functions, 163 in all:** HYPERLINK, LARGE, LOOKUP, MAXIFS, MINIFS, MODE, MODE.SNGL, NA, PERCENTILE, PERCENTILE.INC, QUARTILE, QUARTILE.INC, RANK, RANK.EQ, SMALL, SORTBY, TEXTSPLIT, WEEKNUM and XOR. HYPERLINK shows its friendly name (or the link) as the cell's value. ([#87](https://github.com/VisiGrid/VisiGrid/pull/87))
- **LET and LAMBDA.** Name intermediate results with LET. A LAMBDA can be called in place (`=LAMBDA(x, x*2)(5)`), through a LET name, or curried. MAP, REDUCE, BYROW and recursive LAMBDAs aren't supported yet, and a LAMBDA that is never called returns `#CALC!`. ([#87](https://github.com/VisiGrid/VisiGrid/pull/87))
- **Array constants** such as `={1,2;3,4}` can be typed in formulas. ([#87](https://github.com/VisiGrid/VisiGrid/pull/87))
- **Faster edits in large workbooks.** Editing a cell with few dependents no longer scans the whole workbook for INDIRECT/OFFSET readers on every edit; on a 200,000-formula workbook, a one-dependent edit went from about 42 ms to a fraction of a millisecond. ([#87](https://github.com/VisiGrid/VisiGrid/pull/87))
- **Not yet in Excel files:** LET, LAMBDA, TEXTSPLIT, SORTBY and other newer functions are written to `.xlsx` without Excel's `_xlfn.` prefixes, so Excel shows `#NAME?` for them, and `.xlsx` files that use those prefixes don't import them yet ([#89](https://github.com/VisiGrid/VisiGrid/issues/89)).

### Import recipes

- **Fixed:** Refresh failing with "Table range extends beyond the sheet" when a new month's file had more rows than the sheet the recipe first created (over 1,000 rows, or over the first month's count). ([#92](https://github.com/VisiGrid/VisiGrid/pull/92))
- Large refreshes (over 100,000 changed cells) now publish with a single undo step instead of being refused. ([#92](https://github.com/VisiGrid/VisiGrid/pull/92))
- A recipe reading the newest matching file skips downloads still in progress (`.crdownload`, `.part`, `.download`, `.tmp`, hidden files) and waits when the newest file changed in the last two seconds. ([#92](https://github.com/VisiGrid/VisiGrid/pull/92))
- **Unlink Table from Recipe** in the command palette keeps the records as an ordinary Table; Ctrl+Z relinks it. ([#92](https://github.com/VisiGrid/VisiGrid/pull/92))
- The blocked banner's suggested rename now takes Ctrl+Enter, so Enter in the sheet can't apply it by accident. Edits made while a recipe is opening are no longer replaced by its result, and TOML files that aren't recipes are no longer run as one. ([#92](https://github.com/VisiGrid/VisiGrid/pull/92))

## 0.45.0

### Fixed

- **Saving no longer drops conditional formatting.** In earlier releases, Ctrl+S and every other desktop save silently left out conditional-formatting rules, so they were gone after reopening the file. Native saves now keep the rules on every sheet. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))

### Import recipes

- **Clean an export once, refresh it every month.** An import recipe records how a CSV is cleaned: keep, remove and rename columns, declare types that are checked on every run, trim, filter rows and remove duplicates. Start one from **Data → New Import Recipe…**, the command palette, or **Make a recipe…** on the CSV banner. The builder shows the source settings (including the header line below title rows), each step's rows in and out, and a preview after any step with whole-file counts. ([#84](https://github.com/VisiGrid/VisiGrid/pull/84))
- **Refresh into a linked Table.** A recipe loads into a Table that remembers it; **Refresh** (Alt+F5 in the Table) re-runs it and replaces the records only if every check passes, in one undo step. A refresh that fails keeps the last good result and explains why, with fixes: use a renamed column, or keep or blank values that don't fit their type. Each fix is saved into the recipe and retried on the same copy of the file. ([#84](https://github.com/VisiGrid/VisiGrid/pull/84))
- **Pick up next month's file by itself.** A recipe can read the newest file matching a pattern such as `export-*-*.csv`; **Choose file…** reads another file once. ([#84](https://github.com/VisiGrid/VisiGrid/pull/84))
- **`vgrid recipe run`** runs the same recipe unattended with the same results: per-step diagnostics on stderr, an optional JSON report, nothing written and exit 70 when a check fails, exit 71 for an invalid recipe. ([#84](https://github.com/VisiGrid/VisiGrid/pull/84))
- **Recipes from other people ask first.** Before a recipe first reads its source, VisiGrid shows the exact file, its size and date (Ctrl+Enter loads, Esc cancels); the answer is remembered per recipe and file. Recipes read only local regular files: network paths, pipes and devices are refused, and sources are capped at 256 MB. ([#85](https://github.com/VisiGrid/VisiGrid/pull/85))
- Workbooks with a recipe-linked Table save a newer Table format (version 4). Earlier releases open them read-only rather than dropping the link.

### DuckDB and Parquet

- **Open DuckDB databases.** Opening a `.duckdb` file shows its tables with exact row counts and an eight-row preview; the chosen tables are copied into sheets. The database is opened read-only, without network access or extension loading, and is never modified. ([#84](https://github.com/VisiGrid/VisiGrid/pull/84))
- **`vgrid convert` writes typed Parquet and new DuckDB databases**, and `vgrid peek` and `vgrid convert` read Parquet and DuckDB. `--parquet-plan` shows column types and conflicts before writing; a column mixing numbers and text must be named with `--text-column`. ([#84](https://github.com/VisiGrid/VisiGrid/pull/84))

### Tables: authoring with sorts and filters active

- Add Table rows without clearing saved sort/filter criteria, using Add row or Tab from the last visible record. Calculated columns fill automatically; hidden new rows are explained, and a pending Tab edit plus append undo together. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Typing immediately below a sorted or filtered Table now appends a row, fills calculated columns and preserves criteria. The value, Percent format and row growth undo together; rejected edits stay open and stop save/close/navigation from discarding them. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Bulk paste can extend a sorted or filtered Table: existing visible records receive the first rows, overflow appends new records, and calculated columns fill automatically. The whole paste supports one-step undo/redo and reports new rows hidden by filters. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Resize Tables without clearing saved sorting or filters. Existing records and column identities are preserved, unsafe changes are refused atomically, and one-step undo/redo and history rewind restore the bounds and dependent formulas. Clear a column’s sort/filter before removing it. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Create Tables above/below filtered or sorted Tables and on other sheets without clearing saved criteria. Both existing and generated headers are supported; header insertion, row layout and freeze panes undo together, with atomic validation and history rewind. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Copy a complete reviewed sheet without clearing Table sorting/filtering, including hidden records. Copied Tables and pivots get fresh identities, internal structured references follow the copies, and row layout follows reviewed deletions. The copy has atomic validation, one-step undo/redo and history rewind; external formulas remain live. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))

### Tables: fewer commands blocked by a filtered Table on another sheet

- Formatting, conditional formatting, comments and freeze panes now work on sheets without active Table criteria while another sheet has a sorted/filtered Table. Their undo/redo follows the target sheet; grouped history is checked before applying. Percent formatting that converts text to numbers retains the workbook-wide guard. Cleared criteria and hidden-button settings no longer enforce an active Table row projection. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Freeze-pane undo/redo now restores the sheet where the command ran, even after switching tabs. History rewind also restores frozen panes, including alongside Table structural changes. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))

### Excel interchange

- Excel Tables now retain saved single-column ascending/descending sorts through XLSX and native round trips, including with filters or hidden header controls. Export now writes records in the saved sort order using an isolated copy, keeps filtered-out records, moves formatting/comments with records, and rewrites supported formula references. No Reapply step is needed to display that order. Explicit sorted exports refuse unsupported formulas, metadata/layouts or changed calculation results before writing; the source workbook remains unchanged. Unsupported or unsafe sorts warn without partially applying their keys; supported filter metadata is handled separately. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Excel Table round trips now preserve built-in style identities, stripe/emphasis options, checkbox-value filters and uniform filter-button visibility, including through native saves. Export hides records that fail supported filters while retaining their cells and formulas. Unsupported or ambiguous filters and unsafe import layouts produce explicit warnings; custom styles/themes remain limited. Table names over Excel's 255-character limit refuse export before writing. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Excel export now offers **Export sorted** or **Keep stored order**. When sorted export is unsupported, stored order remains available with a clear Excel Reapply notice. The selected mode is checked again before writing and never silently changed. Both choices retain recovery/schema protections; the review now also discloses loss of conditional formatting and named-range definitions. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- Headless XLSX export (`vgrid convert` and recipe output) now falls back to stored row order when saved sorting cannot safely be materialized, with a warning on stderr and Excel Reapply guidance. Recovery, schema and serialization errors still refuse before writing; output failures are not retried. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))

### Other changes

- History hold-to-preview now requires a visible History tab and worksheet focus. A previously selected history entry no longer steals spaces from the command palette, dialogs or sheet renaming; modified Space shortcuts retain their normal behavior. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))
- The formula bar uses the same drawn chevron as Table controls, with a rounded hover target and an expanded state. The conditional-formatting dialog has clearer rule guidance, a separate live-preview/error area, and visible Cancel and Add/Save buttons. ([#86](https://github.com/VisiGrid/VisiGrid/pull/86))

## 0.44.0

### Table sort and filter

- **Table header dropdowns** sort records and filter by searchable values within the Table’s exact bounds. Clear sort and filters independently, or use **Clear view** to restore the original order. Click a header arrow or press Alt+Down on a header. Criteria survive native/full-JSON save and reopen, and support desktop undo/redo. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Edit and paste through Table filters.** Cell edits, Delete and Paste Special write only to visible records, then rebuild the sort/filter view. Pasting past the visible body or Table columns rejects the whole paste. Each batch has one undo/redo step; calculated-column edits affect only the selected record. Copied formulas retain their original record coordinates across sort/filter changes, and Paste Values preserves literal text and leading-zero IDs. The name box, Go To and formula point-picking use the records’ actual cell addresses. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Fill through Table filters.** Fill Down/Right, Ctrl+Enter and fill-handle copy/series touch only visible records. Formulas use the records’ actual addresses, series skip hidden records, and fills that cross Table boundaries are refused as a whole. Each fill has one undo/redo step. Selection totals use visible records and actual numeric values, including formatted numbers. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Cut through Table views** clears only visible records in the primary selection, preserving hidden records and source formatting. Contents and comments are captured before sort/filter keys change. Cut and paste remain separate undoable steps; invalid cuts leave the document and previous clipboard intact. Internal paste also preserves cell boundaries for text containing tabs or newlines. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Lighter Table undo history.** Edits, pastes and fills retain changed cells instead of entire workbook snapshots. Undo/redo checks the expected cells and Table definition before changing anything, recalculates dependents, and preserves unrelated cells. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **History rewind for Table views** previews historical sort/filter criteria and visible records, including filtered edits, fills and cuts. Releasing Space restores the live selection and view. Confirmed rewind restores criteria and cells together, rejects stale previews, and keeps later rewinds usable. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Clearer Table header controls.** Inset buttons use drawn chevrons and distinct sort/filter icons, scale with zoom, and explain active criteria on hover. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Editing around filtered Tables

- **Edit around filtered Tables.** Type, clear or paste into titles, notes, totals and cells on other sheets without clearing Table filters/sorts. Dependent filters and sort order update after recalculation. Unsafe targets or spills reject the complete change, and sparse undo/redo and history rewind preserve the saved views. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Cut and fill around filtered Tables.** Cut, Fill Down/Right, Ctrl+Enter and the fill handle now work in safe cells above/below Tables and on other sheets. They preserve visible-row mapping, formula offsets and dependent filter/sort updates, with atomic rejection and sparse undo/redo. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Insert and delete rows/columns with Table filters active.** Row deletion skips filtered-out records; sorted selections are resolved before one atomic edit. Table identities, formulas, calculated columns and criteria survive supported movement, with guarded undo/redo and history rewind. Deleting a column used by a filter or sort requires clearing that criterion first. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Paste Table headers together.** Paste one row of names into a Table header to rename several columns or swap names atomically. Formulas, calculated-column rules and saved filter/sort bindings follow the same column identities. Paste Values can use copied formula results as names; invalid names or a paste extending beyond the header are refused without changes. One undo restores the complete schema change. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Structured references

- **Structured-reference editing.** Formula suggestions now include Tables, columns and supported section selectors. Tab/Enter or a click inserts an escaped reference; Escape dismisses suggestions before cancelling the edit. Selected suggestions preview their cells, and structured references use matching formula/grid colors with the correct sheet and filtered record coordinates. Keyboard selection remains visible in long suggestion lists. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Pivots

- **Table-backed pivot sources.** Select a named Table in the pivot drawer. Refresh includes its current records, follows column identities through renames and structural movement, and includes hidden records. Missing sources or fields keep the last good result and explain how to repair the pivot. Native/full-JSON files preserve the bindings; guarded pivot operations and undo/redo work with active Table views. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- Desktop Save now preserves pivot definitions as well as their output cells, including existing range-based pivots. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Excel interchange

- **Excel Tables import/export.** `.xlsx` files preserve supported Table names, bounds, headers, row banding, structured references and calculated-column rules, including blank/value/formula overrides. Import reports unsupported metadata; export reviews lost filter/sort criteria and pivot definitions before writing. Header-only Tables require an empty record before export. Excel's long `#This Row` selector is now supported. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- Fixed Excel imports starting away from A1 dropping their last rows or rightmost columns, including values-only imports. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Scripts, sessions and change review

- **Run script and session batches with Table filters active.** Lua console/debug cell writes, CLI workbook scripts and session batches use canonical worksheet addresses, including explicitly addressed hidden records. Unsafe writes and late spills reject the complete batch. Multi-sheet desktop batches have one guarded undo/redo/rewind entry; session row/column commands retain structural protections and agent attribution. Failed Lua runs no longer apply collected writes. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Review Lua changes with Table filters active.** Review reveals source worksheet rows, including filtered records, and supports guarded cell edits and row-deletion previews. Apply restores the saved view and records one undoable transaction with row layout preserved. Session proposals still require approval in the desktop; stale plans and unsafe candidates leave the workbook unchanged. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Clearer change review.** The Review card has full-width Before/After comparisons with scrollable formulas, a separate worksheet-preview control, a contained filter notice, and larger Apply/Discard actions. Card clicks keep keyboard focus in Review without selecting cells underneath; Enter and Escape now reach the Review actions. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Ribbon toolbar

- **An optional ribbon toolbar.** Five tabs (Home, Insert, Formulas, Data, View) with Excel-style groups, a **Search commands…** button, and tooltips that show each command's description, shortcut and why it's disabled. Collapse it to the tab row and click a tab for a temporary flyout; at narrow widths whole groups overflow. Turn it on in **Preferences → Toolbar layout**, from the palette (**Use Ribbon Toolbar**), or with `appearance.toolbar.layout = "ribbon"`. The compact toolbar stays the default. On Linux and Windows, tapping Alt shows KeyTips while the ribbon is visible. The ribbon's Insert rows/columns works from any selection, like Excel's Insert Sheet Rows/Columns; Ctrl+= is unchanged. View › **Format Bar** is now **Show Toolbar**. ([#81](https://github.com/VisiGrid/VisiGrid/pull/81))

### Other changes

- The named-range hint now sits above the status bar with compact shortcut keycaps and a clearer dismiss button. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

### Limits and compatibility

- **Table-view limits:** clear criteria before creating/resizing/appending Tables or copying reviewed results to another sheet. Safe cell edits, cut/fill, row/column operations, automation batches, reviewed Lua plans, history rewind and guarded pivot operations support active criteria. Views refuse layouts with adjacent body-row content, custom body-row heights, manually hidden body rows or a freeze boundary through the records. While any Table in the workbook is sorted or filtered, commands that can't yet work with filters (such as formatting, Find/Replace, comments and merging) are unavailable on every sheet, including sheets without Tables, and say so; narrowing this to the Table's own sheet is planned. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))
- **Files with saved Table sorts or filters use Tables catalog version 3.** VisiGrid 0.42 and 0.43 open them read-only and ask you to upgrade. Clearing the last sort and filter saves the older, compatible version again; a file whose Tables have no criteria is unchanged. ([#83](https://github.com/VisiGrid/VisiGrid/pull/83))

## 0.43.0

### CSV import

- **After opening a CSV, a banner says what was decided**, one row per finding, warnings first: formulas left as text, values kept as text and in which columns, rows that did not fit, values a chosen type could not read. A clean import shows nothing. Esc closes it; **Show CSV Import Notes** in the command palette brings it back. ([#76](https://github.com/VisiGrid/VisiGrid/pull/76), [#79](https://github.com/VisiGrid/VisiGrid/pull/79))
- **Formulas are reviewed before they run.** **Review and evaluate…** lists every formula with its cell and flags any that reach outside the sheet (links, web requests, imports). If the file's formulas change after you approve them, they come back as text and you are asked again. ([#76](https://github.com/VisiGrid/VisiGrid/pull/76), [#79](https://github.com/VisiGrid/VisiGrid/pull/79))
- **Import settings.** Click the CSV line in the status bar or run **CSV Import Settings…**: delimiter, encoding, header row, decimal comma, and a type for each column (Auto, Text, Number, Date in YMD/DMY/MDY, Skip), with a live preview that marks the values a choice would change. **Remember for files with these column names** reopens matching files the same way; it never remembers "evaluate formulas". The dialog also shows the equivalent `vgrid` command. ([#76](https://github.com/VisiGrid/VisiGrid/pull/76))
- **`vgrid` has the same options:** `--text`, `--number`, `--date col=dmy`, `--skip`, `--decimal-comma`, `--encoding`, `--no-header` and `--formulas`. Piped CSV now honours `--encoding`, and CSV piped into `vgrid calc` or `vgrid convert` gets the same safe defaults as a file: `007` and `=…` stay text. `--delimiter` sets the output delimiter (and how piped input is read); a file's own delimiter is detected. ([#69](https://github.com/VisiGrid/VisiGrid/pull/69))
- **A CSV with more rows than a sheet holds is never overwritten.** Saving or exporting over that file is refused, with the number of rows that would be lost. ([#79](https://github.com/VisiGrid/VisiGrid/pull/79))
- **A CSV that changes on disk is noticed** when you return to the window. The banner says how it changed (rows added or removed, columns new or gone) and offers to re-import with the same settings. ([#79](https://github.com/VisiGrid/VisiGrid/pull/79))

### Paste and copy

- **Ctrl+V into blank cells brings the copied formatting.** Cells that already have formatting keep it, so pasting into a styled report still doesn't wreck it; pasting into empty space now looks like what you copied instead of plain text. Paste Special → All still replaces the formatting everywhere. In Preferences, **Default paste** now reads **Contents / Values only** (it said Everything, which it wasn't). ([#80](https://github.com/VisiGrid/VisiGrid/pull/80))
- **The copy border marches,** and it stays visible when the copied range is still selected; it used to be the same blue as the selection and disappeared under it. ([#80](https://github.com/VisiGrid/VisiGrid/pull/80))
- **The copy border shows only on the sheet you copied from.** It used to appear on every sheet at the same addresses. ([#80](https://github.com/VisiGrid/VisiGrid/pull/80))

### Command palette

- **Every engine function is in autocomplete and the palette's `=` search**, including XLOOKUP, XMATCH, XIRR, XNPV, SUMIFS, COUNTIFS and TEXTJOIN; 39 were missing. Trackpad scrolling now moves the command palette and font picker. ([#74](https://github.com/VisiGrid/VisiGrid/pull/74))

### Selection

- **Dragging past the edge of the grid scrolls the sheet**, as in Excel. Drag a selection, the fill handle, a formula reference or row/column headers below, above or beside the grid and hold: the sheet keeps scrolling and the drag keeps extending, faster the further out the pointer is. Previously the drag stopped at the last visible row or column.
- **Releasing the mouse off the grid now finishes the drag.** Letting go over the status bar or outside the window ends the selection, commits a fill-handle drag and applies Format Painter; before, only a release over a cell did.

### Under the hood

- **Built on Zed v1.22's GPUI**, up from v1.12, and on upstream Zed directly instead of VisiGrid's fork. The fork existed only to remove private macOS blur APIs that the Mac App Store rejects; Zed removed them too. Building from source now needs Rust 1.98.1.

## 0.42.0

### Tables

- **Tables.** **Insert → Table** (Ctrl+T / Cmd+T) turns a range into a named Table with its own column names. If the selection has no header row, VisiGrid inserts one with generated names, so no record is lost, all as one undoable step. A preview shows the result before you create it. Tables can be renamed, resized, banded and converted back to ordinary cells, and you can edit a header directly. ([#71](https://github.com/VisiGrid/VisiGrid/pull/71))
- **Structured references** such as `=SUM(Sales[Amount])` and `=[@Price]*[@Qty]`. They follow the Table when it's renamed, resized, or has rows and columns inserted or deleted around it. ([#71](https://github.com/VisiGrid/VisiGrid/pull/71))
- **Tables grow as you work.** Typing, pasting or pressing Tab just below a Table adds a row, and so does **Add row**. A formula entered in a column fills the whole column as a calculated column; a cell you change by hand stays as you set it, and the column's rule can be edited or restored. ([#71](https://github.com/VisiGrid/VisiGrid/pull/71))
- **Undo, redo and history rewind** cover every Table change, including inserting and deleting rows and columns through a Table. ([#71](https://github.com/VisiGrid/VisiGrid/pull/71))
- **Go To** shows the current cell, checks the address as you type and keeps a wrong one editable. ([#71](https://github.com/VisiGrid/VisiGrid/pull/71))
- **Not yet:** sorting and AutoFilter are turned off on a sheet that has a Table, and a workbook with Tables can't be exported to Excel until they're converted to ranges. PivotTables can't use a Table as their source yet, and Tables are not yet kept by .xlsx files, the web app or cloud sync.

### Tables compatibility and fixes

- Files with newer Table metadata offer a read-only view and ask you to upgrade VisiGrid. Damaged Table metadata has a separate recovery prompt. Recovery keeps the original file untouched and shows saved formula results, which may be stale; editing, recalculation, Save and Save As are disabled.
- Scripts reject protected Table-header writes before applying the batch. Replay reports errors for structural edits that would remove a Table header.
- Inserting or deleting worksheet rows and columns preserves formula parentheses: `=(A1+B1)*2` no longer becomes `=A1+B1*2` when references move.
- References beyond the last worksheet column, such as `=ABCD1`, now return `#NAME?`.
- Older VisiGrid releases do not understand Tables: structured formulas show errors, and re-saving a native file there drops its Table definitions without warning. Keep the original file and use a Tables-capable version to edit it.

### Merged cells and Center Across Selection

- **Sorting and AutoFilter no longer refuse because of a merged title.** They used to refuse if any merged cell existed anywhere on the sheet. Now only merges in the rows being sorted or filtered get in the way, as in Excel, and the sorted table is the one around the cursor: a title row above the header is skipped instead of being taken for the header.
- **A merged cell elsewhere on the sheet no longer blocks Fill Down/Right, the fill handle, Ctrl+Enter fill, AutoSum, Replace All or Transforms.** These used to refuse if any merge existed anywhere on the sheet. Fill and AutoSum now refuse only when a merge overlaps the cells they write (with the same Ctrl+Alt+C offer); Replace All and Transforms edit a merge's visible cell like any other and never write the hidden cells under it.
- **Merged cells in the way? One key fixes it.** When a sort or filter is blocked by merged cells, the message offers **Ctrl+Alt+C**, which turns them into Center Across Selection: the same look, but the cells stay separate, so sorting, filtering and column selection work. **Format → Convert Merged Cells to Center Across** does the same for a selection or the whole sheet. Centered merges become Center Across; left-aligned ones are simply unmerged, and their text still flows across. One undo step.
- **Center Across Selection has a shortcut and a menu entry:** **Ctrl+Alt+C** (Cmd+Alt+C on Mac) and **Format → Center Across Selection**, next to Merge Cells. On merged cells, the shortcut converts them.
- **Center Across titles print and export centered** across their columns, instead of squeezed into the first one, and the automatic print area includes the title's full width.
- **A short Center Across title no longer disappears** when it's centered over the next column; the cells to its right used to paint over it.

### Paste

- **Ctrl+Shift+V pastes values**, as in Excel and Google Sheets. It used to paste a format copied with Ctrl+Shift+C, and it still does right after Ctrl+Shift+C; at any other time it pastes values.
- **Paste Special → All now brings the copied formatting**, as the dialog always said it did. Plain Ctrl+V still keeps the destination's formatting: it pastes formulas, comments and merged cells, never the source's fonts, fills or number formats. One undo step for both.
- **The Paste Special dialog works from the keyboard.** Up/Down choose, Enter pastes, Escape closes, and Excel's letters pick and paste in one key: A, V, F and T. Enter used to move the cursor behind the dialog, and Escape didn't close it. O still picks Formats.
- **A clearer Paste Special dialog:** it shows what's on the clipboard and where it will land ("3 × 2 cells → G2:H4"), says which options keep your sheet's formatting, and greys out Formats when the clipboard holds text from another app, which has none.

### Command palette

- **A redesigned command palette.** Opened with nothing typed, it suggests commands for what you've selected (Sort, AutoFilter, AutoSum, number formats), then shows recent commands, recent files and every command. Results are grouped by kind (Commands, Files, Functions, Named ranges), with each command's icon, menu and shortcut. Page Up/Down, Home, End and the mouse wheel scroll the list, and chips at the top show the search prefixes (`>` `:` `$` `=` `@` `#`). ([#70](https://github.com/VisiGrid/VisiGrid/pull/70))
- **Ctrl+K** lists recent files with their folder and age, plus **Open from disk…**. ([#70](https://github.com/VisiGrid/VisiGrid/pull/70))
- **Fixed:** typing `>` showed nothing; it now lists every command. The best match could be cut off by earlier partial matches, so an exact command or function name sometimes didn't appear; results are now ranked before they're shortened, and the list scrolls. ([#70](https://github.com/VisiGrid/VisiGrid/pull/70))

### CSV import and export

- **IDs stay exact.** Values like `007` and `00501`, long numbers such as card numbers, and codes that look like exponents (`12E4`) now import as text, as written, instead of losing their leading zeros or being rounded. Ordinary numbers, percentages and currency still import as numbers, and nothing is turned into a date. ([#67](https://github.com/VisiGrid/VisiGrid/pull/67))
- **Formulas in a CSV import as text.** A field starting with `=` is no longer run as a live formula, which protects against CSV formula injection. ([#67](https://github.com/VisiGrid/VisiGrid/pull/67))
- **After opening a CSV, a note says what was kept as text** and in which columns, and rows beyond the grid's 1,048,576 are counted and reported instead of silently dropped. ([#67](https://github.com/VisiGrid/VisiGrid/pull/67))
- **CSV export keeps full precision.** Numbers in General format used to be rounded to two decimals (`1.234` → `1.23`); they now export exactly, so `1234.5` exports as `1234.5` rather than `1234.50`. Cells with an explicit number format still export as shown, as in Excel. Very large whole numbers no longer print as `9223372036854775807`. ([#65](https://github.com/VisiGrid/VisiGrid/issues/65), [#67](https://github.com/VisiGrid/VisiGrid/pull/67))

## 0.41.0

### Printing

- **Print preview.** The Export PDF dialog now shows the actual pages on white paper beside the settings: page through with Previous/Next (PgUp/PgDn), zoom or fit the page, and every change of settings redraws it. Export saves exactly the pages you previewed. ([#51](https://github.com/VisiGrid/VisiGrid/pull/51))
- **Print gridlines**, and **repeat header rows** on every page. Hidden and filtered rows stay out, and a header can't split a merged cell. ([#51](https://github.com/VisiGrid/VisiGrid/pull/51))
- **Print area and page setup saved with the sheet.** **Use selection** sets the print area and **Clear print area** goes back to automatic. **Save setup to sheet** keeps paper, orientation, scaling, gridlines, page numbers, print area and header rows on that sheet, as one undoable change saved with the workbook. They follow the sheet when it's copied or moved. ([#51](https://github.com/VisiGrid/VisiGrid/pull/51))
- **Print on Linux:** **File → Print…** (Ctrl+P) opens the preview and sends exactly those pages to the system print dialog, where you choose the printer, copies and page range. On macOS and Windows, Ctrl+P / Cmd+P opens the preview for PDF export for now. ([#60](https://github.com/VisiGrid/VisiGrid/pull/60))

### Comments

- **Cell comments.** Add, edit and delete a comment on any cell (**Shift+F2**), even an empty one. Hover a marked cell to read it, and use Previous/Next Comment to step through them even with hover previews turned off. The **Comments** sidebar searches comment text, authors, sheet names and cell addresses, filters to the current sheet or the whole workbook, and jumps to the comment you pick. Comments follow their cells through inserted and deleted rows and columns, sorting, cut and paste and sheet copies, and every change can be undone. Deleting a cell's contents keeps its comment, as in Excel. ([#59](https://github.com/VisiGrid/VisiGrid/pull/59))
- **Excel Notes round-trip through .xlsx:** text, author and the cell they belong to, including notes on empty cells. Rich-text notes import as plain text. **Threaded comments** from Excel 365 import as the Notes Excel saves beside them, and the import report says that replies and resolved status are not kept and that saving as .xlsx replaces the threads with those Notes. A workbook always opens whatever state its notes are in; any note that can't be read is skipped and named in the import report. Comments are not yet kept by cloud sync ([#63](https://github.com/VisiGrid/VisiGrid/issues/63)). ([#59](https://github.com/VisiGrid/VisiGrid/pull/59))
- **Preferences** are regrouped into sections, with keyboard navigation and editable number fields.

### Formulas

- **Value functions work on ranges, element by element.** `=LEN(A2:A5)`, `=IF(B2:B5>15,"big","small")` and `=IFERROR(B2:B5/(B2:B5-10),"skip")` return one result per cell and spill, as in Excel. Inside SUMPRODUCT this makes the usual idioms work: `=SUMPRODUCT(LEN(A2:A5))`, `=SUMPRODUCT(--ISNUMBER(B2:B5))`, `=SUMPRODUCT(--REGEXTEST(A2:A5,"^[AB]"))`. Several of these used to give **wrong answers without an error**: `LEN(A2:A5)` returned 38, the length of an error message, and `SUMPRODUCT(--ISNUMBER(B2:B5))` returned 0. An error in a cell now passes through (`LEN` of a `#DIV/0!` cell is `#DIV/0!`, not 7), and IF only evaluates the branch each element takes. ([#54](https://github.com/VisiGrid/VisiGrid/pull/54), [#43](https://github.com/VisiGrid/VisiGrid/issues/43))
- **SORT, UNIQUE and TRANSPOSE work on computed arrays**, so `=SORT(UNIQUE(A1:A5))`, `=UNIQUE(FILTER(…))` and `=TRANSPOSE(SORT(…))` do what they say. They used to return their input unchanged, with no error. ([#52](https://github.com/VisiGrid/VisiGrid/pull/52))
- **XIRR, XNPV, RATE and NPER**, matching Microsoft's documented examples. That brings the total to 142 functions. ([#55](https://github.com/VisiGrid/VisiGrid/pull/55))

### Editing and files

- **Left and Right move the caret while editing text.** After F2, a double-click, or a click in the formula bar, Left and Right move within the text instead of committing and leaving the cell. F2 during an edit keeps what you typed. Typing straight into a cell still commits on an arrow, for fast data entry. ([#61](https://github.com/VisiGrid/VisiGrid/pull/61))
- **Saving a new workbook on macOS works when the app was opened from Finder.** Save As and the exports used to default to the root folder, so the save failed and the window stayed open. New saves and exports now default to Documents (or your home folder). A save that fails shows an alert and keeps your changes open. Closing after Save waits for the save to succeed, and cancelling Save As also cancels a pending quit. Leaving an edit unchanged no longer marks the workbook as modified. Cmd+W asks to save in the same cases as the window's close button. ([#61](https://github.com/VisiGrid/VisiGrid/pull/61))
- **Text that looks like a number or formula stays text** when saved and reopened: `00123`, `=A1` entered as text, and similar values used to come back as 123 or as a live formula. ([#59](https://github.com/VisiGrid/VisiGrid/pull/59))

### Performance

- **Running totals over a column of formulas are fast.** A balance column like `=SUM($A$1:A2)` over formulas used to make the dependency graph grow with the square of the rows: 8,000 rows took 16 seconds and 2.6 GB just to set up, and 30 seconds per edit. Setting up now takes 15 ms and 10 MB, and an edit about half a second. 100,000 rows sets up in a quarter of a second. Recalculating such a column is also about 3 times faster. The sum itself still reads every row above, so a 100,000-row running total takes about a minute to recalculate; the equivalent `=B1+A2` filled down reads one row each. ([#29](https://github.com/VisiGrid/VisiGrid/issues/29))
- **Formula-heavy sheets use less memory:** the dependency graph is about a third smaller (617 → 393 bytes per formula on a 200,000-formula benchmark).

### Terminal

- **`vgrid pivot`** summarizes a CSV, TSV, Excel, ODS, Parquet or `.sheet` file from the command line: `vgrid pivot sales.csv --rows Region --column Month --values sum:Amount,count:Order`. Fields are named by header text; aggregations are sum, count, distinct, avg, min and max. It prints a table, or `--csv` / `--json`. Nothing is written to the file. It uses the desktop's pivot engine, so totals, blanks and errors come out the same, and it refuses a Parquet file too large to load whole rather than summarizing part of it.
- **Pivots in a running workbook.** `vgrid pivot --session …` creates the pivot on a new sheet of the open workbook (the desktop app or `vgrid serve`), and `vgrid pivot --session --refresh [name]` recomputes one or all. In the desktop app each is one undo step, attributed to the client. Agents get the same as the `create_pivot` and `refresh_pivot` MCP tools, and the session protocol gains `create_pivot` / `refresh_pivot` structure ops.
- **`vgrid peek` can search and summarize.** `/` searches every cell and `n`/`N` step through the highlighted matches; `[` and `]` sort by the cursor column (numbers by value, blanks last) and `R` restores file order; `F` opens a column's frequency table and `P` a pivot (`rows=Region values=sum:Amount`) as new tabs, and `q` on those tabs goes back. These work on the rows peek loaded, and the tab names say so when the preview is truncated.
- **Computed columns in `vgrid peek`.** Press `=` and type an Excel formula for the first data row: `=D2*1.08`, `Tax =[Amount]*0.1` (named, referring to a column by its header) or `=IF([Amount]>2500,"high","normal")`. It fills down like Excel and is computed by the app's engine; the new column can be sorted, searched and summarized like any other. A formula that doesn't parse or names a missing column is refused with the reason, keeping what you typed.
- **`vgrid peek` finds the header row in CSV and TSV files** instead of treating it as data unless `--headers` was given. A first row with a blank, a number or date, a repeated value, or a value that recurs below it is treated as data; `--headers` and `--no-headers` still decide explicitly.

## 0.40.0

### Export to PDF

- **File → Export PDF…** (also in the command palette) exports the active sheet or the selected range. Choose A4, Letter or Legal, portrait or landscape; fit the columns to the page, print at actual size or fit the whole sheet; and add page numbers if you want them. Before you save, the dialog shows how many pages it will be, the scale, and the smallest text size. Afterwards it lists anything to check (clipped cells, very small text, missing fonts) and offers **Open PDF**. Text in the PDF is searchable, fonts are embedded, and a failed or cancelled export never overwrites an existing file. Printing directly and a page preview are still to come. ([#45](https://github.com/VisiGrid/VisiGrid/pull/45))

### Formulas

- **Regular expressions:** REGEXTEST (also available as REGEXMATCH, the Google Sheets name), REGEXEXTRACT and REGEXREPLACE. REGEXEXTRACT can return the first match, every match, or the capture groups, and returns `#N/A` when nothing matches. REGEXREPLACE can replace every match, the nth, or the nth from the end, and `$1`, `$2` insert capture groups. Accented and non-Latin text works: `\w+` extracts "José" whole. Lookahead and backreferences aren't supported and return `#VALUE!` rather than matching differently. ([#44](https://github.com/VisiGrid/VisiGrid/pull/44))

- **Operators work on ranges.** `=B2:B5>15`, `=B2:B5*2` and `=(C2:C5="x")*B2:B5` return arrays instead of `#VALUE!`. A scalar pairs with every element, and a single row or column stretches to fit, as in Excel. This makes the standard conditional idioms work: `=SUMPRODUCT(--(B2:B5>15))` counts matching rows, `=SUMPRODUCT((C2:C5="x")*B2:B5)` sums them, and `=SUM(B2:B5*2)` works. A formula like `=B2:B5>15` on its own spills its results. ([#42](https://github.com/VisiGrid/VisiGrid/pull/42))
- **FILTER takes real conditions:** `=FILTER(A2:A5,B2:B5>15)`, or several combined with `*`. It also accepts its third argument, the value to show when nothing matches, and its results can be read by COUNTA, ROWS, COLUMNS and INDEX. ([#42](https://github.com/VisiGrid/VisiGrid/pull/42))
- **A multi-cell range where one value is expected is now `#VALUE!`** instead of silently using its first cell. So `=IF(B2:B5>15,1,0)` errors rather than answering from the first row. Excel would spill it; that is not supported yet.
- **TEXT understands format codes.** `TEXT(45929,"yyyy-mm-dd")` gives 2025-09-29, `TEXT(1234.5,"#,##0.00")` gives 1,234.50, `TEXT(7,"000")` gives 007, `TEXT(0.256,"0.0%")` gives 25.6%, and `TEXT(45929,"dddd")` gives Monday. It uses the same renderer as cell number formats, so a code means the same thing in both places. ([#39](https://github.com/VisiGrid/VisiGrid/pull/39))
- **SORT sorts descending with -1**, as in Excel (TRUE/FALSE still work). Rows with equal keys keep their order, and any other sort order is `#VALUE!`. ([#39](https://github.com/VisiGrid/VisiGrid/pull/39))
- **TRANSPOSE keeps text**, which it used to turn into 0. FILTER with a column of typed TRUE/FALSE values returns the TRUE rows instead of "No matches". ([#39](https://github.com/VisiGrid/VisiGrid/pull/39))

### Rewind and memory

- **Rewind preview works on large workbooks again.** 0.37 turned it off above a million cells, because keeping the workbook's starting point for rewind meant a second full copy. Copies of a workbook now share their storage until one of them is edited, and an edit copies only the 1,024-row block it touches. A 1M-row CSV holds its rewind starting point for about 0.1 MB instead of about 42 MB, and the app sits at about 216 MB with rewind available. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))
- **Previewing a point in history is faster on large or formula-heavy workbooks**, since the preview starts from a shared copy instead of copying everything first. Copying a workbook with 200,000 formulas took about 2 seconds and 200 MB; it now takes no measurable time or memory.
- **Inserting or deleting rows partway down a large sheet is faster**, since everything above the edit is left as it is.

### Files

- **The `;;;` number format hides a value**, as in Excel. It used to display as General.
- **Dates stored as ISO text in xlsx files import as dates** that take their number format, instead of as text.
- **The import report is easier to read.** It has a clearer summary, a per-sheet table, compatibility warnings listed apart from formula errors, error cells you can click to jump to, expandable diagnostics and a **Copy report** button. ([#47](https://github.com/VisiGrid/VisiGrid/pull/47))

### Command line

- **`vgrid peek` opens Parquet files** as a fast preview. It checks the file's size before loading, shows dates readably and keeps IDs like "007" intact. It also opens `.vgrid`, `.xls`, `.xlsb` and `.xlsm`, and chooses sheets and reports truncation the same way for every format. ([#46](https://github.com/VisiGrid/VisiGrid/pull/46))

### Interface

- **The inspector panel is wider and clearer.** It's 380 px instead of 280. The header shows the cell and whether the inspector is pinned or following your selection, the tabs are easier to scan, and the History tab scrolls smoothly. ([#41](https://github.com/VisiGrid/VisiGrid/pull/41))

## 0.39.0

### Pivot tables

- **Insert PivotTable** builds a summary table from a range: group by row fields and one column field, and total each value field with Sum, Count, Distinct Count, Average, Min or Max, with grand totals. The field list is a drawer you can drive from the keyboard. `Alt+F5` refreshes the pivot under the cursor and `Ctrl+Alt+F5` refreshes every pivot. Refresh, create and delete are each one undo step.
- **Pivot output belongs to the pivot.** Typing, pasting, filling or clearing inside it is refused as a whole rather than half-applied. A pivot is marked stale when its source changes, and notices rows added below the source. Each value field's number format is kept across refreshes.
- **Pivots are saved** in `.sheet` files and in cloud sheets, and survive saves from app.visigrid.app.

### Formulas

- **ROUND, ROUNDUP, ROUNDDOWN and TRUNC no longer gain or lose a cent.** They were off on ordinary values because of binary floating point: `ROUND(1.005,2)` gave 1, `ROUNDDOWN(4.35,2)` gave 4.34, `ROUNDUP(1.1,2)` gave 1.11 and `TRUNC(0.29,2)` gave 0.28. They now give 1.01, 4.35, 1.1 and 0.29, as Excel does.
- **MOD follows the sign of the divisor**, as in Excel: `MOD(-10,3)` is 2, not -1.
- **CEILING and FLOOR take a significance:** `CEILING(12,5)` is 15 and `FLOOR(12,5)` is 10. Both used to accept only one argument.
- **RAND gives independent values in the browser.** Twenty `=RAND()` cells recalculated together all showed the same number. `RANDBETWEEN(1.9,1.9)` is now `#NUM!`, as in Excel.
- **ISBLANK was inverted and is fixed:** it is TRUE for an empty cell and FALSE for `""`.
- **Results that aren't finite numbers show an error.** `POWER(-8,1/3)`, `EXP(1000)` and `10^400` show `#NUM!` instead of NaN or inf, and `POWER(0,-1)` shows `#DIV/0!`.
- **Formulas accept scientific notation:** `=1E3` is 1000 instead of an error.
- **The text `NaN`, `inf` or `infinity` in a cell is text, not a number.** Typing `NaN` into a range that MEDIAN read crashed the app. ([#34](https://github.com/VisiGrid/VisiGrid/issues/34))
- **`vgrid list-functions` lists all 134 functions.** Eleven working functions were missing from the list, including XMATCH, SEARCH and WORKDAY.
- **A range written backwards, such as `=SUM(A5:A1)`, updates when its cells change.** It used to keep its first result.

### Performance

- **Running totals are fast on large sheets.** A formula like `=SUM($A$1:A1)` filled down used to make the recalculation graph track every cell of every range, which grows with the square of the row count. 8,000 rows took 2.5 GB and 32 seconds to set up, and 100,000 rows couldn't be opened at all. Ranges are now indexed instead: 8,000 rows take 6 MB and 19 ms, and 100,000 rows take 77 MB and a third of a second. A running total over a column of *formulas* is still slow; that is tracked in [#29](https://github.com/VisiGrid/VisiGrid/issues/29).
- **Whole-column formulas set up instantly and recalculate faster.** 2,000 `=SUM(A:A)` formulas over 100,000 values took 49 seconds to set up and now take none. Recalculating them dropped from 47 seconds to 4. SUM, AVERAGE, COUNT and similar functions now read only the cells that hold data, so a mostly empty range costs almost nothing: a sparse AVERAGE went from 4.8 seconds to 0.2. ([#29](https://github.com/VisiGrid/VisiGrid/issues/29))
- **Formula results are stored with their formulas** instead of in a separate table, which saves a little memory on formula-heavy sheets. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))
- **SUM of very large integers agrees with `+`.** Values at or above 2^63 used to be cut short when summed over a range.

## 0.38.0

### Performance

- **Large sheets use about a tenth of the memory.** Cells are now stored by column, in blocks that pick the most compact form for what they hold: a run of numbers takes 8 bytes per cell, repeated text is stored once and referenced, and empty stretches take nothing. A 1M-row by 5-column CSV now takes about 43 MB once loaded, down from about 470 MB, and importing it peaks at about 77 MB instead of about 510 MB. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))
- **Inserting or deleting rows and columns in a large sheet is faster and no longer needs spare memory.** Each insert or delete used to hold an extra half gigabyte or so on a million-row sheet while it moved every cell. Inserting or deleting a column is now close to instant, and a row insert or delete at the top of a million-row sheet takes about a third of a second, with almost no extra memory. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))
- **Reading cells and recalculating are faster** on large sheets, since the cells a formula reads sit next to each other in memory. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))

## 0.37.1

### Internals

- **Cell reads go through a storage-independent view.** Every part of VisiGrid that reads a cell (the engine, file import and export, the CLI, Lua scripting, sessions, the browser engine and the desktop app) now does so through one read-only interface, instead of borrowing the cell's in-memory structure. Nothing you can see changes: the same files open, the same values display, and memory use is the same. This is the groundwork for storing cells by column, which will cut the memory a large sheet needs by roughly ten times. It ships separately so that change can be measured against it. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))

## 0.37.0

### Formulas

- **AutoSum skips a blank row between your data and the total.** With numbers in D4:D10, an empty D11 and the total in D12, `Alt+=` now proposes `=SUM(D4:D10)`, as Excel and LibreOffice do. It used to insert an empty `=SUM()`. A text cell above the blank still counts as a label, so headers stay out of the sum. ([#20](https://github.com/VisiGrid/VisiGrid/issues/20))
- **AutoSum over a row of cells totals each column.** Select the cells under your data, say D11:F11, and press `Alt+=`: each cell gets the SUM of its own column, in one undo step. A column of cells beside the data gets one SUM per row. Previously every cell got an empty `=SUM()`. ([#20](https://github.com/VisiGrid/VisiGrid/issues/20))

### Files

- **Excel text follows your theme.** Excel stores its default text colour as "automatic", and VisiGrid imported it as black, so an xlsx opened in a dark theme showed near-black text on the dark grid and looked empty. Automatic text now takes the theme's text colour. Text that was coloured on purpose, including white header text, keeps its colour. On a filled cell, automatic text is drawn black or white to contrast with the fill, so sheets filled white to hide gridlines stay readable. Files VisiGrid saves to xlsx come back the same way. ([#22](https://github.com/VisiGrid/VisiGrid/issues/22))
- **Importing a large CSV takes about half the memory.** A 1M-row by 5-column CSV peaked at about 1 GB during import and now peaks at about 560 MB. The importer no longer holds two copies of the sheet, and it sizes its storage up front instead of growing it mid-load. `vgrid convert` benefits the same way. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))
- **A large open workbook uses about half the memory.** The app kept a second full copy of every workbook for rewind preview. Above 1M cells it no longer does, and rewind preview says it is unavailable for workbooks that large. The same 1M-row CSV now sits at about 690 MB in the app instead of 1.26 GB. ([#18](https://github.com/VisiGrid/VisiGrid/issues/18))

### Cloud

- **Saving a cloud sheet on the desktop no longer overwrites edits made in the browser.** The desktop never told the server which version it had last synced, so its next save silently replaced anything changed on app.visigrid.app. It now checks. If the cloud copy has changed, the status bar shows "Cloud copy changed" and nothing is uploaded; your file stays saved locally. Run **Cloud: Overwrite Cloud Copy** from the command palette to replace the cloud version, or use File > Open Cloud to take it. Files linked to the cloud before this release pause once on their next save, since their version is unknown.
- **File > Open Cloud works.** It fetched your sheets and then showed nothing. It now lists them, most recently edited first; double-click or press Enter to open one. A local copy with unsynced edits is kept as `.previous.sheet` rather than overwritten.
- **An expired sign-in no longer strands cloud sync.** A rejected token showed only as an error, and Hub: Sign In refused with "Already signed in". VisiGrid now clears the stale sign-in and opens sign-in the next time you use the cloud.

### Interface

- **The multi-edit hint names the right key on a Mac.** With several cells selected, the status bar said `Ctrl+Enter` applies the edit to the selection. On macOS the key is `Cmd+Enter`, and the hint now says so. ([#21](https://github.com/VisiGrid/VisiGrid/issues/21))

## 0.36.0

### Formulas

- **Whole-column and whole-row references work in cell formulas and CLI calculations.** Use `SUM(A:A)`, `SUM(A:B)`, or `SUM(1:3)`, including absolute references and references to other sheets. Copy, fill, structural edits, dependency tracking, and XLSX round trips preserve the open range. Adding data beyond the previous end triggers recalculation. Evaluation uses the sheet's current data extent, so functions that count blanks or inspect range dimensions do not include unused trailing rows or columns. ([#19](https://github.com/VisiGrid/VisiGrid/issues/19))

### Appearance

- **Choose default column width, row height, font family, and font size in Preferences → Appearance or `settings.json`.** Changes apply across open windows to cells and dimensions without explicit formatting. Imported and manually assigned sizes remain intact. Built-in defaults are 96px columns, 28px rows, and bundled IBM Plex Sans at 11 points. ([#17](https://github.com/VisiGrid/VisiGrid/issues/17))
- **Imported Excel text renders at its correct point size.** Font sizes were treated as pixels, making 11-point text render at 11px instead of approximately 14.7px at 100% zoom. Existing workbooks may look larger. Rendering, editing, text overflow, merged cells, autofit, and copied images now use the same conversion. Fractional sizes such as 12.5 points are supported.
- **Unavailable fonts are marked “Substituted” in the toolbar.** Hover to see the fallback. Text displays in bundled IBM Plex Sans while retaining bold and italic; the requested font family and point size remain in the workbook for saving and export. The font picker includes bundled fonts alongside installed fonts.
- **Roomier controls and clearer selections.** Menus, formula input, formatting controls, and sheet tabs have more space. Dropdown arrows are easier to see, menus follow their controls, and selection outlines use a solid 2px perimeter that meets the row and column headers without an extra border.

## 0.35.1

### Excel

- **Merged cells and overflowing text render in the correct frozen-pane region.** Merged labels in the frozen corner no longer disappear, and text that spills into empty neighbours no longer shifts left by the number of frozen rows or columns. Switching sheets also keeps the scrollable pane beyond the frozen area.

### Interface

- **Active row and column headers use a softer tint with a clear selection edge.** The selected headers stay easy to find without filling the entire header with the stronger accent colour.

## 0.35.0

### Grid

- **A sheet holds 1,048,576 rows and 16,384 columns** — Excel's size. The old grid was 65,536 x 256, which is Excel 2003's, and it turned away files people actually have: a Parquet or CSV export with more than 65,536 rows was refused outright, and an xlsx wider than column IV lost everything past it. Cells are stored sparsely, so an empty grid of any size costs nothing.
- **A file that fits the grid still has to fit in memory.** A million rows of five columns needs roughly a gigabyte while open, so the machine, not the grid, is what limits a very large import now. Excel import still stops at 5,000,000 cells and says so; other formats do not have that cap.
- **Go To, paste and formula-mode arrowing no longer accept cells that cannot exist.** Four parts of the app carried their own copy of the grid size, all of them wrong — they said 1,000,000 x 16,384 while the grid was 65,536 x 256. Paste could write past the last column, and Go To could jump to a row nothing could show. There is now one definition, and a test fails if a second appears.

### Performance

- **Cells use about a fifth of the memory they did.** 685 bytes each, now 132. A million-row CSV import peaks at 1.07 GB instead of 5.3 GB, and finishes faster for having less to allocate. Formats are shared between cells that look alike instead of copied onto each one, rarely-used fields no longer take space on cells that do not have them, and a formula's parsed form no longer sets the size of every cell in the workbook.
- **Deleting a column, exporting CSV or JSON, and `vgrid convert` no longer walk the whole grid.** They visited every cell position — 17 billion of them at the new size — rather than the cells that exist. They now cost what the data costs.

### Licensing

- **The desktop app is free, and the five licensed features are unlocked.** Background Excel import (the free path froze the window and suggested an upgrade), the inspector's verification certificates, impact summary, dependency graph and named-range detail, the Lua debugger, the diff preview before a transform applies, and the profiler's phase timing, hotspots and cycle analysis. Nobody using a released build could reach any of them, because they were only ever enabled in builds compiled with a licence. The Mac App Store version remains a paid download of the same source.

### Agents and sessions

- **A whole-column format or read through MCP now has to be split into ranges.** The per-call caps are unchanged — 250,000 cells to format, 65,536 to read — but a column is 1,048,576 cells now and no longer fits in either. The error says which cap was exceeded and by how much.

## 0.34.4

### Files

- **Whole-row and whole-column fills import from Excel** — a sheet whose banded rows or columns are filled at the row or column level, rather than cell by cell, imported blank wherever the cells were empty: the shading only appeared under text. Row and column formats now import, apply to empty cells, and export back to xlsx. A cell Excel marks with the default style still clears the fill it would otherwise inherit, which is how Excel punches a hole in a banded row. ([#17](https://github.com/VisiGrid/VisiGrid/issues/17))
- **Frozen panes survive a round trip** — a sheet frozen in Excel opened unfrozen. Freezes now import, save in `.sheet` files, and export to xlsx. ([#17](https://github.com/VisiGrid/VisiGrid/issues/17))

### Interface

- **Roomier default grid** — new sheets use 96px columns and 28px rows, up from 80 and 24; text sat tight against the cell edges at the old size. Existing settings and saved files keep their own widths and heights.
- Format bar and formula bar spacing polished to match.

## 0.34.3

### Files

- **Excel theme colours import as Excel shows them** — fills, font colours, borders, conditional formats and tab colours picked from Excel's theme palette were mapped to a fixed Office 2007 palette with the tint ignored. Any workbook built on a newer theme came in with the wrong hues, and every "lighter 80%" or "darker 25%" shade came in as the full-strength accent, so pale pink became teal and pale green became orange. VisiGrid now reads the theme stored in the workbook and applies the tint the way Excel does. ([#17](https://github.com/VisiGrid/VisiGrid/issues/17))
- **Excel's built-in date and time formats display as in Excel** — formats Excel stores by number rather than by code were shown in the nearest VisiGrid style, which often read as a different value: `d-mmm` ("7-Jan") showed as "January 7, 2026" and `h:mm AM/PM` as "14:05:09". They now use Excel's own format codes. ([#17](https://github.com/VisiGrid/VisiGrid/issues/17))
- **Custom number formats survive saving as `.sheet`** — any custom format, such as `d-mmm` or `$#,##0.00_);[Red]($#,##0.00)`, was saved as General, so a workbook imported from Excel reopened with dates as bare serials and currency as plain numbers. The format code is now saved. Older versions open these files and show such cells as General, as they did before.
- **Custom date formats export as ISO 8601 in CSV and TSV** — 0.34.2's ISO dates applied only to VisiGrid's own date styles, so a cell formatted `m/d/yyyy` or `d-mmm` still exported as a serial. Date and time format codes now export as `2026-01-07`, `14:05:09` or `2026-01-07 14:05:09`. Duration formats such as `[h]:mm:ss` still export as numbers.

## 0.34.2

### Files

- **`vgrid sheet inspect --calc` no longer answers from part of a file** — on a Parquet file bigger than a sheet, `--calc` totalled the rows that fit and exited 0 with no warning, so `SUM` over a 70,000-row file silently covered 65,535 of them. It now refuses the file (exit 4), the way `vgrid convert` and `vgrid sheet import` already did. Other `inspect` views still show what fits and now say so on stderr, keeping JSON on stdout parseable. The 0.34.0 note claimed `inspect` refused such files; only `convert` and `import` did.
- **Text that looks like a number stays text in JSON** — `vgrid convert -t json` and `vgrid sheet inspect`'s `value_type` decided a cell's type by whether its displayed text parsed as a number, so a string such as `007` (an ID from Parquet) came out as the number `7`. Both now use the type the cell holds. CSV-to-JSON output is unchanged, because CSV import already stores numbers and booleans as such.
- **Dates export as ISO 8601 in CSV and TSV** — date, time and date-time cells were written as spreadsheet serials (`46266.58`), which nothing outside a spreadsheet can read. They are now `2026-09-01`, `14:02:00` and `2026-09-01 14:02:00`, with milliseconds only when non-zero. Currency, percent and other formats still export as plain numbers. Applies to the desktop app's CSV/TSV export and to `vgrid convert`.

## 0.34.1

### Files

- **Text that starts with `=` stays text in visigrid-json** — `vgrid convert -t json-full` wrote any cell whose content began with `=` as a formula, so text such as `=1+1` from a Parquet file, an xlsx string cell or the web editor came back as a live formula on the next load. This is the format behind web imports and every server-side recalc. Only real formulas are written as formulas now.

## 0.34.0

### Files

- **Open Apache Parquet files** — `.parquet` opens like a CSV, in the background: column names in row 1, one record per row. Values keep the type the file declared: strings stay text, so `007` keeps its zeros and `=1+1` is not a formula; dates, times and timestamps (milliseconds through nanoseconds, placed as UTC) become formatted date cells; decimals and integers a double would round, such as a 64-bit ID, stay as exact text; UUIDs are formatted; structs, lists and maps are shown as JSON. A file bigger than a sheet loads the first 65,535 rows and 256 columns and the status bar says how much was left out. Also `vgrid convert` and `vgrid sheet inspect`/`import`, where converting or importing a file that doesn't fit is refused rather than cut short. Read-only; snappy, zstd, gzip, brotli and lz4 compression. Requested in #16.

## 0.33.0

### AI review

- **Frozen Review Mode for AI Lua changes** — previews retain immutable Before and After workbooks, show cell and row-deletion changes with verification results, and apply only the reviewed, deterministic plan as one atomic undoable commit. Editing, sheet switching, workbook replacement, and attached-session writes are refused until Apply or Dismiss. Stale plans stay stale, and copying a result to a new sheet preserves the complete candidate sheet and can be undone as one full-workbook snapshot.
- **Native Review Mode for external agents** — the local MCP server now exposes proposal creation, status, deterministic change pagination, approval observation, and dismissal. A Codex or Claude session running in a separate terminal can inspect a workbook and open a fully explained proposal in VisiGrid without modifying the live cells; only the person in VisiGrid can Apply it. Headless sessions reject review tools explicitly, while existing direct-write tools remain compatible.
- **Proposals live on the sheet** — changed cells carry a distinct proposal treatment, with the current change connected to a movable review card containing its concrete Before/After diff, reason, provenance, verification, navigation, and Apply or Discard decision. The card collapses to a compact proposal pill, avoids populated data when it opens, and keeps the focused cell, formula bar, headers, and keyboard navigation synchronized.

## 0.32.0

### Keyboard

- **Vim mode: `u`, `/`, `n` and `N`** — undo, open Find, and step to the next or previous match, in normal mode. Requested in #6 after `x`, `y` and `p` shipped in 0.31.0. Redo stays on Ctrl+Y and Ctrl+Shift+Z; vim's Ctrl+R is Fill Right here, as in Excel.

### Selection

- **Row and column differences** — `Ctrl+\` selects, in each row of the selection, the cells whose value differs from the active cell's column; `Ctrl+Shift+|` does the same per column against the active cell's row. Excel's Go To Special equivalents. Comparison is by computed value, so formulas that evaluate alike count as equal. Also in the palette as "Select: Row Differences" and "Select: Column Differences".

### Custom functions

- **They compute everywhere now** — custom functions from `functions.lua` used to be evaluated only by the desktop app, and only on a full recalc: the CLI, `vgrid serve` and therefore agents over MCP reported them as unknown, and in the desktop an edit to a function's input left the cell stale until F9. A process-wide handler is now installed by both the desktop app and the CLI and consulted by every recalc path, including the incremental one after an edit or an agent op. The session host itself remains Lua-free.
- **`=LUA(code, args…)`** — a cell whose formula is a Lua chunk. The code is the first argument and the remaining arguments are the chunk's inputs, visible as `args[1]`, `args[2]`, … with `args.n`, so dependencies are exact. It runs in the same read-only sandbox as a custom function and returns a scalar or a table that spills. For now the code is typed as a formula string with quotes doubled; a proper multiline editor is the next step.
- **Table returns spill** — a Lua custom function may now return a table. A sequence of scalars spills as a column, a sequence of sequences as rows of columns, ragged rows are padded, and a result over 100,000 cells is refused. A `#SPILL!` collision behaves as it does for built-in array functions. Previously any table return was `#LUA! unsupported return type`.
- **Names like `TAX2024` now work** — a custom function whose name reads like a cell reference (letters then digits) was tokenised as one, and `=TAX2024(1)` silently became a reference to cell TAX2024 with the argument list dropped. A reference-shaped name followed by `(` is now a call, as in Excel.

### Engine

- **Quotes inside formula strings round-trip** — the formatter has always written a quote inside a string as `""`, but the tokenizer read the first quote as the end of the string, so a formula such as `="say ""hi"""` could not be parsed back after any rewrite or reload. Doubled quotes now read as one quote, as in Excel.

- **Spill lifecycle during a recalc** — a formula that read a cell inside an array's spill area read it before the array was placed and showed a stale value until the next recalc; an array that shrank to a scalar, empty or error left its old receivers on the sheet; a `#SPILL!` stayed on a cell after the obstruction was removed; and readers of a blocked parent kept the array's first value instead of `#SPILL!`. Built-ins mostly hid these because the insert path spills eagerly; a custom function's spill only exists at recalc time. The ordered recalc now retires old extents, clears resolved collisions, and re-evaluates the readers of every cell it touched, including `INDIRECT` and `OFFSET` readers the dependency graph cannot see, for as many rounds as a chain of arrays needs, and reports if the bound is reached.

### Scripting

- **Lua memory limit** — a script, whether a custom function, an `=LUA` chunk, a console command or an AI script, may allocate up to 128 MiB. Beyond that it stops with an error instead of taking the app down with it. Instruction and time limits were already in place.
- **`sheet:delete_rows(at, count)` and `sheet:clear_cell(row, col)`** — new sheet API for AI Lua scripts. Both use the source sheet's coordinates as they were when the script ran, and row deletions are applied after every cell write in the same script.
- **AI Lua Apply is one atomic, verified commit** — the preview is materialised on a copy of the workbook, checked against the sheet's revision and contents again at Apply time, and swapped in as a single step. A preview whose source sheet has changed since is refused with "Re-preview the script first" rather than being redirected to a new sheet. Applying a script that deletes rows is refused while the sheet is sorted or filtered. Undo reverts the whole applied plan at once, and Apply no longer appends a Run Log entry.

### Editing

- **Composing input methods** — Korean, Japanese, Chinese and dead-key layouts now compose inside the cell editor. Typing `g k s r m f` on a 2-Set Korean keyboard lands `한글` (two syllables) instead of six separate jamo, which could not be repaired afterwards. Provisional text is shown in the cell and the formula bar while a syllable is being composed, and the input method's candidate window is anchored to the active cell. Committed text still goes through the normal typing path, so `=` entry, reference picking and autocomplete behave the same for every layout. Contributed by PLUTO-NIX in #15.
- **Hangul in the bundled symbol font scope** — the symbol-font build now excludes Hangul the way it excludes the other CJK blocks, so source files that mention Korean no longer fail the font-scope test.

## 0.31.0

### Keyboard

- **Excel ribbon sequences** — `Alt, W, V, G` toggles gridlines, and `Alt, H, C, P` copies the selected range to the system clipboard as a PNG picture. Copy as Picture includes off-screen cells and preserves gridlines, fills, borders, alignment, and common font formatting.
- **Vim mode operators** — `x`, `y` and `p` cut, copy and paste the selection in normal mode, matching `Ctrl+X` / `Ctrl+C` / `Ctrl+V`.

## 0.30.0

### Desktop Integration

- **New app icon** — the quadrant-and-diamond mark, now consistent across macOS, Windows and Linux. The artwork previously existed only as macOS iconsets while every other surface still carried the old placeholder.
- **Window identity on Linux** (#13) — windows now advertise an `app_id` on Wayland and `WM_CLASS` on X11, so compositors can match the window to its icon and rules like `class:visigrid` work in Hyprland and sway. Flatpak builds claim their own `FLATPAK_ID`.
- **Windows are named the moment they open** — a fresh window is titled `Book1 — unsaved — VisiGrid` immediately, instead of sitting untitled in alt-tab, the taskbar and the window switcher until its first edit.
- **Default-app registration on macOS** now calls Launch Services directly with the running app's bundle ID, so Homebrew and App Store builds each register themselves. `.sheet` and `.vgrid` map to their own exported UTIs rather than both claiming `.sheet`'s.
- **Hide VisiGrid / Hide Others / Show All** in the app menu, with the standard `cmd-h` / `cmd-alt-h` bindings.
- Files opened from Finder via `file://localhost/...` now resolve correctly, and `.vgrid` loads through the native reader.

### Reliability

- **No more silent data loss on close or quit.** The red traffic light and system Close destroyed dirty windows with no prompt — gpui answers yes to `windowShouldClose` when no callback is registered. Every window now installs a close guard, and Quit walks all open windows, surfacing a save prompt for each dirty one until everything is saved, discarded, or the quit is cancelled.
- **Ask AI and hub sign-in no longer block the UI thread.**

### Performance

- **Per-edit recalculation orders only the dirty subgraph** instead of sorting the whole sheet on every edit.
- **Recalc now reports which cells it re-evaluated**, so callers mirroring the document no longer have to re-read and diff the entire workbook after every keystroke.
- Keystroke and workbook-phase timing are measured separately.

### Cloud Sync

- **Uploads the visigrid-json representation rather than the SQLite file.** Blobs are sniffed by content, since the key's extension can lie after a cross-client save; older clients stay on the previous path.

### macOS / App Store

- gpui now builds from the VisiGrid fork with private CGS blur APIs removed, for App Store review compliance.
- License menu entries appear only in commercial builds; shipped OSS builds never consult a license.

## 0.28.1

A data-loss fix for sheets that use custom functions. If you use them, this
release matters; if you do not, nothing here affects you.

### Fixed

**A sheet using a custom function lost its computed values on every round
trip.** The desktop app loads `functions.lua`. Nothing else does — not the CLI,
which never has, and not the browser, where the toolchain cannot currently
produce a Lua at all. So `=ACCRUED_INTEREST(1000,0.05,90)` recomputed to
`Unknown function` and that string was written back over the `12.33` that had
been there.

This was reachable from two directions that turned out to be one code path.
`vgrid convert -f json-full -t json-full` corrupted any file containing a custom
function, and `convert` is also what runs on every save from the web app — so
the server-side data loss and the CLI data loss were the same bug in the same
place.

Both the `visigrid-json` and `.sheet` loaders now keep a stored value when the
formula calls a function this build has no definition for. It is deliberately
narrow, and the tests cover each way it could have been too broad:

- only for `Unknown function` — a `#DIV/0!` is an answer this engine can
  produce, and preserving a stale number over a real error would be worse than
  the original bug
- only when the stored formula still matches, so nothing carries across an edit
- only where a value already existed; nothing is invented
- a stale value for a formula this build *can* compute is still discarded —
  `=SUM(1,2)` stored as `999` still comes back as `3`

The formula itself is never touched, so a build that does have the definitions
recomputes and overwrites what was kept. This keeps a value alive; it does not
pin one.

**Files already damaged by this are mostly recoverable.** The formula was never
the thing that got overwritten, so opening an affected file in the desktop app
with your `functions.lua` present will recompute those cells normally.

**Custom functions now apply when a file is opened, not only after pressing
F9.** Opening a `.sheet` containing a custom function showed `Unknown function`
in every such cell until somebody pressed F9 — the load path called recompute
directly with no handler, seconds after the app had loaded `functions.lua`.
This also defeated the loader fix above: the loaders kept the values they could
not recompute, and then this second pass recomputed without the definitions and
threw them away again.

### Changed

Cells whose value was kept rather than recomputed are now marked
`stale_custom_fn` on the wire. A kept value came from a build that could compute
the formula, and its inputs may have moved since, so it does not necessarily
follow from the cells around it — handing that back with no sign would be the
same invisible wrongness the fix exists to avoid, just relocated. A recomputed
cell carries no marker at all rather than a false one, so presence means
something.

Nothing consumes the marker yet. The desktop should recalculate those cells on
open, and a viewer should mark them. Until then it is a record rather than a
mechanism, which is worth stating plainly.

## 0.16.0

### `vgrid serve` — your workbook, no window required

Host a workbook headless: the engine and the session server, with nothing on screen.

```bash
vgrid serve budget.sheet --autosave 30
```

Everything that can talk to a VisiGrid window can talk to a served session, unchanged: `vgrid mcp` (AI agents), `vgrid apply`, `inspect`, `view --follow`. Paired credentials work as-is — approve a client once in the GUI and it's authorized for headless sessions too; new pairing requests prompt on the serving terminal. Serve `.sheet`, visigrid-json, or `.xlsx` (read-only unless `--save-as`), start empty with `--new`, and persist via `--autosave`, Ctrl+C, or the new **`vgrid save`** command — the protocol gained a `save` operation, so agents and scripts can checkpoint a served workbook remotely.

This is the answer to a question native spreadsheets have never had a good answer for: how does a spreadsheet do work when no one has it open?

### visigrid-json carries everything now

Conditional formatting rules, data validations, filter/sort state, and charts now travel through the interchange format — and survive recalculation round-trips (including server-side recalc) instead of being stripped. All additive: existing documents and older readers are unaffected.

### Protocol

- New additive `save` / `save_result` messages, with golden vectors.
- Fixed: server errors without a request id (e.g. malformed-message rejections) were unparseable by CLI clients.

### Internals

The session server and its request handlers now live in a dedicated `session-host` crate shared by the GUI and `vgrid serve` — one implementation, two hosts — and the historical duplicated protocol-type copy is gone. Large-file refactors in the GUI and CLI (pure moves, no behavior change).

## 0.15.0

### For spreadsheet purists

Three of the most-requested features Excel and Sheets have never shipped:

- **Problems panel (F10)** — every formula error in the workbook (`#DIV/0!`, `#REF!`, `#CYCLE!`, unknown functions…) in one list: grouped by sheet, click a row to jump to the cell. Lives alongside the Lua console and Terminal in the bottom panel.
- **Paste values by default** — a setting Excel users have begged for for decades: flip `Paste Values by Default` in the command palette and Ctrl+V stops destroying your formatting. Full paste stays one step away in Paste Special → All.
- **Center Across Selection, findable** — center a title over several columns *without merging*, so sorting, filtering, and formulas keep working. Now in the command palette (as a toggle) and the Format menu — along with Align Left/Center/Right, all palette-searchable for the first time.

### Merged cells now match Excel

Reading a hidden cell inside a merged region now returns empty, exactly like Excel: `=B1` with A1:B1 merged returns empty, agreeing with `=SUM(A1:B1)` for the first time. Previously single-cell references redirected to the merge origin while ranges didn't — an inconsistency we've removed. **This can change results on sheets that referenced merged interiors directly.** The full merged-cell contract is now documented in `docs/merge-semantics.md`.

### visigrid-json v2 — workbooks, layout, and styling

The stable JSON interchange grows up:

- **Workbook form** (`"version": 2`): multi-sheet documents with `active_sheet`, used as canonical storage by [app.visigrid.app](https://app.visigrid.app). Older readers reject v2 loudly instead of silently reading one sheet.
- **Layout side-car**: column widths, row heights, and frozen panes now travel with the data.
- **Borders and text wrap** round-trip per cell.
- `vgrid convert blob.json -f json-full -t json-full` is a full-fidelity recompute — every sheet, layout, and the active-sheet index preserved, all formulas recalculated. `--sheet <name|index>` extracts a single sheet from workbook documents.

### The engine, everywhere

New `visigrid-engine-wasm` crate: the entire formula engine compiles to ~140 KB gzipped of WebAssembly. It already powers the "engine-verified" chip on app.visigrid.app — every save is recomputed by the same Rust engine that runs this desktop app, in your browser, and any divergence is flagged. Internal timing now cfg-gates to support wasm32 with native behavior byte-identical.

## 0.14.0

### VisiGrid is now an MCP server

Any MCP host — Claude Code, Claude Desktop — can drive a live VisiGrid window:

```
claude mcp add visigrid -- vgrid mcp
```

That's the entire setup. The first time an agent touches your spreadsheet, VisiGrid asks — a pairing dialog names the client and waits for your click. Approval issues a credential that survives restarts; revoke any client at any time with `vgrid pair --revoke <name>`. No tokens, no config files, no copy-paste.

Five tools: `list_sessions`, `get_workbook`, `read_range`, `write_cells`, `set_format`. Every agent edit renders immediately in your window, lands in your undo history as a single step per batch, and respects optimistic concurrency — an agent can't silently clobber cells you're editing.

- **Pairing** — `vgrid pair` (+ `--list`, `--revoke`) manages access from the terminal; `VISIGRID_SESSION_TOKEN` still overrides for CI.
- **Session server on by default** — the control socket is inert until you approve a client, so it now starts with the GUI. Opt out with `--no-session-server`.

### Session protocol hardening

The write path behind the MCP surface (and `vgrid apply`) got a correctness pass:

- Every ops batch is validated up front against the real grid bounds and sheet list — out-of-range writes are rejected with precise errors instead of silently creating unreachable cells, invalid sheet indexes error instead of redirecting to whatever sheet you're viewing, and `atomic` is now enforced by construction.
- `set_number_format` and `set_style` ops are implemented (they previously reported success without doing anything): named formats (`currency:2`, `percent:1`, …) or raw Excel codes, applied per-cell with full undo.
- Inspect requests validate the same way, and range reads are capped at 65,536 cells per request.
- Protocol requests are served immediately even when the window is unfocused or in the background (previously they could stall until the next repaint).

### CLI fixes

- `vgrid inspect B3` inspected the wrong cell (row/column swapped) and `vgrid view --range` rendered a transposed window — both fixed.
- `vgrid apply` sessions authenticate with the paired credential automatically.

## 0.13.0

### Conditional Formatting is complete

v0.12.0 introduced typed conditional formatting rules with live preview. This release finishes the feature:

- **Rules panel** (`Format → Manage Rules…` or the command palette): every rule on the sheet listed in the typed syntax — toggle on/off, reorder precedence (later rules win), edit in place with live preview, delete. No modal dialogs, and every change is a single undo step.
- **Inspector answers "why is this cell styled?"**: the Format tab lists each rule covering the active cell with its predicate resolved to that cell's coordinates (`=A1>100` reads as `=A7>100` on row 7), its style, and whether it matched — plus a one-click jump to the rules panel.
- **Performance**: rule evaluation is cached per cell and invalidated on edits or rule changes — heavy predicates (COUNTIF over large ranges) no longer re-evaluate every frame.

### CLI

- **`vgrid convert -t xlsx`** — full-fidelity XLSX export (formulas and formats preserved), to a file or streamed to stdout for pipelines. `--where`/`--select` filters compose (filtered exports are value-only, like the CSV writer).
- **`visigrid-json`** — a new stable, versioned JSON interchange format carrying values, formulas, formats, and merges: `vgrid convert model.xlsx -t json-full`. Built for scripts and services that round-trip sheets through the engine; formulas are always recomputed on import.
- Fixed `-t sheet -o out.sheet` erroring even when an output path was given.

## 0.12.2

### Selection & editing fixes (field-reported)
- Fixed overflowing text rendering **bold/doubled** inside selections (two render layers both drew it)
- Fixed the **doubled selection edge** — a gridline no longer draws beside the selection border or pokes past its corner
- **Excel-parity text overflow**: selecting a cell no longer clips its spilled text; the full text renders over the selection highlight, exactly like Excel
- **Ctrl+A + Delete is instant**: clearing a selection now costs proportional to your actual data, not the selection area (select-all + Delete previously walked 16.7M coordinates and could hang for seconds)

### Lua console
- Errors no longer leak internal paths — they now read `console:1: syntax error near ...`
- Output history is bottom-anchored (terminal style) with syntax-highlighted command echoes
- Statements run silently; only expressions echo results (like Lua's own REPL)
- CLI compatibility: scripts written for `vgrid sheet apply --lua` (bare `set()`/`clear()`/`style()`) now run in the console — exact aliases where semantics match, graceful one-time notes where they don't

### CLI
- **Fixed `vgrid` failing to launch on macOS** when Homebrew's openssl@3 wasn't present (or failed code-signature validation): OpenSSL is now statically linked. No runtime TLS dependencies.

## 0.12.1

- Fixed: the macOS app bundle now reports its actual version in About / Get Info. A hardcoded value in Info.plist had silently defeated version stamping since v0.6.0, so every DMG from 0.6.0 through 0.12.0 self-identified as 0.6.0. Stamping is now done by key name with a build-time verification so it can't silently regress.

No functional changes — this is v0.12.0 with a correct version stamp. See the [v0.12.0 notes](https://github.com/VisiGrid/VisiGrid/releases/tag/v0.12.0) for the conditional formatting release.

## 0.12.0

### Conditional Formatting (experimental)
Formula-first, menuless: select a range, run **Add Conditional Format Rule** (command palette or Format menu), and type a rule — no dialogs to click through, no limit on rule count.

```
=A1>100 -> warning
=$C1="overdue" -> bold, fg=#B71C1C, bg=#FDE2E2
=ISBLANK(A1) -> like(Z1)
```

- The grid **previews matches live while you type**, with a match count in the dialog — see the result before you commit
- Styles: named presets (`good`, `bad`, `neutral`, `note`, …), inline properties (`bold`, `bg=#RRGGBB`, `fg=#RRGGBB`), or `like(A1)` to copy a template cell's formatting
- Predicates are real formulas with Excel-style relative anchoring (`$` behaves as you expect)
- Rules are undoable, persist in the file, and shift correctly when rows/columns are inserted or deleted
- Feedback welcome — the rules management panel (edit/reorder existing rules) is coming next

### Excel muscle-memory fixes
- **Smart Ctrl+A**: first press selects the current data region, second press selects the whole sheet
- **Safe multi-selection editing**: Enter/Tab commit only the active cell; applying a value to the whole selection is now exclusively Ctrl+Enter — a stray keystroke after Ctrl+A can no longer overwrite your data

### Platform
- **Updated to the current GPUI generation** (Zed v1.12.0) — brings months of upstream Wayland and rendering fixes. If you saw window flickering on Sway/wlroots, update your compositor (the fix landed in wlroots) and this release — the combination should resolve it (#5)
- Rust toolchain now pinned (1.95.0) for reproducible builds

## 0.10.0

### Cloud Sync

- **Auto-sync to cloud** — Sign in and move any sheet to cloud. After every save, the file is automatically uploaded to your VisiHub account. No manual "Save to Cloud" button needed.
- **Status bar indicator** — Shows sync state: `Synced`, `Syncing...`, `Offline`, or `Error`, along with your account name. Click to open the sheet in your browser.
- **Open Cloud / Move to Cloud** — New menu items under File (Alt+L / Alt+M) to open cloud sheets or move a local file to cloud.
- **Non-guessable sheet URLs** — Cloud sheets use random public IDs instead of sequential numbers.

### UI Polish

- **Formula bar redesign** — Elevated surface, `ƒ` symbol prefix, flat name box, accent color editing indicator.
- **Autocomplete popup** — Width now matches the formula bar, height capped to 8 rows.

### Bug Fixes

- **Fix paste splitting formatted numbers** — Pasting values like `1,234.56` no longer splits on the comma delimiter.

## 0.9.6

### Reconciliation Engine

- **Composite control type** — Run multiple recon configs as a single logical unit with a unified verdict. Enables daily-close workflows (e.g., `stripe_qbo` + `stripe_mercury` + `clearing_qbo`) via `.composite.toml` configs. Includes `--fail-fast` flag, per-step status tracking, and `exit_code` in JSON output for downstream ingestion.
- **Settlement classification** — Recon results now include settlement state (matched/pending/stale/error) based on SLA windows and a configurable clock role. Stale items exit with code 61, preserving warn as a first-class signal.
- **DerivedOutputs contract** — Recon results include a `derived` section with typed dataset slots (payout rollup, clearing delta, revenue roll-forward) for computed analyses.

## 0.9.4

### New features

- **Generic HTTP fetch adapter** — `vgrid fetch http` connects any REST API that returns JSON. A mapping file tells VisiGrid how to extract the 9 canonical columns from each JSON item. Supports cursor and offset pagination, date format conversion, value mapping, and transforms (`dollars_to_cents`, `upper`, `lower`, `cents`).
- **Signed request fingerprinting** — `vgrid fetch http --fingerprint <path>` emits a signed JSON sidecar recording the request URL, auth method, date range, mapping file hash, and output CSV hash. Uses the existing Ed25519 + BLAKE3 `SignedEnvelope` infrastructure for tamper-evident audit trails.

### Improvements

- Recon template labels are now formulas so they survive `vgrid fill --clear`
- Summary amounts display in dollars (divide by 100 from `amount_minor`)
- New 3-way `stripe-qbo-mercury-recon.sheet` template builder

### Bug fixes

- Fix QBO deposit fetch: filter by account client-side when the API doesn't support server-side filtering
- Fix QBO fetch: client-side filter for non-queryable ref fields

## 0.8.0

- **Stripe adapter: emit synthetic fee rows** — Stripe's Balance Transaction API embeds processing fees as a field on each charge rather than as separate balance transactions. The adapter now emits a synthetic fee row for each transaction with a non-zero `fee` field, making payout-group rollups balance correctly (`charges + fees + payout = 0`). Transactions already typed as `stripe_fee` or `application_fee` are skipped to avoid double-counting.
- **`vgrid sheet inspect --value`** — New flag that prints just the cell's display value for a single-cell target, replacing the need for `jq` or other JSON parsing in CI pipelines. Errors on ranges or when combined with `--json`/`--ndjson`.
- **Period-aware date filtering for recon templates** — Settlement matching and rollup integrity checks now gate on a Period Start cell (`summary!B42`), so buffer-period payouts from a widened Stripe fetch window are excluded from pass/fail checks. When the cell is empty the filter is a no-op, preserving backward compatibility.
- **Balance check removed from overall verdict** — The Stripe balance check is inherently non-zero for date-windowed views due to unsettled charges at period boundaries. It remains visible in the summary but no longer contributes to the PASS/FAIL verdict.

## 0.7.9

- **Fix AI CLI detection when launched from desktop entry** — AI commands ("Build Model with Lua", "Explain Selection", etc.) now find `claude`, `codex`, and `gemini` even when VisiGrid is launched from a `.desktop` file. The app now probes nvm, fnm, volta, `~/.local/bin`, and Homebrew paths in addition to the process PATH.
- **Upgrade Stripe-Mercury recon to forensic audit** — Enhanced the Stripe-Mercury reconciliation template with forensic audit capabilities and fixed the Mercury CSV adapter.
- **Fix AUR checksum mismatch on updates** — The release script now verifies CDN consistency by downloading the tarball twice and comparing checksums before publishing to AUR, preventing the recurring "FAILED validity check" errors.

## 0.7.6

### Integrated Terminal Panel
- **PTY terminal** built into VisiGrid (Ctrl+\`) — run CLI commands without leaving your spreadsheet
- **Drag-and-drop CSV files** onto the terminal to auto-generate `vgrid peek` (1 file) or `vgrid diff` (2 files) commands
- Smart key column guessing for diff commands based on CSV headers
- Files are copied into the workspace with collision-safe naming
- Resize, maximize, scroll, and Ctrl+Shift+C/V for copy/paste

### Structured Diff Results View
- **"Open Diff Results"** in the Command Palette parses `vgrid diff` JSON output into a proper spreadsheet sheet
- Color-coded rows: amber for differences, gray for only-left/only-right
- Provenance header: source files, workspace path, and timestamp on every report
- Summary section with row counts, match stats, and key column
- Detail section with Status, Key, Column, Left Value, Right Value, and Delta columns
- Handles up to 50,000 detail rows with truncation notice
- Re-running replaces the existing "Diff Results" sheet

### CLI: Data Fetch Commands
- **`vgrid fetch stripe`** — pull Stripe balance transactions into canonical CSV
- **`vgrid fetch mercury`** — pull Mercury bank transactions into canonical CSV
- Shared fetch infrastructure for adding new data sources
- **Stripe ↔ Mercury reconciliation template** with automated tests

### Reconciliation Workflow
Drop two CSV exports onto the terminal, hit Enter, then Command Palette → Open Diff Results. That's a complete reconciliation pipeline — from raw bank/payment data to structured, filterable, exportable results — in under 30 seconds.

## Releases without recorded notes

The following versions shipped between 0.7.4 and 0.31.0 with no entry here and no notes on their GitHub release: 0.29.0, 0.28.0, 0.27.0, 0.26.0, 0.25.1, 0.25.0, 0.24.0, 0.23.0, 0.22.0, 0.21.0, 0.20.0, 0.19.0, 0.18.0, 0.17.0, 0.11.0, 0.10.1, 0.9.9, 0.9.8, 0.9.7, 0.9.5, 0.9.3, 0.9.2, 0.9.1, 0.9.0, 0.8.3, 0.8.2, 0.8.1, 0.7.8, 0.7.7, 0.7.5. Their changes are in the git history between the adjacent tags.

## 0.7.4

### Data Import

- **Comma-formatted number parsing** — pasting or typing values like "5,369.89", "$1,234.56", "(500)", or "-17,616.16" now correctly produces numeric cells instead of text. Supports US-style thousands separators, currency prefix, and parenthesized negatives. Strict grouping validation rejects ambiguous input like "ACME, Inc." or "1,23".

### Editing

- **Backspace quick-edit for text cells** — pressing Backspace on a single text cell in Navigation mode now enters Edit mode and deletes the last character, enabling quick corrections without reaching for F2 first. Multi-cell selections, numbers, formulas, and empty cells retain standard clear behavior.
- **F2 toggles edit mode** — F2 now acts as a binary toggle: Navigation → Edit (cursor at end), Edit → Navigation (discard changes, same as Escape). Formula mode Caret/Point toggle is unchanged.

## 0.7.3

### Lua Script Persistence

- **Persistent scripts** — Lua scripts can now be attached to .sheet files, stored in project directories (`<project>/.visigrid/scripts/`), or installed globally (`~/.config/visigrid/scripts/`). Resolution order: attached → project → global, with shadowing.
- **Content-addressed scripts** — every script identified by `sha256(source)`. Enables deduplication, tamper detection, and Hub verification.
- **Capability enforcement** — scripts declare capabilities (`sheet.read`, `sheet.write.values`, `sheet.write.formulas`). The sandbox enforces declared capabilities at runtime — no bypass mode. Console gets explicit `all_sheet_caps()`, not a backdoor.
- **Run records** — every script execution produces a run record with full source snapshot, before/after fingerprints, diff hash, structured origin tracking, duration, and cells read/modified. Run records are stored in the .sheet file alongside the data.
- **Canonical diff hashing** — typed `PatchLine` struct with explicit kind (value/formula), old/new as canonical engine strings, sorted deterministically. NDJSON with alphabetical keys. GUI and CLI share the same construction, sorting, and hashing logic.
- **Schema v7→v8** — new `scripts` and `run_records` tables with indexes. `save_workbook_full()` atomically saves cells + scripts + run records.
- **Console history persistence** — JSONL format, crash-safe per-execution.

### CLI

- **`vgrid scripts list`** — list available scripts (attached, project, global) with origin, capabilities, and hash. `--json` for structured output.
- **`vgrid scripts run`** — execute a named script against a .sheet file. `--plan` for dry run, `--apply` to modify. Produces a run record with fingerprint provenance.
- **`vgrid runs list`** — list run records from a .sheet file with pagination (`--limit`, `--offset`).
- **`vgrid runs show`** — show full details of a specific run record.
- **`vgrid runs verify`** — recompute script hash and run fingerprint from stored data. Exit 1 on tamper. Verifies all records or a specific `--run-id`.
- **`vgrid diff --export`** — export rows by status to CSV files. Repeatable: `--export only_left:/tmp/unmatched.csv --export matched:/tmp/matched.csv`. Exports are written before exit code decisions, so files always exist if requested.
- **`vgrid diff --export-side`** — control which columns appear in exports: `left` (default, feedable into next diff pass), `right`, or `both` (metadata prefix + left + `right_`-prefixed columns). Ambiguous rows in `both` mode expand to one row per candidate.
- **`vgrid convert --rename`** — rename header columns before output. Comma-separated `OLD:NEW` pairs. Renames apply before `--where` and `--select`, so new names flow through the pipeline. Designed for schema alignment before `vgrid diff`.
- **`vgrid diff` trust guards** — `--compare` with a named column now verifies the column exists on both sides when headers are present. Error includes a `fix:` line with exact `vgrid convert --rename` syntax. Positional specs (`B`, `2`) bypass the guard.
- **`--contains-column` error fix** — error message now shows right-side column names (was incorrectly showing left-side columns).
- **Colon syntax fix** — `sheet:method()` now works in CLI (was passing table as first arg).
- **Project dir fix** — project script directory resolution no longer double-nests `.visigrid/scripts/`.

### Desktop App

- **Always-on capability enforcement** — `DynOpSink` enforces capabilities for all Lua execution paths (console, script view, debugger).
- **Run record assembly** — console writes produce run records with provenance tracking.

### Docs

- **Agent reconciliation playbook** — two-pass reconciliation pattern with `--export` for pipeline chaining, schema alignment with `--rename`, and flag reference table.
- **`diff --export` reference** — export side semantics, CSV schemas, and chaining examples.
- **`convert --rename` reference** — usage, order of operations, and schema alignment examples.

## 0.7.2

### Script View

- **Full-panel script editor** — Cmd+Shift+E (Ctrl+Shift+E on Windows/Linux) opens a syntax-highlighted Lua code editor in place of the grid. Line numbers, cursor highlight, virtual scroll, Ctrl+Enter to run. Content persists independently of the REPL input.
- **Reusable TextBuffer** — extracted shared text editing primitive (cursor movement, insert/delete, cached tokenization, cached line offsets) used by both the REPL and Script View. Eliminates code duplication and ensures consistent editing behavior.
- **Performance** — binary search for token lookup in the render path (O(log N) instead of O(N) per line), cached line offsets for O(1) cursor up/down, zero per-frame Vec allocations for line rendering.
- **CRLF normalization** — insert and paste automatically convert \r\n and lone \r to \n.
- **Unicode safety** — cursor up/down snaps to char boundaries, preventing panics on multi-byte characters.

### Lua Console

- **Mini code editor** — REPL input upgraded from single-line to a 12-line syntax-highlighted editor with line numbers, cursor navigation (arrow keys, Home/End, Ctrl+Home/End), and scroll.
- **Grouped output blocks** — each script execution produces a collapsible group with echoed input, output, stats, and errors.
- **Expand button** — opens the Script View from the console, copying multi-line REPL input to the script buffer.
- **Clipboard support** — copy, cut, and paste work in both REPL and Script View.

### CLI

- **`vgrid hub publish`** — publish .sheet files to VisiHub with fingerprint-based idempotency. Skips upload when content hasn't changed.
- **`vgrid pipeline publish`** — end-to-end CSV/XLSX to verified snapshot workflow. Source metadata (fingerprint, stamp, checks, notes) attached to revisions.
- **`vgrid sheet inspect` for foreign formats** — inspect .xlsx, .csv, and .tsv files directly without `vgrid convert`. New `--format`, `--headers`, and `--delimiter` flags.
- **`vgrid peek` fixes** — fixed crash in headless/CI environments with TTY auto-detection. `--tui` now conflicts with `--plain`/`--shape`. TTY behavior documented in `--help`.

### Bug Fixes

- Fixed locked feature panel crash (`cx.entity().read(cx)` during render).
- Fixed cycle banner not showing after cell edits and Lua scripts.

## 0.7.1

### CLI

- **`vgrid peek` xlsx/ods support** — peek now opens Excel (.xlsx) and OpenDocument (.ods) workbooks using calamine import. Shows cached cell values by default (fast); `--recompute` flag triggers full engine recalc. Multi-sheet navigation with `--sheet` (name or index).
- **Unified safety caps** — all peek formats (csv, tsv, sheet, xlsx, ods) now enforce the same 200k row guard with `--max-rows 0`. Cell-count guard (10M cells) for xlsx/ods prevents catastrophic allocation from "used range" formatting artifacts. `--force` overrides both.
- **Multi-sheet hint** — when `--sheet` is not specified on a multi-sheet workbook, peek prints available sheet names to stderr.
- **Bbox filtering** — xlsx/ods bounding box computed from non-empty cell values only, ignoring format-only cells that inflate the used range.

### Docs

- **peek.md rewrite** — format support table, multi-sheet behavior, safety limits, xlsx shape output examples.
- **Agent patterns** — new "Quick file inspection" section in agents.md with peek patterns and peek vs `sheet inspect` guidance.

### Housekeeping

- Updated installer URLs to `get.visigrid.app/install.sh`.
- Updated homebrew-tap submodule and dispatch repo name.
- Removed deferred array-semantics spec.
- 8 new integration tests for peek safety caps.

## 0.7.0

### Lua Debugger

- **Debug panel UI** — source pane with gutter breakpoints (click to toggle, F9 at paused line), current-line highlight, call stack with frame selection, and variables pane with lazy tree expansion (locals, upvalues, nested tables). Controls bar with Continue (F5), Step Over (F10), Step In (F11), Step Out (Shift+F11), Stop (Shift+F5).
- **Debug session backend** — background thread with its own Lua VM, hook-based pause/resume, breakpoint/stepping support, variable inspection per frame, and table expansion. Timeout and instruction limits exclude paused time.
- **Console debug integration** — Run and Debug tabs in the Lua console. Shift+Enter or F5 starts a debug session. Two-pass event pump streams output, pause snapshots, and completion results. Completed sessions apply ops as a single undo group.
- **Production hardening** — frame_index in VariableExpanded prevents race conditions on frame switch, debug output ring buffer (10K cap) prevents unbounded memory, viewport_lines recomputed every frame for stable scroll across resize/maximize.

### Lua Console

- **Redesigned console panel** — tab bar with Run/Debug tabs, toolbar with Clear, Maximize/Restore, and Close buttons. Viewport-relative max height (60% of window). Empty-state hint that disappears when output exists.
- **Pro gating** — Debug tab gated by `lua_tooling` feature flag (REPL stays free). Locked panel with skeleton preview and CTA for non-Pro users.

### CLI

- **Multi-sheet inspect** — `--sheet` (index or name), `--sheets` (list mode), `--non-empty` (sparse output), `--ndjson` (streamable). `convert --sheet` now works for .sheet and .xlsx.
- **diff --match contains** — `--contains-column` for substring matching, `--no-fail` for agent-friendly exit semantics, `KeyTransform::Alnum` for fuzzy key normalization.

### UI Polish

- **Panel toggle icons** — status bar icons for Inspector, Profiler, and Console with tooltips.
- **Save As defaults to .sheet** — imported files (xlsx, csv) now suggest `.sheet` extension to prevent format confusion.

### Advanced Transforms (0.6.9)

- **Transform pipeline** — Pro-gated column transforms with diff preview and history filter.
- **Ungated Lua runtime** — mlua always compiled, Lua REPL available to all users.

## 0.6.8

- **Performance Profiler panel** — debug recalculation bottlenecks with phase timing (invalidation, topo sort, eval, Lua), hotspot analysis, cycle detection, and heuristic classification. Ctrl+Alt+P to toggle.
- **Visible-but-locked Pro features** — inspector panel now shows skeleton previews and "Request Early Access" CTAs for locked Pro functionality instead of hiding features entirely. Reusable `LockedFeaturePanel` component.
- **Trial scaffolding** — local-only 14-day trial infrastructure with explicit feature allowlist. `is_feature_enabled()` now checks dev bypass, real license, and active trial in unified flow.

## 0.6.7

### Cross-Sheet Formula Navigation

- **Cross-sheet formula navigation** — when editing a formula referencing another sheet, arrow keys jump to that sheet to edit references, then return to origin. F2 correctly toggles between caret and point modes.
- **Fixed cross-sheet formula evaluation** — SUMIF, COUNTIF, AVERAGEIF, VLOOKUP, HLOOKUP, MATCH, INDEX, and XLOOKUP now read from the correct sheet instead of the formula's home sheet.

### VisiHub CI Integration

- **`vgrid login` and `vgrid publish`** — connect spreadsheets to VisiHub for versioned verification in CI pipelines. TTY-aware output: JSON when piped, human text when interactive.
- **`vgrid fill`** — load CSV into .sheet template with strict financial parsing (rejects currency symbols, commas, malformed decimals, formula injection).
- **`vgrid peek .sheet`** — interactive multi-sheet TUI viewer with Tab/Shift+Tab for sheet navigation and cell formula display in status bar.
- **`--assert-cell` on publish** — client-attested cell assertions with engine metadata and tolerance for model verification in CI.
- **Check policy system** — `--reset-baseline` flag, `check_policy` with warn severity level, CLI schema contract validated via golden tests.
- **Save Changes dialog** — keyboard focus trapping with Tab/Shift+Tab for button cycling.

## 0.6.6

- **Persist hidden rows and columns** — hide/unhide via Ctrl+9/0 (rows), Ctrl+Shift+9/0 (unhide). Hidden state is per-sheet, undoable/redoable, and skipped during rendering. Schema v6→v7 migration.
- **Fixed comma formatting** — `format_with_commas()` now places commas correctly (`$1,234.56` was `$,1234.56`).
- **Keyboard Parity v1 (Windows/Linux)** — complete Excel-compatible shortcuts: Alt+Enter for newline in cell, Shift+F10 for context menu, F6 for pane cycling, Ctrl+Alt+=/- for zoom, Ctrl+Shift+L for AutoFilter, Alt+F11 for Lua Console, Ctrl+Shift+* to select current region, Ctrl+9/0 to hide/unhide rows.

## 0.6.5

- **CLI binary renamed to `vgrid`** — shorter, easier to type.
- **Background CSV/TSV import** — large files import on background thread with delayed-overlay pattern. Fixed unnecessary 1.9GB buffer clone.
- **Cell Styles dropdown** — "Styles" button in format bar with presets for Normal, Error, Warning, Success, Input, Total, Note.

## 0.6.3

### Iterative Calculation & Cycle Handling

- **Iterative calculation (Jacobi iteration)** — resolve circular references with max iterations and convergence tolerance. Three-phase evaluation: upstream → SCC iteration → downstream topo sort. Non-converged cells get #NUM!.
- **Empty formula arguments** — formulas can now omit arguments (e.g., `=IF(a,b,)`) via Expr::Empty with proper coercion.
- **Blank cell semantics** — formula refs to empty cells return Empty instead of Number(0), fixing comparisons.
- **NORMSDIST / NORM.S.DIST** — normal distribution CDF/PDF.
- **SUMPRODUCT** — multiply corresponding cells across equal-shaped ranges and sum products.
- **Freeze Cycle Values** — XLSX imports with circular references freeze values instead of destroying formula ASTs.
- **Cycle state UX** — dismissible top banner, clickable ITER/FROZEN/CYCLES status pills, reframed import report with iteration toggle.
- **In-app Save Changes modal** — replaced OS-native dialog with themed in-app modal.
- **Number format quick-menu** — "123" dropdown in format bar with common number format presets.
- **Ctrl+Tab window cycling** — NextWindow/PrevWindow actions.
- **System theme default** — respect OS dark/light mode preference.

## 0.6.1

- **Minimap** — vertical density strip (View > Minimap) showing data distribution with click-to-jump and drag-to-scrub navigation.
- **Auto-detect CSV delimiter** — automatically detect semicolon, tab, pipe, or comma on import.
- **ODS OpenFormula support** — strip `=of:` prefix and convert semicolon arg separators.
- **ROUNDUP, ROUNDDOWN, TRUNC** — rounding functions.

## 0.6.0

- **Peek command** — interactive Ratatui-based TUI file viewer for CSV/TSV with column packing, cursor navigation, and unicode-aware alignment.
- **Native aarch64 CI** — switched aarch64 Linux builds from QEMU emulation to native ARM runner.
- **Flatpak distribution** — published to Flathub with manifest, metainfo, and screenshots.

## 0.5.9

- **Custom Functions v1** — user-defined Lua functions callable in formulas. Write `functions.lua` in `~/.config/visigrid/` and call `=ACCRUED_INTEREST(B2,C2,D2)` in any cell. Sandbox: no os/io/network, 100k instruction limit.
- **Format Painter v1** — copy formatting from one cell and apply to others. Single-shot or locked mode, Ctrl+Shift+C/V shortcuts, range painting via drag-select, full undo support.
- **VisiCalc inverse-video theme** — fully opaque green selection with black text matching the classic aesthetic.

## 0.5.8

- **aarch64 Linux builds** — ARM64 Linux now included in release workflow.
- **System theme** — follows OS dark/light preference.
- **Semantic cell styles** — Lua helpers and inspector hook for agent-built spreadsheets.
- **Colored border UI** — border color selection.

## 0.5.7

- **Formula bar polish** — format dropdown improvements.
- **15-digit precision limit** — number display limited to float64 significant digits.
- **Fixed Cmd+V paste** in Find and GoTo dialogs.

## 0.5.6

- **Semantic verification system** — model integrity verification.
- **Cross-sheet reference fix** — use actual sheet names.
- **`grid.name_sheet` API** — name sheets from Lua.
- **Multi-sheet .sheet format** — native format now stores multiple sheets.
- **Global Cmd+O** keybinding.

## 0.5.5

- **Semantic approval system** — model verification with approval, drift detection, and "Why drifted?" panel.
- **Date string parsing** — formulas can now parse date strings.
- **Role-based auto-styling** — agent-built spreadsheets get automatic formatting.
- **Semantic metadata persistence** — fingerprint boundary enforcement.

## 0.5.0 - 0.5.3

- **Windows build fixes** — HANDLE null check, reqwest/blake3 dependency fixes, windows-sys dependency.

## 0.4.7

### Agent-Ready Verifiable Builds

- **Sheet commands** (headless build loop):
  - `sheet apply` — Lua → .sheet (replacement semantics)
  - `sheet inspect` — read cells/ranges/workbook
  - `sheet fingerprint` — compute fingerprint
  - `sheet verify` — verify fingerprint (exit 0/1)
- **Lua API for agents** — `set()`, `clear()`, `meta()`, `style()` with fingerprint-affecting semantics.
- **Agent Kit** — MCP tool definitions, copy-paste instructions, demo script.

## 0.4.6

### Spreadsheet

- **Fixed formula reference shifting on paste (Linux/Wayland)** — copying a formula like `=A1+1` and pasting it one column over now correctly adjusts to `=B1+1`. This was a regression on Linux Wayland where clipboard metadata isn't preserved; the fallback detection incorrectly treated internal clipboard data as external, skipping reference adjustment. The fix adds a third fallback tier: when the system clipboard is unavailable but internal clipboard exists, treat as internal paste.

## 0.4.5

### Spreadsheet

- **Automatic recalculation** — dependent formulas now update immediately after edits, without requiring F9 or re-entering the cell. VisiGrid uses incremental dependency-based recalc: only cells in the dirty subgraph are re-evaluated, in topological order. Multi-cell operations (paste, fill, undo/redo, Lua scripts) batch into a single recalc pass. Manual calculation mode is respected when set via document settings; status bar shows "MANUAL CALC" when active.

- **Percent entry** — typing `1%` now stores the numeric value `0.01` and auto-applies Percent formatting (when the cell format is General). Handles whitespace, commas, and negatives: `" -1,000 % "` parses as `-10.0`. Applying Percent format to an existing text cell like `50%` converts it to the numeric `0.5`.

- **Formula entry parity** — `+` now behaves identically to `=` for starting formula mode. Arrow keys immediately enter ref-picking regardless of previous F2 toggle state, and Escape cleanly exits. Fixes an intermittent bug where formula navigation state leaked between edit sessions.

### Engine

- **Session server foundation** — engine-layer infrastructure for the upcoming session server (Phase 1 of AI agent support):
  - Revision tracking: `Workbook.revision()` increments exactly once per successful batch
  - Event types: `BatchApplied`, `CellsChanged`, `RevisionChanged` with revision tagging
  - Engine harness: `EngineHarness` for testing batch operations with event collection
  - 16 invariant tests defining the protocol contract (atomic rollback, event boundaries, fingerprint encoding)

## 0.4.4

### CLI

- **`convert --where` row filtering** — filter rows by column value before writing output. Supports five operators: `=` (typed equality), `!=`, `<`, `>`, `~` (case-insensitive contains). Multiple `--where` flags combine as AND. Typed comparisons: numeric RHS triggers numeric compare, string RHS triggers case-insensitive string compare — matching user intuition with zero extra syntax. Lenient numeric parsing strips `$` and `,` so bank/ledger exports work out of the box. Quoted values (`'Entity Name="Affinity House Inc"'`) handle columns and values with special characters. Header names are matched after trimming whitespace.

  ```bash
  # Filter to pending transactions
  vgrid convert data.csv -t csv --headers --where 'Status=Pending'

  # Negative amounts only
  vgrid convert data.csv -t csv --headers --where 'Amount<0'

  # AND: pending negative amounts
  vgrid convert data.csv -t csv --headers \
    --where 'Status=Pending' --where 'Amount<0'

  # Substring search
  vgrid convert data.csv -t csv --headers --where 'Vendor~cloud'

  # Pipe into calc
  vgrid convert data.csv -t csv --headers --where 'Status=Pending' | \
    vgrid calc '=SUM(E:E)' -f csv --headers
  ```

  When a numeric operator encounters a cell that doesn't parse as a number, the row is silently skipped. After output completes, a one-line stderr note reports the count (`note: 3 rows skipped (Amount not numeric)`). Suppressed by `--quiet`.

- **`convert --select` column projection** — select and reorder output columns by name. Requires `--headers`. Comma-separated or repeatable. Order of operations: parse → `--where` filter → `--select` projection → write. `--where` can reference columns not in `--select` (filtering happens before projection). JSON objects contain only the selected keys, emitted in `--select` order.

  ```bash
  # Pick two columns, reorder them
  vgrid convert data.csv -t csv --headers --select 'Status,Amount'

  # Filter by one column, output different columns
  vgrid convert data.csv -t csv --headers \
    --where 'Status=Pending' --select 'Amount,Vendor'

  # JSON with only selected fields
  vgrid convert data.csv -t json --headers --select 'Status,Amount'
  ```

  Error handling: unknown column → exit 2 with available headers; duplicate column → exit 2; ambiguous headers (case-insensitive collision) → exit 2 for both `--where` and `--select`.

- **`convert --quiet`** — new `-q` / `--quiet` flag suppresses stderr notes (e.g. skipped-row counts from `--where`). Designed for pipelines where only stdout matters.

- **`diff -` stdin support** — either side of `diff` can now be `-` to read from stdin. Format is inferred from the other file's extension, or set explicitly with `--stdin-format`. Enables piping live exports directly into reconciliation without temp files.

  ```bash
  # Pipe an export into diff
  cat export.csv | vgrid diff - baseline.csv --key id

  # Right side from stdin
  docker exec db dump.sh | vgrid diff expected.csv - --key sku

  # Explicit format when the other side has no extension
  cat data.tsv | vgrid diff - reference.csv --key id --stdin-format tsv
  ```

- **`diff` reconciliation exit-code semantics** — exit code 1 now indicates material differences only: missing rows or value diffs outside `--tolerance`. Within-tolerance diffs are reported in JSON (with `within_tolerance: true` and `diff_outside_tolerance` counter) but do not cause a non-zero exit code. This means `--tolerance 0.01` in CI passes when the only differences are rounding — no wrapper scripts needed. Use `--strict-exit` for Unix-diff semantics (any diff → exit 1).

- **`diff --save-ambiguous <path>`** — exports ambiguous matches to CSV before exiting. Columns: `left_key`, `candidate_count`, `candidate_keys` (pipe-separated). Written even when `--on-ambiguous error` causes exit 4, so the file is always available for manual review.

- **Golden tests: 52/52** — regenerated all stale expected outputs and locked down exit-code semantics with contract test, tolerance, strict-exit, and `--select` projection tests.

### Desktop App

- **Menu accelerator keys** — every menu item now has a keyboard accelerator. When a dropdown is open, press the underlined letter to execute that item immediately. Accelerators are explicitly assigned per item (not auto-derived) and validated at startup in debug builds to catch collisions. Works across all menus: File, Edit, View, Format, Data, Help.

- **Copy/cut dashed border** — copying or cutting cells now draws a dashed border overlay around the source range, matching Excel's visual feedback. The border uses the selection accent color and is cleared on paste, escape, edit start, edit confirm, or delete. Non-interactive (clicks pass through).

- **Ctrl+W close window** — Windows/Linux keybinding to close the current window, matching platform convention.

## 0.4.2

CLI hardening and documentation truthfulness for public launch.

### CLI Error Messages

Every CLI error now prints an actionable hint below the error line. The goal: a user who hits an error can fix it without leaving the terminal.

- **`error:` / `hint:` pattern** — `CliError` gains an optional `hint` field. When present, printed on a second line after the error message. All error constructors (`args`, `io`, `parse`, `format`, `eval`) default to `hint: None`; callers chain `.with_hint()` to add guidance.
- **Empty stdin** — `no input received on stdin` now shows a working pipe example (`cat file.csv | vgrid calc '=SUM(A:A)' --from csv`).
- **Formula errors** — context-specific hints per error token: `#REF!` (out-of-range reference), `#NAME?` (suggests `list-functions`), `#DIV/0!`, `#VALUE!`, `#N/A`.
- **Unknown column in diff** — lists available columns from the header row.
- **Duplicate keys** — suggests dedup or choosing a different key column.
- **Ambiguous matches** — suggests `--on_ambiguous report`.
- **Convert stdin without `--from`** — shows a working example with `--from`.
- **XLSX export attempt** — suggests `csv` or `json` as alternatives.
- **Unknown file extension** — lists valid extensions.
- **Lua errors in replay** — syntax hints for common mistakes (`attempt to call a nil value`, malformed `grid.set{}` calls).
- **Nondeterministic functions** — lists which functions (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`) caused `--verify` to fail.
- **Fingerprint mismatch** — explains that the source data or script was modified.

### CLI Flags & Output

- **`diff --quiet`** — new `-q` / `--quiet` flag suppresses the stderr summary and warnings. Designed for CI where only the exit code matters.
- **`diff --format` alias** — `--format` is now accepted as an alias for `--out`, so both `--out json` and `--format json` work. Prevents a common papercut.
- **`.xlsb` and `.ods` extension recognition** — `infer_format` now maps `.xlsb` and `.ods` to the XLSX reader (via calamine), matching the desktop app's import support.
- **JSON trailing newline** — `write_json` and `format_diff_json` now append `\n` after the closing brace. Prevents `bash: warning: here-document delimited by end-of-file` and plays nicely with `jq`, `diff`, and other line-oriented tools.
- **`--version` enhancement** — `vgrid --version` now prints engine version and build type (debug/release) in addition to the CLI version.

### Documentation & Site Truthfulness

Every CLI example on the marketing site and docs site was audited against the actual binary. Eight discrepancies were found and fixed by correcting the documentation (not by adding features).

- **`calc` examples** — changed from file-path syntax to stdin pipe syntax (`cat file.csv | vgrid calc ...`). Removed multi-formula example that doesn't exist.
- **`diff --format`** — site examples updated to `--out` (the real flag; `--format` alias also added to CLI as a safety net).
- **`replay --stop-at`** — removed from site; flag does not exist.
- **`convert -t xlsx`** — removed XLSX export examples; not yet implemented.
- **`list-functions`** — removed "with descriptions" claim; output is names only.
- **XLS/XLSB/ODS** — scoped to "desktop app reads these via calamine" in FAQ; CLI reads XLSX.
- **Known Limitations section** — added to both README and docs CLI reference. Five items: no XLSX export, calc stdin-only, replay layout ops hashed but not applied, conservative nondeterminism detection, multi-sheet exports sheet 0 only.
- **CI snippet** — added `diff --quiet` and `replay --verify --quiet` examples to README.

## 0.4.1

### Session Restore Fix

Closed windows no longer reappear on restart. Previously, closing a window removed it from the live window registry but not from the persisted session file, so every closed window came back as a zombie on next launch.

- **Stable window identity** — each window gets a unique `window_id: u64` assigned at creation, used for session matching. Replaces fragile file-path matching which broke for untitled windows and multiple windows on the same file.
- **Single close funnel** — all close paths (clean close, save-then-close, discard-and-close, Save As close) now call `prepare_close()`, which removes the window from session state, unregisters from the window registry, and persists immediately. No close path can forget session removal.
- **Self-healing IDs** — if a window reaches a session method without an assigned ID (bug), it allocates one on the spot and proceeds normally rather than silently skipping. `debug_assert!` fires in development builds to catch the root cause.
- **Robust ID assignment on load** — respects existing `window_id` values from the session file, sets the counter to `max + 1`, and deduplicates corrupt sessions (first-seen wins, duplicates get reassigned).
- **Quit snapshots state** — the focused window commits pending edits and snapshots its session state on Quit, so scroll position and selection survive restart.
- **"Session restored" status** — restored windows show a status bar message on launch (only when windows were actually restored).
- **8 new tests** — window ID counter, remove-from-session, deserialization default, same-file-different-IDs, ID assignment with existing/duplicate IDs.

### macOS File Association ("Open With")

VisiGrid now appears in Finder's "Open With" menu for spreadsheet files and handles file-open events from Finder, Spotlight, and drag-to-dock.

- **Document type declarations** — Info.plist declares `.vgrid` and `.sheet` (Owner), `.xlsx`, `.xls`, `.csv`, `.tsv` (Alternate) with proper `LSItemContentTypes` for modern macOS. Exported UTType declarations for `com.visigrid.vgrid` and `com.visigrid.sheet`.
- **`on_open_urls` handler** — registered before `Application::run()` to catch file URLs that arrive during launch (Finder double-click starts app). Uses a shared `Arc<Mutex<Vec<String>>>` buffer bridging the platform callback (no App context) to the gpui event loop.
- **Startup drain** — URLs accumulated during initialization are processed synchronously after window creation, opening each file in a new window.
- **Adaptive polling task** — for files opened while the app is already running. Polls the buffer with adaptive sleep: 100ms after recent activity (responsive), backing off to 1s when idle (no wasted cycles). Buffer drained in one shot via `std::mem::take` for minimal lock hold time.
- **URL deduplication** — `normalize_and_dedup_urls()` parses file:// URLs, percent-decodes, canonicalizes paths (resolves symlinks), and deduplicates with a `HashSet` while preserving order. Prevents "why did it open twice?" when Finder sends duplicate or differently-encoded URLs.
- **9 new tests** — URL-to-path conversion, percent decoding (mixed, incomplete sequences), dedup (exact dupes, encoding variants, order preservation, non-file URL filtering).

### Windows & Linux File Associations

- **Windows installer** — `.xlsx`, `.xls`, `.sheet` added to the Inno Setup installer. `.sheet` is checked by default (native format). `.xlsx` and `.xls` are optional, unchecked by default, labeled "best-effort import" (respects user choice — registers in "Open with" without hijacking defaults). All six types (`.vgrid`, `.sheet`, `.csv`, `.tsv`, `.xlsx`, `.xls`) now appear in SupportedTypes for the "Open with" menu.
- **Linux desktop entry** — `visigrid.desktop` now declares MIME types for xlsx (`application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`), xls (`application/vnd.ms-excel`), and `.sheet` (`application/x-visigrid-sheet`). Desktop environments (GNOME, KDE) will show VisiGrid in "Open With" for these file types.
- **Multi-file open from CLI** — `visigrid a.xlsx b.csv c.tsv` now opens each file in its own window. Previously only the last file argument was opened. Required for Windows "Open with" (sends `VisiGrid.exe "%1"` per file) and Linux desktop integration (`%F` in .desktop passes multiple paths).

### Release Pipeline Hardening

- **Entitlements in CI signing** — `release.yml` now includes `--entitlements gpui-app/macos/entitlements.plist` when code signing. Previously signed with hardened runtime but without entitlements, which could block file access and network in the shipped build.
- **Info.plist verification** — both `release.yml` and `bundle-macos.sh` now verify the built app's Info.plist contains the expected UTTypes (`org.openxmlformats.spreadsheetml.sheet`, `com.visigrid.vgrid`, `UTExportedTypeDeclarations`) before signing. Fails fast with a clear error if the plist is wrong.
- **Homebrew cask URL fix** — `update-cask.yml` DMG download URL and regenerated cask URL now match the actual release artifact filename (`VisiGrid-macOS-universal.dmg`). Previously used a versioned filename that would 404.

### Native .sheet Save/Load Hardening

- **Alignment round-trip fix** — `Alignment::General` (auto: numbers right-align, text left-aligns) now survives save/load. Previously, General was incorrectly mapped to Left on load, losing smart alignment behavior.
- **`CellFormat::is_default()` helper** — replaces fragile inline field checks in save/load skip conditions. New fields added to `CellFormat` are automatically covered via derived `PartialEq`.
- **`alignment_to_db` / `alignment_from_db` helpers** — explicit encoding for all 5 alignment variants (including `CenterAcrossSelection`), replacing scattered `match` blocks and a lossy `_ =>` catch-all.
- **Bloated file auto-migration** — legacy `.sheet` files containing millions of empty default rows (from a prior save bug) are automatically cleaned on load. Rebuild triggers when >50% of rows are junk (>10k total). Explicit Left alignment and other real formatting survives the migration.
- **5 new regression tests** — `is_default`, save-only-populated-cells, General round-trip, Left persistence, bloated file cleanup.

## 0.3.9

Number format editor, thousands separators, negative styles, and currency symbols.

### Number Formatting

- **Thousands separators** — Number and Currency formats now support a thousands separator toggle. UI-applied formats default to thousands on.
- **Negative number styles** — four styles: minus (`-1,234.56`), parentheses (`(1,234.56)`), red minus, and red parentheses. Red styles render negative values in red in the grid.
- **Currency symbol selection** — preset buttons ($, €, £, ¥) in the editor. Custom symbols persist and export correctly to XLSX (quoted when needed).
- **Number Format Editor** — new modal dialog (Ctrl+1, or "Edit..." in inspector). Type pills (General / Number / Currency / Percent / Date), decimals ±, thousands toggle, negative style radio, and live preview. Keyboard-drivable: Tab cycles types, arrows cycle negative styles, +/- adjust decimals, Space toggles thousands.
- **Inspector summary** — Number/Currency formats show a summary line (e.g. "2 decimals, thousands, parens"), live preview using the active cell's value, and an "Edit..." shortcut button.
- **XLSX export** — emits full 4-section format codes (`positive;negative;zero;text`) for Number and Currency, including `[Red]` markers and parentheses for Excel compatibility.
- **Native persistence** — new `.vgrid` schema columns (`fmt_thousands`, `fmt_negative`, `fmt_currency_symbol`) with `PRAGMA user_version` migration. Old files open and render identically; saving migrates them forward.

### Inspector Panel

- **Vertical alignment icons** — Top / Middle / Bottom buttons now use three-line icons (lines positioned at top, center, or bottom of a box) instead of plain "T" / "M" / "B" text labels. Matches the horizontal alignment icon style.

### Menu Dropdowns (Windows/Linux)

- **Click-outside dismiss** — clicking anywhere outside an open menu dropdown now closes it. Uses a transparent backdrop below the menu bar so hover-to-switch between menu headers still works.
- **Keyboard navigation** — Up/Down moves highlight, Left/Right switches menus, Enter executes highlighted item, Escape closes. Insert menu (empty) is skipped during keyboard cycling.
- **Mouse-hover highlight sync** — hovering a menu item sets the keyboard highlight, so you can hover then press Enter to execute.
- **Click isolation** — clicks inside the menu dropdown no longer leak through to the grid.
- **`menu_model.rs`** — new module: typed `MenuAction` enum and `MenuEntry` descriptors as single source of truth for menu structure, item counts, and action dispatch. Decouples `app.rs` (navigation) from `views/menu_bar.rs` (rendering).

### Internal

- **`ui/popup.rs`** — new design system primitive for floating popup containers (context menus, positioned panels). Provides standard styling (bg, border, rounded, shadow), click-outside dismiss via `on_mouse_down_out`, and a `clamp_to_viewport` helper. Migrated 3 call sites: `context_menu.rs`, `status_bar.rs` (also fixed missing click-outside dismiss), and `inspector_panel.rs` history context menu.

## 0.3.8

Format bar, context menus, grid polish, and merge export correctness.

### Format Bar

Toggleable formatting toolbar between the formula bar and column headers. View → Format Bar (default: on), persisted in user settings, hidden in zen mode.

- **Font family** — clickable label shows current font name, click opens font picker. Mixed selections show "—" in italic.
- **Font size** — editable input with dropdown of common sizes (8–72), integer-only. Click-to-edit with select-all replace, Enter/Esc/Tab semantics, and Up/Down to adjust size by 1. Invalid input reverts silently.
- **Bold / Italic / Underline** — toggle buttons with tri-state: active (accent), inactive (transparent), and mixed (em dash, muted background) for heterogeneous selections.
- **Fill color** — colored swatch chip, click opens color picker (`ColorTarget::Fill`). Mixed selections show checkerboard. None shows theme default.
- **Text color** — "A" with colored underbar, click opens color picker with new `ColorTarget::Text` variant. None = Automatic (theme default text color, not transparent).
- **Alignment** — Left / Center / Right toggle buttons with alignment icons, active state reflects current selection. Shared icons also used in inspector panel.
- **Tooltips** — platform-aware keyboard shortcuts on all controls (e.g. "Bold (⌘B)" on macOS, "Bold (Ctrl+B)" elsewhere).
- **Engine** — `set_font_size()` and `set_font_color()` setters on Sheet, with selection wrappers (`set_font_size_selection`, `set_font_color_selection`) and undo/redo via `FormatActionKind::FontSize` / `FontColor`. Provenance export as Lua (`font_size=24`, `font_color="#FF0000"`).
- **Font size rendering** — custom font sizes render correctly in the grid. gpui's `TextRun` doesn't carry font_size, so sized text is wrapped in a div with `.text_size()` to cascade via the element tree.
- **Action dispatch routing** — font size input correctly captures Enter, Escape, Backspace, Tab, Delete, and arrow keys. gpui dispatches keybinding actions before `on_key_down` handlers, so action handlers in `actions_edit.rs` and `actions_nav.rs` gate on `format_bar.size_editing` to route keys to the format bar instead of the grid.
- **UI state** — `FormatBarState` on `UiState` (input buffer, focus handle, dropdown visibility) — transient UI chrome, never serialized, no undo semantics.

### Context Menus

Right-click on cells, row headers, or column headers for common actions.

- **Cell menu** — Cut, Copy, Paste, Paste Values, Format Painter, Clear Contents, Clear Formats, Inspect.
- **Row header menu** — Insert Row, Delete Row, Clear Contents, Clear Formats.
- **Column header menu** — Insert Column, Delete Column, Clear Contents, Clear Formats, Sort A→Z, Sort Z→A.
- **Smart selection** — right-click inside a multi-cell, multi-row, or multi-column selection preserves it; right-click outside moves to the target.
- **Mode-aware** — right-click commits edits in place (no cursor jump) and cancels Format Painter cleanly.
- **Paste gating** — Paste and Paste Values are disabled when the clipboard is empty. Sort is disabled when the selection is not a full column.
- **Dismissal** — click outside, Escape, or any non-modifier key closes the menu. Modifier-only keys (Shift, Ctrl) keep it open.
- **Edge clamping** — menu repositions to stay within window bounds near edges.

### Grid Click Reliability

- **No more dead clicks on gridlines** — mouse handlers moved from inner cell div to the outer wrapper div, which has exact pixel dimensions from the flex layout. Sub-pixel gaps at cell borders no longer create hit-testing dead zones. Cursor stays crosshair everywhere in the grid, including on gridline boundaries.
- **Edit commit on click** — clicking another cell while editing commits the current edit in place and exits edit mode (Excel behavior). Works for cells, row headers, column headers, and merged cell overlays. Same-cell clicks preserve edit mode.
- **Selection gridlines** — selected cells now draw interior gridlines as a child overlay (GridLines color) while keeping the selection border (accent) on outer edges. Previously, selected cells suppressed all gridlines.

### Grid Cursor

- **Crosshair over cells** — grid interior uses crosshair cursor (Excel convention), signaling spatial selection rather than UI interaction. Merged cell overlays match. Headers, toolbars, and dialogs remain arrow/pointer.

### Merge Export Correctness

Merge-hidden cells no longer leak residual data into exported files.

- **CSV export** — cells hidden by a merge are forced to empty strings. The origin cell retains its value. `.flexible(true)` handles variable-width rows from trailing empty suppression.
- **XLSX export** — `merge_range()` is now called before cell export (ordering fix), and merge-hidden cells are skipped entirely. Origin cell values overwrite the blank placeholder written by `merge_range()`.
- **Roundtrip tests** — `test_csv_export_merged_cells_no_leak` and `test_xlsx_export_merged_cells_no_leak` verify origin values survive and hidden data never appears in output.
- **Spec completion** — merged cells spec moved from `docs/features/future/` to `docs/features/done/`. All 6 phases complete.

### Internal

- **AI context** — header row detection threshold relaxed from 70% to 60% text, allowing mixed headers like "ID", "123", "Product".
- **Inspector alignment** — horizontal alignment buttons use shared `render_align_icon()` from the format bar module, replacing plain text labels with consistent icons.
- **Grid selection borders** — simplified gridline suppression: user borders and merge interiors suppress gridlines, but neighboring-cell selection state no longer factors in (handled by the new interior overlay approach).

## 0.3.7

Trust, Correctness, and Real Excel Compatibility.

### AI with Explicit Rules

Execution Contracts make AI constraints visible and verifiable at every touchpoint.

- **Execution Contracts** — every AI feature displays a named contract badge (`read_only_v1`, `single_cell_write_v1`) showing exactly what the AI can and cannot do. Tooltips explain the contract system; Copy Details includes contract identifier, human label, and write scope in the diagnostic dump.
- **Multi-provider support** — OpenAI, Google Gemini, and xAI Grok all work via OpenAI-compatible chat completions endpoints. Provider selection configures credentials and defaults; feature availability is gated by implemented capabilities.
- **Analyze with AI** — read-only data analysis for the current selection. AI describes patterns and structure but cannot modify cells. Contract: `read_only_v1`.
- **Keyring persistence fix** — API keys now persist across sessions on all platforms. The `keyring` crate v3 requires explicit platform backend features (`apple-native`, `windows-native`, `linux-native-sync-persistent`); without them, keys were stored in memory only.
- **Capability gate fix** — Diff Summary and Explain This Change correctly gate on the `analyze` capability (read-only), not `insert_formula` (write).
- **Dialog stability** — Generate Summary no longer closes the diff dialog on click (fixed event propagation). Long AI responses scroll instead of being clipped.

### Excel Import & Financial Model Fidelity

Financial models that previously showed mass #CIRC! and #ERR errors now import cleanly.

#### XLSX Import Overhaul

- **calamine 0.26 → 0.32** — fixes shared formula expansion for `t="shared"` cells with ranges, absolute references, and column/row ranges
- **Topological recompute on import** — all formulas are re-evaluated in dependency order after the full graph is built, fixing stale cached values from per-cell evaluation during import
- **XML formula backfill** — cells with `<f>` elements but no cached `<v>` value (skipped by calamine) are now extracted directly from worksheet XML and backfilled
- **Shared formula follower expansion** — 2-pass XML parsing reconstructs follower formulas from master definitions with reference shifting (respects `$` absolute anchors)
- **XML value backfill** — cells stored as shared strings, inline strings, or numeric values that calamine drops are recovered from worksheet XML via shared string table resolution
- **Post-recalc error counting** — circular refs and formula errors counted after topo recalc, with up to 5 concrete examples in the import report
- **Import report diagnostics** — shows formula backfill count, value backfill count, shared formula groups, recalc errors with cell addresses and formulas
- **Status bar error count** — "Opened in Xms — 0 errors" or "Opened in Xms — N errors (Import Report)" with clickable access

#### XLSX Formatting Import

- **styles.xml parsing** — number formats, font styles, fills, borders, alignment, column widths, and row heights extracted from XLSX style tables
- **Style deduplication** — `StyleTable` with `style_id` per cell, interning identical formats to minimize memory
- **Theme color approximation** — Excel theme colors with tint modifiers approximated to RGB with import report warnings
- **Column widths and row heights** — imported from XLSX and applied to sheet layout

#### Number Format Rendering (ssfmt)

Custom Excel number format codes now render correctly via the `ssfmt` crate (ECMA-376 compliant, 99.99% SheetJS SSF compatibility).

- **Accounting formats** — zero values show `-` instead of `$-??` garbage; `_` padding and `*` fill handled correctly
- **Multi-section formats** — positive/negative/zero/text sections selected and rendered properly
- **Full format code support** — thousands separators, decimals, percent, currency, date/time tokens, conditional sections
- **Graceful fallback** — if ssfmt can't parse a code, falls back to VisiGrid's built-in formatter

#### Formula Engine Additions

- **Unary plus** — `=+A1` parses correctly (common in financial models from Excel)
- **Power operator** — `A1^2` with right-associative precedence and fractional exponents
- **Percent operator** — `50%` → 0.5, works in expressions (`=A1*10%`)
- **IRR / XIRR** — Internal Rate of Return with Newton-Raphson iteration and bisection fallback
- **NPV** — Net Present Value
- **PMT / IPMT / PPMT** — Loan payment functions (total, interest, principal)
- **FV / PV** — Future Value and Present Value
- **CUMIPMT / CUMPRINC** — Cumulative interest and principal over a period range
- **IFNA / ISNA** — Error handling for #N/A values
- **XLOOKUP** — Modern lookup with exact match and custom default
- **TEXTJOIN** — Join text with delimiter and ignore-empty option
- **AVERAGEIF / AVERAGEIFS** — Conditional averaging
- **SPARKLINE** — Bar/line/winloss sparkline rendering in cells

### Engine, UI, and Infrastructure

#### Merged Cells

Full merged cell support across the engine, rendering, navigation, clipboard, and UI.

- **Rendering** — merged regions render as unified overlays with correct z-order (above cell grid, below text spill). Spacer cells for hidden/origin cells. Spill exclusion prevents double-rendered text. Interactive overlays route click, drag, and fill to merge origin.
- **Navigation** — arrow keys, Ctrl+Arrow, selection extension, Go To, and edit Tab/Enter flows treat merges as atomic data units. `find_data_boundary()`, `jump_selection()`, `extend_jump_selection()`, `confirm_goto()`, and tab-chain Enter are all merge-aware.
- **Copy/Paste** — `InternalClipboard` stores merged regions as relative coordinates. Paste recreates merges at destination. Cut removes source merges. Overlap guard blocks partial overlap. Paste Values/Formulas/Formats ignore merge metadata. Group undo bundles value and topology changes.
- **UI** — Merge Cells (Ctrl+Shift+M) and Unmerge Cells (Ctrl+Shift+U) with data-loss confirmation dialog, overlap guard, contained merge replacement, and full undo/redo via `UndoAction::SetMerges`.
- **17 ship-gate tests** — viewport overlap, pixel rect, spill predicates, span dimensions. 476+ engine tests total.

**Known limitation:** merges fully inside a frozen region may not render correctly when scrolling (planned for Rendering Overlays v2).

#### Recalc Engine

- **Value-typed computed cache** — `HashMap<(usize, usize), Value>` replaces String cache, eliminating lossy numeric conversions
- **No evaluate-on-cache-miss** — all getter paths return defaults on cache miss; only topo recalc and `set_value()` populate the cache
- **Correct recalc ordering** — workbook-level topological evaluation ensures upstream cells are computed before dependents

#### Internal

- **`views/mod.rs` split** — 4,422-line file split into 7 focused modules (`actions_nav`, `actions_edit`, `actions_ui`, `key_handler`, `f1_help`, `named_range_dialogs`, `rewind_dialogs`)
- **Formula engine modularization** — `eval.rs` (5,431 → 595 lines) split into 11 category modules
- **Dependency upgrades** — calamine 0.32, quick-xml 0.38, zip 4, ssfmt 0.1, regex 1

## 0.3.6

### Tab-Chain Return (Excel-Style)

When you Tab across a row entering values, Enter returns you to the next row under the starting column — so you always know where you are in a model.

- **Origin tracking** — first Tab records the starting column; subsequent Tabs preserve it
- **Enter returns to origin** — moves down one row and snaps back to the column where the chain began
- **Shift+Enter returns upward** — same origin snap, one row up
- **Explicit chain breakers** — arrow keys, mouse clicks, Escape, dialog open, and sheet switch all reset the chain cleanly
- **Works in edit and navigation mode** — Tab without editing also builds a chain

### Navigation Snappiness

Improved keyboard navigation responsiveness. Arrow-key navigation now coalesces scroll updates per frame, reducing latency and improving feel — especially on Windows.

- **Repeat batching** — multiple arrow key repeats within a single frame batch into up to 4 cell moves, matching Excel cursor travel speed during held keys
- **Scroll coalescing** — scroll adjustment deferred to render start; multiple moves per frame compute viewport once
- **Latency instrumentation** — debug ring buffer (p50/p95) enabled via `VISIGRID_PERF=nav`, report via command palette with one-click copy
- **Measured** — key→render p50 ~5ms, p95 ~15ms; state update ~1µs

### Format Inspector Polish

Excel-grade formatting controls in the inspector panel.

- **Mixed-state visuals** — multi-cell selections show checkerboard fill chip, italic "(Mixed)" font, and "—" toggles when properties differ across cells
- **"Formats: mixed"** now checks all 10 user-facing properties (bold, italic, underline, strikethrough, font, alignment, vertical alignment, wrap, number format, background color)
- **Compact layout** — alignment section condensed to 2 rows (H-align + Wrap inline, V-align below), value preview collapses for empty cells, tighter gaps and padding
- **Keyboard hints** — platform-aware shortcut labels below Text Style (⌘B · ⌘I · ⌘U · ⌘⇧X) and Borders (⌘⇧7 Outline · ⌘⇧- Clear)
- **Clear Formatting** — resets all format properties to default, single undo step, command palette entry

### Borders Inspector

8 border presets accessible from the Format tab, matching Excel semantics.

- **Preset buttons** — None, Outline, All, Inside, Top, Bottom, Left, Right in a compact 2-row grid
- **Inside mode** — internal edges only (vertical separators as right edges, horizontal as bottom — aligned with precedence rules)
- **Single-edge presets** — Top/Bottom/Left/Right apply to the corresponding selection perimeter
- **Clear canonicalization** — clears inward-facing neighbor edges to prevent ghost borders
- **"Style: Thin" label** — signals future Medium/Thick support without UI overhead

### Format Painter

Copy formatting from one cell and apply it to others with a single click.

- **Click to capture** — reads the active cell's full CellFormat (bold, italic, fill, borders, number format, font, alignment — everything)
- **Click to apply** — next cell click applies the captured format and exits the mode
- **Esc to cancel** — exits painter mode without applying
- **Single undo step** — one Ctrl+Z reverses the entire paint operation
- **Command palette** — "Format Painter" with keywords: paint, format, brush
- **Inspector button** — side by side with Clear Formatting at the bottom of the Format tab

### Color Picker

Full color picker modal replaces the fixed swatch row in the inspector.

- **Fill Color picker** — 6x10 theme grid (tints/shades), 10 standard colors, No Fill, recent colors, hex input
- **Hex input** — type `#RRGGBB`, `#RGB`, or `rgb(R,G,B)` and press Enter to apply
- **Smart paste** — paste CSS like `color: #ff6600;` and the color token is extracted automatically
- **Shift+click** — apply a swatch without closing the picker
- **Recent colors** — last 10 picks, deduplicated, session-scoped
- **Pre-populated input** — hex field shows the current cell's color on open
- **Reusable architecture** — `ColorTarget` enum ready for text color and border color

### Internal

- **`UiState` boundary** — transient picker/dialog state separated from document view-model on `Spreadsheet`
- **`ui::text_input` helper** — shared input handling (typing, backspace, select-all, paste) for manual text fields
- **Removed ellipsis overlay** — cells clip silently via `overflow_hidden()`, matching Excel behavior

## 0.3.5

AI as witness, not author. Explainability without automation.

### Ask AI

Natural language questions about your data, answered with formulas you can verify.

- **Ask AI** (`Ctrl+Shift+A`) — describe what you want, get a formula proposal
- **Formula proposals, not edits** — AI suggests, you review, then insert with one click
- **Provenance tags** — every AI-inserted formula is marked with `MutationSource::Ai`
- **Inspector shows source** — purple "AI" badge and provider info visible in cell inspector
- **No hidden network calls** — AI only runs when you explicitly ask

### Explain Differences

Audit what changed since any point in history.

- **Right-click history entry → "Explain changes since..."** — opens diff dialog
- **Net change computation** — shows final state, not intermediate churn (A→B→C becomes A→C)
- **Grouped by type** — Values, Formulas, Structural, Named Ranges, Validation
- **AI-touched filter** — toggle to show only changes made by AI (purple badges)
- **Click to jump** — select any change to navigate to that cell
- **Copy Report** — plain text summary for Slack, email, or audit logs

### AI Summary (Optional)

- **Generate Summary** button — produces 4-8 sentence description of changes
- **Manual trigger only** — no surprise API calls
- **Copy button** — share summaries easily

### Explain This Change

- **Explain button** on selected diff entry — 2-4 sentence description of what changed
- **Cached per-entry** — no redundant API calls
- **Copy button** on each explanation
- **Tight prompt discipline** — describes only, never suggests edits

### Trust Model

Three concentric layers of explainability:

1. **Cell-level truth** — Inspector shows formula, value, inputs, dependents (deterministic, zero AI)
2. **Change-level accountability** — Every mutation tagged Human vs AI with metadata
3. **Narrative understanding** — AI describes changes but never modifies data from this context

AI is a witness, not an actor. It can explain what happened but cannot edit cells from the diff view.

### Configuration

- OpenAI provider support (more providers planned)
- API key stored in `~/.config/visigrid/settings.json`
- No telemetry, no account required

### Series Fill via Fill Handle

Excel-compatible series fill for non-formula cells.

**Pattern Detection:**
- **Single numbers copy by default** — drag `1` down → `1,1,1`. Hold **Ctrl** (Windows/Linux) or **Cmd** (macOS) to fill as series → `2,3,4`
- **Built-in lists auto-extend** — drag `Jan` → `Feb,Mar,Apr`. Hold modifier to copy instead
- **Two+ cell selections detect step** — select `1,3` and drag → `5,7,9`. Hold modifier to repeat pattern
- **Alphanumeric sequences** — `Item1` → `Item2,Item3`; negatives work (`Item-1` → `Item0`); leading zeros preserved (`001` → `002`)
- **Letter overflow** — `Row Z` → `Row AA,Row AB`; case preserved
- **Quarter/year patterns** — `Q4 2026` → `Q1 2027,Q2 2027`
- **Formulas unchanged** — `=A1` drag still uses reference adjustment (`=A2,=A3...`)
- **Single undo step** — any fill operation reverts in one undo

**Fill Handle UX Overhaul:**
- **Larger, easier to grab** — 10px visual size, 18px hit target (Fitts's Law)
- **Corner cap positioning** — handle overlaps selection border by 1px inward (feels like part of selection)
- **Solid dark fill** — uses selection border color, no transparency
- **Hover feedback** — subtle glow appears on hover, crosshair cursor confirms target
- **Border-only drag preview** — destination cells show outline only (clear "action in progress" signal)
- **Handle stays visible during drag** — anchors spatial understanding at source
- **First-use tip** — status bar hint on first drag ("Hold Ctrl/Cmd to toggle series/copy")

Behavior backed by 45 fill-related tests covering all core patterns and edge cases.

### KeyTips (macOS)

Excel-style keyboard accelerators for menu navigation, adapted for macOS:

- **Option+Space** opens KeyTips overlay showing accelerator hints
- Press a letter key to open scoped command palette for that category:
  - `F` → File (New, Open, Save, Export, VisiHub)
  - `E` → Edit (Undo, Redo, Cut, Copy, Paste, Find, Go To)
  - `V` → View (Inspector, Zen Mode, Zoom, Freeze Panes, Split)
  - `O` → Format (Bold, Italic, Fonts, Backgrounds, Borders)
  - `D` → Data (Fill, Sort, Filter, Validation)
  - `T` → Tools (Trace, Verified Mode, Ask AI)
  - `H` → Help (Shortcuts, About, Tour)
- **Stable mapping** — these letters are locked; commands may be added but categories won't move
- **Repeat last scope** — Enter or Space reopens last scoped palette (power-user speed)
- **Discovery hint** — first command palette open shows "Tip: ⌥Space shows KeyTips" (once per session)
- Auto-dismisses after 3 seconds or on Escape
- Discoverable via **Help > Keyboard Shortcuts** menu

Note: Uses Option+Space instead of double-tap Option due to gpui framework limitation (modifier-only key releases don't generate events). See ROADMAP.md for upstream tracking.

---

## 0.3.4

Excel-accurate behavior. Keyboard-first navigation. Layout is now auditable.

### Command Palette: Alt Scoping

Excel-style Alt scoping for the Command Palette:
- `Alt+A` → Data, `Alt+E` → Edit, `Alt+F` → File, `Alt+V` → View, `Alt+T` → Tools
- Scope hint bar appears on open, making Alt workflows discoverable
- Uppercase scope breadcrumb (`DATA ›`, `TOOLS ›`) for clear command context

Windows Excel users can bring their Alt muscle memory to macOS and Linux.

### Deterministic Recalculation (F9)

- `F9` now always recalculates (Excel-accurate)
- Verified Mode is no longer overloaded onto F9
- Status bar shows: `Recalculated · 1,284 cells · 12 ms · Verified`

### Navigation Ergonomics

- `Ctrl+Backspace` jumps viewport to active cell
- Arrow keys, Backspace, and typing correctly scoped inside modals
- Grid navigation fully blocked while dialogs are open

### Modal & Inspector Fixes

Inspector (`Ctrl+1`) now:
- Closes when clicking outside
- Fully captures clicks inside (no grid click-through)
- Disables grid interaction while open

Keyboard handling consistent across theme picker, font picker, named range editors, license dialogs, Find/GoTo/Rename flows.

### Excel-Accurate Text Overflow

Text spillover now matches Excel exactly:
- Only left-aligned (or General text) spills; center/right clips
- Two-pass rendering (background → overlay), deduplicated across freeze panes
- Visual ellipsis (`…`) when clipped
- Respects adjacent cell occupancy, alignment, and grid bounds

### Per-Sheet Column & Row Sizing

Column widths and row heights stored per sheet (Excel-correct):
- New sheets start with default sizing (no inheritance from active sheet)
- Duplicate Sheet = identical layout
- Correct behavior across sheet switching, named range jumps, trace navigation, session restore, async Excel import
- XLSX export writes correct per-sheet layout XML

### Layout Provenance

Layout changes are now first-class, undoable actions with full provenance:
- **Set column width** / **Set row height** actions in History
- Clear summaries: `Col A: default → 200`, `Row 5: 50 → default`
- Full undo/redo, Space-bar preview, rewind support
- Stable `SheetId` addressing (survives sheet delete/reorder)
- Provenance export as Lua:
  ```lua
  grid.set_col_width{ sheet_id=3, col="A", width=200 }
  grid.clear_row_height{ sheet_id=3, row=5 }
  ```

Layout is now part of the audit trail, not hidden UI state.

---

## 0.3.3

Explainable Spreadsheets: Trace formulas, validate inputs, navigate everything from the keyboard.

### Split View

- **Side-by-side comparison** (`Ctrl+\`) — view two regions of the same workbook simultaneously
- **Independent scroll and selection** per pane — each pane maintains its own view state
- **Shared data** — edits in one pane are immediately visible in the other
- **Close split** (`Ctrl+Shift+\`) — return to single pane, preserving active pane's state
- **Focus other pane** (`Cmd+]` on macOS, `Ctrl+`` on Windows/Linux)

### Trace Mode

- **Toggle trace** (`Alt+T` / `⌥T`) — highlight formula dependencies for the selected cell
- **Precedents** (inputs) shown in green tint, **dependents** (outputs) in purple
- **Jump to precedent** (`Ctrl+[` on Windows/Linux, `⌥[` on macOS) — cycle through inputs
- **Jump to dependent** (`Ctrl+]` on Windows/Linux, `⌥]` on macOS) — cycle through outputs
- **Return to source** (`F5` on Windows/Linux, `⌥↩` on macOS) — snap back to original cell
- **Invalid input warning** — status bar shows `⚠ N marked invalid (F8)` when precedents have validation failures
- **Theme-aware colors** — trace highlights respect your theme (Ledger Dark, Slate, Light, VisiCalc, Catppuccin)
- **Performance safe** — capped at 10,000 traced cells

### Trace + Validation Integration

- **Honest composition** — trace shows causality, validation shows integrity, no graph pollution
- **Actionable badge** — `F8` jumps to invalid inputs directly from trace mode
- **"Marked invalid"** wording — system is explicit about what it knows (no implied omniscience)
- **Modal-safe** — trace shortcuts blocked during validation dropdown or dialog

### Status Bar

Live affordance surface that teaches shortcuts:
```
Trace: A1 | 3 prec | 2 dep | Ctrl+[ ] | Back: F5 | ⚠ 2 marked invalid (F8)
```

---

## 0.3.1

Editing & Keyboard Polish

### Formula Editing

- **Multi-color reference highlighting** in the grid and formula bar with stable colors while typing (no color jumping during edit sessions)
- **Caret vs Point mode** for formula navigation:
  - Caret mode: arrow keys move the text cursor inside the formula
  - Point mode: arrow keys pick cell references
  - Auto-switching detects when you're at a ref insertion point (after `(`, `,`, operators)
  - F2 toggles modes with override latch (toggle sticks until you type)
- Arrow keys in formula mode now behave consistently across all directions

### Data Entry

- **Commit-on-arrow**: typing a value and pressing an arrow key commits the edit and moves selection — faster grid entry without extra keystrokes

### Clipboard

- **Multi-selection paste**: copying a single cell and pasting into a selected region fills all selected cells
- Formulas pasted to multiple cells adjust references relative to each destination cell

### Bug Fixes

- Sheet tab renaming is now reliable: double-click rename, cursor movement, selection, backspace/delete, enter/escape, click-away confirm all work correctly
- Fixed formula mode not activating immediately when typing `=`
- Fixed arrow keys not working after confirming a formula (no longer requires Escape first)

---

## 0.3.0

Preview the past. Rewind the workbook. Verify it in CI.

### Provenance History (Pro)

VisiGrid records *why* the grid changed — not just *that* it changed.

- **History tab** shows a git-log-style list of high-level actions (Paste, Fill, Sort, Clear, Multi-edit).
- **Select an entry** to view a canonical, read-only Lua snippet describing the action in deterministic A1 notation.
- **Copy the Lua snippet** to share, document, or audit how a sheet was produced.
- **Filter history** by label or scope.

**Pro feature:** View + Copy Lua provenance. Free users see the history list and can upgrade to export provenance.

**Shortcut:** `Ctrl+Shift+Y` opens History.

### Soft Rewind Preview (Pro)

Hold Space on a history entry to preview the workbook state *before* that action — without mutating anything.

- **Space + ↑/↓ scrubbing**: Navigate through history previews while holding Space.
- **Preview banner**: Clear "PREVIEW" status with action summary and position [N/M].
- **Preview safety gates**: Aborts with explicit errors on unsupported actions or integrity issues — no silent skips, no wrong previews.
- **Sort-aware preview**: Preview replays include sort state with lightweight `PreviewViewState` (no full app snapshot).

### Hard Rewind (Pro)

Commit to a preview and revert the workbook to that historical state.

- **"Rewind to here..."** button in history detail panel.
- **Two-phase commit**: Builds plan, validates fingerprint, then atomically applies.
- **Audit trail**: Appends a non-undoable `Rewind` record with 128-bit blake3 fingerprint.
- **Confirmation dialog**: Shows discard count and target context badge.

### CLI Replay (CI-Ready)

New command for headless provenance verification. Designed for CI pipelines: verify provenance scripts deterministically.

```bash
vgrid replay script.lua --verify      # Verify fingerprint
vgrid replay script.lua -o output.csv # Export to CSV/TSV/JSON
vgrid replay script.lua --fingerprint # Print fingerprint only
vgrid replay script.lua --verify -q   # CI mode (quiet)
```

- Full Lua bindings for all `grid.*` operations.
- Nondeterministic function detection (NOW, RAND, TODAY, RANDBETWEEN) — fails `--verify` with clear error.
- Golden test scripts in `tests/golden/`.

### Named Range Intelligence (Pro)

Named ranges are now first-class model entry points.

- **Named range details** show value preview, depth, verified status, and usage count.
- **Quick Open** (`Ctrl+P`) includes named ranges by default.
- **One-click tracing** highlights dependencies for the selected named range.

### Dialog Standardization

Reusable dialog primitives in `gpui-app/src/ui/`:

- `modal.rs` — backdrop + centering
- `dialog_frame.rs` — DialogFrame, DialogSize
- `button.rs` — consistent button styles

Migrated 10 dialogs to shared components.

### Also

- macOS: Added Help → License menu item
- Replay semantics match live app (validation replace-in-range, named range full payloads)
- History fingerprinting now cryptographic and order-sensitive (blake3)
- Theme refresh (contrast + readability improvements)
- Formula bar enhancements

---

## 0.2.7

- Pro Inspector trust-focused redesign

## 0.2.6

- Reliability & data-safety release

## 0.2.5

- AutoFilter
- Sort

## 0.2.4

- macOS polish
- Freeze panes fix

## 0.2.3

- Multi-color formula references
- F1 inspector peek

## 0.2.2

- Cell borders
- Paste Values (`Ctrl+Shift+V`)

## 0.2.1

- Fill handle
- Background colors

## 0.2.0

- Cross-sheet references
- Zoom controls
- 107 formula functions
