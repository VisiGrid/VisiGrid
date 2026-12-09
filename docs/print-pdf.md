# Print and PDF implementation

Status: PDF export includes a visual print preview, optional printed gridlines,
repeated top rows, and per-sheet saved print setup.
Native printer submission remains separate work.

## Export a PDF

Choose **File → Export PDF…** (also available in the command palette).
Select Active sheet or Selected range, A4/Letter/Legal, portrait/landscape,
Fit columns/Actual size/Fit sheet, optional page numbers, and **Print gridlines**
(default off). The right pane shows the actual generated PDF on white paper.
Previous/Next (or PgUp/PgDn) navigate pages; zoom and Fit page change only the
preview view. Page setup changes regenerate the document in the background.
Page count, scale, smallest text size, clipping, and font notices appear before
export. Export saves the same cached PDF bytes shown in preview. Use a filename
ending in `.pdf`. The receipt and an explicit **Open PDF** button remain visible
after saving.

**Repeat top rows** adds/removes leading visible rows from the captured print
area. The displayed source row range repeats on every page. Hidden/filtered
rows stay omitted; a header boundary cannot split a merge or consume all body
rows. This first UI supports leading header bands, not arbitrary interior rows.

**Use selection** sets a print area from the current selection (including
intersecting merges). **Clear print area** returns to automatic bounds. A saved
area is a source rectangle, so sorting does not pull unrelated cells into it.
A sorted selection that does not form one source rectangle is rejected.
Scope can temporarily override a saved area with Active sheet or Selected range.
Headers must remain a leading band of that scope; incompatible scopes/sorts show
an error rather than silently repeating other rows.

Page controls edit a temporary preview. **Save setup to sheet** applies paper,
orientation, scaling, gridlines, page numbers, print area, and repeated rows to
that sheet as one undoable action. Save the workbook normally to persist it on
disk. Closing without Save setup discards preview changes; exporting a PDF alone
does not modify the workbook. Reopening preview uses the sheet's saved area and
setup. Settings belong to the sheet, follow sheet copies/reordering, and do not
change formula results or semantic fingerprints.

The dialog identifies the captured sheet, aligns layout controls, and stacks
settings above the preview in narrower windows. Settings and the preview canvas
scroll independently. Success, destination, and warnings are separate items;
changing any setting clears the previous receipt. Clicking a setting also moves
keyboard focus to it. Progress distinguishes preparing the preview, choosing a
destination, and saving the PDF. The successful-export action reads **Export again…**.

- The adapter captures current calculated display values, dimensions, effective
  conditional formats, agent roles, merges, and the active sort/filter/hide view.
  Screen zoom is not an input. Export uses current cached calculations (including
  manual-calculation mode), does not force volatile recalculation, and does not
  change the workbook path or mark it saved.
- Automatic bounds use nonempty displayed values, excluding covered/hidden cells,
  empty formula results, and distant formatting. Select a rectangle to include
  intentional blank formatting. Intersecting merges expand the selected scope.
  Merges made discontinuous by sorting fail with a clear explanation.
- Capture is synchronous; encoding, shaping, and disk writes run in the background.
  Closing or changing settings discards stale render results and checks cancellation
  between pages/cells. Page changes coalesce while a bitmap is rendering. Saving
  uses a synced temporary sibling followed by atomic replacement. Rendering errors
  cannot truncate an existing destination.
- The optional `pdf` feature connects the engine adapter to Krilla and cosmic-text.
  Advanced shaping handles bidi and font fallback; resolved fonts are embedded in
  searchable vector output. The app's bundled IBM Plex Sans faces are always
  available. Other scripts depend on locally installed fallback fonts; missing
  glyphs fail instead of silently producing tofu. Missing requested families are
  reported. Text wraps within existing row heights; export never resizes the sheet.
  The one exception is a column wider than the page, below: its rows are taller
  on paper, and the sheet itself is still untouched.
- Explicit fills, font styling, alignment, borders, wrapped text, merges, and
  left-aligned overflow are rendered. Semantic styles use a light paper palette;
  desktop selection and theme backgrounds are omitted. Printed gridlines are a
  separate setting from the editing grid: light gray lines within the captured
  print area, beneath fills and explicit borders, with no internal merged-cell
  lines. They do not add cells to the print area or modify workbook formatting.
- The optional `preview` feature includes `pdf` and [Hayro 0.7.1](https://github.com/LaurenzV/hayro)
  (MIT/Apache-2.0). It rasterizes the generated PDF with embedded fonts, one page
  at a time, at a maximum 2400-pixel long edge. Zoom is 50–200% or Fit page;
  exported text remains vector/searchable regardless of preview resolution.
  Rasterization runs in the background and cannot be interrupted mid-page; stale
  results are discarded. Unsupported rendering elements produce a visible preview
  error instead of an incomplete image; the generated PDF can still be exported.

### A column wider than the page

At Actual size a column wider than the page body cannot be placed on any page.
Fit columns and Fit sheet place it by shrinking the whole sheet until it fits,
which leaves every other column too small to read. So at Actual size (and at a
custom scale) such a column is printed as wide as the page body, less any
repeated columns, with its text wrapped:

- It applies only when a column would otherwise not fit. A sheet that paginates
  as captured prints exactly as before, and the fit modes are unchanged.
- Every cell in that column wraps, whatever its own wrap setting. The column has
  a page to itself (beside any repeated columns); the other columns keep their widths and continue on the
  pages before and after it.
- A row grows to hold the wrapped lines. Page breaks are cut from the grown
  heights, and the renderer wraps with the same shaping the heights were
  measured with.
- A row grows to one page of body rows at most. Text past that is cut off and
  reported with the other clipped cells.
- Repeated header rows keep their height, since growing them would take the
  space from every page. A header too long for its row is cut off and reported.
- A cell merged down several rows keeps its height too (which of its rows
  should grow is a guess); its text wraps in the height it has. Rows that
  another column's merge joins cannot be split across pages, so they grow only
  while the block still fits on one page.
- A merge joining the wide column to another column is wider than the page
  whatever the column is held to. That sheet fails at Actual size as before,
  naming the merged columns; use a fit mode.

The captured snapshot is not changed. `visigrid_print::pdf::plan` derives the
layout and returns the page plan the renderer draws; the preview summary and
the command line both read it, so they agree with the exported pages.
`paginate` itself still only paginates what it is given.

This is an incremental export milestone, not the full print specification.
Margins are fixed at 0.5 inches; there is no workbook-wide
output, custom margin controls, PDF export page-range control, printed headings, editable
page breaks, or repeated-column controls in the dialog.
Center-across-selection fidelity and shared grid/PDF text metrics still need work.
External edits after capture do not change the export. **Refresh preview** captures
the sheet again; a workbook revision change shows a refresh notice. View-only
changes that do not increment the workbook revision may not show that notice.
The sheet/range choice also captures a fresh snapshot.

Headless QA uses the same adapter and renderer (not a shipped CLI command):

```sh
cargo run -p visigrid-print --features pdf --example export_pdf -- INPUT.xlsx OUTPUT.pdf 'Invoice' --gridlines
cargo run -p visigrid-print --features preview --example preview_pdf -- OUTPUT.pdf PAGE.ppm 1
cargo test -p visigrid-print --all-features
```

Linux workbook verification (2026-09-30): all 23 print tests, 83 cell-format
tests, and 132 XLSX tests pass (8 existing XLSX tests ignored). The original
`print-pdf-test.xlsx` exports Invoice / Long report / Wide table / Edge cases
as 1 / 4 / 1 / 1 A4 pages. Poppler confirms embedded, subsetted, Unicode-mapped
fonts; extracted output preserves all 120 unique transaction IDs and the invoice,
report, and annual totals. Hidden markers and distant blank-formatted cells do
not appear. Accented Latin, Greek, Japanese, Arabic, wrapping, merged regions,
and all seven PDF pages were visually checked. Invoice has no clipping warnings;
Edge cases correctly identifies intentional clipping at B16. The long report's
narrow date/description columns produce clipping notices; the wide portrait
table reports text below 8 pt at 53.3% scale. These notices do not resize cells.

The fixture also exposed existing import/display bugs fixed alongside export:
namespace-prefixed XLSX formatting/layout and relationship attributes now parse,
typed ISO dates import as numeric dates, and the Excel `;;;` number format hides
numeric values. Focused regressions cover these cases.

Desktop smoke test on Linux: File → Export PDF opens the settings dialog;
Tab/Space changes paper size, Enter opens the native save prompt, and exporting
Invoice produces a one-page Letter PDF with the correct date and $1,128.24 total.
The success receipt stays open, and cancelling a second native save prompt
returns to the settings without overwriting the file. The workbook remains an
XLSX import. `cargo clippy --no-deps -p visigrid-print --all-features --all-targets
-- -D warnings` passes; existing dependency warnings remain outside this crate.

Preview/gridline verification (2026-09-30): all 25 print tests pass, including
pixel checks for gridlines on/off, merged interiors, explicit white fills,
explicit borders, bounded print scope, shaped text, invalid preview requests,
and unchanged PDF bytes across preview resolutions. Print Clippy passes with
all features and targets. All seven fixture pages render through Hayro; side-by-side
Poppler comparisons preserve geometry, styling, Japanese, Arabic, and clipping.
Gridlines preserve the 1 / 4 / 1 / 1 page counts, all 120 transaction IDs, and
the invoice/report/annual totals.

Desktop preview smoke test on Linux: the invoice renders with gridlines off/on;
zoom and Fit page leave the export scale unchanged. The dialog fits both
1400×1100 and the app's minimum-width 1000×800 window. PgDn navigates the
four-page report; rapid paper/orientation changes show the final selected layout,
and closing during regeneration then reopening does not display stale results.
Saving from preview produces a one-page A4 PDF with visible gridlines and the
correct invoice total; cancelling a second native save prompt returns to preview.
The final desktop build completed successfully. macOS and Windows UI QA remains
outstanding.

The product proposal and research live in the planning repository:

- [Print/PDF proposal](../../../planning/visigrid/features/print-pdf-spec.md)
- [Excel complaint research](../../../planning/visigrid/features/print-pdf-excel-research.md)

## Implemented contract

`visigrid-print` has no default dependencies and no GPUI, workbook, printer, or
filesystem dependency. It paginates a caller-supplied immutable visible layout.

- Dimensions are physical points. Unzoomed grid dimensions convert at 0.75
  points per logical unit. Screen DPI, zoom, and default printer are not inputs.
- Source coordinates are retained independently of visible row/column positions.
  The caller supplies visibility and display order; hidden positions are absent.
- Letter, Legal, A4, portrait/landscape, nonnegative margins, and an optional
  fixed 18-point footer reservation determine the page body.
- Actual size and custom scale (10–400%) paginate in both dimensions. Fit columns
  and Fit sheet shrink only, with a 10% lower bound and an explicit limiting
  dimension. Fits below that limit fail rather than silently violating the fit.
- Breaks occur between whole rows/columns and never cross a merge. Merge spans
  combine transitively on an axis. An indivisible group larger than the available
  body fails with its visible positions instead of clipping or looping. (The PDF
  path first holds a lone too-wide column to the page; see "A column wider than
  the page". Pagination never resizes its input.)
- Repeated titles are leading visible axis counts. They consume space on every
  page and occur only once per page. A title boundary cannot cross a merge, and
  titles must leave both a body position and physical space for it.
- Pages are ordered down then over. Exact boundaries do not add trailing pages.
- A page references bands rather than duplicating cell data. `PagePlan::rect`
  resolves cell/merge positions, including repeated titles, for any renderer.
- Readability reports actual scaled font size and unique cells below 8 pt. The
  threshold is a proposed usability heuristic, not an accessibility standard.
- Inputs are validated and output is bounded to one million visible cell
  positions and one thousand pages. Invalid/empty inputs return typed errors.

The caller is responsible for resolving print scope, range expansion at merges,
calculation state, effective formatting, font selection, and merge geometry
after filtering/sorting. The optional `snapshot` module implements the first workbook adapter; the pure
layout API itself does not resolve these inputs.
Only nonempty displayed text origins belong in `LayoutInput::text`.

## Saved setup storage and structural edits

The engine owns `Sheet::print_setup`. Native schema v10 adds a versioned
`sheet_print_setup` table; pre-v10 files default to automatic bounds, A4 portrait,
Fit columns, no gridlines/page numbers/headers. Single-sheet, workbook, metadata,
and full GUI/CLI native save paths all preserve setup. Unsupported setup versions
or malformed settings fail to load rather than being silently discarded. Full
JSON interchange includes the additive `print_setup` field. XLSX/ODS print-setup
interchange is not implemented in this pass.

Source-coordinate areas and header ranges shift when rows/columns are inserted
before them, expand for insertions inside, shrink for partial deletions, and
clear when fully deleted. Insertion at the first row/column shifts the range;
insertion just after its end does not expand it. Grid bounds clamp shifted ends.
Desktop structural undo restores the exact prior setup, including a wholly
deleted range; redo applies the structural edit again. Saving setup uses a small
before/after settings action rather than cloning the workbook.

Linux setup verification (2026-09-30): 28 print tests, 3 native/JSON setup
integration tests, 2 engine range tests, and the history identity/replay test
pass. The native-file regression suite passes 40 tests with one existing ignored
test. Print-package Clippy passes with `--no-deps --all-features --all-targets
-- -D warnings`; dependency linting still reports pre-existing engine warnings.
The desktop build and smoke test cover repeated rows 1:4, gridlines, setup
undo/redo, A1:F60 print area, saving/reopening a native workbook, and keyboard
scrolling at 1000×800. A four-page headless PDF contains all 120 transactions
once with headers on each page; the two-page GUI export contains only the 56
transactions inside the saved area, also once, with repeated headers. Rendered
second pages were inspected; the fixture's existing narrow-column clipping is
reported by preflight.

Native schema v11 fixes the merge-storage issue found during reopen QA. Merges
are stored per sheet; migration assigns legacy merge rows to the active sheet
recorded in the file. Older writers omitted merges from other sheets, so those
missing merges must be recovered from the original workbook. The legacy table
remains for compatibility, while the new table is authoritative for v11 readers.

Frozen-row rendering stacks the header band vertically. Grid cells and merge/text
overlays clamp the scrolling body to the frozen boundary; Home, selection-to-start,
and file-open navigation preserve the same boundary. This prevents duplicate
headers and text overlays displaced into the first body rows.

Follow-up verification (2026-09-30): 3 frozen-overlay/navigation tests, 5 native
merge/print-setup integration tests, and 40 native regression tests pass (one
existing ignored test). Linux visual checks cover the original XLSX, a migrated
copy of the affected native file, Ctrl+Shift+Home selection, sequential row
headers, and clicking B5 immediately below the frozen band at 1000×800.

## PDF backend spike

The optional `pdf-spike` feature enables Krilla 0.8.2 (MIT/Apache-2.0) for the
`pdf_spike` example. It generates a two-page styled fixture from the same page
plan, including a merged title, repeated headers, borders, Unicode text, footer,
and the app's existing IBM Plex fonts. The production `pdf` feature now uses Krilla with externally shaped runs;
`pdf-spike` remains an example-only feature.

Backend finding: Krilla's `draw_text` convenience API explicitly does not perform
bidi resolution or font fallback and supports only a single script per call.
The fixture therefore exercises Latin text with accented letters and currency
symbols. The production renderer uses cosmic-text shaped runs through `draw_glyphs`;
this original spike alone is not Unicode coverage QA.

```sh
cargo test -p visigrid-print --all-features
cargo clippy -p visigrid-print --all-features --all-targets -- -D warnings
cargo run -p visigrid-print --features pdf-spike --example pdf_spike -- /tmp/visigrid-print-spike.pdf
pdfinfo /tmp/visigrid-print-spike.pdf
pdffonts /tmp/visigrid-print-spike.pdf
pdftotext -layout /tmp/visigrid-print-spike.pdf -
pdftoppm -scale-to 1200 -png /tmp/visigrid-print-spike.pdf /tmp/visigrid-print-spike
```

Use a new output path for each prototype run: the example refuses to overwrite
an existing file. Its direct fixture writer is not the production atomic-export
implementation.

Initial Linux verification (2026-09-29): 17 pagination tests pass with and
without the optional backend. The fixture exports two Letter pages; Poppler
reports both fonts embedded, subsetted, and Unicode-mapped. Text extraction
contains each of the 58 report items once, the title/header twice, accented text,
currency symbols, and both page numbers. Both rendered pages were visually
inspected for clipping, spacing, and header/footer placement. This does not
qualify macOS, Windows, native printers, or arbitrary workbook rendering.

## Linux system printing

**File → Print…** or **Ctrl+P** opens the existing preview. Its primary Print
button (or Enter) opens the system print dialog. **File → Export PDF…** keeps
Enter bound to exporting; Ctrl+P and the Print button work from either preview.
The command palette also exposes Print.

The optional `native-print` adapter uses the
[XDG desktop Print portal](https://flatpak.github.io/xdg-desktop-portal/docs/doc-org.freedesktop.portal.Print.html)
through ashpd. `PreparePrint` collects the printer, copies, page ranges and other
printer options. VisiGrid seeds the paper, orientation, margins and 100% scale
from the preview. A subsequent `Print` call sends the exact cached PDF and the
returned token, without showing a second dialog or rerendering the workbook.
The adapter encodes PreparePrint options directly and reads the token plus output
format from its response: ashpd 0.13.13 uses incompatible option names/format
casing in its typed PreparePrint API. A regression test covers the portal's
underscore-separated option keys and GTK's lowercase `pdf` response.
Changing paper, scale or number-up in the system dialog can change the physical
output; change layout in the preview first when checking pagination.

While the system dialog is active, the preview's layout controls and Close button
are disabled. Cancel in the system dialog to return to the same preview. A
cancelled request is not an error. A successful request says **Print request
submitted. Check your printer’s queue.** This acknowledges submission, not
physical completion. Subsequent job management belongs to the system queue.
Failures are reported in the preview; technical details go to the application
log. Some backends report dismissing the dialog with Escape as an unsuccessful
request instead of cancellation; this produces the neutral **Print request
wasn’t completed** message. There are no automatic retries that could duplicate a job.

The PDF is staged in an anonymous, mode-0600 temporary file and passed as a file
descriptor, kept open through the portal response. No named spool file remains.
Printer choices are not saved in the workbook and printing does not edit cells
or commit unapplied print setup.

Linux requires a running `xdg-desktop-portal` and a backend implementing its Print
interface. If unavailable, Export PDF remains usable. This initial adapter has
no exported Wayland parent handle, so the compositor manages the system dialog
as a separate window. macOS and Windows native printing remain unimplemented;
the preview keeps Export PDF as its primary action and disables the Print button
there, with a hint to print the exported document using a PDF viewer.

The transport tests cover cancellation before submission, exact PDF bytes,
temporary-file permissions, paper/orientation conversion, and unsuccessful
submission. The `system_print` example exercises the real portal independently
of the GUI:

```sh
cargo run -p visigrid-print --features native-print --example system_print -- report.pdf letter
```

For manual QA, cancel once, then choose **Print to File** with a fresh PDF output
path. A file-printer check does not qualify physical printers, duplex, copy
counts, or printer-specific page-range processing.

Linux desktop QA (2026-09-30, GTK backend, portal v4): File → Print, Ctrl+P and
the command palette open preview; Ctrl+P/Enter open the native dialog from the Print entry.
Cancel returns to the same preview, and a subsequent request succeeds. Export
PDF retains its own primary action and Enter-to-save behavior. Ctrl+Shift+P
still opens the command palette. The footer remains usable at 1000×800, including
the Open PDF button and submission message. Print to File produced four A4 pages
byte-for-byte identical to an export from the same cached preview (38,906 bytes;
SHA-256 `0766e13fc9fd020d39cc6359e5ab0e0964f3374237282c0f49f0113b76d5ab1d`).
No physical printer job was submitted during these checks.
The final rebuilt app also verified the neutral unsuccessful-request message
after dismissing GTK's dialog with Escape, with preview controls reenabled.

Automated verification: all 33 tests passed with `cargo test -p visigrid-print
--all-features`, and the Linux desktop build passed. The manual helper also
returned a clear unavailable-service error against a nonexistent session bus,
without opening a dialog or submitting a job.

Strict lint verification: `cargo clippy -p visigrid-print --all-features
--all-targets --no-deps -- -D warnings` passed. Existing warnings in dependency
crates are outside this targeted lint check.

## From the command line

`vgrid convert -t pdf` writes the same pages without opening the app:

```sh
vgrid convert report.xlsx -t pdf -o report.pdf
vgrid convert report.xlsx -t pdf -o summary.pdf --sheet Summary --paper letter
```

It reads whatever `vgrid convert` reads (`.xlsx`, `.xls`, `.ods`, `.sheet`,
json-full, CSV, TSV) and uses the capture and renderer above, so a sheet prints
as File > Export PDF prints it.

- **Sheets.** Every sheet goes into one document, each starting on a new page.
  Sheets an Excel file marks hidden are left out, and so are empty sheets; the
  command says how many. `--sheet NAME` prints exactly that sheet, hidden or
  not. Hidden rows and columns never print.
- **Page setup.** A sheet's saved setup (paper, orientation, scaling, gridlines,
  page numbers, print area, repeated header rows) is used as saved. `--paper`,
  `--landscape` and `--scale` override it for every sheet printed.
- **A sheet with no saved setup** gets A4, page numbers, and the first of these
  that keeps its text at 8pt or more: columns fitted to a portrait page, columns
  fitted to a landscape page, full size with columns continuing on further
  pages. Full size holds a column wider than the page to the page and wraps it,
  so one very wide column no longer forces the shrunken layout. When none does, it takes the one with the least small text. In the app
  a person sees the preview and chooses; here nobody is looking.
- **Limits.** 1,000 pages for the whole document and 1,000,000 cell positions a
  sheet. Past either the command fails and writes nothing.
- **Notes on stderr** name cells whose text is cut off and count cells that
  print below 8pt. `-q` silences them. The exit status is 0 either way.
- **Fonts.** IBM Plex Sans is built in, so a machine with no fonts installed
  still produces text. A font the sheet names is used when the machine has it
  and replaced by Plex when it does not. Scripts Plex lacks (Chinese, Japanese,
  Korean, Arabic) need a system font that covers them.
- Charts and images are not printed, as in the app.

An Excel file's own page setup is read on import (next section), so such a
sheet prints the way its author set it up, with no flags. What the file asks
for and VisiGrid cannot do is listed on stderr as a note.

A build without PDF output: `cargo build -p visigrid-cli --no-default-features`.

## Excel page setup

Opening an `.xlsx` or `.xlsm` reads each sheet's page setup into its saved
print setup, so Export PDF and `vgrid convert -t pdf` start from what the
author chose:

| In the file | Becomes |
| --- | --- |
| `_xlnm.Print_Area`, one range | Print area |
| `_xlnm.Print_Titles`, rows | Repeated header rows |
| `<pageSetup paperSize>` 1, 5, 9 (absent is 1) | Letter, Legal, A4 |
| `<pageSetup orientation>` | Portrait or landscape |
| `fitToPage`, 1 wide by any number tall | Fit columns |
| `fitToPage`, 1 wide by 1 tall | Fit sheet |
| No `fitToPage` | Actual size |
| `<printOptions gridLines>` | Print gridlines |

A sheet counts as set up only when its file states something other than the
defaults: a print area, repeated rows or columns, landscape, fit-to-page, a
scale other than 100%, gridlines, or a paper other than Letter and A4. A bare
`<pageSetup>` does not count. LibreOffice writes one on every sheet and Excel
on every sheet that was printed once, and treating those as set up would take
the default fit-columns setup away from files nobody set up.

A sheet that is set up gets Excel's reading of what it leaves unsaid: Letter,
portrait and actual size are Excel's defaults, not VisiGrid's A4 and fit
columns. A sheet that is not set up keeps the default setup, as before; a
Letter-only or A4-only statement on such a sheet is not applied.

What has no equivalent is reported as an import warning and never stops the
import:

- Another paper size prints on A4.
- A custom percentage prints at actual size. So does fitting to a page count
  other than one wide; one wide by several tall prints as fit columns.
- A print area made of several ranges is not used at all and the whole sheet
  prints. Taking the first range would leave out cells the author meant to print.
- A print area of whole rows or columns is read as the cells in use at import.
- Repeated columns do not repeat. Repeated rows repeat only when they are the
  top rows of what prints (see Repeat top rows above); Excel also allows a band
  further down, which is dropped.
- Headers, footers, margins, page order, centering and manual page breaks are
  not read. Page numbers stay off.

Saving as `.xlsx` writes the setup back: paper, orientation, scaling,
gridlines, print area and repeated rows. Page numbers are not written, because
Excel keeps them in a header or footer rather than a setting. A sheet with the
default setup is written with no page setup at all. One setup cannot come
back: actual size, portrait, Letter or A4 and nothing else is what a bare
`<pageSetup>` says, so it reopens as the default, and the export warns.

`vgrid convert -t pdf` treats a setup read from the file as saved even when it
equals the default, so it never swaps in its own scaling. If the file's
repeated rows turn out not to be the top rows that print (a hidden first row,
say), the command prints the sheet without them and says so; the app shows the
same condition as an error in the Export PDF dialog.

## Remaining print roadmap

1. Arbitrary repeated-row ranges and repeated columns, custom margins/scale,
   printed headings, and PDF export page-range controls. Preview and PDF share the exact
   encoded document.
2. Editable page layout and manual page breaks, with matching pagination semantics.
3. Exact shared formatting semantics for all grid cases (including center across
   selection and extent growth from text spill), richer clipping locations and
   blank-page diagnostics. A merge that joins a too-wide column to its
   neighbours still cannot print at Actual size.
4. macOS/Windows print integration. XLSX print setup is read and written (see
   Excel page setup); still unread are headers and footers, margins, custom
   scale percentages, several print ranges and other paper sizes.
5. Platform QA for font resolution, bidi/CJK output, save dialogs, cancellation,
   and replacement on macOS and Windows. Linux test results do not qualify them.

Physical printer QA remains required on Linux; macOS and Windows require their
own system-print adapters and platform verification.
