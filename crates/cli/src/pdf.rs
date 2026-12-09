//! `vgrid convert -t pdf`: the pages File > Export PDF would produce, without
//! the app. Capture, pagination and rendering all live in `visigrid-print`;
//! this module only decides which sheets go in and with what page setup.

use std::path::Path;

use visigrid_engine::print_setup::{PrintPaper, PrintScale};
use visigrid_engine::sheet::Sheet;
use visigrid_io::json::SheetLayout;
use visigrid_print::snapshot::{capture, SheetView, Snapshot};
use visigrid_print::{AxisItem, PageSettings, GRID_UNIT_PT};

use crate::convert::ExcelSheets;
use crate::{sheet_ops, CliError, Format, PdfPaper, PdfScale};

// The grid's defaults (gpui-app/src/settings/cell_sizes.rs) and its cell font.
const COLUMN_WIDTH: f32 = 96.0;
const ROW_HEIGHT: f32 = 28.0;
const FONT: &str = "IBM Plex Sans";
const FONT_SIZE: f32 = 11.0;

#[allow(clippy::too_many_arguments)]
pub(crate) fn convert(
    input: Option<&Path>,
    input_format: Format,
    workbook_in: bool,
    sheet_arg: Option<&str>,
    output: Option<&Path>,
    paper: Option<PdfPaper>,
    landscape: bool,
    scale: Option<PdfScale>,
    delimiter: char,
    csv: &visigrid_io::csv::CsvOptions,
    xlsx_options: &mut visigrid_io::xlsx::ImportOptions,
    quiet: bool,
) -> Result<(), CliError> {
    let output = output
        .filter(|p| p.as_os_str() != "-")
        .ok_or_else(|| CliError::args("pdf output requires -o FILE"))?;

    // A table format is one sheet with the grid's default sizes.
    let single;
    let (sheets, layouts, excel): (Vec<&Sheet>, Vec<SheetLayout>, ExcelSheets) = if workbook_in {
        let (wb, layouts, _, excel) =
            crate::convert::read_workbook_with_hidden(input, input_format, xlsx_options)?;
        single = wb;
        (single.sheets().iter().collect(), layouts, excel)
    } else {
        let sheet = match input {
            Some(path) => {
                crate::convert::read_file(&path.to_path_buf(), input_format, csv, None, xlsx_options)?
            }
            None => crate::convert::read_stdin(input_format, delimiter, csv, 0, 0)?,
        };
        single = visigrid_engine::workbook::Workbook::from_sheets(vec![sheet], 0);
        (single.sheets().iter().collect(), vec![SheetLayout::default()], ExcelSheets::default())
    };
    let hidden = &excel.hidden;

    // --sheet prints exactly that sheet, hidden or not: asking for it by name
    // is asking to see it. Otherwise hidden sheets stay out, as they stay out
    // of what someone opening the file sees.
    let wanted: Vec<usize> = match sheet_arg {
        Some(arg) => vec![sheet_ops::resolve_sheet_by_arg(&single, arg)?],
        None => (0..sheets.len()).filter(|i| !hidden.contains(i)).collect(),
    };
    if wanted.is_empty() {
        return Err(CliError::format("every sheet in the workbook is hidden")
            .with_hint("name one with --sheet to print it anyway"));
    }

    let default_layout = SheetLayout::default();
    let mut pages: Vec<(Snapshot, PageSettings)> = Vec::new();
    let mut skipped = Vec::new();
    let mut dropped_titles = Vec::new();
    for &index in &wanted {
        let sheet = sheets[index];
        let layout = layouts.get(index).unwrap_or(&default_layout);
        let mut setup = sheet.print_setup.clone();
        // A sheet nobody set up for printing gets page numbers, so the pages
        // of a multi-sheet file say which sheet they belong to. Page setup
        // read from an Excel file is somebody's, even when it equals ours.
        let from_file = excel.page_setup.contains(&index);
        let unset = setup.is_default() && !from_file;
        if unset {
            setup.page_numbers = true;
        }
        if let Some(paper) = paper {
            setup.paper = match paper {
                PdfPaper::A4 => PrintPaper::A4,
                PdfPaper::Letter => PrintPaper::Letter,
                PdfPaper::Legal => PrintPaper::Legal,
            };
        }
        setup.landscape |= landscape;
        if let Some(scale) = scale {
            setup.scale = match scale {
                PdfScale::FitColumns => PrintScale::FitColumns,
                PdfScale::Actual => PrintScale::Actual,
                PdfScale::FitSheet => PrintScale::FitSheet,
            };
        }
        let view = view(sheet, layout);
        let snapshot = match setup.area {
            Some(area) => visigrid_print::setup::capture_area(sheet, &view, area, FONT, FONT_SIZE),
            None => capture(sheet, &view, None, FONT, FONT_SIZE),
        };
        let snapshot = match snapshot {
            Ok(s) => s,
            // An empty sheet is not an error in a workbook that has others.
            Err(e) if e.starts_with("Nothing visible") => {
                if sheet_arg.is_some() {
                    return Err(CliError::format(format!("sheet {:?} has nothing to print", sheet.name)));
                }
                skipped.push(sheet.name.clone());
                continue;
            }
            Err(e) => return Err(CliError::format(format!("sheet {:?}: {e}", sheet.name))),
        };
        let resolve = |setup: &visigrid_engine::print_setup::PrintSetup| {
            visigrid_print::setup::page_settings(&snapshot, setup)
                .map_err(|e| CliError::format(format!("sheet {:?}: {e}", sheet.name)))
        };
        // Excel repeats any band of rows; here they must be the top rows of
        // what prints, and hidden rows or merges can break that after import.
        // The app says so in its dialog. Here the sheet still prints.
        if from_file
            && setup.repeat_rows.is_some()
            && !resolve(&setup).is_ok_and(|s| visigrid_print::pdf::plan(&snapshot, &s).is_ok())
        {
            setup.repeat_rows = None;
            dropped_titles.push(sheet.name.clone());
        }
        // Someone exporting from the app sees the preview and changes the
        // setup when a wide sheet shrinks to nothing. Nobody is looking here,
        // so a sheet with no saved setup and no --scale tries, in order: as
        // is, landscape, full size across several pages (where a column wider
        // than the page is held to the page and wrapped). The first with
        // readable text wins; failing that, the one with the least small text,
        // and of those the one that prints largest.
        let mut candidates = vec![setup.clone()];
        if unset && scale.is_none() {
            let mut wide = setup.clone();
            wide.landscape = true;
            let mut full = wide.clone();
            full.landscape = setup.landscape;
            full.scale = PrintScale::Actual;
            candidates.extend([wide, full]);
        }
        let mut best: Option<(usize, f64, PageSettings)> = None;
        let mut first_error = None;
        for candidate in &candidates {
            let settings = resolve(candidate)?;
            match visigrid_print::pdf::plan(&snapshot, &settings) {
                Ok(plan) => {
                    let small = plan.readability().cells_below_threshold;
                    if best.as_ref().is_none_or(|(least, scale, _)| {
                        small < *least || (small == *least && plan.scale() > *scale)
                    }) {
                        best = Some((small, plan.scale(), settings));
                    }
                    if small == 0 {
                        break;
                    }
                }
                Err(e) => {
                    first_error.get_or_insert(e.to_string());
                }
            }
        }
        let Some((_, _, settings)) = best else {
            return Err(CliError::format(format!(
                "sheet {:?}: {}",
                sheet.name,
                first_error.unwrap_or_default()
            )));
        };
        pages.push((snapshot, settings));
    }
    if pages.is_empty() {
        return Err(CliError::format("nothing to print: every visible sheet is empty"));
    }

    let refs: Vec<_> = pages.iter().map(|(s, p)| (s, p)).collect();
    let out = visigrid_print::pdf::render_sheets(&refs, || false).map_err(CliError::format)?;
    visigrid_print::pdf::save_atomic(output, &out.bytes).map_err(CliError::io)?;

    if !quiet {
        eprintln!(
            "Wrote {} ({} {}, {} {})",
            output.display(),
            pages.len(),
            if pages.len() == 1 { "sheet" } else { "sheets" },
            out.pages,
            if out.pages == 1 { "page" } else { "pages" },
        );
        let hidden_left_out = if sheet_arg.is_none() { hidden.len() } else { 0 };
        if hidden_left_out > 0 {
            eprintln!("note: {hidden_left_out} hidden sheet(s) left out; name one with --sheet to print it");
        }
        // What the file's own page setup asked for and did not get.
        for warning in &excel.page_setup_warnings {
            eprintln!("note: {warning}");
        }
        for name in &dropped_titles {
            eprintln!("note: sheet {name:?}: the file's repeated header rows are not the top rows of what prints; they do not repeat");
        }
        if !skipped.is_empty() {
            eprintln!("note: empty sheet(s) left out: {}", skipped.join(", "));
        }
        if out.clipped_cells > 0 {
            eprintln!(
                "note: text is cut off in {} cell(s), e.g. {}",
                out.clipped_cells,
                out.clipped_addresses.join(", ")
            );
        }
        if out.small_text_cells > 0 {
            eprintln!(
                "note: {} cell(s) print smaller than {}pt; --scale actual prints full size across more pages",
                out.small_text_cells,
                visigrid_print::READABILITY_THRESHOLD_PT
            );
        }
    }
    Ok(())
}

/// The sheet's visible rows and columns, down to the last one that holds
/// anything. An imported sheet is 1,048,576 x 16,384; handing all of that to
/// the capture would spend its time on rows nothing is in.
fn view(sheet: &Sheet, layout: &SheetLayout) -> SheetView {
    let (mut last_row, mut last_col) = (0, 0);
    for (r, c) in sheet
        .cells_iter()
        .map(|(p, _)| p)
        .chain(sheet.spill_receiver_coords())
        .chain(sheet.merged_regions.iter().map(|m| m.end))
        .chain(sheet.print_setup.area.map(|a| (a.end_row, a.end_col)))
    {
        last_row = last_row.max(r);
        last_col = last_col.max(c);
    }
    let last_row = last_row.min(sheet.rows.saturating_sub(1));
    let last_col = last_col.min(sheet.cols.saturating_sub(1));
    SheetView {
        rows: (0..=last_row)
            .filter(|r| !layout.hidden_rows.contains(r))
            .map(|r| AxisItem {
                source_index: r,
                size_pt: f64::from(*layout.row_heights.get(&r).unwrap_or(&ROW_HEIGHT)) * GRID_UNIT_PT,
            })
            .collect(),
        columns: (0..=last_col)
            .filter(|c| !layout.hidden_cols.contains(c))
            .map(|c| AxisItem {
                source_index: c,
                size_pt: f64::from(*layout.col_widths.get(&c).unwrap_or(&COLUMN_WIDTH)) * GRID_UNIT_PT,
            })
            .collect(),
    }
}
