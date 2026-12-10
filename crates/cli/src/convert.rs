//! `vgrid convert` and its readers/writers/filter helpers.
//! Extracted from main.rs 2026-07-29 (pure move; visibility widened to
//! pub(crate) so main.rs and calc keep calling these).

use std::collections::HashMap;
use std::io::{self, Read, Write};
use std::path::PathBuf;

use crate::sheet_ops;
use crate::{CliError, Format, InspectFormat, PdfPaper, PdfScale, WhereClause, parse_where, resolve_where_columns, filter_row_indices, resolve_sheet};

#[derive(clap::Args, Debug, Default)]
pub(crate) struct XlsxEncryption {
    /// Encrypt XLSX output. Protected sources keep their password by default.
    /// Set VISIGRID_XLSX_OUTPUT_PASSWORD to choose a new password, including
    /// when changing the password on a protected source.
    #[arg(long, conflicts_with = "no_encrypt")]
    encrypt: bool,
    /// Write plain XLSX output even when the input workbook was password-protected.
    #[arg(long)]
    no_encrypt: bool,
}

impl XlsxEncryption {
    pub(crate) fn validate(&self, xlsx_output: bool) -> Result<(), CliError> {
        if self.encrypt && !xlsx_output {
            return Err(CliError::args("--encrypt requires XLSX output"));
        }
        Ok(())
    }
}

/// Shared XLSX output. Warnings are data-fidelity notices, so
/// they remain visible even with --quiet and never enter the binary stdout.
pub(crate) fn write_xlsx(
    workbook: &visigrid_engine::workbook::Workbook,
    path: Option<&std::path::Path>,
    layouts: Option<&[visigrid_io::xlsx::ExportLayout]>,
    encryption: &XlsxEncryption,
    source_password: Option<visigrid_io::xlsx_crypto::Zeroizing<String>>,
) -> Result<(), CliError> {
    use crate::util::{prompt_output_password, XLSX_OUTPUT_PASSWORD_ENV};
    use visigrid_io::xlsx_crypto::{encrypt_ooxml, Zeroizing};

    let (bytes, report) = visigrid_io::xlsx::export_to_buffer_with_stored_fallback(workbook, layouts)
        .map_err(CliError::io)?;
    let (bytes, notice) = if !encryption.no_encrypt && (encryption.encrypt || source_password.is_some()) {
        let (password, notice) = match (std::env::var(XLSX_OUTPUT_PASSWORD_ENV), source_password) {
            (Ok(value), _) => (Zeroizing::new(value), "XLSX output encrypted with the supplied output password."),
            (Err(std::env::VarError::NotPresent), Some(original)) =>
                (original, "XLSX output encrypted with the source workbook password."),
            (Err(std::env::VarError::NotPresent), None) =>
                (prompt_output_password().map_err(CliError::args)?, "XLSX output encrypted with the new password."),
            (Err(std::env::VarError::NotUnicode(_)), _) => return Err(CliError::args(
                format!("{XLSX_OUTPUT_PASSWORD_ENV} must be valid Unicode"))),
        };
        (encrypt_ooxml(&bytes, &password).map_err(|e| CliError::io(e.to_string()))?, Some(notice))
    } else {
        (bytes, source_password.map(|_| "warning: writing an unencrypted XLSX copy of a protected workbook."))
    };
    match path {
        Some(path) => std::fs::write(path, &bytes),
        None => io::stdout().write_all(&bytes),
    }.map_err(|e| CliError::io(e.to_string()))?;
    if let Some(notice) = notice { eprintln!("{notice}"); }
    for warning in &report.warnings {
        eprintln!("warning: {warning}");
    }
    Ok(())
}

// ============================================================================
// --select helpers
// ============================================================================

/// Find the first non-empty row in the sheet. Returns 0 if all rows are empty.
pub(crate) fn find_header_row(sheet: &visigrid_engine::sheet::Sheet, rows: usize, cols: usize) -> usize {
    for row in 0..rows {
        for col in 0..cols {
            if !sheet.get_display(row, col).trim().is_empty() {
                return row;
            }
        }
    }
    0
}

pub(crate) fn check_ambiguous_headers(canonical_headers: &[String]) -> Result<(), CliError> {
    let mut seen: HashMap<String, Vec<String>> = HashMap::new();
    for h in canonical_headers {
        let canon = h.trim();
        if canon.is_empty() { continue; }
        seen.entry(canon.to_lowercase())
            .or_default()
            .push(canon.to_string());
    }

    for (key, names) in &seen {
        if names.len() > 1 {
            return Err(CliError::args(format!(
                "ambiguous column name \"{}\" (matches: {})",
                key,
                names.join(", ")
            )));
        }
    }
    Ok(())
}

pub(crate) fn parse_rename_specs(spec: &str) -> Result<Vec<(String, String)>, CliError> {
    let mut result = Vec::new();
    for pair in spec.split(',') {
        let pair = pair.trim();
        if pair.is_empty() {
            continue;
        }
        let colon_pos = pair.find(':').ok_or_else(|| {
            CliError::args(format!("invalid --rename spec {:?}: expected OLD:NEW", pair))
                .with_hint("example: --rename 'order_number:Invoice,amount:Amount'")
        })?;
        let old_name = pair[..colon_pos].trim().to_string();
        let new_name = pair[colon_pos + 1..].trim().to_string();
        if old_name.is_empty() || new_name.is_empty() {
            return Err(CliError::args(format!("invalid --rename spec {:?}: both names required", pair))
                .with_hint("example: --rename 'order_number:Invoice'"));
        }
        result.push((old_name, new_name));
    }
    Ok(result)
}

pub(crate) fn parse_select_args(select_args: &[String]) -> Vec<String> {
    select_args
        .iter()
        .flat_map(|arg| arg.split(','))
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty())
        .collect()
}

pub(crate) fn resolve_select_columns(
    select_names: &[String],
    canonical_headers: &[String],
) -> Result<Vec<(usize, String)>, CliError> {
    // Build O(1) lookup: lowercased → (index, canonical name)
    let mut map: HashMap<String, (usize, String)> = HashMap::new();
    for (i, h) in canonical_headers.iter().enumerate() {
        let key = h.trim().to_lowercase();
        if key.is_empty() { continue; }
        map.insert(key, (i, h.clone()));
    }

    let mut result = Vec::with_capacity(select_names.len());
    let mut seen_indices = std::collections::HashSet::new();

    for name in select_names {
        let needle = name.trim().to_lowercase();
        match map.get(&needle) {
            Some((idx, canonical)) => {
                if !seen_indices.insert(*idx) {
                    return Err(CliError::args(
                        format!("duplicate column in --select: \"{}\"", name)
                    ));
                }
                result.push((*idx, canonical.clone()));
            }
            None => {
                let non_empty_count = canonical_headers.iter().filter(|h| !h.trim().is_empty()).count();
                let available: Vec<&str> = canonical_headers
                    .iter()
                    .map(|h| h.as_str())
                    .filter(|h| !h.trim().is_empty())
                    .take(25)
                    .collect();
                let suffix = if non_empty_count > 25 {
                    format!(" (+{} more)", non_empty_count - 25)
                } else {
                    String::new()
                };
                return Err(CliError::args(
                    format!("unknown column in --select: \"{}\"", name)
                ).with_hint(format!("available columns: {}{}", available.join(", "), suffix)));
            }
        }
    }

    Ok(result)
}

// ============================================================================
// convert
// ============================================================================

pub(crate) fn cmd_convert(
    input: Option<PathBuf>,
    from: Option<Format>,
    to: Format,
    output: Option<PathBuf>,
    sheet_arg: Option<String>,
    delimiter: char,
    headers: bool,
    where_clauses: Vec<String>,
    select_args: Vec<String>,
    rename: Option<String>,
    quiet: bool,
    csv: &visigrid_io::csv::CsvOptions,
    parquet_plan: bool,
    text_columns: Vec<String>,
    banded: bool,
    encryption: XlsxEncryption,
    paper: Option<PdfPaper>,
    landscape: bool,
    scale: Option<PdfScale>,
) -> Result<(), CliError> {
    encryption.validate(matches!(to, Format::Xlsx))?;
    if (paper.is_some() || landscape || scale.is_some()) && !matches!(to, Format::Pdf) {
        return Err(CliError::args("--paper, --landscape and --scale require -t pdf"));
    }
    let mut xlsx_options = visigrid_io::xlsx::ImportOptions::default();
    if (parquet_plan || !text_columns.is_empty()) && !matches!(to, Format::Parquet | Format::Duckdb) {
        return Err(CliError::args("--export-plan and --text-column require -t parquet or -t duckdb"));
    }
    if parquet_plan && output.is_some() {
        return Err(CliError::args("--parquet-plan writes JSON to stdout; omit --output"));
    }

    // Validate --where requires --headers
    if !where_clauses.is_empty() && !headers {
        return Err(CliError::args("--where requires --headers")
            .with_hint("add --headers so column names can be resolved"));
    }

    // Validate --select requires --headers
    if !select_args.is_empty() && !headers {
        return Err(CliError::args("--select requires --headers")
            .with_hint("add --headers so column names can be resolved"));
    }

    // Validate --rename requires --headers
    if rename.is_some() && !headers {
        return Err(CliError::args("--rename requires --headers")
            .with_hint("add --headers so column names can be resolved"));
    }

    // Parse rename specs early (fail fast)
    let rename_specs = match &rename {
        Some(spec) => parse_rename_specs(spec)?,
        None => vec![],
    };

    // Determine input format
    let input_format = match (&input, from) {
        (None, None) => return Err(CliError::args("stdin requires --from to specify the input format")
            .with_hint("vgrid convert --from csv -t json")),
        (None, Some(f)) => f,
        (Some(path), None) => infer_format(path)?,
        (Some(_), Some(f)) => f, // --from overrides extension
    };
    if matches!(input_format, Format::Pdf) {
        return Err(pdf_is_output_only());
    }

    // Validate --sheet is only used with multi-sheet formats
    if sheet_arg.is_some() && !matches!(input_format, Format::Xlsx | Format::Sheet | Format::JsonFull | Format::Duckdb) {
        return Err(CliError::args("--sheet is not supported for single-sheet formats")
            .with_hint("--sheet works with .sheet, .xlsx, .duckdb, and json-full inputs"));
    }

    // ── Full-fidelity path: keep the whole workbook, never collapse ──
    //
    // Everything below this block funnels through `read_file`, which returns a
    // single `Sheet` and drops the workbook, the per-sheet layout and the
    // active-sheet index on the floor. That is fine for csv/json/lines, whose
    // shape is one table anyway, and wrong for the formats that carry a whole
    // workbook: it silently discarded every sheet but one, plus every column
    // width, row height and frozen pane.
    //
    // So workbook-in/workbook-out conversions are handled here instead, before
    // the collapse — but only when no reshaping flag is present, since
    // --sheet/--where/--select/--rename all mean "give me one reshaped table"
    // and must keep their existing single-sheet semantics.
    let reshaping = sheet_arg.is_some()
        || !where_clauses.is_empty()
        || !select_args.is_empty()
        || rename.is_some();

    let workbook_in = matches!(
        input_format,
        Format::JsonFull | Format::Xlsx | Format::Sheet | Format::Duckdb
    );

    if matches!(to, Format::Pdf) {
        if banded || !where_clauses.is_empty() || !select_args.is_empty() || rename.is_some() {
            return Err(CliError::args("-t pdf prints sheets as they are; --where, --select, --rename and --banded do not apply")
                .with_hint("use --sheet to print one sheet"));
        }
        #[cfg(feature = "pdf")]
        return crate::pdf::convert(input.as_deref(), input_format, workbook_in, sheet_arg.as_deref(), output.as_deref(), paper, landscape, scale, delimiter, csv, &mut xlsx_options, quiet);
        #[cfg(not(feature = "pdf"))]
        return Err(CliError::format("this vgrid was built without PDF output"));
    }

    if banded {
        return write_banded(input.as_deref(), input_format, workbook_in, reshaping, to, output.as_deref(), delimiter, csv, quiet);
    }

    if !reshaping && workbook_in && matches!(to, Format::JsonFull | Format::Xlsx | Format::Sheet) {
        let (wb, layouts, active) = read_workbook_full(input.as_deref(), input_format, &mut xlsx_options)?;

        match to {
            // json-full always emits v2 workbook form — see docs/cli/convert.md.
            // A shape that varied with the input is what silently dropped
            // sheet 2 for anyone converting a multi-sheet file.
            Format::JsonFull => {
                let out = visigrid_io::json::export_workbook(&wb, &layouts, active)
                    .map_err(CliError::io)?;
                match &output {
                    Some(path) => std::fs::write(path, out.as_bytes())
                        .map_err(|e| CliError::io(e.to_string()))?,
                    None => {
                        let mut stdout = io::stdout();
                        stdout.write_all(out.as_bytes()).and_then(|_| stdout.write_all(b"\n"))
                            .map_err(|e| CliError::io(e.to_string()))?;
                    }
                }
            }
            // Layout has to be threaded here too, or a round trip through
            // json-full loses the panes and widths on the way back OUT —
            // import parsing them is only half the trip.
            Format::Xlsx => {
                let export_layouts: Vec<visigrid_io::xlsx::ExportLayout> =
                    layouts.iter().map(sheet_layout_to_export).collect();
                write_xlsx(&wb, output.as_deref(), Some(&export_layouts), &encryption, xlsx_options.password)?;
            }
            Format::Sheet => {
                let path = output.as_ref().ok_or_else(|| CliError::args("sheet output requires -o FILE"))?;
                visigrid_io::native::save_workbook(&wb, path).map_err(CliError::io)?;
                let layout = visigrid_io::native::SheetLayout {
                    col_widths: layouts.iter().enumerate().map(|(i, l)| (i, l.col_widths.iter().map(|(&c, &w)| (c, w)).collect())).collect(),
                    row_heights: layouts.iter().enumerate().map(|(i, l)| (i, l.row_heights.iter().map(|(&r, &h)| (r, h)).collect())).collect(),
                    hidden_rows: layouts.iter().enumerate().map(|(i, l)| (i, l.hidden_rows.iter().copied().collect())).collect(),
                    hidden_cols: layouts.iter().enumerate().map(|(i, l)| (i, l.hidden_cols.iter().copied().collect())).collect(),
                };
                visigrid_io::native::save_layout(path, &layout).map_err(CliError::io)?;
            }
            _ => unreachable!("guarded by the matches! above"),
        }

        if !quiet {
            if let Some(path) = &output {
                eprintln!("Wrote {} ({} sheets)", path.display(), wb.sheets().len());
            }
        }
        return Ok(());
    }

    // Read input into sheet (convert always starts at A1)
    let mut sheet = match &input {
        Some(path) => read_file(path, input_format, csv, sheet_arg.as_deref(), &mut xlsx_options)?,
        None if matches!(input_format, Format::JsonFull) && matches!(to, Format::Parquet | Format::Duckdb) => {
            let (workbook, _, active) = read_workbook_full(None, input_format, &mut xlsx_options)?;
            let index = if sheet_arg.is_some() { resolve_sheet(&workbook, sheet_arg.as_deref())?.0 } else { active };
            workbook.into_sheets().swap_remove(index)
        }
        None => read_stdin(input_format, delimiter, csv, 0, 0)?,
    };

    let (bounds_rows, bounds_cols) = get_data_bounds(&sheet);

    // Find the actual header row (first non-empty row)
    let header_row = if headers && bounds_rows > 0 && bounds_cols > 0 {
        find_header_row(&sheet, bounds_rows, bounds_cols)
    } else {
        0
    };

    // Apply --rename to header cells (before canonical_headers, so renames flow through)
    if !rename_specs.is_empty() && headers && bounds_cols > 0 {
        for (old_name, new_name) in &rename_specs {
            let old_lower = old_name.to_lowercase();
            let mut found = false;
            for c in 0..bounds_cols {
                let cell_val = sheet.get_display(header_row, c);
                if cell_val.trim().to_lowercase() == old_lower {
                    sheet.set_value(header_row, c, new_name);
                    found = true;
                    break;
                }
            }
            if !found {
                let available: Vec<String> = (0..bounds_cols)
                    .map(|c| sheet.get_display(header_row, c).trim().to_string())
                    .collect();
                return Err(CliError::args(format!("rename: column {:?} not found", old_name))
                    .with_hint(format!("available columns: {}", available.join(", "))));
            }
        }
    }

    // Build canonical headers list once
    let canonical_headers: Vec<String> = if headers && bounds_cols > 0 {
        (0..bounds_cols).map(|c| sheet.get_display(header_row, c).trim().to_string()).collect()
    } else {
        vec![]
    };

    // Ambiguous header check (once, before --where or --select resolution)
    if (!where_clauses.is_empty() || !select_args.is_empty()) && headers {
        check_ambiguous_headers(&canonical_headers)?;
    }

    // Resolve and apply --where filters
    let row_filter = if !where_clauses.is_empty() {
        let parsed: Vec<WhereClause> = where_clauses
            .iter()
            .map(|e| parse_where(e))
            .collect::<Result<Vec<_>, _>>()?;
        let resolved = resolve_where_columns(&parsed, &canonical_headers)?;
        let (indices, skip_counts) = filter_row_indices(&sheet, &resolved, header_row);

        // Report unparseable cells to stderr (suppressed by --quiet)
        if !quiet {
            for (i, &count) in skip_counts.iter().enumerate() {
                if count > 0 {
                    eprintln!("note: {} rows skipped ({} not numeric)", count, parsed[i].column);
                }
            }
        }

        Some(indices)
    } else {
        None
    };

    // Resolve column selection (after --where, before write)
    let col_filter = if !select_args.is_empty() {
        let select_names = parse_select_args(&select_args);
        if select_names.is_empty() {
            return Err(CliError::args("empty --select list"));
        }
        let resolved = resolve_select_columns(&select_names, &canonical_headers)?;
        Some(resolved)
    } else {
        None
    };

    // json-full is a full-fidelity format: row/column filters would strip
    // formulas, which contradicts its purpose — refuse rather than surprise
    if matches!(to, Format::JsonFull) && (row_filter.is_some() || col_filter.is_some()) {
        return Err(CliError::args("--where/--select are not supported with -t json-full")
            .with_hint("filter to csv/json first, or export the full sheet"));
    }

    if matches!(to, Format::Parquet | Format::Duckdb) {
        use visigrid_io::parquet_export::{self, Column};
        let mut columns: Vec<Column> = match &col_filter {
            Some(cols) => cols.iter().map(|(index, name)| Column { index: *index, name: name.clone(), as_text: false }).collect(),
            None => (0..bounds_cols).map(|index| Column {
                index, name: if headers { canonical_headers[index].clone() } else { parquet_export::column_name(index) }, as_text: false,
            }).collect(),
        };
        for name in text_columns {
            let column = columns.iter_mut().find(|c| c.name.to_lowercase() == name.trim().to_lowercase())
                .ok_or_else(|| CliError::args(format!("unknown output column in --text-column: {name:?}")))?;
            column.as_text = true;
        }
        let rows = row_filter.unwrap_or_else(|| (if headers { header_row + 1 } else { 0 }..bounds_rows).collect());
        let plan = parquet_export::analyze(&sheet, rows, columns).map_err(CliError::format)?;
        if parquet_plan {
            serde_json::to_writer(io::stdout(), plan.report()).map_err(|e| CliError::io(e.to_string()))?;
            println!();
            return Ok(());
        }
        if let Some(error) = plan.validation_error() {
            return Err(CliError::format(error).with_hint("inspect with --parquet-plan; resolve mixed columns with --text-column NAME"));
        }
        if !quiet {
            for col in &plan.report().columns {
                for warning in &col.warnings { eprintln!("note: {:?}: {}", col.name, warning); }
            }
        }
        if matches!(to, Format::Duckdb) {
            let path = output.ok_or_else(|| CliError::args("DuckDB export requires -o NEW_FILE.duckdb"))?;
            if path.as_os_str() == "-" {
                return Err(CliError::args("DuckDB export requires a named file; stdout is not supported"));
            }
            visigrid_io::duckdb::export(&plan, &path).map_err(CliError::io)?;
            return Ok(());
        }
        match output {
            Some(path) => plan.write_path(&path).map_err(CliError::io)?,
            None => {
                use std::io::IsTerminal;
                if io::stdout().is_terminal() {
                    return Err(CliError::args("Parquet is binary; use -o FILE or pipe stdout"));
                }
                // Spool first so writer errors cannot leave a partial stdout file.
                let mut temp = tempfile::tempfile().map_err(|e| CliError::io(e.to_string()))?;
                plan.write(&mut temp).map_err(CliError::io)?;
                use std::io::Seek;
                temp.rewind().map_err(|e| CliError::io(e.to_string()))?;
                io::copy(&mut temp, &mut io::stdout()).map_err(|e| CliError::io(e.to_string()))?;
            }
        }
        return Ok(());
    }

    // Binary spreadsheet outputs: full fidelity (formulas, formats) when
    // unfiltered; --where/--select materialize display values first (same
    // semantics as the CSV writer — filtered rows can't keep live formulas).
    match to {
        Format::Xlsx => {
            let out_sheet = if row_filter.is_some() || col_filter.is_some() {
                materialize_filtered(&sheet, header_row, headers, row_filter.as_deref(), col_filter.as_deref())
            } else {
                sheet
            };
            let wb = visigrid_engine::workbook::Workbook::from_sheets(vec![out_sheet], 0);
            write_xlsx(&wb, output.as_deref(), None, &encryption, xlsx_options.password)?;
            return Ok(());
        }
        Format::Sheet => {
            let Some(path) = output else {
                return Err(CliError::format("sheet format cannot be written to stdout")
                    .with_hint("use -o output.sheet to write to a file"));
            };
            let out_sheet = if row_filter.is_some() || col_filter.is_some() {
                materialize_filtered(&sheet, header_row, headers, row_filter.as_deref(), col_filter.as_deref())
            } else {
                sheet
            };
            visigrid_io::native::save(&out_sheet, &path)
                .map_err(CliError::io)?;
            return Ok(());
        }
        _ => {}
    }

    // Write output
    let output_bytes = write_format(
        &sheet, to, delimiter, headers, header_row,
        row_filter.as_deref(),
        col_filter.as_deref(),
    )?;

    match output {
        Some(path) => {
            std::fs::write(&path, &output_bytes)
                .map_err(|e| CliError::io(format!("{}: {}", path.display(), e)))?;
        }
        None => {
            io::stdout()
                .write_all(&output_bytes)
                .map_err(|e| CliError::io(e.to_string()))?;
        }
    }

    Ok(())
}

/// Build a values-only sheet from filtered rows/columns (display values,
/// like the CSV writer — formulas can't survive row removal).
pub(crate) fn materialize_filtered(
    sheet: &visigrid_engine::sheet::Sheet,
    header_row: usize,
    headers: bool,
    row_filter: Option<&[usize]>,
    col_filter: Option<&[(usize, String)]>,
) -> visigrid_engine::sheet::Sheet {
    use visigrid_engine::sheet::{Sheet, SheetId};
    let (bounds_rows, bounds_cols) = get_data_bounds(sheet);
    let rows: Vec<usize> = match row_filter {
        Some(f) => {
            let mut v: Vec<usize> = Vec::new();
            if headers {
                v.push(header_row);
            }
            v.extend_from_slice(f);
            v
        }
        None => (0..bounds_rows).collect(),
    };
    let cols: Vec<usize> = match col_filter {
        Some(f) => f.iter().map(|(idx, _)| *idx).collect(),
        None => (0..bounds_cols).collect(),
    };
    let mut out = Sheet::new(SheetId(1), rows.len().max(1), cols.len().max(1));
    for (out_r, &src_r) in rows.iter().enumerate() {
        for (out_c, &src_c) in cols.iter().enumerate() {
            let v = sheet.get_exact_display(src_r, src_c);
            if !v.is_empty() {
                out.set_value(out_r, out_c, &v);
            }
        }
    }
    out
}

pub(crate) fn infer_inspect_format(path: &PathBuf) -> Result<InspectFormat, CliError> {
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .map(|e| e.to_lowercase());

    match ext.as_deref() {
        Some("csv") => Ok(InspectFormat::Csv),
        Some("tsv") => Ok(InspectFormat::Tsv),
        Some("xlsx") | Some("xls") | Some("xlsb") | Some("ods") => Ok(InspectFormat::Xlsx),
        Some("sheet") => Ok(InspectFormat::Sheet),
        Some("parquet") => Ok(InspectFormat::Parquet),
        Some("duckdb") => Ok(InspectFormat::Duckdb),
        _ => Err(CliError::args(format!(
            "cannot infer inspect format from extension {:?}",
            ext.as_deref().unwrap_or("(none)")
        )).with_hint("supported: .sheet, .xlsx, .xls, .xlsb, .ods, .csv, .tsv, .parquet, .duckdb (or use --format)")),
    }
}

pub(crate) fn infer_format(path: &PathBuf) -> Result<Format, CliError> {
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .map(|e| e.to_lowercase());

    match ext.as_deref() {
        Some("csv") => Ok(Format::Csv),
        Some("tsv") => Ok(Format::Tsv),
        Some("json") => Ok(Format::Json),
        Some("xlsx") | Some("xls") | Some("xlsb") | Some("ods") => Ok(Format::Xlsx),
        Some("sheet") => Ok(Format::Sheet),
        Some("parquet") => Ok(Format::Parquet),
        Some("duckdb") => Ok(Format::Duckdb),
        _ => Err(CliError::args(format!(
            "cannot infer format from extension {:?}",
            ext.as_deref().unwrap_or("(none)")
        )).with_hint("use --from with one of: csv, tsv, json, xlsx, sheet, parquet, duckdb")),
    }
}

/// Read a Parquet file that must arrive whole.
///
/// A Parquet file can hold far more than a sheet. The desktop app shows what
/// fits and says so; a command that converts or keeps the data must not drop
/// rows on the way, so it refuses instead.
pub(crate) fn read_parquet_whole(path: &std::path::Path) -> Result<visigrid_engine::sheet::Sheet, CliError> {
    let imported = visigrid_io::parquet::import(path).map_err(CliError::parse)?;
    if imported.truncated() {
        return Err(CliError::parse(format!(
            "{} has {} rows and {} columns; a sheet holds {} rows (including the header row) and {} columns",
            path.display(),
            imported.total_rows,
            imported.total_cols,
            visigrid_io::parquet::MAX_ROWS,
            visigrid_io::parquet::MAX_COLS,
        ))
        .with_hint("split or filter the file into smaller Parquet files first"));
    }
    Ok(imported.sheet)
}

pub(crate) fn read_file(path: &PathBuf, format: Format, csv: &visigrid_io::csv::CsvOptions, sheet_arg: Option<&str>, xlsx_options: &mut visigrid_io::xlsx::ImportOptions) -> Result<visigrid_engine::sheet::Sheet, CliError> {
    match format {
        // A file's delimiter is sniffed. `--delimiter` sets the OUTPUT (and
        // piped input, see read_stdin), so `convert in.csv -t csv
        // --delimiter ';'` turns a comma file into a semicolon file.
        Format::Csv => {
            let csv = visigrid_io::csv::CsvOptions { delimiter: None, ..csv.clone() };
            visigrid_io::csv::import_report(path, &csv).map(|r| r.sheet).map_err(CliError::parse)
        }
        Format::Tsv => {
            let tsv = visigrid_io::csv::CsvOptions { delimiter: Some(b'\t'), ..csv.clone() };
            visigrid_io::csv::import_report(path, &tsv).map(|r| r.sheet).map_err(CliError::parse)
        }
        Format::Parquet => read_parquet_whole(path),
        Format::Duckdb => {
            let db = visigrid_io::duckdb::Database::open(path).map_err(CliError::parse)?;
            let index = sheet_arg.map(|s| db.resolve(s)).transpose().map_err(CliError::args)?.unwrap_or(0);
            Ok(db.read_table(index, visigrid_io::parquet::MAX_ROWS - 1,
                Some(visigrid_io::duckdb::IMPORT_CELL_LIMIT), true).map_err(CliError::parse)?.sheet)
        }
        Format::Xlsx => {
            let (workbook, _stats) = crate::util::import_xlsx_with_password(path, xlsx_options)
                .map_err(CliError::parse)?;
            let (idx, _) = resolve_sheet(&workbook, sheet_arg)?;
            Ok(workbook.into_sheets().swap_remove(idx))
        }
        Format::Sheet => {
            let workbook = visigrid_io::native::load_workbook(path)
                .map_err(CliError::io)?;
            let (idx, _) = resolve_sheet(&workbook, sheet_arg)?;
            Ok(workbook.into_sheets().swap_remove(idx))
        }
        Format::JsonFull => {
            let content = std::fs::read_to_string(path)
                .map_err(|e| CliError::io(e.to_string()))?;
            let (workbook, _, active) = visigrid_io::json::import_any(&content).map_err(CliError::io)?;
            match sheet_arg {
                Some(_) => {
                    let (idx, _) = resolve_sheet(&workbook, sheet_arg)?;
                    Ok(workbook.into_sheets().swap_remove(idx))
                }
                None => Ok(workbook.into_sheets().swap_remove(active)),
            }
        }
        Format::Json => {
            let content = std::fs::read_to_string(path)
                .map_err(|e| CliError::io(e.to_string()))?;
            parse_json(&content, 0, 0)
        }
        Format::Lines => {
            let content = std::fs::read_to_string(path)
                .map_err(|e| CliError::io(e.to_string()))?;
            parse_lines(&content, 0, 0)
        }
        Format::Pdf => Err(pdf_is_output_only()),
    }
}

/// vgrid writes PDFs; it does not read them (`vgrid parse statement-pdf` is
/// the one reader, and it is template-driven).
fn pdf_is_output_only() -> CliError {
    CliError::args("pdf is an output format; it cannot be read")
        .with_hint("for processor statements see: vgrid parse statement-pdf --help")
}

/// `-t json-full --banded -o DIR`: the workbook as VisiGrid stores it, with
/// every large sheet's cells in row bands (`visigrid_io::json::bands`):
/// `DIR/manifest.json` and `DIR/bands/<key>.band`, each band compressed and
/// named by the SHA-256 of its bytes. A workbook with no large sheet is just
/// its manifest, the same document json-full writes. Single-table inputs
/// (csv, tsv, parquet, json) mean exactly what their json-full output means:
/// it is read back as a workbook before banding.
#[allow(clippy::too_many_arguments)]
fn write_banded(
    input: Option<&std::path::Path>,
    input_format: Format,
    workbook_in: bool,
    reshaping: bool,
    to: Format,
    output: Option<&std::path::Path>,
    delimiter: char,
    csv: &visigrid_io::csv::CsvOptions,
    quiet: bool,
) -> Result<(), CliError> {
    if !matches!(to, Format::JsonFull) {
        return Err(CliError::args("--banded requires -t json-full"));
    }
    if reshaping {
        return Err(CliError::args("--banded keeps the whole workbook; it does not combine with --sheet, --where, --select or --rename"));
    }
    let dir = output.ok_or_else(|| CliError::args("--banded writes a directory: give it with -o DIR"))?;
    let (wb, layouts, active) = if workbook_in {
        read_workbook_full(input, input_format, &mut Default::default())?
    } else {
        let sheet = match input {
            Some(path) => read_file(&path.to_path_buf(), input_format, csv, None, &mut Default::default())?,
            None => read_stdin(input_format, delimiter, csv, 0, 0)?,
        };
        let text = visigrid_io::json::export_full(&sheet).map_err(CliError::io)?;
        visigrid_io::json::import_any(&text).map_err(CliError::io)?
    };
    let (manifest, bands) = visigrid_io::json::bands::export_banded(&wb, &layouts, active).map_err(CliError::io)?;
    let band_dir = dir.join("bands");
    std::fs::create_dir_all(&band_dir).map_err(|e| CliError::io(e.to_string()))?;
    for band in &bands {
        std::fs::write(band_dir.join(format!("{}.band", band.reference.key)), &band.data)
            .map_err(|e| CliError::io(e.to_string()))?;
    }
    std::fs::write(dir.join("manifest.json"), manifest.as_bytes()).map_err(|e| CliError::io(e.to_string()))?;
    if !quiet {
        eprintln!("Wrote {} ({} sheets, {} bands)", dir.display(), wb.sheets().len(), bands.len());
    }
    Ok(())
}

/// Read an input as a whole workbook: every sheet, per-sheet layout in pixels,
/// and the active-sheet index. The counterpart to `read_file`, which collapses
/// to one sheet — see the full-fidelity block in `cmd_convert`.
fn read_workbook_full(
    input: Option<&std::path::Path>,
    format: Format,
    xlsx_options: &mut visigrid_io::xlsx::ImportOptions,
) -> Result<
    (
        visigrid_engine::workbook::Workbook,
        Vec<visigrid_io::json::SheetLayout>,
        usize,
    ),
    CliError,
> {
    read_workbook_with_hidden(input, format, xlsx_options).map(|(wb, layouts, active, _)| (wb, layouts, active))
}

/// What only an Excel file says about its sheets. Empty for the other formats.
#[derive(Default)]
pub(crate) struct ExcelSheets {
    /// Indexes of sheets the file marks hidden.
    pub hidden: Vec<usize>,
    /// Indexes of sheets whose print setup came from the file's page setup.
    pub page_setup: Vec<usize>,
    /// Page setup the file asks for that could not be honoured.
    pub page_setup_warnings: Vec<String>,
}

/// `read_workbook_full`, plus what an Excel file says about its sheets.
pub(crate) fn read_workbook_with_hidden(
    input: Option<&std::path::Path>,
    format: Format,
    xlsx_options: &mut visigrid_io::xlsx::ImportOptions,
) -> Result<
    (
        visigrid_engine::workbook::Workbook,
        Vec<visigrid_io::json::SheetLayout>,
        usize,
        ExcelSheets,
    ),
    CliError,
> {
    match format {
        Format::Duckdb => {
            let path = input.ok_or_else(|| CliError::args("DuckDB requires file input"))?;
            let wb = visigrid_io::duckdb::import(path, None).map_err(CliError::parse)?;
            let layouts = pad_layouts(Vec::new(), wb.sheet_count());
            Ok((wb, layouts, 0, ExcelSheets::default()))
        }
        Format::JsonFull => {
            let content = match input {
                Some(path) => std::fs::read_to_string(path)
                    .map_err(|e| CliError::io(e.to_string()))?,
                None => {
                    let mut buf = String::new();
                    io::stdin()
                        .read_to_string(&mut buf)
                        .map_err(|e| CliError::io(e.to_string()))?;
                    buf
                }
            };
            visigrid_io::json::import_any(&content)
                .map(|(wb, layouts, active)| (wb, layouts, active, ExcelSheets::default()))
                .map_err(CliError::io)
        }
        Format::Xlsx => {
            let path = input.ok_or_else(|| {
                CliError::args("xlsx and sheet formats require file input")
            })?;
            let (wb, stats) = crate::util::import_xlsx_with_password(path, xlsx_options)
                .map_err(CliError::parse)?;
            // Raw Excel units (character widths, points) → pixels.
            let layouts: Vec<_> = stats
                .imported_layouts
                .iter()
                .map(|l| l.to_sheet_layout())
                .collect();
            let active = wb.active_sheet_index();
            let sheet_count = wb.sheets().len();
            let excel = ExcelSheets {
                hidden: stats.hidden_sheets,
                page_setup: stats.page_setup_sheets,
                page_setup_warnings: stats.page_setup_warnings,
            };
            Ok((wb, pad_layouts(layouts, sheet_count), active, excel))
        }
        Format::Sheet => {
            let path = input.ok_or_else(|| {
                CliError::args("xlsx and sheet formats require file input")
            })?;
            let wb = visigrid_io::native::load_workbook(path).map_err(CliError::io)?;
            // .sheet stores layout workbook-wide, keyed by sheet index, and
            // already in pixels. It has no frozen-pane column.
            let native_layout = visigrid_io::native::load_layout(path);
            let layouts: Vec<_> = (0..wb.sheets().len())
                .map(|i| visigrid_io::json::SheetLayout {
                    col_widths: native_layout
                        .col_widths
                        .get(&i)
                        .map(|m| m.iter().map(|(&c, &w)| (c, w)).collect())
                        .unwrap_or_default(),
                    row_heights: native_layout
                        .row_heights
                        .get(&i)
                        .map(|m| m.iter().map(|(&r, &h)| (r, h)).collect())
                        .unwrap_or_default(),
                    // .sheet persists hidden state too; dropping it here would
                    // unhide everything on a .sheet → json-full conversion.
                    hidden_rows: native_layout
                        .hidden_rows
                        .get(&i)
                        .map(|s| s.iter().copied().collect())
                        .unwrap_or_default(),
                    hidden_cols: native_layout
                        .hidden_cols
                        .get(&i)
                        .map(|s| s.iter().copied().collect())
                        .unwrap_or_default(),
                    ..Default::default()
                })
                .collect();
            let active = wb.active_sheet_index();
            Ok((wb, layouts, active, ExcelSheets::default()))
        }
        _ => Err(CliError::format(
            "input format does not carry a workbook".to_string(),
        )),
    }
}

/// `export_workbook` indexes layouts positionally, so a short vector would
/// silently give later sheets a default layout. Pad to the sheet count.
fn pad_layouts(
    mut layouts: Vec<visigrid_io::json::SheetLayout>,
    sheet_count: usize,
) -> Vec<visigrid_io::json::SheetLayout> {
    while layouts.len() < sheet_count {
        layouts.push(Default::default());
    }
    layouts
}

fn sheet_layout_to_export(
    layout: &visigrid_io::json::SheetLayout,
) -> visigrid_io::xlsx::ExportLayout {
    visigrid_io::xlsx::ExportLayout {
        col_widths: layout.col_widths.iter().map(|(&c, &w)| (c, w)).collect(),
        row_heights: layout.row_heights.iter().map(|(&r, &h)| (r, h)).collect(),
        frozen_rows: layout.frozen_rows,
        frozen_cols: layout.frozen_cols,
        hidden_rows: layout.hidden_rows.iter().copied().collect(),
        hidden_cols: layout.hidden_cols.iter().copied().collect(),
        ..Default::default()
    }
}

pub(crate) fn read_stdin(format: Format, delimiter: char, csv: &visigrid_io::csv::CsvOptions, into_row: usize, into_col: usize) -> Result<visigrid_engine::sheet::Sheet, CliError> {
    let mut bytes = Vec::new();
    io::stdin()
        .read_to_end(&mut bytes)
        .map_err(|e| CliError::io(e.to_string()))?;
    // CSV decodes like a file does: --encoding if given, else a byte-order
    // mark, else UTF-8, else Windows-1252. Other formats must be UTF-8.
    let input = match format {
        Format::Csv | Format::Tsv => visigrid_io::csv_import::decode(&bytes, csv.encoding).0,
        _ => String::from_utf8(bytes).map_err(|_| CliError::parse("stdin is not valid UTF-8"))?,
    };

    if input.is_empty() {
        return Err(CliError::parse("no input received on stdin")
            .with_hint("cat file.csv | vgrid calc '=SUM(A:A)' --from csv"));
    }

    match format {
        // Through the importer, so piped CSV gets the same safe defaults as a
        // file: 007 stays 007 and = cells stay text unless --formulas.
        Format::Csv | Format::Tsv => {
            let delimiter = match format {
                Format::Tsv => Some(b'\t'),
                _ => csv.delimiter.or(Some(delimiter as u8)),
            };
            let options = visigrid_io::csv::CsvOptions { delimiter, origin: (into_row, into_col), ..csv.clone() };
            visigrid_io::csv::import_text(&input, &options).map(|r| r.sheet).map_err(CliError::parse)
        }
        Format::Json => parse_json(&input, into_row, into_col),
        Format::JsonFull => visigrid_io::json::import_full(&input).map_err(CliError::io),
        Format::Lines => parse_lines(&input, into_row, into_col),
        Format::Xlsx | Format::Sheet | Format::Parquet | Format::Duckdb => {
            Err(CliError::args("xlsx, sheet, parquet and duckdb formats require file input"))
        }
        Format::Pdf => Err(pdf_is_output_only()),
    }
}

pub(crate) fn parse_json(content: &str, into_row: usize, into_col: usize) -> Result<visigrid_engine::sheet::Sheet, CliError> {
    use visigrid_engine::sheet::{Sheet, SheetId, NUM_COLS, NUM_ROWS};

    let value: serde_json::Value = serde_json::from_str(content)
        .map_err(|e| CliError::parse(format!("JSON parse error: {}", e)))?;

    let mut sheet = Sheet::new(SheetId(1), NUM_ROWS, NUM_COLS);

    match value {
        serde_json::Value::Array(rows) => {
            if rows.is_empty() {
                return Err(CliError::parse("empty input"));
            }

            // Check if array of arrays or array of objects
            if let Some(serde_json::Value::Object(_)) = rows.first() {
                // Array of objects - collect all keys lexicographically
                let mut all_keys: std::collections::BTreeSet<String> = std::collections::BTreeSet::new();
                for row in &rows {
                    if let serde_json::Value::Object(obj) = row {
                        for key in obj.keys() {
                            all_keys.insert(key.clone());
                        }
                    }
                }
                let keys: Vec<String> = all_keys.into_iter().collect();

                // Write header row
                for (col, key) in keys.iter().enumerate() {
                    sheet.set_value(into_row, into_col + col, key);
                }

                // Write data rows
                for (row_idx, row) in rows.iter().enumerate() {
                    if let serde_json::Value::Object(obj) = row {
                        for (col, key) in keys.iter().enumerate() {
                            if let Some(val) = obj.get(key) {
                                let cell_value = json_value_to_string(val, row_idx + 1, key)?;
                                if !cell_value.is_empty() {
                                    sheet.set_value(into_row + row_idx + 1, into_col + col, &cell_value);
                                }
                            }
                        }
                    }
                }
            } else {
                // Array of arrays
                for (row_idx, row) in rows.iter().enumerate() {
                    if let serde_json::Value::Array(cols) = row {
                        for (col_idx, val) in cols.iter().enumerate() {
                            let cell_value = json_value_to_string(val, row_idx, &col_idx.to_string())?;
                            if !cell_value.is_empty() {
                                sheet.set_value(into_row + row_idx, into_col + col_idx, &cell_value);
                            }
                        }
                    } else {
                        return Err(CliError::parse(format!("row {}: expected array", row_idx)));
                    }
                }
            }
        }
        _ => return Err(CliError::parse("JSON must be array of arrays or array of objects")),
    }

    Ok(sheet)
}

pub(crate) fn json_value_to_string(val: &serde_json::Value, row: usize, key: &str) -> Result<String, CliError> {
    match val {
        serde_json::Value::Null => Ok(String::new()),
        serde_json::Value::Bool(b) => Ok(if *b { "TRUE" } else { "FALSE" }.to_string()),
        serde_json::Value::Number(n) => Ok(n.to_string()),
        serde_json::Value::String(s) => Ok(s.clone()),
        serde_json::Value::Array(_) | serde_json::Value::Object(_) => {
            Err(CliError::parse(format!("non-scalar value at row {}, key \"{}\"", row, key)))
        }
    }
}

pub(crate) fn parse_lines(content: &str, into_row: usize, into_col: usize) -> Result<visigrid_engine::sheet::Sheet, CliError> {
    use visigrid_engine::sheet::{Sheet, SheetId, NUM_COLS, NUM_ROWS};

    let lines: Vec<&str> = content.lines().collect();
    if lines.is_empty() {
        return Err(CliError::parse("empty input"));
    }

    let mut sheet = Sheet::new(SheetId(1), NUM_ROWS, NUM_COLS);
    for (row, line) in lines.iter().enumerate() {
        if !line.is_empty() {
            sheet.set_value(into_row + row, into_col, line);
        }
    }

    Ok(sheet)
}

pub(crate) fn write_format(
    sheet: &visigrid_engine::sheet::Sheet,
    format: Format,
    delimiter: char,
    headers: bool,
    header_row: usize,
    row_filter: Option<&[usize]>,
    col_filter: Option<&[(usize, String)]>,
) -> Result<Vec<u8>, CliError> {
    match format {
        Format::Csv => write_csv(sheet, delimiter as u8, headers, header_row, row_filter, col_filter),
        Format::Tsv => write_csv(sheet, b'\t', headers, header_row, row_filter, col_filter),
        Format::Json => write_json(sheet, headers, header_row, row_filter, col_filter),
        Format::JsonFull => visigrid_io::json::export_full(sheet)
            .map(|s| s.into_bytes())
            .map_err(CliError::io),
        Format::Lines => write_lines(sheet, header_row, row_filter, col_filter),
        Format::Xlsx => Err(CliError::format("xlsx output is handled before write_format")
            .with_hint("this is a bug — please report it")),
        Format::Sheet => Err(CliError::format("sheet format cannot be written to stdout")
            .with_hint("use -o output.sheet to write to a file")),
        Format::Parquet | Format::Duckdb => Err(CliError::format("Typed table output requires the typed export path")),
        Format::Pdf => Err(CliError::format("pdf output is handled before write_format")
            .with_hint("this is a bug — please report it")),
    }
}

pub(crate) fn write_csv(
    sheet: &visigrid_engine::sheet::Sheet,
    delimiter: u8,
    headers: bool,
    header_row: usize,
    row_filter: Option<&[usize]>,
    col_filter: Option<&[(usize, String)]>,
) -> Result<Vec<u8>, CliError> {
    let mut writer = csv::WriterBuilder::new()
        .delimiter(delimiter)
        .from_writer(Vec::new());

    let (rows, cols) = get_data_bounds(sheet);

    // Helper: push columns for a given row into the record
    let push_row = |record: &mut Vec<String>, row: usize| {
        match col_filter {
            Some(selected) => {
                for (idx, _) in selected {
                    record.push(sheet.get_interchange_display(row, *idx));
                }
            }
            None => {
                for col in 0..cols {
                    record.push(sheet.get_interchange_display(row, col));
                }
            }
        }
    };

    match row_filter {
        Some(indices) => {
            // Write header row + filtered data rows
            if rows > 0 {
                let mut record: Vec<String> = Vec::new();
                push_row(&mut record, header_row);
                writer.write_record(&record).map_err(|e| CliError::io(e.to_string()))?;
            }
            for &row in indices {
                let mut record: Vec<String> = Vec::new();
                push_row(&mut record, row);
                writer.write_record(&record).map_err(|e| CliError::io(e.to_string()))?;
            }
        }
        None => {
            if headers {
                // Write header row, then data rows starting after header
                if rows > 0 {
                    let mut record: Vec<String> = Vec::new();
                    push_row(&mut record, header_row);
                    writer.write_record(&record).map_err(|e| CliError::io(e.to_string()))?;
                }
                for row in (header_row + 1)..rows {
                    let mut record: Vec<String> = Vec::new();
                    push_row(&mut record, row);
                    writer.write_record(&record).map_err(|e| CliError::io(e.to_string()))?;
                }
            } else {
                for row in 0..rows {
                    let mut record: Vec<String> = Vec::new();
                    push_row(&mut record, row);
                    writer.write_record(&record).map_err(|e| CliError::io(e.to_string()))?;
                }
            }
        }
    }

    writer.into_inner().map_err(|e| CliError::io(e.to_string()))
}

pub(crate) fn write_json(
    sheet: &visigrid_engine::sheet::Sheet,
    headers: bool,
    header_row: usize,
    row_filter: Option<&[usize]>,
    col_filter: Option<&[(usize, String)]>,
) -> Result<Vec<u8>, CliError> {
    let (rows, cols) = get_data_bounds(sheet);

    if headers && rows > 0 {
        let data_rows: Vec<usize> = match row_filter {
            Some(indices) => indices.to_vec(),
            None => ((header_row + 1)..rows).collect(),
        };

        if let Some(selected) = col_filter {
            // --select path: build JSON manually to preserve key order
            let json_keys: Vec<(usize, String)> = selected.iter().map(|(idx, name)| {
                let sanitized: String = name
                    .to_lowercase()
                    .chars()
                    .map(|c| if c.is_alphanumeric() { c } else { '_' })
                    .collect();
                let key = if sanitized.is_empty() {
                    format!("col{}", idx)
                } else {
                    sanitized
                };
                (*idx, key)
            }).collect();

            let mut rows_json: Vec<Vec<(String, serde_json::Value)>> = Vec::new();
            for row in data_rows {
                let mut pairs = Vec::new();
                for (col_idx, key) in &json_keys {
                    pairs.push((key.clone(), cell_json_value(sheet, row, *col_idx)));
                }
                rows_json.push(pairs);
            }

            // Format manually to preserve key order
            let mut bytes = Vec::new();
            bytes.extend_from_slice(b"[\n");
            for (i, pairs) in rows_json.iter().enumerate() {
                bytes.extend_from_slice(b"  {\n");
                for (j, (key, value)) in pairs.iter().enumerate() {
                    let val_str = serde_json::to_string(value).map_err(|e| CliError::io(e.to_string()))?;
                    bytes.extend_from_slice(b"    ");
                    bytes.extend_from_slice(serde_json::to_string(key).map_err(|e| CliError::io(e.to_string()))?.as_bytes());
                    bytes.extend_from_slice(b": ");
                    bytes.extend_from_slice(val_str.as_bytes());
                    if j < pairs.len() - 1 {
                        bytes.push(b',');
                    }
                    bytes.push(b'\n');
                }
                bytes.extend_from_slice(b"  }");
                if i < rows_json.len() - 1 {
                    bytes.push(b',');
                }
                bytes.push(b'\n');
            }
            bytes.extend_from_slice(b"]\n");
            Ok(bytes)
        } else {
            // Standard path: array of objects with BTreeMap key ordering
            let mut header_names: Vec<String> = Vec::new();
            for col in 0..cols {
                let name = sheet.get_display(header_row, col);
                let sanitized: String = name
                    .to_lowercase()
                    .chars()
                    .map(|c| if c.is_alphanumeric() { c } else { '_' })
                    .collect();
                header_names.push(if sanitized.is_empty() {
                    format!("col{}", col)
                } else {
                    sanitized
                });
            }

            let mut objects: Vec<serde_json::Map<String, serde_json::Value>> = Vec::new();
            for row in data_rows {
                let mut obj = serde_json::Map::new();
                for (col, key) in header_names.iter().enumerate() {
                    obj.insert(key.clone(), cell_json_value(sheet, row, col));
                }
                objects.push(obj);
            }

            let mut bytes = serde_json::to_vec_pretty(&objects).map_err(|e| CliError::io(e.to_string()))?;
            bytes.push(b'\n');
            Ok(bytes)
        }
    } else {
        // Array of arrays (no col_filter since --select requires --headers)
        let mut rows_vec: Vec<Vec<serde_json::Value>> = Vec::new();
        let all_rows: Vec<usize> = match row_filter {
            Some(indices) => {
                let mut v = vec![header_row];
                v.extend_from_slice(indices);
                v
            }
            None => (0..rows).collect(),
        };
        for row in all_rows {
            let mut row_vec: Vec<serde_json::Value> = Vec::new();
            for col in 0..cols {
                row_vec.push(cell_json_value(sheet, row, col));
            }
            rows_vec.push(row_vec);
        }

        let mut bytes = serde_json::to_vec_pretty(&rows_vec).map_err(|e| CliError::io(e.to_string()))?;
        bytes.push(b'\n');
        Ok(bytes)
    }
}

/// JSON for one cell, typed by what the cell holds rather than by whether its
/// display text parses as a number. Text stays a string even when it looks
/// numeric, so IDs, zip codes, and part numbers like "007" keep their zeros.
/// Numbers, booleans, and formula results go through the display text as before.
pub(crate) fn cell_json_value(sheet: &visigrid_engine::sheet::Sheet, row: usize, col: usize) -> serde_json::Value {
    use visigrid_engine::formula::eval::Value;
    match sheet.get_computed_value(row, col) {
        // Booleans are stored as text; keep writing them as JSON booleans.
        Value::Text(s) if matches!(s.as_str(), "TRUE" | "true") => serde_json::json!(true),
        Value::Text(s) if matches!(s.as_str(), "FALSE" | "false") => serde_json::json!(false),
        Value::Text(s) => serde_json::Value::String(s),
        _ => string_to_json_value(&sheet.get_exact_display(row, col)),
    }
}

/// Convert a display string to a typed JSON value
/// Numbers become JSON numbers, booleans become JSON booleans, rest are strings
pub(crate) fn string_to_json_value(s: &str) -> serde_json::Value {
    if s.is_empty() {
        return serde_json::Value::String(String::new());
    }

    // Try to parse as number first
    if let Ok(n) = s.parse::<f64>() {
        // Check if it's an integer
        if n.fract() == 0.0 && n.abs() < i64::MAX as f64 {
            serde_json::json!(n as i64)
        } else {
            serde_json::json!(n)
        }
    } else if s == "TRUE" || s == "true" {
        serde_json::json!(true)
    } else if s == "FALSE" || s == "false" {
        serde_json::json!(false)
    } else {
        serde_json::json!(s)
    }
}

pub(crate) fn write_lines(
    sheet: &visigrid_engine::sheet::Sheet,
    header_row: usize,
    row_filter: Option<&[usize]>,
    col_filter: Option<&[(usize, String)]>,
) -> Result<Vec<u8>, CliError> {
    let mut output = Vec::new();
    let (rows, _) = get_data_bounds(sheet);

    // With --select: output the first selected column; without: column 0
    let output_col = match col_filter {
        Some(selected) => selected[0].0,
        None => 0,
    };

    let all_rows: Vec<usize> = match row_filter {
        Some(indices) => {
            let mut v = vec![header_row];
            v.extend_from_slice(indices);
            v
        }
        None => (0..rows).collect(),
    };

    for row in all_rows {
        let value = sheet.get_exact_display(row, output_col);
        output.extend_from_slice(value.as_bytes());
        output.push(b'\n');
    }

    Ok(output)
}

pub(crate) fn get_data_bounds(sheet: &visigrid_engine::sheet::Sheet) -> (usize, usize) {
    sheet_ops::get_data_bounds(sheet)
}

