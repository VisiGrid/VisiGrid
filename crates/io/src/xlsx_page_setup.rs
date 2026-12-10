//! Excel page setup <-> the sheet's saved print setup (ECMA-376 18.3.1.63
//! pageSetup, 18.3.1.65 pageSetUpPr, 18.3.1.70 printOptions, and the
//! `_xlnm.Print_Area` / `_xlnm.Print_Titles` defined names).
//!
//! A sheet whose file states nothing beyond the defaults keeps the default
//! setup, bare `<pageSetup>` included. One that states anything (a print
//! area, titles, landscape, fit-to-page, a scale, gridlines, a paper other
//! than Letter or A4) gets Excel's reading of all of it: what the file leaves
//! unsaid takes Excel's defaults (Letter, portrait, actual size), not ours. Whatever has no equivalent here becomes a warning;
//! nothing in this module fails an import.
use quick_xml::{events::Event, Reader};
use std::{
    collections::HashMap,
    io::{BufReader, Cursor, Read},
};
use visigrid_engine::{
    print_setup::{PrintArea, PrintPaper, PrintRows, PrintScale, PrintSetup},
    sheet::{Sheet, NUM_COLS, NUM_ROWS},
    workbook::Workbook,
};

const MAX_BYTES: u64 = 8 * 1024 * 1024;

/// What one import found, for callers that print without anyone looking.
#[derive(Default)]
pub(crate) struct Imported {
    /// Indexes of the sheets whose setup came from the file.
    pub sheets: Vec<usize>,
    /// The warnings this module added, also present in the import's own list.
    pub warnings: Vec<String>,
}

/// The worksheet part's own settings. `None` is "the file does not say".
#[derive(Default)]
struct SheetXml {
    paper: Option<String>,
    orientation: Option<String>,
    scale: Option<String>,
    fit_width: Option<String>,
    fit_height: Option<String>,
    fit_to_page: bool,
    gridlines: bool,
    gridlines_set: bool,
}

struct Book {
    /// `(name, relationship id)` in `<sheets>` order, which `localSheetId` indexes.
    sheets: Vec<(String, String)>,
    /// `(built-in name, localSheetId, formula)`.
    names: Vec<(Builtin, Option<usize>, String)>,
}

#[derive(Clone, Copy, PartialEq)]
enum Builtin {
    Area,
    Titles,
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Ref {
    Cells(PrintArea),
    Rows(usize, usize),
    Cols(usize, usize),
}

fn part<R: Read + std::io::Seek>(zip: &mut zip::ZipArchive<R>, name: &str) -> Result<String, String> {
    let file = zip.by_name(name).map_err(|e| e.to_string())?;
    if file.size() > MAX_BYTES {
        return Err(format!("{name} exceeds 8 MiB"));
    }
    let mut xml = String::new();
    file.take(MAX_BYTES + 1)
        .read_to_string(&mut xml)
        .map_err(|e| e.to_string())?;
    if xml.len() as u64 > MAX_BYTES {
        return Err(format!("{name} exceeds 8 MiB"));
    }
    Ok(xml)
}

fn book(xml: &str) -> Result<Book, String> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut book = Book { sheets: Vec::new(), names: Vec::new() };
    loop {
        match reader.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) if e.local_name().as_ref() == b"sheet" => {
                let attr = |key| super::xlsx_tables::attr(&e, key);
                book.sheets.push((
                    attr(b"name")?.unwrap_or_default(),
                    attr(b"id")?.unwrap_or_default(),
                ));
            }
            Event::Start(e) if e.local_name().as_ref() == b"definedName" => {
                let attr = |key| super::xlsx_tables::attr(&e, key);
                let name = attr(b"name")?.unwrap_or_default();
                let local = attr(b"localSheetId")?.and_then(|id| id.trim().parse().ok());
                let text = reader.read_text(e.name()).map_err(|e| e.to_string())?;
                let builtin = if name.eq_ignore_ascii_case("_xlnm.Print_Area") {
                    Builtin::Area
                } else if name.eq_ignore_ascii_case("_xlnm.Print_Titles") {
                    Builtin::Titles
                } else {
                    continue;
                };
                let formula = quick_xml::escape::unescape(&text)
                    .map_err(|e| e.to_string())?
                    .into_owned();
                book.names.push((builtin, local, formula));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(book)
}

fn relationships(xml: &str) -> Result<HashMap<String, String>, String> {
    let mut reader = Reader::from_str(xml);
    let mut rels = HashMap::new();
    loop {
        match reader.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"Relationship" => {
                let attr = |key| super::xlsx_tables::attr(&e, key);
                if let (Some(id), Some(target)) = (attr(b"Id")?, attr(b"Target")?) {
                    rels.insert(id, super::xlsx_tables::target("xl/workbook.xml", &target)?);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(rels)
}

/// Streamed: a worksheet part can be far larger than is worth holding, and
/// everything wanted here sits either before or just after `<sheetData>`.
fn sheet_xml(source: impl Read) -> Result<SheetXml, String> {
    let on = |v: Option<String>| matches!(v.as_deref(), Some("1" | "true"));
    let mut reader = Reader::from_reader(BufReader::new(source));
    let mut buf = Vec::new();
    let mut found = SheetXml { gridlines_set: true, ..Default::default() };
    loop {
        match reader.read_event_into(&mut buf).map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) => {
                let attr = |key| super::xlsx_tables::attr(&e, key);
                match e.local_name().as_ref() {
                    b"pageSetUpPr" => found.fit_to_page = on(attr(b"fitToPage")?),
                    b"printOptions" => {
                        found.gridlines = on(attr(b"gridLines")?);
                        found.gridlines_set =
                            !matches!(attr(b"gridLinesSet")?.as_deref(), Some("0" | "false"));
                    }
                    b"pageSetup" => {
                        found.paper = attr(b"paperSize")?;
                        found.orientation = attr(b"orientation")?;
                        found.scale = attr(b"scale")?;
                        found.fit_width = attr(b"fitToWidth")?;
                        found.fit_height = attr(b"fitToHeight")?;
                        // Nothing read here comes after it in a worksheet.
                        break;
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(found)
}

/// Split a defined-name formula on the commas outside quoted sheet names.
fn union_parts(formula: &str) -> Vec<&str> {
    let formula = formula.trim().trim_start_matches('=');
    let (mut parts, mut start, mut quoted) = (Vec::new(), 0, false);
    for (i, c) in formula.char_indices() {
        match c {
            '\'' => quoted = !quoted,
            ',' if !quoted => {
                parts.push(formula[start..i].trim());
                start = i + 1;
            }
            _ => {}
        }
    }
    parts.push(formula[start..].trim());
    parts
}

/// `'It''s'!$A$1:$D$20`, `Sheet1!$1:$2`, `Sheet1!$A:$B` -> sheet name and range.
fn reference(part: &str) -> Option<(Option<String>, Ref)> {
    let (sheet, address) = if let Some(rest) = part.strip_prefix('\'') {
        // A doubled quote is a literal one; the first single quote closes.
        let mut name = String::new();
        let mut chars = rest.char_indices().peekable();
        let end = loop {
            let (i, c) = chars.next()?;
            if c != '\'' {
                name.push(c);
            } else if chars.peek().is_some_and(|&(_, next)| next == '\'') {
                chars.next();
                name.push('\'');
            } else {
                break i;
            }
        };
        (Some(name), rest[end + 1..].strip_prefix('!')?)
    } else if let Some((sheet, address)) = part.split_once('!') {
        (Some(sheet.to_string()), address)
    } else {
        (None, part)
    };
    // (column, row), each zero-based, either absent.
    let end = |text: &str| -> Option<(Option<usize>, Option<usize>)> {
        let text = text.replace('$', "");
        let digits = text.find(|c: char| c.is_ascii_digit()).unwrap_or(text.len());
        let (letters, number) = text.split_at(digits);
        if text.is_empty()
            || letters.len() > 3
            || !letters.chars().all(|c| c.is_ascii_alphabetic())
            || !number.chars().all(|c| c.is_ascii_digit())
        {
            return None;
        }
        let col = (!letters.is_empty()).then(|| {
            letters.chars().fold(0usize, |n, c| n * 26 + (c.to_ascii_uppercase() as usize - 64)) - 1
        });
        let row = match number {
            "" => None,
            n => Some(n.parse::<usize>().ok()?.checked_sub(1)?),
        };
        (col.is_none_or(|c| c < NUM_COLS) && row.is_none_or(|r| r < NUM_ROWS)).then_some((col, row))
    };
    let (a, b) = address.split_once(':').unwrap_or((address, address));
    let range = match (end(a)?, end(b)?) {
        ((Some(c0), Some(r0)), (Some(c1), Some(r1))) => Ref::Cells(PrintArea {
            start_row: r0.min(r1),
            start_col: c0.min(c1),
            end_row: r0.max(r1),
            end_col: c0.max(c1),
        }),
        ((None, Some(r0)), (None, Some(r1))) => Ref::Rows(r0.min(r1), r0.max(r1)),
        ((Some(c0), None), (Some(c1), None)) => Ref::Cols(c0.min(c1), c0.max(c1)),
        _ => return None,
    };
    Some((sheet, range))
}

/// The ranges a built-in name gives one sheet, or `None` when any part is
/// something other than a plain range on that sheet.
fn ranges(formula: &str, sheet: &str) -> Option<Vec<Ref>> {
    union_parts(formula)
        .into_iter()
        .map(|part| {
            let (name, range) = reference(part)?;
            name.is_none_or(|n| n.eq_ignore_ascii_case(sheet)).then_some(range)
        })
        .collect()
}

fn paper_name(code: &str) -> &'static str {
    match code {
        "3" => " (Tabloid)",
        "7" => " (Executive)",
        "8" => " (A3)",
        "11" => " (A5)",
        "12" => " (B4)",
        "13" => " (B5)",
        "20" => " (Envelope #10)",
        _ => "",
    }
}

fn a1(area: PrintArea) -> String {
    let cell = |r: usize, c| format!("{}{}", super::xlsx::col_to_letter(c), r + 1);
    format!("{}:{}", cell(area.start_row, area.start_col), cell(area.end_row, area.end_col))
}

/// One sheet's setup from its worksheet settings and built-in names, or
/// `None` when the file says nothing about how the sheet prints.
fn resolve(
    sheet: &Sheet,
    xml: &SheetXml,
    area: Option<&str>,
    titles: Option<&str>,
    warn: &mut dyn FnMut(String),
) -> Option<PrintSetup> {
    let number = |v: &Option<String>, default: u32| {
        v.as_deref().and_then(|v| v.trim().parse::<u32>().ok()).unwrap_or(default)
    };
    // A bare <pageSetup> is not somebody's setup: LibreOffice writes one on
    // every sheet and Excel on every sheet that was ever printed. The sheet
    // counts as set up only when the file states something other than the
    // defaults. Paper alone counts when it is neither Excel's default
    // (Letter, also what an absent paperSize means) nor ours (A4).
    let paper = xml.paper.as_deref().map(str::trim);
    let stated = area.is_some()
        || titles.is_some()
        || xml.fit_to_page
        || (xml.gridlines && xml.gridlines_set)
        || xml.orientation.as_deref() == Some("landscape")
        || number(&xml.scale, 100) != 100
        || !matches!(paper, None | Some("1" | "9"));
    if !stated {
        return None;
    }
    // Excel leaves paperSize out when it is 1, the schema's default.
    let mut setup = PrintSetup {
        paper: match paper {
            None | Some("1") => PrintPaper::Letter,
            Some("5") => PrintPaper::Legal,
            Some("9") => PrintPaper::A4,
            Some(code) => {
                warn(format!(
                    "paper size {code}{} is not supported; it prints on A4.",
                    paper_name(code)
                ));
                PrintPaper::default()
            }
        },
        landscape: xml.orientation.as_deref() == Some("landscape"),
        gridlines: xml.gridlines && xml.gridlines_set,
        ..Default::default()
    };
    setup.scale = if xml.fit_to_page {
        // The percentage is ignored while fitToPage is on. 0 is "as many as needed".
        match (number(&xml.fit_width, 1), number(&xml.fit_height, 1)) {
            (1, 0) => PrintScale::FitColumns,
            (1, 1) => PrintScale::FitSheet,
            (1, tall) => {
                warn(format!("fitting to 1 page wide by {tall} tall is not supported; it prints one page wide and as many tall as it needs."));
                PrintScale::FitColumns
            }
            (wide, tall) => {
                let pages = |n| if n == 0 { "any number of pages".to_string() } else { format!("{n} page(s)") };
                warn(format!("fitting to {} wide by {} tall is not supported; it prints at actual size.", pages(wide), pages(tall)));
                PrintScale::Actual
            }
        }
    } else {
        let percent = number(&xml.scale, 100);
        if percent != 100 {
            warn(format!("the {percent}% print scale is not supported; it prints at actual size."));
        }
        PrintScale::Actual
    };

    let (used_rows, used_cols) = sheet.data_bounds();
    if let Some(formula) = area {
        match ranges(formula, &sheet.name).as_deref() {
            Some([Ref::Cells(area)]) => setup.area = Some(*area),
            // Excel prints the used part of whole rows or columns. The saved
            // area is a fixed rectangle, so say what it became.
            Some([whole @ (Ref::Rows(..) | Ref::Cols(..))]) if used_rows > 0 => {
                let area = match *whole {
                    Ref::Rows(start, end) => PrintArea { start_row: start, end_row: end, start_col: 0, end_col: used_cols - 1 },
                    Ref::Cols(start, end) => PrintArea { start_row: 0, end_row: used_rows - 1, start_col: start, end_col: end },
                    Ref::Cells(area) => area,
                };
                warn(format!("the print area {formula} covers whole rows or columns; it was read as {}, the cells in use now.", a1(area)));
                setup.area = Some(area);
            }
            Some([_]) => {}
            Some(_) => warn(format!("the print area has several ranges ({formula}), which is not supported; the whole sheet prints.")),
            None => warn(format!("the print area {formula} is not a plain range; the whole sheet prints.")),
        }
    }
    if let Some(formula) = titles {
        match ranges(formula, &sheet.name) {
            Some(parts) => {
                let mut rows = None;
                for part in parts {
                    match part {
                        Ref::Rows(start, end) if rows.is_none() => rows = Some(PrintRows { start, end }),
                        Ref::Cols(..) => warn(format!("repeated columns ({formula}) are not supported; no columns repeat.")),
                        _ => warn(format!("the repeated rows in {formula} are not one band of rows; they do not repeat.")),
                    }
                }
                // Repeated rows here are the leading rows of what prints.
                // Excel also allows a band above or inside it.
                let first = match setup.area {
                    Some(area) => Some(area.start_row),
                    None => sheet
                        .cells_iter()
                        .filter(|(_, cell)| !cell.value().is_empty())
                        .map(|((row, _), _)| row)
                        .min(),
                };
                match (rows, first) {
                    (Some(rows), Some(first)) if rows.start <= first && first <= rows.end => {
                        setup.repeat_rows = Some(rows)
                    }
                    (Some(rows), Some(_)) => warn(format!(
                        "repeated rows {}:{} are not the top rows of what prints, which is not supported; they do not repeat.",
                        rows.start + 1,
                        rows.end + 1
                    )),
                    _ => {}
                }
            }
            None => warn(format!("the repeated rows and columns {formula} are not plain ranges; nothing repeats.")),
        }
    }
    setup.validate().is_ok().then_some(setup)
}

pub(crate) fn import(bytes: &[u8], wb: &mut Workbook, warnings: &mut Vec<String>) -> Imported {
    let mut imported = Imported::default();
    // Only the OOXML package has these parts; the other formats end here.
    let Ok(mut zip) = zip::ZipArchive::new(Cursor::new(bytes)) else {
        return imported;
    };
    if zip.by_name("xl/workbook.xml").is_err() {
        return imported;
    }
    let read = part(&mut zip, "xl/workbook.xml").and_then(|xml| book(&xml)).and_then(|book| {
        let rels = part(&mut zip, "xl/_rels/workbook.xml.rels").and_then(|xml| relationships(&xml))?;
        Ok((book, rels))
    });
    let (book, rels) = match read {
        Ok(read) => read,
        Err(e) => {
            imported.warnings.push(format!("Page setup was not imported: {e}"));
            warnings.extend(imported.warnings.iter().cloned());
            return imported;
        }
    };
    for (position, (name, rid)) in book.sheets.iter().enumerate() {
        let Some(index) = wb.sheets().iter().position(|s| s.name == *name) else {
            continue;
        };
        let mut warn = |message: String| imported.warnings.push(format!("Sheet {name:?}: {message}"));
        let xml = rels
            .get(rid)
            .ok_or_else(|| "worksheet part not found".to_string())
            .and_then(|path| sheet_xml(zip.by_name(path).map_err(|e| e.to_string())?));
        let xml = match xml {
            Ok(xml) => xml,
            Err(e) => {
                warn(format!("page setup could not be read: {e}"));
                continue;
            }
        };
        // A built-in name belongs to the sheet its localSheetId indexes.
        // Without one (not something Excel writes) the range's own sheet says.
        let named = |kind: Builtin| {
            book.names.iter().find_map(|(builtin, local, formula)| {
                let here = match local {
                    Some(local) => *local == position,
                    None => union_parts(formula).first().and_then(|p| reference(p)).is_some_and(
                        |(sheet, _)| sheet.is_some_and(|s| s.eq_ignore_ascii_case(name)),
                    ),
                };
                (*builtin == kind && here).then_some(formula.as_str())
            })
        };
        let sheet = &wb.sheets()[index];
        if let Some(setup) = resolve(sheet, &xml, named(Builtin::Area), named(Builtin::Titles), &mut warn) {
            wb.sheets_mut()[index].print_setup = setup;
            imported.sheets.push(index);
        }
    }
    warnings.extend(imported.warnings.iter().cloned());
    imported
}

/// Write a sheet's saved setup. A default setup writes nothing, so a sheet
/// nobody set up still reads back as one. Page numbers have no worksheet
/// setting (Excel prints them from a header or footer) and are not written.
pub(crate) fn write(
    sheet: &Sheet,
    out: &mut rust_xlsxwriter::Worksheet,
    warnings: &mut Vec<String>,
) -> Result<(), String> {
    let setup = &sheet.print_setup;
    if setup.is_default() {
        return Ok(());
    }
    setup.validate()?;
    // Actual size on Letter or A4 and nothing else is exactly what Excel
    // writes for a sheet nobody set up, so `resolve` will not count it.
    if setup.scale == PrintScale::Actual
        && setup.paper != PrintPaper::Legal
        && !setup.landscape
        && !setup.gridlines
        && setup.area.is_none()
        && setup.repeat_rows.is_none()
    {
        warnings.push(format!(
            "Sheet {:?}: its print setup (actual size, portrait, nothing else) looks the same in an Excel file as no setup; Excel prints it as saved, and reopening the file here gives the default setup.",
            sheet.name
        ));
    }
    out.set_paper_size(match setup.paper {
        PrintPaper::Letter => 1,
        PrintPaper::Legal => 5,
        PrintPaper::A4 => 9,
    });
    if setup.landscape {
        out.set_landscape();
    }
    match setup.scale {
        PrintScale::FitColumns => drop(out.set_print_fit_to_pages(1, 0)),
        PrintScale::FitSheet => drop(out.set_print_fit_to_pages(1, 1)),
        PrintScale::Actual => {}
    }
    if setup.gridlines {
        out.set_print_gridlines(true);
    }
    if let Some(area) = setup.area {
        out.set_print_area(area.start_row as u32, area.start_col as u16, area.end_row as u32, area.end_col as u16)
            .map_err(|e| format!("Failed to export the print area: {e}"))?;
    }
    if let Some(rows) = setup.repeat_rows {
        out.set_repeat_rows(rows.start as u32, rows.end as u32)
            .map_err(|e| format!("Failed to export repeated rows: {e}"))?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cells(start_row: usize, start_col: usize, end_row: usize, end_col: usize) -> Ref {
        Ref::Cells(PrintArea { start_row, start_col, end_row, end_col })
    }

    #[test]
    fn references_read_quoted_sheets_whole_rows_and_whole_columns() {
        assert_eq!(reference("Sheet1!$A$1:$D$20"), Some((Some("Sheet1".into()), cells(0, 0, 19, 3))));
        assert_eq!(reference("'Q1 Report'!$B$2"), Some((Some("Q1 Report".into()), cells(1, 1, 1, 1))));
        assert_eq!(reference("'It''s, here!'!$1:$2"), Some((Some("It's, here!".into()), Ref::Rows(0, 1))));
        assert_eq!(reference("Sheet1!$A:$B"), Some((Some("Sheet1".into()), Ref::Cols(0, 1))));
        assert_eq!(reference("$XFD$1048576"), Some((None, cells(1_048_575, 16_383, 1_048_575, 16_383))));
        for bad in ["Sheet1!#REF!", "Sheet1!$A$1:$B", "OFFSET(Sheet1!$A$1,0,0,5,5)", "Sheet1!$XFE$1", "Sheet1!$A$0", "'open!$A$1", ""] {
            assert_eq!(reference(bad), None, "{bad}");
        }
    }

    #[test]
    fn unions_split_outside_quotes_and_must_stay_on_the_sheet() {
        assert_eq!(union_parts("'a,b'!$A:$B,'a,b'!$1:$2"), ["'a,b'!$A:$B", "'a,b'!$1:$2"]);
        assert_eq!(ranges("'a,b'!$A:$B,'a,b'!$1:$2", "A,B"), Some(vec![Ref::Cols(0, 1), Ref::Rows(0, 1)]));
        assert_eq!(ranges("Other!$A$1:$B$2", "Sheet1"), None);
        assert_eq!(ranges("[1]Sheet1!$A$1:$B$2", "Sheet1"), None);
    }

    #[test]
    fn worksheet_settings_are_read_with_or_without_a_namespace_prefix() {
        let xml = r#"<x:worksheet xmlns:x="m"><x:sheetPr><x:pageSetUpPr fitToPage="1"/></x:sheetPr>
            <x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row></x:sheetData>
            <x:printOptions gridLines="1"/><x:pageSetup paperSize="5" orientation="landscape" fitToHeight="0"/></x:worksheet>"#;
        let found = sheet_xml(xml.as_bytes()).unwrap();
        assert!(found.fit_to_page && found.gridlines && found.gridlines_set);
        assert_eq!(found.paper.as_deref(), Some("5"));
        assert_eq!(found.orientation.as_deref(), Some("landscape"));
        assert_eq!((found.fit_width, found.fit_height.as_deref()), (None, Some("0")));
        let none = sheet_xml(&b"<worksheet><sheetData/><pageMargins left=\"0.7\"/></worksheet>"[..]).unwrap();
        assert!(none.paper.is_none() && !none.fit_to_page && !none.gridlines);
    }
}
