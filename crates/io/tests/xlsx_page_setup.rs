// Excel page setup -> the sheet's saved print setup.
//
// fixtures/page_setup.xlsx is written by fixtures/page_setup.py, one sheet per
// case. "Report" is saved the way Excel saves Letter: no paperSize attribute.
//
// fixtures/page_setup_libreoffice.xlsx is that file opened and saved again by
// LibreOffice Calc (soffice --headless --convert-to xlsx), a second writer
// with its own spelling: "true"/"false", unquoted sheet names, and a
// <pageSetup> on every sheet, set up or not.
//
// Run with: cargo test -p visigrid-io --test xlsx_page_setup
use std::path::{Path, PathBuf};
use visigrid_engine::{print_setup::*, workbook::Workbook};
use visigrid_io::{native, xlsx};

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/page_setup.xlsx")
}

fn setup<'a>(wb: &'a Workbook, name: &str) -> &'a PrintSetup {
    &wb.sheets().iter().find(|s| s.name == name).unwrap_or_else(|| panic!("no sheet {name}")).print_setup
}

/// The warnings about one sheet.
fn about<'a>(report: &'a xlsx::ImportResult, name: &str) -> Vec<&'a str> {
    let prefix = format!("Sheet {name:?}: ");
    report.warnings.iter().filter_map(|w| w.strip_prefix(prefix.as_str())).collect()
}

fn area(start_row: usize, start_col: usize, end_row: usize, end_col: usize) -> Option<PrintArea> {
    Some(PrintArea { start_row, start_col, end_row, end_col })
}

#[test]
fn print_area_landscape_letter_and_a_repeated_row_are_read_as_excel_saves_them() {
    let (wb, report) = xlsx::import(&fixture()).unwrap();
    assert_eq!(
        setup(&wb, "Report"),
        &PrintSetup {
            paper: PrintPaper::Letter,
            landscape: true,
            scale: PrintScale::Actual,
            gridlines: false,
            page_numbers: false,
            area: area(0, 0, 39, 3),
            repeat_rows: Some(PrintRows { start: 0, end: 0 }),
        }
    );
    assert!(about(&report, "Report").is_empty(), "{:?}", report.warnings);
    assert!(report.page_setup_sheets.contains(&0));
}

#[test]
fn paper_scaling_and_gridlines_map_to_the_saved_setup() {
    let (wb, report) = xlsx::import(&fixture()).unwrap();

    let legal = setup(&wb, "Legal Fit");
    assert_eq!((legal.paper, legal.landscape, legal.scale, legal.gridlines), (PrintPaper::Legal, false, PrintScale::FitColumns, true));

    let a4 = setup(&wb, "A4 One Page");
    assert_eq!((a4.paper, a4.landscape, a4.scale, a4.gridlines), (PrintPaper::A4, false, PrintScale::FitSheet, false));

    for name in ["Legal Fit", "A4 One Page", "A4 Fit Columns"] {
        assert!(about(&report, name).is_empty(), "{name}: {:?}", report.warnings);
    }

    // A4, portrait, one page wide is what a sheet nobody set up also has. The
    // import still says the file asked for it.
    let index = wb.sheets().iter().position(|s| s.name == "A4 Fit Columns").unwrap();
    assert!(setup(&wb, "A4 Fit Columns").is_default());
    assert!(report.page_setup_sheets.contains(&index));
}

#[test]
fn a_sheet_with_no_page_setup_keeps_the_default_and_is_not_reported() {
    let (wb, report) = xlsx::import(&fixture()).unwrap();
    assert!(setup(&wb, "Plain").is_default());
    let index = wb.sheets().iter().position(|s| s.name == "Plain").unwrap();
    assert!(!report.page_setup_sheets.contains(&index));
    assert!(about(&report, "Plain").is_empty());
}

#[test]
fn what_has_no_equivalent_is_warned_about_and_never_fails_the_import() {
    let (wb, report) = xlsx::import(&fixture()).unwrap();
    let one = |name: &str| {
        let found = about(&report, name);
        assert_eq!(found.len(), 1, "{name}: {found:?}");
        found[0].to_string()
    };

    // Unsupported paper: the default, and a warning that names it.
    assert_eq!(setup(&wb, "Tabloid").paper, PrintPaper::A4);
    assert_eq!(one("Tabloid"), "paper size 3 (Tabloid) is not supported; it prints on A4.");

    // A custom percentage: actual size.
    assert_eq!(setup(&wb, "Scaled").scale, PrintScale::Actual);
    assert_eq!(one("Scaled"), "the 75% print scale is not supported; it prints at actual size.");

    // Fit to a page count other than one wide.
    assert_eq!(setup(&wb, "Wide Fit").scale, PrintScale::Actual);
    assert!(one("Wide Fit").contains("2 page(s) wide by 3 page(s) tall"));
    assert_eq!(setup(&wb, "Fit Tall").scale, PrintScale::FitColumns);
    assert!(one("Fit Tall").contains("1 page wide by 4 tall"));

    // Rows and columns in one Print_Titles, on a sheet whose name needs quotes.
    let mixed = setup(&wb, "It's, mixed");
    assert_eq!(mixed.repeat_rows, Some(PrintRows { start: 0, end: 1 }));
    assert!(one("It's, mixed").starts_with("repeated columns ("));

    // Several print ranges: none is taken, so nothing the author meant to
    // print is left out.
    assert_eq!(setup(&wb, "Two Areas").area, None);
    assert!(one("Two Areas").contains("several ranges"));
    assert_eq!(setup(&wb, "Two Areas").paper, PrintPaper::Letter);

    // Whole columns: the cells in use at import.
    assert_eq!(setup(&wb, "Whole Cols").area, area(0, 0, 11, 2));
    assert!(one("Whole Cols").contains("read as A1:C12"));

    // Rows Excel would repeat from page two on, below the first printed row.
    assert_eq!(setup(&wb, "Deep Titles").repeat_rows, None);
    assert!(one("Deep Titles").starts_with("repeated rows 3:3 are not the top rows"));

    assert_eq!(report.page_setup_warnings.len(), 8, "{:?}", report.page_setup_warnings);
    assert!(report.page_setup_warnings.iter().all(|w| report.warnings.contains(w)));
}

#[test]
fn an_imported_setup_survives_the_native_format_and_an_xlsx_round_trip() {
    let dir = tempfile::tempdir().unwrap();
    let (wb, _) = xlsx::import(&fixture()).unwrap();

    let sheet = dir.path().join("setup.sheet");
    native::save_workbook(&wb, &sheet).unwrap();
    let loaded = native::load_workbook(&sheet).unwrap();
    for (before, after) in wb.sheets().iter().zip(loaded.sheets()) {
        assert_eq!(before.print_setup, after.print_setup, "{}", before.name);
    }

    for order in [xlsx::ExportOrder::Stored, xlsx::ExportOrder::Sorted] {
        let path = dir.path().join("setup.xlsx");
        let exported = xlsx::export_with_order(&wb, &path, None, order).unwrap();
        let (again, report) = xlsx::import(&path).unwrap();
        for (before, after) in wb.sheets().iter().zip(again.sheets()) {
            // Actual size, portrait, Letter or A4 and nothing else is what an
            // Excel file says about a sheet nobody set up. It cannot come
            // back, and the export says so.
            let plain_actual = PrintSetup { scale: PrintScale::Actual, paper: before.print_setup.paper, ..Default::default() };
            let told = exported.warnings.iter().any(|w| w.starts_with(&format!("Sheet {:?}: its print setup", before.name)));
            if before.print_setup == plain_actual {
                assert!(after.print_setup.is_default(), "{}", before.name);
                assert!(told, "{}: {:?}", before.name, exported.warnings);
            } else {
                assert_eq!(before.print_setup, after.print_setup, "{}", before.name);
                assert!(!told, "{}", before.name);
            }
        }
        assert_eq!(exported.warnings.len(), 5, "Tabloid, Scaled, Two Areas, Deep Titles, Wide Fit: {:?}", exported.warnings);
        // Everything the first import could not honour is already gone, so
        // the second has nothing to say.
        assert!(report.page_setup_warnings.is_empty(), "{:?}", report.page_setup_warnings);
        // A sheet nobody set up is written without page setup, and stays so.
        let plain = again.sheets().iter().position(|s| s.name == "Plain").unwrap();
        assert!(!report.page_setup_sheets.contains(&plain));
    }
}

#[test]
fn a_setup_made_here_round_trips_through_xlsx_except_page_numbers() {
    let dir = tempfile::tempdir().unwrap();
    let mut wb = Workbook::new();
    for row in 0..30 {
        wb.set_cell_value_tracked(0, row, 0, &format!("r{row}"));
        wb.set_cell_value_tracked(0, row, 5, "x");
    }
    let made = PrintSetup {
        paper: PrintPaper::Legal,
        landscape: true,
        scale: PrintScale::FitSheet,
        gridlines: true,
        page_numbers: true,
        area: area(2, 0, 25, 5),
        repeat_rows: Some(PrintRows { start: 2, end: 3 }),
    };
    wb.set_print_setup(wb.active_sheet_id(), made.clone()).unwrap();
    let path = dir.path().join("made.xlsx");
    xlsx::export(&wb, &path, None).unwrap();
    let (loaded, report) = xlsx::import(&path).unwrap();
    assert!(report.warnings.is_empty(), "{:?}", report.warnings);
    // Excel has no page-number setting on the worksheet; it is not written.
    assert_eq!(loaded.sheet(0).unwrap().print_setup, PrintSetup { page_numbers: false, ..made });
}

#[test]
fn a_file_saved_by_libreoffice_reads_the_same_way() {
    let path = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/page_setup_libreoffice.xlsx");
    let (wb, report) = xlsx::import(&path).unwrap();
    let report_sheet = setup(&wb, "Report");
    assert_eq!((report_sheet.paper, report_sheet.landscape, report_sheet.scale), (PrintPaper::Letter, true, PrintScale::Actual));
    assert_eq!(report_sheet.area, area(0, 0, 39, 3));
    assert_eq!(report_sheet.repeat_rows, Some(PrintRows { start: 0, end: 0 }));
    // gridLines="true", fitToPage="true" with fitToHeight="0".
    let legal = setup(&wb, "Legal Fit");
    assert_eq!((legal.paper, legal.scale, legal.gridlines), (PrintPaper::Legal, PrintScale::FitColumns, true));
    assert!(!report_sheet.gridlines, "gridLines=\"false\" is off");
    // LibreOffice writes <pageSetup paperSize scale="100" ...> on every
    // sheet. That alone states nothing, so the sheet nobody set up stays so.
    assert!(setup(&wb, "Plain").is_default());
    let plain = wb.sheets().iter().position(|s| s.name == "Plain").unwrap();
    assert!(!report.page_setup_sheets.contains(&plain));
    assert_eq!(setup(&wb, "It's, mixed").repeat_rows, Some(PrintRows { start: 0, end: 1 }));
    assert_eq!(setup(&wb, "Two Areas").area, None);
    assert!(about(&report, "Two Areas").iter().any(|w| w.contains("several ranges")));
}
