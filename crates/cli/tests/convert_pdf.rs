// `vgrid convert -t pdf`: the pages File > Export PDF lays out, without the app.
//
// fixtures/pdf_sheets.xlsx holds five sheets: Invoice (two pages of rows, one
// row hidden), Wide (30 columns), Secret (hidden, holds "HIDDEN-MARKER"),
// Empty, and Notes (Latin text only: CI runners have no CJK font).
//
// Run with: cargo test -p visigrid-cli --test convert_pdf
#![cfg(feature = "pdf")]

use std::path::{Path, PathBuf};
use std::process::{Command, Output};

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/pdf_sheets.xlsx")
}

fn vgrid(args: &[&str]) -> Output {
    Command::new(env!("CARGO_BIN_EXE_vgrid")).args(args).output().unwrap()
}

fn stderr(out: &Output) -> String {
    String::from_utf8_lossy(&out.stderr).into_owned()
}

/// "(3 sheets, 8 pages)" from the note the command writes.
fn counts(out: &Output) -> (usize, usize) {
    let text = stderr(out);
    let wrote = text.lines().find(|l| l.starts_with("Wrote ")).unwrap_or_else(|| panic!("no counts in {text}"));
    let inside = wrote.rsplit('(').next().unwrap();
    let mut numbers = inside.split(|c: char| !c.is_ascii_digit()).filter(|s| !s.is_empty()).map(|s| s.parse().unwrap());
    (numbers.next().unwrap(), numbers.next().unwrap())
}

#[test]
fn a_workbook_prints_its_visible_sheets_and_leaves_hidden_and_empty_ones_out() {
    let dir = tempfile::tempdir().unwrap();
    let pdf = dir.path().join("out.pdf");
    let out = vgrid(&["convert", fixture().to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap()]);
    assert!(out.status.success(), "{}", stderr(&out));
    assert!(std::fs::read(&pdf).unwrap().starts_with(b"%PDF-"));
    let (sheets, pages) = counts(&out);
    assert_eq!(sheets, 3, "Invoice, Wide and Notes: {}", stderr(&out));
    assert!(pages >= 4, "Invoice alone is two pages: {}", stderr(&out));
    let notes = stderr(&out);
    assert!(notes.contains("1 hidden sheet(s) left out"), "{notes}");
    assert!(notes.contains("empty sheet(s) left out: Empty"), "{notes}");
    // The hidden sheet's cells never reach the renderer, so nothing can be
    // clipped or shrunk there.
    assert!(!notes.contains("Secret"), "{notes}");
}

#[test]
fn naming_a_sheet_prints_only_it_even_when_hidden() {
    let dir = tempfile::tempdir().unwrap();
    let pdf = dir.path().join("secret.pdf");
    let out = vgrid(&["convert", fixture().to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Secret"]);
    assert!(out.status.success(), "{}", stderr(&out));
    assert_eq!(counts(&out), (1, 1));
    assert!(!stderr(&out).contains("hidden sheet"));

    let out = vgrid(&["convert", fixture().to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Empty"]);
    assert!(!out.status.success());
    assert!(stderr(&out).contains("has nothing to print"), "{}", stderr(&out));
}

#[test]
fn a_wide_sheet_stays_readable_unless_told_to_fit() {
    let dir = tempfile::tempdir().unwrap();
    let pdf = dir.path().join("wide.pdf");
    let path = fixture();
    let base = ["convert", path.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Wide"];

    // Left alone: 30 columns do not fit a page at a readable size, so they
    // continue on further pages instead of shrinking.
    let out = vgrid(&base);
    assert!(out.status.success(), "{}", stderr(&out));
    assert!(counts(&out).1 > 1, "{}", stderr(&out));
    assert!(!stderr(&out).contains("print smaller than"), "{}", stderr(&out));

    // Asked to fit: one page, and the note says the text is small.
    let mut fit = base.to_vec();
    fit.extend(["--scale", "fit-columns"]);
    let out = vgrid(&fit);
    assert!(out.status.success(), "{}", stderr(&out));
    assert_eq!(counts(&out), (1, 1));
    assert!(stderr(&out).contains("print smaller than"), "{}", stderr(&out));
}

// fixtures/pdf_wide_column.xlsx: eleven columns and thirteen rows, with column
// E ("Description") about 1,200pt wide and holding a few sentences in some
// rows. No column that wide fits a page.
#[test]
fn one_column_wider_than_the_page_does_not_shrink_the_sheet() {
    let dir = tempfile::tempdir().unwrap();
    let pdf = dir.path().join("tickets.pdf");
    let path = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/pdf_wide_column.xlsx");
    let base = ["convert", path.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap()];

    // Full size can place the sheet: E is held to the page and wrapped, the
    // rows growing to hold it, so nothing is cut off and nothing is small.
    let mut actual = base.to_vec();
    actual.extend(["--scale", "actual"]);
    let out = vgrid(&actual);
    assert!(out.status.success(), "{}", stderr(&out));
    let full_size = counts(&out);
    assert!(full_size.1 > 1, "{}", stderr(&out));
    assert!(!stderr(&out).contains("print smaller than"), "{}", stderr(&out));
    assert!(!stderr(&out).contains("cut off"), "{}", stderr(&out));

    // Left alone, the sheet ends up at full size: both fits shrink it below
    // 8pt, and full size is the first layout that does not.
    let out = vgrid(&base);
    assert!(out.status.success(), "{}", stderr(&out));
    assert_eq!(counts(&out), full_size, "{}", stderr(&out));
    assert!(!stderr(&out).contains("print smaller than"), "{}", stderr(&out));
    assert!(!stderr(&out).contains("cut off"), "{}", stderr(&out));

    // Fitting is still there for whoever asks, and still says what it costs.
    let mut fit = base.to_vec();
    fit.extend(["--scale", "fit-columns"]);
    let out = vgrid(&fit);
    assert!(out.status.success(), "{}", stderr(&out));
    assert_eq!(counts(&out), (1, 1));
    assert!(stderr(&out).contains("print smaller than"), "{}", stderr(&out));
}

#[test]
fn a_table_file_prints_as_one_sheet_and_quiet_says_nothing() {
    let dir = tempfile::tempdir().unwrap();
    let csv = dir.path().join("t.csv");
    std::fs::write(&csv, "Name,Amount\nRent,1200\nPower,84.5\n").unwrap();
    let pdf = dir.path().join("t.pdf");
    let out = vgrid(&["convert", csv.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--paper", "letter", "-q"]);
    assert!(out.status.success(), "{}", stderr(&out));
    assert!(stderr(&out).is_empty(), "{}", stderr(&out));
    assert!(std::fs::read(&pdf).unwrap().starts_with(b"%PDF-"));
}

#[test]
fn misuse_is_refused_before_anything_is_written() {
    let dir = tempfile::tempdir().unwrap();
    let pdf = dir.path().join("no.pdf");
    let path = fixture();
    let input = path.to_str().unwrap();
    for (args, message) in [
        (vec!["convert", input, "-t", "pdf"], "pdf output requires -o FILE"),
        (vec!["convert", input, "-t", "csv", "--paper", "a4"], "require -t pdf"),
        (vec!["convert", input, "-t", "pdf", "-o", pdf.to_str().unwrap(), "--headers", "--select", "Item"], "do not apply"),
        (vec!["convert", input, "-f", "pdf", "-t", "csv"], "pdf is an output format"),
    ] {
        let out = vgrid(&args);
        assert!(!out.status.success(), "{args:?}");
        assert!(stderr(&out).contains(message), "{args:?}: {}", stderr(&out));
    }
    assert!(!pdf.exists());
}

// fixtures/page_setup.xlsx (written by crates/io/tests/fixtures/page_setup.py)
// carries Excel page setup: "Report" is landscape Letter with print area
// A1:D60 of 200 rows x 8 columns and row 1 repeated; "Asked To Fit" is A4
// portrait, one page wide, 30 columns; "Hidden Title" repeats a hidden row.
fn page_setup_fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures/page_setup.xlsx")
}

/// Every page's size in points, from the uncompressed `/MediaBox` entries.
fn page_sizes(pdf: &Path) -> Vec<(u32, u32)> {
    let bytes = std::fs::read(pdf).unwrap();
    let text = String::from_utf8_lossy(&bytes);
    text.split("/MediaBox").skip(1).map(|rest| {
        let inside = rest.split('[').nth(1).unwrap().split(']').next().unwrap();
        let n: Vec<f64> = inside.split_whitespace().map(|v| v.parse().unwrap()).collect();
        ((n[2] - n[0]).round() as u32, (n[3] - n[1]).round() as u32)
    }).collect()
}

#[test]
fn an_excel_sheet_prints_with_its_own_page_setup_without_flags() {
    let dir = tempfile::tempdir().unwrap();
    let path = page_setup_fixture();
    let run = |name: &str, extra: &[&str]| {
        let pdf = dir.path().join(name);
        let mut args = vec!["convert", path.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Report"];
        args.extend(extra);
        let out = vgrid(&args);
        assert!(out.status.success(), "{}", stderr(&out));
        (pdf, out)
    };

    // No flags: landscape Letter, and only the 60 rows of the print area.
    let (pdf, out) = run("report.pdf", &[]);
    let sizes = page_sizes(&pdf);
    let (_, pages) = counts(&out);
    assert_eq!(sizes.len(), pages);
    assert!(sizes.iter().all(|&s| s == (792, 612)), "landscape Letter is 792 x 612pt: {sizes:?}");
    assert!(!stderr(&out).contains("note:"), "nothing the file asked for was refused: {}", stderr(&out));

    // The same sheet set up by flags alone lays out the same pages, so the
    // file's setup is what the flags would have said.
    let (flagged, _) = run("flagged.pdf", &["--paper", "letter", "--landscape", "--scale", "actual"]);
    assert_eq!(page_sizes(&flagged), sizes);

    // Flags still override the file: A4 landscape is 842 x 595pt.
    let (a4, _) = run("a4.pdf", &["--paper", "a4"]);
    assert!(page_sizes(&a4).iter().all(|&s| s == (842, 595)), "{:?}", page_sizes(&a4));
}

#[test]
fn a_print_area_and_repeated_row_from_excel_decide_what_prints() {
    let dir = tempfile::tempdir().unwrap();
    let path = page_setup_fixture();
    let pdf = dir.path().join("area.pdf");
    let out = vgrid(&["convert", path.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Report"]);
    assert!(out.status.success(), "{}", stderr(&out));
    let (_, with_area) = counts(&out);

    // The same cells as json-full, with the page setup removed: all 200 rows
    // print, on more pages than the 60 of the area.
    let json = dir.path().join("report.json");
    let out = vgrid(&["convert", path.to_str().unwrap(), "-t", "json-full", "-o", json.to_str().unwrap()]);
    assert!(out.status.success(), "{}", stderr(&out));
    let mut doc: serde_json::Value = serde_json::from_str(&std::fs::read_to_string(&json).unwrap()).unwrap();
    let setup = doc["sheets"][0]["print_setup"].clone();
    assert_eq!(setup["paper"], "letter", "json-full carries the imported setup: {setup}");
    assert_eq!(setup["landscape"], true);
    assert_eq!(setup["area"]["end_row"], 59);
    assert_eq!(setup["repeat_rows"]["end"], 0);
    doc["sheets"][0]["print_setup"]["area"] = serde_json::Value::Null;
    std::fs::write(&json, doc.to_string()).unwrap();
    let whole = dir.path().join("whole.pdf");
    let out = vgrid(&["convert", json.to_str().unwrap(), "-f", "json-full", "-t", "pdf", "-o", whole.to_str().unwrap(), "--sheet", "Report"]);
    assert!(out.status.success(), "{}", stderr(&out));
    assert!(counts(&out).1 > with_area, "200 rows take more pages than 60: {} vs {with_area}", counts(&out).1);
}

#[test]
fn a_file_that_asks_for_the_default_setup_is_not_rescaled_and_bad_titles_do_not_stop_it() {
    let dir = tempfile::tempdir().unwrap();
    let path = page_setup_fixture();
    let pdf = dir.path().join("fit.pdf");

    // A4 portrait, one page wide, is also what an untouched sheet has. An
    // untouched sheet this wide would switch to full size over several pages
    // (see a_wide_sheet_stays_readable_unless_told_to_fit); this one was
    // asked to fit, so it does, and the note says the text is small.
    let out = vgrid(&["convert", path.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Asked To Fit"]);
    assert!(out.status.success(), "{}", stderr(&out));
    assert_eq!(counts(&out), (1, 1), "{}", stderr(&out));
    assert_eq!(page_sizes(&pdf), [(595, 842)]);
    assert!(stderr(&out).contains("print smaller than"), "{}", stderr(&out));

    // Excel may repeat a hidden row. Here that is not printable as asked, so
    // the sheet prints without it and the command says so.
    let out = vgrid(&["convert", path.to_str().unwrap(), "-t", "pdf", "-o", pdf.to_str().unwrap(), "--sheet", "Hidden Title"]);
    assert!(out.status.success(), "{}", stderr(&out));
    assert!(stderr(&out).contains("repeated header rows are not the top rows"), "{}", stderr(&out));
}
