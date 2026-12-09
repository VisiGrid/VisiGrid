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
