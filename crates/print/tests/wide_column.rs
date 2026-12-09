// A column wider than the page is held to the page width and wrapped, instead
// of forcing the whole sheet to shrink (`pdf::plan`).
//
// Letter with the default half-inch margins has a 540 x 720pt body.
#![cfg(feature = "pdf")]
use visigrid_engine::sheet::{MergedRegion, Sheet, SheetId};
use visigrid_print::snapshot::{capture, SheetView, Snapshot};
use visigrid_print::{
    paginate, pdf, Axis, AxisItem, LayoutError, PageSettings, Paper, Rect, Scale,
};

const ROW: f64 = 24.0;
const NARROW: f64 = 72.0;
const WIDE: f64 = 1200.0;
// Several lines at 11pt in a 540pt column, one line in a 1,200pt one.
const LONG: &str = "The export stalls after the third page when the source table has merged \
    header cells, and the progress bar never returns. Restarting the job clears it, but the same \
    file fails again at the same place, so it is not a one-off. Support has two more reports.";

fn snapshot(sheet: &Sheet, rows: usize, widths: &[f64]) -> Snapshot {
    let axis = |sizes: Vec<f64>| {
        sizes
            .into_iter()
            .enumerate()
            .map(|(source_index, size_pt)| AxisItem {
                source_index,
                size_pt,
            })
            .collect()
    };
    let view = SheetView {
        rows: axis(vec![ROW; rows]),
        columns: axis(widths.to_vec()),
    };
    capture(sheet, &view, None, "IBM Plex Sans", 11.0).unwrap()
}

fn settings(scale: Scale) -> PageSettings {
    PageSettings {
        paper: Paper::Letter,
        scale,
        ..Default::default()
    }
}

/// Ten ordinary columns around one 1,200pt column (D), three rows: headings,
/// a long description, a short one.
fn ticket_sheet() -> (Sheet, Vec<f64>) {
    let mut sheet = Sheet::new(SheetId(1), 100, 20);
    for column in 0..11 {
        sheet.set_value(0, column, "Heading");
        sheet.set_value(1, column, "12.5");
        sheet.set_value(2, column, "7");
    }
    sheet.set_value(1, 3, LONG);
    sheet.set_value(2, 3, "Short note.");
    let mut widths = vec![NARROW; 11];
    widths[3] = WIDE;
    (sheet, widths)
}

/// Where a cell lands, on whichever page holds it.
fn rect(plan: &visigrid_print::PagePlan, row: usize, column: usize) -> Rect {
    (0..plan.pages().len())
        .find_map(|page| plan.rect(page, row..row + 1, column..column + 1))
        .unwrap()
}

fn close(a: f64, b: f64) -> bool {
    (a - b).abs() < 1e-6
}

#[test]
fn one_wide_column_wraps_at_full_size_and_the_other_columns_keep_theirs() {
    let (sheet, widths) = ticket_sheet();
    let snap = snapshot(&sheet, 3, &widths);
    let captured = snap.layout.clone();
    let actual = settings(Scale::Actual);

    // Pagination alone still refuses: it does not resize what it is given.
    assert_eq!(
        paginate(&snap.layout, &actual),
        Err(LayoutError::CannotFit {
            axis: Axis::Column,
            positions: 3..4
        })
    );

    let plan = pdf::plan(&snap, &actual).unwrap();
    assert_eq!(plan.scale(), 1.0);
    assert_eq!(plan.readability().cells_below_threshold, 0);
    assert_eq!(plan.readability().smallest_text_pt, Some(11.0));
    // A:C, then D alone on a page it fills, then E:K.
    let columns: Vec<_> = plan.pages().iter().map(|p| p.columns.clone()).collect();
    assert_eq!(columns, [0..3, 3..4, 4..11]);
    assert!(close(rect(&plan, 1, 3).width, 540.0));
    assert!(close(rect(&plan, 0, 0).width, NARROW));
    assert!(close(rect(&plan, 1, 10).width, NARROW));
    // Only the row with text to wrap grows, and every cell in it with it.
    let grown = rect(&plan, 1, 3).height;
    assert!(grown > 2.0 * 13.2 && grown < 120.0, "{grown}");
    assert!(close(rect(&plan, 1, 0).height, grown));
    assert!(close(rect(&plan, 0, 3).height, ROW));
    assert!(close(rect(&plan, 2, 3).height, ROW));
    // The plan is derived; the capture is as it was.
    assert_eq!(snap.layout, captured);

    // The renderer draws that plan, and the grown row holds its lines.
    let out = pdf::render(&snap, &actual).unwrap();
    assert_eq!(out.pages, 3);
    assert_eq!(out.scale, 1.0);
    assert_eq!(out.small_text_cells, 0);
    assert_eq!(out.clipped_cells, 0, "{:?}", out.clipped_addresses);
}

#[test]
fn a_sheet_that_paginates_as_captured_gets_the_same_plan() {
    let (sheet, mut widths) = ticket_sheet();
    let wide = snapshot(&sheet, 3, &widths);
    widths[3] = 300.0;
    let ordinary = snapshot(&sheet, 3, &widths);
    for scale in [
        Scale::Actual,
        Scale::FitColumns,
        Scale::FitSheet,
        Scale::Custom(0.6),
    ] {
        let s = settings(scale);
        assert_eq!(pdf::plan(&ordinary, &s), paginate(&ordinary.layout, &s));
        assert!(pdf::plan(&ordinary, &s).is_ok());
    }
    // The fit modes place a wide column by shrinking, as they always have.
    for scale in [Scale::FitColumns, Scale::FitSheet] {
        let s = settings(scale);
        assert_eq!(pdf::plan(&wide, &s), paginate(&wide.layout, &s));
        assert!(pdf::plan(&wide, &s).unwrap().scale() < 0.3);
    }
    // Other failures are untouched: a row taller than the page is reported
    // first, as `paginate` reports it.
    let mut tall = wide.clone();
    tall.layout.rows[2].size_pt = 800.0;
    let s = settings(Scale::Actual);
    assert_eq!(pdf::plan(&tall, &s), paginate(&tall.layout, &s));
    assert!(matches!(
        pdf::plan(&tall, &s),
        Err(LayoutError::CannotFit {
            axis: Axis::Row,
            ..
        })
    ));
}

#[test]
fn grown_rows_are_known_before_pages_are_cut() {
    let mut sheet = Sheet::new(SheetId(1), 100, 20);
    for row in 0..40 {
        sheet.set_value(row, 0, &format!("T-{row}"));
        sheet.set_value(row, 1, LONG);
    }
    let snap = snapshot(&sheet, 40, &[NARROW, WIDE]);
    let actual = settings(Scale::Actual);
    let plan = pdf::plan(&snap, &actual).unwrap();
    // At their captured 24pt the forty rows are 960pt: two pages a column
    // band. Wrapped, they need more, and both bands break at the same rows.
    let bands: Vec<_> = plan.pages().iter().map(|p| p.rows.clone()).collect();
    assert!(bands.len() > 4, "{bands:?}");
    assert_eq!(bands[..bands.len() / 2], bands[bands.len() / 2..]);
    let out = pdf::render(&snap, &actual).unwrap();
    assert_eq!(out.pages, plan.pages().len());
    assert_eq!(out.clipped_cells, 0, "{:?}", out.clipped_addresses);
}

#[test]
fn a_row_grows_to_one_page_at_most_and_the_cut_text_is_reported() {
    let mut sheet = Sheet::new(SheetId(1), 100, 20);
    sheet.set_value(0, 0, "T-1");
    sheet.set_value(0, 1, "Fits.");
    sheet.set_value(1, 0, "T-2");
    sheet.set_value(1, 1, &LONG.repeat(40));
    let snap = snapshot(&sheet, 2, &[NARROW, WIDE]);
    let actual = settings(Scale::Actual);
    let plan = pdf::plan(&snap, &actual).unwrap();
    assert!(close(rect(&plan, 1, 1).height, 720.0));
    assert!(close(rect(&plan, 0, 1).height, ROW));
    let out = pdf::render(&snap, &actual).unwrap();
    assert_eq!(out.clipped_cells, 1);
    assert_eq!(out.clipped_addresses, ["B2"]);

    // With page numbers the body is 18pt shorter, and so is the limit.
    let footer = PageSettings {
        footer: true,
        ..actual
    };
    let plan = pdf::plan(&snap, &footer).unwrap();
    assert!(close(rect(&plan, 1, 1).height, 702.0));
}

#[test]
fn a_merge_across_the_wide_column_still_cannot_fit() {
    // Held to the page, the column fills it; a merge joining it to another
    // column is wider than the page however the column is capped.
    let (mut sheet, widths) = ticket_sheet();
    sheet.add_merge(MergedRegion::new(0, 2, 0, 3)).unwrap();
    let snap = snapshot(&sheet, 3, &widths);
    assert_eq!(
        pdf::plan(&snap, &settings(Scale::Actual)),
        Err(LayoutError::CannotFit {
            axis: Axis::Column,
            positions: 2..4
        })
    );
    assert!(pdf::render(&snap, &settings(Scale::Actual)).is_err());
    // A merge that is too wide with no wide column in it is not this case.
    let mut sheet = Sheet::new(SheetId(1), 100, 20);
    sheet.set_value(0, 0, "Title");
    sheet.add_merge(MergedRegion::new(0, 0, 0, 9)).unwrap();
    let snap = snapshot(&sheet, 1, &[NARROW; 10]);
    let s = settings(Scale::Actual);
    assert_eq!(pdf::plan(&snap, &s), paginate(&snap.layout, &s));
    assert!(pdf::plan(&snap, &s).is_err());
}

#[test]
fn cells_merged_down_the_wide_column_wrap_in_the_height_they_have() {
    // B2:B3 is one cell two rows tall. Which of its rows should grow is a
    // guess, so neither does: the text wraps in 48pt and the rest is cut.
    let mut sheet = Sheet::new(SheetId(1), 100, 20);
    sheet.set_value(0, 0, "T-1");
    sheet.set_value(1, 0, "T-2");
    sheet.set_value(2, 0, "T-3");
    sheet.set_value(1, 1, &LONG.repeat(3));
    sheet.add_merge(MergedRegion::new(1, 1, 2, 1)).unwrap();
    let snap = snapshot(&sheet, 3, &[NARROW, WIDE]);
    let actual = settings(Scale::Actual);
    let plan = pdf::plan(&snap, &actual).unwrap();
    let merged = (0..plan.pages().len())
        .find_map(|page| plan.rect(page, 1..3, 1..2))
        .unwrap();
    assert!(close(merged.width, 540.0));
    assert!(close(merged.height, 2.0 * ROW));
    let out = pdf::render(&snap, &actual).unwrap();
    assert_eq!(out.clipped_addresses, ["B2"]);
}

#[test]
fn rows_joined_by_a_merge_grow_only_while_the_block_fits_a_page() {
    // A2:A3 joins rows 2 and 3, so no page break can fall between them.
    let build = |text: &str| {
        let mut sheet = Sheet::new(SheetId(1), 100, 20);
        sheet.set_value(0, 0, "T-1");
        sheet.set_value(1, 0, "Group");
        sheet.add_merge(MergedRegion::new(1, 0, 2, 0)).unwrap();
        sheet.set_value(1, 1, text);
        sheet.set_value(2, 1, text);
        snapshot(&sheet, 3, &[NARROW, WIDE])
    };
    let actual = settings(Scale::Actual);

    let snap = build(LONG);
    let plan = pdf::plan(&snap, &actual).unwrap();
    assert!(rect(&plan, 1, 1).height > 2.0 * 13.2);
    assert!(rect(&plan, 2, 1).height > 2.0 * 13.2);
    assert_eq!(pdf::render(&snap, &actual).unwrap().clipped_cells, 0);

    // Grown, the two rows would be taller than a page and could not be
    // placed at all. They keep their height and the cut text is reported.
    let snap = build(&LONG.repeat(15));
    let plan = pdf::plan(&snap, &actual).unwrap();
    assert!(close(rect(&plan, 1, 1).height, ROW));
    assert!(close(rect(&plan, 2, 1).height, ROW));
    let out = pdf::render(&snap, &actual).unwrap();
    assert_eq!(out.clipped_addresses, ["B2", "B3"]);
}

#[test]
fn repeated_header_rows_keep_their_height() {
    let mut sheet = Sheet::new(SheetId(1), 100, 20);
    sheet.set_value(0, 0, "ID");
    sheet.set_value(0, 1, LONG);
    for row in 1..60 {
        sheet.set_value(row, 0, &format!("T-{row}"));
        sheet.set_value(row, 1, LONG);
    }
    let snap = snapshot(&sheet, 60, &[NARROW, WIDE]);
    let with_header = PageSettings {
        repeat_rows: 1,
        ..settings(Scale::Actual)
    };
    let plan = pdf::plan(&snap, &with_header).unwrap();
    // The header is on every page, so growing it would cost every page.
    assert!(close(rect(&plan, 0, 1).height, ROW));
    assert!(rect(&plan, 1, 1).height > 2.0 * 13.2);
    let out = pdf::render(&snap, &with_header).unwrap();
    assert_eq!(out.clipped_addresses, ["B1"]);
    // Not repeated, the first row is a row like any other.
    let plan = pdf::plan(&snap, &settings(Scale::Actual)).unwrap();
    assert!(rect(&plan, 0, 1).height > 2.0 * 13.2);
    assert_eq!(
        pdf::render(&snap, &settings(Scale::Actual))
            .unwrap()
            .clipped_cells,
        0
    );
}

#[test]
fn the_cap_is_the_room_a_page_has_at_the_scale_and_after_repeated_columns() {
    let (sheet, widths) = ticket_sheet();
    let snap = snapshot(&sheet, 3, &widths);

    // At 50% a page holds 1,080pt of sheet, which prints 540pt wide.
    let half = settings(Scale::Custom(0.5));
    let plan = pdf::plan(&snap, &half).unwrap();
    assert_eq!(plan.scale(), 0.5);
    assert!(close(rect(&plan, 1, 3).width, 540.0));
    assert!(rect(&plan, 1, 3).height > 0.5 * ROW);
    assert_eq!(pdf::render(&snap, &half).unwrap().clipped_cells, 0);

    // At 200% the 72pt columns still fit; only D is held, to 270pt of sheet.
    let double = settings(Scale::Custom(2.0));
    let plan = pdf::plan(&snap, &double).unwrap();
    assert!(close(rect(&plan, 1, 3).width, 540.0));
    assert!(close(rect(&plan, 1, 0).width, 2.0 * NARROW));
    assert_eq!(pdf::render(&snap, &double).unwrap().clipped_cells, 0);

    // Column A repeats on every page, so D gets what is left beside it.
    let titled = PageSettings {
        repeat_columns: 1,
        ..settings(Scale::Actual)
    };
    let plan = pdf::plan(&snap, &titled).unwrap();
    assert!(close(rect(&plan, 1, 3).width, 540.0 - NARROW));
    assert_eq!(pdf::render(&snap, &titled).unwrap().clipped_cells, 0);
}
