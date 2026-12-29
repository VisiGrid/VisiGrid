//! Conditional aggregates given a range or array of criteria answer once per
//! criterion, as in Excel and Google Sheets: COUNTIF(A2:A5, C2:C4) is three
//! counts. They used to be a silent 0 — the array reached the criteria parser
//! as one value and matched nothing — so a Google sheet's
//! ARRAYFORMULA(COUNTIF('Setup Steps'!A2:A, A2:A)) said "No Steps" on every
//! row. ROW and COLUMN of a range are likewise their row and column numbers.

use visigrid_engine::workbook::Workbook;

/// Steps per habit (A), whether each step is in place (B), points (C), and
/// the habits to look up (E).
fn habits() -> Workbook {
    let mut wb = Workbook::new();
    let rows: [[&str; 5]; 6] = [
        ["habit", "in place", "points", "", "lookup"],
        ["Run", "TRUE", "3", "", "Run"],
        ["Read", "FALSE", "5", "", "Read"],
        ["Run", "TRUE", "4", "", "Swim"],
        ["Read", "TRUE", "1", "", ""],
        ["Run", "FALSE", "2", "", ""],
    ];
    for (r, row) in rows.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            if !v.is_empty() {
                wb.set_cell_value_tracked(0, r, c, v);
            }
        }
    }
    wb
}

fn show(wb: &Workbook, r: usize, c: usize) -> String {
    wb.active_sheet().get_display(r, c)
}

fn formula(wb: &mut Workbook, r: usize, c: usize, f: &str) -> String {
    wb.set_cell_value_tracked(0, r, c, f);
    show(wb, r, c)
}

fn column(wb: &Workbook, c: usize, rows: std::ops::Range<usize>) -> Vec<String> {
    rows.map(|r| show(wb, r, c)).collect()
}

#[test]
fn countif_answers_per_criterion() {
    let mut wb = habits();
    formula(&mut wb, 10, 0, "=COUNTIF(A2:A6,E2:E4)");
    assert_eq!(column(&wb, 0, 10..13), ["3", "2", "0"]);
    // The criterion still keeps its syntax per element.
    formula(&mut wb, 10, 1, "=COUNTIF(C2:C6,{\">2\";\"<2\"})");
    assert_eq!(column(&wb, 1, 10..12), ["3", "1"]);
    // A single criterion is unchanged.
    assert_eq!(formula(&mut wb, 15, 0, "=COUNTIF(A2:A6,E2)"), "3");
    assert_eq!(formula(&mut wb, 16, 0, "=COUNTIF(A2:A6,\"Read\")"), "2");
    // Consumed by an aggregate.
    assert_eq!(formula(&mut wb, 17, 0, "=SUM(COUNTIF(A2:A6,E2:E3))"), "5");
    assert_eq!(
        formula(
            &mut wb,
            18,
            0,
            "=SUMPRODUCT(COUNTIF(A2:A6,{\"Run\",\"Read\"}))"
        ),
        "5"
    );
}

#[test]
fn the_setup_ready_pattern_from_a_google_sheet() {
    // Steps per habit and steps in place per habit, as Sheets writes it.
    let mut wb = habits();
    formula(
        &mut wb,
        10,
        0,
        "=ARRAYFORMULA(IF(E2:E4=\"\",\"\",IF(COUNTIF(A2:A6,E2:E4)=0,\"No Steps\",IF(COUNTIFS(A2:A6,E2:E4,B2:B6,TRUE)=COUNTIF(A2:A6,E2:E4),\"Ready\",\"Needs Setup\"))))",
    );
    assert_eq!(
        column(&wb, 0, 10..13),
        ["Needs Setup", "Needs Setup", "No Steps"]
    );
    wb.set_cell_value_tracked(0, 2, 1, "TRUE");
    assert_eq!(show(&wb, 11, 0), "Ready");
}

#[test]
fn the_ifs_family_lifts_over_every_criterion() {
    let mut wb = habits();
    formula(&mut wb, 10, 0, "=COUNTIFS(A2:A6,E2:E3,B2:B6,TRUE)");
    assert_eq!(column(&wb, 0, 10..12), ["2", "1"]);
    formula(&mut wb, 10, 1, "=SUMIFS(C2:C6,A2:A6,E2:E3)");
    assert_eq!(column(&wb, 1, 10..12), ["9", "6"]);
    formula(&mut wb, 10, 2, "=SUMIF(A2:A6,E2:E3,C2:C6)");
    assert_eq!(column(&wb, 2, 10..12), ["9", "6"]);
    formula(&mut wb, 10, 3, "=AVERAGEIF(A2:A6,E2:E3,C2:C6)");
    assert_eq!(column(&wb, 3, 10..12), ["3", "3"]);
    formula(&mut wb, 10, 4, "=AVERAGEIFS(C2:C6,A2:A6,E2:E3)");
    assert_eq!(column(&wb, 4, 10..12), ["3", "3"]);
    formula(&mut wb, 10, 5, "=MAXIFS(C2:C6,A2:A6,E2:E3)");
    assert_eq!(column(&wb, 5, 10..12), ["4", "5"]);
    formula(&mut wb, 10, 6, "=MINIFS(C2:C6,A2:A6,E2:E3)");
    assert_eq!(column(&wb, 6, 10..12), ["2", "1"]);
    formula(&mut wb, 10, 7, "=COUNTUNIQUEIFS(C2:C6,A2:A6,E2:E3)");
    assert_eq!(column(&wb, 7, 10..12), ["3", "2"]);
    // Two criteria arrays pair up element by element.
    formula(&mut wb, 10, 8, "=COUNTIFS(A2:A6,E2:E3,B2:B6,{TRUE;FALSE})");
    assert_eq!(column(&wb, 8, 10..12), ["2", "1"]);
}

#[test]
fn an_error_criterion_is_that_elements_answer() {
    let mut wb = habits();
    wb.set_cell_value_tracked(0, 3, 4, "=1/0");
    formula(&mut wb, 10, 0, "=COUNTIF(A2:A6,E2:E4)");
    assert_eq!(column(&wb, 0, 10..13), ["3", "2", "#DIV/0!"]);
}

#[test]
fn row_and_column_of_a_range_are_arrays() {
    let mut wb = Workbook::new();
    formula(&mut wb, 0, 0, "=ROW(B2:B4)");
    assert_eq!(column(&wb, 0, 0..3), ["2", "3", "4"]);
    formula(&mut wb, 5, 0, "=COLUMN(B1:D1)");
    assert_eq!(
        (0..3).map(|c| show(&wb, 5, c)).collect::<Vec<_>>(),
        ["2", "3", "4"]
    );
    // A one-row or one-column range is still one number.
    assert_eq!(formula(&mut wb, 10, 0, "=ROW(B2:D2)"), "2");
    assert_eq!(formula(&mut wb, 11, 0, "=COLUMN(C1:C9)"), "3");
    assert_eq!(formula(&mut wb, 12, 0, "=ROW(C7)"), "7");
    // As arrays they feed array arithmetic.
    assert_eq!(formula(&mut wb, 13, 0, "=SUM(ROW(A1:A4))"), "10");
    assert_eq!(
        formula(&mut wb, 14, 0, "=SUMPRODUCT(--(MOD(ROW(A1:A6),2)=0))"),
        "3"
    );
}
