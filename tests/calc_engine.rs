//! Recalculation results after edits, for the shapes the engine has special handling for:
//! long chains beside whole-column formulas, on-demand formulas (OFFSET/INDIRECT) shared out
//! between threads, small batches of slow formulas, and aggregates shared between formulas.

use tabula::value::Value;
use tabula::workbook::Workbook;

fn num(wb: &Workbook, r: u32, c: u32) -> f64 {
    match wb.sheets[0].value_ref(r, c) {
        Some(Value::Number(n)) => *n,
        other => panic!("({}, {}) is {:?}", r, c, other),
    }
}

#[test]
fn chain_beside_whole_column_formulas() {
    let n = 2000u32;
    let mut wb = Workbook::new();
    for r in 0..n {
        wb.set_input(0, r, 0, "1");
    }
    wb.set_input(0, 0, 1, "=A1");
    for r in 1..n {
        wb.set_input(0, r, 1, &format!("=B{}+A{}", r, r + 1));
    }
    for r in 0..n {
        wb.set_input(0, r, 2, &format!("=A{}/SUM(A:A)", r + 1));
        wb.set_input(0, r, 3, &format!("=COUNTIF(B:B,\"<=\"&B{})", r + 1));
        // a sliding window over the chain
        if r >= 4 {
            wb.set_input(0, r, 4, &format!("=SUM(B{}:B{})", r - 3, r + 1));
        }
    }
    wb.recalc_full();
    assert_eq!(num(&wb, n - 1, 1), n as f64);
    // change the first value: everything down the chain and every whole-column formula follows
    wb.set_input(0, 0, 0, "11");
    wb.recalc();
    assert_eq!(num(&wb, n - 1, 1), n as f64 + 10.0);
    assert_eq!(num(&wb, 0, 2), 11.0 / (n as f64 + 10.0));
    assert_eq!(num(&wb, 5, 2), 1.0 / (n as f64 + 10.0));
    assert_eq!(num(&wb, 7, 3), 8.0);
    // window B(r-3):B(r+1) in Excel rows is rows r-4 ..= r counted from 0, each holding 11 + row
    let r = 1000u32;
    let want: f64 = ((r - 4)..=r).map(|i| 11.0 + i as f64).sum();
    assert_eq!(num(&wb, r, 4), want);
    // a second edit further down reuses the stored graph
    wb.set_input(0, 1500, 0, "2");
    wb.recalc();
    assert_eq!(num(&wb, n - 1, 1), n as f64 + 11.0);
    assert_eq!(num(&wb, 1499, 1), 1510.0);
}

#[test]
fn on_demand_formulas_across_threads() {
    let n = 3000u32;
    let mut wb = Workbook::new();
    for r in 0..n {
        wb.set_input(0, r, 0, &format!("{}", r + 1));
    }
    for r in 0..n {
        wb.set_input(0, r, 1, "=SUM(OFFSET($A$1,0,0,ROW(),1))");
        wb.set_input(0, r, 2, "=INDIRECT(\"A\"&ROW())*2");
        // depends on an on-demand formula in the row above (a chain through them)
        if r == 0 {
            wb.set_input(0, r, 3, "=C1");
        } else {
            wb.set_input(0, r, 3, &format!("=D{}+C{}", r, r + 1));
        }
    }
    wb.recalc_full();
    let tri = |k: u32| (k as f64) * (k as f64 + 1.0) / 2.0;
    assert_eq!(num(&wb, n - 1, 1), tri(n));
    assert_eq!(num(&wb, n - 1, 3), 2.0 * tri(n));
    wb.set_input(0, 0, 0, "101");
    wb.recalc();
    assert_eq!(num(&wb, 0, 1), 101.0);
    assert_eq!(num(&wb, n - 1, 1), tri(n) + 100.0);
    assert_eq!(num(&wb, 0, 2), 202.0);
    assert_eq!(num(&wb, n - 1, 3), 2.0 * tri(n) + 200.0);
}

#[test]
fn small_batch_of_slow_formulas() {
    let mut wb = Workbook::new();
    for r in 0..20000u32 {
        wb.set_input(0, r, 0, &format!("{}", r % 97));
    }
    for r in 0..10u32 {
        wb.set_input(0, r, 2, &format!("=SUMPRODUCT(($A$1:$A$20000>{})*$A$1:$A$20000)", r));
    }
    wb.recalc_full();
    let want = |k: u32| -> f64 { (0..20000u32).map(|i| i % 97).filter(|v| *v > k).map(|v| v as f64).sum() };
    for r in 0..10u32 {
        assert_eq!(num(&wb, r, 2), want(r));
    }
    wb.set_input(0, 0, 0, "96");
    wb.recalc();
    assert_eq!(num(&wb, 3, 2), want(3) + 96.0);
}

#[test]
fn shared_aggregates_follow_edits() {
    let mut wb = Workbook::new();
    for r in 0..500u32 {
        wb.set_input(0, r, 0, "2");
        wb.set_input(0, r, 1, &format!("=A{}/SUM(A:A)", r + 1));
        wb.set_input(0, r, 2, "=MAX($A$1:$A$500)");
        wb.set_input(0, r, 3, "=COUNT(A:A)");
    }
    wb.recalc_full();
    assert_eq!(num(&wb, 10, 1), 2.0 / 1000.0);
    wb.set_input(0, 3, 0, "502");
    wb.recalc();
    assert_eq!(num(&wb, 10, 1), 2.0 / 1500.0);
    assert_eq!(num(&wb, 3, 1), 502.0 / 1500.0);
    assert_eq!(num(&wb, 499, 2), 502.0);
    wb.set_input(0, 500, 0, "7");
    wb.recalc();
    assert_eq!(num(&wb, 0, 3), 501.0);
    assert_eq!(num(&wb, 10, 1), 2.0 / 1507.0);
}

#[test]
fn interrupted_calculation_finishes_with_f9() {
    let mut wb = Workbook::new();
    for r in 0..100u32 {
        wb.set_input(0, r, 0, "1");
        wb.set_input(0, r, 1, &format!("=A{}*2", r + 1));
    }
    wb.recalc_full();
    // as after Esc: the workbook knows its results are incomplete
    wb.set_input(0, 0, 0, "5");
    wb.calc_interrupted = true;
    wb.recalc_now();
    assert_eq!(num(&wb, 0, 1), 10.0);
    assert!(!wb.calc_pending);
    assert!(!wb.calc_interrupted);
}

#[test]
fn owed_formulas_after_a_stop_are_calculated_next_time() {
    let mut wb = Workbook::new();
    for r in 0..200u32 {
        wb.set_input(0, r, 0, "1");
        wb.set_input(0, r, 1, &format!("=A{}*3", r + 1));
    }
    wb.recalc_full();
    // a change the recalculation never got to: logged, then taken away as a stopped one would
    wb.set_input(0, 7, 0, "4");
    let _ = wb.sheets[0].cells.take_touched();
    wb.deps.2 = vec![(0, 7, 1)];
    wb.calc_interrupted = true;
    wb.recalc_now();
    assert_eq!(num(&wb, 7, 1), 12.0);
    assert!(!wb.calc_interrupted);
}

#[test]
fn undo_copies_report_their_differences() {
    let mut wb = Workbook::new();
    for r in 0..5000u32 {
        wb.set_input(0, r, 0, &format!("{}", r));
    }
    let snap = wb.clone();
    wb.set_input(0, 10, 0, "x");
    wb.set_input(0, 4000, 1, "=A1");
    let mut d = wb.sheets[0].cells.differences(&snap.sheets[0].cells, 1000).unwrap();
    d.sort_unstable();
    assert_eq!(d, vec![(10, 0), (4000, 1)]);
    assert!(wb.sheets[0].cells.differences(&snap.sheets[0].cells, 1).is_none());
}
