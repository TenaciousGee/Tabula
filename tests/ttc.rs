use tabula::ops::*;
use tabula::value::Value;
use tabula::workbook::Workbook;
use tabula::address::Range;
#[test]
fn ttc_formats() {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "'00123;12/31/2024;1.234,50;ignore;45-");
    let o = TcOptions {
        mode: SplitMode::Delimited { delims: vec![';'], consecutive: false, qualifier: Some('"') },
        formats: vec![ColFmt::Text, ColFmt::Date("MDY".into()), ColFmt::General, ColFmt::Skip, ColFmt::General],
        decimal_sep: ',', thousands_sep: '.', trailing_minus: true,
    };
    assert!(!tc_conflicts(&wb, 0, Range::cell(0, 0), &o, (0, 0)));
    text_to_columns_ex(&mut wb, 0, Range::cell(0, 0), &o, (0, 0));
    let s = &wb.sheets[0];
    assert_eq!(s.value(0, 0), Value::Text("00123".into()));
    assert_eq!(s.value(0, 1), Value::Number(45657.0));
    assert_eq!(s.value(0, 2), Value::Number(1234.5));
    assert_eq!(s.value(0, 3), Value::Number(-45.0));
    wb.set_input(0, 1, 0, "a;b");
    wb.set_input(0, 1, 1, "occupied");
    assert!(tc_conflicts(&wb, 0, Range::cell(1, 0), &o, (1, 0)));
}
