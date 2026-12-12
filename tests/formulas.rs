use tabula::value::Value;
use tabula::workbook::Workbook;

fn wb() -> Workbook {
    let mut wb = Workbook::new();
    let data = [
        ["Region", "Product", "Amount", "Date"],
        ["North", "Apples", "100", "15/01/2024"],
        ["South", "Pears", "250", "20/02/2024"],
        ["North", "Pears", "75", "31/03/2024"],
        ["East", "Apples", "300", "01/04/2024"],
        ["North", "Apples", "50", "29/02/2024"],
    ];
    for (r, row) in data.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_input(0, r as u32, c as u32, v);
        }
    }
    wb
}

fn eval(wb: &mut Workbook, f: &str) -> Value {
    wb.set_input(0, 99, 9, &format!("={}", f));
    wb.recalc();
    wb.sheets[0].value(99, 9)
}

fn n(v: f64) -> Value { Value::Number(v) }
fn t(s: &str) -> Value { Value::Text(s.into()) }

#[test]
fn excel_semantics() {
    let mut w = wb();
    let cases: Vec<(&str, Value)> = vec![
        ("SUM(C2:C6)", n(775.0)),
        ("SUM(C:C)", n(775.0)),
        ("1+2*3", n(7.0)),
        ("-2^2", n(4.0)),
        ("2^3^2", n(64.0)),
        ("10/4", n(2.5)),
        ("1/0", Value::Error(tabula::value::XlError::Div0)),
        ("\"a\"&1&TRUE", t("a1TRUE")),
        ("50%*10", n(5.0)),
        ("\"3\"+2", n(5.0)),
        ("SUMIFS(C:C,A:A,\"North\",B:B,\"Apples\")", n(150.0)),
        ("SUMIF(A2:A6,\"North\",C2:C6)", n(225.0)),
        ("SUMIFS(C2:C6,D2:D6,\">=\"&DATE(2024,2,1),D2:D6,\"<\"&DATE(2024,4,1))", n(375.0)),
        ("COUNTIFS(A:A,\"North\",C:C,\">60\")", n(2.0)),
        ("COUNTIF(B2:B6,\"P*\")", n(2.0)),
        ("COUNTIF(A1:A10,\"\")", n(4.0)),
        ("COUNTIF(A1:A10,\"<>North\")", n(7.0)),
        ("COUNT(C1:C6)", n(5.0)),
        ("COUNTA(A1:D6)", n(24.0)),
        ("COUNTBLANK(A1:A10)", n(4.0)),
        ("AVERAGE(C2:C6)", n(155.0)),
        ("AVERAGEIF(A2:A6,\"North\",C2:C6)", n(75.0)),
        ("XLOOKUP(\"East\",A:A,C:C)", n(300.0)),
        ("XLOOKUP(\"West\",A:A,C:C,\"none\")", t("none")),
        ("XLOOKUP(\"West\",A:A,C:C)", Value::Error(tabula::value::XlError::NA)),
        ("XLOOKUP(\"North\",A2:A6,C2:C6,,0,-1)", n(50.0)),
        ("XLOOKUP(260,C2:C6,A2:A6,,-1)", t("South")),
        ("XLOOKUP(260,C2:C6,A2:A6,,1)", t("East")),
        ("XLOOKUP(\"P*\",B2:B6,C2:C6,,2)", n(250.0)),
        ("INDEX(C2:C6,MATCH(\"East\",A2:A6,0))", n(300.0)),
        ("INDEX(A1:D6,3,2)", t("Pears")),
        ("MATCH(\"south\",A:A,0)", n(3.0)),
        ("VLOOKUP(\"East\",A2:C6,3,FALSE)", n(300.0)),
        ("IF(C2>90,\"big\",\"small\")", t("big")),
        ("IF(C2>200,\"a\",IF(C2>90,\"b\",\"c\"))", t("b")),
        ("IFS(C4>100,\"a\",C4>50,\"b\",TRUE,\"c\")", t("b")),
        ("IFS(FALSE,1)", Value::Error(tabula::value::XlError::NA)),
        ("IFERROR(1/0,\"oops\")", t("oops")),
        ("IFERROR(5,0)", n(5.0)),
        ("LEFT(\"Accounting\",4)", t("Acco")),
        ("RIGHT(\"Accounting\",3)", t("ing")),
        ("MID(\"Accounting\",3,4)", t("coun")),
        ("LEN(\"  ab \")", n(5.0)),
        ("CONCATENATE(\"a\",\"b\",1)", t("ab1")),
        ("FIND(\"c\",\"Accounting\")", n(2.0)),
        ("FIND(\"C\",\"Accounting\")", Value::Error(tabula::value::XlError::Value)),
        ("SEARCH(\"C\",\"Accounting\")", n(2.0)),
        ("SEARCH(\"c?u\",\"Accounting\")", n(3.0)),
        ("TRIM(\"  a   b  \")", t("a b")),
        ("ROUND(2.675,2)", n(2.68)),
        ("ROUND(-2.5,0)", n(-3.0)),
        ("ROUND(1234.5,-2)", n(1200.0)),
        ("ROUNDUP(1.21,1)", n(1.3)),
        ("ROUNDDOWN(-1.29,1)", n(-1.2)),
        ("AND(TRUE,1,C2>1)", Value::Bool(true)),
        ("OR(FALSE,0)", Value::Bool(false)),
        ("MONTH(D3)", n(2.0)),
        ("DAY(D6)", n(29.0)),
        ("YEAR(D2)", n(2024.0)),
        ("EOMONTH(D2,0)", n(45322.0)),
        ("EOMONTH(D2,1)", n(45351.0)),
        ("EOMONTH(D2,-2)", n(45260.0)),
        ("TEXT(EOMONTH(D2,1),\"dd/mm/yyyy\")", t("29/02/2024")),
        ("ABS(-3.5)", n(3.5)),
        ("SUBTOTAL(9,C2:C6)", n(775.0)),
        ("SUBTOTAL(109,C2:C6)", n(775.0)),
        ("SUBTOTAL(1,C2:C6)", n(155.0)),
        ("SUBTOTAL(3,A1:A6)", n(6.0)),
        ("TEXT(1234.567,\"#,##0.00\")", t("1,234.57")),
        ("TEXT(0.25,\"0%\")", t("25%")),
        ("VALUE(\"1,234.5\")", n(1234.5)),
        ("DATE(2024,14,1)", n(45689.0)),
        ("UPPER(\"abc\")&LOWER(\"DEF\")", t("ABCdef")),
        ("SUBSTITUTE(\"a-b-c\",\"-\",\"+\",2)", t("a-b+c")),
        ("SUMPRODUCT((A2:A6=\"North\")*C2:C6)", n(225.0)),
        ("MAX(C:C)-MIN(C:C)", n(250.0)),
        ("MAXIFS(C:C,A:A,\"North\")", n(100.0)),
        ("TEXTJOIN(\",\",TRUE,A2:A4)", t("North,South,North")),
        ("NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))", n(23.0)),
        ("DATEDIF(DATE(2020,5,15),DATE(2024,3,1),\"Y\")", n(3.0)),
        ("PMT(0.05/12,60,10000)", n(-188.71233644010877)),
        ("MOD(-3,2)", n(1.0)),
        ("INT(-1.5)", n(-2.0)),
        ("1=1", Value::Bool(true)),
        ("\"a\"=\"A\"", Value::Bool(true)),
        ("\"b\">\"A\"", Value::Bool(true)),
        ("1<\"a\"", Value::Bool(true)),
        ("SUM(1,\"2\",TRUE)", n(4.0)),
        ("ISBLANK(Z99)", Value::Bool(true)),
        ("CEILING(4.42,0.05)", n(4.45)),
        ("FLOOR(-2.5,-2)", n(-2.0)),
        ("YEARFRAC(DATE(2024,1,1),DATE(2024,7,1))", n(0.5)),
        ("IFERROR(XLOOKUP(\"x\",A:A,C:C),0)", n(0.0)),
        ("COUNTIFS(A2:A6,{\"North\",\"East\"})", n(3.0)),
        ("SUM(COUNTIFS(A2:A6,{\"North\",\"East\"}))", n(4.0)),
        ("SUM(XLOOKUP(\"North\",A2:A6,C2:C6):C6)", n(775.0)),
    ];
    let mut fails = vec![];
    for (f, exp) in cases {
        let got = eval(&mut w, f);
        let ok = match (&got, &exp) {
            (Value::Number(a), Value::Number(b)) => (a - b).abs() < 1e-9,
            _ => got == exp,
        };
        if !ok { fails.push(format!("{} => {:?} (expected {:?})", f, got, exp)); }
    }
    assert!(fails.is_empty(), "\n{}", fails.join("\n"));
}

#[test]
fn spill_and_filter() {
    let mut w = wb();
    w.set_input(0, 0, 6, "=UNIQUE(A2:A6)");
    w.recalc();
    assert_eq!(w.sheets[0].value(0, 6), t("North"));
    assert_eq!(w.sheets[0].value(1, 6), t("South"));
    assert_eq!(w.sheets[0].value(2, 6), t("East"));
    w.set_input(0, 0, 7, "=SUM(G1:G3&\"\"=\"East\")");
    w.set_input(0, 1, 6, "block");
    w.recalc();
    assert_eq!(w.sheets[0].value(0, 6), Value::Error(tabula::value::XlError::Spill));
    // subtotal ignores filtered rows
    w.sheets[0].filtered_rows.insert(2);
    w.set_input(0, 20, 0, "=SUBTOTAL(9,C2:C6)");
    w.recalc();
    assert_eq!(w.sheets[0].value(20, 0), n(525.0));
    // circular
    w.set_input(0, 30, 0, "=A32");
    w.set_input(0, 31, 0, "=A31+1");
    w.recalc();
    assert!(w.circular);
}
