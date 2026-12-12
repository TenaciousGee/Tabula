use tabula::value::Value;
use tabula::workbook::*;

fn sample() -> Workbook {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "Item");
    wb.set_input(0, 0, 1, "Amount");
    wb.set_input(0, 1, 0, "Rent");
    wb.set_input(0, 1, 1, "£1,250.50");
    wb.set_input(0, 2, 0, "Rates");
    wb.set_input(0, 2, 1, "300");
    wb.set_input(0, 3, 0, "Total");
    wb.set_input(0, 3, 1, "=SUM(B2:B3)");
    wb.set_input(0, 4, 1, "31/12/2024");
    wb.set_input(0, 5, 1, "12.5%");
    wb.set_input(0, 6, 1, "=XLOOKUP(\"Rates\",A2:A3,B2:B3)");
    let mut st = wb.style(0).clone();
    st.bold = true;
    st.fill = Some(0xFFFF00);
    st.bottom = Border { style: BorderStyle::Thin, color: 0 };
    let id = wb.intern_style(st);
    wb.sheets[0].cell_mut(0, 0).style = id;
    wb.sheets[0].col_widths.insert(0, 120.0);
    wb.sheets[0].freeze_rows = 1;
    wb.sheets[0].merges.push(tabula::address::Range::new(8, 0, 8, 2));
    wb.set_input(0, 8, 0, "Merged");
    wb.sheets.push(Sheet::new("Second Sheet"));
    let mut h = Sheet::new("Hidden");
    h.hidden = true;
    wb.sheets.push(h);
    wb.set_input(1, 0, 0, "='Sheet1'!B4*2");
    wb.recalc();
    wb
}

#[test]
fn roundtrip_all_formats() {
    let dir = std::env::temp_dir().join("tabula_rt");
    std::fs::create_dir_all(&dir).unwrap();
    for ext in ["xlsx", "ods", "xls", "csv"] {
        let wb = sample();
        let p = dir.join(format!("t.{}", ext));
        let w = tabula::io::save(&wb, &p).unwrap_or_else(|e| panic!("{}: {}", ext, e));
        eprintln!("{} warnings: {:?}", ext, w);
        let back = tabula::io::open(&p).unwrap_or_else(|e| panic!("open {}: {}", ext, e));
        let s = &back.sheets[0];
        assert_eq!(s.value(3, 1), Value::Number(1550.5), "{} total", ext);
        assert_eq!(s.value(0, 0), Value::Text("Item".into()), "{}", ext);
        if ext != "csv" {
            assert_eq!(s.value(6, 1), Value::Number(300.0), "{} xlookup", ext);
            assert_eq!(back.sheets.len(), 3, "{}", ext);
            assert!(back.sheets[2].hidden && !back.sheets[1].hidden, "{} hidden sheet", ext);
            assert_eq!(back.sheets[1].name, "Second Sheet");
            assert_eq!(back.sheets[1].value(0, 0), Value::Number(3101.0), "{} cross-sheet", ext);
            assert_eq!(s.value(4, 1), Value::Number(45657.0), "{} date", ext);
            assert!(tabula::numfmt::is_date_format(&back.style(s.style_id(4, 1)).num_fmt), "{} date fmt", ext);
        }
        if ext == "xlsx" || ext == "ods" {
            assert!(s.get(3, 1).unwrap().formula.is_some(), "{} formula kept", ext);
        }
        if ext == "xlsx" {
            let st = back.style(s.style_id(0, 0));
            assert!(st.bold && st.fill == Some(0xFFFF00), "xlsx style {:?}", st);
            assert_eq!(s.freeze_rows, 1);
            assert_eq!(s.merges.len(), 1);
            assert_eq!(s.col_widths.get(&0).copied(), Some(120.0));
        }
    }
}
