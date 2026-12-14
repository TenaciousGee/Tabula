use tabula::address::Range;
use tabula::value::Value;
use tabula::workbook::{Comment, FitMode, Paper, Workbook};

fn dir() -> std::path::PathBuf {
    let d = std::env::temp_dir().join("tabula_extras_test");
    std::fs::create_dir_all(&d).unwrap();
    d
}

fn sample() -> Workbook {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "Amount");
    wb.set_input(0, 1, 0, "10");
    wb.set_input(0, 2, 0, "=A2*2");
    wb.sheets[0].comments.insert((0, 0), Comment { author: "Jane Smith".into(), text: "Checked against\nthe ledger".into(), visible: false });
    wb.sheets[0].comments.insert((5, 3), Comment { author: String::new(), text: "Note on an empty cell".into(), visible: true });
    wb
}

#[test]
fn notes_round_trip() {
    for ext in ["xlsx", "ods"] {
        let wb = sample();
        let p = dir().join(format!("notes.{}", ext));
        tabula::io::save(&wb, &p).unwrap();
        let back = tabula::io::open(&p).unwrap();
        let c = back.sheets[0].comments.get(&(0, 0)).unwrap_or_else(|| panic!("{} lost the note", ext));
        assert_eq!(c.author, "Jane Smith", "{}", ext);
        assert_eq!(c.text, "Checked against\nthe ledger", "{}", ext);
        let e = back.sheets[0].comments.get(&(5, 3)).unwrap_or_else(|| panic!("{} lost the empty-cell note", ext));
        assert_eq!(e.text, "Note on an empty cell");
        if ext == "ods" {
            assert!(e.visible);
        }
    }
}

#[test]
fn print_settings_and_calc_mode() {
    let mut wb = sample();
    wb.sheets[0].print_area = Some(Range::new(0, 0, 20, 4));
    wb.sheets[0].page.paper = Paper::Letter;
    wb.sheets[0].page.landscape = true;
    wb.sheets[0].page.fit = FitMode::AllColumns;
    wb.sheets[0].page.gridlines = true;
    wb.sheets[0].page.margins = [1.0, 1.0, 0.5, 0.5];
    wb.manual_calc = true;
    let p = dir().join("print.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let back = tabula::io::open(&p).unwrap();
    let sh = &back.sheets[0];
    assert_eq!(sh.print_area, Some(Range::new(0, 0, 20, 4)));
    assert_eq!(sh.page.paper, Paper::Letter);
    assert!(sh.page.landscape);
    assert_eq!(sh.page.fit, FitMode::AllColumns);
    assert!(sh.page.gridlines);
    assert_eq!(sh.page.margins, [1.0, 1.0, 0.5, 0.5]);
    assert!(back.manual_calc);
}

#[test]
fn manual_calculation_waits_for_f9() {
    let mut wb = sample();
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 0), Value::Number(20.0));
    wb.manual_calc = true;
    wb.set_input(0, 1, 0, "50");
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 0), Value::Number(20.0));
    assert!(wb.calc_pending);
    wb.recalc_now();
    assert_eq!(wb.sheets[0].value(2, 0), Value::Number(100.0));
    assert!(!wb.calc_pending);
}

#[test]
fn external_links() {
    // the source workbook
    let mut src = Workbook::new();
    src.sheets[0].name = "Totals".into();
    src.set_input(0, 0, 1, "125");
    src.set_input(0, 1, 1, "75");
    let sp = dir().join("Source Book.xlsx");
    tabula::io::save(&src, &sp).unwrap();
    // a workbook linking to it
    let mut wb = Workbook::new();
    let f = format!("=SUM('{}/[Source Book.xlsx]Totals'!B1:B2)*2", dir().display());
    wb.set_input(0, 0, 0, &f);
    wb.set_input(0, 1, 0, "=[Other.xlsx]Sheet1!A1");
    wb.recalc();
    let links = tabula::links::list(&wb);
    assert_eq!(links.len(), 2);
    let ours = links.iter().find(|l| l.file == "Source Book.xlsx").unwrap();
    assert_eq!(ours.cells, vec![(0, 0, 0)]);
    assert_eq!(tabula::links::status(&wb, ours), "OK");
    let other = links.iter().find(|l| l.file == "Other.xlsx").unwrap();
    assert_eq!(tabula::links::status(&wb, other), "Source not found");
    assert_eq!(tabula::links::update_values(&mut wb, ours).unwrap(), 1);
    assert_eq!(wb.sheets[0].value(0, 0), Value::Number(400.0));
    // the value survives a normal recalculation (links aren't re-read every time)
    wb.recalc();
    assert_eq!(wb.sheets[0].value(0, 0), Value::Number(400.0));
    // saved as real Excel links and read back
    let p = dir().join("links.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let mut back = tabula::io::open(&p).unwrap();
    let f2 = back.sheets[0].get(0, 0).unwrap().formula.clone().unwrap();
    assert!(f2.contains("[Source Book.xlsx]Totals'!B1:B2"), "{}", f2);
    assert_eq!(back.sheets[0].value(0, 0), Value::Number(400.0));
    assert_eq!(tabula::links::list(&back).len(), 2);
    // break the link: the formula becomes its value
    let l = tabula::links::list(&back).into_iter().find(|l| l.file == "Source Book.xlsx").unwrap();
    assert_eq!(tabula::links::break_link(&mut back, &l), 1);
    assert!(back.sheets[0].get(0, 0).unwrap().formula.is_none());
    assert_eq!(back.sheets[0].value(0, 0), Value::Number(400.0));
    assert_eq!(tabula::links::list(&back).len(), 1);
}

#[test]
fn chart_filters_render_and_round_trip() {
    use tabula::chart::{self, Chart, ChartKind, Element};
    let mut wb = Workbook::new();
    for (r, row) in [["", "A", "B", "C"], ["Jan", "1", "10", "100"], ["Feb", "2", "20", "200"], ["Mar", "3", "30", "300"]].iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_input(0, r as u32, c as u32, v);
        }
    }
    wb.recalc();
    let (series, _) = chart::build_series(&wb, "Sheet1", tabula::address::Range::new(0, 0, 3, 3), ChartKind::Column, None);
    let mut ch = Chart { kind: ChartKind::Column, series, w: 480.0, h: 300.0, ..Default::default() };
    let full = chart::render(&wb, &ch, 480.0, 300.0, 1.0);
    ch.series[1].fmt.hidden = true;
    ch.hidden_cats = vec![0];
    let part = chart::render(&wb, &ch, 480.0, 300.0, 1.0);
    // 3 series x 3 months of bars before; 2 series x 2 months after
    let bars = |d: &chart::Drawing| d.hits.iter().filter(|h| matches!(h.el, Element::Series(_)) && h.point.is_some()).count();
    assert_eq!(bars(&full), 9);
    assert_eq!(bars(&part), 4);
    // hits still name the original series and months
    assert!(part.hits.iter().any(|h| h.el == Element::Series(2) && h.point == Some(2)));
    assert!(!part.hits.iter().any(|h| h.el == Element::Series(1)));
    assert!(!part.hits.iter().any(|h| matches!(h.el, Element::Series(_)) && h.point == Some(0)));
    // the third series keeps its own colour
    let c2 = chart::series_color(0, 2);
    assert!(part.paths.iter().any(|p| p.fill == Some(c2)));
    wb.sheets[0].charts.push(ch);
    let p = dir().join("filters.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let back = tabula::io::open(&p).unwrap();
    let ch2 = &back.sheets[0].charts[0];
    assert!(ch2.series[1].fmt.hidden && !ch2.series[0].fmt.hidden);
    assert_eq!(ch2.hidden_cats, vec![0]);
}

#[test]
fn data_validation_round_trip() {
    use tabula::address::Range;
    use tabula::validation::*;
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 5, "Red");
    wb.set_input(0, 1, 5, "Green");
    let sh = &mut wb.sheets[0];
    sh.set_validation(&[Range::new(0, 0, 9, 0), Range::new(0, 2, 4, 2)], Some(Validation { kind: DvKind::List, f1: "Yes,No,Maybe".into(), input_title: "Answer".into(), input_msg: "Pick one".into(), ..Default::default() }));
    sh.set_validation(&[Range::new(0, 1, 9, 1)], Some(Validation { kind: DvKind::Whole, op: DvOp::Between, f1: "1".into(), f2: "=$F$10".into(), alert: DvAlert::Warning, error_title: "Too big".into(), error_msg: "Keep it small".into(), dropdown: false, ..Default::default() }));
    sh.set_validation(&[Range::new(0, 3, 0, 3)], Some(Validation { kind: DvKind::List, f1: "=$F$1:$F$2".into(), dropdown: false, ..Default::default() }));
    sh.set_validation(&[Range::new(0, 4, 0, 4)], Some(Validation { kind: DvKind::Date, op: DvOp::GreaterEq, f1: "01/01/2024".into(), ..Default::default() }));
    let p = dir().join("validation.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let back = tabula::io::open(&p).unwrap();
    let v = &back.sheets[0].validations;
    assert_eq!(v.len(), 4, "{:?}", v);
    let list = v.iter().find(|x| x.f1 == "Yes,No,Maybe").unwrap();
    assert_eq!(list.ranges, vec![Range::new(0, 0, 9, 0), Range::new(0, 2, 4, 2)]);
    assert_eq!((list.input_title.as_str(), list.input_msg.as_str(), list.dropdown), ("Answer", "Pick one", true));
    let whole = v.iter().find(|x| x.kind == DvKind::Whole).unwrap();
    assert_eq!((whole.f1.as_str(), whole.f2.as_str(), whole.alert), ("1", "=$F$10", DvAlert::Warning));
    assert_eq!((whole.error_title.as_str(), whole.error_msg.as_str()), ("Too big", "Keep it small"));
    let rl = v.iter().find(|x| x.f1 == "=$F$1:$F$2").unwrap();
    assert!(rl.ranges == vec![Range::new(0, 3, 0, 3)]);
    let d = v.iter().find(|x| x.kind == DvKind::Date).unwrap();
    assert_eq!(d.f1, "01/01/2024");
    assert!(back.sheets[0].validation_at(3, 2).is_some());
}
