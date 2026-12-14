use tabula::address::Range;
use tabula::chart::{self, ChartKind, DataRef, Grouping, LegendPos};
use tabula::pivot::{self, Area, Pivot};
use tabula::workbook::Workbook;

fn sample() -> Workbook {
    let mut wb = Workbook::new();
    let rows = [["Account", "Net", "VAT"], ["Rent", "100", "20"], ["Travel", "50", "10"], ["Software", "80", "16"], ["Rent", "40", "8"]];
    for (r, row) in rows.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_input(0, r as u32, c as u32, v);
        }
    }
    wb.sheets[0].name = "Data Sheet".into();
    wb
}

fn add_chart(wb: &mut Workbook) {
    let (series, by_rows) = chart::build_series(wb, "Data Sheet", Range::new(0, 0, 4, 2), ChartKind::Bar, None);
    let ch = chart::Chart {
        kind: ChartKind::Bar,
        grouping: Grouping::Stacked,
        title: "Costs".into(),
        legend: LegendPos::Top,
        data_labels: true,
        x_title: "Account".into(),
        y_title: "Amount".into(),
        series,
        by_rows,
        source: Some(DataRef::new("Data Sheet", Range::new(0, 0, 4, 2))),
        col: 5,
        row: 1,
        dx: 10.0,
        dy: 4.0,
        w: 400.0,
        h: 240.0,
        ..Default::default()
    };
    wb.sheets[0].charts.push(ch);
}

fn add_pivot(wb: &mut Workbook) {
    let dr = DataRef::new("Data Sheet", Range::new(0, 0, 4, 2));
    let src = pivot::read_source(wb, &dr).unwrap();
    let mut p = Pivot::new("PivotTable1", dr, (10, 0));
    p.add(&src, 0, Area::Rows, None);
    p.add(&src, 1, Area::Values, None);
    p.out = Some(Range::new(10, 0, 14, 1));
    wb.sheets[0].pivots.push(p);
}

#[test]
fn xlsx_keeps_charts_and_pivots() {
    let mut wb = sample();
    add_chart(&mut wb);
    add_pivot(&mut wb);
    let dir = std::env::temp_dir().join("tabula_cp_test");
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("cp.xlsx");
    tabula::io::save(&wb, &path).unwrap();
    let back = tabula::io::open(&path).unwrap();
    let sh = &back.sheets[0];
    assert_eq!(sh.charts.len(), 1);
    let c = &sh.charts[0];
    assert_eq!(c.kind, ChartKind::Bar);
    assert_eq!(c.grouping, Grouping::Stacked);
    assert_eq!(c.title, "Costs");
    assert_eq!(c.legend, LegendPos::Top);
    assert!(c.data_labels);
    assert_eq!(c.x_title, "Account");
    assert_eq!(c.y_title, "Amount");
    assert_eq!(c.series.len(), 2);
    assert_eq!(c.series[0].vals.as_ref().unwrap().range, Range::new(1, 1, 4, 1));
    assert_eq!(c.series[0].vals.as_ref().unwrap().sheet, "Data Sheet");
    assert_eq!(c.series[1].name_ref.as_ref().unwrap().range, Range::cell(0, 2));
    assert_eq!((c.col, c.row), (5, 1));
    assert!((c.w - 400.0).abs() < 2.0 && (c.h - 240.0).abs() < 2.0, "{} x {}", c.w, c.h);
    let d = chart::resolve(&back, c);
    assert_eq!(d[0].cats, vec!["Rent", "Travel", "Software", "Rent"]);
    assert_eq!(sh.pivots.len(), 1);
    assert_eq!(sh.pivots[0], wb.sheets[0].pivots[0]);
}

#[test]
fn ods_keeps_pivots() {
    let mut wb = sample();
    add_pivot(&mut wb);
    let dir = std::env::temp_dir().join("tabula_cp_test");
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("cp.ods");
    tabula::io::save(&wb, &path).unwrap();
    let back = tabula::io::open(&path).unwrap();
    assert_eq!(back.sheets[0].pivots, wb.sheets[0].pivots);
}

#[test]
fn inserting_rows_moves_references() {
    let mut wb = sample();
    add_chart(&mut wb);
    add_pivot(&mut wb);
    tabula::ops::insert_delete(&mut wb, 0, tabula::formula::refs::Axis::Rows, 0, 2);
    let sh = &wb.sheets[0];
    assert_eq!(sh.charts[0].series[0].vals.as_ref().unwrap().range, Range::new(3, 1, 6, 1));
    assert_eq!(sh.charts[0].row, 3);
    assert_eq!(sh.pivots[0].source.range, Range::new(2, 0, 6, 2));
    assert_eq!(sh.pivots[0].anchor, (12, 0));
}

#[test]
fn xlsx_keeps_chart_formatting() {
    use tabula::chart::{AxisFmt, TextFmt};
    let mut wb = sample();
    add_chart(&mut wb);
    {
        let ch = &mut wb.sheets[0].charts[0];
        ch.kind = ChartKind::Column;
        ch.series[0].fmt.fill = Some(0x112233);
        ch.series[0].fmt.line = Some(0x445566);
        ch.series[0].fmt.width = Some(1.5);
        ch.series[0].fmt.points = vec![(2, 0xAA0000)];
        ch.series[1].fmt.labels = Some(true);
        ch.data_labels = false;
        ch.title_fmt = TextFmt { size: Some(18.0), bold: Some(true), color: Some(0x003366) };
        ch.legend_fmt = TextFmt { size: Some(11.0), bold: None, color: None };
        ch.val_axis = AxisFmt { min: Some(0.0), max: Some(200.0), major: Some(25.0), num_fmt: "#,##0".into(), text: TextFmt { size: Some(10.0), bold: None, color: Some(0x7F7F7F) }, hidden: false };
        ch.cat_axis.hidden = true;
        ch.area_fill = Some(0xF2F2F2);
        ch.no_border = true;
        ch.plot_fill = Some(0xFFFFEE);
    }
    let dir = std::env::temp_dir().join("tabula_cp_test");
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("fmt.xlsx");
    tabula::io::save(&wb, &path).unwrap();
    let back = tabula::io::open(&path).unwrap();
    let a = &wb.sheets[0].charts[0];
    let b = &back.sheets[0].charts[0];
    assert_eq!(b.series[0].fmt.fill, a.series[0].fmt.fill);
    assert_eq!(b.series[0].fmt.line, a.series[0].fmt.line);
    assert_eq!(b.series[0].fmt.width, a.series[0].fmt.width);
    assert_eq!(b.series[0].fmt.points, a.series[0].fmt.points);
    assert_eq!(b.series[1].fmt.labels, Some(true));
    assert!(!b.series[0].fmt.labels.unwrap_or(b.data_labels));
    assert_eq!(b.title_fmt, a.title_fmt);
    assert_eq!(b.legend_fmt.size, Some(11.0));
    assert_eq!((b.val_axis.min, b.val_axis.max, b.val_axis.major), (Some(0.0), Some(200.0), Some(25.0)));
    assert_eq!(b.val_axis.num_fmt, "#,##0");
    assert_eq!(b.val_axis.text.size, Some(10.0));
    assert_eq!(b.val_axis.text.color, Some(0x7F7F7F));
    assert!(b.cat_axis.hidden);
    assert_eq!(b.area_fill, Some(0xF2F2F2));
    assert!(b.no_border);
    assert_eq!(b.plot_fill, Some(0xFFFFEE));
}

#[test]
fn xlsx_keeps_automatic_title() {
    let mut wb = sample();
    let (series, _) = chart::build_series(&wb, "Data Sheet", Range::new(0, 0, 4, 1), ChartKind::Column, None);
    wb.sheets[0].charts.push(chart::Chart { series, auto_title: true, title: "Net".into(), ..Default::default() });
    let dir = std::env::temp_dir().join("tabula_cp_test");
    std::fs::create_dir_all(&dir).unwrap();
    let path = dir.join("autotitle.xlsx");
    tabula::io::save(&wb, &path).unwrap();
    let back = tabula::io::open(&path).unwrap();
    let c = &back.sheets[0].charts[0];
    assert!(c.auto_title && c.show_title);
    let d = chart::resolve(&back, c);
    assert_eq!(chart::title_text(c, &d), "Net");
}
