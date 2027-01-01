//! Charts in .ods files.
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::chart::*;
use tabula::io::{losses, open, save};
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn again(wb: &Workbook, n: &str) -> Workbook {
    let d = std::env::temp_dir().join(format!("tabula-ods-charts-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    save(wb, &d.join(n)).unwrap();
    let b = open(&d.join(n)).unwrap();
    assert!(b.lost.is_empty(), "{:?}", b.lost);
    b
}

/// A chart without where it came from, and with its place rounded to pixels.
fn plain(c: &Chart) -> Chart {
    let mut c = c.clone();
    c.origin = Origin(None);
    c.source = None;
    for v in [&mut c.dx, &mut c.dy, &mut c.w, &mut c.h] {
        *v = v.round();
    }
    c
}

#[test]
fn every_kind_and_setting() {
    let mut a = Workbook::new();
    a.sheets[0].name = "It's data".into();
    a.sheets.push(Sheet::new("Two"));
    for (r, row) in [["", "North", "South & \"East\""], ["Jan", "10", "40"], ["Feb", "20", ""], ["Mar", "30.5", "20"], ["Apr", "-5", "15"]].iter().enumerate() {
        for (c, t) in row.iter().enumerate() {
            a.set_input(0, r as u32, c as u32, t);
        }
    }
    let on = |c1, r1, c2, r2| Some(DataRef::new("It's data", Range::new(r1, c1, r2, c2)));
    let text = |size, bold, color| TextFmt { size, bold, color };
    let mut charts = vec![];
    for (i, kind) in [ChartKind::Column, ChartKind::Bar, ChartKind::Line, ChartKind::Pie, ChartKind::Doughnut, ChartKind::Area, ChartKind::Scatter].into_iter().enumerate() {
        for grouping in [Grouping::Clustered, Grouping::Stacked, Grouping::Percent] {
            if grouping != Grouping::Clustered && !kind.supports_grouping() {
                continue;
            }
            let cats = if kind == ChartKind::Scatter { on(1, 1, 1, 4) } else { on(0, 1, 0, 4) };
            let line = matches!(kind, ChartKind::Line | ChartKind::Scatter);
            let smooth = line.then_some(false);
            let s = |k: u32| Series { name_ref: on(k, 0, k, 0), cats: cats.clone(), vals: on(k, 1, k, 4), fmt: SeriesFmt { smooth, ..Default::default() }, ..Default::default() };
            // once plain, once with everything changed
            let base = Chart { kind, grouping, gridlines: !kind.is_round(), series: vec![s(1), s(2)], show_title: false, col: 3 + i as u32, row: 2 + charts.len() as u32, dx: 7.0, dy: 5.0, ..Default::default() };
            charts.push(base.clone());
            let mut c = base;
            c.row += 1;
            (c.title, c.show_title, c.title_fmt) = ("Two  spaces <&>\nand lines".into(), true, text(Some(18.0), Some(true), Some(0x112233)));
            (c.legend, c.legend_fmt) = ([LegendPos::None, LegendPos::Top, LegendPos::Bottom, LegendPos::Left][i % 4], text(None, None, None));
            (c.style, c.by_rows, c.show_hidden, c.blanks) = (2, true, true, [Blanks::Zero, Blanks::Span][i % 2]);
            (c.data_labels, c.labels_fmt) = (true, text(Some(11.0), None, Some(0xFF0000)));
            (c.area_fill, c.area_border, c.plot_fill) = (Some(0xFFFFE0), Some(0x00FF00), Some(0xEEEEEE));
            if !kind.is_round() {
                (c.x_title, c.y_title, c.gridlines) = ("Across".into(), "Up".into(), false);
                c.val_axis = AxisFmt { min: Some(-10.0), max: Some(80.0), major: Some(20.0), num_fmt: "0.00".into(), text: text(Some(12.0), Some(true), None), hidden: false };
                c.cat_axis.hidden = true;
            }
            c.series[0].name_ref = None;
            c.series[0].name_text = "Typed & named".into();
            c.series[1].fmt.hidden = true;
            c.hidden_cats = vec![1, 3];
            c.series[0].fmt.points = if line { vec![] } else { vec![(1, 0x123456)] };
            if !kind.is_round() {
                c.series[0].fmt.line = Some(0xAA0000);
                c.series[0].fmt.fill = Some(0x0000AA);
            }
            if kind != ChartKind::Scatter && !kind.is_round() {
                c.series[0].fmt.width = Some(3.0);
            }
            if line {
                c.series[0].fmt.smooth = Some(true);
            }
            if kind == ChartKind::Scatter {
                (c.series[0].fmt.joined, c.series[0].fmt.width, c.series[0].fmt.markers) = (true, Some(1.5), Some(false));
            }
            if kind == ChartKind::Line {
                c.series[1].fmt.markers = Some(false);
            }
            charts.push(c);
        }
    }
    a.sheets[1].charts = charts;
    a.sheets[1].comments.insert((2, 3), Comment { text: "under a chart".into(), ..Default::default() });
    assert!(losses(&a, "ods").is_empty());
    let b = again(&a, "all.ods");
    assert_eq!(b.sheets[1].comments[&(2, 3)].text, "under a chart");
    assert_eq!(b.sheets[1].charts.len(), a.sheets[1].charts.len());
    for (x, y) in a.sheets[1].charts.iter().zip(&b.sheets[1].charts) {
        assert_eq!(plain(x), plain(y), "{:?} {:?}", x.kind, x.grouping);
    }
}

#[test]
fn from_excel_and_libreoffice() {
    let a = open(&data("charts.xlsx")).unwrap();
    let b = open(&data("charts_lo.ods")).unwrap();
    assert!(!b.lost.iter().any(|l| l.contains("chart") || l.contains("picture")), "{:?}", b.lost);
    let c = again(&a, "excel.ods");
    for (what, w) in [("LibreOffice", &b), ("Tabula", &c)] {
        assert_eq!(w.sheets[1].charts.len(), 7, "{}", what);
        for (x, y) in a.sheets[1].charts.iter().zip(&w.sheets[1].charts) {
            let s = |c: &Chart| (c.kind, c.grouping, c.title.clone(), c.legend, c.x_title.clone(), c.y_title.clone(), c.data_labels, c.blanks, (c.col, c.row, c.w.round(), c.h.round()), c.series.iter().map(|s| (s.name_ref.clone(), s.name_text.clone(), s.cats.clone(), s.vals.clone(), s.fmt.joined)).collect::<Vec<_>>());
            assert_eq!(s(x), s(y), "{}", what);
        }
        let v = &w.sheets[1].charts[0].val_axis;
        assert_eq!((v.min, v.max, v.major, v.num_fmt.as_str()), (Some(0.0), Some(60.0), Some(15.0), "0.0"), "{}", what);
        let f = &w.sheets[1].charts[0].series[1].fmt;
        assert_eq!((f.fill, f.line, f.width), (Some(0x00AA00), Some(0x000080), Some(2.0)), "{}", what);
        assert_eq!(point_color(&w.sheets[1].charts[3], 0, 1), 0x123456, "{}", what);
    }
}

#[test]
fn chart_sheets_and_more_objects() {
    let mut a = Workbook::new();
    a.set_input(0, 0, 0, "1");
    a.sheets.push(Sheet::new("Chart1"));
    a.sheets[1].chartsheet = true;
    a.sheets[1].charts.push(Chart { series: vec![Series { vals: Some(DataRef::new("Sheet1", Range::cell(0, 0))), name_text: "x".into(), ..Default::default() }], ..Default::default() });
    let b = again(&a, "sheet.ods");
    assert!(b.sheets[1].chartsheet && !b.sheets[0].chartsheet && b.sheets[1].charts.len() == 1);
    // saved once more
    assert_eq!(plain(&again(&b, "sheet2.ods").sheets[1].charts[0]), plain(&b.sheets[1].charts[0]));
}
