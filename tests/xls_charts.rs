//! Charts in .xls files.
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::chart::*;
use tabula::io::{losses, open, save};
use tabula::value::Value;
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn path(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-xls-charts-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn again(wb: &Workbook, n: &str) -> Workbook {
    save(wb, &path(n)).unwrap();
    let b = open(&path(n)).unwrap();
    assert!(b.lost.is_empty(), "{:?}", b.lost);
    b
}

/// A chart without where it came from, and with its place rounded: the format divides a column
/// into 1024 parts and a row into 256.
fn plain(c: &Chart) -> Chart {
    let mut c = c.clone();
    c.origin = Origin(None);
    c.source = None;
    for v in [&mut c.dx, &mut c.dy, &mut c.w, &mut c.h] {
        *v = v.round();
    }
    c
}

fn sample() -> Workbook {
    let mut a = Workbook::new();
    a.sheets[0].name = "It's data".into();
    a.sheets.push(Sheet::new("Two"));
    for (r, row) in [["", "North", "South & \"East\""], ["Jan", "10", "40"], ["Feb", "20", ""], ["Mar", "30.5", "20"], ["Apr", "-5", "15"]].iter().enumerate() {
        for (c, t) in row.iter().enumerate() {
            a.set_input(0, r as u32, c as u32, t);
        }
    }
    a
}

#[test]
fn every_kind_and_setting() {
    let mut a = sample();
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
            (c.title, c.show_title, c.title_fmt) = ("Two  spaces <&>\nand 日本".into(), true, text(Some(18.0), Some(true), Some(0x112233)));
            (c.legend, c.legend_fmt) = ([LegendPos::None, LegendPos::Top, LegendPos::Right, LegendPos::Left][i % 4], text(None, None, None));
            (c.style, c.show_hidden, c.blanks) = (2, true, [Blanks::Zero, Blanks::Span][i % 2]);
            (c.data_labels, c.labels_fmt) = (true, text(Some(11.0), None, Some(0xFF0000)));
            (c.area_fill, c.area_border, c.plot_fill) = (Some(0xFFFFE0), Some(0x00FF00), Some(0xEEEEEE).filter(|_| !kind.is_round()));
            if !kind.is_round() {
                (c.x_title, c.y_title, c.gridlines) = ("Across".into(), "Up".into(), false);
                c.val_axis = AxisFmt { min: Some(-10.0), max: Some(80.0), major: Some(20.0), num_fmt: "0.0000".into(), text: text(Some(12.0), Some(true), None), hidden: false };
                c.cat_axis.hidden = true;
            }
            c.series[0].name_ref = None;
            c.series[0].name_text = "Typed & named".into();
            if matches!(kind, ChartKind::Column | ChartKind::Bar) {
                c.series[0].fmt.points = vec![(1, 0x123456)];
                (c.series[1].fmt.line, c.series[1].fmt.width) = (Some(0xAA0000), Some(1.5));
            }
            if line {
                c.series[0].fmt.smooth = Some(true);
                (c.series[0].fmt.fill, c.series[0].fmt.line) = (Some(0x0000AA), Some(0x00AAAA));
            }
            if kind == ChartKind::Scatter {
                (c.series[0].fmt.joined, c.series[0].fmt.width, c.series[0].fmt.markers) = (true, Some(1.5), Some(false));
                c.series[0].fmt.fill = None;
            }
            if kind == ChartKind::Line {
                c.series[1].fmt.markers = Some(false);
            }
            charts.push(c);
        }
    }
    a.sheets[1].charts = charts;
    // the other things drawn on a sheet, beside them
    a.sheets[1].comments.insert((2, 3), Comment { author: "Me".into(), text: "under a chart".into(), visible: false });
    a.sheets[1].autofilter = Some(AutoFilter { range: Range::new(0, 0, 3, 1), filters: Default::default() });
    a.sheets[0].comments.insert((1, 1), Comment { author: "Me".into(), text: "first".into(), visible: true });
    let first = a.sheets[1].charts[0].clone();
    a.sheets[0].charts.push(first);
    assert!(losses(&a, "xls").is_empty(), "{:?}", losses(&a, "xls"));
    let b = again(&a, "all.xls");
    assert_eq!(b.sheets[1].comments, a.sheets[1].comments);
    assert_eq!(b.sheets[0].comments, a.sheets[0].comments);
    assert!(b.sheets[1].autofilter.is_some());
    for (p, q) in a.sheets.iter().zip(&b.sheets) {
        assert_eq!(p.cells.iter().filter(|c| !c.1.is_blank()).map(|c| (*c.0, c.1.value.clone())).collect::<Vec<_>>(), q.cells.iter().filter(|c| !c.1.is_blank()).map(|c| (*c.0, c.1.value.clone())).collect::<Vec<_>>());
        assert_eq!(p.charts.len(), q.charts.len());
        for (x, y) in p.charts.iter().zip(&q.charts) {
            let (mut x, mut y) = (plain(x), plain(y));
            for v in [&x.w - &y.w, &x.h - &y.h, &x.dx - &y.dx, &x.dy - &y.dy] {
                assert!(v.abs() <= 1.0, "{:?} {:?}: {}", x.kind, x.grouping, v);
            }
            (x.w, x.h, x.dx, x.dy) = (y.w, y.h, y.dx, y.dy);
            if !x.show_title {
                y.title = x.title.clone();
            }
            assert_eq!(x, y, "{:?} {:?}", x.kind, x.grouping);
        }
    }
}

#[test]
fn made_by_excel() {
    let wb = open(&data("excel_charts.xls")).unwrap();
    assert!(wb.lost.is_empty(), "{:?}", wb.lost);
    let n: Vec<usize> = wb.sheets.iter().map(|s| s.charts.len()).collect();
    assert_eq!(n, [0, 2, 1]);
    // the figures a chart keeps aren't cells of the sheet it's on
    assert!(wb.sheets[1].cells.is_empty() && wb.sheets[2].cells.is_empty());
    assert_eq!((wb.sheets[0].cells.len(), wb.sheets[0].value(0, 1)), (24, Value::Number(10.0)));
    let (l, p, a) = (&wb.sheets[1].charts[0], &wb.sheets[1].charts[1], &wb.sheets[2].charts[0]);
    assert_eq!((l.kind, p.kind, a.kind), (ChartKind::Line, ChartKind::Pie, ChartKind::Area));
    assert_eq!((l.show_title, p.title.as_str(), a.title.as_str()), (false, "Pie Chart Title Thingy", "Sheet 3 Chart with Title"));
    assert_eq!(l.series[1].name_text, "2nd Column");
    assert_eq!(l.series[1].vals, Some(DataRef::new("Sheet1", Range::new(0, 1, 5, 1))));
    // the full colours that newer versions write beside the old ones
    assert_eq!(p.series[0].fmt.points[0], (0, 0x4572A7));
    assert_eq!((l.w.round(), l.h.round()), (538.0, 305.0));

    let wb = open(&data("excel_scatter.xls")).unwrap();
    assert!(wb.lost.is_empty(), "{:?}", wb.lost);
    let (c, d) = (&wb.sheets[0].charts[0], &wb.sheets[1].charts[0]);
    assert!(wb.sheets[1].chartsheet && wb.sheets[1].cells.is_empty() && !wb.sheets[0].chartsheet);
    for c in [c, d] {
        assert_eq!((c.kind, c.auto_title, c.title.as_str(), c.series[0].fmt.joined), (ChartKind::Scatter, true, "Y", false));
        assert_eq!(c.series[0].cats, Some(DataRef::new("Sheet1", Range::new(1, 0, 2, 0))));
    }
    let again = again(&wb, "scatter.xls");
    assert!(again.sheets[1].chartsheet);
    assert_eq!(plain(&again.sheets[1].charts[0]), plain(d));
}

#[test]
fn from_libreoffice_and_xlsx() {
    let a = open(&data("charts.xlsx")).unwrap();
    let b = open(&data("charts_lo.xls")).unwrap();
    let c = again(&a, "from_xlsx.xls");
    for (what, w) in [("LibreOffice", &b), ("Tabula", &c)] {
        assert_eq!(w.sheets[1].charts.len(), 7, "{}", what);
        for (x, y) in a.sheets[1].charts.iter().zip(&w.sheets[1].charts) {
            let s = |c: &Chart| (c.kind, c.grouping, c.title.clone(), c.legend, c.x_title.clone(), c.y_title.clone(), c.data_labels, (c.col, c.row), c.series.iter().map(|s| (s.name_ref.clone(), s.cats.clone(), s.vals.clone(), s.fmt.joined)).collect::<Vec<_>>());
            assert_eq!(s(x), s(y), "{}", what);
            // (LibreOffice's columns aren't quite the width it says)
            assert!(what == "LibreOffice" || (x.w - y.w).abs() < 2.0 && (x.h - y.h).abs() < 2.0, "{}: {}x{} and {}x{}", what, x.w, x.h, y.w, y.h);
        }
        let v = &w.sheets[1].charts[0].val_axis;
        assert_eq!((v.min, v.max, v.major, v.num_fmt.as_str()), (Some(0.0), Some(60.0), Some(15.0), "0.0"), "{}", what);
    }
}

#[test]
fn chart_sheets_names_and_passwords() {
    let mut a = sample();
    let vals = |r2| Some(DataRef::new("It's data", Range::new(1, 1, r2, 1)));
    a.sheets[1].chartsheet = true;
    a.sheets[1].charts.push(Chart { series: vec![Series { vals: vals(4), name_text: "x".into(), ..Default::default() }], ..Default::default() });
    a.sheets.push(Sheet::new("After"));
    a.sheets[2].protection = Some(tabula::protect::SheetProtection::new("p"));
    a.set_input(2, 0, 0, "last");
    a.password = Some("secret".into());
    save(&a, &path("locked.xls")).unwrap();
    let b = tabula::io::open_with(&path("locked.xls"), Some("secret")).unwrap();
    assert!(b.sheets[1].chartsheet && b.sheets[1].charts.len() == 1 && b.sheets[1].cells.is_empty());
    assert_eq!(b.sheets[1].charts[0].series[0].name_text, "x");
    assert_eq!(b.sheets[2].value(0, 0), Value::Text("last".into()));
    assert!(b.sheets[2].protection.is_some());

    // what can't be there is said, and left out
    a.sheets[2].charts.push(Chart { series: vec![Series { vals: vals(70_000), ..Default::default() }], ..Default::default() });
    a.sheets[2].charts.push(Chart { series: vec![Series { vals: vals(4), ..Default::default() }], hidden_cats: vec![1], ..Default::default() });
    let l = losses(&a, "xls");
    assert!(l.iter().any(|l| l.contains("some charts")) && l.iter().any(|l| l.contains("Chart Filters")), "{:?}", l);
    a.password = None;
    assert_eq!(again(&a, "some.xls").sheets[2].charts.len(), 1);
}

#[test]
fn damaged_files_dont_stop_it() {
    // what's in a chart's records scrambled: something is read, or nothing, but no crash. (Only
    // those, as the reader of the cells isn't Tabula's own.)
    let file = std::fs::read(data("excel_charts.xls")).unwrap();
    let mut c = cfb::CompoundFile::open(std::io::Cursor::new(file.clone())).unwrap();
    let mut good = vec![];
    c.open_stream("/Workbook").unwrap().read_to_end(&mut good).unwrap();
    let (mut at, mut depth, mut bytes) = (0, 0, vec![]);
    while at + 4 <= good.len() {
        let (id, n) = (u16::from_le_bytes([good[at], good[at + 1]]), u16::from_le_bytes([good[at + 2], good[at + 3]]) as usize);
        match id {
            0x809 => depth += 1,
            0x0A => depth -= 1,
            _ if depth > 1 => bytes.extend(at + 4..at + 4 + n),
            _ => {}
        }
        at += 4 + n;
    }
    assert!(bytes.len() > 5000);
    let mut x = 12345u32;
    let mut read = 0;
    for k in 0..400 {
        let mut s = good.clone();
        for _ in 0..60 {
            x = x.wrapping_mul(1_103_515_245).wrapping_add(12345);
            s[bytes[(x as usize >> 8) % bytes.len()]] = (x >> 24) as u8;
        }
        let mut c = cfb::CompoundFile::open(std::io::Cursor::new(file.clone())).unwrap();
        c.open_stream("/Workbook").unwrap().write_all(&s).unwrap();
        c.flush().unwrap();
        let p = path("bad.xls");
        std::fs::write(&p, c.into_inner().into_inner()).unwrap();
        let wb = std::panic::catch_unwind(|| open(&p).unwrap()).unwrap_or_else(|_| panic!("crash on try {}", k));
        read += wb.sheets.iter().map(|s| s.charts.len()).sum::<usize>();
        for (w, ch) in wb.sheets.iter().flat_map(|s| s.charts.iter().map(|c| (&wb, c))) {
            render(w, ch, 400.0, 300.0, 1.0);
        }
    }
    assert!(read > 400, "{}", read);
}
