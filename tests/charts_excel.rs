//! Charts made by Excel survive Tabula: opened, saved and compared part by part.
use std::io::Read;
use tabula::workbook::Workbook;

fn parts(p: &std::path::Path) -> Vec<(String, Vec<u8>)> {
    let mut z = zip::ZipArchive::new(std::fs::File::open(p).unwrap()).unwrap();
    (0..z.len())
        .map(|i| {
            let mut e = z.by_index(i).unwrap();
            let mut v = vec![];
            e.read_to_end(&mut v).unwrap();
            (e.name().to_string(), v)
        })
        .collect()
}

fn text(ps: &[(String, Vec<u8>)], name: &str) -> String {
    String::from_utf8_lossy(&ps.iter().find(|p| p.0 == name).unwrap_or_else(|| panic!("no {}", name)).1).to_string()
}

fn charts(ps: &[(String, Vec<u8>)]) -> Vec<String> {
    let mut v: Vec<String> = ps.iter().filter(|p| p.0.starts_with("xl/charts/chart") && p.0.ends_with(".xml")).map(|p| String::from_utf8_lossy(&p.1).to_string()).collect();
    v.sort();
    v
}

fn dir() -> std::path::PathBuf {
    let d = std::env::temp_dir().join("tabula_charts_excel");
    std::fs::create_dir_all(&d).unwrap();
    d
}

fn data(name: &str) -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(name)
}

#[test]
fn unchanged_charts_are_saved_exactly() {
    for f in ["excel_chart_bar19.xlsx", "excel_chart_line03.xlsx", "excel_chart_stock01.xlsx", "excel_chartsheet01.xlsx", "excel_chart_errorbars02.xlsx", "excel_chart_bar12.xlsx", "excel_chart_styled.xlsx"] {
        let wb = tabula::io::open(&data(f)).unwrap();
        let out = dir().join(f);
        tabula::io::save(&wb, &out).unwrap();
        assert_eq!(charts(&parts(&data(f))), charts(&parts(&out)), "{}", f);
    }
    // a chart sheet stays a chart sheet
    let out = parts(&dir().join("excel_chartsheet01.xlsx"));
    assert!(out.iter().any(|p| p.0.starts_with("xl/chartsheets/sheet")));
}

#[test]
fn linked_chart_parts_are_kept() {
    let out = dir().join("styled.xlsx");
    tabula::io::save(&tabula::io::open(&data("excel_chart_styled.xlsx")).unwrap(), &out).unwrap();
    let ps = parts(&out);
    let rels = text(&ps, "xl/charts/_rels/chart1.xml.rels");
    let ct = text(&ps, "[Content_Types].xml");
    for (id, kind) in [("rId1", "chartstyle"), ("rId2", "chartcolorstyle")] {
        let re = regex::Regex::new(&format!(r#"Id="{}"[^>]*Target="/([^"]+)""#, id)).unwrap();
        let target = re.captures(&rels).unwrap_or_else(|| panic!("{} missing in {}", id, rels))[1].to_string();
        assert!(ps.iter().any(|p| p.0 == target), "{} not in the file", target);
        assert!(ct.contains(&format!("PartName=\"/{}\" ContentType=\"application/vnd.ms-office.{}+xml\"", target, kind)), "{}", ct);
    }
}

#[test]
fn references_and_caches_follow_the_workbook() {
    let mut wb = tabula::io::open(&data("excel_chart_bar19.xlsx")).unwrap();
    // change data, rename the sheet and insert a row above the data
    wb.set_input(0, 0, 0, "100");
    wb.sheets[0].name = "Sales 2024".into();
    for ch in wb.sheets[0].charts.iter_mut() {
        for s in ch.series.iter_mut() {
            for r in [&mut s.name_ref, &mut s.cats, &mut s.vals].into_iter().flatten() {
                r.sheet = "Sales 2024".into();
            }
        }
    }
    wb.recalc();
    tabula::ops::insert_delete(&mut wb, 0, tabula::formula::refs::Axis::Rows, 0, 1);
    wb.recalc();
    let out = dir().join("moved.xlsx");
    tabula::io::save(&wb, &out).unwrap();
    let ps = parts(&out);
    let xml = charts(&ps).remove(0);
    assert!(xml.contains("<c:f>'Sales 2024'!$A$2:$A$6</c:f>"), "{}", &xml[..xml.len().min(900)]);
    assert!(xml.contains("<c:v>100</c:v>"));
    // the original styling is still there
    assert!(xml.contains("<c:barDir val=\"bar\"/>"));
}

#[test]
fn edited_charts_keep_names_and_straight_lines() {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 1, "=\"Revenue \"&\"2024\"");
    wb.set_input(0, 0, 2, "Costs");
    for r in 1..6u32 {
        wb.set_input(0, r, 0, &format!("Q{}", r));
        wb.set_input(0, r, 1, &format!("={}*10", r));
        wb.set_input(0, r, 2, &format!("{}", r * 7));
    }
    wb.recalc();
    let (series, _) = tabula::chart::build_series(&wb, "Sheet1", tabula::address::Range::new(0, 0, 5, 2), tabula::chart::ChartKind::Line, None);
    wb.sheets[0].charts.push(tabula::chart::Chart { kind: tabula::chart::ChartKind::Line, series, w: 480.0, h: 300.0, col: 4, row: 1, ..Default::default() });
    let out = dir().join("line.xlsx");
    tabula::io::save(&wb, &out).unwrap();
    let xml = charts(&parts(&out)).remove(0);
    // series names from cells (one from a formula) are cached, so Excel's legend shows them
    assert!(xml.contains("<c:v>Revenue 2024</c:v>"), "{}", xml);
    assert!(xml.contains("<c:v>Costs</c:v>"));
    // values from formulas are cached too
    assert!(xml.contains("<c:v>50</c:v>"));
    // straight lines unless smoothing was asked for
    assert_eq!(xml.matches("<c:smooth val=\"0\"/>").count(), 2);
    // and Tabula reads it back the same
    let back = tabula::io::open(&out).unwrap();
    let ch = &back.sheets[0].charts[0];
    assert_eq!(ch.series.len(), 2);
    assert_eq!(ch.series[0].fmt.smooth, Some(false));
}
