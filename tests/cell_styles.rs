//! Cell styles and the theme: against Excel's own, applied, saved and read back.
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::cell_styles::{self, CellStyle, Includes};
use tabula::io::{open, save};
use tabula::ops;
use tabula::value::Value;
use tabula::workbook::*;

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-styles-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn part(p: &Path, n: &str) -> String {
    let mut z = zip::ZipArchive::new(std::fs::File::open(p).unwrap()).unwrap();
    std::io::read_to_string(z.by_name(n).unwrap()).unwrap()
}

/// Every built-in style as Tabula works it out, next to what Excel wrote for the same theme.
#[test]
fn built_in_styles_are_excels() {
    let wb = open(Path::new("tests/data/cell_styles.xlsx")).unwrap();
    assert!(wb.cell_styles.len() >= 46, "{}", wb.cell_styles.len());
    let mut wrong = vec![];
    for s in wb.cell_styles.iter().filter(|s| s.builtin.is_some()) {
        let id = s.builtin.unwrap();
        let ours = cell_styles::builtin(&wb, id).unwrap();
        assert_eq!(ours.includes, s.includes, "{}", s.name);
        let (mut a, mut b) = (ours.look(&wb), s.look(&wb));
        a.cell_style = None;
        b.cell_style = None;
        // money is in the currency of whoever made the file
        if matches!(id, 4 | 7) {
            a.num_fmt = b.num_fmt.clone();
        }
        // a style that says "text colour" outright, or black
        for x in [&mut a, &mut b] {
            x.font_color = x.font_color.filter(|c| *c != wb.theme_colours()[1]);
        }
        if a != b {
            wrong.push(format!("{}\n  ours  {:?}\n  Excel {:?}", s.name, a, b));
        }
    }
    assert!(wrong.is_empty(), "{}", wrong.join("\n"));
    // and cells know which they have
    let named = wb.sheets.iter().flat_map(|s| s.cells.values()).filter(|c| wb.style(c.style).cell_style.is_some()).count();
    assert!(named >= 40, "{}", named);
}

fn styled() -> Workbook {
    let mut wb = Workbook::new();
    for (r, n) in ["Good", "Heading 1", "20% - Accent1", "Percent", "Normal", "Mine & yours"].iter().enumerate() {
        let r = r as u32;
        wb.set_input(0, r, 0, "1");
        if *n == "Mine & yours" {
            let style = Style { fill: Some(0x123456), h_align: HAlign::Center, wrap: true, num_fmt: "0.000".into(), cell_style: Some((*n).into()), ..wb.style(0).clone() };
            cell_styles::store(&mut wb, None, CellStyle { name: (*n).into(), builtin: None, includes: Includes { font: false, protection: false, ..Includes::ALL }, style });
        }
        let s = cell_styles::find(&wb, n).unwrap();
        ops::modify_style(&mut wb, 0, Range::cell(r, 0), |c| s.apply(c));
    }
    // changed since: bold, and without its fill
    let good = cell_styles::find(&wb, "Good").unwrap();
    wb.set_input(0, 6, 0, "2");
    ops::modify_style(&mut wb, 0, Range::cell(6, 0), |c| {
        good.apply(c);
        c.fill = None;
        c.bold = true;
    });
    cell_styles::remember_colour(&mut wb, 0x112233);
    cell_styles::remember_colour(&mut wb, 0xABCDEF);
    wb
}

fn same(a: &Workbook, b: &Workbook) {
    for r in 0..7 {
        let (x, y) = (a.style(a.sheets[0].style_id(r, 0)), b.style(b.sheets[0].style_id(r, 0)));
        assert_eq!(x, y, "row {}", r + 1);
    }
    let get = |w: &Workbook, n: &str| cell_styles::find(w, n).unwrap();
    for n in ["Good", "Heading 1", "Mine & yours"] {
        let (x, y) = (get(a, n), get(b, n));
        assert_eq!((x.builtin, x.includes), (y.builtin, y.includes), "{}", n);
        assert_eq!(x.look(a), y.look(b), "{}", n);
    }
    assert_eq!(a.theme_colours(), b.theme_colours());
    assert_eq!(a.style(0), b.style(0));
}

#[test]
fn styles_in_xlsx() {
    let wb = styled();
    let p = temp("s.xlsx");
    save(&wb, &p).unwrap();
    let back = open(&p).unwrap();
    same(&wb, &back);
    assert_eq!(back.recent_colours, [0xABCDEF, 0x112233]);
    assert_eq!(back.theme_font(false).as_deref(), Some("Aptos Narrow"));
    let x = part(&p, "xl/styles.xml");
    assert!(x.contains(r#"<cellStyle name="Good""#) && x.contains(r#"builtinId="26""#) && x.contains(r#"name="Mine &amp; yours""#));
    assert!(!x.contains("customBuiltin") && !x.contains("tabula"), "{}", x);
    // the standard font is the theme's, so a change of theme in Excel changes it
    assert!(x.contains(r#"<name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/>"#));
    // twice makes no difference
    let q = temp("s2.xlsx");
    save(&back, &q).unwrap();
    same(&wb, &open(&q).unwrap());
    // counts are what's there
    for (list, item) in [("fonts", "<font>"), ("fills", "<fill>"), ("borders", "<border>"), ("cellStyleXfs", "<xf "), ("cellXfs", "<xf "), ("cellStyles", "<cellStyle ")] {
        let a = x.find(&format!("<{} count=\"", list)).unwrap();
        let body = &x[a..x.find(&format!("</{}>", list)).unwrap()];
        let n: usize = body[list.len() + 9..].split('"').next().unwrap().parse().unwrap();
        assert_eq!(body.matches(item).count(), n, "{}", list);
    }
}

#[test]
fn styles_in_ods() {
    let wb = styled();
    let p = temp("s.ods");
    save(&wb, &p).unwrap();
    same(&wb, &open(&p).unwrap());
    // another theme
    let mut c = wb.clone();
    c.theme = Some(tabula::io::xlsx_styles::theme_of(vec![0xFFFFFF, 0, 0xEEEEEE, 0x222222, 0x111111, 0x333333, 0x444444, 0x555555, 0x666666, 0x777777, 0x888888, 0x999999]));
    save(&c, &p).unwrap();
    let b = open(&p).unwrap();
    assert_eq!(b.theme_colours(), c.theme_colours());
    let q = temp("t.xlsx");
    save(&b, &q).unwrap();
    assert_eq!(open(&q).unwrap().theme_colours(), c.theme_colours());
}

#[test]
fn an_excel_file_keeps_its_styles() {
    let wb = open(Path::new("tests/data/cell_styles.xlsx")).unwrap();
    for n in ["k.xlsx", "k.ods"] {
        let p = temp(n);
        save(&wb, &p).unwrap();
        let b = open(&p).unwrap();
        assert_eq!(b.theme_colours(), wb.theme_colours(), "{}", n);
        for (s, t) in wb.sheets.iter().zip(&b.sheets) {
            for (k, c) in s.cells.iter().filter(|c| c.1.value != Value::Empty) {
                assert_eq!(wb.style(c.style), b.style(t.style_id(k.0, k.1)), "{} {:?}", n, k);
            }
        }
        for s in &wb.cell_styles {
            let t = b.cell_styles.iter().find(|t| t.name == s.name).unwrap_or_else(|| panic!("{} lost in {}", s.name, n));
            assert_eq!((s.builtin, s.includes, s.look(&wb)), (t.builtin, t.includes, t.look(&b)), "{} {}", n, s.name);
        }
    }
}

#[test]
fn colours_in_use_and_merge() {
    let wb = styled();
    let used = cell_styles::colours_in_use(&wb, 0);
    assert!(used.contains(&0xC6EFCE) && used.contains(&0x006100) && used.contains(&0x123456) && !used.contains(&0xFFC7CE));
    let mut other = Workbook::new();
    assert!(cell_styles::merge(&mut other, &wb, true) >= 5);
    assert_eq!(cell_styles::find(&other, "Mine & yours").unwrap().style.fill, Some(0x123456));
}
