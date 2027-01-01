//! Cell styles (Home > Cell Styles): the ones Excel has built in, drawn from the workbook's own
//! theme, and those a workbook's users have made or changed.

use crate::io::xlsx_styles::{THEME, apply_tint};
use crate::workbook::{Border, BorderStyle, Style, Workbook};
use std::sync::Arc;

/// Which parts of a cell's formatting a style sets (the tick boxes of Excel's Style window).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Includes {
    pub number: bool,
    pub alignment: bool,
    pub font: bool,
    pub border: bool,
    pub fill: bool,
    pub protection: bool,
}

impl Includes {
    pub const ALL: Includes = Includes { number: true, alignment: true, font: true, border: true, fill: true, protection: true };
    pub const NONE: Includes = Includes { number: false, alignment: false, font: false, border: false, fill: false, protection: false };

    pub fn letters(&self) -> String {
        [(self.number, 'n'), (self.alignment, 'a'), (self.font, 'f'), (self.border, 'b'), (self.fill, 'l'), (self.protection, 'p')].iter().filter(|x| x.0).map(|x| x.1).collect()
    }

    pub fn from_letters(s: &str) -> Includes {
        let h = |c| s.contains(c);
        Includes { number: h('n'), alignment: h('a'), font: h('f'), border: h('b'), fill: h('l'), protection: h('p') }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct CellStyle {
    pub name: Arc<str>,
    /// Excel's number for a style it comes with.
    pub builtin: Option<u8>,
    pub includes: Includes,
    pub style: Style,
}

pub const NORMAL: &str = "Normal";

/// The gallery's sections, in Excel's order, by Excel's number for each style.
pub const SECTIONS: [(&str, &[u8]); 5] = [
    ("Good, Bad and Neutral", &[0, 27, 26, 28]),
    ("Data and Model", &[22, 23, 53, 20, 24, 10, 21, 11, 8, 9]),
    ("Titles and Headings", &[16, 17, 18, 19, 15, 25]),
    (
        "Themed Cell Styles",
        &[30, 34, 38, 42, 46, 50, 31, 35, 39, 43, 47, 51, 32, 36, 40, 44, 48, 52, 29, 33, 37, 41, 45, 49],
    ),
    ("Number Format", &[3, 6, 4, 7, 5]),
];

/// Tints as Excel stores them: whole steps of 1/32767.
pub fn tint(percent: i32) -> f64 {
    ((percent as f64 / 100.0) * 32767.0).trunc() / 32767.0
}

pub fn builtin_name(id: u8) -> Option<String> {
    Some(match id {
        0 => NORMAL.into(),
        3 => "Comma".into(),
        4 => "Currency".into(),
        5 => "Percent".into(),
        6 => "Comma [0]".into(),
        7 => "Currency [0]".into(),
        8 => "Hyperlink".into(),
        9 => "Followed Hyperlink".into(),
        10 => "Note".into(),
        11 => "Warning Text".into(),
        15 => "Title".into(),
        16..=19 => format!("Heading {}", id - 15),
        20 => "Input".into(),
        21 => "Output".into(),
        22 => "Calculation".into(),
        23 => "Check Cell".into(),
        24 => "Linked Cell".into(),
        25 => "Total".into(),
        26 => "Good".into(),
        27 => "Bad".into(),
        28 => "Neutral".into(),
        29..=52 => {
            let (n, k) = ((id - 29) / 4 + 1, (id - 29) % 4);
            if k == 0 { format!("Accent{}", n) } else { format!("{}% - Accent{}", k * 20, n) }
        }
        53 => "Explanatory Text".into(),
        _ => return None,
    })
}

/// One of Excel's own styles, as it is in a workbook that hasn't changed it.
pub fn builtin(wb: &Workbook, id: u8) -> Option<CellStyle> {
    let name = builtin_name(id)?;
    let th = wb.theme_colours();
    let th = |i: usize| th.get(i).copied().unwrap_or(THEME[i]);
    let mut s = Style { cell_style: (id != 0).then(|| name.as_str().into()), ..wb.styles[0].clone() };
    let mut inc = Includes::NONE;
    let edge = |style, color| Border { style, color };
    let all = |s: &mut Style, b: Border| [s.left, s.right, s.top, s.bottom] = [b; 4];
    match id {
        0 => inc = Includes::ALL,
        3..=7 => {
            inc.number = true;
            s.num_fmt = match id {
                3 => r#"_-* #,##0.00_-;\-* #,##0.00_-;_-* "-"??_-;_-@_-"#,
                4 => r#"_-"£"* #,##0.00_-;\-"£"* #,##0.00_-;_-"£"* "-"??_-;_-@_-"#,
                5 => "0%",
                6 => r#"_-* #,##0_-;\-* #,##0_-;_-* "-"_-;_-@_-"#,
                _ => r#"_-"£"* #,##0_-;\-"£"* #,##0_-;_-"£"* "-"_-;_-@_-"#,
            }
            .into();
        }
        10 => {
            (inc.fill, inc.border) = (true, true);
            s.fill = Some(0xFFFFCC);
            all(&mut s, edge(BorderStyle::Thin, 0xB2B2B2));
        }
        20..=23 => {
            (inc.font, inc.fill, inc.border) = (true, true, true);
            let (ink, fill, line, style) = match id {
                20 => (0x3F3F76, 0xFFCC99, 0x7F7F7F, BorderStyle::Thin),
                21 => (0x3F3F3F, 0xF2F2F2, 0x3F3F3F, BorderStyle::Thin),
                22 => (0xFA7D00, 0xF2F2F2, 0x7F7F7F, BorderStyle::Thin),
                _ => (th(0), 0xA5A5A5, 0x3F3F3F, BorderStyle::Double),
            };
            s.bold = id != 20;
            s.font_color = Some(ink);
            s.fill = Some(fill);
            all(&mut s, edge(style, line));
        }
        24 => {
            (inc.font, inc.border) = (true, true);
            s.font_color = Some(0xFA7D00);
            s.bottom = edge(BorderStyle::Double, 0xFF8001);
        }
        25 => {
            (inc.font, inc.border) = (true, true);
            s.bold = true;
            s.top = edge(BorderStyle::Thin, th(4));
            s.bottom = edge(BorderStyle::Double, th(4));
        }
        26..=28 => {
            (inc.font, inc.fill) = (true, true);
            let (ink, fill) = [(0x006100, 0xC6EFCE), (0x9C0006, 0xFFC7CE), (0x9C5700, 0xFFEB9C)][id as usize - 26];
            s.font_color = Some(ink);
            s.fill = Some(fill);
        }
        29..=52 => {
            (inc.font, inc.fill) = (true, true);
            let (n, k) = ((id as usize - 29) / 4, (id - 29) % 4);
            let base = th(4 + n);
            s.fill = Some(if k == 0 { base } else { apply_tint(base, tint(100 - k as i32 * 20)) });
            s.font_color = (k == 0).then(|| th(0));
        }
        _ => {
            inc.font = true;
            match id {
                8 | 9 => {
                    s.underline = crate::workbook::Underline::Single;
                    s.font_color = Some(th(id as usize + 2));
                }
                11 => s.font_color = Some(0xFF0000),
                53 => {
                    s.italic = true;
                    s.font_color = Some(0x7F7F7F);
                }
                15 => {
                    s.font_name = wb.theme_font(true).unwrap_or_else(|| s.font_name.clone());
                    s.font_size = 180;
                    s.font_color = Some(th(3));
                }
                _ => {
                    // headings 1 to 4
                    s.bold = true;
                    s.font_color = Some(th(3));
                    s.font_size = [150, 130, 110, 110][id as usize - 16];
                    inc.border = id < 19;
                    s.bottom = match id {
                        16 => edge(BorderStyle::Thick, th(4)),
                        17 => edge(BorderStyle::Thick, apply_tint(th(4), tint(50))),
                        18 => edge(BorderStyle::Medium, apply_tint(th(4), tint(40))),
                        _ => s.bottom,
                    };
                }
            }
        }
    }
    Some(CellStyle { name: name.as_str().into(), builtin: Some(id), includes: inc, style: s })
}

/// A style by name, or by what Excel calls it.
pub fn find(wb: &Workbook, name: &str) -> Option<CellStyle> {
    if let Some(s) = wb.cell_styles.iter().find(|s| s.name.eq_ignore_ascii_case(name)) {
        return Some(s.clone());
    }
    let id = (0..=53).find(|i| builtin_name(*i).is_some_and(|n| n.eq_ignore_ascii_case(name)))?;
    by_id(wb, id)
}

fn by_id(wb: &Workbook, id: u8) -> Option<CellStyle> {
    if id != 0 {
        if let Some(s) = wb.cell_styles.iter().find(|s| s.builtin == Some(id)) {
            return Some(s.clone());
        }
    }
    builtin(wb, id)
}

/// What the gallery shows: sections and their styles. The link styles appear once they're used.
pub fn gallery(wb: &Workbook) -> Vec<(&'static str, Vec<CellStyle>)> {
    let own: Vec<CellStyle> = wb.cell_styles.iter().filter(|s| s.builtin.is_none()).cloned().collect();
    let mut out = vec![];
    if !own.is_empty() {
        out.push(("Custom", own));
    }
    for (title, ids) in SECTIONS {
        out.push((title, ids.iter().filter(|i| !matches!(i, 8 | 9) || wb.cell_styles.iter().any(|s| s.builtin == Some(**i))).filter_map(|i| by_id(wb, *i)).collect()));
    }
    out
}

fn put(from: &Style, inc: &Includes, to: &mut Style) {
    if inc.number {
        to.num_fmt = from.num_fmt.clone();
        to.fixed_date = from.fixed_date;
    }
    if inc.alignment {
        (to.h_align, to.v_align, to.wrap, to.shrink, to.indent, to.rotation) = (from.h_align, from.v_align, from.wrap, from.shrink, from.indent, from.rotation);
    }
    if inc.font {
        to.font_name = from.font_name.clone();
        (to.font_size, to.bold, to.italic, to.underline, to.strike, to.script, to.font_color) = (from.font_size, from.bold, from.italic, from.underline, from.strike, from.script, from.font_color);
    }
    if inc.border {
        [to.left, to.right, to.top, to.bottom] = [from.left, from.right, from.top, from.bottom];
    }
    if inc.fill {
        to.fill = from.fill;
    }
    if inc.protection {
        (to.locked, to.hidden) = (from.locked, from.hidden);
    }
}

impl CellStyle {
    /// Gives a cell this style. What the style doesn't include stays as it was.
    pub fn apply(&self, to: &mut Style) {
        put(&self.style, &self.includes, to);
        to.cell_style = if self.builtin == Some(0) { None } else { Some(self.name.clone()) };
    }

    /// What a plain cell looks like with it.
    pub fn look(&self, wb: &Workbook) -> Style {
        let mut s = wb.styles[0].clone();
        self.apply(&mut s);
        s
    }
}

/// Puts a changed (or new) style in the workbook. Cells that have it follow, except where they've
/// since been formatted differently. `old` is the name it had.
pub fn store(wb: &mut Workbook, old: Option<&str>, new: CellStyle) {
    let before = old.and_then(|n| find(wb, n));
    if new.builtin == Some(0) {
        let was = wb.styles[0].clone();
        let mut now = was.clone();
        new.apply(&mut now);
        // (styles that don't set a font have Normal's)
        for s in wb.cell_styles.iter_mut() {
            follow(&was, &now, &Includes::ALL, &mut s.style);
        }
        wb.restyle_all(|s| {
            // a named style's own settings aren't Normal's, even where they were the same
            follow(&was, &now, &Includes::ALL, s);
        });
        return;
    }
    let name = new.name.clone();
    if let Some(b) = &before {
        let (from, to) = (b.look(wb), new.look(wb));
        let key = b.name.clone();
        wb.restyle_all(|s| {
            if s.cell_style.as_deref() == Some(&*key) {
                follow(&from, &to, &Includes::ALL, s);
                s.cell_style = Some(name.clone());
            }
        });
        if let Some(i) = wb.cell_styles.iter().position(|s| s.name == b.name) {
            wb.cell_styles[i] = new;
            return;
        }
    }
    wb.cell_styles.push(new);
}

/// Changes `s` from `a` to `b`, leaving alone whatever isn't as it is in `a`.
fn follow(a: &Style, b: &Style, inc: &Includes, s: &mut Style) {
    macro_rules! go { ($($f:ident),*) => { $(if s.$f == a.$f { s.$f = b.$f.clone(); })* } }
    if inc.number {
        go!(num_fmt, fixed_date);
    }
    if inc.alignment {
        go!(h_align, v_align, wrap, shrink, indent, rotation);
    }
    if inc.font {
        go!(font_name, font_size, bold, italic, underline, strike, script, font_color);
    }
    if inc.border {
        go!(left, right, top, bottom);
    }
    if inc.fill {
        go!(fill);
    }
    if inc.protection {
        go!(locked, hidden);
    }
}

/// Deletes a style: its cells go back to Normal. One of Excel's own goes back to how it was.
pub fn remove(wb: &mut Workbook, name: &str) {
    let Some(st) = find(wb, name).filter(|s| s.builtin != Some(0)) else { return };
    let (from, to, key) = (st.look(wb), wb.styles[0].clone(), st.name.clone());
    wb.restyle_all(|s| {
        if s.cell_style.as_deref() == Some(&*key) {
            follow(&from, &to, &st.includes, s);
            s.cell_style = None;
        }
    });
    wb.cell_styles.retain(|s| s.name != st.name);
}

/// The named styles cells use, and those the workbook has of its own, for a file to keep.
pub fn in_file(wb: &Workbook) -> Vec<CellStyle> {
    let mut out: Vec<CellStyle> = wb.cell_styles.clone();
    let mut seen: std::collections::HashSet<Arc<str>> = out.iter().map(|s| s.name.clone()).collect();
    for n in wb.styles.iter().filter_map(|s| s.cell_style.as_ref()) {
        if seen.insert(n.clone()) {
            if let Some(s) = find(wb, n) {
                out.push(CellStyle { name: n.clone(), ..s });
            }
        }
    }
    out
}

/// Takes the styles of another workbook (Merge Styles). Those with the same name are replaced if
/// `replace`.
pub fn merge(wb: &mut Workbook, other: &Workbook, replace: bool) -> usize {
    let mut n = 0;
    for s in in_file(other) {
        let mine = wb.cell_styles.iter().any(|m| m.name.eq_ignore_ascii_case(&s.name));
        if mine && !replace {
            continue;
        }
        let old = s.name.clone();
        store(wb, find(wb, &old).map(|_| &*old), s);
        n += 1;
    }
    n
}

/// Font, fill and border colours used on a sheet.
pub fn colours_in_use(wb: &Workbook, sheet: usize) -> std::collections::HashSet<u32> {
    let sh = &wb.sheets[sheet];
    let mut used = vec![false; wb.styles.len()];
    for s in sh.cells.values().map(|c| c.style).chain(sh.col_styles.values().copied()).chain(sh.row_styles.values().copied()) {
        if let Some(u) = used.get_mut(s as usize) {
            *u = true;
        }
    }
    let mut out = std::collections::HashSet::new();
    for (s, _) in wb.styles.iter().zip(&used).filter(|x| *x.1) {
        out.extend(s.fill);
        out.extend(s.font_color);
        out.extend([s.left, s.right, s.top, s.bottom].iter().filter(|b| b.style != BorderStyle::None).map(|b| b.color));
    }
    out
}

/// The ten columns of Excel's theme palette: each colour, then its five shades, with their names.
pub fn theme_palette(wb: &Workbook) -> Vec<Vec<(u32, String)>> {
    let t = wb.theme_colours();
    [0usize, 1, 2, 3, 4, 5, 6, 7, 8, 9]
        .iter()
        .map(|i| {
            let c = t.get(*i).copied().unwrap_or(THEME[*i]);
            let role = ["Background 1", "Text 1", "Background 2", "Text 2"].get(*i).map(|s| s.to_string()).unwrap_or_else(|| format!("Accent {}", i.saturating_sub(3)));
            let base = match (i, c) {
                (0, 0xFFFFFF) => format!("White, {}", role),
                (1, 0) => format!("Black, {}", role),
                _ => role,
            };
            let (hi, lo) = [16, 8, 0].iter().map(|s| c >> s & 255).fold((0, 255), |(h, l), v| (h.max(v), l.min(v)));
            let l = (hi + lo) as f64 / 510.0;
            let steps: [i32; 5] = if l >= 1.0 {
                [-5, -15, -25, -35, -50]
            } else if l <= 0.0 {
                [50, 35, 25, 15, 5]
            } else if l < 0.2 {
                [90, 75, 50, 25, 10]
            } else if l > 0.8 {
                [-10, -25, -50, -75, -90]
            } else {
                [80, 60, 40, -25, -50]
            };
            std::iter::once((c, base.clone())).chain(steps.iter().map(|p| (apply_tint(c, tint(*p)), format!("{}, {} {}%", base, if *p < 0 { "Darker" } else { "Lighter" }, p.abs())))).collect()
        })
        .collect()
}

pub const STANDARD: [(u32, &str); 10] = [
    (0xC00000, "Dark Red"),
    (0xFF0000, "Red"),
    (0xFFC000, "Orange"),
    (0xFFFF00, "Yellow"),
    (0x92D050, "Light Green"),
    (0x00B050, "Green"),
    (0x00B0F0, "Light Blue"),
    (0x0070C0, "Blue"),
    (0x002060, "Dark Blue"),
    (0x7030A0, "Purple"),
];

/// The extended colours under More Colours: a hexagon of 127, row by row, then greys.
pub const EXTENDED: [&[u32]; 13] = [
    &[0x003366, 0x336699, 0x3366CC, 0x003399, 0x000099, 0x0000CC, 0x000066],
    &[0x006666, 0x006699, 0x0099CC, 0x0066CC, 0x0033CC, 0x0000FF, 0x3333FF, 0x333399],
    &[0x669999, 0x009999, 0x33CCCC, 0x00CCFF, 0x0099FF, 0x0066FF, 0x3366FF, 0x3333CC, 0x666699],
    &[0x339966, 0x00CC99, 0x00FFCC, 0x00FFFF, 0x33CCFF, 0x3399FF, 0x6699FF, 0x6666FF, 0x6600FF, 0x6600CC],
    &[0x339933, 0x00CC66, 0x00FF99, 0x66FFCC, 0x66FFFF, 0x66CCFF, 0x99CCFF, 0x9999FF, 0x9966FF, 0x9933FF, 0x9900FF],
    &[0x006600, 0x00CC00, 0x00FF00, 0x66FF99, 0x99FFCC, 0xCCFFFF, 0xCCCCFF, 0xCC99FF, 0xCC66FF, 0xCC33FF, 0xCC00FF, 0x9900CC],
    &[0x003300, 0x009933, 0x33CC33, 0x66FF66, 0x99FF99, 0xCCFFCC, 0xFFFFFF, 0xFFCCFF, 0xFF99FF, 0xFF66FF, 0xFF00FF, 0xCC00CC, 0x660066],
    &[0x336600, 0x009900, 0x66FF33, 0x99FF66, 0xCCFF99, 0xFFFFCC, 0xFFCCCC, 0xFF99CC, 0xFF66CC, 0xFF33CC, 0xCC0099, 0x993399],
    &[0x333300, 0x669900, 0x99FF33, 0xCCFF66, 0xFFFF99, 0xFFCC99, 0xFF9999, 0xFF6699, 0xFF3399, 0xCC3399, 0x990099],
    &[0x666633, 0x99CC00, 0xCCFF33, 0xFFFF66, 0xFFCC66, 0xFF9966, 0xFF7C80, 0xFF0066, 0xD60093, 0x993366],
    &[0x808000, 0xCCCC00, 0xFFFF00, 0xFFCC00, 0xFF9933, 0xFF6600, 0xFF5050, 0xCC0066, 0x660033],
    &[0x996633, 0xCC9900, 0xFF9900, 0xCC6600, 0xFF3300, 0xFF0000, 0xCC0000, 0x990033],
    &[0x663300, 0x996600, 0xCC3300, 0x993300, 0x990000, 0x800000, 0xA50021],
];
pub const GREYS: [u32; 13] = [0xFFFFFF, 0xF8F8F8, 0xEAEAEA, 0xDDDDDD, 0xC0C0C0, 0xB2B2B2, 0x969696, 0x808080, 0x5F5F5F, 0x4D4D4D, 0x333333, 0x1C1C1C, 0x000000];

/// A colour picked under More Colours goes to the front of the recent ones.
pub fn remember_colour(wb: &mut Workbook, c: u32) {
    wb.recent_colours.retain(|x| *x != c);
    wb.recent_colours.insert(0, c);
    wb.recent_colours.truncate(10);
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn palette_is_excels() {
        let p = theme_palette(&Workbook::new());
        let col = |i: usize| p[i].iter().map(|c| c.0).collect::<Vec<_>>();
        assert_eq!(p.iter().map(|c| c[0].0).collect::<Vec<_>>(), [0xFFFFFF, 0, 0xE8E8E8, 0x0E2841, 0x156082, 0xE97132, 0x196B24, 0x0F9ED5, 0xA02B93, 0x4EA72E]);
        assert_eq!(col(0), [0xFFFFFF, 0xF2F2F2, 0xD9D9D9, 0xBFBFBF, 0xA6A6A6, 0x808080]);
        assert_eq!(col(1), [0, 0x808080, 0x595959, 0x404040, 0x262626, 0x0D0D0D]);
        assert_eq!(p[4][1].1, "Accent 1, Lighter 80%");
        assert_eq!(EXTENDED.iter().map(|r| r.len()).sum::<usize>(), 127);
        assert_eq!(col(3), [0x0E2841, 0xDAE9F8, 0xA6C9EC, 0x4D93D9, 0x215C98, 0x153D64]);
        assert_eq!(col(4), [0x156082, 0xC0E6F5, 0x83CCEB, 0x44B3E1, 0x104861, 0x0A3041]);
        assert_eq!(col(5), [0xE97132, 0xFBE2D5, 0xF7C7AC, 0xF1A983, 0xBE5014, 0x7E350E]);
        assert_eq!(col(6), [0x196B24, 0xC1F0C8, 0x83E28E, 0x47D359, 0x12501A, 0x0C3512]);
        assert_eq!(col(7), [0x0F9ED5, 0xCAEDFB, 0x94DCF8, 0x61CBF3, 0x0B769F, 0x074F69]);
        assert_eq!(col(8), [0xA02B93, 0xF2CEEF, 0xE49EDD, 0xD86DCD, 0x78206E, 0x501549]);
        assert_eq!(col(9), [0x4EA72E, 0xDAF2D0, 0xB5E6A2, 0x8ED973, 0x3C7D22, 0x275317]);
    }

    #[test]
    fn apply_change_and_delete() {
        let mut wb = Workbook::new();
        let mut cell = wb.styles[0].clone();
        assert_eq!((cell.font_name.as_str(), cell.font_size), ("Aptos Narrow", 110));
        cell.num_fmt = "0.0".into();
        find(&wb, "good").unwrap().apply(&mut cell);
        assert_eq!((cell.fill, cell.font_color, cell.num_fmt.as_str(), cell.cell_style.as_deref()), (Some(0xC6EFCE), Some(0x006100), "0.0", Some("Good")));
        let id = wb.intern_style(cell.clone());
        cell.bold = true;
        let own = wb.intern_style(cell);
        // changed: cells follow, but keep what was set on them since
        let mut g = find(&wb, "Good").unwrap();
        g.style.fill = Some(0x123456);
        g.style.italic = true;
        store(&mut wb, Some("Good"), g);
        assert_eq!((wb.style(id).fill, wb.style(id).italic, wb.style(id).bold), (Some(0x123456), true, false));
        assert_eq!((wb.style(own).fill, wb.style(own).bold), (Some(0x123456), true));
        assert_eq!(find(&wb, "Good").unwrap().style.fill, Some(0x123456));
        remove(&mut wb, "Good");
        assert_eq!((wb.style(id).fill, wb.style(id).num_fmt.as_str(), wb.style(id).cell_style.as_deref()), (None, "0.0", None));
        assert!(wb.style(own).bold);
        assert_eq!(find(&wb, "Good").unwrap().style.fill, Some(0xC6EFCE));
        // Normal: everything that didn't have its own font follows
        let mut n = find(&wb, "Normal").unwrap();
        n.style.font_name = "Arial".into();
        store(&mut wb, Some("Normal"), n);
        assert_eq!((wb.style(0).font_name.as_str(), wb.style(own).font_name.as_str()), ("Arial", "Arial"));
        assert_eq!(find(&wb, "Bad").unwrap().style.font_name, "Arial");
        // Normal takes everything away
        let mut x = wb.style(own).clone();
        find(&wb, "Normal").unwrap().apply(&mut x);
        assert_eq!(&x, wb.style(0));
    }
}
