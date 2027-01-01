//! Reads OpenDocument spreadsheets in one pass: values, formulas and all the formatting
//! Tabula knows (styles, number formats, sizes, conditional formats, filters, page setup).

use super::odf_to_excel_formula;
use super::ods::BORDER_FORMS;
use super::xlsx_styles::{Node, parse_xml};
use crate::address::Range;
use crate::value::{Value, XlError};
use crate::workbook::*;
use quick_xml::events::{BytesStart, Event};
use rayon::prelude::*;
use std::collections::{HashMap, HashSet};
use std::io::Read;
use std::path::Path;

const MAX_ROWS: u32 = 1_048_576;
const MAX_COLS: u32 = 16_384;
/// Blank formatted cells beyond this many aren't stored one by one.
const MAX_BLANKS: u64 = 1_000_000;

/// A length such as "0.889in", "2.258cm" or "12pt", in pixels (96 to the inch).
pub(super) fn px(s: &str) -> Option<f32> {
    let s = s.trim();
    let n = s.find(|c: char| c.is_ascii_alphabetic() || c == '%').unwrap_or(s.len());
    let v: f32 = s[..n].trim().parse().ok()?;
    Some(match &s[n..] {
        "in" | "inch" => v * 96.0,
        "cm" => v * 96.0 / 2.54,
        "mm" => v * 96.0 / 25.4,
        "pt" => v * 96.0 / 72.0,
        "pc" => v * 16.0,
        _ => v,
    })
}

fn colour(s: &str) -> Option<u32> {
    super::argb_to_rgb(s.trim())
}

/// "$Sheet1.A1:$Sheet1.B5" as the sheet's name and the range.
pub(super) fn odf_range(s: &str) -> Option<(String, Range)> {
    let x = odf_to_excel_formula(&format!("[{}]", s.trim()));
    let (sheet, a) = x.rsplit_once('!').unwrap_or(("", &x));
    let sheet = sheet.strip_prefix('\'').and_then(|q| q.strip_suffix('\'')).unwrap_or(sheet).replace("''", "'");
    Some((sheet, crate::address::parse_range(&a.replace('$', ""))?))
}

/// Several ranges in one attribute, separated by spaces (sheet names in quotes may hold some).
pub(super) fn odf_ranges(s: &str) -> Vec<(String, Range)> {
    let mut out = vec![];
    let mut cur = String::new();
    let mut q = false;
    for c in s.chars().chain([' ']) {
        if c == '\'' {
            q = !q;
        }
        if c == ' ' && !q {
            out.extend(odf_range(&cur));
            cur.clear();
        } else {
            cur.push(c);
        }
    }
    out
}

fn border(s: &str) -> Border {
    let mut w = 1.0;
    let mut kind = "";
    let mut color = 0;
    for p in s.split_whitespace() {
        if let Some(c) = p.strip_prefix('#') {
            color = colour(c).unwrap_or(0);
        } else if let Some(v) = px(p) {
            w = v * 0.75;
        } else {
            kind = match p {
                "thin" => {
                    w = 0.75;
                    kind
                }
                "medium" => {
                    w = 1.75;
                    kind
                }
                "thick" => {
                    w = 2.5;
                    kind
                }
                p => p,
            };
        }
    }
    use BorderStyle::*;
    let heavy = w > 1.2;
    let style = match kind {
        "" | "none" | "hidden" => None,
        "double" | "double-thin" => Double,
        "dotted" => Dotted,
        "dashed" => if heavy { MediumDashed } else { Dashed },
        // (LibreOffice's form for Excel's slanted dash and dot)
        "fine-dashed" => if heavy { SlantDashDot } else { Dashed },
        "dash-dot" => if heavy { MediumDashDot } else { DashDot },
        "dash-dot-dot" => if heavy { MediumDashDotDot } else { DashDotDot },
        _ if w < 0.3 => Hair,
        _ if w > 2.2 => Thick,
        _ if heavy => Medium,
        _ => Thin,
    };
    if style == None { Border::default() } else { Border { style, color } }
}

/// The styles of a document: common ones (styles.xml) and those made for its cells.
struct OdfStyles {
    /// table-cell styles by name
    cells: HashMap<String, Node>,
    /// which of them are common ones: a cell style's name, by the name used for it in the file
    common: HashMap<String, std::sync::Arc<str>>,
    /// other families' styles by "family/name"
    other: HashMap<String, Node>,
    data: HashMap<String, Node>,
    fonts: HashMap<String, String>,
    base: Style,
    masters: HashMap<String, Node>,
    layouts: HashMap<String, Node>,
    /// Points for each step of Excel's indents, which differs by the program that saved the file.
    step: f32,
}

impl OdfStyles {
    fn new(styles: Option<Node>, content: Option<Node>, step: f32) -> OdfStyles {
        let mut s = OdfStyles { cells: HashMap::new(), common: HashMap::new(), other: HashMap::new(), data: HashMap::new(), fonts: HashMap::new(), base: Style::default(), masters: HashMap::new(), layouts: HashMap::new(), step };
        let mut default = None;
        for doc in [styles, content].into_iter().flatten() {
            let mut faces = vec![];
            doc.find_all("font-face", &mut faces);
            for f in faces {
                if let (Some(n), Some(v)) = (f.get("name"), f.get("font-family")) {
                    s.fonts.insert(n.into(), v.split(',').next().unwrap_or(v).trim_matches(['\'', '"', ' ']).into());
                }
            }
            for group in ["styles", "automatic-styles", "master-styles"] {
                let mut g = vec![];
                doc.find_all(group, &mut g);
                for k in g.iter().flat_map(|g| &g.kids) {
                    let name = k.get("name").unwrap_or("").to_string();
                    match k.name.as_str() {
                        "style" if k.get("family") == Some("table-cell") => {
                            if let Some(d) = k.get("display-name").filter(|d| *d != name) {
                                s.cells.entry(d.to_string()).or_insert_with(|| k.clone());
                            }
                            if group == "styles" {
                                s.common.insert(name.clone(), k.get("display-name").unwrap_or(&name).into());
                            } else {
                                s.common.remove(&name);
                            }
                            s.cells.insert(name, k.clone());
                        }
                        "style" => {
                            s.other.insert(format!("{}/{}", k.get("family").unwrap_or(""), name), k.clone());
                        }
                        "default-style" if k.get("family") == Some("table-cell") => default = Some(k.clone()),
                        "master-page" => {
                            s.masters.insert(name, k.clone());
                        }
                        "page-layout" => {
                            s.layouts.insert(name, k.clone());
                        }
                        n if n.ends_with("-style") => {
                            s.data.insert(name, k.clone());
                        }
                        _ => {}
                    }
                }
            }
        }
        if let Some(d) = default {
            let mut st = Style::default();
            s.apply(&d, &mut st);
            s.base = st;
        }
        s
    }

    /// A style with those it's based on, the furthest first.
    fn chain(&self, name: &str) -> Vec<&Node> {
        let mut out = vec![];
        let mut cur = Some(name);
        while let Some(n) = cur.and_then(|n| self.cells.get(n)) {
            if out.len() > 20 {
                break;
            }
            out.push(n);
            cur = n.get("parent-style-name");
        }
        out.reverse();
        out
    }

    fn resolve(&self, name: &str) -> Style {
        let mut st = self.base.clone();
        for n in self.chain(name) {
            self.apply(n, &mut st);
        }
        st
    }

    /// The cell style behind a style: the nearest common one it's based on.
    fn cell_style(&self, name: &str) -> Option<crate::cell_styles::CellStyle> {
        use crate::cell_styles::{CellStyle, Includes, builtin_name};
        let node = self.chain(name).into_iter().rev().find(|n| n.get("name").is_some_and(|n| self.common.contains_key(n)))?;
        let id = node.get("name")?;
        if id == "Default" {
            return None;
        }
        let name = self.common[id].clone();
        let (base, mut style) = (self.resolve("Default"), self.resolve(id));
        let includes = node.get("includes").map(Includes::from_letters).unwrap_or(Includes {
            number: style.num_fmt != base.num_fmt,
            alignment: (style.h_align, style.v_align, style.wrap, style.shrink, style.indent, style.rotation) != (base.h_align, base.v_align, base.wrap, base.shrink, base.indent, base.rotation),
            font: (&style.font_name, style.font_size, style.bold, style.italic, style.underline, style.strike, style.font_color) != (&base.font_name, base.font_size, base.bold, base.italic, base.underline, base.strike, base.font_color),
            border: [style.left, style.right, style.top, style.bottom] != [base.left, base.right, base.top, base.bottom],
            fill: style.fill != base.fill,
            protection: (style.locked, style.hidden) != (base.locked, base.hidden),
        });
        let builtin = node.num("builtin").or_else(|| (1..=53).find(|i| builtin_name(*i).is_some_and(|n| *n == *name)));
        style.cell_style = Some(name.clone());
        Some(CellStyle { name, builtin, includes, style })
    }

    fn number_format(&self, name: &str, st: &mut Style) {
        let Some(d) = self.data.get(name) else { return };
        let code = super::odf_format::code(d, &self.data);
        // a date that follows the computer's region
        let follows = d.name == "date-style" && d.on("automatic-order", false);
        let numeric = ["day", "month", "year"].iter().all(|k| d.kid(k).is_some_and(|k| !k.on("textual", false))) && d.kid("hours").is_none() && d.kid("year").is_some_and(|y| y.get("style") == Some("long"));
        if follows && numeric && d.get("country").is_none() {
            st.num_fmt = super::xlsx::short_date().into();
            st.fixed_date = false;
        } else {
            st.fixed_date = !follows && code == super::xlsx::short_date();
            st.num_fmt = code;
        }
    }

    fn font(&self, t: &Node) -> Option<String> {
        let clean = |f: &str| f.split(',').next().unwrap_or(f).trim_matches(['\'', '"', ' ']).to_string();
        t.get("font-name").map(|n| self.fonts.get(n).cloned().unwrap_or_else(|| clean(n))).or_else(|| t.get("font-family").map(clean)).filter(|f| !f.is_empty())
    }

    fn apply(&self, n: &Node, st: &mut Style) {
        if let Some(d) = n.get("data-style-name") {
            self.number_format(d, st);
        }
        if let Some(c) = n.kid("table-cell-properties") {
            if let Some(b) = c.get("background-color") {
                st.fill = colour(b);
            }
            if let Some(b) = c.get("border") {
                let b = border(b);
                (st.left, st.right, st.top, st.bottom) = (b, b, b, b);
            }
            for (side, b) in [("border-left", &mut st.left), ("border-right", &mut st.right), ("border-top", &mut st.top), ("border-bottom", &mut st.bottom)] {
                if let Some(v) = c.get(side) {
                    *b = border(v);
                }
            }
            if let Some(w) = c.get("wrap-option") {
                st.wrap = w == "wrap";
            }
            if c.get("shrink-to-fit").is_some() {
                st.shrink = c.on("shrink-to-fit", false);
            }
            match c.get("vertical-align") {
                Some("top") => st.v_align = VAlign::Top,
                Some("middle") => st.v_align = VAlign::Center,
                Some(_) => st.v_align = VAlign::Bottom,
                None => {}
            }
            if let Some(a) = c.get("rotation-angle").and_then(|a| a.trim_end_matches(|c: char| c.is_ascii_alphabetic()).parse::<f32>().ok()) {
                let a = (a.round() as i32).rem_euclid(360);
                st.rotation = match a {
                    0..=90 => a,
                    91..=180 => a - 180,
                    181..=269 => a - 180,
                    _ => a - 360,
                } as i16;
            }
            match c.get("direction") {
                Some("ttb") => st.rotation = 270,
                Some(_) if st.rotation == 270 => st.rotation = 0,
                _ => {}
            }
            if let Some(p) = c.get("cell-protect") {
                st.hidden = p.contains("hidden");
                st.locked = p.contains("protected");
            }
            match (c.get("text-align-source"), c.get("repeat-content")) {
                (_, Some("true")) => st.h_align = HAlign::Fill,
                (Some("value-type"), _) => st.h_align = HAlign::General,
                _ => {}
            }
        }
        let general = n.kid("table-cell-properties").is_some_and(|c| c.get("text-align-source") == Some("value-type"));
        if let Some(p) = n.kid("paragraph-properties") {
            if let Some(a) = p.get("text-align").filter(|_| !general && st.h_align != HAlign::Fill) {
                st.h_align = match a {
                    "start" | "left" => HAlign::Left,
                    "center" if p.on("center-across", false) => HAlign::CenterAcross,
                    "center" => HAlign::Center,
                    "end" | "right" => HAlign::Right,
                    "justify" => HAlign::Justify,
                    _ => HAlign::General,
                };
            }
            if let Some(m) = p.get("margin-left").and_then(px) {
                st.indent = (m * 0.75 / self.step).round().clamp(0.0, 250.0) as u8;
            }
        }
        if let Some(t) = n.kid("text-properties") {
            if let Some(f) = self.font(t) {
                st.font_name = f;
            }
            if let Some(z) = t.get("font-size") {
                if let Some(p) = z.strip_suffix('%').and_then(|p| p.parse::<f32>().ok()) {
                    st.font_size = (st.font_size as f32 * p / 100.0).round() as u16;
                } else if let Some(v) = px(z) {
                    st.font_size = (v * 7.5).round().clamp(10.0, 4090.0) as u16;
                }
            }
            if let Some(w) = t.get("font-weight") {
                st.bold = w == "bold" || w.parse::<u32>().is_ok_and(|w| w >= 600);
            }
            if let Some(i) = t.get("font-style") {
                st.italic = i != "normal";
            }
            if let Some(u) = t.get("text-underline-style") {
                let double = t.get("text-underline-type") == Some("double");
                let acc = t.on("accounting", false);
                st.underline = match (u, double, acc) {
                    ("none", ..) => Underline::None,
                    (_, false, false) => Underline::Single,
                    (_, true, false) => Underline::Double,
                    (_, false, true) => Underline::SingleAccounting,
                    _ => Underline::DoubleAccounting,
                };
            }
            if let Some(s) = t.get("text-line-through-style").or(t.get("text-line-through-type")) {
                st.strike = s != "none";
            }
            if let Some(p) = t.get("text-position") {
                let first = p.split_whitespace().next().unwrap_or("");
                st.script = match first {
                    "super" => 1,
                    "sub" => 2,
                    p => match p.trim_end_matches('%').parse::<f32>().unwrap_or(0.0) {
                        v if v > 0.0 => 1,
                        v if v < 0.0 => 2,
                        _ => 0,
                    },
                };
            }
            if t.on("use-window-font-color", false) {
                st.font_color = None;
            } else if let Some(c) = t.get("color") {
                st.font_color = colour(c);
            }
        }
    }

    /// What a style changes, for conditional formats: only what's spelt out counts.
    fn cond_format(&self, name: &str) -> CfFormat {
        let mut st = Style::default();
        let mut f = CfFormat::default();
        for n in self.chain(name) {
            if n.get("name") == Some("Default") {
                continue;
            }
            self.apply(n, &mut st);
            if n.get("data-style-name").is_some() {
                f.num_fmt = Some(st.num_fmt.clone());
            }
        }
        f.fill = st.fill;
        f.font_color = st.font_color;
        f.bold = st.bold;
        f.italic = st.italic;
        f.strike = st.strike;
        f.underline = st.underline;
        f.borders = [st.left, st.right, st.top, st.bottom];
        f
    }
}

/// A comparison value of a rule: a number, a text, or a formula kept with its =.
fn operand(s: &str) -> String {
    let s = s.trim();
    if s.parse::<f64>().is_ok() {
        return s.to_string();
    }
    let f = odf_to_excel_formula(s);
    if f.len() >= 2 && f.starts_with('"') && f.ends_with('"') && !f[1..f.len() - 1].replace("\"\"", "").contains('"') {
        return f[1..f.len() - 1].replace("\"\"", "\"");
    }
    format!("={}", f)
}

/// The parts of "a, b" outside quotes and brackets.
pub(super) fn args(s: &str, between: char) -> Vec<String> {
    let mut out = vec![String::new()];
    let (mut q, mut sq, mut depth) = (false, false, 0);
    for c in s.chars() {
        match c {
            '"' if !sq => q = !q,
            '\'' if !q => sq = !sq,
            '(' | '[' | '{' if !q && !sq => depth += 1,
            ')' | ']' | '}' if !q && !sq => depth -= 1,
            c if c == between && !q && !sq && depth == 0 => {
                out.push(String::new());
                continue;
            }
            _ => {}
        }
        out.last_mut().unwrap().push(c);
    }
    out
}

/// A condition as OpenDocument (or LibreOffice's extension of it) writes it.
fn condition(s: &str) -> Option<CfRule> {
    let s = s.trim();
    let s = s.find("cell-content").filter(|i| *i < 12).map(|i| &s[i..]).unwrap_or(s);
    let s = s.strip_prefix("cell-content()").unwrap_or(s).trim();
    let s = s.strip_prefix("cell-content-is-").unwrap_or(s);
    let s = s.strip_prefix("of:").unwrap_or(s);
    for (sym, op) in [("!=", "<>"), ("<>", "<>"), (">=", ">="), ("<=", "<="), (">", ">"), ("<", "<"), ("=", "=")] {
        if let Some(v) = s.strip_prefix(sym) {
            return Some(CfRule::CellIs { op: op.into(), v1: operand(v), v2: String::new() });
        }
    }
    let (name, inner) = match s.find('(') {
        Some(i) => (&s[..i], s[i + 1..].trim_end().strip_suffix(')').unwrap_or(&s[i + 1..])),
        None => (s, ""),
    };
    let num = || inner.trim().parse::<u32>().unwrap_or(10);
    Some(match name {
        "between" | "not-between" => {
            let a = args(inner, ',');
            CfRule::CellIs { op: if name == "between" { "between" } else { "not between" }.into(), v1: operand(a.first()?), v2: operand(a.get(1)?) }
        }
        "duplicate" => CfRule::Duplicate,
        "unique" => CfRule::Unique,
        "top-elements" => CfRule::Top { n: num(), percent: false, bottom: false },
        "bottom-elements" => CfRule::Top { n: num(), percent: false, bottom: true },
        "top-percent" => CfRule::Top { n: num(), percent: true, bottom: false },
        "bottom-percent" => CfRule::Top { n: num(), percent: true, bottom: true },
        "above-average" | "above-equal-average" => CfRule::Average { above: true, equal: name.contains("equal"), std: 0 },
        "below-average" | "below-equal-average" => CfRule::Average { above: false, equal: name.contains("equal"), std: 0 },
        "is-error" | "error" => CfRule::Errors,
        "is-no-error" | "no-error" => CfRule::NoErrors,
        "not-contains-text" => CfRule::TextNotContains(operand(inner)),
        "begins-with" => CfRule::BeginsWith(operand(inner)),
        "ends-with" => CfRule::EndsWith(operand(inner)),
        "contains-text" => CfRule::TextContains(operand(inner)),
        "formula-is" | "is-true-formula" => {
            let f = odf_to_excel_formula(inner);
            let u = f.replace(' ', "").to_uppercase();
            if u.starts_with("LEN(TRIM(") && u.ends_with("))=0") {
                CfRule::Blanks
            } else if u.starts_with("LEN(TRIM(") && u.ends_with("))>0") {
                CfRule::NoBlanks
            } else {
                CfRule::Formula(format!("={}", f))
            }
        }
        _ => return None,
    })
}

fn stops(n: &Node, el: &str) -> Vec<CfStop> {
    n.all(el)
        .map(|e| {
            let kind = match e.get("type").unwrap_or("number") {
                "minimum" => CfKind::Min,
                "maximum" => CfKind::Max,
                "auto-minimum" | "auto-maximum" => CfKind::Auto,
                "percent" => CfKind::Percent,
                "percentile" => CfKind::Percentile,
                "formula" => CfKind::Formula,
                _ => CfKind::Number,
            };
            let v = e.get("value").unwrap_or("");
            let value = match kind {
                CfKind::Min | CfKind::Max | CfKind::Auto => String::new(),
                CfKind::Formula => odf_to_excel_formula(v),
                _ => v.to_string(),
            };
            CfStop { kind, value, color: e.get("color").and_then(colour).unwrap_or(0), at_least: e.on("at-least", true) }
        })
        .collect()
}

fn cond_formats(n: &Node, styles: &OdfStyles) -> Vec<CondFormat> {
    let mut out: Vec<(i64, CondFormat)> = vec![];
    for cf in n.all("conditional-format") {
        let ranges = odf_ranges(cf.get("target-range-address").unwrap_or(""));
        for k in &cf.kids {
            let mut base = None;
            let mut format = CfFormat::default();
            let rule = match k.name.as_str() {
                "condition" => {
                    base = k.get("base-cell-address").and_then(odf_range).map(|x| x.1);
                    format = styles.cond_format(k.get("apply-style-name").unwrap_or(""));
                    match k.get("average").map(|a| a.split(' ').collect::<Vec<_>>()) {
                        Some(a) if a.len() == 3 => Some(CfRule::Average { above: a[0] == "above", equal: a[1] == "1", std: a[2].parse().unwrap_or(1) }),
                        _ => condition(k.get("value").unwrap_or("")),
                    }
                }
                "date-is" => {
                    format = styles.cond_format(k.get("style").unwrap_or(""));
                    let p = k.get("date").unwrap_or("").replace('-', "").to_lowercase();
                    crate::condfmt::PERIODS.iter().find(|x| x.0.to_lowercase() == p).map(|x| CfRule::Date(x.0.into()))
                }
                "color-scale" => {
                    crate::condfmt::scale_rule(stops(k, "color-scale-entry"))
                }
                "data-bar" => {
                    let c = |a: &str| k.get(a).and_then(colour);
                    let color = c("positive-color").unwrap_or(0x638EC6);
                    let ends = stops(k, "formatting-entry");
                    let auto = DataBar::new(color);
                    Some(CfRule::DataBar(Box::new(DataBar {
                        gradient: k.on("gradient", true),
                        border: c("border"),
                        neg_color: c("negative-color").or(Some(0xFF0000)).filter(|_| !k.on("negative-same", false)),
                        neg_border: c("negative-border"),
                        show_value: k.on("show-value", true),
                        min: ends.first().cloned().unwrap_or(auto.min.clone()),
                        max: ends.get(1).cloned().unwrap_or(auto.max.clone()),
                        direction: k.num("direction").unwrap_or(0),
                        axis: match k.get("axis-position") {
                            Some("middle") => 1,
                            Some("none") => 2,
                            _ => 0,
                        },
                        axis_color: c("axis-color").unwrap_or(0),
                        ..auto
                    })))
                }
                "icon-set" => {
                    let show = k.all("formatting-entry").all(|e| e.on("show-value", true)) && k.on("show-value", true);
                    let icons = k.get("icons").map(|v| v.split(' ').map(|x| x.split_once('/').map(|(s, i)| (s.to_string(), i.parse().unwrap_or(0)))).collect());
                    Some(CfRule::IconSet { set: k.get("icon-set-type").unwrap_or("3TrafficLights1").into(), stops: stops(k, "formatting-entry"), reverse: k.on("reverse", false), show_value: show, icons })
                }
                _ => None,
            };
            let Some(rule) = rule else { continue };
            let group = if ranges.len() > 1 { new_cf_group() } else { 0 };
            for (_, r) in &ranges {
                let b = base.unwrap_or(ranges[0].1);
                let rule = super::xlsx_styles::shift_rule(&rule, r.r1 as i64 - b.r1 as i64, r.c1 as i64 - b.c1 as i64);
                out.push((k.num("priority").unwrap_or(i64::MAX), CondFormat { range: *r, group, rule, format: format.clone(), stop_if_true: k.on("stop-if-true", false) }));
            }
        }
    }
    out.sort_by_key(|x| x.0);
    out.into_iter().map(|x| x.1).collect()
}

/// The style of each kind, ready for use in the workbook.
struct Ids<'a> {
    st: &'a OdfStyles,
    by_name: HashMap<String, u32>,
    for_value: HashMap<(u32, &'static str), u32>,
    plain: Option<u32>,
}

impl Ids<'_> {
    fn id(&mut self, wb: &mut Workbook, name: &str) -> u32 {
        if let Some(i) = self.by_name.get(name) {
            return *i;
        }
        let i = if self.st.cells.contains_key(name) { 
            let mut s = self.st.resolve(name);
            if let Some(c) = self.st.cell_style(name) {
                s.cell_style = Some(c.name.clone());
                if !wb.cell_styles.iter().any(|x| x.name == c.name) {
                    wb.cell_styles.push(c);
                }
            }
            wb.intern_style(s)
        } else {
            0
        };
        self.by_name.insert(name.to_string(), i);
        i
    }
    fn plain(&mut self, wb: &mut Workbook) -> u32 {
        *self.plain.get_or_insert_with(|| wb.plain_style())
    }
    /// A date in a cell with no number format shows as a date all the same.
    fn for_value(&mut self, wb: &mut Workbook, id: u32, fmt: &'static str) -> u32 {
        if !wb.style(id).num_fmt.eq_ignore_ascii_case("general") {
            return id;
        }
        *self.for_value.entry((id, fmt)).or_insert_with(|| {
            let mut s = wb.style(id).clone();
            s.num_fmt = fmt.into();
            wb.intern_style(s)
        })
    }
}

#[derive(Default)]
struct RowCell {
    col: u32,
    rep: u32,
    style: Option<u32>,
    value: Value,
    formula: Option<String>,
    fmt: Option<&'static str>,
    note: Option<Comment>,
    span: (u32, u32),
    matrix: (u32, u32),
    /// a style with its own conditions, as files from Excel have
    cond: Option<String>,
    /// its validation rule
    check: Option<String>,
    /// where its text links to, and the link's title
    link: Option<(String, String)>,
    /// documents in it, such as charts
    objects: Vec<super::ods_charts::Placed>,
}

/// The text of the paragraphs in some XML, with its spaces and tabs in place.
pub(super) fn para_text(xml: &str) -> String {
    let mut r = quick_xml::Reader::from_str(xml);
    let (mut lines, mut depth) = (vec![], 0);
    let mut line = String::new();
    while let Ok(ev) = r.read_event() {
        let empty = matches!(ev, Event::Empty(_));
        match ev {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                b"p" | b"h" if empty => lines.push(String::new()),
                b"p" | b"h" => depth += 1,
                b"s" => line.push_str(&" ".repeat(attrs(&e).iter().find(|a| a.0.ends_with(":c")).and_then(|a| a.1.parse().ok()).unwrap_or(1usize).min(1000))),
                b"tab" => line.push('\t'),
                b"line-break" => line.push('\n'),
                _ => {}
            },
            Event::End(e) if matches!(e.local_name().as_ref(), b"p" | b"h") => {
                depth -= 1;
                lines.push(std::mem::take(&mut line));
            }
            Event::Text(t) if depth > 0 => line.push_str(&t.unescape().unwrap_or_default()),
            Event::Eof => break,
            _ => {}
        }
    }
    lines.join("\n")
}

fn attrs(e: &BytesStart) -> Vec<(String, String)> {
    e.attributes().with_checks(false).flatten().map(|a| (String::from_utf8_lossy(a.key.as_ref()).into_owned(), a.unescape_value().map(|v| v.into_owned()).unwrap_or_default())).collect()
}

/// "PT12H30M15.5S" in days.
fn duration(s: &str) -> Option<f64> {
    let neg = s.starts_with('-');
    let s = s.trim_start_matches('-').strip_prefix('P')?;
    let (mut t, mut num, mut time) = (0.0, String::new(), false);
    for c in s.chars() {
        match c {
            'T' => time = true,
            '0'..='9' | '.' => num.push(c),
            ',' => num.push('.'),
            u => {
                let v: f64 = std::mem::take(&mut num).parse().ok()?;
                t += v * match (u, time) {
                    ('D', _) => 86400.0,
                    ('H', _) => 3600.0,
                    ('M', true) => 60.0,
                    ('S', _) => 1.0,
                    _ => return None,
                };
            }
        }
    }
    Some(if neg { -t } else { t } / 86400.0)
}

fn iso_date(s: &str) -> Option<f64> {
    let (d, t) = s.split_once('T').unwrap_or((s, ""));
    let days = crate::numfmt::naive_to_serial(chrono::NaiveDate::parse_from_str(d, "%Y-%m-%d").ok()?);
    let mut secs = 0.0;
    for (i, p) in t.trim_end_matches('Z').split(':').enumerate().filter(|x| !x.1.is_empty()) {
        secs += p.parse::<f64>().ok()? * [3600.0, 60.0, 1.0].get(i)?;
    }
    Some(days + secs / 86400.0)
}

struct Reader<'a> {
    xml: &'a str,
    r: quick_xml::Reader<&'a [u8]>,
    lost: Vec<&'static str>,
    /// (pivots Tabula keeps itself don't count as lost)
    own_pivots: bool,
    /// data validation rules, which come before the sheets
    checks: Vec<super::rules::OdfRule>,
    /// documents on the sheet being read, such as charts
    objects: Vec<super::ods_charts::Placed>,
}

impl<'a> Reader<'a> {
    fn lose(&mut self, what: &'static str) {
        if !self.lost.contains(&what) {
            self.lost.push(what);
        }
    }

    /// Defined names, other than those programs keep for print areas and filters.
    fn names(&mut self, e: &BytesStart) -> Vec<crate::names::DefinedName> {
        let Some(n) = self.inside(e).and_then(|x| parse_xml(x.as_bytes())) else { return vec![] };
        let mut out = vec![];
        for k in &n.kids {
            let name = k.get("name").unwrap_or("");
            if name.is_empty() || matches!(name, "_xlnm.Print_Area" | "_xlnm._FilterDatabase") {
                continue;
            }
            let f = match (k.get("cell-range-address"), k.get("expression")) {
                (Some(a), _) => odf_to_excel_formula(&format!("[{}]", a)),
                (_, Some(x)) => odf_to_excel_formula(x),
                _ => continue,
            };
            // relative references are seen from the base cell; A1's view is the one kept
            let base = k.get("base-cell-address").and_then(odf_range).map(|b| (b.1.r1 as i64, b.1.c1 as i64)).unwrap_or((0, 0));
            let mut d = crate::names::DefinedName::new(name, &crate::names::rebase(&f, -base.0, -base.1));
            d.hidden = k.on("hidden", false);
            d.comment = k.get("comment").unwrap_or("").to_string();
            out.push(d);
        }
        out
    }

    /// The XML inside the element just started, leaving the reader after its end.
    fn inside(&mut self, e: &BytesStart) -> Option<&'a str> {
        let s = self.r.read_to_end(e.name()).ok()?;
        self.xml.get(s.start as usize..s.end as usize)
    }

    fn note(&mut self, e: &BytesStart) -> Option<Comment> {
        let visible = attrs(e).iter().any(|(k, v)| k.ends_with(":display") && v == "true");
        let xml = self.inside(e)?;
        let n = parse_xml(xml.as_bytes())?;
        Some(Comment { author: n.kid("creator").map(|c| c.text.clone()).unwrap_or_default(), text: para_text(xml), visible })
    }

    /// The document a frame holds. (Pictures aren't kept.)
    fn object(&mut self, e: &BytesStart) -> Option<super::ods_charts::Placed> {
        // (its size is among its own attributes)
        let own: String = e.attributes().with_checks(false).flatten().map(|a| format!(" {}=\"{}\"", String::from_utf8_lossy(a.key.as_ref()), String::from_utf8_lossy(&a.value))).collect();
        let x = self.inside(e)?;
        let p = parse_xml(format!("<draw:frame{}>{}</draw:frame>", own, x).as_bytes()).and_then(|n| super::ods_charts::placed(n.kid("frame").unwrap_or(&n)));
        if p.is_none() {
            self.lose("pictures or shapes");
        }
        p
    }

    /// A cell and what's in it.
    fn cell(&mut self, e: &BytesStart, empty: bool, col: u32, ids: &mut Ids, wb: &mut Workbook) -> Option<RowCell> {
        let mut c = RowCell { col, rep: 1, ..Default::default() };
        let (mut ty, mut val, mut is_err, mut sval) = (String::new(), String::new(), false, None);
        for (k, v) in attrs(e) {
            let (pre, key) = k.split_once(':').unwrap_or(("", &k));
            match key {
                "number-columns-repeated" => c.rep = v.parse().unwrap_or(1),
                "style-name" => {
                    c.style = Some(ids.id(wb, &v));
                    if ids.st.cells.get(&v).is_some_and(|n| n.kid("map").is_some()) {
                        c.cond = Some(v);
                    }
                }
                "number-columns-spanned" => c.span.1 = v.parse().unwrap_or(1),
                "number-rows-spanned" => c.span.0 = v.parse().unwrap_or(1),
                "number-matrix-columns-spanned" => c.matrix.1 = v.parse().unwrap_or(1),
                "number-matrix-rows-spanned" => c.matrix.0 = v.parse().unwrap_or(1),
                "formula" => c.formula = Some(odf_to_excel_formula(&v)).filter(|f| !f.is_empty()),
                "value-type" if pre == "calcext" => is_err = v == "error",
                "value-type" => ty = v,
                "value" | "date-value" | "time-value" | "boolean-value" => val = v,
                "string-value" => sval = Some(v),
                "content-validation-name" => c.check = Some(v),
                _ => {}
            }
        }
        c.rep = c.rep.clamp(1, MAX_COLS.saturating_sub(col).max(1));
        let mut text = String::new();
        let mut paras = 0;
        // the style of the text itself, and how much of it that covers
        let (mut span, mut spanned, mut in_span, mut mixed) = (None::<String>, 0, false, false);
        if !empty {
            let mut depth = 0;
            loop {
                match self.r.read_event().ok()? {
                    Event::Start(k) => match k.local_name().as_ref() {
                        b"p" | b"h" if depth == 0 => {
                            if paras > 0 {
                                text.push('\n');
                            }
                            paras += 1;
                            depth = 1;
                        }
                        b"annotation" => c.note = self.note(&k),
                        b"a" => {
                            let a = attrs(&k);
                            let get = |n: &str| a.iter().find(|x| x.0 == n).map(|x| x.1.clone()).unwrap_or_default();
                            let l = (get("xlink:href"), get("office:title"));
                            // (a link on part of a cell's text goes for all of it)
                            match &c.link {
                                Some(o) if *o != l => self.lose("several links in one cell"),
                                _ => c.link = Some(l),
                            }
                            depth += 1;
                        }
                        b"span" => {
                            let n = attrs(&k).into_iter().find(|a| a.0.ends_with(":style-name")).map(|a| a.1);
                            mixed |= span.is_some() && span != n;
                            span = n;
                            in_span = true;
                            depth += 1;
                        }
                        b"s" | b"tab" | b"line-break" => {
                            self.special(&k, &mut text);
                            self.r.read_to_end(k.name()).ok()?;
                        }
                        b"frame" => {
                            let o = self.object(&k);
                            c.objects.extend(o);
                        }
                        b"custom-shape" | b"g" | b"rect" | b"line" | b"ellipse" | b"path" | b"polyline" | b"polygon" | b"control" | b"connector" | b"caption" => {
                            self.lose("pictures or shapes");
                            self.r.read_to_end(k.name()).ok()?;
                        }
                        _ if depth > 0 => depth += 1,
                        _ => {
                            self.r.read_to_end(k.name()).ok()?;
                        }
                    },
                    Event::Empty(k) => match k.local_name().as_ref() {
                        b"p" => {
                            if paras > 0 {
                                text.push('\n');
                            }
                            paras += 1;
                        }
                        _ => self.special(&k, &mut text),
                    },
                    Event::Text(t) if depth > 0 => {
                        let t = t.unescape().ok()?;
                        if in_span {
                            spanned += t.len();
                        }
                        text.push_str(&t);
                    }
                    Event::End(k) if depth > 0 => {
                        if k.local_name().as_ref() == b"span" {
                            in_span = false;
                        }
                        depth -= 1;
                    }
                    Event::End(_) => break,
                    Event::Eof => return None,
                    _ => {}
                }
            }
        }
        if let Some(n) = span {
            // one style for all of the text is the cell's own
            let all = text.chars().filter(|c| !matches!(c, ' ' | '\n' | '\t')).map(|c| c.len_utf8()).sum::<usize>() <= spanned;
            match ids.st.other.get(&format!("text/{}", n)) {
                Some(t) if all && !mixed => {
                    let id = c.style.unwrap_or(0);
                    let mut s = wb.style(id).clone();
                    ids.st.apply(t, &mut s);
                    if s != *wb.style(id) {
                        c.style = Some(wb.intern_style(s));
                    }
                }
                _ => self.lose("differing formats within one cell's text"),
            }
        }
        c.value = match ty.as_str() {
            _ if is_err || (sval.as_deref() == Some("") && XlError::parse(&text).is_some()) => Value::Error(XlError::parse(&text).unwrap_or(XlError::Value)),
            "float" => Value::Number(val.parse().ok()?),
            "currency" => Value::Number(val.parse().ok()?),
            "percentage" => {
                c.fmt = Some("0%");
                Value::Number(val.parse().ok()?)
            }
            "date" => match iso_date(&val) {
                Some(n) => {
                    c.fmt = Some(if n.fract() != 0.0 { "dd/mm/yyyy hh:mm" } else { super::xlsx::short_date() });
                    Value::Number(n)
                }
                None => Value::Text(text),
            },
            "time" => {
                c.fmt = Some("hh:mm:ss");
                duration(&val).map(Value::Number).unwrap_or(Value::Text(text))
            }
            "boolean" => Value::Bool(val == "true" || val == "1"),
            "string" => {
                let t = sval.filter(|s| paras == 0 || s.len() > text.len()).unwrap_or(text);
                if t.is_empty() && c.formula.is_none() { Value::Empty } else { Value::Text(t) }
            }
            _ if !text.is_empty() => Value::Text(text),
            _ => Value::Empty,
        };
        Some(c)
    }

    fn special(&self, k: &BytesStart, text: &mut String) {
        match k.local_name().as_ref() {
            b"s" => {
                let n = attrs(k).iter().find(|a| a.0.ends_with(":c")).and_then(|a| a.1.parse().ok()).unwrap_or(1usize);
                text.push_str(&" ".repeat(n.min(32767)));
            }
            b"tab" => text.push('\t'),
            b"line-break" => text.push('\n'),
            _ => {}
        }
    }
}

/// Where each sheet's part of the page setup and look comes from.
struct RowSize {
    px: Option<f32>,
    breaks: bool,
}

fn size(st: &OdfStyles, family: &str, props: &str, attr: &str, name: &str) -> RowSize {
    let p = st.other.get(&format!("{}/{}", family, name)).and_then(|n| n.kid(props));
    RowSize { px: p.and_then(|p| p.get(attr)).and_then(px).map(|v| v.round()), breaks: p.and_then(|p| p.get("break-before")) == Some("page") }
}

fn page_setup(st: &OdfStyles, table_style: &str) -> Option<PageSetup> {
    let master = st.masters.get(st.other.get(&format!("table/{}", table_style))?.get("master-page-name")?)?;
    let p = st.layouts.get(master.get("page-layout-name")?)?.kid("page-layout-properties")?;
    let mut s = PageSetup::default();
    let inch = |a: &str| p.get(a).and_then(px).map(|v| v / 96.0);
    if let (Some(w), Some(h)) = (inch("page-width"), inch("page-height")) {
        let (short, long) = (w.min(h) * 72.0, w.max(h) * 72.0);
        if let Some(k) = Paper::ALL.into_iter().find(|k| (k.size_pt().0 - short).abs() < 6.0 && (k.size_pt().1 - long).abs() < 6.0) {
            s.paper = k;
        }
        s.landscape = p.get("print-orientation").map(|o| o == "landscape").unwrap_or(w > h);
    }
    let all = inch("margin");
    for (i, a) in ["margin-top", "margin-bottom", "margin-left", "margin-right"].iter().enumerate() {
        if let Some(m) = inch(a).or(all) {
            s.margins[i] = m;
        }
    }
    if let Some(v) = p.get("scale-to").and_then(|v| v.trim_end_matches('%').parse::<f32>().ok()) {
        s.scale = v.round().clamp(10.0, 400.0) as u32;
    }
    let (x, y) = (p.num::<u32>("scale-to-X").unwrap_or(0), p.num::<u32>("scale-to-Y").unwrap_or(0));
    s.fit = match (x, y, p.get("scale-to-pages")) {
        (1, 1, _) | (_, _, Some("1")) => FitMode::OnePage,
        (1.., _, _) => FitMode::AllColumns,
        (_, 1.., _) => FitMode::AllRows,
        _ => FitMode::None,
    };
    if let Some(what) = p.get("print") {
        let has = |k: &str| what.split_whitespace().any(|w| w == k);
        s.gridlines = has("grid");
        s.headings = has("headers");
    }
    s.center_h = matches!(p.get("table-centering"), Some("horizontal" | "both"));
    s.page_numbers = master.kid("footer").is_some_and(|f| {
        let mut v = vec![];
        f.find_all("page-number", &mut v);
        f.on("display", true) && !v.is_empty()
    });
    Some(s)
}

/// The part of `xml` from the start of <office:name ...> to its end.
fn element<'a>(xml: &'a str, name: &str) -> Option<&'a str> {
    let s = xml.find(&format!("<{}", name))?;
    let end = format!("</{}>", name);
    let e = xml[s..].find(&end)? + s + end.len();
    Some(&xml[s..e])
}

/// The sheet a file was last left on, by name.
pub fn active_sheet(path: &Path) -> Option<String> {
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).ok()?).ok()?;
    let mut b = vec![];
    z.by_name("settings.xml").ok()?.read_to_end(&mut b).ok()?;
    let doc = parse_xml(&b)?;
    let mut v = vec![];
    doc.find_all("config-item", &mut v);
    v.iter().find(|n| n.get("name") == Some("ActiveTable")).map(|n| n.text.clone())
}

pub fn read(path: &Path) -> Result<Workbook, String> {
    let bad = |_| "This doesn't look like an OpenDocument spreadsheet.".to_string();
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).map_err(|e| e.to_string())?).map_err(|e| format!("Could not open file: {}", e))?;
    let scripted = z.file_names().any(|n| n.starts_with("Basic/") || n.starts_with("Scripts/"));
    let mut part = |n: &str| -> Result<String, String> {
        let mut b = vec![];
        z.by_name(n).map_err(|e| e.to_string())?.read_to_end(&mut b).map_err(|e| e.to_string())?;
        String::from_utf8(b).map_err(|e| e.to_string())
    };
    let xml = part("content.xml").map_err(bad)?;
    let styles_xml = part("styles.xml").unwrap_or_default();
    let settings = part("settings.xml").ok().and_then(|s| parse_xml(s.as_bytes()));
    let meta = part("meta.xml").ok().and_then(|s| parse_xml(s.as_bytes()));
    let mut lost: Vec<&'static str> = vec![];
    if scripted {
        lost.push("macros");
    }
    let head = [element(&xml, "office:font-face-decls"), element(&xml, "office:automatic-styles")].into_iter().flatten().collect::<String>();
    let maker = meta.as_ref().map(|m| {
        let mut v = vec![];
        m.find_all("generator", &mut v);
        v.first().map(|n| n.text.clone()).unwrap_or_default()
    });
    let step = match maker.as_deref().unwrap_or("") {
        // Tabula before 0.8.9
        "Tabula" => 9.0,
        m if m.contains("Microsoft") => 10.0,
        _ => 7.5,
    };
    let st = OdfStyles::new(parse_xml(styles_xml.as_bytes()), parse_xml(head.as_bytes()), step);

    let mut wb = Workbook::empty();
    wb.set_default_style(st.resolve("Default"));
    // styles of its own that no cell has (LibreOffice puts a dozen of its in every file)
    for n in st.common.keys().filter(|n| st.cells[*n].get("includes").is_some()) {
        wb.cell_styles.extend(st.cell_style(n));
    }
    wb.cell_styles.sort_by(|a, b| a.name.cmp(&b.name));
    // files from before Tabula kept the theme had the older one's colours
    let old = maker.as_deref().is_some_and(|m| m.starts_with("Tabula"));
    wb.theme = (!old).then(super::xlsx_styles::office_theme);
    let mut ids = Ids { st: &st, by_name: HashMap::from([("Default".to_string(), 0)]), for_value: HashMap::new(), plain: None };
    let own = |name: &str| {
        let mut v = vec![];
        meta.as_ref()?.find_all("user-defined", &mut v);
        v.iter().find(|n| n.get("name") == Some(name)).map(|n| n.text.clone())
    };
    let (pivots, slicers) = (own(super::PIVOT_PROP), own(super::SLICER_PROP));
    let at = xml.find("<office:spreadsheet").ok_or("This doesn't look like an OpenDocument spreadsheet.")?;
    let body = &xml[at..];
    let mut r = Reader { xml: body, r: quick_xml::Reader::from_str(body), lost, own_pivots: pivots.is_some(), checks: vec![], objects: vec![] };
    let mut db = None;
    let mut objects: Vec<(usize, super::ods_charts::Placed)> = vec![];
    loop {
        match r.r.read_event().map_err(|e| format!("The file is damaged: {}", e))? {
            Event::Start(e) => match e.local_name().as_ref() {
                b"spreadsheet" => {
                    let a = attrs(&e);
                    wb.protection = crate::protect::book_from_odf(&a);
                    if let Some((_, t)) = a.iter().find(|x| x.0 == "tabula:theme") {
                        let c: Vec<u32> = t.split(' ').filter_map(|c| u32::from_str_radix(c, 16).ok()).collect();
                        wb.theme = (c.len() == 12).then(|| super::xlsx_styles::theme_of(c));
                    }
                }
                b"table" => {
                    let a = attrs(&e);
                    // copies of other files' cells, which formulas here refer to
                    if a.iter().any(|x| x.0 == "table:name" && x.1.starts_with('\'') && x.1.contains("'#$")) {
                        r.r.read_to_end(e.name()).map_err(|e| format!("The file is damaged: {}", e))?;
                        continue;
                    }
                    let lock = crate::protect::sheet_from_odf(&a, body.get(r.r.buffer_position() as usize..).unwrap_or(""));
                    let mut sh = sheet(&mut r, &a, &mut ids, &mut wb).ok_or("The file is damaged: a sheet couldn't be read.")?;
                    sh.protection = lock;
                    sh.chartsheet = a.iter().any(|x| x.0 == "tabula:chart-sheet" && x.1 == "true");
                    objects.extend(r.objects.drain(..).map(|p| (wb.sheets.len(), p)));
                    wb.sheets.push(sh);
                }
                b"database-ranges" => db = r.inside(&e).and_then(|x| parse_xml(x.as_bytes())),
                b"content-validations" => {
                    if let Some(x) = r.inside(&e) {
                        let (rules, lost) = super::rules::from_odf(x);
                        r.checks = rules;
                        if lost {
                            r.lose("some data validation");
                        }
                    }
                }
                n => {
                    match n {
                        b"data-pilot-tables" if !r.own_pivots => r.lose("PivotTables"),
                        b"named-expressions" => {
                            wb.names = r.names(&e);
                            continue;
                        }
                        b"tracked-changes" => r.lose("recorded changes"),
                        _ => {}
                    }
                    r.r.read_to_end(e.name()).map_err(|e| format!("The file is damaged: {}", e))?;
                }
            },
            Event::Empty(e) if e.local_name().as_ref() == b"calculation-settings" => {}
            Event::End(e) if e.local_name().as_ref() == b"spreadsheet" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    for (si, p) in objects {
        let xml = part(&format!("{}/content.xml", p.href)).unwrap_or_default();
        match super::ods_charts::read(&wb, &xml, si) {
            Some((mut ch, more)) => {
                if more {
                    r.lose("parts of some charts");
                }
                super::ods_charts::place(&wb, si, &mut ch, &p);
                wb.sheets[si].charts.push(ch);
            }
            None if xml.contains("<chart:chart") => r.lose("charts of figures that aren't in cells"),
            None => r.lose("pictures or shapes"),
        }
    }
    for si in 0..wb.sheets.len() {
        for k in 0..wb.sheets[si].links.len() {
            if wb.sheets[si].links[k].target.is_empty() {
                let p = crate::weblinks::place_from_odf(&wb, &wb.sheets[si].links[k].place);
                wb.sheets[si].links[k].place = p;
            }
        }
    }
    crate::names::refresh(&mut wb);
    local_names(&mut wb);
    wb.lost = r.lost.iter().map(|s| s.to_string()).collect();
    if let Some(db) = db {
        filters(&db, &mut wb);
    }
    if let Some(s) = settings {
        view(&s, &mut wb);
    }
    if let Some(p) = pivots {
        super::apply_pivots_meta(&mut wb, &p);
    }
    if let Some(s) = slicers {
        crate::slicer::restore(&mut wb, &s);
    }
    Ok(wb)
}

/// Main.Rate is the name Rate of the sheet Main, if it has one, rather than a name with a dot.
fn local_names(wb: &mut Workbook) {
    if wb.sheets.iter().all(|s| s.names.is_empty()) {
        return;
    }
    let fix = |wb: &Workbook, n: &str| -> Option<String> {
        let (s, name) = n.split_once('.')?;
        let i = wb.sheet_index(s)?;
        wb.sheets[i].names.iter().any(|d| d.name.eq_ignore_ascii_case(name)).then(|| format!("{}!{}", crate::formula::parser::quote_sheet(&wb.sheets[i].name), name))
    };
    for si in 0..wb.sheets.len() {
        let new: Vec<((u32, u32), String)> = wb.sheets[si]
            .cells
            .iter()
            .filter_map(|(k, c)| {
                let f = c.formula.as_deref()?;
                let g = crate::formula::parser::rewrite_names(f, |n| fix(wb, n));
                (g != f).then_some((*k, g))
            })
            .collect();
        for (k, g) in new {
            if let Some(c) = wb.sheets[si].cells.get_mut(&k) {
                c.ast = crate::formula::parse(&g).ok().map(std::sync::Arc::new);
                c.formula = Some(g);
            }
        }
    }
}

fn sheet(r: &mut Reader, a: &[(String, String)], ids: &mut Ids, wb: &mut Workbook) -> Option<Sheet> {
    let get = |a: &[(String, String)], k: &str| a.iter().find(|x| x.0 == k).map(|x| x.1.clone());
    let mut sh = Sheet::new(&get(a, "table:name").unwrap_or_default());
    let st = ids.st;
    if let Some(n) = get(a, "table:style-name") {
        if let Some(p) = st.other.get(&format!("table/{}", n)).and_then(|n| n.kid("table-properties")) {
            sh.hidden = !p.on("display", true);
            sh.tab_color = p.get("tab-color").and_then(colour);
        }
        if let Some(p) = page_setup(st, &n) {
            sh.page = p;
        }
    }
    if let Some(p) = get(a, "table:print-ranges") {
        sh.print_area = odf_ranges(&p).first().map(|x| x.1);
    }
    let (mut row, mut col) = (0u32, 0u32);
    let mut row_groups: Vec<(u32, bool)> = vec![];
    let mut col_groups: Vec<(u32, bool)> = vec![];
    let mut blanks = 0u64;
    let mut row_cells: Vec<RowCell> = vec![];
    // cells of array formulas: what they show comes from the formula
    let mut arrays: Vec<Range> = vec![];
    let mut conds: HashMap<String, Vec<Range>> = HashMap::new();
    let mut checks: HashMap<String, Vec<Range>> = HashMap::new();
    // the row being read: repeats, its style, its own default for cells
    let mut cur = (1u32, None::<u32>);
    let mut has_filtered = HashSet::new();
    let mut out: Vec<((u32, u32), Cell)> = vec![];
    let mut last_col_px = None;
    loop {
        let ev = r.r.read_event().ok()?;
        let empty = matches!(ev, Event::Empty(_));
        match ev {
            Event::Start(e) | Event::Empty(e) => {
                let name = e.local_name().as_ref().to_vec();
                match name.as_slice() {
                    b"table-column" => {
                        let a = attrs(&e);
                        let rep: u32 = get(&a, "table:number-columns-repeated").and_then(|v| v.parse().ok()).unwrap_or(1).min(MAX_COLS.saturating_sub(col));
                        let z = size(st, "table-column", "table-column-properties", "column-width", &get(&a, "table:style-name").unwrap_or_default());
                        let sid = get(&a, "table:default-cell-style-name").map(|n| ids.id(wb, &n)).unwrap_or(0);
                        let hidden = get(&a, "table:visibility").is_some_and(|v| v != "visible");
                        let lvl = col_groups.len().min(7) as u8;
                        if rep >= 200 && col + rep >= 1000 {
                            last_col_px = z.px;
                        }
                        for c in col..col + rep {
                            if let Some(w) = z.px {
                                sh.col_widths.insert(c, w);
                            }
                            if sid != 0 {
                                sh.col_styles.insert(c, sid);
                            }
                            if hidden {
                                sh.hidden_cols.insert(c);
                            }
                            if lvl > 0 {
                                sh.col_outline.insert(c, lvl);
                            }
                        }
                        if z.breaks && col > 0 {
                            sh.page.col_breaks.push(col);
                        }
                        col += rep;
                    }
                    b"table-column-group" if !empty => col_groups.push((col, !attrs(&e).iter().any(|x| x.0 == "table:display" && x.1 == "false"))),
                    b"table-row-group" if !empty => row_groups.push((row, !attrs(&e).iter().any(|x| x.0 == "table:display" && x.1 == "false"))),
                    b"table-row" => {
                        let a = attrs(&e);
                        let rep: u32 = get(&a, "table:number-rows-repeated").and_then(|v| v.parse().ok()).unwrap_or(1).clamp(1, MAX_ROWS.saturating_sub(row).max(1));
                        let z = size(st, "table-row", "table-row-properties", "row-height", &get(&a, "table:style-name").unwrap_or_default());
                        cur = (rep, get(&a, "table:default-cell-style-name").map(|n| ids.id(wb, &n)));
                        let vis = get(&a, "table:visibility").unwrap_or_default();
                        if rep >= 10_000 && row + rep >= 60_000 {
                            // the rest of the sheet: its standard height
                            if z.px.is_some() {
                                sh.def_row_height = z.px;
                            }
                        } else {
                            for x in row..row + rep {
                                if let Some(h) = z.px {
                                    sh.row_heights.insert(x, h);
                                }
                                if vis == "collapse" {
                                    sh.hidden_rows.insert(x);
                                } else if vis == "filter" {
                                    has_filtered.insert(x);
                                }
                                if !row_groups.is_empty() {
                                    sh.row_outline.insert(x, row_groups.len().min(7) as u8);
                                }
                            }
                        }
                        if z.breaks && row > 0 {
                            sh.page.row_breaks.push(row);
                        }
                        row_cells.clear();
                        col = 0;
                        if empty {
                            row += rep;
                        }
                    }
                    b"table-cell" | b"covered-table-cell" => {
                        let mut c = r.cell(&e, empty, col, ids, wb)?;
                        if let Some((to, tip)) = c.link.take() {
                            let to = to.strip_prefix("file://").map(|f| f.replace("%20", " ")).unwrap_or(to);
                            let g = Range { r1: row, c1: col, r2: (row + c.span.0.max(1) - 1).min(MAX_ROWS - 1), c2: (col + c.span.1.max(c.rep) - 1).min(MAX_COLS - 1) };
                            sh.links.push(crate::weblinks::WebLink { tip, ..crate::weblinks::WebLink::new(g, &to) });
                        }
                        r.objects.extend(c.objects.drain(..).map(|p| super::ods_charts::Placed { cell: Some((row, col)), ..p }));
                        if let Some(n) = &c.check {
                            let g = Range { r1: row, c1: col, r2: (row + cur.0 - 1).min(MAX_ROWS - 1), c2: (col + c.rep - 1).min(MAX_COLS - 1) };
                            let v = checks.entry(n.clone()).or_default();
                            match v.last_mut() {
                                // (cells side by side, some with contents)
                                Some(p) if p.r1 == g.r1 && p.r2 == g.r2 && p.c2 + 1 == g.c1 => p.c2 = g.c2,
                                _ => v.push(g),
                            }
                        }
                        col += c.rep;
                        if c.style.is_some() || !c.value.is_empty() || c.formula.is_some() || c.note.is_some() || c.span.0 > 1 || c.span.1 > 1 {
                            row_cells.push(c);
                        }
                    }
                    b"conditional-formats" if !empty => {
                        let n = parse_xml(r.inside(&e)?.as_bytes())?;
                        sh.cond_formats = cond_formats(&n, st);
                    }
                    b"table-columns" | b"table-header-columns" | b"table-rows" | b"table-header-rows" | b"table-row-group" | b"table-column-group" => {}
                    n => {
                        match n {
                            b"shapes" if !empty => {
                                loop {
                                    match r.r.read_event().ok()? {
                                        Event::Start(k) if k.local_name().as_ref() == b"frame" => {
                                            let o = r.object(&k);
                                            r.objects.extend(o);
                                        }
                                        Event::Start(k) => {
                                            r.lose("pictures or shapes");
                                            r.r.read_to_end(k.name()).ok()?;
                                        }
                                        Event::Empty(_) => r.lose("pictures or shapes"),
                                        Event::End(_) => break,
                                        Event::Eof => return None,
                                        _ => {}
                                    }
                                }
                                continue;
                            }
                            b"named-expressions" if !empty => {
                                sh.names = r.names(&e);
                                continue;
                            }
                            b"sparkline-groups" => r.lose("sparklines"),
                            b"scenario" => r.lose("scenarios"),
                            _ => {}
                        }
                        if !empty {
                            r.r.read_to_end(e.name()).ok()?;
                        }
                    }
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                b"table-row" => {
                    finish_row(&mut sh, &mut out, wb, ids, row, cur, &mut row_cells, &mut blanks, &mut arrays, &mut conds);
                    row = (row + cur.0).min(MAX_ROWS);
                    col = 0;
                }
                b"table-column-group" => {
                    if let Some((s, shown)) = col_groups.pop() {
                        if !shown {
                            sh.hidden_cols.extend(s..col);
                            sh.collapsed_cols.insert(col);
                        }
                    }
                }
                b"table-row-group" => {
                    if let Some((s, shown)) = row_groups.pop() {
                        if !shown {
                            sh.hidden_rows.extend(s..row);
                            sh.collapsed_rows.insert(row);
                        }
                    }
                }
                b"table" => break,
                _ => {}
            },
            Event::Eof => return None,
            _ => {}
        }
    }
    frames(&sh, &mut out, wb);
    sh.filtered_rows = has_filtered;
    out.par_iter_mut().with_min_len(512).filter(|(_, c)| c.formula.is_some()).for_each(|(_, c)| c.ast = c.formula.as_deref().and_then(|t| crate::formula::parse(t).ok()).map(std::sync::Arc::new));
    sh.cells = crate::cellstore::CellStore::from_cells(out);
    // sizes that are the standard ones needn't be kept for each row and column
    if let Some(w) = last_col_px {
        if w != DEFAULT_COL_WIDTH {
            sh.def_col_width = Some(w);
        }
    }
    let dw = sh.def_col_width.unwrap_or(DEFAULT_COL_WIDTH);
    sh.col_widths.retain(|_, w| *w != dw);
    if sh.def_row_height == Some(DEFAULT_ROW_HEIGHT) {
        sh.def_row_height = None;
    }
    let dh = sh.def_row_height.unwrap_or(DEFAULT_ROW_HEIGHT);
    sh.row_heights.retain(|_, h| *h != dh);
    for d in &r.checks {
        if let Some(v) = checks.remove(&d.name) {
            sh.validations.push(d.on(stack(v)));
        }
    }
    // conditions kept in the cells' own styles, as Excel writes them
    if sh.cond_formats.is_empty() {
        let mut names: Vec<_> = conds.into_iter().collect();
        names.sort_by(|a, b| a.0.cmp(&b.0));
        for (name, ranges) in names {
            let Some(n) = st.cells.get(&name) else { continue };
            for m in n.all("map") {
                let Some(rule) = m.get("condition").and_then(condition) else { continue };
                let format = st.cond_format(m.get("apply-style-name").unwrap_or(""));
                let base = m.get("base-cell-address").and_then(odf_range).map(|x| x.1).unwrap_or(ranges[0]);
                for g in &ranges {
                    let rule = super::xlsx_styles::shift_rule(&rule, g.r1 as i64 - base.r1 as i64, g.c1 as i64 - base.c1 as i64);
                    sh.cond_formats.push(CondFormat { range: *g, rule, format: format.clone(), stop_if_true: true, ..Default::default() });
                }
            }
        }
    }
    Some(sh)
}

/// Joins blocks as wide as one another that touch from top to bottom.
fn stack(v: Vec<Range>) -> Vec<Range> {
    let mut out: Vec<Range> = vec![];
    // the last block there is for each pair of columns
    let mut last: HashMap<(u32, u32), usize> = HashMap::new();
    for g in v {
        match last.get(&(g.c1, g.c2)) {
            Some(i) if out[*i].r2 + 1 == g.r1 => out[*i].r2 = g.r2,
            _ => {
                last.insert((g.c1, g.c2), out.len());
                out.push(g);
            }
        }
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn finish_row(sh: &mut Sheet, out: &mut Vec<((u32, u32), Cell)>, wb: &mut Workbook, ids: &mut Ids, row: u32, (rep, row_def): (u32, Option<u32>), cells: &mut Vec<RowCell>, blanks: &mut u64, arrays: &mut Vec<Range>, conds: &mut HashMap<String, Vec<Range>>) {
    let blank = |c: &RowCell| c.value.is_empty() && c.formula.is_none() && c.note.is_none();
    // formatting that runs on to the right edge belongs to the row
    let mut row_style = row_def;
    if let Some(l) = cells.last() {
        if let Some(id) = l.style {
            let same = (l.col..l.col + l.rep).all(|c| sh.col_styles.get(&c).copied().unwrap_or(0) == id);
            if blank(l) && l.rep >= 200 && l.col + l.rep >= 1000 && !same && rep < 10_000 {
                row_style = Some(id);
                let from = l.col;
                cells.pop();
                // cells that said nothing had their columns' formats, not this one
                let mut have = vec![false; from as usize];
                for c in cells.iter_mut() {
                    have[c.col as usize..((c.col + c.rep).min(from)) as usize].fill(true);
                    if c.style.is_none() {
                        c.style = Some(sh.col_styles.get(&c.col).copied().unwrap_or(0));
                    }
                }
                for c in (0..from).filter(|c| !have[*c as usize]) {
                    cells.push(RowCell { col: c, rep: 1, style: Some(sh.col_styles.get(&c).copied().unwrap_or(0)), ..Default::default() });
                }
                cells.sort_by_key(|c| c.col);
            }
        }
    }
    if let Some(id) = row_style {
        let id = if id == 0 && !sh.col_styles.is_empty() { ids.plain(wb) } else { id };
        if id != 0 && rep < 10_000 {
            for r in row..row + rep {
                sh.row_styles.insert(r, id);
            }
        } else if id != 0 {
            row_style = None;
        }
    }
    let merged = |rs: u32, cs: u32| rs > 1 || cs > 1;
    for c in cells.iter() {
        let is_blank = blank(c);
        if merged(c.span.0, c.span.1) {
            sh.merges.push(Range { r1: row, c1: c.col, r2: (row + c.span.0.max(1) - 1).min(MAX_ROWS - 1), c2: (c.col + c.span.1.max(1) - 1).min(MAX_COLS - 1) });
        }
        if let Some(n) = &c.cond {
            // join with the block above when it's as wide
            let g = Range { r1: row, c1: c.col, r2: row + rep - 1, c2: c.col + c.rep - 1 };
            let v = conds.entry(n.clone()).or_default();
            match v.iter_mut().rev().take(64).find(|p| p.r2 + 1 == g.r1 && p.c1 == g.c1 && p.c2 == g.c2) {
                Some(p) => p.r2 = g.r2,
                None => v.push(g),
            }
        }
        let in_array = arrays.iter().any(|a| a.contains(row, c.col));
        if c.formula.is_some() && merged(c.matrix.0, c.matrix.1) {
            sh.spill_src.insert((row, c.col), (c.matrix.0.max(1), c.matrix.1.max(1)));
            arrays.push(Range { r1: row, c1: c.col, r2: row + c.matrix.0.max(1) - 1, c2: c.col + c.matrix.1.max(1) - 1 });
        }
        let mut style = c.style;
        if let (Some(f), false) = (c.fmt, is_blank) {
            let now = style.or(row_style).unwrap_or_else(|| sh.col_styles.get(&c.col).copied().unwrap_or(0));
            let new = ids.for_value(wb, now, f);
            if new != now {
                style = Some(new);
            }
        }
        for r in row..row + rep {
            for k in c.col..c.col + c.rep {
                let inherit = row_style.unwrap_or_else(|| sh.col_styles.get(&k).copied().unwrap_or(0));
                let id = match style {
                    None => 0,
                    Some(s) if s == inherit && is_blank => 0,
                    Some(0) if inherit != 0 => ids.plain(wb),
                    Some(s) => s,
                };
                if let Some(n) = &c.note {
                    sh.comments.insert((r, k), n.clone());
                }
                if in_array && !is_blank {
                    sh.spill.insert((r, k), c.value.clone());
                }
                if is_blank || in_array {
                    if id == 0 {
                        continue;
                    }
                    *blanks += 1;
                    if *blanks > MAX_BLANKS {
                        return;
                    }
                    out.push(((r, k), Cell { style: id, ..Default::default() }));
                    continue;
                }
                let formula = c.formula.as_ref().map(|f| if (r, k) == (row, c.col) { f.clone() } else { crate::formula::refs::shift_formula(f, (r - row) as i64, (k - c.col) as i64) });
                out.push(((r, k), Cell { value: c.value.clone(), formula, ast: None, style: id }));
            }
        }
    }
}

/// OpenDocument keeps a merged area's whole frame on its first cell; Excel (and so Tabula) keeps
/// each part on the cell at that edge.
fn frames(sh: &Sheet, cells: &mut Vec<((u32, u32), Cell)>, wb: &mut Workbook) {
    if sh.merges.is_empty() {
        return;
    }
    cells.sort_by_key(|c| c.0);
    let mut extra: HashMap<(u32, u32), u32> = HashMap::new();
    for m in &sh.merges {
        if m.rows() as u64 * m.cols() as u64 > 100_000 {
            continue;
        }
        let Ok(i) = cells.binary_search_by_key(&(m.r1, m.c1), |c| c.0) else { continue };
        let st = wb.style(cells[i].1.style).clone();
        let mut edge = |r: u32, c: u32, right: Option<Border>, bottom: Option<Border>| {
            let k = cells.binary_search_by_key(&(r, c), |c| c.0);
            let id = k.map(|k| cells[k].1.style).unwrap_or_else(|_| extra.get(&(r, c)).copied().unwrap_or(0));
            let id = if id != 0 { id } else { sh.row_styles.get(&r).or(sh.col_styles.get(&c)).copied().unwrap_or(0) };
            let mut s = wb.style(id).clone();
            if let Some(b) = right {
                s.right = b;
            }
            if let Some(b) = bottom {
                s.bottom = b;
            }
            if s == *wb.style(id) {
                return;
            }
            let id = wb.intern_style(s);
            match k {
                Ok(k) => cells[k].1.style = id,
                Err(_) => {
                    extra.insert((r, c), id);
                }
            }
        };
        let none = Border::default();
        if m.c2 > m.c1 && st.right != none {
            edge(m.r1, m.c1, Some(none), None);
            for r in m.r1..=m.r2 {
                edge(r, m.c2, Some(st.right), None);
            }
        }
        if m.r2 > m.r1 && st.bottom != none {
            edge(m.r1, m.c1, None, Some(none));
            for c in m.c1..=m.c2 {
                edge(m.r2, c, None, Some(st.bottom));
            }
        }
    }
    cells.extend(extra.into_iter().map(|(k, style)| (k, Cell { style, ..Default::default() })));
    cells.sort_by_key(|c| c.0);
}

/// AutoFilters and what they hide.
fn filters(db: &Node, wb: &mut Workbook) {
    for n in db.all("database-range") {
        let Some((name, range)) = n.get("target-range-address").and_then(odf_range) else { continue };
        let Some(i) = wb.sheet_index(&name) else { continue };
        let table = n.get("table").and_then(|x| super::xlsx_tables::parse(x.as_bytes())).map(|t| t.0);
        if table.is_none() && (!n.on("display-filter-buttons", false) || wb.sheets[i].autofilter.is_some()) {
            continue;
        }
        let mut found = vec![];
        n.find_all("filter-condition", &mut found);
        let mut filters: HashMap<u32, ColFilter> = HashMap::new();
        let mut all = true;
        let either: Vec<&Node> = {
            let mut v = vec![];
            n.find_all("filter-or", &mut v);
            v
        };
        // either-or is only understood between two conditions on one column
        let pairs = either.iter().all(|o| o.kids.len() == 2 && o.kids.iter().all(|k| k.name == "filter-condition") && o.kids[0].get("field-number") == o.kids[1].get("field-number"));
        all &= pairs;
        for c in &found {
            let v = c.get("value").unwrap_or("").to_string();
            let set: HashSet<String> = c.all("filter-set-item").filter_map(|s| s.get("value")).map(|s| s.to_lowercase()).collect();
            let top = |top: bool, percent: bool| Some(ColFilter::Kept { xml: format!("<top10{}{} val=\"{}\"/>", if top { "" } else { " top=\"0\"" }, if percent { " percent=\"1\"" } else { "" }, v.parse::<f64>().unwrap_or(10.0)), keys: HashSet::new() });
            // (LibreOffice's colour filters)
            let shade = c.get("data-type").filter(|t| t.ends_with("-color"));
            let f = match c.get("operator").unwrap_or("=") {
                _ if shade.is_some() => Some(ColFilter::Color { cell: shade == Some("background-color"), color: colour(&v) }),
                "=" if !set.is_empty() => Some(ColFilter::Values(set)),
                "!empty" => Some(ColFilter::Custom { op: "does not equal".into(), value: String::new() }),
                "top values" => top(true, false),
                "top percent" => top(true, true),
                "bottom values" => top(false, false),
                "bottom percent" => top(false, true),
                "empty" => Some(ColFilter::Values(HashSet::from([String::new()]))),
                op => FILTER_OPS.iter().find(|x| x.0 == op).map(|x| ColFilter::Custom { op: x.1.into(), value: v }),
            };
            let (Some(f), Some(k)) = (f, c.num::<u32>("field-number").map(|k| range.c1 + k)) else {
                all = false;
                continue;
            };
            let or = either.iter().any(|o| o.kids[0].get("field-number") == c.get("field-number"));
            match (filters.remove(&k), f) {
                (None, f) => {
                    filters.insert(k, f);
                }
                (Some(ColFilter::Custom { op, value }), ColFilter::Custom { op: op2, value: value2 }) => {
                    filters.insert(k, ColFilter::Both { and: !or, first: (op, value), second: (op2, value2) });
                }
                // "equals this, or blank" is two ticked values
                (Some(a), b) if or => {
                    let values = |f: ColFilter| match f {
                        ColFilter::Values(s) => Some(s),
                        ColFilter::Custom { op, value } if op == "equals" => Some(HashSet::from([value.to_lowercase()])),
                        _ => None,
                    };
                    match (values(a), values(b)) {
                        (Some(mut a), Some(b)) => {
                            a.extend(b);
                            filters.insert(k, ColFilter::Values(a));
                        }
                        _ => all = false,
                    }
                }
                _ => all = false,
            }
        }
        // the rows showing say what's let through, however the file spells it (dates, say)
        let rows: Vec<u32> = (range.r1 + 1..=range.r2.min(wb.sheets[i].used_extent().0)).collect();
        for (c, f) in &mut filters {
            let (ColFilter::Values(set) | ColFilter::Kept { keys: set, .. }) = f else { continue };
            let dates: HashMap<i64, String> = set.iter().filter(|s| s.len() >= 10 && s.as_bytes()[4] == b'-').filter_map(|s| Some((iso_date(&s.to_uppercase().replace(' ', "T"))?, s.clone()))).map(|(n, s)| ((n * 86400.0).round() as i64, s)).collect();
            for r in &rows {
                let sh = &wb.sheets[i];
                let date = sh.value(*r, *c).as_number_opt().and_then(|n| dates.get(&((n * 86400.0).round() as i64)));
                if date.is_some() || !(sh.filtered_rows.contains(r) || sh.hidden_rows.contains(r)) {
                    set.insert(crate::ops::filter_key(wb, i, *r, *c));
                    let shown = crate::ops::filter_key(wb, i, *r, *c);
                    if let Some(d) = date.filter(|d| **d != shown) {
                        set.remove(d);
                    }
                }
            }
        }
        for l in n.get("kept-filters").unwrap_or("").lines() {
            let p: Vec<&str> = l.split('\t').collect();
            match p.as_slice() {
                [c, "color", cell, color] => {
                    filters.insert(range.c1 + c.parse::<u32>().unwrap_or(0), ColFilter::Color { cell: *cell == "true", color: colour(color) });
                }
                [c, "kept", xml, keys @ ..] => {
                    filters.insert(range.c1 + c.parse::<u32>().unwrap_or(0), ColFilter::Kept { xml: xml.to_string(), keys: keys.iter().map(|k| k.to_string()).collect() });
                }
                _ => {}
            }
        }
        let sh = &mut wb.sheets[i];
        if !all {
            // a filter Tabula can't repeat: its rows stay hidden
            filters.clear();
        }
        match table {
            Some(mut t) => {
                // (its filter buttons are in the table's own description)
                if let Some(f) = &mut t.filter {
                    f.filters = filters;
                }
                sh.tables.push(t);
            }
            None => sh.autofilter = Some(AutoFilter { range, filters }),
        }
    }
    for sh in &mut wb.sheets {
        if sh.filters().all(|a| a.filters.is_empty()) {
            let rows = std::mem::take(&mut sh.filtered_rows);
            sh.hidden_rows.extend(rows);
        }
    }
}

/// OpenDocument's filter operators and Tabula's names for them.
pub const FILTER_OPS: [(&str, &str); 10] = [
    ("=", "equals"),
    ("!=", "does not equal"),
    ("contains", "contains"),
    ("!contains", "does not contain"),
    ("begins-with", "begins with"),
    ("ends-with", "ends with"),
    (">", "greater than"),
    (">=", "greater than or equal to"),
    ("<", "less than"),
    ("<=", "less than or equal to"),
];

/// Zoom, gridlines, frozen panes and the selected cell of each sheet.
fn view(s: &Node, wb: &mut Workbook) {
    let mut maps = vec![];
    s.find_all("config-item-map-named", &mut maps);
    let Some(tables) = maps.iter().find(|m| m.get("name") == Some("Tables")) else { return };
    for t in tables.all("config-item-map-entry") {
        let Some(i) = t.get("name").and_then(|n| wb.sheet_index(n)) else { continue };
        let item = |n: &str| t.all("config-item").find(|c| c.get("name") == Some(n)).map(|c| c.text.trim().to_string());
        let num = |n: &str| item(n).and_then(|v| v.parse::<u32>().ok());
        let sh = &mut wb.sheets[i];
        if num("HorizontalSplitMode") == Some(2) {
            sh.freeze_cols = num("HorizontalSplitPosition").unwrap_or(0).min(MAX_COLS - 1);
        }
        if num("VerticalSplitMode") == Some(2) {
            sh.freeze_rows = num("VerticalSplitPosition").unwrap_or(0).min(MAX_ROWS - 1);
        }
        if item("ShowGrid").as_deref() == Some("false") {
            sh.show_gridlines = false;
        }
        if let Some(z) = num("ZoomValue").filter(|z| (10..=400).contains(z)) {
            sh.zoom = z as f32 / 100.0;
        }
        if let (Some(c), Some(r)) = (num("CursorPositionX"), num("CursorPositionY")) {
            let at = (r.min(MAX_ROWS - 1), c.min(MAX_COLS - 1));
            (sh.cursor, sh.sel_anchor, sh.sel_end) = (at, at, at);
        }
    }
}

/// Which of the border forms in `BORDER_FORMS` reads back as itself (checked by a test).
pub fn border_forms_ok() -> bool {
    BORDER_FORMS.iter().all(|(s, f)| border(&format!("{} #112233", f)) == Border { style: *s, color: 0x112233 })
}
