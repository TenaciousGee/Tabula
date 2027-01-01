//! OpenDocument Spreadsheet (.ods): written natively (zip + content.xml); read by `ods_read`.
//! Also the reader of plain values shared with .xls files.

use super::excel_to_odf_formula;
use super::odf_format;
use crate::value::{Value, XlError};
use crate::workbook::*;
use calamine::{Data, Reader, open_workbook_auto, open_workbook_auto_from_rs};
use std::collections::HashMap;
use std::fmt::Write as _;
use std::io::Write;
use std::path::Path;

/// Values and formulas of an .xls file, by calamine (with formats guessed for its dates).
/// `bytes` are read instead of the file when they're given.
pub fn read_calamine(path: &Path, bytes: Option<Vec<u8>>) -> Result<Workbook, String> {
    let e = |e: calamine::Error| format!("Could not open file: {}", e);
    match bytes {
        Some(b) => cells_of(open_workbook_auto_from_rs(std::io::Cursor::new(b)).map_err(e)?),
        None => cells_of(open_workbook_auto(path).map_err(e)?),
    }
}

fn cells_of<R: std::io::Read + std::io::Seek>(mut book: calamine::Sheets<R>) -> Result<Workbook, String> {
    let mut wb = Workbook::empty();
    let date_style = {
        let st = Style { num_fmt: "dd/mm/yyyy".into(), ..Default::default() };
        wb.intern_style(st)
    };
    let dt_style = {
        let st = Style { num_fmt: "dd/mm/yyyy hh:mm".into(), ..Default::default() };
        wb.intern_style(st)
    };
    let time_style = {
        let st = Style { num_fmt: "hh:mm:ss".into(), ..Default::default() };
        wb.intern_style(st)
    };
    let meta: Vec<(String, bool)> = book.sheets_metadata().iter().map(|m| (m.name.clone(), m.visible != calamine::SheetVisible::Visible)).collect();
    let names = book.sheet_names().to_vec();
    for name in names {
        let mut sh = Sheet::new(&name);
        sh.hidden = meta.iter().any(|(n, h)| *n == name && *h);
        if let Ok(range) = book.worksheet_range(&name) {
            if let Some((sr, sc)) = range.start() {
                for (r, c, d) in range.cells() {
                    let (r, c) = (r as u32 + sr, c as u32 + sc);
                    let (value, style) = match d {
                        Data::Empty => continue,
                        Data::Int(i) => (Value::Number(*i as f64), 0),
                        Data::Float(f) => (Value::Number(*f), 0),
                        Data::String(s) => (Value::Text(s.clone()), 0),
                        Data::Bool(b) => (Value::Bool(*b), 0),
                        Data::Error(e) => (Value::Error(XlError::parse(&e.to_string()).unwrap_or(XlError::Value)), 0),
                        Data::DateTime(dt) => {
                            let f = dt.as_f64();
                            let st = if f < 1.0 && f > 0.0 { time_style } else if f.fract() != 0.0 { dt_style } else { date_style };
                            (Value::Number(f), st)
                        }
                        Data::DateTimeIso(s) => match crate::numfmt::parse_datetime_text(&s.replace('T', " ")) {
                            Some((n, _)) => (Value::Number(n), date_style),
                            None => match chrono::NaiveDateTime::parse_from_str(s, "%Y-%m-%dT%H:%M:%S%.f").ok().or_else(|| chrono::NaiveDate::parse_from_str(&s[..s.len().min(10)], "%Y-%m-%d").ok().map(|d| d.and_hms_opt(0, 0, 0).unwrap())) {
                                Some(ndt) => {
                                    let n = crate::numfmt::naive_to_serial(ndt.date()) + (ndt.time() - chrono::NaiveTime::MIN).num_seconds() as f64 / 86400.0;
                                    (Value::Number(n), if n.fract() != 0.0 { dt_style } else { date_style })
                                }
                                None => (Value::Text(s.clone()), 0),
                            },
                        },
                        Data::DurationIso(s) => (Value::Text(s.clone()), 0),
                    };
                    sh.cells.insert((r, c), Cell { value, formula: None, ast: None, style });
                }
            }
        }
        if let Ok(fr) = book.worksheet_formula(&name) {
            if let Some((sr, sc)) = fr.start() {
                for (r, c, f) in fr.cells() {
                    if f.is_empty() {
                        continue;
                    }
                    let (r, c) = (r as u32 + sr, c as u32 + sc);
                    let text = f.strip_prefix('=').unwrap_or(f).to_string();
                    let ast = crate::formula::parse(&text).ok().map(std::sync::Arc::new);
                    let cell = sh.cells.entry_or_default((r, c));
                    cell.formula = Some(text);
                    cell.ast = ast;
                }
            }
        }
        wb.sheets.push(sh);
    }
    Ok(wb)
}

pub fn read(path: &Path) -> Result<Workbook, String> {
    super::ods_read::read(path)
}

// ---------------------------------------------------------------------------
// Writer
// ---------------------------------------------------------------------------

const MAX_ROWS: u32 = 1_048_576;
const MAX_COLS: u32 = 16_384;

/// How each kind of line is written, so that LibreOffice shows the same one and Tabula reads it
/// back as it was.
pub const BORDER_FORMS: [(BorderStyle, &str); 13] = [
    (BorderStyle::Thin, "0.74pt solid"),
    (BorderStyle::Medium, "1.76pt solid"),
    (BorderStyle::Thick, "2.49pt solid"),
    (BorderStyle::Dashed, "0.74pt fine-dashed"),
    (BorderStyle::Dotted, "0.74pt dotted"),
    (BorderStyle::Double, "1.76pt double-thin"),
    (BorderStyle::Hair, "0.06pt solid"),
    (BorderStyle::MediumDashed, "1.76pt dashed"),
    (BorderStyle::SlantDashDot, "1.76pt fine-dashed"),
    (BorderStyle::DashDot, "0.74pt dash-dot"),
    (BorderStyle::MediumDashDot, "1.76pt dash-dot"),
    (BorderStyle::DashDotDot, "0.74pt dash-dot-dot"),
    (BorderStyle::MediumDashDotDot, "1.76pt dash-dot-dot"),
];

pub(super) fn esc(s: &str) -> String {
    let mut o = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '&' => o.push_str("&amp;"),
            '"' => o.push_str("&quot;"),
            '\'' => o.push_str("&apos;"),
            c if (c as u32) < 32 && c != '\n' && c != '\t' => {}
            c => o.push(c),
        }
    }
    o
}

/// A cell's text as paragraphs, with the spaces and tabs XML would otherwise run together.
pub(super) fn paragraphs(t: &str) -> String {
    let mut out = String::with_capacity(t.len() + 20);
    for l in t.split('\n') {
        out.push_str("<text:p>");
        if !l.contains("  ") && !l.contains('\t') && !l.starts_with(' ') && !l.ends_with(' ') {
            out.push_str(&esc(l));
        } else {
            let mut spaces = 0;
            let mut plain = String::new();
            for c in l.chars().map(Some).chain([None]) {
                if c == Some(' ') {
                    spaces += 1;
                    continue;
                }
                if spaces > 0 {
                    out.push_str(&esc(&std::mem::take(&mut plain)));
                    let _ = write!(out, "<text:s text:c=\"{}\"/>", spaces);
                    spaces = 0;
                }
                match c {
                    Some('\t') => {
                        out.push_str(&esc(&std::mem::take(&mut plain)));
                        out.push_str("<text:tab/>");
                    }
                    Some(c) => plain.push(c),
                    None => out.push_str(&esc(&plain)),
                }
            }
        }
        out.push_str("</text:p>");
    }
    out
}

fn hex(c: u32) -> String {
    format!("#{:06x}", c)
}

fn border_attr(b: &Border) -> String {
    match BORDER_FORMS.iter().find(|f| f.0 == b.style) {
        Some((_, f)) => format!("{} {}", f, hex(b.color)),
        None => "none".into(),
    }
}

/// The properties of a cell style that differ from `d` (all of them without it).
fn properties(st: &Style, d: Option<&Style>) -> String {
    let differs = |f: &dyn Fn(&Style, &Style) -> bool| d.is_none_or(|d| f(st, d));
    let mut c = String::new();
    if differs(&|a, b| a.fill != b.fill) {
        let _ = write!(c, " fo:background-color=\"{}\"", st.fill.map(hex).unwrap_or("transparent".into()));
    }
    let edges = |s: &Style| [s.left, s.right, s.top, s.bottom];
    if differs(&|a, b| edges(a) != edges(b)) {
        for (b, side) in edges(st).iter().zip(["left", "right", "top", "bottom"]) {
            let _ = write!(c, " fo:border-{}=\"{}\"", side, border_attr(b));
            if b.style == BorderStyle::Double {
                let _ = write!(c, " style:border-line-width-{}=\"0.0071in 0.0102in 0.0071in\"", side);
            }
        }
    }
    if differs(&|a, b| a.wrap != b.wrap) {
        let _ = write!(c, " fo:wrap-option=\"{}\"", if st.wrap { "wrap" } else { "no-wrap" });
    }
    if differs(&|a, b| a.shrink != b.shrink) {
        let _ = write!(c, " style:shrink-to-fit=\"{}\"", st.shrink);
    }
    if differs(&|a, b| a.v_align != b.v_align) {
        c.push_str(match st.v_align {
            VAlign::Top => " style:vertical-align=\"top\"",
            VAlign::Center => " style:vertical-align=\"middle\"",
            VAlign::Bottom => " style:vertical-align=\"bottom\"",
        });
    }
    if differs(&|a, b| a.rotation != b.rotation) {
        if st.rotation == 270 {
            c.push_str(" style:direction=\"ttb\" style:rotation-angle=\"0\"");
        } else {
            let _ = write!(c, " style:direction=\"ltr\" style:rotation-angle=\"{}\"", (st.rotation as i32).rem_euclid(360));
        }
    }
    if differs(&|a, b| (a.locked, a.hidden) != (b.locked, b.hidden)) {
        c.push_str(match (st.locked, st.hidden) {
            (true, false) => " style:cell-protect=\"protected\"",
            (false, false) => " style:cell-protect=\"none\"",
            (true, true) => " style:cell-protect=\"protected formula-hidden\"",
            (false, true) => " style:cell-protect=\"formula-hidden\"",
        });
    }
    let align = differs(&|a, b| (a.h_align, a.indent) != (b.h_align, b.indent));
    let mut p = String::new();
    if align {
        let _ = write!(c, " style:text-align-source=\"{}\" style:repeat-content=\"{}\"", if st.h_align == HAlign::General { "value-type" } else { "fix" }, st.h_align == HAlign::Fill);
        p.push_str(match st.h_align {
            HAlign::Center => " fo:text-align=\"center\"",
            HAlign::CenterAcross => " fo:text-align=\"center\" tabula:center-across=\"true\"",
            HAlign::Right => " fo:text-align=\"end\"",
            HAlign::Justify => " fo:text-align=\"justify\"",
            // LibreOffice would take this in the standard style for left alignment
            HAlign::General if d.is_none() => "",
            _ => " fo:text-align=\"start\"",
        });
        let _ = write!(p, " fo:margin-left=\"{}pt\"", st.indent as f32 * 7.5);
    }
    let mut t = String::new();
    if differs(&|a, b| a.font_name != b.font_name) {
        let n = esc(&st.font_name);
        let _ = write!(t, " style:font-name=\"{0}\" style:font-name-asian=\"{0}\" style:font-name-complex=\"{0}\"", n);
    }
    if differs(&|a, b| a.font_size != b.font_size) {
        let _ = write!(t, " fo:font-size=\"{0}pt\" style:font-size-asian=\"{0}pt\" style:font-size-complex=\"{0}pt\"", st.font_size as f32 / 10.0);
    }
    if differs(&|a, b| a.bold != b.bold) {
        let _ = write!(t, " fo:font-weight=\"{0}\" style:font-weight-asian=\"{0}\" style:font-weight-complex=\"{0}\"", if st.bold { "bold" } else { "normal" });
    }
    if differs(&|a, b| a.italic != b.italic) {
        let _ = write!(t, " fo:font-style=\"{0}\" style:font-style-asian=\"{0}\" style:font-style-complex=\"{0}\"", if st.italic { "italic" } else { "normal" });
    }
    if differs(&|a, b| a.underline != b.underline) {
        t.push_str(&underline(st.underline));
    }
    if differs(&|a, b| a.strike != b.strike) {
        t.push_str(if st.strike { " style:text-line-through-style=\"solid\" style:text-line-through-type=\"single\"" } else { " style:text-line-through-style=\"none\"" });
    }
    if differs(&|a, b| a.font_color != b.font_color) {
        match st.font_color {
            Some(k) => {
                let _ = write!(t, " fo:color=\"{}\" style:use-window-font-color=\"false\"", hex(k));
            }
            None => t.push_str(" style:use-window-font-color=\"true\""),
        }
    }
    if differs(&|a, b| a.script != b.script) {
        t.push_str(match st.script {
            1 => " style:text-position=\"super 58%\"",
            2 => " style:text-position=\"sub 58%\"",
            _ => " style:text-position=\"0% 100%\"",
        });
    }
    let mut out = String::new();
    for (tag, a) in [("table-cell", c), ("paragraph", p), ("text", t)] {
        if !a.is_empty() {
            let _ = write!(out, "<style:{}-properties{}/>", tag, a);
        }
    }
    out
}

fn underline(u: Underline) -> String {
    if u == Underline::None {
        return " style:text-underline-style=\"none\"".into();
    }
    format!(
        " style:text-underline-style=\"solid\" style:text-underline-width=\"auto\" style:text-underline-color=\"font-color\" style:text-underline-type=\"{}\"{}",
        if matches!(u, Underline::Double | Underline::DoubleAccounting) { "double" } else { "single" },
        if matches!(u, Underline::SingleAccounting | Underline::DoubleAccounting) { " tabula:accounting=\"true\"" } else { "" }
    )
}

fn date_iso(serial: f64) -> String {
    let mut day = serial.floor();
    // billionths of a second, so the number comes back as it was
    let mut ns = ((serial - day) * 86_400e9).round() as i64;
    if ns >= 86_400_000_000_000 {
        day += 1.0;
        ns = 0;
    }
    let d = crate::numfmt::serial_to_naive(day).unwrap_or_default();
    if ns == 0 {
        d.format("%Y-%m-%d").to_string()
    } else {
        format!("{}T{}", d.format("%Y-%m-%d"), clock(ns, ":"))
    }
}

/// 01:02:03.5 or, for a length of time, 01H02M03.5
fn clock(ns: i64, sep: &str) -> String {
    let s = ns / 1_000_000_000;
    let (a, b) = if sep.is_empty() { ("H", "M") } else { (sep, sep) };
    let mut o = format!("{:02}{}{:02}{}{:02}", s / 3600, a, s % 3600 / 60, b, s % 60);
    let f = ns % 1_000_000_000;
    if f > 0 {
        let _ = write!(o, ".{}", format!("{:09}", f).trim_end_matches('0'));
    }
    o
}

/// "$'My Sheet'.A1:$'My Sheet'.B2" without the dollars.
pub(super) fn odf_address(sheet: &str, r: &crate::address::Range) -> String {
    let plain = !sheet.is_empty() && sheet.chars().all(|c| c.is_alphanumeric() || c == '_');
    let s = if plain { sheet.to_string() } else { format!("'{}'", sheet.replace('\'', "''")) };
    let a = |row, col| format!("{}.{}{}", s, crate::address::col_to_letters(col), row + 1);
    if r.r1 == r.r2 && r.c1 == r.c2 { a(r.r1, r.c1) } else { format!("{}:{}", a(r.r1, r.c1), a(r.r2, r.c2)) }
}

/// A rule's value: a number, a text in quotes, or a formula.
fn operand(v: &str) -> String {
    if let Some(f) = v.strip_prefix('=') {
        return excel_to_odf_formula(f).trim_start_matches("of:=").to_string();
    }
    if v.parse::<f64>().is_ok() { v.to_string() } else { format!("\"{}\"", v.replace('"', "\"\"")) }
}

fn quoted(v: &str) -> String {
    match v.strip_prefix('=') {
        Some(_) => operand(v),
        None => format!("\"{}\"", v.replace('"', "\"\"")),
    }
}

fn stop(el: &str, s: &CfStop, color: bool, extra: &str) -> String {
    let (kind, v) = match s.kind {
        CfKind::Min => ("minimum", "0".to_string()),
        CfKind::Max => ("maximum", "0".to_string()),
        CfKind::Auto => (if extra.contains("max") { "auto-maximum" } else { "auto-minimum" }, "0".to_string()),
        CfKind::Number => ("number", s.value.clone()),
        CfKind::Percent => ("percent", s.value.clone()),
        CfKind::Percentile => ("percentile", s.value.clone()),
        CfKind::Formula => ("formula", excel_to_odf_formula(s.value.trim_start_matches('=')).trim_start_matches("of:=").to_string()),
    };
    format!(
        "<calcext:{} calcext:value=\"{}\" calcext:type=\"{}\"{}{}{}/>",
        el,
        esc(&v),
        kind,
        if color { format!(" calcext:color=\"{}\"", hex(s.color)) } else { String::new() },
        if s.at_least { "" } else { " tabula:at-least=\"false\"" },
        extra.trim_end_matches("max")
    )
}

/// A sheet's conditional formats, with the styles they use added to `styles`.
fn cond_formats(sh: &Sheet, styles: &mut Vec<CfFormat>) -> String {
    let mut out = String::new();
    for (i, cf) in crate::condfmt::items(&sh.cond_formats).iter().enumerate() {
        let b = crate::condfmt::base_of(&cf.ranges);
        let tl = crate::address::Range::cell(b.0, b.1);
        let cell = format!("{}{}", crate::address::col_to_letters(b.1), b.0 + 1);
        let area = |r: &crate::address::Range| format!("${}${}:${}${}", crate::address::col_to_letters(r.c1), r.r1 + 1, crate::address::col_to_letters(r.c2), r.r2 + 1);
        let formula = || format!("formula-is({})", excel_to_odf_formula(&crate::condfmt::as_formula(&cf.rule, &cell, &area(&cf.ranges[0])).unwrap_or_default()).trim_start_matches("of:="));
        // what LibreOffice has no word for is said with a formula, and in Tabula's own
        let mut own = String::new();
        let scale = |v: &[CfStop]| format!("<calcext:color-scale tabula:priority=\"{}\">{}</calcext:color-scale>", i, v.iter().map(|s| stop("color-scale-entry", s, true, "")).collect::<String>());
        let cond = match &cf.rule {
            CfRule::CellIs { op, v1, v2 } => match op.as_str() {
                "between" => format!("between({},{})", operand(v1), operand(v2)),
                "not between" => format!("not-between({},{})", operand(v1), operand(v2)),
                "<>" => format!("!={}", operand(v1)),
                op => format!("{}{}", op, operand(v1)),
            },
            CfRule::TextContains(t) => format!("contains-text({})", quoted(t)),
            CfRule::TextNotContains(t) => format!("not-contains-text({})", quoted(t)),
            CfRule::BeginsWith(t) => format!("begins-with({})", quoted(t)),
            CfRule::EndsWith(t) => format!("ends-with({})", quoted(t)),
            CfRule::Duplicate => "duplicate".into(),
            CfRule::Unique => "unique".into(),
            CfRule::Top { n, percent, bottom } => format!("{}-{}({})", if *bottom { "bottom" } else { "top" }, if *percent { "percent" } else { "elements" }, n),
            CfRule::Average { above, equal, std: 0 } => format!("{}{}average", if *above { "above-" } else { "below-" }, if *equal { "equal-" } else { "" }),
            CfRule::Average { above, equal, std } => {
                own = format!(" tabula:average=\"{} {} {}\"", if *above { "above" } else { "below" }, *equal as u8, std);
                formula()
            }
            CfRule::Errors => "is-error".into(),
            CfRule::NoErrors => "is-no-error".into(),
            CfRule::Blanks | CfRule::NoBlanks | CfRule::Formula(_) => formula(),
            _ => String::new(),
        };
        let body = match &cf.rule {
            CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } | CfRule::ColorScale { .. } => scale(&crate::condfmt::scale_stops(&cf.rule)),
            CfRule::DataBar(b) => {
                let mut o = format!("<calcext:data-bar tabula:priority=\"{}\" calcext:max-length=\"100\" calcext:positive-color=\"{}\" calcext:negative-color=\"{}\" calcext:axis-color=\"{}\"", i, hex(b.color), hex(b.neg_color.unwrap_or(b.color)), hex(b.axis_color));
                for (on, a) in [(!b.gradient, " calcext:gradient=\"false\""), (b.axis == 1, " calcext:axis-position=\"middle\""), (b.axis == 2, " calcext:axis-position=\"none\""), (b.neg_color.is_none(), " tabula:negative-same=\"true\""), (!b.show_value, " tabula:show-value=\"false\"")] {
                    if on {
                        o.push_str(a);
                    }
                }
                for (c, a) in [(b.border, "border"), (b.neg_border, "negative-border")] {
                    if let Some(c) = c {
                        let _ = write!(o, " tabula:{}=\"{}\"", a, hex(c));
                    }
                }
                if b.direction > 0 {
                    let _ = write!(o, " tabula:direction=\"{}\"", b.direction);
                }
                o + ">" + &stop("formatting-entry", &b.min, false, "") + &stop("formatting-entry", &b.max, false, "max") + "</calcext:data-bar>"
            }
            CfRule::IconSet { set, stops, reverse, show_value, icons } => format!(
                "<calcext:icon-set tabula:priority=\"{}\" calcext:icon-set-type=\"{}\"{}{}>{}</calcext:icon-set>",
                i,
                esc(set),
                if *reverse { " tabula:reverse=\"true\"" } else { "" },
                icons.as_ref().map(|v| format!(" tabula:icons=\"{}\"", v.iter().map(|x| x.as_ref().map_or("-".into(), |(s, k)| format!("{}/{}", s, k))).collect::<Vec<_>>().join(" "))).unwrap_or_default(),
                stops.iter().enumerate().map(|(k, s)| stop("formatting-entry", s, false, if k == 0 && !show_value { " calcext:show-value=\"false\"" } else { "" })).collect::<String>()
            ),
            _ => {
                let id = styles.iter().position(|s| *s == cf.format).unwrap_or_else(|| {
                    styles.push(cf.format.clone());
                    styles.len() - 1
                });
                let stop = if cf.stop_if_true { " tabula:stop-if-true=\"true\"" } else { "" };
                if let CfRule::Date(p) = &cf.rule {
                    // "last7Days" is "last-7-days" here
                    let mut d = String::new();
                    for c in p.replace('7', "-7-").chars() {
                        if c.is_ascii_uppercase() && !d.ends_with('-') {
                            d.push('-');
                        }
                        d.push(c.to_ascii_lowercase());
                    }
                    format!("<calcext:date-is tabula:priority=\"{}\" calcext:style=\"TabulaRule{}\" calcext:date=\"{}\"{}/>", i, id + 1, d, stop)
                } else {
                    format!(
                        "<calcext:condition tabula:priority=\"{}\" calcext:apply-style-name=\"TabulaRule{}\" calcext:value=\"{}\" calcext:base-cell-address=\"{}\"{}{}/>",
                        i,
                        id + 1,
                        esc(&cond),
                        esc(&odf_address(&sh.name, &tl)),
                        own,
                        stop
                    )
                }
            }
        };
        let _ = write!(out, "<calcext:conditional-format calcext:target-range-address=\"{}\">{}</calcext:conditional-format>", esc(&cf.ranges.iter().map(|r| odf_address(&sh.name, r)).collect::<Vec<_>>().join(" ")), body);
    }
    if out.is_empty() { out } else { format!("<calcext:conditional-formats>{}</calcext:conditional-formats>", out) }
}

/// The named style of a conditional format, holding only what it changes.
fn cond_style(i: usize, f: &CfFormat) -> String {
    let mut o = String::new();
    let mut data = String::new();
    if let Some(n) = &f.num_fmt {
        let name = format!("NR{}", i + 1);
        if let Some(x) = odf_format::style_xml(&name, n) {
            o.push_str(&x);
            data = format!(" style:data-style-name=\"{}\"", name);
        }
    }
    let _ = write!(o, "<style:style style:name=\"TabulaRule{}\" style:family=\"table-cell\" style:parent-style-name=\"Default\"{}>", i + 1, data);
    let mut c = f.fill.map(|c| format!(" fo:background-color=\"{}\"", hex(c))).unwrap_or_default();
    for (b, side) in f.borders.iter().zip(["left", "right", "top", "bottom"]) {
        if b.style != BorderStyle::None {
            let _ = write!(c, " fo:border-{}=\"{}\"", side, border_attr(b));
        }
    }
    let mut t = f.font_color.map(|c| format!(" fo:color=\"{}\"", hex(c))).unwrap_or_default();
    for (on, a) in [(f.bold, " fo:font-weight=\"bold\""), (f.italic, " fo:font-style=\"italic\""), (f.strike, " style:text-line-through-style=\"solid\"")] {
        if on {
            t.push_str(a);
        }
    }
    if f.underline != Underline::None {
        t.push_str(&underline(f.underline));
    }
    for (tag, a) in [("table-cell", c), ("text", t)] {
        if !a.is_empty() {
            let _ = write!(o, "<style:{}-properties{}/>", tag, a);
        }
    }
    o.push_str("</style:style>");
    o
}

/// Names for column and row styles, made as they're needed.
#[derive(Default)]
struct Sizes {
    names: HashMap<(char, u32, bool), String>,
    xml: String,
}

impl Sizes {
    /// `kind` is 'c' for a column, 'r' for a row with a height of its own, 'o' for a row whose
    /// height other programs may work out.
    fn name(&mut self, kind: char, px: f32, brk: bool) -> String {
        let key = (kind, (px * 100.0).round() as u32, brk);
        if let Some(n) = self.names.get(&key) {
            return n.clone();
        }
        let n = format!("{}{}", if kind == 'c' { "co" } else { "ro" }, self.names.len() + 1);
        let brk = if brk { " fo:break-before=\"page\"" } else { " fo:break-before=\"auto\"" };
        let _ = if kind == 'c' {
            write!(self.xml, "<style:style style:name=\"{}\" style:family=\"table-column\"><style:table-column-properties{} style:column-width=\"{:.5}in\"/></style:style>", n, brk, px / 96.0)
        } else {
            write!(self.xml, "<style:style style:name=\"{}\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"{:.5}in\"{} style:use-optimal-row-height=\"{}\"/></style:style>", n, px / 96.0, brk, kind == 'o')
        };
        self.names.insert(key, n.clone());
        n
    }
}

/// Opens and closes nested groups so that `lvl` of them are open.
fn groups(body: &mut String, tag: &str, open: &mut u8, lvl: u8, at: u32, collapsed: &dyn Fn(u8, u32) -> bool) {
    while *open > lvl {
        let _ = write!(body, "</table:table-{}-group>", tag);
        *open -= 1;
    }
    while *open < lvl {
        *open += 1;
        let _ = write!(body, "<table:table-{}-group{}>", tag, if collapsed(*open, at) { " table:display=\"false\"" } else { "" });
    }
}

/// Defined names, as ranges or expressions.
fn names_xml(wb: &Workbook, names: &[crate::names::DefinedName]) -> String {
    if names.is_empty() {
        return String::new();
    }
    let first = wb.sheets.first().map(|s| s.name.as_str()).unwrap_or("");
    let base = esc(&format!("$'{}'.$A$1", first.replace('\'', "''")));
    let mut out = String::from("<table:named-expressions>");
    for d in names {
        let f = excel_to_odf_formula(&crate::tables::to_plain(wb, 0, 0, 0, &d.refers));
        let f = f.trim_start_matches("of:=");
        let own = format!("{}{}", if d.hidden { " tabula:hidden=\"true\"" } else { "" }, if d.comment.is_empty() { String::new() } else { format!(" tabula:comment=\"{}\"", esc(&d.comment)) });
        let cells = matches!(d.ast.as_deref(), Some(crate::formula::Expr::Ref(r)) if !r.invalid && !d.frozen);
        let _ = match f.strip_prefix('[').and_then(|x| x.strip_suffix(']')).filter(|_| cells) {
            Some(a) => write!(out, "<table:named-range table:name=\"{}\" table:base-cell-address=\"{}\" table:cell-range-address=\"{}\"{}/>", esc(&d.name), base, esc(a), own),
            None => write!(out, "<table:named-expression table:name=\"{}\" table:base-cell-address=\"{}\" table:expression=\"{}\"{}/>", esc(&d.name), base, esc(f), own),
        };
    }
    out.push_str("</table:named-expressions>");
    out
}

struct Writer<'a> {
    wb: &'a Workbook,
    names: HashMap<u32, String>,
    /// number formats that are dates, times or percentages, by cell style
    kinds: HashMap<u32, char>,
    /// number format names by cell style
    data: HashMap<u32, String>,
    book_dir: String,
    link_cells: usize,
    /// styles made for merged areas, whose first cell holds the whole frame
    frames: HashMap<(u32, Border, Border), String>,
    frames_xml: String,
    /// text styles for raised and lowered text, which programs only take from the text itself
    scripts: [bool; 2],
    objects: super::ods_charts::Objects,
}

impl Writer<'_> {
    fn attr(&self, id: u32) -> String {
        match self.names.get(&id) {
            Some(n) => format!(" table:style-name=\"{}\"", n),
            None => String::new(),
        }
    }

    /// The style of a merged area's first cell, with the area's right and bottom borders.
    fn frame(&mut self, sh: &Sheet, m: &crate::address::Range, sid: u32) -> String {
        let right = self.wb.style(sh.style_id(m.r1, m.c2)).right;
        let bottom = self.wb.style(sh.style_id(m.r2, m.c1)).bottom;
        let st = self.wb.style(sid);
        if (st.right, st.bottom) == (right, bottom) {
            return self.attr(sid);
        }
        let n = self.frames.len() + 1;
        let (wb, xml) = (self.wb, &mut self.frames_xml);
        let parent = self.names.get(&sid).cloned();
        let name = self.frames.entry((sid, right, bottom)).or_insert_with(|| {
            let name = format!("cm{}", n);
            let st = Style { right, bottom, ..wb.style(sid).clone() };
            // (automatic styles can't be based on one another)
            let data = parent.as_ref().and_then(|_| self.data.get(&sid)).map(|d| format!(" style:data-style-name=\"{}\"", d)).unwrap_or_default();
            let _ = write!(xml, "<style:style style:name=\"{}\" style:family=\"table-cell\" style:parent-style-name=\"Default\"{}>{}</style:style>", name, data, properties(&st, Some(wb.style(0))));
            name
        });
        format!(" table:style-name=\"{}\"", name)
    }

    fn value(&mut self, si: usize, r: u32, c: u32, v: &Value, sid: u32, attrs: &mut String) -> String {
        let shown = |s: &Self| paragraphs(&crate::numfmt::format_value(v, &s.wb.style(sid).num_fmt).text);
        let _ = (si, r, c);
        match v {
            Value::Number(n) => {
                let kind = self.kinds.get(&sid).copied().unwrap_or('n');
                let ns = n * 86_400e9;
                let _ = match kind {
                    'd' if *n >= 1.0 && *n < 2_958_466.0 => write!(attrs, " office:value-type=\"date\" office:date-value=\"{}\" calcext:value-type=\"date\"", date_iso(*n)),
                    'd' | 't' if *n >= 0.0 && *n < 50_000.0 => write!(attrs, " office:value-type=\"time\" office:time-value=\"PT{}S\" calcext:value-type=\"time\"", clock(ns.round() as i64, "")),
                    '%' => write!(attrs, " office:value-type=\"percentage\" office:value=\"{0}\" calcext:value-type=\"percentage\"", n),
                    _ => write!(attrs, " office:value-type=\"float\" office:value=\"{}\" calcext:value-type=\"float\"", n),
                };
                shown(self)
            }
            Value::Bool(b) => {
                let _ = write!(attrs, " office:value-type=\"boolean\" office:boolean-value=\"{}\" calcext:value-type=\"boolean\"", b);
                shown(self)
            }
            Value::Text(t) => {
                attrs.push_str(" office:value-type=\"string\" calcext:value-type=\"string\"");
                match self.wb.style(sid).script {
                    k @ (1 | 2) => {
                        self.scripts[k as usize - 1] = true;
                        paragraphs(t).replace("<text:p>", &format!("<text:p><text:span text:style-name=\"TS{}\">", k)).replace("</text:p>", "</text:span></text:p>")
                    }
                    _ => paragraphs(t),
                }
            }
            Value::Error(e) => {
                attrs.push_str(" office:value-type=\"string\" office:string-value=\"\" calcext:value-type=\"error\"");
                format!("<text:p>{}</text:p>", esc(e.as_str()))
            }
            _ => String::new(),
        }
    }
}

/// OpenDocument has links in text only, not on numbers, formulas or blank cells.
pub fn odf_link_fits(c: Option<&Cell>) -> bool {
    c.is_some_and(|c| c.formula.is_none() && matches!(&c.value, Value::Text(t) if !t.is_empty()))
}

/// Whether every cell with a link is one that can have it.
pub fn odf_links_fit(sh: &Sheet) -> bool {
    sh.links.iter().all(|l| {
        let g = l.range;
        g.rows() as u64 * g.cols() as u64 <= 100_000 && (g.r1..=g.r2).all(|r| (g.c1..=g.c2).all(|c| odf_link_fits(sh.get(r, c)) || sh.merge_at(r, c).is_some_and(|m| (m.r1, m.c1) != (r, c))))
    })
}

fn note_xml(cm: &Comment) -> String {
    format!(
        "<office:annotation{}>{}{}</office:annotation>",
        if cm.visible { " office:display=\"true\"" } else { "" },
        if cm.author.is_empty() { String::new() } else { format!("<dc:creator>{}</dc:creator>", esc(&cm.author)) },
        paragraphs(&cm.text)
    )
}

/// The columns `from..to` of a row, split where the validation rule changes. `areas` are those in
/// the row, from left to right.
fn stretches(areas: &[(crate::address::Range, usize)], from: u32, to: u32) -> Vec<(u32, u32, Option<usize>)> {
    let mut out = vec![];
    let mut at = from;
    for (g, k) in areas {
        let (a, b) = (g.c1.max(at), (g.c2 + 1).min(to));
        if a >= b {
            continue;
        }
        if a > at {
            out.push((at, a, None));
        }
        out.push((a, b, Some(*k)));
        at = b;
    }
    if at < to {
        out.push((at, to, None));
    }
    out
}

fn sheet_xml(w: &mut Writer, si: usize, sizes: &mut Sizes, rules: &mut Vec<CfFormat>, body: &mut String) {
    let wb = w.wb;
    let sh = &wb.sheets[si];
    let _ = write!(body, "<table:table table:name=\"{}\" table:style-name=\"ta{}\"", esc(&sh.name), si + 1);
    if let Some(p) = &sh.print_area {
        let _ = write!(body, " table:print-ranges=\"{}\"", esc(&odf_address(&sh.name, p)));
    }
    if sh.chartsheet {
        body.push_str(" tabula:chart-sheet=\"true\"");
    }
    let (lock, allowed) = crate::protect::sheet_to_odf(sh);
    let _ = write!(body, "{}>{}", lock, allowed);
    let checks = super::rules::areas(&sh.validations);

    // columns: runs that share a width, a style and a state
    let dw = sh.def_col_width.unwrap_or(DEFAULT_COL_WIDTH);
    let cols = sh.col_widths.keys().chain(&sh.hidden_cols).chain(sh.col_outline.keys()).chain(sh.col_styles.keys()).chain(&sh.page.col_breaks).map(|c| c + 1).max().unwrap_or(0).min(MAX_COLS);
    let col_groups = crate::ops::outline_groups(&sh.col_outline);
    let col_shut = |l: u8, at: u32| col_groups.iter().any(|g| g.0 == l && g.1 == at && sh.collapsed_cols.contains(&(g.2 + 1)));
    let key = |c: u32| {
        (
            sh.col_widths.get(&c).copied().unwrap_or(dw),
            sh.hidden_cols.contains(&c),
            sh.col_outline.get(&c).copied().unwrap_or(0),
            sh.col_styles.get(&c).copied().unwrap_or(0),
            c > 0 && sh.page.col_breaks.contains(&c),
        )
    };
    let mut open = 0;
    let mut c = 0;
    while c < MAX_COLS {
        let k = if c < cols { key(c) } else { (dw, false, 0, 0, false) };
        let mut e = c + 1;
        while e < cols && key(e) == k && !k.4 {
            e += 1;
        }
        if c >= cols {
            e = MAX_COLS;
        }
        groups(body, "column", &mut open, k.2, c, &col_shut);
        let _ = write!(body, "<table:table-column table:style-name=\"{}\"", sizes.name('c', k.0, k.4));
        if e - c > 1 {
            let _ = write!(body, " table:number-columns-repeated=\"{}\"", e - c);
        }
        if k.1 {
            body.push_str(" table:visibility=\"collapse\"");
        }
        let _ = write!(body, " table:default-cell-style-name=\"{}\"/>", w.names.get(&k.3).map(|s| s.as_str()).unwrap_or("Default"));
        c = e;
    }
    groups(body, "column", &mut open, 0, MAX_COLS, &col_shut);

    // rows
    let dh = sh.def_row_height.unwrap_or(DEFAULT_ROW_HEIGHT);
    let rows = sh
        .row_heights
        .keys()
        .chain(&sh.hidden_rows)
        .chain(&sh.filtered_rows)
        .chain(sh.row_outline.keys())
        .chain(sh.row_styles.keys())
        .chain(&sh.page.row_breaks)
        .chain(sh.comments.keys().map(|k| &k.0))
        .chain(sh.charts.iter().map(|c| &c.row))
        .chain(sh.merges.iter().map(|m| &m.r2))
        .map(|r| r + 1)
        // (rules that run on to the bottom of the sheet are left to its last, repeated row)
        .chain(checks.iter().map(|x| if x.0.r2 == MAX_ROWS - 1 { x.0.r1 } else { x.0.r2 + 1 }))
        .max()
        .unwrap_or(0)
        .max(sh.used_extent().0)
        .min(MAX_ROWS);
    let row_groups = crate::ops::outline_groups(&sh.row_outline);
    let row_shut = |l: u8, at: u32| row_groups.iter().any(|g| g.0 == l && g.1 == at && sh.collapsed_rows.contains(&(g.2 + 1)));
    let mut merges = sh.merges.clone();
    merges.sort_by_key(|m| m.r1);
    let mut next_merge = 0;
    let mut live: Vec<crate::address::Range> = vec![];
    let mut spill: Vec<(&(u32, u32), &Value)> = sh.spill.iter().collect();
    spill.sort_by_key(|x| *x.0);
    let mut next_spill = 0;
    let breaks: std::collections::HashSet<u32> = sh.page.row_breaks.iter().copied().collect();
    // identical rows with nothing in them are written once
    let mut idle: Option<(u32, String, u8)> = None;
    let mut open = 0;
    let flush = |body: &mut String, idle: &mut Option<(u32, String, u8)>| {
        if let Some((n, x, _)) = idle.take() {
            body.push_str(&x.replace("@REP@", &if n > 1 { format!(" table:number-rows-repeated=\"{}\"", n) } else { String::new() }));
        }
    };
    let mut next_check = 0;
    let mut checked: Vec<(crate::address::Range, usize)> = vec![];
    let check_attr = |k: usize| format!(" table:content-validation-name=\"{}\"", super::rules::odf_name(si, k));
    for r in 0..rows {
        while next_check < checks.len() && checks[next_check].0.r1 <= r {
            checked.push(checks[next_check]);
            next_check += 1;
            checked.sort_by_key(|x| x.0.c1);
        }
        checked.retain(|x| x.0.r2 >= r);
        while next_merge < merges.len() && merges[next_merge].r1 <= r {
            live.push(merges[next_merge]);
            next_merge += 1;
        }
        live.retain(|m| m.r2 >= r);
        let brk = r > 0 && breaks.contains(&r);
        let name = match sh.row_heights.get(&r) {
            Some(h) => sizes.name('r', *h, brk),
            None => sizes.name(if sh.def_row_height.is_some() { 'r' } else { 'o' }, dh, brk),
        };
        let vis = if sh.hidden_rows.contains(&r) {
            " table:visibility=\"collapse\""
        } else if sh.filtered_rows.contains(&r) {
            " table:visibility=\"filter\""
        } else {
            ""
        };
        let start = format!("<table:table-row table:style-name=\"{}\"{}@REP@>", name, vis);
        let row_style = sh.row_styles.get(&r).copied().filter(|s| *s != 0);
        let lvl = sh.row_outline.get(&r).copied().unwrap_or(0);

        // what's in the row: cells, notes, merged areas and results that spill
        let mut at: Vec<u32> = sh.row_cells(r, 0, MAX_COLS - 1).map(|(k, _)| k.1).collect();
        at.extend(sh.comments.range((r, 0)..(r + 1, 0)).map(|x| x.0.1));
        at.extend(sh.charts.iter().filter(|c| c.row == r).map(|c| c.col));
        for m in &live {
            at.extend(m.c1..=m.c2);
        }
        while next_spill < spill.len() && spill[next_spill].0.0 <= r {
            if spill[next_spill].0.0 == r {
                at.push(spill[next_spill].0.1);
            }
            next_spill += 1;
        }
        at.sort_unstable();
        at.dedup();
        let mut cells = String::new();
        // cells written alike, one after another
        let mut run: Option<(String, u32)> = None;
        let put = |cells: &mut String, run: &mut Option<(String, u32)>, x: String, n: u32| {
            if let Some(q) = run {
                if q.0 == x {
                    q.1 += n;
                    return;
                }
                let (x, n) = run.take().unwrap();
                cells.push_str(&x.replacen("@REP@", &if n > 1 { format!(" table:number-columns-repeated=\"{}\"", n) } else { String::new() }, 1));
            }
            *run = Some((x, n));
        };
        let gap_style = row_style.map(|s| w.attr(s)).unwrap_or_default();
        // blank cells, in stretches with the same validation
        let gap = |cells: &mut String, run: &mut Option<(String, u32)>, from: u32, to: u32| {
            for (a, b, k) in stretches(&checked, from, to) {
                put(cells, run, format!("<table:table-cell{}{}@REP@/>", gap_style, k.map(check_attr).unwrap_or_default()), b - a);
            }
        };
        let mut col = 0;
        for c in at {
            if c > col {
                gap(&mut cells, &mut run, col, c);
            }
            col = c + 1;
            let merge = live.iter().find(|m| m.contains(r, c)).copied();
            let covered = merge.is_some_and(|m| (m.r1, m.c1) != (r, c));
            let cell = sh.get(r, c);
            let sid = sh.style_id(r, c);
            // (LibreOffice only looks to the column for blank cells)
            let own = Some(sid).filter(|s| *s != 0);
            let mut attrs = own.map(|s| w.attr(s)).unwrap_or_default();
            if let Some(m) = merge.filter(|_| !covered) {
                attrs = w.frame(sh, &m, sid);
                let _ = write!(attrs, " table:number-columns-spanned=\"{}\" table:number-rows-spanned=\"{}\"", m.cols(), m.rows());
            }
            if let Some(x) = checked.iter().find(|x| x.0.contains(r, c)) {
                attrs.push_str(&check_attr(x.1));
            }
            if let Some((n, k)) = sh.spill_src.get(&(r, c)).filter(|s| s.0 * s.1 > 1) {
                let _ = write!(attrs, " table:number-matrix-columns-spanned=\"{}\" table:number-matrix-rows-spanned=\"{}\"", k, n);
            }
            if let Some(f) = cell.and_then(|x| x.formula.as_ref()).map(|f| crate::tables::to_plain(wb, si, r, c, f)) {
                let f = &*f;
                if !crate::links::has_external(f) {
                    let _ = write!(attrs, " table:formula=\"{}\"", esc(&excel_to_odf_formula(f)));
                } else if f.contains("[") && !f.contains("/[") && w.book_dir.is_empty() {
                    // a link by name alone, with no folder to look in
                    w.link_cells += 1;
                } else {
                    let _ = write!(attrs, " table:formula=\"{}\"", esc(&excel_to_odf_formula(f).replace("'file://", if f.contains("/[") { "'file://" } else { &w.book_dir })));
                }
            }
            let empty = Value::Empty;
            let v = sh.spill.get(&(r, c)).or(cell.map(|x| &x.value)).unwrap_or(&empty);
            let mut inner = w.value(si, r, c, v, sid, &mut attrs);
            if let Some(l) = sh.link_at(r, c).filter(|_| odf_link_fits(cell)) {
                let to = if l.target.is_empty() { format!("#{}", crate::weblinks::place_to_odf(&l.place)) } else if l.target.starts_with('/') { format!("file://{}", l.address().replace(' ', "%20")) } else { l.address() };
                let tip = if l.tip.is_empty() { String::new() } else { format!(" office:title=\"{}\"", esc(&l.tip)) };
                inner = inner.replace("<text:p>", &format!("<text:p><text:a xlink:href=\"{}\" xlink:type=\"simple\"{}>", esc(&to), tip)).replace("</text:p>", "</text:a></text:p>");
            }
            let mut note = sh.comments.get(&(r, c)).map(note_xml).unwrap_or_default();
            for ch in sh.charts.iter().filter(|x| (x.row, x.col) == (r, c)) {
                note.push_str(&w.objects.frame(wb, ch));
            }
            let tag = if covered { "covered-table-cell" } else { "table-cell" };
            if inner.is_empty() && note.is_empty() {
                put(&mut cells, &mut run, format!("<table:{}{}@REP@/>", tag, attrs), 1);
            } else {
                // (its own text may hold the marker, so this one is never repeated)
                put(&mut cells, &mut run, String::new(), 0);
                run = None;
                let _ = write!(cells, "<table:{0}{1}>{2}{3}</table:{0}>", tag, attrs, note, inner);
            }
        }
        // (every column has to be mentioned for LibreOffice to give blank cells their format)
        if col < MAX_COLS {
            gap(&mut cells, &mut run, col, MAX_COLS);
        }
        put(&mut cells, &mut run, String::new(), 0);

        let is_idle = !cells.contains("</") && !cells.contains(" table:formula=") && !cells.contains("-spanned=");
        if is_idle {
            let x = format!("{}{}</table:table-row>", start, cells);
            match &mut idle {
                Some(q) if q.1 == x && q.2 == lvl && !brk && !(lvl > 0 && row_groups.iter().any(|g| g.1 == r)) => q.0 += 1,
                _ => {
                    flush(body, &mut idle);
                    groups(body, "row", &mut open, lvl, r, &row_shut);
                    idle = Some((1, x, lvl));
                }
            }
            continue;
        }
        flush(body, &mut idle);
        groups(body, "row", &mut open, lvl, r, &row_shut);
        body.push_str(&start.replace("@REP@", ""));
        body.push_str(&cells);
        body.push_str("</table:table-row>");
    }
    flush(body, &mut idle);
    groups(body, "row", &mut open, 0, rows, &row_shut);
    if rows < MAX_ROWS {
        let name = sizes.name(if sh.def_row_height.is_some() { 'r' } else { 'o' }, dh, false);
        let _ = write!(body, "<table:table-row table:style-name=\"{}\" table:number-rows-repeated=\"{}\">", name, MAX_ROWS - rows);
        let mut below: Vec<_> = checks.iter().filter(|x| x.0.r2 == MAX_ROWS - 1).copied().collect();
        below.sort_by_key(|x| x.0.c1);
        for (a, b, k) in stretches(&below, 0, MAX_COLS) {
            let _ = write!(body, "<table:table-cell{} table:number-columns-repeated=\"{}\"/>", k.map(check_attr).unwrap_or_default(), b - a);
        }
        body.push_str("</table:table-row>");
    }
    body.push_str(&names_xml(w.wb, &sh.names));
    body.push_str(&cond_formats(sh, rules));
    body.push_str("</table:table>");
}

/// The sheet's page: paper, margins, scale and the page number at the foot.
fn page_xml(i: usize, p: &PageSetup) -> (String, String) {
    let (w, h) = p.paper.size_pt();
    let (w, h) = if p.landscape { (h, w) } else { (w, h) };
    let scale = match p.fit {
        FitMode::None => format!("style:scale-to=\"{}%\"", p.scale),
        FitMode::OnePage => "style:scale-to-X=\"1\" style:scale-to-Y=\"1\"".into(),
        FitMode::AllColumns => "style:scale-to-X=\"1\" style:scale-to-Y=\"0\"".into(),
        FitMode::AllRows => "style:scale-to-X=\"0\" style:scale-to-Y=\"1\"".into(),
    };
    let mut print = "charts drawings objects zero-values".to_string();
    if p.gridlines {
        print.push_str(" grid");
    }
    if p.headings {
        print.push_str(" headers");
    }
    let layout = format!(
        "<style:page-layout style:name=\"pm{}\"><style:page-layout-properties fo:page-width=\"{:.3}in\" fo:page-height=\"{:.3}in\" style:print-orientation=\"{}\" fo:margin-top=\"{}in\" fo:margin-bottom=\"{}in\" fo:margin-left=\"{}in\" fo:margin-right=\"{}in\" {} style:print=\"{}\"{}/></style:page-layout>",
        i,
        w / 72.0,
        h / 72.0,
        if p.landscape { "landscape" } else { "portrait" },
        p.margins[0],
        p.margins[1],
        p.margins[2],
        p.margins[3],
        scale,
        print,
        if p.center_h { " style:table-centering=\"horizontal\"" } else { "" }
    );
    let foot = if p.page_numbers { "<style:footer><text:p>Page <text:page-number>1</text:page-number></text:p></style:footer>" } else { "<style:footer style:display=\"false\"/>" };
    (layout, format!("<style:master-page style:name=\"mp{0}\" style:display-name=\"PageStyle{0}\" style:page-layout-name=\"pm{0}\"><style:header style:display=\"false\"/>{1}</style:master-page>", i, foot))
}

const NS: &str = r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:tableooo="http://openoffice.org/2009/table" xmlns:tabula="urn:tabula:format:1.0" office:version="1.3""#;

pub fn write(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let mut link_cells = 0;
    // the styles in use, each number format once
    let mut used: Vec<u32> = wb.sheets.iter().flat_map(|s| s.cells.values().map(|c| c.style).chain(s.col_styles.values().copied()).chain(s.row_styles.values().copied())).collect();
    used.sort_unstable();
    used.dedup();
    let def = wb.style(0).clone();
    let mut auto = String::new();
    let mut formats: HashMap<(String, bool), String> = HashMap::new();
    let mut data = |fmt: &str, fixed: bool, out: &mut String| -> Option<String> {
        if let Some(n) = formats.get(&(fmt.to_string(), fixed)) {
            return Some(n.clone());
        }
        let name = format!("N{}", 100 + formats.len());
        let mut x = odf_format::style_xml(&name, fmt)?;
        if !fixed && fmt == super::xlsx::short_date() {
            // follows the region of whoever opens it
            x = x.replacen("<number:date-style ", "<number:date-style number:automatic-order=\"true\" ", 1);
        }
        out.push_str(&x);
        formats.insert((fmt.to_string(), fixed), name.clone());
        Some(name)
    };
    let mut common = String::new();
    let def_data = data(&def.num_fmt, def.fixed_date, &mut common).map(|n| format!(" style:data-style-name=\"{}\"", n)).unwrap_or_default();
    let mut w = Writer { wb, names: HashMap::new(), kinds: HashMap::new(), data: HashMap::new(), book_dir: String::new(), link_cells: 0, frames: HashMap::new(), frames_xml: String::new(), scripts: [false; 2], objects: Default::default() };
    if let Some(d) = wb.path.as_ref().and_then(|p| p.parent()).filter(|d| d.is_absolute()) {
        w.book_dir = format!("'file://{}/", d.to_string_lossy().replace('%', "%25").replace(' ', "%20").replace('#', "%23").replace('\'', "%27"));
    }
    let mut fonts = std::collections::BTreeSet::from([def.font_name.clone()]);
    // cell styles
    let named = crate::cell_styles::in_file(wb);
    let mut looks: HashMap<std::sync::Arc<str>, (Style, String)> = HashMap::new();
    let mut named_xml = String::new();
    for c in &named {
        let look = c.look(wb);
        let id: String = c.name.chars().enumerate().map(|(i, ch)| if ch.is_alphabetic() || (i > 0 && ch.is_ascii_digit()) { ch.to_string() } else { format!("_{:x}_", ch as u32) }).collect();
        fonts.insert(look.font_name.clone());
        let ds = if (&look.num_fmt, look.fixed_date) == (&def.num_fmt, def.fixed_date) { String::new() } else { format!(" style:data-style-name=\"{}\"", data(&look.num_fmt, look.fixed_date, &mut common).unwrap_or_else(|| "N0".into())) };
        let builtin = c.builtin.map(|b| format!(" tabula:builtin=\"{}\"", b)).unwrap_or_default();
        let _ = write!(named_xml, "<style:style style:name=\"{}\" style:display-name=\"{}\" style:family=\"table-cell\" style:parent-style-name=\"Default\" tabula:includes=\"{}\"{}{}>{}</style:style>", id, esc(&c.name), c.includes.letters(), builtin, ds, properties(&look, Some(&def)));
        looks.insert(c.name.clone(), (look, id));
    }
    for sid in std::iter::once(0).chain(used.iter().copied().filter(|s| *s != 0)) {
        let st = wb.style(sid);
        let lower = st.num_fmt.to_lowercase();
        if crate::numfmt::is_date_format(&st.num_fmt) {
            w.kinds.insert(sid, if lower.contains('d') || lower.contains('y') || (!lower.contains('h') && !lower.contains('s')) { 'd' } else { 't' });
        } else if lower.contains('%') {
            w.kinds.insert(sid, '%');
        }
        if sid == 0 {
            continue;
        }
        fonts.insert(st.font_name.clone());
        let name = format!("ce{}", sid);
        let (def, parent) = st.cell_style.as_ref().and_then(|n| looks.get(n)).map(|l| (&l.0, l.1.as_str())).unwrap_or((&def, "Default"));
        let ds = if (&st.num_fmt, st.fixed_date) == (&def.num_fmt, def.fixed_date) { None } else { Some(data(&st.num_fmt, st.fixed_date, &mut auto).unwrap_or_else(|| "N0".into())) };
        let _ = write!(auto, "<style:style style:name=\"{}\" style:family=\"table-cell\" style:parent-style-name=\"{}\"", name, parent);
        if let Some(d) = ds {
            let _ = write!(auto, " style:data-style-name=\"{}\"", d);
            w.data.insert(sid, d);
        }
        let _ = write!(auto, ">{}</style:style>", properties(st, Some(def)));
        w.names.insert(sid, name);
    }

    let mut sizes = Sizes::default();
    let mut rules = vec![];
    let mut body = String::new();
    let mut db = String::new();
    let (mut layouts, mut masters) = (String::new(), String::new());
    for (i, sh) in wb.sheets.iter().enumerate() {
        let _ = write!(
            auto,
            "<style:style style:name=\"ta{0}\" style:family=\"table\" style:master-page-name=\"mp{0}\"><style:table-properties table:display=\"{1}\" style:writing-mode=\"lr-tb\"{2}/></style:style>",
            i + 1,
            !sh.hidden,
            sh.tab_color.map(|c| format!(" tableooo:tab-color=\"{}\"", hex(c))).unwrap_or_default()
        );
        let (l, m) = page_xml(i + 1, &sh.page);
        layouts.push_str(&l);
        masters.push_str(&m);
        sheet_xml(&mut w, i, &mut sizes, &mut rules, &mut body);
        // the sheet's filter, and its tables as named ranges with theirs
        let mut areas: Vec<(String, AutoFilter, String)> = sh.autofilter.iter().map(|a| (format!("__Anonymous_Sheet_DB__{}", i), a.clone(), " table:display-filter-buttons=\"true\"".to_string())).collect();
        for t in &sh.tables {
            let own = format!(" table:display-filter-buttons=\"{}\" tabula:table=\"{}\"", t.filter.is_some(), esc(&super::xlsx_tables::table_xml(wb, i, t, 1, "")).replace('\n', "&#10;"));
            areas.push((t.name.clone(), t.filter.clone().unwrap_or(AutoFilter { range: t.without_totals(), filters: Default::default() }), own));
        }
        for (db_name, af, buttons) in &areas {
            // filters OpenDocument has no form for
            let own: Vec<String> = af
                .filters
                .iter()
                .filter_map(|(c, f)| match f {
                    ColFilter::Color { cell, color } => Some(format!("{}\tcolor\t{}\t{}", c - af.range.c1, cell, color.map(hex).unwrap_or_default())),
                    ColFilter::Kept { xml, keys } => {
                        let mut k: Vec<&str> = keys.iter().map(|k| k.as_str()).collect();
                        k.sort();
                        Some(format!("{}\tkept\t{}\t{}", c - af.range.c1, xml, k.join("\t")))
                    }
                    _ => None,
                })
                .collect();
            let own = if own.is_empty() { String::new() } else { format!(" tabula:kept-filters=\"{}\"", esc(&own.join("\n")).replace('\n', "&#10;").replace('\t', "&#9;")) };
            let _ = write!(db, "<table:database-range table:name=\"{}\" table:target-range-address=\"{}\"{}{}>", esc(db_name), esc(&odf_address(&sh.name, &af.range)), buttons, own);
            let mut fs: Vec<_> = af.filters.iter().collect();
            fs.sort_by_key(|f| *f.0);
            fs.retain(|f| !matches!(f.1, ColFilter::Kept { .. }));
            if !fs.is_empty() {
                db.push_str("<table:filter><table:filter-and>");
                for (col, f) in fs {
                    let field = col - af.range.c1;
                    match f {
                        ColFilter::Values(set) => {
                            // dates go by their numbers, not by how they're shown
                            let mut days: HashMap<String, Vec<String>> = HashMap::new();
                            for r in af.range.r1 + 1..=af.range.r2 {
                                if let (Some('d'), Some(n)) = (w.kinds.get(&sh.style_id(r, *col)), sh.value(r, *col).as_number_opt().filter(|n| *n >= 1.0)) {
                                    let l = days.entry(crate::ops::filter_key(wb, i, r, *col)).or_default();
                                    let d = date_iso(n).replace('T', " ");
                                    if !l.contains(&d) {
                                        l.push(d);
                                    }
                                }
                            }
                            let mut v: Vec<&String> = set.iter().flat_map(|k| days.get(k).map(|d| d.iter().collect()).unwrap_or_else(|| vec![k])).collect();
                            v.sort();
                            let _ = write!(db, "<table:filter-condition table:field-number=\"{}\" table:value=\"{}\" table:operator=\"=\">", field, esc(v.first().map(|s| s.as_str()).unwrap_or("")));
                            for x in v {
                                let _ = write!(db, "<table:filter-set-item table:value=\"{}\"/>", esc(x));
                            }
                            db.push_str("</table:filter-condition>");
                        }
                        ColFilter::Both { and, first, second } => {
                            if !and {
                                db.push_str("<table:filter-or>");
                            }
                            for (op, value) in [first, second] {
                                let o = super::ods_read::FILTER_OPS.iter().find(|x| x.1 == op).map(|x| x.0).unwrap_or("=");
                                let kind = if value.parse::<f64>().is_ok() { " table:data-type=\"number\"" } else { "" };
                                let _ = write!(db, "<table:filter-condition table:field-number=\"{}\" table:value=\"{}\" table:operator=\"{}\"{}/>", field, esc(value), esc(o), kind);
                            }
                            if !and {
                                db.push_str("</table:filter-or>");
                            }
                        }
                        ColFilter::Color { cell, color } => {
                            let (kind, none) = if *cell { ("background-color", "transparent") } else { ("text-color", "window-font-color") };
                            let _ = write!(db, "<table:filter-condition table:field-number=\"{}\" table:value=\"{}\" table:operator=\"=\" loext:data-type=\"{}\"/>", field, color.map(hex).unwrap_or(none.into()), kind);
                        }
                        ColFilter::Kept { .. } => {}
                        ColFilter::Custom { op, value } => {
                            let o = super::ods_read::FILTER_OPS.iter().find(|x| x.1 == op).map(|x| x.0).unwrap_or("=");
                            let kind = if value.parse::<f64>().is_ok() { " table:data-type=\"number\"" } else { "" };
                            let _ = write!(db, "<table:filter-condition table:field-number=\"{}\" table:value=\"{}\" table:operator=\"{}\"{}/>", field, esc(value), esc(o), kind);
                        }
                    }
                }
                db.push_str("</table:filter-and></table:filter>");
            }
            db.push_str("</table:database-range>");
        }
    }
    auto.push_str(&w.frames_xml);
    for (i, p) in ["super 58%", "sub 58%"].iter().enumerate().filter(|x| w.scripts[x.0]) {
        let _ = write!(auto, "<style:style style:name=\"TS{}\" style:family=\"text\"><style:text-properties style:text-position=\"{}\"/></style:style>", i + 1, p);
    }
    link_cells += w.link_cells;
    let objects = std::mem::take(&mut w.objects);
    auto.push_str(objects.style());
    let faces: String = fonts.iter().map(|f| format!("<style:font-face style:name=\"{0}\" svg:font-family=\"&apos;{0}&apos;\"/>", esc(f))).collect();
    let content = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-content {}><office:font-face-decls>{}</office:font-face-decls><office:automatic-styles>{}{}</office:automatic-styles><office:body><office:spreadsheet{}{}>{}{}{}{}</office:spreadsheet></office:body></office:document-content>",
        NS,
        faces,
        sizes.xml,
        auto,
        crate::protect::book_to_odf(wb),
        wb.theme.as_ref().map(|t| format!(" tabula:theme=\"{}\"", t.colours.iter().map(|c| format!("{:06X}", c)).collect::<Vec<_>>().join(" "))).unwrap_or_default(),
        super::rules::odf_xml(wb),
        body,
        names_xml(wb, &wb.names),
        if db.is_empty() { String::new() } else { format!("<table:database-ranges>{}</table:database-ranges>", db) }
    );
    drop(body);
    let styles = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:document-styles {}><office:font-face-decls>{}</office:font-face-decls><office:styles><style:default-style style:family=\"table-cell\">{}</style:default-style><number:number-style style:name=\"N0\"><number:number number:min-integer-digits=\"1\"/></number:number-style>{}<style:style style:name=\"Default\" style:family=\"table-cell\"{}>{}</style:style>{}{}</office:styles><office:automatic-styles>{}</office:automatic-styles><office:master-styles>{}</office:master-styles></office:document-styles>",
        NS,
        faces,
        properties(&Style { font_name: def.font_name.clone(), font_size: def.font_size, ..Default::default() }, None),
        common,
        def_data,
        properties(&def, None),
        named_xml,
        rules.iter().enumerate().map(|(i, f)| cond_style(i, f)).collect::<String>(),
        layouts,
        masters
    );
    // settings.xml: zoom, gridlines and frozen panes
    let mut cfg = String::new();
    let item = |n: &str, t: &str, v: String| format!("<config:config-item config:name=\"{}\" config:type=\"{}\">{}</config:config-item>", n, t, v);
    for sh in &wb.sheets {
        let split = |n: u32| if n > 0 { "2".to_string() } else { "0".to_string() };
        let part = match (sh.freeze_rows > 0, sh.freeze_cols > 0) {
            (true, true) => 3,
            (false, true) => 1,
            _ => 2,
        };
        let _ = write!(
            cfg,
            "<config:config-item-map-entry config:name=\"{}\">{}{}{}{}{}{}{}{}{}{}{}{}{}{}{}</config:config-item-map-entry>",
            esc(&sh.name),
            item("CursorPositionX", "int", sh.cursor.1.to_string()),
            item("CursorPositionY", "int", sh.cursor.0.to_string()),
            item("HorizontalSplitMode", "short", split(sh.freeze_cols)),
            item("VerticalSplitMode", "short", split(sh.freeze_rows)),
            item("HorizontalSplitPosition", "int", sh.freeze_cols.to_string()),
            item("VerticalSplitPosition", "int", sh.freeze_rows.to_string()),
            item("ActiveSplitRange", "short", part.to_string()),
            item("PositionLeft", "int", "0".into()),
            item("PositionRight", "int", sh.freeze_cols.to_string()),
            item("PositionTop", "int", "0".into()),
            item("PositionBottom", "int", sh.freeze_rows.to_string()),
            item("ZoomType", "short", "0".into()),
            item("ZoomValue", "int", ((sh.zoom * 100.0).round() as i32).to_string()),
            item("ShowGrid", "boolean", sh.show_gridlines.to_string()),
            item("PageViewZoomValue", "int", "60".into()),
        );
    }
    let active = wb.sheets.get(wb.active).map(|s| item("ActiveTable", "string", esc(&s.name))).unwrap_or_default();
    let settings = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item config:name="ViewId" config:type="string">view1</config:config-item><config:config-item-map-named config:name="Tables">{}</config:config-item-map-named>{}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>"#,
        cfg, active
    );
    let manifest = r#"<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>"#;
    let manifest = manifest.replace("</manifest:manifest>", &format!("{}</manifest:manifest>", objects.manifest()));
    let mut docs: Vec<(String, &str)> = vec![];
    let object_styles = super::ods_charts::styles_doc();
    for (i, d) in objects.docs.iter().enumerate() {
        docs.push((format!("Object {}/content.xml", i + 1), d));
        docs.push((format!("Object {}/styles.xml", i + 1), &object_styles));
    }
    let pm = super::pivots_meta(wb);
    let user = if pm.is_empty() { String::new() } else { format!("<meta:user-defined meta:name=\"{}\" meta:value-type=\"string\">{}</meta:user-defined>", super::PIVOT_PROP, esc(&pm).replace('\n', "&#10;")) };
    let sm = super::slicers_meta(wb);
    let user = if sm.is_empty() { user } else { format!("{}<meta:user-defined meta:name=\"{}\" meta:value-type=\"string\">{}</meta:user-defined>", user, super::SLICER_PROP, esc(&sm).replace('\n', "&#10;")) };
    let meta = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3"><office:meta><meta:generator>Tabula/{}</meta:generator>{}</office:meta></office:document-meta>"#,
        env!("CARGO_PKG_VERSION"),
        user
    );

    let file = std::fs::File::create(path).map_err(|e| e.to_string())?;
    let mut z = zip::ZipWriter::new(std::io::BufWriter::new(file));
    let stored = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let deflated = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    let ze = |e: zip::result::ZipError| e.to_string();
    z.start_file("mimetype", stored).map_err(ze)?;
    z.write_all(b"application/vnd.oasis.opendocument.spreadsheet").map_err(|e| e.to_string())?;
    for (name, data) in [("content.xml", content.as_str()), ("styles.xml", styles.as_str()), ("settings.xml", settings.as_str()), ("meta.xml", meta.as_str()), ("META-INF/manifest.xml", manifest.as_str())].into_iter().chain(docs.iter().map(|d| (d.0.as_str(), d.1))) {
        z.start_file(name, deflated).map_err(ze)?;
        z.write_all(data.as_bytes()).map_err(|e| e.to_string())?;
    }
    z.finish().map_err(ze)?.flush().map_err(|e| e.to_string())?;
    let mut notes = super::losses(wb, "ods");
    if link_cells > 0 {
        notes.push(format!("the links in {} cell(s), saved as their current values", link_cells));
    }
    Ok(notes)
}
