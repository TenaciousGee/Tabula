//! OpenDocument Spreadsheet (.ods): read via calamine, write natively (zip + content.xml).

use super::{excel_to_odf_formula, odf_to_excel_formula};
use crate::value::{Value, XlError};
use crate::workbook::{Comment};
use crate::workbook::*;
use calamine::{Data, Reader, open_workbook_auto};
use std::collections::HashMap;
use std::fmt::Write as _;
use std::io::Write;
use std::path::Path;

/// Shared calamine reader for ODS and XLS (values, formulas, date detection).
pub fn read_calamine(path: &Path, odf: bool) -> Result<Workbook, String> {
    let mut book = open_workbook_auto(path).map_err(|e| format!("Could not open file: {}", e))?;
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
                    let text = if odf || f.starts_with("of:") { odf_to_excel_formula(f) } else { f.strip_prefix('=').unwrap_or(f).to_string() };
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
    let mut wb = read_calamine(path, true)?;
    if let Some(meta) = read_meta_property(path, super::PIVOT_PROP) {
        super::apply_pivots_meta(&mut wb, &meta);
    }
    read_annotations(path, &mut wb);
    Ok(wb)
}

/// Cell notes (office:annotation) from content.xml, placed by counting rows and cells.
fn read_annotations(path: &Path, wb: &mut Workbook) {
    use std::io::Read;
    let Ok(f) = std::fs::File::open(path) else { return };
    let Ok(mut z) = zip::ZipArchive::new(f) else { return };
    let mut xml = String::new();
    if z.by_name("content.xml").ok().map(|mut e| e.read_to_string(&mut xml).is_ok()) != Some(true) {
        return;
    }
    let re = regex::Regex::new(r"<(/?)(table:table|table:table-row|table:table-cell|table:covered-table-cell|office:annotation)([\s>/])").unwrap();
    let rep = |tag: &str, a: &str| -> u32 {
        regex::Regex::new(&format!(r#"{}="(\d+)""#, a)).unwrap().captures(tag).and_then(|c| c[1].parse().ok()).unwrap_or(1)
    };
    let unx = |s: &str| s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'").replace("&amp;", "&");
    let mut sheet: i64 = -1;
    let (mut row, mut col) = (0u32, 0u32);
    let mut row_rep = 1u32;
    let mut cell_rep = 1u32;
    let mut cell_col = 0u32;
    let mut pos = 0;
    while let Some(m) = re.captures_at(&xml, pos) {
        let whole = m.get(0).unwrap();
        let close = &m[1] == "/";
        let name = m[2].to_string();
        let tag_end = xml[whole.start()..].find('>').map(|i| whole.start() + i + 1).unwrap_or(xml.len());
        let tag = &xml[whole.start()..tag_end];
        let selfclose = tag.ends_with("/>");
        pos = tag_end;
        match (name.as_str(), close) {
            ("table:table", false) => {
                sheet += 1;
                row = 0;
            }
            ("table:table-row", false) => {
                col = 0;
                row_rep = rep(tag, "table:number-rows-repeated");
                if selfclose {
                    row += row_rep;
                }
            }
            ("table:table-row", true) => row += row_rep,
            ("table:table-cell" | "table:covered-table-cell", false) => {
                cell_rep = rep(tag, "table:number-columns-repeated");
                cell_col = col;
                if selfclose {
                    col += cell_rep;
                }
            }
            ("table:table-cell" | "table:covered-table-cell", true) => col += cell_rep,
            ("office:annotation", false) => {
                let end = xml[pos..].find("</office:annotation>").map(|i| pos + i).unwrap_or(pos);
                let body = &xml[pos..end];
                let author = regex::Regex::new(r"(?s)<dc:creator>(.*?)</dc:creator>").unwrap().captures(body).map(|c| unx(&c[1])).unwrap_or_default();
                let paras: Vec<String> = regex::Regex::new(r"(?s)<text:p[^>]*>(.*?)</text:p>|<text:p[^>]*/>").unwrap().captures_iter(body).map(|c| unx(&regex::Regex::new(r"<[^>]+>").unwrap().replace_all(c.get(1).map(|x| x.as_str()).unwrap_or(""), ""))).collect();
                let visible = tag.contains("office:display=\"true\"");
                if let Some(sh) = usize::try_from(sheet).ok().and_then(|s| wb.sheets.get_mut(s)) {
                    sh.comments.insert((row, cell_col), Comment { author, text: paras.join("\n"), visible });
                }
                pos = end + "</office:annotation>".len();
            }
            _ => {}
        }
    }
}

fn read_meta_property(path: &Path, name: &str) -> Option<String> {
    use std::io::Read;
    let f = std::fs::File::open(path).ok()?;
    let mut z = zip::ZipArchive::new(f).ok()?;
    let mut xml = String::new();
    z.by_name("meta.xml").ok()?.read_to_string(&mut xml).ok()?;
    let re = regex::Regex::new(r#"(?s)<meta:user-defined\s[^>]*meta:name="([^"]*)"[^>]*>(.*?)</meta:user-defined>"#).ok()?;
    re.captures_iter(&xml).find(|c| &c[1] == name).map(|c| c[2].replace("&#10;", "\n").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'").replace("&amp;", "&"))
}

// ---------------------------------------------------------------------------
// Writer
// ---------------------------------------------------------------------------

fn esc(s: &str) -> String {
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

fn hex(c: u32) -> String {
    format!("#{:06x}", c)
}

fn border_attr(b: &Border) -> String {
    if b.style == BorderStyle::None {
        return "none".into();
    }
    let kind = match b.style {
        BorderStyle::Dashed => "dashed",
        BorderStyle::Dotted => "dotted",
        BorderStyle::Double => "double",
        _ => "solid",
    };
    let w = match b.style {
        BorderStyle::Medium => "1.75pt",
        BorderStyle::Thick | BorderStyle::Double => "2.5pt",
        _ => "0.74pt",
    };
    format!("{} {} {}", w, kind, hex(b.color))
}

/// Convert an Excel number format into an ODF data style body. Returns (element xml).
fn data_style(name: &str, fmt: &str) -> Option<String> {
    if fmt.eq_ignore_ascii_case("general") {
        return None;
    }
    if fmt == "@" {
        return Some(format!("<number:text-style style:name=\"{}\"><number:text-content/></number:text-style>", name));
    }
    let first = fmt.split(';').next().unwrap_or(fmt);
    let red_neg = fmt.split(';').nth(1).map(|s| s.to_ascii_lowercase().contains("[red]")).unwrap_or(false);
    let clean: String = {
        // strip quoted text, brackets
        let mut s = String::new();
        let mut in_q = false;
        let mut in_b = false;
        for ch in first.chars() {
            match ch {
                '"' => in_q = !in_q,
                '[' if !in_q => in_b = true,
                ']' if !in_q => in_b = false,
                _ if in_q || in_b => {}
                '_' | '*' | '\\' => {}
                _ => s.push(ch),
            }
        }
        s
    };
    let lower = clean.to_ascii_lowercase();
    let is_date = lower.chars().any(|c| matches!(c, 'd' | 'y' | 'h' | 's')) || (lower.contains('m') && !lower.contains('0') && !lower.contains('#'));
    if is_date {
        let mut body = String::new();
        let ch: Vec<char> = lower.chars().collect();
        let mut i = 0;
        let mut seen_h = false;
        let mut lit = String::new();
        let flush = |lit: &mut String, body: &mut String| {
            if !lit.is_empty() {
                let _ = write!(body, "<number:text>{}</number:text>", esc(lit));
                lit.clear();
            }
        };
        while i < ch.len() {
            let c = ch[i];
            let mut j = i;
            while j < ch.len() && ch[j] == c {
                j += 1;
            }
            let n = j - i;
            match c {
                'd' => {
                    flush(&mut lit, &mut body);
                    body.push_str(match n {
                        1 => "<number:day/>",
                        2 => "<number:day number:style=\"long\"/>",
                        3 => "<number:day-of-week/>",
                        _ => "<number:day-of-week number:style=\"long\"/>",
                    });
                }
                'm' => {
                    flush(&mut lit, &mut body);
                    let next_s = ch[j..].iter().find(|x| x.is_alphabetic()).map(|x| *x == 's').unwrap_or(false);
                    if (seen_h || next_s) && n <= 2 {
                        body.push_str(if n == 2 { "<number:minutes number:style=\"long\"/>" } else { "<number:minutes/>" });
                    } else {
                        body.push_str(match n {
                            1 => "<number:month/>",
                            2 => "<number:month number:style=\"long\"/>",
                            3 => "<number:month number:textual=\"true\"/>",
                            _ => "<number:month number:style=\"long\" number:textual=\"true\"/>",
                        });
                    }
                }
                'y' => {
                    flush(&mut lit, &mut body);
                    body.push_str(if n <= 2 { "<number:year/>" } else { "<number:year number:style=\"long\"/>" });
                }
                'h' => {
                    flush(&mut lit, &mut body);
                    seen_h = true;
                    body.push_str(if n >= 2 { "<number:hours number:style=\"long\"/>" } else { "<number:hours/>" });
                }
                's' => {
                    flush(&mut lit, &mut body);
                    body.push_str(if n >= 2 { "<number:seconds number:style=\"long\"/>" } else { "<number:seconds/>" });
                }
                'a' if lower[i..].starts_with("am/pm") => {
                    flush(&mut lit, &mut body);
                    body.push_str("<number:am-pm/>");
                    i += 5;
                    continue;
                }
                _ => {
                    for _ in 0..n {
                        lit.push(first.chars().nth(i).unwrap_or(c));
                    }
                }
            }
            i = j;
        }
        flush(&mut lit, &mut body);
        return Some(format!("<number:date-style style:name=\"{}\">{}</number:date-style>", name, body));
    }
    let decimals = clean.split_once('.').map(|(_, d)| d.chars().take_while(|c| matches!(c, '0' | '#')).filter(|c| *c == '0').count()).unwrap_or(0);
    let grouping = clean.contains(',') && clean.find(',').map(|p| clean[p..].contains(['0', '#'])).unwrap_or(false);
    let int_part = clean.split('.').next().unwrap_or("");
    let min_int = int_part.chars().filter(|c| *c == '0').count().max(if int_part.contains('0') { 1 } else { 0 });
    let num_el = format!(
        "<number:number number:decimal-places=\"{}\" number:min-decimal-places=\"{}\" number:min-integer-digits=\"{}\"{}/>",
        decimals,
        decimals,
        min_int,
        if grouping { " number:grouping=\"true\"" } else { "" }
    );
    let (tag, pre, post) = if clean.contains('%') {
        ("number:percentage-style", String::new(), "<number:text>%</number:text>".to_string())
    } else if let Some(sym) = ["£", "$", "€", "¥"].iter().find(|s| first.contains(**s)) {
        ("number:currency-style", format!("<number:currency-symbol>{}</number:currency-symbol>", sym), String::new())
    } else if lower.contains('e') {
        ("number:number-style", String::new(), String::new())
    } else {
        ("number:number-style", String::new(), String::new())
    };
    let num_el = if lower.contains("e+") || lower.contains("e-") {
        format!("<number:scientific-number number:decimal-places=\"{}\" number:min-integer-digits=\"1\" number:min-exponent-digits=\"2\"/>", decimals)
    } else {
        num_el
    };
    let mut out = String::new();
    if red_neg {
        let _ = write!(out, "<{tag} style:name=\"{name}P0\" style:volatile=\"true\">{pre}{num_el}{post}</{tag}>");
        let _ = write!(
            out,
            "<{tag} style:name=\"{name}\"><style:text-properties fo:color=\"#ff0000\"/><number:text>-</number:text>{pre}{num_el}{post}<style:map style:condition=\"value()&gt;=0\" style:apply-style-name=\"{name}P0\"/></{tag}>"
        );
    } else {
        let _ = write!(out, "<{tag} style:name=\"{name}\">{pre}{num_el}{post}</{tag}>");
    }
    Some(out)
}

fn date_iso(serial: f64) -> String {
    let d = crate::numfmt::serial_to_naive(serial).unwrap_or_default();
    let secs = ((serial.fract()) * 86400.0).round() as i64;
    if secs == 0 {
        d.format("%Y-%m-%d").to_string()
    } else {
        format!("{}T{:02}:{:02}:{:02}", d.format("%Y-%m-%d"), secs / 3600, (secs % 3600) / 60, secs % 60)
    }
}

pub fn write(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let mut warnings = Vec::new();
    let mut auto = String::new();
    // data styles + cell styles
    let mut cell_style_names: HashMap<u32, String> = HashMap::new();
    let mut used_styles: Vec<u32> = wb.sheets.iter().flat_map(|s| s.cells.values().map(|c| c.style)).collect();
    used_styles.sort();
    used_styles.dedup();
    for sid in used_styles {
        if sid == 0 {
            continue;
        }
        let st = wb.style(sid);
        let ds_name = format!("N{}", sid);
        let ds = data_style(&ds_name, &st.num_fmt);
        if let Some(d) = &ds {
            auto.push_str(d);
        }
        let name = format!("ce{}", sid);
        let _ = write!(auto, "<style:style style:name=\"{}\" style:family=\"table-cell\" style:parent-style-name=\"Default\"", name);
        if ds.is_some() {
            let _ = write!(auto, " style:data-style-name=\"{}\"", ds_name);
        }
        auto.push('>');
        let mut tcp = String::new();
        if let Some(f) = st.fill {
            let _ = write!(tcp, " fo:background-color=\"{}\"", hex(f));
        }
        for (b, side) in [(&st.left, "left"), (&st.right, "right"), (&st.top, "top"), (&st.bottom, "bottom")] {
            if b.style != BorderStyle::None {
                let _ = write!(tcp, " fo:border-{}=\"{}\"", side, border_attr(b));
            }
        }
        if st.wrap {
            tcp.push_str(" fo:wrap-option=\"wrap\"");
        }
        match st.v_align {
            VAlign::Top => tcp.push_str(" style:vertical-align=\"top\""),
            VAlign::Center => tcp.push_str(" style:vertical-align=\"middle\""),
            VAlign::Bottom => {}
        }
        if st.rotation != 0 {
            let _ = write!(tcp, " style:rotation-angle=\"{}\"", st.rotation);
        }
        if !tcp.is_empty() {
            let _ = write!(auto, "<style:table-cell-properties{}/>", tcp);
        }
        let ta = match st.h_align {
            HAlign::Left => Some("start"),
            HAlign::Center | HAlign::CenterAcross => Some("center"),
            HAlign::Right => Some("end"),
            HAlign::Justify => Some("justify"),
            _ => None,
        };
        if ta.is_some() || st.indent > 0 {
            auto.push_str("<style:paragraph-properties");
            if let Some(t) = ta {
                let _ = write!(auto, " fo:text-align=\"{}\"", t);
            }
            if st.indent > 0 {
                let _ = write!(auto, " fo:margin-left=\"{}pt\"", st.indent as f32 * 9.0);
            }
            auto.push_str("/>");
        }
        let mut tp = String::new();
        if st.bold {
            tp.push_str(" fo:font-weight=\"bold\"");
        }
        if st.italic {
            tp.push_str(" fo:font-style=\"italic\"");
        }
        if st.underline != Underline::None {
            tp.push_str(" style:text-underline-style=\"solid\" style:text-underline-width=\"auto\" style:text-underline-color=\"font-color\"");
            if matches!(st.underline, Underline::Double | Underline::DoubleAccounting) {
                tp.push_str(" style:text-underline-type=\"double\"");
            }
        }
        if st.strike {
            tp.push_str(" style:text-line-through-style=\"solid\"");
        }
        if let Some(c) = st.font_color {
            let _ = write!(tp, " fo:color=\"{}\"", hex(c));
        }
        if st.font_size != 110 {
            let _ = write!(tp, " fo:font-size=\"{}pt\"", st.font_size as f32 / 10.0);
        }
        if st.font_name != DEFAULT_FONT {
            let _ = write!(tp, " style:font-name=\"{}\" fo:font-family=\"{}\"", esc(&st.font_name), esc(&st.font_name));
        }
        if st.script == 1 {
            tp.push_str(" style:text-position=\"super 58%\"");
        } else if st.script == 2 {
            tp.push_str(" style:text-position=\"sub 58%\"");
        }
        if !tp.is_empty() {
            let _ = write!(auto, "<style:text-properties{}/>", tp);
        }
        auto.push_str("</style:style>");
        cell_style_names.insert(sid, name);
    }
    // column / row styles
    let mut col_style_ids: HashMap<u32, String> = HashMap::new();
    let mut row_style_ids: HashMap<u32, String> = HashMap::new();
    let px_to_in = |px: f32| px / 96.0;
    let _ = write!(auto, "<style:style style:name=\"coD\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"{:.4}in\"/></style:style>", px_to_in(DEFAULT_COL_WIDTH));
    let _ = write!(auto, "<style:style style:name=\"roD\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"{:.4}in\" style:use-optimal-row-height=\"true\"/></style:style>", px_to_in(DEFAULT_ROW_HEIGHT));
    let mut widths: Vec<u32> = wb.sheets.iter().flat_map(|s| s.col_widths.values().map(|w| *w as u32)).collect();
    widths.sort();
    widths.dedup();
    for w in widths {
        let n = format!("co{}", w);
        let _ = write!(auto, "<style:style style:name=\"{}\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"{:.4}in\"/></style:style>", n, px_to_in(w as f32));
        col_style_ids.insert(w, n);
    }
    let mut heights: Vec<u32> = wb.sheets.iter().flat_map(|s| s.row_heights.values().map(|h| *h as u32)).collect();
    heights.sort();
    heights.dedup();
    for h in heights {
        let n = format!("ro{}", h);
        let _ = write!(auto, "<style:style style:name=\"{}\" style:family=\"table-row\"><style:table-row-properties style:row-height=\"{:.4}in\" style:use-optimal-row-height=\"false\"/></style:style>", n, px_to_in(h as f32));
        row_style_ids.insert(h, n);
    }

    auto.push_str("<style:style style:name=\"taShown\" style:family=\"table\"><style:table-properties table:display=\"true\"/></style:style><style:style style:name=\"taHidden\" style:family=\"table\"><style:table-properties table:display=\"false\"/></style:style>");
    let mut body = String::new();
    let mut db_ranges = String::new();
    let mut link_cells = 0usize;
    for (si, sh) in wb.sheets.iter().enumerate() {
        if sh.hidden {
            let _ = write!(body, "<table:table table:name=\"{}\" table:style-name=\"taHidden\">", esc(&sh.name));
        } else {
            let _ = write!(body, "<table:table table:name=\"{}\" table:style-name=\"taShown\">", esc(&sh.name));
        }
        let (rows, cols) = sh.used_extent();
        let rows = rows.max(sh.comments.keys().map(|k| k.0 + 1).max().unwrap_or(0));
        let cols = cols.max(sh.comments.keys().map(|k| k.1 + 1).max().unwrap_or(0));
        let max_col_set = sh.col_widths.keys().chain(sh.hidden_cols.iter()).map(|c| c + 1).max().unwrap_or(0);
        let ncols = cols.max(max_col_set).max(1);
        for c in 0..ncols {
            let st = sh.col_widths.get(&c).map(|w| col_style_ids[&(*w as u32)].clone()).unwrap_or("coD".into());
            let vis = if sh.hidden_cols.contains(&c) { " table:visibility=\"collapse\"" } else { "" };
            let _ = write!(body, "<table:table-column table:style-name=\"{}\"{}/>", st, vis);
        }
        let max_row_set = sh.row_heights.keys().chain(sh.hidden_rows.iter()).chain(sh.filtered_rows.iter()).map(|r| r + 1).max().unwrap_or(0);
        let nrows = rows.max(max_row_set);
        let covered = |r: u32, c: u32| sh.merges.iter().any(|m| m.contains(r, c) && !(m.r1 == r && m.c1 == c));
        for r in 0..nrows {
            let rst = sh.row_heights.get(&r).map(|h| row_style_ids[&(*h as u32)].clone()).unwrap_or("roD".into());
            let vis = if sh.hidden_rows.contains(&r) || sh.filtered_rows.contains(&r) { " table:visibility=\"collapse\"" } else { "" };
            let _ = write!(body, "<table:table-row table:style-name=\"{}\"{}>", rst, vis);
            let mut empty_run = 0u32;
            for c in 0..cols.max(1) {
                let cell = sh.get(r, c);
                if covered(r, c) {
                    if empty_run > 0 {
                        let _ = write!(body, "<table:table-cell table:number-columns-repeated=\"{}\"/>", empty_run);
                        empty_run = 0;
                    }
                    body.push_str("<table:covered-table-cell/>");
                    continue;
                }
                let note = match sh.comments.get(&(r, c)) {
                    Some(cm) => format!(
                        "<office:annotation{}>{}{}</office:annotation>",
                        if cm.visible { " office:display=\"true\"" } else { "" },
                        if cm.author.is_empty() { String::new() } else { format!("<dc:creator>{}</dc:creator>", esc(&cm.author)) },
                        cm.text.split('\n').map(|l| format!("<text:p>{}</text:p>", esc(l))).collect::<String>()
                    ),
                    None => String::new(),
                };
                let Some(cell) = cell else {
                    if note.is_empty() {
                        empty_run += 1;
                        continue;
                    }
                    if empty_run > 0 {
                        let _ = write!(body, "<table:table-cell table:number-columns-repeated=\"{}\"/>", empty_run);
                        empty_run = 0;
                    }
                    let _ = write!(body, "<table:table-cell>{}</table:table-cell>", note);
                    continue;
                };
                if empty_run > 0 {
                    let _ = write!(body, "<table:table-cell table:number-columns-repeated=\"{}\"/>", empty_run);
                    empty_run = 0;
                }
                let mut attrs = String::new();
                if let Some(n) = cell_style_names.get(&cell.style) {
                    let _ = write!(attrs, " table:style-name=\"{}\"", n);
                }
                if let Some(m) = sh.merges.iter().find(|m| m.r1 == r && m.c1 == c) {
                    let _ = write!(attrs, " table:number-columns-spanned=\"{}\" table:number-rows-spanned=\"{}\"", m.cols(), m.rows());
                }
                if let Some(f) = &cell.formula {
                    if crate::links::has_external(f) {
                        // ODS links use a different form; keep the value
                        link_cells += 1;
                    } else {
                        let _ = write!(attrs, " table:formula=\"{}\"", esc(&excel_to_odf_formula(f, &sh.name)));
                    }
                }
                let fmt = &wb.style(cell.style).num_fmt;
                let disp = esc(&wb.display(si, r, c).text);
                match &cell.value {
                    Value::Number(n) => {
                        if crate::numfmt::is_date_format(fmt) && *n >= 1.0 {
                            let _ = write!(attrs, " office:value-type=\"date\" office:date-value=\"{}\"", date_iso(*n));
                        } else if crate::numfmt::is_date_format(fmt) {
                            let s = (n * 86400.0).round() as i64;
                            let _ = write!(attrs, " office:value-type=\"time\" office:time-value=\"PT{}H{}M{}S\"", s / 3600, (s % 3600) / 60, s % 60);
                        } else if fmt.contains('%') {
                            let _ = write!(attrs, " office:value-type=\"percentage\" office:value=\"{}\"", n);
                        } else {
                            let _ = write!(attrs, " office:value-type=\"float\" office:value=\"{}\"", n);
                        }
                        let _ = write!(body, "<table:table-cell{}>{}<text:p>{}</text:p></table:table-cell>", attrs, note, disp);
                    }
                    Value::Bool(b) => {
                        let _ = write!(body, "<table:table-cell{} office:value-type=\"boolean\" office:boolean-value=\"{}\">{}<text:p>{}</text:p></table:table-cell>", attrs, b, note, disp);
                    }
                    Value::Text(t) => {
                        let lines: String = t.split('\n').map(|l| format!("<text:p>{}</text:p>", esc(l))).collect();
                        let _ = write!(body, "<table:table-cell{} office:value-type=\"string\">{}{}</table:table-cell>", attrs, note, lines);
                    }
                    Value::Error(e) => {
                        let _ = write!(body, "<table:table-cell{} office:value-type=\"string\" office:string-value=\"\">{}<text:p>{}</text:p></table:table-cell>", attrs, note, e.as_str());
                    }
                    Value::Empty => {
                        if note.is_empty() {
                            let _ = write!(body, "<table:table-cell{}/>", attrs);
                        } else {
                            let _ = write!(body, "<table:table-cell{}>{}</table:table-cell>", attrs, note);
                        }
                    }
                }
            }
            body.push_str("</table:table-row>");
        }
        body.push_str("</table:table>");
        if let Some(af) = &sh.autofilter {
            let q = |s: &str| if s.contains(' ') || s.contains('\'') { format!("'{}'", s.replace('\'', "''")) } else { s.to_string() };
            let a = crate::address::CellRef::new(af.range.r1, af.range.c1).to_a1();
            let b = crate::address::CellRef::new(af.range.r2, af.range.c2).to_a1();
            let _ = write!(
                db_ranges,
                "<table:database-range table:name=\"__Anonymous_Sheet_DB__{}\" table:target-range-address=\"{}.{}:{}.{}\" table:display-filter-buttons=\"true\"/>",
                si,
                esc(&q(&sh.name)),
                a,
                esc(&q(&sh.name)),
                b
            );
        }
        if !sh.row_outline.is_empty() || !sh.col_outline.is_empty() {
            warnings.push(format!("Row/column groups on '{}' are not saved in ODS by Tabula.", sh.name));
        }
        if !sh.cond_formats.is_empty() {
            warnings.push(format!("Conditional formatting on '{}' is not saved in ODS by Tabula.", sh.name));
        }
        if !sh.validations.is_empty() {
            warnings.push(format!("Data validation on '{}' is not saved in ODS by Tabula. Save as .xlsx to keep it.", sh.name));
        }
        if !sh.charts.is_empty() {
            warnings.push(format!("Charts on '{}' are not saved in ODS by Tabula. Save as .xlsx to keep them.", sh.name));
        }
    }
    if link_cells > 0 {
        warnings.push(format!("{} cell(s) with links to other workbooks were saved as their current values. Save as .xlsx to keep the links.", link_cells));
    }
    let content = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:dc="http://purl.org/dc/elements/1.1/" office:version="1.2"><office:font-face-decls><style:font-face style:name="Calibri" svg:font-family="Calibri" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"/></office:font-face-decls><office:automatic-styles>{}</office:automatic-styles><office:body><office:spreadsheet>{}{}</office:spreadsheet></office:body></office:document-content>"#,
        auto,
        body,
        if db_ranges.is_empty() { String::new() } else { format!("<table:database-ranges>{}</table:database-ranges>", db_ranges) }
    );
    let styles = r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.2"><office:styles><style:default-style style:family="table-cell"><style:text-properties style:font-name="Calibri" fo:font-size="11pt"/></style:default-style><style:style style:name="Default" style:family="table-cell"/></office:styles></office:document-styles>"#;
    // settings.xml for frozen panes
    let mut cfg = String::new();
    for sh in &wb.sheets {
        if sh.freeze_rows == 0 && sh.freeze_cols == 0 {
            continue;
        }
        let item = |n: &str, t: &str, v: String| format!("<config:config-item config:name=\"{}\" config:type=\"{}\">{}</config:config-item>", n, t, v);
        let _ = write!(
            cfg,
            "<config:config-item-map-entry config:name=\"{}\">{}{}{}{}{}{}{}</config:config-item-map-entry>",
            esc(&sh.name),
            item("HorizontalSplitMode", "short", if sh.freeze_cols > 0 { "2".into() } else { "0".into() }),
            item("VerticalSplitMode", "short", if sh.freeze_rows > 0 { "2".into() } else { "0".into() }),
            item("HorizontalSplitPosition", "int", sh.freeze_cols.to_string()),
            item("VerticalSplitPosition", "int", sh.freeze_rows.to_string()),
            item("ActiveSplitRange", "short", "2".into()),
            item("PositionRight", "int", sh.freeze_cols.to_string()),
            item("PositionBottom", "int", sh.freeze_rows.to_string()),
        );
    }
    let settings = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.2"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item config:name="ViewId" config:type="string">view1</config:config-item><config:config-item-map-named config:name="Tables">{}</config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>"#,
        cfg
    );
    let manifest = r#"<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>"#;
    let pm = super::pivots_meta(wb);
    let user = if pm.is_empty() { String::new() } else { format!("<meta:user-defined meta:name=\"{}\" meta:value-type=\"string\">{}</meta:user-defined>", super::PIVOT_PROP, esc(&pm).replace('\n', "&#10;")) };
    let meta = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.2"><office:meta><meta:generator>Tabula</meta:generator>{}</office:meta></office:document-meta>"#,
        user
    );
    let meta = meta.as_str();

    let file = std::fs::File::create(path).map_err(|e| e.to_string())?;
    let mut z = zip::ZipWriter::new(file);
    let stored = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let deflated = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    let ze = |e: zip::result::ZipError| e.to_string();
    z.start_file("mimetype", stored).map_err(ze)?;
    z.write_all(b"application/vnd.oasis.opendocument.spreadsheet").map_err(|e| e.to_string())?;
    for (name, data) in [("content.xml", content.as_str()), ("styles.xml", styles), ("settings.xml", settings.as_str()), ("meta.xml", meta), ("META-INF/manifest.xml", manifest)] {
        z.start_file(name, deflated).map_err(ze)?;
        z.write_all(data.as_bytes()).map_err(|e| e.to_string())?;
    }
    z.finish().map_err(ze)?;
    Ok(warnings)
}
