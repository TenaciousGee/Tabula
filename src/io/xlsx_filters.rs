//! What each column of an AutoFilter is set to, read from and written to .xlsx files.

use super::xlsx_styles::Node;
use crate::ops::{filter_key, filter_passes};
use crate::value::{Value, parse_number_text};
use crate::workbook::*;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

/// The filter of a sheet's XML (not those of saved custom views, which come after it).
pub fn find(xml: &str) -> Option<Node> {
    let xml = &xml[..xml.find("customSheetViews").unwrap_or(xml.len())];
    let at = xml.find("autoFilter")?;
    let start = xml[..at].rfind('<')?;
    let tag_end = at + xml[at..].find('>')? + 1;
    let end = if xml[..tag_end].ends_with("/>") { tag_end } else { tag_end + xml[tag_end..].find("autoFilter>")? + "autoFilter>".len() };
    super::xlsx_styles::parse_xml(xml[start..end].as_bytes())?.kids.into_iter().next()
}

const OPS: [(&str, &str); 6] = [
    ("equal", "equals"),
    ("notEqual", "does not equal"),
    ("greaterThan", "greater than"),
    ("greaterThanOrEqual", "greater than or equal to"),
    ("lessThan", "less than"),
    ("lessThanOrEqual", "less than or equal to"),
];

/// Excel says "contains x" as "equals *x*".
fn condition(n: &Node) -> Option<(String, String)> {
    let op = n.get("operator").unwrap_or("equal");
    let op = OPS.iter().find(|o| o.0 == op)?.1;
    let val = n.get("val").unwrap_or("").to_string();
    if op != "equals" && op != "does not equal" {
        return Some((op.into(), val));
    }
    if val == " " || val.is_empty() {
        return Some((op.into(), String::new()));
    }
    let not = op == "does not equal";
    let inner = |s: &str| {
        // plain text once "~*" and the like are read as what they stand for
        let plain = s.replace("~~", "\u{1}").replace("~*", "\u{2}").replace("~?", "\u{3}");
        (!plain.is_empty() && !plain.contains(['*', '?', '~'])).then(|| plain.replace('\u{1}', "~").replace('\u{2}', "*").replace('\u{3}', "?"))
    };
    if let Some(x) = val.strip_prefix('*').and_then(|v| v.strip_suffix('*')).and_then(inner) {
        return Some((if not { "does not contain" } else { "contains" }.into(), x));
    }
    if !not {
        if let Some(x) = val.strip_suffix('*').and_then(inner) {
            return Some(("begins with".into(), x));
        }
        if let Some(x) = val.strip_prefix('*').and_then(inner) {
            return Some(("ends with".into(), x));
        }
    }
    Some((op.into(), val))
}

/// Year, month, day and the time in seconds of a date.
fn parts(n: f64) -> Option<([u32; 3], u32)> {
    use chrono::Datelike;
    let secs = ((n - n.floor()) * 86400.0).round() as u32;
    let d = crate::numfmt::serial_to_naive(n.floor())?;
    Some(([d.year() as u32, d.month(), d.day()], secs.min(86399)))
}

/// Whether a date falls in a ticked year, month, day or time.
fn in_group(g: &Node, n: f64) -> bool {
    let Some((d, s)) = parts(n) else { return false };
    let have = [d[0], d[1], d[2], s / 3600, s % 3600 / 60, s % 60];
    let level = match g.get("dateTimeGrouping").unwrap_or("day") {
        "year" => 1,
        "month" => 2,
        "day" => 3,
        "hour" => 4,
        "minute" => 5,
        _ => 6,
    };
    ["year", "month", "day", "hour", "minute", "second"].iter().zip(have).take(level).all(|(k, v)| g.num::<u32>(k) == Some(v))
}

/// Whether a cell's number shows as a date (rather than a time, or a plain number).
fn is_date(fmt: &str, n: f64) -> bool {
    let f = fmt.to_lowercase();
    n >= 1.0 && crate::numfmt::is_date_format(fmt) && (f.contains(['d', 'y']) || !f.contains(['h', 's']))
}

/// Sets up a sheet's filter, once its cells are in place. The rows the file hides are the truth:
/// Excel doesn't filter again when it opens a file, and nor does this.
pub fn apply(wb: &mut Workbook, si: usize, range: crate::address::Range, n: &Node) -> HashMap<u32, ColFilter> {
    let rows: Vec<u32> = (range.r1 + 1..=range.r2).collect();
    let hidden: HashSet<u32> = rows.iter().copied().filter(|r| wb.sheets[si].hidden_rows.contains(r)).collect();
    let mut filters: HashMap<u32, ColFilter> = HashMap::new();
    let mut later: Vec<(u32, &Node)> = vec![];
    let columns: Vec<&Node> = n.all("filterColumn").collect();
    for fc in &columns {
        let Some(c) = fc.num::<u32>("colId").map(|i| range.c1 + i).filter(|c| *c <= range.c2) else { continue };
        let Some(k) = fc.kids.iter().find(|k| k.name != "extLst") else { continue };
        let filter = match k.name.as_str() {
            "filters" => {
                let mut wanted: HashSet<String> = k.all("filter").filter_map(|f| f.get("val")).map(|v| v.trim().to_lowercase()).collect();
                let numbers: Vec<f64> = wanted.iter().filter_map(|v| parse_number_text(v)).map(|x| x.0).collect();
                let groups: Vec<&Node> = k.all("dateGroupItem").collect();
                let mut set = HashSet::new();
                if k.on("blank", false) {
                    set.insert(String::new());
                }
                for r in &rows {
                    let key = filter_key(wb, si, *r, c);
                    let num = wb.sheets[si].value(*r, c).as_number_opt().filter(|_| !key.is_empty());
                    let hit = wanted.contains(&key) || num.is_some_and(|n| numbers.contains(&n) || groups.iter().any(|g| in_group(g, n)));
                    if hit || !hidden.contains(r) {
                        set.insert(key);
                    }
                }
                // ticked values that no row has now
                let here: Vec<f64> = rows.iter().filter_map(|r| wb.sheets[si].value(*r, c).as_number_opt()).collect();
                wanted.retain(|w| !set.contains(w) && !parse_number_text(w).is_some_and(|n| here.contains(&n.0)));
                set.extend(wanted);
                Some(ColFilter::Values(set))
            }
            "customFilters" => {
                let v: Vec<_> = k.all("customFilter").map(condition).collect();
                match v.as_slice() {
                    [Some((op, value))] => Some(ColFilter::Custom { op: op.clone(), value: value.clone() }),
                    [Some(a), Some(b)] => Some(ColFilter::Both { and: k.on("and", false), first: a.clone(), second: b.clone() }),
                    _ => None,
                }
            }
            "colorFilter" => {
                // the colour is that of the rows it left showing
                let cell = k.on("cellColor", true);
                let mut seen = rows.iter().filter(|r| !hidden.contains(r)).map(|r| {
                    let s = wb.style(wb.sheets[si].style_id(*r, c));
                    if cell { s.fill } else { s.font_color }
                });
                match seen.next() {
                    Some(color) if seen.all(|x| x == color) => Some(ColFilter::Color { cell, color }),
                    _ => None,
                }
            }
            _ => {
                later.push((c, k));
                None
            }
        };
        if let Some(f) = filter {
            filters.insert(c, f);
        }
    }
    // top ten, above average and the like: which values they let through is known from the rows
    // showing, or from the limit Excel noted
    for (c, k) in later {
        let limit = |a: &str| k.num::<f64>(a);
        let mut keys = HashSet::new();
        for r in &rows {
            let n = wb.sheets[si].value(*r, c).as_number_opt();
            let hit = if !hidden.contains(r) {
                true
            } else if filters.iter().all(|(o, f)| filter_passes(wb, si, *r, *o, f)) {
                false
            } else {
                match (k.name.as_str(), k.get("type"), n) {
                    ("top10", _, Some(n)) => limit("filterVal").is_some_and(|v| if k.on("top", true) { n >= v } else { n <= v }),
                    (_, Some("aboveAverage"), Some(n)) => limit("val").is_some_and(|v| n > v),
                    (_, Some("belowAverage"), Some(n)) => limit("val").is_some_and(|v| n < v),
                    (_, _, Some(n)) => limit("val").zip(limit("maxVal")).is_some_and(|(a, b)| a <= n && n < b),
                    _ => false,
                }
            };
            if hit {
                keys.insert(filter_key(wb, si, *r, c));
            }
        }
        // only what's sure to be whole here; anything else leaves its rows hidden
        if matches!(k.name.as_str(), "top10" | "dynamicFilter" | "iconFilter") {
            filters.insert(c, ColFilter::Kept { xml: k.to_xml(), keys });
        }
    }
    if filters.is_empty() {
        return filters;
    }
    let sh = &mut wb.sheets[si];
    if columns.len() == filters.len() {
        sh.hidden_rows.retain(|r| !hidden.contains(r));
        sh.filtered_rows.extend(hidden);
    } else {
        // one of the filters can't be repeated: what it alone hides stays hidden
        let ours: HashSet<u32> = hidden.iter().copied().filter(|r| !filters.iter().all(|(c, f)| filter_passes(wb, si, *r, *c, f))).collect();
        let sh = &mut wb.sheets[si];
        sh.hidden_rows.retain(|r| !ours.contains(r));
        sh.filtered_rows.extend(ours);
    }
    filters
}

fn esc(s: &str) -> String {
    let mut o = String::new();
    for c in s.chars() {
        match c {
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '&' => o.push_str("&amp;"),
            '"' => o.push_str("&quot;"),
            '\n' => o.push_str("&#10;"),
            '\t' => o.push_str("&#9;"),
            c if (c as u32) < 32 => {}
            c => o.push(c),
        }
    }
    o
}

pub(super) fn custom(op: &str, value: &str) -> String {
    let plain = || value.replace('~', "~~").replace('*', "~*").replace('?', "~?");
    let number = || parse_number_text(value).map(|x| x.0.to_string()).unwrap_or_else(|| value.to_string());
    let (op, val) = match op {
        "contains" => ("equal", format!("*{}*", plain())),
        "does not contain" => ("notEqual", format!("*{}*", plain())),
        "begins with" => ("equal", format!("{}*", plain())),
        "ends with" => ("equal", format!("*{}", plain())),
        "equals" | "does not equal" if value.is_empty() => (if op == "equals" { "equal" } else { "notEqual" }, " ".into()),
        op => (OPS.iter().find(|o| o.1 == op).map(|o| o.0).unwrap_or("equal"), number()),
    };
    if op == "equal" { format!("<customFilter val=\"{}\"/>", esc(&val)) } else { format!("<customFilter operator=\"{}\" val=\"{}\"/>", op, esc(&val)) }
}

/// The filterColumn elements of a sheet's or table's filter. Colour filters refer to formats, which are added to
/// `dxfs` and numbered from `first`.
pub fn columns(wb: &Workbook, si: usize, af: &AutoFilter, first: usize, dxfs: &mut Vec<String>) -> String {
    let sh = &wb.sheets[si];
    let mut list: Vec<(&u32, &ColFilter)> = af.filters.iter().collect();
    list.sort_by_key(|f| *f.0);
    let mut out = String::new();
    for (c, f) in list {
        let body = match f {
            ColFilter::Values(set) => {
                let (mut texts, mut dates) = (std::collections::BTreeMap::new(), std::collections::BTreeSet::new());
                let mut found = HashSet::new();
                for r in af.range.r1 + 1..=af.range.r2 {
                    let key = filter_key(wb, si, r, *c);
                    if key.is_empty() || !set.contains(&key) {
                        continue;
                    }
                    let fmt = &wb.style(sh.style_id(r, *c)).num_fmt;
                    match sh.value(r, *c) {
                        Value::Number(n) if is_date(fmt, n) => dates.extend(parts(n)),
                        _ => {
                            texts.entry(key.clone()).or_insert_with(|| wb.display(si, r, *c).text.trim().to_string());
                        }
                    }
                    found.insert(key);
                }
                for k in set.iter().filter(|k| !k.is_empty() && !found.contains(*k)) {
                    texts.insert(k.clone(), k.clone());
                }
                let mut b = format!("<filters{}>", if set.contains("") { " blank=\"1\"" } else { "" });
                for t in texts.values() {
                    let _ = write!(b, "<filter val=\"{}\"/>", esc(t));
                }
                for (d, s) in dates {
                    let _ = write!(b, "<dateGroupItem year=\"{}\" month=\"{}\" day=\"{}\"", d[0], d[1], d[2]);
                    let _ = if s > 0 { write!(b, " hour=\"{}\" minute=\"{}\" second=\"{}\" dateTimeGrouping=\"second\"/>", s / 3600, s % 3600 / 60, s % 60) } else { write!(b, " dateTimeGrouping=\"day\"/>") };
                }
                b.push_str("</filters>");
                b
            }
            ColFilter::Custom { op, value } => format!("<customFilters>{}</customFilters>", custom(op, value)),
            ColFilter::Both { and, first, second } => format!("<customFilters{}>{}{}</customFilters>", if *and { " and=\"1\"" } else { "" }, custom(&first.0, &first.1), custom(&second.0, &second.1)),
            ColFilter::Color { cell, color } => {
                let x = match (cell, color) {
                    (true, Some(k)) => format!("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF{:06X}\"/><bgColor rgb=\"FF000000\"/></patternFill></fill>", k),
                    (true, None) => "<fill><patternFill patternType=\"none\"><fgColor indexed=\"64\"/><bgColor indexed=\"65\"/></patternFill></fill>".into(),
                    (false, Some(k)) => format!("<font><color rgb=\"FF{:06X}\"/></font>", k),
                    (false, None) => "<font><color auto=\"1\"/></font>".into(),
                };
                dxfs.push(format!("<dxf>{}</dxf>", x));
                format!("<colorFilter dxfId=\"{}\"{}/>", first + dxfs.len() - 1, if *cell { "" } else { " cellColor=\"0\"" })
            }
            ColFilter::Kept { xml, .. } => xml.clone(),
        };
        let _ = write!(out, "<filterColumn colId=\"{}\">{}</filterColumn>", c - af.range.c1, body);
    }
    out
}

/// A text no real filter has, which marks where a sheet's own filter goes in the saved file.
pub fn marker(si: usize) -> String {
    format!("tabula filter of sheet {}", si)
}
