//! Fast XLSX reading: cell data is streamed straight from each sheet's XML, all sheets at once on
//! separate threads, instead of going through umya-spreadsheet's full object model one sheet
//! after another.
//!
//! Styles are read by `xlsx_styles`.
//!
//! `read` returns None when the file has something this reader doesn't handle; the caller then
//! uses the umya reader instead.

use crate::workbook::{AutoFilter, Cell, Sheet, Workbook};
use crate::address::{parse_range, MAX_COLS, MAX_ROWS};
use crate::value::{Value, XlError};
use quick_xml::events::{BytesStart, Event};
use rayon::prelude::*;
use std::collections::HashMap;
use std::io::Read;
use std::path::Path;
use std::sync::atomic::{AtomicBool, AtomicUsize, Ordering};
use std::sync::Arc;

/// A sheet as read from its XML part.
struct SheetData {
    cells: Vec<((u32, u32), Cell)>,
    store: crate::cellstore::CellStore,
    spill: Vec<((u32, u32), Value)>,
    spill_src: Vec<((u32, u32), (u32, u32))>,
    col_widths: Vec<(u32, f32)>,
    hidden_cols: Vec<u32>,
    col_outline: Vec<(u32, u8)>,
    row_heights: Vec<(u32, f32)>,
    hidden_rows: Vec<u32>,
    row_outline: Vec<(u32, u8)>,
    merges: Vec<crate::address::Range>,
    freeze: Option<(u32, u32)>,
    autofilter: Option<super::xlsx_styles::Node>,
    tab_color: Option<u32>,
    col_styles: Vec<(u32, u32)>,
    row_styles: Vec<(u32, u32)>,
    def_col_width: Option<f32>,
    def_row_height: Option<f32>,
    no_gridlines: bool,
    zoom: Option<f32>,
    /// The XML around the cell data (page setup, validations, conditional formats...), for the
    /// readers of those, so they don't have to unpack the sheet again.
    outside: String,
    /// Number of cells and a line about the sheet, for the timing log.
    log: Option<(usize, String)>,
}

/// Parts of the workbook, as (name, part path, hidden).
fn sheet_list(z: &mut zip::ZipArchive<std::fs::File>) -> Option<Vec<(String, String, bool)>> {
    use super::xlsx_charts::{attr, read_part, rels_of};
    let wbxml = read_part(z, "xl/workbook.xml")?;
    let rels = rels_of(z, "xl/workbook.xml");
    let re = regex::Regex::new(r"<(?:\w+:)?sheet\s[^>]*>").ok()?;
    let mut out = vec![];
    for m in re.find_iter(&wbxml) {
        let t = m.as_str();
        let name = attr(t, "name")?;
        let id = attr(t, "id")?;
        let part = rels.get(&id)?.0.clone();
        let hidden = matches!(attr(t, "state").as_deref(), Some("hidden") | Some("veryHidden"));
        out.push((name, part, hidden));
    }
    Some(out)
}

fn part_bytes(z: &mut zip::ZipArchive<std::fs::File>, name: &str) -> Option<Vec<u8>> {
    let mut e = z.by_name(name).ok()?;
    let mut v = Vec::with_capacity(e.size() as usize);
    e.read_to_end(&mut v).ok()?;
    Some(v)
}

/// Excel writes control characters in text as _xHHHH_.
pub(super) fn decode_x(s: String) -> String {
    if !s.contains("_x") {
        return s;
    }
    let re = regex::Regex::new(r"_x([0-9A-Fa-f]{4})_").unwrap();
    re.replace_all(&s, |c: &regex::Captures| u32::from_str_radix(&c[1], 16).ok().and_then(char::from_u32).map(|ch| ch.to_string()).unwrap_or_default()).into_owned()
}

/// The shared strings table: the text of each <si>, phonetic runs left out.
/// What a cell loses that has several formats in its text.
pub const MIXED: &str = "formatting of single words within cells (the whole cell's formatting stays)";

fn shared_strings(bytes: &[u8], mixed: &AtomicBool) -> Option<Vec<String>> {
    let mut runs = 0;
    let mut r = quick_xml::Reader::from_reader(bytes);
    r.config_mut().trim_text(false);
    let mut out = Vec::new();
    let mut cur = String::new();
    let (mut in_si, mut in_t, mut in_rph) = (false, false, false);
    loop {
        match r.read_event().ok()? {
            Event::Start(e) => match e.local_name().as_ref() {
                b"si" => {
                    in_si = true;
                    runs = 0;
                    cur.clear();
                }
                b"t" => in_t = true,
                b"rPh" => in_rph = true,
                b"r" if in_si => runs += 1,
                _ => {}
            },
            Event::Empty(e) => {
                if e.local_name().as_ref() == b"si" {
                    out.push(String::new());
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                b"si" => {
                    in_si = false;
                    if runs > 1 {
                        mixed.store(true, Ordering::Relaxed);
                    }
                    out.push(decode_x(std::mem::take(&mut cur)));
                }
                b"t" => in_t = false,
                b"rPh" => in_rph = false,
                _ => {}
            },
            Event::Text(t) if in_si && in_t && !in_rph => cur.push_str(&t.unescape().ok()?),
            Event::CData(t) if in_si && in_t && !in_rph => cur.push_str(&String::from_utf8_lossy(&t)),
            Event::Eof => break,
            _ => {}
        }
    }
    Some(out)
}

fn attr_str<'a>(e: &'a BytesStart, name: &[u8]) -> Option<std::borrow::Cow<'a, str>> {
    for a in e.attributes().with_checks(false).flatten() {
        if a.key.local_name().as_ref() == name {
            return a.unescape_value().ok();
        }
    }
    None
}

fn attr_num<T: std::str::FromStr>(e: &BytesStart, name: &[u8]) -> Option<T> {
    attr_str(e, name).and_then(|v| v.parse().ok())
}

fn attr_bool(e: &BytesStart, name: &[u8]) -> bool {
    matches!(attr_str(e, name).as_deref(), Some("1") | Some("true"))
}

/// "B12" to zero-based (row, column).
fn cell_ref(s: &str) -> Option<(u32, u32)> {
    let b = s.as_bytes();
    let mut i = 0;
    let mut col: u32 = 0;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        col = col * 26 + (b[i].to_ascii_uppercase() - b'A' + 1) as u32;
        i += 1;
    }
    let row: u32 = s[i..].parse().ok()?;
    (col >= 1 && row >= 1 && col <= MAX_COLS && row <= MAX_ROWS).then(|| (row - 1, col - 1))
}

struct Ctx<'a> {
    sst: &'a [String],
    styles: &'a [u32],
    books: &'a [String],
    palette: &'a super::xlsx_styles::Palette,
    /// Looks standard, but isn't "no style": for plain cells in formatted rows and columns.
    plain: u32,
    /// Set if some text has formats of its own for parts of it.
    mixed: &'a AtomicBool,
}

/// Cells and row settings read from a run of <row> elements.
#[derive(Default)]
struct Rows {
    cells: Vec<((u32, u32), Cell)>,
    row_heights: Vec<(u32, f32)>,
    hidden_rows: Vec<u32>,
    row_outline: Vec<(u32, u8)>,
    row_styles: Vec<(u32, u32)>,
    /// shared formulas: index -> (row, column, text) of the cell holding the text
    shared: HashMap<u32, (u32, u32, String)>,
    /// cells using a shared formula whose text wasn't met yet: (position in cells, index)
    pending: Vec<(usize, u32)>,
    /// formulas that fill more than their own cell, and the cells they fill
    arrays: Vec<((u32, u32), crate::address::Range)>,
}

#[derive(Clone, Copy, PartialEq)]
enum Ty {
    Num,
    Shared,
    Str,
    Inline,
    Bool,
    Err,
    Date,
}

/// Reads a run of <row> elements (a whole <sheetData>, or a piece of one). None if something
/// can't be read, or (`need_r`) a row doesn't give its number, so pieces can't be read apart.
fn parse_rows(xml: &[u8], cx: &Ctx, need_r: bool, styled_cols: &std::collections::HashSet<u32>) -> Option<Rows> {
    let mut d = Rows::default();
    let mut r = quick_xml::Reader::from_reader(xml);
    r.config_mut().trim_text(false);
    let mut row: u32 = 0;
    let mut first_row = true;
    let mut row_styled = false;
    let mut next_col: u32 = 0;
    // the cell being read: row, column, style, type
    let mut cur: Option<(u32, u32, u32, Ty)> = None;
    let mut v_text = String::new();
    let mut f_text = String::new();
    let mut f_shared: Option<u32> = None;
    let mut f_master = false;
    let mut has_f = false;
    let (mut in_v, mut in_f, mut in_is, mut in_is_t) = (false, false, false, false);
    let mut runs = 0;
    loop {
        let ev = r.read_event().ok()?;
        match ev {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let empty = matches!(ev, Event::Empty(_));
                match e.local_name().as_ref() {
                    b"row" => {
                        let (mut rn, mut ht, mut hidden, mut lvl, mut rs, mut has_rs) = (None, None, false, None, 0usize, false);
                        for a in e.attributes().with_checks(false).flatten() {
                            let v = &a.value;
                            match a.key.local_name().as_ref() {
                                b"r" => rn = std::str::from_utf8(v).ok().and_then(|x| x.parse::<u32>().ok()),
                                b"ht" => ht = std::str::from_utf8(v).ok().and_then(|x| x.parse::<f64>().ok()),
                                b"s" => rs = std::str::from_utf8(v).ok().and_then(|x| x.parse().ok()).unwrap_or(0),
                                b"customFormat" => has_rs = matches!(v.as_ref(), b"1" | b"true"),
                                b"hidden" => hidden = matches!(v.as_ref(), b"1" | b"true"),
                                b"outlineLevel" => lvl = std::str::from_utf8(v).ok().and_then(|x| x.parse::<u8>().ok()),
                                _ => {}
                            }
                        }
                        row = match rn {
                            Some(n) if n >= 1 => n - 1,
                            _ if need_r => return None,
                            _ if first_row => 0,
                            _ => row + 1,
                        };
                        first_row = false;
                        next_col = 0;
                        // Excel saves the height of every row that isn't the standard one, whether
                        // set by hand or made to fit a larger font
                        if let Some(h) = ht.filter(|h| *h > 0.0) {
                            d.row_heights.push((row, (h * 4.0 / 3.0).round() as f32));
                        }
                        row_styled = false;
                        if has_rs {
                            let sid = cx.styles.get(rs).copied().unwrap_or(0);
                            if sid != 0 {
                                d.row_styles.push((row, sid));
                                row_styled = true;
                            }
                        }
                        if hidden {
                            d.hidden_rows.push(row);
                        }
                        if let Some(l) = lvl.filter(|l| *l > 0) {
                            d.row_outline.push((row, l.min(7)));
                        }
                    }
                    b"c" => {
                        let (mut pos, mut s, mut ty) = (None, 0usize, Ty::Num);
                        for a in e.attributes().with_checks(false).flatten() {
                            let v = &a.value;
                            match a.key.local_name().as_ref() {
                                b"r" => pos = std::str::from_utf8(v).ok().and_then(cell_ref),
                                b"s" => s = std::str::from_utf8(v).ok().and_then(|x| x.parse().ok()).unwrap_or(0),
                                b"t" => {
                                    ty = match v.as_ref() {
                                        b"s" => Ty::Shared,
                                        b"str" => Ty::Str,
                                        b"inlineStr" => Ty::Inline,
                                        b"b" => Ty::Bool,
                                        b"e" => Ty::Err,
                                        b"d" => Ty::Date,
                                        _ => Ty::Num,
                                    }
                                }
                                _ => {}
                            }
                        }
                        let (cr, cc) = pos.unwrap_or((row, next_col));
                        next_col = cc + 1;
                        let mut sid = cx.styles.get(s).copied().unwrap_or(0);
                        if sid == 0 && (row_styled || styled_cols.contains(&cc)) {
                            sid = cx.plain;
                        }
                        v_text.clear();
                        f_text.clear();
                        f_shared = None;
                        f_master = false;
                        has_f = false;
                        if empty {
                            finish_cell(&mut d, cx, (cr, cc, sid, ty), "", "", false, None, false)?;
                        } else {
                            cur = Some((cr, cc, sid, ty));
                        }
                    }
                    b"v" if cur.is_some() => in_v = !empty,
                    b"f" if cur.is_some() => {
                        has_f = true;
                        in_f = !empty;
                        let (mut t_shared, mut si, mut has_ref) = (false, None, false);
                        let (mut t_array, mut area) = (false, None);
                        for a in e.attributes().with_checks(false).flatten() {
                            match a.key.local_name().as_ref() {
                                b"t" => (t_shared, t_array) = (a.value.as_ref() == b"shared", a.value.as_ref() == b"array"),
                                b"si" => si = std::str::from_utf8(&a.value).ok().and_then(|x| x.parse().ok()),
                                b"ref" => {
                                    has_ref = true;
                                    area = std::str::from_utf8(&a.value).ok().and_then(parse_range);
                                }
                                _ => {}
                            }
                        }
                        if let (true, Some(g), Some((r, c, ..))) = (t_array, area, cur) {
                            if g.rows() as u64 * g.cols() as u64 > 1 && (g.r1, g.c1) == (r, c) {
                                d.arrays.push(((r, c), g));
                            }
                        }
                        if t_shared {
                            f_shared = si;
                            f_master = has_ref;
                        }
                    }
                    b"is" if cur.is_some() => (in_is, runs) = (!empty, 0),
                    b"r" if in_is => {
                        runs += 1;
                        if runs > 1 {
                            cx.mixed.store(true, Ordering::Relaxed);
                        }
                    }
                    b"t" if in_is => in_is_t = !empty,
                    _ => {}
                }
            }
            Event::Text(t) => {
                if in_v || in_is_t {
                    v_text.push_str(&t.unescape().ok()?);
                } else if in_f {
                    f_text.push_str(&t.unescape().ok()?);
                }
            }
            Event::CData(t) => {
                if in_v || in_is_t {
                    v_text.push_str(&String::from_utf8_lossy(&t));
                } else if in_f {
                    f_text.push_str(&String::from_utf8_lossy(&t));
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                b"v" => in_v = false,
                b"f" => in_f = false,
                b"t" => in_is_t = false,
                b"is" => in_is = false,
                b"c" => {
                    if let Some(c) = cur.take() {
                        finish_cell(&mut d, cx, c, &v_text, &f_text, has_f, f_shared, f_master)?;
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Some(d)
}

#[allow(clippy::too_many_arguments)]
fn finish_cell(d: &mut Rows, cx: &Ctx, (cr, cc, sid, ty): (u32, u32, u32, Ty), v: &str, f: &str, has_f: bool, f_shared: Option<u32>, f_master: bool) -> Option<()> {
    let value = match ty {
        Ty::Shared => match v.trim().parse::<usize>() {
            Ok(i) => Value::Text(cx.sst.get(i).cloned().unwrap_or_default()),
            Err(_) => Value::Empty,
        },
        Ty::Str | Ty::Inline => {
            if v.is_empty() && !has_f && ty == Ty::Str {
                Value::Empty
            } else {
                Value::Text(decode_x(v.to_string()))
            }
        }
        Ty::Bool => Value::Bool(v.trim() == "1" || v.trim().eq_ignore_ascii_case("true")),
        Ty::Err => Value::Error(XlError::parse(v.trim()).unwrap_or(XlError::Value)),
        Ty::Date => {
            // ISO date: kept as a date serial number, as Excel shows it
            match chrono::NaiveDateTime::parse_from_str(v.trim(), "%Y-%m-%dT%H:%M:%S%.f")
                .ok()
                .or_else(|| chrono::NaiveDate::parse_from_str(v.trim(), "%Y-%m-%d").ok().and_then(|d| d.and_hms_opt(0, 0, 0)))
            {
                Some(dt) => {
                    let base = chrono::NaiveDate::from_ymd_opt(1899, 12, 30)?.and_hms_opt(0, 0, 0)?;
                    Value::Number((dt - base).num_milliseconds() as f64 / 86_400_000.0)
                }
                None => Value::Text(v.to_string()),
            }
        }
        Ty::Num => {
            if v.is_empty() {
                Value::Empty
            } else {
                match v.trim().parse::<f64>() {
                    Ok(n) => Value::Number(n),
                    Err(_) => Value::Text(v.to_string()),
                }
            }
        }
    };
    let mut formula: Option<String> = None;
    let mut child_of: Option<u32> = None;
    if has_f {
        let text = f.strip_prefix('=').unwrap_or(f);
        let text = &*super::xlsx_tables::strip_prefixes(text);
        match f_shared {
            Some(si) if f_master || !text.is_empty() => {
                d.shared.insert(si, (cr, cc, text.to_string()));
                formula = Some(text.to_string());
            }
            Some(si) => match d.shared.get(&si) {
                Some((mr, mc, mt)) => formula = Some(crate::formula::refs::shift_formula(mt, cr as i64 - *mr as i64, cc as i64 - *mc as i64)),
                None => child_of = Some(si),
            },
            None if !text.is_empty() => formula = Some(text.to_string()),
            None => {}
        }
    }
    let formula = formula.filter(|f| !f.is_empty()).map(|f| crate::links::expand_indexed(&f, cx.books));
    // an empty string is an empty cell (as umya and Excel treat it), unless a formula gave it
    let value = match value {
        Value::Text(t) if t.is_empty() && formula.is_none() && child_of.is_none() => Value::Empty,
        v => v,
    };
    if child_of.is_none() && value.is_empty() && formula.is_none() && sid == 0 {
        return Some(());
    }
    if let Some(si) = child_of {
        d.pending.push((d.cells.len(), si));
    }
    d.cells.push(((cr, cc), Cell { value, formula, ast: None, style: sid }));
    Some(())
}

/// Column widths, merges, panes, the filter and the tab colour, from the XML around the cells.
fn parse_outside(xml: &str, cx: &Ctx, d: &mut SheetData) -> Option<()> {
    let mut r = quick_xml::Reader::from_str(xml);
    r.config_mut().trim_text(false);
    loop {
        match r.read_event().ok()? {
            Event::Start(ref e) | Event::Empty(ref e) => match e.local_name().as_ref() {
                b"col" => {
                    let min: u32 = attr_num(e, b"min").unwrap_or(1).max(1);
                    let max: u32 = attr_num::<u32>(e, b"max").unwrap_or(min).min(MAX_COLS);
                    let w: f64 = attr_num(e, b"width").unwrap_or(0.0);
                    let hidden = attr_bool(e, b"hidden");
                    let sid = attr_num::<usize>(e, b"style").and_then(|i| cx.styles.get(i).copied()).unwrap_or(0);
                    let lvl = attr_num::<u8>(e, b"outlineLevel").filter(|l| *l > 0);
                    for c in min..=max {
                        if w > 0.0 {
                            d.col_widths.push((c - 1, (w * 7.0).round() as f32));
                        }
                        if sid != 0 {
                            d.col_styles.push((c - 1, sid));
                        }
                        if hidden {
                            d.hidden_cols.push(c - 1);
                        }
                        if let Some(l) = lvl {
                            d.col_outline.push((c - 1, l.min(7)));
                        }
                    }
                }
                b"mergeCell" => {
                    if let Some(rg) = attr_str(e, b"ref").and_then(|s| parse_range(&s)) {
                        d.merges.push(rg);
                    }
                }
                b"pane" => {
                    if matches!(attr_str(e, b"state").as_deref(), Some("frozen") | Some("frozenSplit")) {
                        let x: f64 = attr_num(e, b"xSplit").unwrap_or(0.0);
                        let y: f64 = attr_num(e, b"ySplit").unwrap_or(0.0);
                        d.freeze = Some((x as u32, y as u32));
                    }
                }
                b"sheetFormatPr" => {
                    d.def_col_width = attr_num::<f64>(e, b"defaultColWidth").filter(|w| *w > 0.0).map(|w| (w * 7.0).round() as f32)
                        // or so many characters, with room at the sides, to the next 8 pixels
                        .or_else(|| attr_num::<f64>(e, b"baseColWidth").filter(|b| *b > 0.0).map(|b| (((b * 7.0 + 5.0) / 8.0).ceil() * 8.0) as f32)).filter(|w| (w - crate::workbook::DEFAULT_COL_WIDTH).abs() >= 1.0);
                    d.def_row_height = attr_num::<f64>(e, b"defaultRowHeight").filter(|h| *h > 0.0).map(|h| (h * 4.0 / 3.0).round() as f32).filter(|h| (h - crate::workbook::DEFAULT_ROW_HEIGHT).abs() >= 1.0);
                }
                b"sheetView" if d.zoom.is_none() => {
                    d.no_gridlines = matches!(attr_str(e, b"showGridLines").as_deref(), Some("0") | Some("false"));
                    d.zoom = Some(attr_num::<f32>(e, b"zoomScale").filter(|z| (10.0..=400.0).contains(z)).unwrap_or(100.0) / 100.0);
                }
                b"tabColor" => {
                    let tag = [b"<".as_slice(), &**e, b"/>".as_slice()].concat();
                    d.tab_color = super::xlsx_styles::parse_xml(&tag).and_then(|n| cx.palette.color(n.kids.first()?));
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Some(())
}

/// Where to cut a sheet's cell data into pieces of about `size` bytes, each starting at a <row.
fn cut_points(body: &[u8], size: usize) -> Vec<usize> {
    let mut cuts = vec![0];
    let mut at = size;
    while at < body.len() {
        match find(&body[at..], b"<row") {
            Some(i) => {
                cuts.push(at + i);
                at = at + i + size;
            }
            None => break,
        }
    }
    cuts.push(body.len());
    cuts
}

fn find(h: &[u8], n: &[u8]) -> Option<usize> {
    h.windows(n.len()).position(|w| w == n)
}

/// Reads one sheet's XML. None if something in it can't be read.
fn parse_sheet(xml: &[u8], cx: &Ctx) -> Option<SheetData> {
    let t_sheet = std::time::Instant::now();
    let mut d = SheetData {
        cells: Vec::new(),
        store: Default::default(),
        spill: vec![],
        spill_src: vec![],
        col_widths: vec![],
        hidden_cols: vec![],
        col_outline: vec![],
        row_heights: vec![],
        hidden_rows: vec![],
        row_outline: vec![],
        merges: vec![],
        freeze: None,
        autofilter: None,
        tab_color: None,
        col_styles: vec![],
        row_styles: vec![],
        def_col_width: None,
        def_row_height: None,
        no_gridlines: false,
        zoom: None,
        outside: String::new(),
        log: None,
    };
    let s = std::str::from_utf8(xml).ok()?;
    // the cell data (between <sheetData ...> and </sheetData>) and the XML around it
    let (body, outside) = match (s.find("<sheetData"), s.rfind("</sheetData>")) {
        (Some(a), Some(b)) if b > a => {
            let open_end = a + s[a..].find('>')? + 1;
            (&xml[open_end..b], format!("{}{}", &s[..a], &s[b + "</sheetData>".len()..]))
        }
        (Some(a), None) => {
            let end = a + s[a..].find('>')? + 1;
            (&xml[0..0], format!("{}{}", &s[..a], &s[end..]))
        }
        _ => (&xml[0..0], s.to_string()),
    };
    parse_outside(&outside, cx, &mut d)?;
    d.autofilter = super::xlsx_filters::find(&outside);
    let styled_cols: std::collections::HashSet<u32> = d.col_styles.iter().map(|c| c.0).collect();
    d.outside = outside;
    // a large sheet is read in pieces on every thread (rows must give their numbers for that)
    const PIECE: usize = 2 << 20;
    let pieces = if body.len() > 2 * PIECE { cut_points(body, PIECE) } else { vec![0, body.len()] };
    let parts: Vec<Rows> = if pieces.len() > 2 {
        let got: Option<Vec<Rows>> = pieces.windows(2).collect::<Vec<_>>().par_iter().map(|w| parse_rows(&body[w[0]..w[1]], cx, true, &styled_cols)).collect();
        match got {
            Some(g) => g,
            None => vec![parse_rows(body, cx, false, &styled_cols)?],
        }
    } else {
        vec![parse_rows(body, cx, false, &styled_cols)?]
    };
    // join the pieces; shared formulas are resolved across them
    let mut shared: HashMap<u32, (u32, u32, String)> = HashMap::new();
    let mut pending: Vec<(usize, u32)> = Vec::new();
    let mut arrays = vec![];
    for p in parts {
        let base = d.cells.len();
        d.cells.extend(p.cells);
        d.row_heights.extend(p.row_heights);
        d.hidden_rows.extend(p.hidden_rows);
        d.row_outline.extend(p.row_outline);
        d.row_styles.extend(p.row_styles);
        shared.extend(p.shared);
        arrays.extend(p.arrays);
        pending.extend(p.pending.into_iter().map(|(i, si)| (base + i, si)));
    }
    let mut unresolved = vec![];
    for (i, si) in pending {
        let ((cr, cc), _) = d.cells[i];
        match shared.get(&si) {
            Some((mr, mc, mt)) => {
                let f = crate::formula::refs::shift_formula(mt, cr as i64 - *mr as i64, cc as i64 - *mc as i64);
                d.cells[i].1.formula = Some(crate::links::expand_indexed(&f, cx.books));
            }
            None => unresolved.push(i),
        }
    }
    // a shared formula with no text anywhere: the cell keeps just its value (or goes if empty)
    if !unresolved.is_empty() {
        let drop: std::collections::HashSet<usize> = unresolved.into_iter().filter(|i| d.cells[*i].1.value.is_empty() && d.cells[*i].1.style == 0).collect();
        let mut i = 0;
        d.cells.retain(|_| {
            i += 1;
            !drop.contains(&(i - 1))
        });
    }
    let t_xml = t_sheet.elapsed();
    let prof = crate::profiling();
    let (n_cells, n_formulas, n_blank) = if prof {
        (d.cells.len(), d.cells.iter().filter(|(_, c)| c.formula.is_some()).count(), d.cells.iter().filter(|(_, c)| c.is_blank()).count())
    } else {
        (0, 0, 0)
    };
    let t = std::time::Instant::now();
    // formulas parsed on every thread (a big sheet is split between them)
    d.cells.par_iter_mut().with_min_len(512).for_each(|(_, c)| {
        if let Some(f) = &c.formula {
            c.ast = crate::formula::parse(f).ok().map(Arc::new);
        }
    });
    let t_formulas = t.elapsed();
    let t = std::time::Instant::now();
    d.store = crate::cellstore::CellStore::from_cells(std::mem::take(&mut d.cells));
    // what a formula fills belongs to the formula, not to the cells
    for (at, g) in arrays {
        let Some(_) = d.store.get(&at).filter(|c| c.formula.is_some()) else { continue };
        let filled: Vec<(u32, u32)> = d.store.range((g.r1, g.c1)..=(g.r2, g.c2)).filter(|(k, c)| **k != at && k.1 >= g.c1 && k.1 <= g.c2 && c.formula.is_none()).map(|(k, _)| *k).collect();
        for k in filled {
            let Some(c) = d.store.get_mut(&k) else { continue };
            let v = std::mem::take(&mut c.value);
            let bare = c.style == 0;
            if bare {
                d.store.remove(&k);
            }
            if !v.is_empty() {
                d.spill.push((k, v));
            }
        }
        d.spill_src.push((at, (g.rows(), g.cols())));
    }
    if prof {
        let t_store = t.elapsed();
        let at = |(r, c): (u32, u32)| if r == 0 { "none".to_string() } else { crate::address::CellRef::new(r - 1, c - 1).to_a1() };
        d.log = Some((
            n_cells,
            format!(
                "{} cells ({} formulas, {} blank but formatted), contents end at {}, formatting at {}: read {:.2?} in {} pieces, formulas {:.2?}, stored {:.2?}",
                n_cells,
                n_formulas,
                n_blank,
                at(d.store.data_extent()),
                at(d.store.used_extent()),
                t_xml,
                pieces.len() - 1,
                t_formulas,
                t_store
            ),
        ));
    }
    Some(d)
}

/// Reads an .xlsx file's sheets. Returns the workbook and, by sheet index, the XML around each
/// sheet's cell data. None if this reader can't handle the file (the umya reader is used then).
pub fn read(path: &Path, books: &[String]) -> Option<(Workbook, Vec<String>)> {
    let prof = crate::profiling();
    let t0 = std::time::Instant::now();
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).ok()?).ok()?;
    let list = sheet_list(&mut z)?;
    let mut wb = Workbook::empty();
    let st = super::xlsx_styles::read_zip(&mut z)?;
    wb.theme = st.theme.clone();
    // the first format is the one unformatted cells have
    if let Some(s) = st.cells.first() {
        wb.set_default_style(s.clone());
    }
    wb.cell_styles = st.named.clone();
    wb.recent_colours = st.recent.clone();
    let styles: Vec<u32> = st.cells.iter().map(|s| wb.intern_style(s.clone())).collect();
    let plain = wb.plain_style();
    let sst_part = super::xlsx_charts::rels_of(&mut z, "xl/workbook.xml").into_values().find(|(_, ty)| ty.ends_with("/sharedStrings")).map(|(p, _)| p);
    let mixed = AtomicBool::new(false);
    let sst = match sst_part {
        Some(p) if z.file_names().any(|n| n == p) => shared_strings(&part_bytes(&mut z, &p)?, &mixed)?,
        _ => Vec::new(),
    };
    if prof {
        eprintln!("fast read: styles and {} shared strings {:.2?}", sst.len(), t0.elapsed());
    }
    // progress: by uncompressed size of the sheets
    let sizes: Vec<usize> = list.iter().map(|(_, p, _)| z.by_name(p).map(|e| e.size() as usize).unwrap_or(0)).collect();
    let total = sizes.iter().sum::<usize>().max(1);
    let done = AtomicUsize::new(0);
    drop(z);
    let cx = Ctx { sst: &sst, styles: &styles, books, palette: &st.palette, plain, mixed: &mixed };
    let sheets: Vec<Option<SheetData>> = list
        .par_iter()
        .zip(sizes.par_iter())
        .map(|((_, part, _), size)| {
            // each thread unpacks its own sheet
            let mut z = zip::ZipArchive::new(std::fs::File::open(path).ok()?).ok()?;
            let xml = part_bytes(&mut z, part)?;
            let d = parse_sheet(&xml, &cx);
            let n = done.fetch_add(*size, Ordering::Relaxed) + size;
            crate::progress::set(n as f32 / total as f32);
            d
        })
        .collect();
    if prof {
        // one line per sheet, by name, the largest first
        let mut lines: Vec<(usize, &str, &str)> = list.iter().zip(&sheets).filter_map(|((name, _, _), d)| d.as_ref()?.log.as_ref().map(|(n, l)| (*n, name.as_str(), l.as_str()))).collect();
        lines.sort_by(|a, b| b.0.cmp(&a.0));
        for (_, name, l) in lines {
            eprintln!("  sheet \"{}\": {}", name, l);
        }
        eprintln!("fast read: sheets {:.2?}", t0.elapsed());
    }
    if mixed.into_inner() {
        wb.lost.push(MIXED.into());
    }
    let mut outside = Vec::with_capacity(list.len());
    let mut filters = vec![];
    for ((name, _, hidden), d) in list.iter().zip(sheets) {
        let d = d?;
        let mut sh = Sheet::new(name);
        sh.hidden = *hidden;
        sh.cells = d.store;
        sh.spill.extend(d.spill);
        sh.spill_src.extend(d.spill_src);
        for (c, w) in d.col_widths {
            sh.col_widths.insert(c, w);
        }
        sh.hidden_cols.extend(d.hidden_cols);
        sh.col_outline.extend(d.col_outline);
        sh.def_col_width = d.def_col_width;
        sh.def_row_height = d.def_row_height;
        sh.show_gridlines = !d.no_gridlines;
        sh.zoom = d.zoom.unwrap_or(1.0);
        sh.col_styles.extend(d.col_styles);
        sh.row_styles.extend(d.row_styles);
        let std_h = d.def_row_height.unwrap_or(crate::workbook::DEFAULT_ROW_HEIGHT);
        sh.row_heights.extend(d.row_heights.into_iter().filter(|(_, h)| *h != std_h));
        sh.hidden_rows.extend(d.hidden_rows);
        sh.row_outline.extend(d.row_outline);
        sh.merges = d.merges;
        if let Some((x, y)) = d.freeze {
            sh.freeze_cols = x;
            sh.freeze_rows = y;
        }
        if let Some(n) = d.autofilter {
            if let Some(range) = n.get("ref").and_then(parse_range) {
                sh.autofilter = Some(AutoFilter { range, filters: HashMap::new() });
                filters.push((wb.sheets.len(), n));
            }
        }
        sh.tab_color = d.tab_color;
        wb.sheets.push(sh);
        outside.push(d.outside);
    }
    for (i, n) in &filters {
        if let Some(range) = wb.sheets[*i].autofilter.as_ref().map(|a| a.range) {
            let f = super::xlsx_filters::apply(&mut wb, *i, range, n);
            if let Some(a) = wb.sheets[*i].autofilter.as_mut() {
                a.filters = f;
            }
        }
    }
    if prof {
        eprintln!("fast read: stored {:.2?}", t0.elapsed());
    }
    Some((wb, outside))
}
