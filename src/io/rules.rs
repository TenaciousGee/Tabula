//! Data validation in .ods and .xls files.

use super::ods_read::{args, odf_range, para_text};
use super::xls_formula::{Encoder, NameTokens, name_number};
use super::{excel_to_odf_formula, odf_to_excel_formula};
use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::formula::parser::{Expr, RefTok, TokKind, rewrite, rewrite_refs};
use crate::formula::refs::shift_formula;
use crate::validation::*;
use crate::value::{number_to_string, parse_number_text};
use crate::workbook::Workbook;
use quick_xml::events::{BytesStart, Event};
use std::fmt::Write;

/// A limit from a file as the dialog shows it: dates and times aren't left as numbers.
pub fn shown_limit(kind: DvKind, n: f64) -> String {
    match kind {
        DvKind::Date => crate::numfmt::format_number(n, "dd/mm/yyyy").text,
        DvKind::Time => crate::numfmt::format_number(n, "hh:mm:ss").text,
        _ => number_to_string(n),
    }
}

fn anchor(v: &Validation) -> (u32, u32) {
    v.ranges.first().map(|g| (g.r1, g.c1)).unwrap_or((0, 0))
}

/// The text of a formula given for a rule, which may have come without its =.
fn body(t: &str) -> &str {
    let t = t.trim();
    t.strip_prefix('=').unwrap_or(t)
}

/// The choices of a list that's typed out, or None if it's a range or formula.
fn choices(v: &Validation) -> Option<Vec<&str>> {
    (!v.f1.trim().starts_with('=')).then(|| v.f1.split(',').map(|s| s.trim()).filter(|s| !s.is_empty()).collect())
}

// ---------------------------------------------------------------------------
// OpenDocument
// ---------------------------------------------------------------------------

fn quoted(s: &str) -> String {
    format!("\"{}\"", s.replace('"', "\"\""))
}

/// What a rule asks for, as an OpenDocument condition.
fn condition(wb: &Workbook, si: usize, v: &Validation) -> String {
    let (r, c) = anchor(v);
    let formula = |t: &str| excel_to_odf_formula(&crate::tables::to_plain(wb, si, r, c, body(t))).trim_start_matches("of:=").to_string();
    let limit = |t: &str| match parse_number_text(t.trim()) {
        _ if t.trim().starts_with('=') => formula(t),
        Some((n, _)) => number_to_string(n),
        None => quoted(t.trim()),
    };
    let what = match v.kind {
        DvKind::Any => return String::new(),
        DvKind::List => {
            return match choices(v) {
                Some(l) => format!("of:cell-content-is-in-list({})", l.iter().map(|s| quoted(s)).collect::<Vec<_>>().join(";")),
                None => format!("of:cell-content-is-in-list({})", formula(&v.f1)),
            };
        }
        DvKind::Custom => return format!("of:is-true-formula({})", formula(&v.f1)),
        DvKind::Whole => "cell-content-is-whole-number() and ",
        DvKind::Decimal => "cell-content-is-decimal-number() and ",
        DvKind::Date => "cell-content-is-date() and ",
        DvKind::Time => "cell-content-is-time() and ",
        DvKind::TextLength => "",
    };
    let len = v.kind == DvKind::TextLength;
    let test = match v.op {
        DvOp::Between | DvOp::NotBetween => {
            let not = if v.op == DvOp::NotBetween { "not-" } else { "" };
            format!("cell-content-{}is-{}between({},{})", if len { "text-length-" } else { "" }, not, limit(&v.f1), limit(&v.f2))
        }
        op => {
            let sign = match op {
                DvOp::Equal => "=",
                DvOp::NotEqual => "!=",
                DvOp::Greater => ">",
                DvOp::Less => "<",
                DvOp::GreaterEq => ">=",
                _ => "<=",
            };
            format!("cell-content{}(){}{}", if len { "-text-length" } else { "" }, sign, limit(&v.f1))
        }
    };
    format!("of:{}{}", what, test)
}

/// The rules of every sheet as content-validation elements. The names that cells use are the
/// sheet's and rule's numbers.
pub fn odf_xml(wb: &Workbook) -> String {
    let mut out = String::new();
    for (si, sh) in wb.sheets.iter().enumerate() {
        for (k, v) in sh.validations.iter().enumerate() {
            let cond = condition(wb, si, v);
            let (r, c) = anchor(v);
            let _ = write!(out, "<table:content-validation table:name=\"{}\"", odf_name(si, k));
            if !cond.is_empty() {
                let _ = write!(out, " table:condition=\"{}\"", super::ods::esc(&cond));
            }
            let _ = write!(out, " table:allow-empty-cell=\"{}\"", v.ignore_blank);
            if v.kind == DvKind::List {
                let _ = write!(out, " table:display-list=\"{}\"", if v.dropdown { "unsorted" } else { "no" });
            }
            let _ = write!(out, " table:base-cell-address=\"{}\">", super::ods::esc(&super::ods::odf_address(&sh.name, &Range::cell(r, c))));
            let mut message = |el: &str, title: &str, text: &str, show: bool, more: &str| {
                let title = if title.is_empty() { String::new() } else { format!(" table:title=\"{}\"", super::ods::esc(title).replace('\n', "&#10;")) };
                let text = if text.is_empty() { String::new() } else { super::ods::paragraphs(text) };
                let _ = write!(out, "<table:{0}{1}{2} table:display=\"{3}\">{4}</table:{0}>", el, more, title, show, text);
            };
            message("help-message", &v.input_title, &v.input_msg, v.show_input, "");
            let alert = match v.alert {
                DvAlert::Stop => "stop",
                DvAlert::Warning => "warning",
                DvAlert::Information => "information",
            };
            message("error-message", &v.error_title, &v.error_msg, v.show_error, &format!(" table:message-type=\"{}\"", alert));
            out.push_str("</table:content-validation>");
        }
    }
    if out.is_empty() { out } else { format!("<table:content-validations>{}</table:content-validations>", out) }
}

pub fn odf_name(sheet: usize, rule: usize) -> String {
    format!("val{}_{}", sheet + 1, rule + 1)
}

/// A rule read from an OpenDocument file, before it's known which cells have it.
pub struct OdfRule {
    pub name: String,
    rule: Validation,
    base: (u32, u32),
}

impl OdfRule {
    /// The rule for these cells.
    pub fn on(&self, ranges: Vec<Range>) -> Validation {
        let mut v = Validation { ranges, ..self.rule.clone() };
        let (r, c) = anchor(&v);
        let (dr, dc) = (r as i64 - self.base.0 as i64, c as i64 - self.base.1 as i64);
        for f in [&mut v.f1, &mut v.f2] {
            if let Some(b) = f.strip_prefix('=') {
                *f = format!("={}", shift_formula(b, dr, dc));
            }
        }
        v
    }
}

/// Reads content-validation elements; the second result tells whether some couldn't be understood.
pub fn from_odf(xml: &str) -> (Vec<OdfRule>, bool) {
    let mut out: Vec<OdfRule> = vec![];
    let mut lost = false;
    let mut r = quick_xml::Reader::from_str(xml);
    let get = |e: &BytesStart, k: &str| e.attributes().with_checks(false).flatten().find(|a| a.key.local_name().as_ref() == k.as_bytes()).and_then(|a| a.unescape_value().ok()).map(|v| v.into_owned());
    loop {
        let Ok(ev) = r.read_event() else { break };
        let empty = matches!(ev, Event::Empty(_));
        match ev {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                b"content-validation" => {
                    let mut v = Validation { show_input: false, show_error: false, ignore_blank: get(&e, "allow-empty-cell").is_none_or(|x| x != "false"), dropdown: get(&e, "display-list").is_none_or(|x| x != "no" && x != "none"), ..Default::default() };
                    if let Some(c) = get(&e, "condition").filter(|c| !c.trim().is_empty()) {
                        match parse_condition(&c) {
                            Some((kind, op, f1, f2)) => (v.kind, v.op, v.f1, v.f2) = (kind, op, f1, f2),
                            None => lost = true,
                        }
                    }
                    let base = get(&e, "base-cell-address").and_then(|a| odf_range(&a)).map(|x| (x.1.r1, x.1.c1)).unwrap_or((0, 0));
                    out.push(OdfRule { name: get(&e, "name").unwrap_or_default(), rule: v, base });
                }
                k @ (b"help-message" | b"error-message") => {
                    let help = k == b"help-message";
                    let (title, show) = (get(&e, "title").unwrap_or_default(), get(&e, "display").is_some_and(|x| x == "true"));
                    let kind = get(&e, "message-type").unwrap_or_default();
                    let text = if empty { String::new() } else { r.read_to_end(e.name()).ok().and_then(|s| xml.get(s.start as usize..s.end as usize)).map(para_text).unwrap_or_default() };
                    let Some(v) = out.last_mut().map(|o| &mut o.rule) else { continue };
                    if help {
                        (v.show_input, v.input_title, v.input_msg) = (show, title, text);
                    } else {
                        (v.show_error, v.error_title, v.error_msg) = (show, title, text);
                        v.alert = match kind.as_str() {
                            "warning" => DvAlert::Warning,
                            "information" => DvAlert::Information,
                            _ => DvAlert::Stop,
                        };
                    }
                }
                b"error-macro" => lost = true,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    (out, lost)
}

fn unquote(s: &str) -> Option<String> {
    let t = s.trim().strip_prefix('"')?.strip_suffix('"')?;
    (!t.replace("\"\"", "").contains('"')).then(|| t.replace("\"\"", "\""))
}

fn parse_condition(s: &str) -> Option<(DvKind, DvOp, String, String)> {
    let s = s.trim();
    let s = ["of:", "oooc:", "msoxl:"].iter().find_map(|p| s.strip_prefix(p)).unwrap_or(s).trim();
    let inner = |name: &str| s.strip_prefix(name).map(|x| x.trim_start()).and_then(|x| x.strip_prefix('(')).and_then(|x| x.trim_end().strip_suffix(')'));
    let formula = |x: &str| format!("={}", odf_to_excel_formula(x.trim()));
    if let Some(x) = inner("cell-content-is-in-list") {
        let parts = args(x, ';');
        let texts: Option<Vec<String>> = parts.iter().map(|p| unquote(p).or_else(|| p.trim().parse::<f64>().ok().map(number_to_string))).collect();
        let f = match texts {
            // (a comma in a choice can't be told from the one between two)
            Some(t) if t.iter().any(|t| t.contains(',')) => return None,
            Some(t) => t.join(","),
            None => formula(x),
        };
        return Some((DvKind::List, DvOp::Between, f, String::new()));
    }
    if let Some(x) = inner("is-true-formula") {
        return Some((DvKind::Custom, DvOp::Between, formula(x), String::new()));
    }
    let mut kind = DvKind::Decimal;
    let mut s = s;
    for (n, k) in [("whole-number", DvKind::Whole), ("decimal-number", DvKind::Decimal), ("date", DvKind::Date), ("time", DvKind::Time)] {
        if let Some(rest) = s.strip_prefix("cell-content-is-").and_then(|x| x.strip_prefix(n)).and_then(|x| x.trim_start().strip_prefix("()")) {
            kind = k;
            s = rest.trim_start().strip_prefix("and")?.trim_start();
            break;
        }
    }
    let s = match s.strip_prefix("cell-content-text-length") {
        Some(x) => {
            kind = DvKind::TextLength;
            x
        }
        None => s.strip_prefix("cell-content")?,
    };
    let limit = |x: &str| match x.trim().parse::<f64>() {
        Ok(n) => shown_limit(kind, n),
        Err(_) => formula(x),
    };
    if let Some(x) = s.strip_prefix("()") {
        let x = x.trim_start();
        for (sign, op) in [("!=", DvOp::NotEqual), ("<>", DvOp::NotEqual), (">=", DvOp::GreaterEq), ("<=", DvOp::LessEq), (">", DvOp::Greater), ("<", DvOp::Less), ("=", DvOp::Equal)] {
            if let Some(y) = x.strip_prefix(sign) {
                return Some((kind, op, limit(y), String::new()));
            }
        }
        return None;
    }
    let (op, x) = match s.strip_prefix("-is-between") {
        Some(x) => (DvOp::Between, x),
        None => (DvOp::NotBetween, s.strip_prefix("-is-not-between")?),
    };
    let x = x.trim().strip_prefix('(')?.strip_suffix(')')?;
    let p = args(x, ',');
    if p.len() != 2 {
        return None;
    }
    Some((kind, op, limit(&p[0]), limit(&p[1])))
}

/// Which rule each cell of a sheet has: the first that covers it.
pub fn areas(rules: &[Validation]) -> Vec<(Range, usize)> {
    let mut out: Vec<(Range, usize)> = vec![];
    for (k, v) in rules.iter().enumerate() {
        let earlier = out.len();
        for g in &v.ranges {
            let mut left = vec![*g];
            for (o, _) in &out[..earlier] {
                left = left.into_iter().flat_map(|x| subtract(x, *o)).collect();
            }
            for x in left {
                // (a rule may name the same cells twice)
                let mut fresh = vec![x];
                for (o, _) in &out[earlier..] {
                    fresh = fresh.into_iter().flat_map(|x| subtract(x, *o)).collect();
                }
                out.extend(fresh.into_iter().map(|x| (x, k)));
            }
        }
    }
    out.sort_by_key(|a| (a.0.r1, a.0.c1));
    out
}

// ---------------------------------------------------------------------------
// Excel 97-2003
// ---------------------------------------------------------------------------

/// The DV records of a sheet's rules, and how many rules couldn't be held.
pub fn xls_records(wb: &Workbook, si: usize, table: &[NameTokens]) -> (Vec<Vec<u8>>, usize) {
    let sh = &wb.sheets[si];
    let mut out = vec![];
    let mut lost = 0;
    for v in &sh.validations {
        match xls_rule(wb, si, v, table) {
            Some(r) => out.extend(r),
            None => lost += 1,
        }
    }
    out.truncate(65534);
    (out, lost)
}

fn xls_rule(wb: &Workbook, si: usize, v: &Validation, table: &[NameTokens]) -> Option<Vec<Vec<u8>>> {
    let ranges: Vec<Range> = v.ranges.iter().filter(|g| g.r1 < 65536 && g.c1 < 256).map(|g| Range { r2: g.r2.min(65535), c2: g.c2.min(255), ..*g }).collect();
    if ranges.is_empty() {
        return None;
    }
    let (r, c) = anchor(v);
    let own = &wb.sheets[si].name;
    let sheet = |_: &str| None;
    // (names that belong to other sheets can't be used in a rule)
    let name = |raw: &str| name_number(wb, si, raw, |f| table.iter().position(|t| (t.sheet, t.at) == f)).filter(|n| n.2.is_none());
    let enc = Encoder { sheet: &sheet, base: Some((r, c)), name: &name };
    let parse = |t: &str| -> Option<Expr> {
        let f = crate::tables::to_plain(wb, si, r, c, body(t)).into_owned();
        let f = rewrite_refs(&f, |r| RefTok { sheet: r.sheet.clone().filter(|s| !s.eq_ignore_ascii_case(own)), ..r.clone() });
        // cells on other sheets can only be reached this way in old files' rules
        let mut fixed = true;
        let f = rewrite(&f, |k| match k {
            TokKind::Ref(r) if r.sheet.is_some() && !r.invalid => {
                fixed &= r.abs == [true; 4];
                Some(format!("INDIRECT(\"{}\")", r.to_text().replace('"', "\"\"")))
            }
            _ => None,
        });
        crate::formula::parse(&f).ok().filter(|_| fixed)
    };
    let limit = |t: &str| -> Option<Vec<u8>> {
        if t.trim().starts_with('=') {
            return enc.encode(&parse(t)?);
        }
        match parse_number_text(t.trim()) {
            Some((n, _)) => enc.encode(&Expr::Num(n)),
            None if t.trim().is_empty() => Some(vec![]),
            None => enc.encode(&Expr::Str(t.trim().to_string())),
        }
    };
    let mut typed = false;
    let (f1, f2) = match v.kind {
        DvKind::Any => (vec![], vec![]),
        DvKind::Custom => (enc.encode(&parse(&v.f1)?)?, vec![]),
        DvKind::List => match choices(v) {
            Some(l) => {
                let u: Vec<u16> = l.join("\0").encode_utf16().collect();
                if u.len() > 255 {
                    return None;
                }
                typed = true;
                let mut t = vec![0x17, u.len() as u8, 1];
                t.extend(u.iter().flat_map(|c| c.to_le_bytes()));
                (t, vec![])
            }
            None => (enc.encode_cells(&parse(&v.f1)?)?, vec![]),
        },
        _ => (limit(&v.f1)?, if v.op.two_values() { limit(&v.f2)? } else { vec![] }),
    };
    let place = |x: &[DvKind]| x.iter().position(|k| *k == v.kind).unwrap_or(0) as u32;
    let op = DvOp::ALL.iter().position(|o| *o == v.op).unwrap_or(0) as u32;
    let flags = place(&XLS_KINDS)
        | (v.alert as u32) << 4
        | (typed as u32) << 7
        | (v.ignore_blank as u32) << 8
        | ((v.kind == DvKind::List && !v.dropdown) as u32) << 9
        | (v.show_input as u32) << 18
        | (v.show_error as u32) << 19
        | if v.kind.has_op() { op << 20 } else { 0 };
    let mut d = flags.to_le_bytes().to_vec();
    for (t, max) in [(&v.input_title, 32), (&v.error_title, 32), (&v.input_msg, 255), (&v.error_msg, 225)] {
        // an empty text is kept as a character 0
        d.extend(super::xls::xl_string16(if t.is_empty() { "\0" } else { t }, max));
    }
    for t in [f1, f2] {
        d.extend((t.len() as u16).to_le_bytes());
        d.extend([0, 0]);
        d.extend(t);
    }
    Some(
        ranges
            .chunks(432)
            .map(|g| {
                let mut d = d.clone();
                d.extend((g.len() as u16).to_le_bytes());
                d.extend(g.iter().flat_map(|g| [g.r1, g.r2, g.c1, g.c2]).flat_map(|v| (v as u16).to_le_bytes()));
                d
            })
            .collect(),
    )
}

const XLS_KINDS: [DvKind; 8] = [DvKind::Any, DvKind::Whole, DvKind::Decimal, DvKind::List, DvKind::Date, DvKind::Time, DvKind::TextLength, DvKind::Custom];

/// A rule from a DV record's fields; None if its formulas can't be read. `own` is its sheet.
pub fn from_xls(flags: u32, texts: [String; 4], tokens: [&[u8]; 2], ranges: Vec<Range>, own: &str, decode: &dyn Fn(&[u8]) -> Option<String>) -> Option<Validation> {
    let kind = XLS_KINDS.get((flags & 15) as usize).copied()?;
    let mut f = [String::new(), String::new()];
    for (k, t) in tokens.iter().enumerate() {
        if t.is_empty() || kind == DvKind::Any {
            continue;
        }
        let text = decode(t)?;
        if let (DvKind::List, Some(l)) = (kind, unquote(&text)) {
            f[k] = l.replace('\0', ",");
            continue;
        }
        f[k] = match text.parse::<f64>() {
            Ok(n) => shown_limit(kind, n),
            Err(_) => format!("={}", direct(&text, own)),
        };
    }
    let [f1, mut f2] = f;
    // (a second value is there whether it's used or not)
    let op = if kind.has_op() { DvOp::ALL.get((flags >> 20 & 15) as usize).copied().unwrap_or_default() } else { DvOp::Between };
    if !(kind.has_op() && op.two_values()) {
        f2.clear();
    }
    let whole = |g: Range| Range { r2: if g.r2 == 65535 { MAX_ROWS - 1 } else { g.r2 }, c2: if g.c2 == 255 { MAX_COLS - 1 } else { g.c2 }, ..g };
    let text = |s: &String| s.trim_matches('\0').replace("\r\n", "\n");
    Some(Validation {
        ranges: ranges.into_iter().map(whole).collect(),
        kind,
        op,
        f1,
        f2,
        ignore_blank: flags & 1 << 8 != 0,
        dropdown: flags & 1 << 9 == 0,
        show_input: flags & 1 << 18 != 0,
        input_title: text(&texts[0]),
        input_msg: text(&texts[2]),
        show_error: flags & 1 << 19 != 0,
        alert: match flags >> 4 & 7 {
            1 => DvAlert::Warning,
            2 => DvAlert::Information,
            _ => DvAlert::Stop,
        },
        error_title: text(&texts[1]),
        error_msg: text(&texts[3]),
    })
}

/// INDIRECT("Lists!$A$1:$A$9"), the way round old files not allowing other sheets in a rule, as
/// the reference itself; and the rule's own sheet left out.
fn direct(f: &str, own: &str) -> String {
    static RE: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(|| regex::Regex::new(r#"(?i)\bINDIRECT\("((?:[^"]|"")*)"\)"#).unwrap());
    let f = RE.replace_all(f, |c: &regex::Captures| {
        let t = c[1].replace("\"\"", "\"");
        match crate::formula::parse(&t) {
            Ok(Expr::Ref(r)) if r.sheet.is_some() && r.abs == [true; 4] => t,
            _ => c[0].to_string(),
        }
    });
    rewrite_refs(&f, |r| RefTok { sheet: r.sheet.clone().filter(|s| !s.eq_ignore_ascii_case(own)), ..r.clone() })
}
