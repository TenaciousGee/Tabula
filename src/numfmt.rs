//! Excel number format engine (format codes such as `#,##0.00;[Red]-#,##0.00`, dates, fractions,
//! scientific, text sections, colours and conditions) plus Excel serial date helpers.

use crate::value::{InputFormat, Value, number_to_string, round15};
use chrono::{Datelike, NaiveDate, NaiveDateTime, NaiveTime, Timelike};

// ---------------------------------------------------------------------------
// Serial dates (1900 date system, including Excel's deliberate 29-Feb-1900 bug)
// ---------------------------------------------------------------------------

pub fn date_to_serial(y: i32, m: u32, d: u32) -> Option<f64> {
    let date = NaiveDate::from_ymd_opt(y, m, d)?;
    Some(naive_to_serial(date))
}

pub fn naive_to_serial(date: NaiveDate) -> f64 {
    let base = NaiveDate::from_ymd_opt(1899, 12, 31).unwrap();
    let mut days = (date - base).num_days() as f64;
    if days >= 60.0 {
        days += 1.0; // phantom 29 Feb 1900
    }
    days
}

/// Excel DATE(y,m,d) semantics: months/days overflow, years 0..1899 add 1900.
pub fn excel_date(y: f64, m: f64, d: f64) -> Option<f64> {
    let mut y = y.trunc() as i64;
    if (0..1900).contains(&y) {
        y += 1900;
    }
    if !(1900..=9999).contains(&y) {
        return None;
    }
    let m = m.trunc() as i64;
    let total_m = y * 12 + (m - 1);
    let yy = total_m.div_euclid(12);
    let mm = total_m.rem_euclid(12) + 1;
    let first = NaiveDate::from_ymd_opt(yy as i32, mm as u32, 1)?;
    let s = naive_to_serial(first) + d.trunc() - 1.0;
    // Excel quirk: DATE(1900,2,29) = 60
    if yy == 1900 && mm == 2 && d.trunc() == 29.0 {
        return Some(60.0);
    }
    if !(0.0..=2958465.0).contains(&s) { None } else { Some(s) }
}

/// Serial to (year, month, day). Serial 60 is 29 Feb 1900; 0 is 0 Jan 1900.
pub fn serial_to_ymd(serial: f64) -> Option<(i32, u32, u32)> {
    let s = serial.floor() as i64;
    if !(0..=2958465).contains(&s) {
        return None;
    }
    if s == 0 {
        return Some((1900, 1, 0));
    }
    if s == 60 {
        return Some((1900, 2, 29));
    }
    let adj = if s > 60 { s - 1 } else { s };
    let base = NaiveDate::from_ymd_opt(1899, 12, 31).unwrap();
    let d = base + chrono::Duration::days(adj);
    Some((d.year(), d.month(), d.day()))
}

pub fn serial_to_naive(serial: f64) -> Option<NaiveDate> {
    let (y, m, d) = serial_to_ymd(serial)?;
    if d == 0 || (y == 1900 && m == 2 && d == 29) {
        return NaiveDate::from_ymd_opt(1900, 3, 1);
    }
    NaiveDate::from_ymd_opt(y, m, d)
}

/// Excel WEEKDAY default (1 = Sunday). Serial 0 is a Saturday in Excel.
pub fn weekday_sun1(serial: f64) -> u32 {
    let s = serial.floor() as i64;
    (((s + 6) % 7 + 7) % 7 + 1) as u32
}

pub fn now_serial() -> f64 {
    let now = chrono::Local::now().naive_local();
    naive_to_serial(now.date()) + (now.time().num_seconds_from_midnight() as f64) / 86400.0
}

pub fn today_serial() -> f64 {
    naive_to_serial(chrono::Local::now().date_naive())
}

const MONTHS: [&str; 12] = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS: [&str; 7] = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

fn month_from_name(s: &str) -> Option<u32> {
    let l = s.to_ascii_lowercase();
    if l.len() < 3 {
        return None;
    }
    MONTHS.iter().position(|m| m.to_ascii_lowercase().starts_with(&l) || (l.len() >= 3 && m.to_ascii_lowercase().starts_with(&l[..3]) && l.len() <= m.len() && m.to_ascii_lowercase().starts_with(&l))).map(|i| i as u32 + 1)
}

fn parse_time_part(t: &str) -> Option<f64> {
    let t = t.trim();
    let lower = t.to_ascii_lowercase();
    let (core, pm) = if let Some(c) = lower.strip_suffix("pm") {
        (c.trim().to_string(), Some(true))
    } else if let Some(c) = lower.strip_suffix("am") {
        (c.trim().to_string(), Some(false))
    } else {
        (lower.clone(), None)
    };
    let parts: Vec<&str> = core.split(':').collect();
    if parts.len() < 2 && pm.is_none() {
        return None;
    }
    if parts.len() > 3 {
        return None;
    }
    let mut h: f64 = parts[0].trim().parse().ok()?;
    let m: f64 = if parts.len() > 1 { parts[1].trim().parse().ok()? } else { 0.0 };
    let s: f64 = if parts.len() > 2 { parts[2].trim().parse().ok()? } else { 0.0 };
    if m >= 60.0 || s >= 60.0 {
        return None;
    }
    if let Some(p) = pm {
        if h > 12.0 {
            return None;
        }
        if h == 12.0 {
            h = 0.0;
        }
        if p {
            h += 12.0;
        }
    }
    Some((h * 3600.0 + m * 60.0 + s) / 86400.0)
}

/// Parse typed dates/times (UK order d/m/y, ISO y-m-d, "31 Dec 2024", "Dec-24", "14:30").
pub fn parse_datetime_text(t: &str) -> Option<(f64, InputFormat)> {
    let t = t.trim();
    if let Some(tm) = parse_time_part(t) {
        let has_secs = t.matches(':').count() == 2;
        let ampm = t.to_ascii_lowercase().ends_with('m');
        let f = match (has_secs, ampm) {
            (true, true) => "h:mm:ss AM/PM",
            (true, false) => "hh:mm:ss",
            (false, true) => "h:mm AM/PM",
            (false, false) => "hh:mm",
        };
        return Some((tm, InputFormat::Time(f.into())));
    }
    // date + time
    if let Some((d, tm)) = t.split_once(' ') {
        if let (Some((ds, _)), Some(ts)) = (parse_date_only(d), parse_time_part(tm)) {
            return Some((ds + ts, InputFormat::Date("dd/mm/yyyy hh:mm".into())));
        }
    }
    parse_date_only(t).map(|(s, f)| (s, InputFormat::Date(f)))
}

fn parse_date_only(t: &str) -> Option<(f64, String)> {
    let seps = ['/', '-', ' ', '.'];
    let parts: Vec<&str> = t.split(|c| seps.contains(&c)).filter(|p| !p.is_empty()).map(|p| p.trim_end_matches(',')).collect();
    if parts.len() < 2 || parts.len() > 3 {
        return None;
    }
    let num = |s: &str| -> Option<i64> { if s.bytes().all(|c| c.is_ascii_digit()) && !s.is_empty() { s.parse().ok() } else { None } };
    let fix_year = |y: i64, s: &str| -> i64 {
        if s.len() <= 2 { if y < 30 { 2000 + y } else { 1900 + y } } else { y }
    };
    let cur_year = chrono::Local::now().year() as i64;
    let (y, m, d, fmt): (i64, i64, i64, &str);
    if parts.len() == 3 {
        if let (Some(a), Some(b), Some(c)) = (num(parts[0]), num(parts[1]), num(parts[2])) {
            if parts[0].len() == 4 {
                y = a; m = b; d = c; fmt = "dd/mm/yyyy";
            } else {
                d = a; m = b; y = fix_year(c, parts[2]); fmt = "dd/mm/yyyy";
            }
        } else if let (Some(a), Some(mm), Some(c)) = (num(parts[0]), month_from_name(parts[1]), num(parts[2])) {
            d = a; m = mm as i64; y = fix_year(c, parts[2]); fmt = "dd-mmm-yy";
        } else if let (Some(mm), Some(a), Some(c)) = (month_from_name(parts[0]), num(parts[1]), num(parts[2])) {
            d = a; m = mm as i64; y = fix_year(c, parts[2]); fmt = "dd-mmm-yy";
        } else {
            return None;
        }
    } else {
        if let (Some(a), Some(b)) = (num(parts[0]), num(parts[1])) {
            if t.contains('.') { return None; }
            if b > 12 { return None; }
            d = a; m = b; y = cur_year; fmt = "dd-mmm";
        } else if let (Some(a), Some(mm)) = (num(parts[0]), month_from_name(parts[1])) {
            d = a; m = mm as i64; y = cur_year; fmt = "dd-mmm";
        } else if let (Some(mm), Some(c)) = (month_from_name(parts[0]), num(parts[1])) {
            if parts[1].len() <= 2 && c <= 31 && c >= 1 && parts[1].len() == 2 && false {
                return None;
            }
            d = 1; m = mm as i64; y = fix_year(c, parts[1]); fmt = "mmm-yy";
        } else {
            return None;
        }
    }
    if !(1..=12).contains(&m) || !(1..=31).contains(&d) || !(1900..=9999).contains(&y) {
        return None;
    }
    NaiveDate::from_ymd_opt(y as i32, m as u32, d as u32)?;
    Some((date_to_serial(y as i32, m as u32, d as u32)?, fmt.into()))
}

// ---------------------------------------------------------------------------
// Format engine
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Formatted {
    pub text: String,
    pub color: Option<u32>,
    /// Byte index where a `*` fill occurs (accounting formats): text before is left aligned,
    /// text after is right aligned.
    pub fill_at: Option<usize>,
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Lit(String),
    Zero,
    Hash,
    Q,
    Dot,
    Comma,
    Percent,
    Exp(bool),
    At,
    Fill,
    Slash,
    Date(String),
    AmPm(String),
    Elapsed(char, usize),
}

#[derive(Clone, Debug, Default)]
struct Section {
    toks: Vec<Tok>,
    color: Option<u32>,
    cond: Option<(String, f64)>,
    is_date: bool,
    is_text: bool,
}

fn named_color(s: &str) -> Option<u32> {
    Some(match s.to_ascii_lowercase().as_str() {
        "black" => 0x000000,
        "blue" => 0x0000FF,
        "cyan" => 0x00FFFF,
        "green" => 0x00FF00,
        "magenta" => 0xFF00FF,
        "red" => 0xFF0000,
        "white" => 0xFFFFFF,
        "yellow" => 0xFFFF00,
        _ => {
            let l = s.to_ascii_lowercase();
            if let Some(n) = l.strip_prefix("color") {
                let n: usize = n.trim().parse().ok()?;
                const PAL: [u32; 8] = [0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF];
                return PAL.get(n.saturating_sub(1) % 8).copied();
            }
            return None;
        }
    })
}

fn split_sections(fmt: &str) -> Vec<String> {
    let mut out = vec![String::new()];
    let mut chars = fmt.chars().peekable();
    let mut in_q = false;
    let mut in_b = false;
    while let Some(c) = chars.next() {
        match c {
            '"' if !in_b => {
                in_q = !in_q;
                out.last_mut().unwrap().push(c);
            }
            '[' if !in_q => {
                in_b = true;
                out.last_mut().unwrap().push(c);
            }
            ']' if !in_q => {
                in_b = false;
                out.last_mut().unwrap().push(c);
            }
            '\\' if !in_q => {
                out.last_mut().unwrap().push(c);
                if let Some(n) = chars.next() {
                    out.last_mut().unwrap().push(n);
                }
            }
            ';' if !in_q && !in_b => out.push(String::new()),
            _ => out.last_mut().unwrap().push(c),
        }
    }
    out
}

fn parse_section(s: &str) -> Section {
    let mut sec = Section::default();
    let ch: Vec<char> = s.chars().collect();
    let mut i = 0;
    let mut toks: Vec<Tok> = Vec::new();
    let push_lit = |toks: &mut Vec<Tok>, s: &str| {
        if let Some(Tok::Lit(l)) = toks.last_mut() {
            l.push_str(s);
        } else {
            toks.push(Tok::Lit(s.to_string()));
        }
    };
    while i < ch.len() {
        let c = ch[i];
        match c {
            '"' => {
                let mut j = i + 1;
                let mut lit = String::new();
                while j < ch.len() && ch[j] != '"' {
                    lit.push(ch[j]);
                    j += 1;
                }
                push_lit(&mut toks, &lit);
                i = j + 1;
                continue;
            }
            '\\' => {
                if i + 1 < ch.len() {
                    push_lit(&mut toks, &ch[i + 1].to_string());
                }
                i += 2;
                continue;
            }
            '_' => {
                push_lit(&mut toks, " ");
                i += 2;
                continue;
            }
            '*' => {
                toks.push(Tok::Fill);
                i += 2;
                continue;
            }
            '[' => {
                let mut j = i + 1;
                let mut inner = String::new();
                while j < ch.len() && ch[j] != ']' {
                    inner.push(ch[j]);
                    j += 1;
                }
                i = j + 1;
                let li = inner.to_ascii_lowercase();
                if let Some(col) = named_color(&inner) {
                    sec.color = Some(col);
                } else if let Some(rest) = inner.strip_prefix('$') {
                    // [$£-809] currency/locale
                    let sym = rest.split('-').next().unwrap_or("");
                    push_lit(&mut toks, sym);
                } else if inner.starts_with(['<', '>', '=']) {
                    let opn: String = inner.chars().take_while(|c| matches!(c, '<' | '>' | '=')).collect();
                    let val: f64 = inner[opn.len()..].trim().parse().unwrap_or(0.0);
                    sec.cond = Some((opn, val));
                } else if !li.is_empty() && li.chars().all(|c| c == 'h') {
                    toks.push(Tok::Elapsed('h', li.len()));
                    sec.is_date = true;
                } else if !li.is_empty() && li.chars().all(|c| c == 'm') {
                    toks.push(Tok::Elapsed('m', li.len()));
                    sec.is_date = true;
                } else if !li.is_empty() && li.chars().all(|c| c == 's') {
                    toks.push(Tok::Elapsed('s', li.len()));
                    sec.is_date = true;
                }
                continue;
            }
            '0' => toks.push(Tok::Zero),
            '#' => toks.push(Tok::Hash),
            '?' => toks.push(Tok::Q),
            '.' => {
                // fractional seconds after s
                if sec.is_date && i + 1 < ch.len() && ch[i + 1] == '0' {
                    let mut j = i + 1;
                    while j < ch.len() && ch[j] == '0' {
                        j += 1;
                    }
                    toks.push(Tok::Date(format!(".{}", "0".repeat(j - i - 1))));
                    i = j;
                    continue;
                }
                toks.push(Tok::Dot)
            }
            ',' => toks.push(Tok::Comma),
            '%' => toks.push(Tok::Percent),
            '@' => {
                toks.push(Tok::At);
                sec.is_text = true;
            }
            '/' => toks.push(Tok::Slash),
            'E' | 'e' if i + 1 < ch.len() && (ch[i + 1] == '+' || ch[i + 1] == '-') => {
                toks.push(Tok::Exp(ch[i + 1] == '+'));
                i += 2;
                continue;
            }
            'A' | 'a' if s[s.char_indices().nth(i).unwrap().0..].to_ascii_uppercase().starts_with("AM/PM") => {
                toks.push(Tok::AmPm("AM/PM".into()));
                sec.is_date = true;
                i += 5;
                continue;
            }
            'A' | 'a' if s[s.char_indices().nth(i).unwrap().0..].to_ascii_uppercase().starts_with("A/P") => {
                toks.push(Tok::AmPm(ch[i..i + 3].iter().collect()));
                sec.is_date = true;
                i += 3;
                continue;
            }
            'y' | 'Y' | 'm' | 'M' | 'd' | 'D' | 'h' | 'H' | 's' | 'S' => {
                let lc = c.to_ascii_lowercase();
                let mut j = i;
                while j < ch.len() && ch[j].to_ascii_lowercase() == lc {
                    j += 1;
                }
                toks.push(Tok::Date(std::iter::repeat_n(lc, j - i).collect()));
                sec.is_date = true;
                i = j;
                continue;
            }
            'G' | 'g' if s[s.char_indices().nth(i).unwrap().0..].to_ascii_lowercase().starts_with("general") => {
                toks.push(Tok::Lit("\u{0}GENERAL".into()));
                i += 7;
                continue;
            }
            _ => push_lit(&mut toks, &c.to_string()),
        }
        i += 1;
    }
    // Disambiguate m: minutes if preceded by h or followed by s
    let n = toks.len();
    for k in 0..n {
        if let Tok::Date(d) = &toks[k] {
            if d.starts_with('m') && d.len() <= 2 {
                let prev_h = toks[..k].iter().rev().find_map(|t| match t { Tok::Date(x) => Some(x.starts_with('h')), Tok::Elapsed(c, _) => Some(*c == 'h'), _ => None }).unwrap_or(false);
                let next_s = toks[k + 1..].iter().find_map(|t| match t { Tok::Date(x) => Some(x.starts_with('s')), Tok::Elapsed(c, _) => Some(*c == 's'), _ => None }).unwrap_or(false);
                if prev_h || next_s {
                    let l = d.len();
                    toks[k] = Tok::Date(if l == 1 { "M".into() } else { "MM".into() });
                }
            }
        }
    }
    sec.toks = toks;
    sec
}

pub fn is_date_format(fmt: &str) -> bool {
    if fmt.eq_ignore_ascii_case("general") {
        return false;
    }
    let secs = split_sections(fmt);
    parse_section(&secs[0]).is_date
}

fn cond_match(cond: &(String, f64), v: f64) -> bool {
    let (op, c) = (cond.0.as_str(), cond.1);
    match op {
        "<" => v < c,
        "<=" => v <= c,
        ">" => v > c,
        ">=" => v >= c,
        "=" => v == c,
        "<>" => v != c,
        _ => false,
    }
}

/// Format a value with an Excel number format code.
pub fn format_value(v: &Value, fmt: &str) -> Formatted {
    match v {
        Value::Empty => Formatted::default(),
        Value::Error(e) => Formatted { text: e.as_str().into(), ..Default::default() },
        Value::Bool(b) => Formatted { text: if *b { "TRUE".into() } else { "FALSE".into() }, ..Default::default() },
        Value::Text(s) => format_text(s, fmt),
        Value::Number(n) => format_number(*n, fmt),
    }
}

fn format_text(s: &str, fmt: &str) -> Formatted {
    let secs = split_sections(fmt);
    let sec_src = if secs.len() >= 4 {
        Some(&secs[3])
    } else {
        secs.iter().find(|x| x.contains('@'))
    };
    let Some(src) = sec_src else {
        return Formatted { text: s.to_string(), ..Default::default() };
    };
    let sec = parse_section(src);
    let mut out = String::new();
    let mut fill_at = None;
    for t in &sec.toks {
        match t {
            Tok::At => out.push_str(s),
            Tok::Lit(l) => out.push_str(l),
            Tok::Fill => fill_at = Some(out.len()),
            _ => {}
        }
    }
    Formatted { text: out, color: sec.color, fill_at }
}

/// General format for display in a cell (max ~11 characters like a default-width column).
pub fn general_display(n: f64) -> String {
    let s = number_to_string(n);
    if s.len() <= 11 || s.contains('E') {
        if s.contains('E') {
            return sci(n, 5);
        }
        return s;
    }
    let a = n.abs();
    if a >= 1e11 {
        return sci(n, 5);
    }
    if a < 1e-4 && a > 0.0 {
        return sci(n, 5);
    }
    // reduce decimals to fit 11 chars
    let int_len = format!("{}", n.trunc() as i64).len() + if n < 0.0 && n.trunc() == 0.0 { 1 } else { 0 };
    let dec = 11usize.saturating_sub(int_len + 1);
    let s = format!("{:.*}", dec, n);
    if s.contains('.') { s.trim_end_matches('0').trim_end_matches('.').to_string() } else { s }
}

fn sci(n: f64, dec: usize) -> String {
    let s = format!("{:.*E}", dec, n);
    let (m, e) = s.split_once('E').unwrap();
    let m = if m.contains('.') { m.trim_end_matches('0').trim_end_matches('.') } else { m };
    let e: i32 = e.parse().unwrap();
    format!("{}E{}{:02}", m, if e < 0 { '-' } else { '+' }, e.abs())
}

pub fn format_number(n: f64, fmt: &str) -> Formatted {
    if fmt.is_empty() || fmt.eq_ignore_ascii_case("general") {
        return Formatted { text: general_display(n), ..Default::default() };
    }
    let secs_src = split_sections(fmt);
    let secs: Vec<Section> = secs_src.iter().map(|s| parse_section(s)).collect();
    // choose section
    let has_cond = secs.iter().any(|s| s.cond.is_some());
    let (sec, val, auto_minus) = if has_cond {
        let mut chosen = None;
        for (i, s) in secs.iter().enumerate().take(3) {
            if let Some(c) = &s.cond {
                if cond_match(c, n) {
                    chosen = Some(i);
                    break;
                }
            }
        }
        let idx = chosen.unwrap_or_else(|| secs.iter().position(|s| s.cond.is_none() && !s.is_text).unwrap_or(0));
        let s = &secs[idx];
        // with conditions, minus sign shown when section is not the explicit negative one
        let am = n < 0.0 && !(idx == 1 && secs[1].cond.as_ref().map(|c| c.0.starts_with('<')).unwrap_or(false));
        (s, if am { n } else { n.abs() }, am)
    } else {
        let numeric: Vec<&Section> = secs.iter().filter(|s| !s.is_text || !s.toks.iter().all(|t| !matches!(t, Tok::Zero | Tok::Hash | Tok::Q))).collect();
        let numeric = if numeric.is_empty() { secs.iter().collect() } else { numeric };
        if n > 0.0 || numeric.len() == 1 {
            (numeric[0], n, numeric.len() == 1 || n >= 0.0)
        } else if n < 0.0 {
            (numeric[1], n.abs(), false)
        } else if numeric.len() >= 3 {
            (numeric[2], 0.0, false)
        } else {
            (numeric[0], 0.0, true)
        }
    };
    let mut f = if sec.is_date {
        format_date_section(sec, val)
    } else {
        format_num_section(sec, val, auto_minus)
    };
    f.color = sec.color;
    f
}

fn format_date_section(sec: &Section, serial: f64) -> Formatted {
    if !(0.0..=2958465.99999).contains(&serial) {
        return Formatted { text: "#".repeat(10), ..Default::default() };
    }
    let has_ampm = sec.toks.iter().any(|t| matches!(t, Tok::AmPm(_)));
    // sub-second precision
    let frac_digits = sec.toks.iter().find_map(|t| if let Tok::Date(d) = t { if d.starts_with('.') { Some(d.len() - 1) } else { None } } else { None }).unwrap_or(0);
    let scale = 10f64.powi(frac_digits as i32);
    let total_units = (serial * 86400.0 * scale).round();
    let day = (total_units / (86400.0 * scale)).floor();
    let rem_units = total_units - day * 86400.0 * scale;
    let secs_in_day = (rem_units / scale).floor() as i64;
    let sub = rem_units - (secs_in_day as f64) * scale;
    let (y, mo, d) = serial_to_ymd(day).unwrap_or((1900, 1, 0));
    let hh = secs_in_day / 3600;
    let mi = (secs_in_day % 3600) / 60;
    let ss = secs_in_day % 60;
    let wd = weekday_sun1(day) as usize - 1;
    let mut out = String::new();
    let mut fill_at = None;
    for t in &sec.toks {
        match t {
            Tok::Lit(l) => out.push_str(l),
            Tok::Fill => fill_at = Some(out.len()),
            Tok::Slash => out.push('/'),
            Tok::Dot => out.push('.'),
            Tok::Comma => out.push(','),
            Tok::Zero => out.push('0'),
            Tok::Percent => out.push('%'),
            Tok::Date(code) => {
                let s = match code.as_str() {
                    "yy" | "y" => format!("{:02}", y % 100),
                    c if c.starts_with('y') => format!("{:04}", y),
                    "m" => mo.to_string(),
                    "mm" => format!("{:02}", mo),
                    "mmm" => MONTHS[mo as usize - 1][..3].to_string(),
                    "mmmmm" => MONTHS[mo as usize - 1][..1].to_string(),
                    c if c.starts_with("mmmm") => MONTHS[mo as usize - 1].to_string(),
                    "M" => mi.to_string(),
                    "MM" => format!("{:02}", mi),
                    "d" => d.to_string(),
                    "dd" => format!("{:02}", d),
                    "ddd" => DAYS[wd][..3].to_string(),
                    c if c.starts_with("dddd") => DAYS[wd].to_string(),
                    c if c.starts_with('h') => {
                        let h = if has_ampm { let h = hh % 12; if h == 0 { 12 } else { h } } else { hh };
                        if c.len() >= 2 { format!("{:02}", h) } else { h.to_string() }
                    }
                    c if c.starts_with('s') => if c.len() >= 2 { format!("{:02}", ss) } else { ss.to_string() },
                    c if c.starts_with('.') => {
                        let digits = format!("{:0width$}", sub as i64, width = frac_digits);
                        format!(".{}", digits)
                    }
                    other => other.to_string(),
                };
                out.push_str(&s);
            }
            Tok::AmPm(code) => {
                let pm = hh >= 12;
                let s = if code.len() == 5 {
                    if pm { "PM" } else { "AM" }.to_string()
                } else {
                    let a = &code[0..1];
                    let p = &code[2..3];
                    if pm { p.to_string() } else { a.to_string() }
                };
                out.push_str(&s);
            }
            Tok::Elapsed(c, w) => {
                let total_secs = (serial * 86400.0).round() as i64;
                let v = match c {
                    'h' => total_secs / 3600,
                    'm' => total_secs / 60,
                    _ => total_secs,
                };
                out.push_str(&format!("{:0width$}", v, width = *w));
            }
            _ => {}
        }
    }
    Formatted { text: out, color: None, fill_at }
}

fn format_num_section(sec: &Section, mut v: f64, allow_minus: bool) -> Formatted {
    let toks = &sec.toks;
    // General inside a section (e.g. "General;[Red]-General")
    if toks.iter().any(|t| matches!(t, Tok::Lit(l) if l.contains("\u{0}GENERAL"))) {
        let mut out = String::new();
        let mut fill_at = None;
        for t in toks {
            match t {
                Tok::Lit(l) if l.contains("\u{0}GENERAL") => {
                    out.push_str(&l.replace("\u{0}GENERAL", &general_display(if allow_minus { v } else { v.abs() })));
                }
                Tok::Lit(l) => out.push_str(l),
                Tok::Fill => fill_at = Some(out.len()),
                _ => {}
            }
        }
        return Formatted { text: out, color: None, fill_at };
    }
    let is_placeholder = |t: &Tok| matches!(t, Tok::Zero | Tok::Hash | Tok::Q);
    if !toks.iter().any(is_placeholder) {
        // pure literal section
        let mut out = String::new();
        let mut fill_at = None;
        if allow_minus && v < 0.0 {
            out.push('-');
        }
        for t in toks {
            match t {
                Tok::Lit(l) => out.push_str(l),
                Tok::Fill => fill_at = Some(out.len()),
                Tok::Percent => out.push('%'),
                Tok::Dot => out.push('.'),
                Tok::Comma => out.push(','),
                Tok::Slash => out.push('/'),
                _ => {}
            }
        }
        return Formatted { text: out, color: None, fill_at };
    }
    // Fraction?
    if let Some(slash) = toks.iter().position(|t| matches!(t, Tok::Slash)) {
        if toks[..slash].iter().any(is_placeholder) {
            return format_fraction(toks, slash, v, allow_minus);
        }
    }
    let neg = v < 0.0;
    v = v.abs();
    let percent = toks.iter().filter(|t| matches!(t, Tok::Percent)).count();
    v *= 100f64.powi(percent as i32);
    // thousands separator / scaling
    let last_ph = toks.iter().rposition(is_placeholder).unwrap();
    let first_ph = toks.iter().position(is_placeholder).unwrap();
    let exp_pos = toks.iter().position(|t| matches!(t, Tok::Exp(_)));
    let dot_pos = toks.iter().position(|t| matches!(t, Tok::Dot));
    let int_end = dot_pos.or(exp_pos).unwrap_or(toks.len());
    let mut thousands = false;
    let mut scale_commas = 0;
    for (i, t) in toks.iter().enumerate() {
        if matches!(t, Tok::Comma) {
            let next_ph = toks[i + 1..].iter().take_while(|t| !matches!(t, Tok::Dot | Tok::Exp(_))).any(is_placeholder);
            let prev_ph = toks[..i].iter().any(is_placeholder);
            if prev_ph && next_ph && i < int_end {
                thousands = true;
            } else if prev_ph && !next_ph && (i > last_ph || dot_pos.map(|d| i < d).unwrap_or(true)) {
                scale_commas += 1;
            }
        }
    }
    v /= 1000f64.powi(scale_commas);
    let int_ph: Vec<usize> = (first_ph..int_end).filter(|&i| is_placeholder(&toks[i])).collect();
    let frac_ph: Vec<usize> = match dot_pos {
        Some(d) => (d + 1..exp_pos.unwrap_or(toks.len())).filter(|&i| is_placeholder(&toks[i])).collect(),
        None => vec![],
    };
    let exp_ph: Vec<usize> = match exp_pos {
        Some(e) => (e + 1..toks.len()).filter(|&i| is_placeholder(&toks[i])).collect(),
        None => vec![],
    };
    let mut exponent: i32 = 0;
    if exp_pos.is_some() && v != 0.0 {
        let int_count = int_ph.len().max(1) as i32;
        let e = v.log10().floor() as i32;
        let has_hash = int_ph.iter().any(|&i| matches!(toks[i], Tok::Hash));
        exponent = if has_hash && int_count > 1 { e.div_euclid(int_count) * int_count } else { e - (int_count - 1) };
        v /= 10f64.powi(exponent);
        // rounding may push mantissa over
        let r = round_to(v, frac_ph.len());
        if r >= 10f64.powi(int_count) && !(has_hash && int_count > 1) {
            exponent += 1;
            v /= 10.0;
        }
    }
    let v = round_to(round15(v), frac_ph.len());
    let s = format!("{:.*}", frac_ph.len(), v);
    let (int_s, frac_s) = match s.split_once('.') {
        Some((a, b)) => (a.to_string(), b.to_string()),
        None => (s.clone(), String::new()),
    };
    let int_digits: Vec<char> = if int_s == "0" { vec![] } else { int_s.chars().collect() };
    let is_zero_result = int_digits.is_empty() && frac_s.chars().all(|c| c == '0');
    let mut out = String::new();
    let mut fill_at = None;
    if neg && allow_minus && !is_zero_result {
        out.push('-');
    }
    // fraction trimming for # placeholders
    let frac_chars: Vec<char> = frac_s.chars().collect();
    let mut frac_keep = frac_chars.len();
    while frac_keep > 0 {
        let ph = &toks[frac_ph[frac_keep - 1]];
        if frac_chars[frac_keep - 1] == '0' && !matches!(ph, Tok::Zero) {
            frac_keep -= 1;
        } else {
            break;
        }
    }
    let k = int_ph.len();
    let nd = int_digits.len();
    let exp_str = format!("{}", exponent.abs());
    for (i, t) in toks.iter().enumerate() {
        match t {
            Tok::Zero | Tok::Hash | Tok::Q => {
                if let Some(pos) = int_ph.iter().position(|&x| x == i) {
                    let from_right = k - 1 - pos;
                    if pos == 0 && nd > k {
                        // excess digits
                        for (j, d) in int_digits[..nd - k].iter().enumerate() {
                            out.push(*d);
                            let p = nd - 1 - j;
                            if thousands && p % 3 == 0 && p > 0 {
                                out.push(',');
                            }
                        }
                    }
                    if from_right < nd {
                        out.push(int_digits[nd - 1 - from_right]);
                        if thousands && from_right % 3 == 0 && from_right > 0 {
                            out.push(',');
                        }
                    } else {
                        match t {
                            Tok::Zero => {
                                out.push('0');
                                if thousands && from_right % 3 == 0 && from_right > 0 {
                                    out.push(',');
                                }
                            }
                            Tok::Q => out.push(' '),
                            _ => {}
                        }
                    }
                } else if let Some(pos) = frac_ph.iter().position(|&x| x == i) {
                    if pos < frac_keep {
                        out.push(frac_chars[pos]);
                    } else if matches!(t, Tok::Q) {
                        out.push(' ');
                    }
                } else if let Some(pos) = exp_ph.iter().position(|&x| x == i) {
                    let w = exp_ph.len();
                    let padded = format!("{:0>width$}", exp_str, width = w);
                    if pos == 0 && padded.len() > w {
                        out.push_str(&padded[..padded.len() - w]);
                    }
                    let pc: Vec<char> = padded.chars().collect();
                    out.push(pc[pc.len() - w + pos]);
                }
            }
            Tok::Dot => {
                if k == 0 && !int_digits.is_empty() {
                    out.extend(int_digits.iter());
                }
                out.push('.');
            }
            Tok::Comma => {}
            Tok::Percent => out.push('%'),
            Tok::Exp(plus) => {
                out.push('E');
                if exponent < 0 {
                    out.push('-');
                } else if *plus {
                    out.push('+');
                }
            }
            Tok::Lit(l) => out.push_str(l),
            Tok::Fill => fill_at = Some(out.len()),
            Tok::Slash => out.push('/'),
            Tok::At => {}
            Tok::Date(d) => out.push_str(d),
            Tok::AmPm(a) => out.push_str(a),
            Tok::Elapsed(..) => {}
        }
    }
    Formatted { text: out, color: None, fill_at }
}

fn round_to(v: f64, dec: usize) -> f64 {
    let m = 10f64.powi(dec as i32);
    let x = round15(v * m);
    x.round() / m
}

fn format_fraction(toks: &[Tok], slash: usize, v: f64, allow_minus: bool) -> Formatted {
    let neg = v < 0.0;
    let a = v.abs();
    let is_ph = |t: &Tok| matches!(t, Tok::Zero | Tok::Hash | Tok::Q);
    // numerator placeholders: contiguous before slash
    let mut num_start = slash;
    while num_start > 0 && is_ph(&toks[num_start - 1]) {
        num_start -= 1;
    }
    let has_whole = toks[..num_start].iter().any(is_ph);
    // denominator: placeholders or literal digits after slash
    let mut den_end = slash + 1;
    let mut fixed_den: Option<i64> = None;
    let mut den_digits = 0;
    if let Some(Tok::Lit(l)) = toks.get(slash + 1) {
        let d: String = l.chars().take_while(|c| c.is_ascii_digit()).collect();
        if !d.is_empty() {
            fixed_den = d.parse().ok();
            den_end = slash + 2;
        }
    }
    if fixed_den.is_none() {
        while den_end < toks.len() && is_ph(&toks[den_end]) {
            den_end += 1;
            den_digits += 1;
        }
    }
    let whole = if has_whole { a.trunc() } else { 0.0 };
    let frac = a - whole;
    let (num, den) = if let Some(d) = fixed_den {
        ((frac * d as f64).round() as i64, d)
    } else {
        let max_den = 10i64.pow(den_digits.max(1) as u32) - 1;
        best_fraction(frac, max_den)
    };
    let (whole, num) = if num == den && den != 0 && has_whole { (whole + 1.0, 0) } else { (whole, num) };
    let mut out = String::new();
    if neg && allow_minus {
        out.push('-');
    }
    let mut fill_at = None;
    let mut i = 0;
    let mut whole_done = false;
    while i < toks.len() {
        let t = &toks[i];
        if i < num_start && is_ph(t) {
            if !whole_done {
                if whole != 0.0 || num == 0 {
                    out.push_str(&format!("{}", whole as i64));
                }
                whole_done = true;
            }
            i += 1;
            continue;
        }
        if i == num_start {
            if num == 0 && has_whole && whole != 0.0 {
                // Excel blanks out the fraction part
                let width = (slash - num_start) + 1 + (den_end - slash - 1).max(1);
                out.push_str(&" ".repeat(width));
                i = den_end;
                continue;
            }
            let w = slash - num_start;
            let ns = num.to_string();
            out.push_str(&format!("{:>w$}", ns, w = w));
            out.push('/');
            let ds = den.to_string();
            if fixed_den.is_some() {
                out.push_str(&ds);
            } else {
                out.push_str(&format!("{:<w$}", ds, w = den_digits));
            }
            i = den_end;
            continue;
        }
        match t {
            Tok::Lit(l) => {
                if !(i + 1 == num_start && whole == 0.0 && has_whole && l.trim().is_empty()) || !out.is_empty() {
                    out.push_str(l)
                }
            }
            Tok::Fill => fill_at = Some(out.len()),
            Tok::Percent => out.push('%'),
            _ => {}
        }
        i += 1;
    }
    Formatted { text: out.trim_start().to_string(), color: None, fill_at }
}

fn best_fraction(x: f64, max_den: i64) -> (i64, i64) {
    let mut best = (0i64, 1i64);
    let mut best_err = f64::MAX;
    for d in 1..=max_den {
        let n = (x * d as f64).round() as i64;
        let err = (x - n as f64 / d as f64).abs();
        if err < best_err - 1e-12 {
            best_err = err;
            best = (n, d);
            if err == 0.0 {
                break;
            }
        }
    }
    best
}

/// Formats offered in the Format Cells dialog / ribbon.
pub const BUILTIN_FORMATS: &[(&str, &str)] = &[
    ("General", "General"),
    ("Number", "0.00"),
    ("Number (1000 separator)", "#,##0.00"),
    ("Number negative red", "#,##0.00;[Red]-#,##0.00"),
    ("Number negative brackets", "#,##0.00_);(#,##0.00)"),
    ("Currency", "£#,##0.00"),
    ("Currency negative red", "£#,##0.00;[Red]-£#,##0.00"),
    ("Accounting", "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-"),
    ("Accounting (no symbol)", "_-* #,##0.00_-;-* #,##0.00_-;_-* \"-\"??_-;_-@_-"),
    ("Short Date", "dd/mm/yyyy"),
    ("Long Date", "dddd, d mmmm yyyy"),
    ("Date (d-mmm-yy)", "d-mmm-yy"),
    ("Date (mmm-yy)", "mmm-yy"),
    ("Date ISO", "yyyy-mm-dd"),
    ("Time", "hh:mm:ss"),
    ("Time (AM/PM)", "h:mm:ss AM/PM"),
    ("Elapsed hours", "[h]:mm:ss"),
    ("Percentage", "0.00%"),
    ("Percentage (0 dp)", "0%"),
    ("Fraction", "# ?/?"),
    ("Fraction (2 digits)", "# ??/??"),
    ("Scientific", "0.00E+00"),
    ("Text", "@"),
    ("Thousands (k)", "#,##0,\"k\""),
    ("Millions (m)", "#,##0.0,,\"m\""),
];

/// Used by TEXT() so its output matches Excel.
pub fn text_function(v: &Value, fmt: &str) -> String {
    format_value(v, fmt).text
}

pub fn now_naive() -> NaiveDateTime {
    chrono::Local::now().naive_local()
}

pub fn time_serial(h: f64, m: f64, s: f64) -> f64 {
    let total = h.trunc() * 3600.0 + m.trunc() * 60.0 + s.trunc();
    (total / 86400.0).rem_euclid(1.0)
}

pub fn naive_time_parts(serial: f64) -> (u32, u32, u32) {
    let secs = ((serial.fract()) * 86400.0).round() as u32 % 86400;
    let t = NaiveTime::from_num_seconds_from_midnight_opt(secs, 0).unwrap();
    (t.hour(), t.minute(), t.second())
}

#[cfg(test)]
mod tests {
    use super::*;
    fn f(n: f64, s: &str) -> String {
        format_number(n, s).text
    }
    #[test]
    fn numbers() {
        assert_eq!(f(1234.567, "#,##0.00"), "1,234.57");
        assert_eq!(f(-1234.567, "#,##0.00"), "-1,234.57");
        assert_eq!(f(-1234.5, "#,##0.00_);(#,##0.00)"), "(1,234.50)");
        assert_eq!(f(0.256, "0.0%"), "25.6%");
        assert_eq!(f(0.0, "0.00"), "0.00");
        assert_eq!(f(5.0, "000"), "005");
        assert_eq!(f(1234567.0, "#,##0,\"k\""), "1,235k");
        assert_eq!(f(12345.678, "0.00E+00"), "1.23E+04");
        assert_eq!(f(1.5, "# ?/?"), "1 1/2");
        assert_eq!(f(0.75, "?/?"), "3/4");
        assert_eq!(f(1234.5, "£#,##0.00"), "£1,234.50");
        assert_eq!(f(0.5, "#.##"), ".5");
        assert_eq!(f(12.5, ".00"), "12.50");
        assert_eq!(f(1000000.0, "#,##0"), "1,000,000");
        assert_eq!(f(100.0, "#,##0"), "100");
        assert_eq!(f(0.0, "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-"), " £-   ");
        assert_eq!(f(1.0 / 3.0, "General"), "0.333333333");
    }
    #[test]
    fn dates() {
        assert_eq!(f(45657.0, "dd/mm/yyyy"), "31/12/2024");
        assert_eq!(f(45657.5, "d mmm yyyy hh:mm"), "31 Dec 2024 12:00");
        assert_eq!(f(45657.75, "h:mm AM/PM"), "6:00 PM");
        assert_eq!(f(1.5, "[h]:mm"), "36:00");
        assert_eq!(f(45657.0, "dddd"), "Tuesday");
        assert_eq!(f(45657.0, "mmmm yy"), "December 24");
        assert_eq!(excel_date(2024, 13, 1), date_to_serial(2025, 1, 1));
    }
    fn excel_date(y: i32, m: i32, d: i32) -> Option<f64> {
        super::excel_date(y as f64, m as f64, d as f64)
    }
}
