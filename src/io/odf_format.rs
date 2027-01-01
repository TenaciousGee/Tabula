//! Number formats of OpenDocument files, to and from Excel's format codes.

use super::xlsx_styles::Node;
use std::collections::HashMap;
use std::fmt::Write as _;

fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// The colour names a format code can use.
const COLOURS: [(&str, &str); 8] = [("Red", "#ff0000"), ("Blue", "#0000ff"), ("Green", "#00ff00"), ("Yellow", "#ffff00"), ("Magenta", "#ff00ff"), ("Cyan", "#00ffff"), ("White", "#ffffff"), ("Black", "#000000")];

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

/// Literal text in a format code, quoted where it could be taken for part of the code.
fn literal(s: &str, date: bool) -> String {
    let safe = |c: char| matches!(c, ' ' | '-' | '+' | '/' | '(' | ')' | ':' | '$' | '£' | '€' | '¥' | '!' | '^' | '&' | '\'' | '~' | '{' | '}' | '<' | '>' | '=') || (date && matches!(c, ',' | '.'));
    let mut out = String::new();
    let mut quoted = false;
    for c in s.chars() {
        if c == '"' {
            if quoted {
                out.push('"');
                quoted = false;
            }
            out.push_str("\\\"");
            continue;
        }
        if safe(c) == quoted {
            out.push('"');
            quoted = !quoted;
        }
        out.push(c);
    }
    if quoted {
        out.push('"');
    }
    out
}

/// A run of text, some of whose spaces may stand for the width of another character (_x).
fn text(n: &Node, date: bool, percent: bool) -> String {
    let Some(w) = n.get("blank-width-char").filter(|w| !w.is_empty()) else {
        if percent && n.text.contains('%') {
            return n.text.split('%').map(|p| literal(p, date)).collect::<Vec<_>>().join("%");
        }
        return literal(&n.text, date);
    };
    // "-" or ")1_x4": a character and where it goes, one after another
    let mut at: HashMap<usize, char> = HashMap::new();
    let ch: Vec<char> = w.chars().collect();
    let mut i = 0;
    while i < ch.len() {
        let c = ch[i];
        i += 1;
        let st = i;
        while i < ch.len() && ch[i].is_ascii_digit() {
            i += 1;
        }
        at.insert(ch[st..i].iter().collect::<String>().parse().unwrap_or(0), c);
        if i < ch.len() && ch[i] == '_' {
            i += 1;
        }
    }
    n.text.chars().enumerate().map(|(i, c)| at.get(&i).map(|w| format!("_{}", w)).unwrap_or_else(|| literal(&c.to_string(), date))).collect::<String>().replace("\"\"", "")
}

fn digits(n: &Node) -> String {
    let int: usize = n.num("min-integer-digits").unwrap_or(0);
    let dec: Option<usize> = n.num("decimal-places");
    let group = n.on("grouping", false);
    if dec.is_none() && !group && int <= 1 && n.get("display-factor").is_none() {
        return "General".into();
    }
    let dec = dec.unwrap_or(0);
    let min_dec: usize = n.num("min-decimal-places").unwrap_or(dec).min(dec);
    let blank: usize = n.num("max-blank-integer-digits").unwrap_or(0);
    let count = int.max(if group { 4 } else { 1 });
    let mut s = String::new();
    for i in (0..count).rev() {
        s.push(if i < blank { '?' } else if i < int { '0' } else { '#' });
        if group && i > 0 && i % 3 == 0 {
            s.push(',');
        }
    }
    if dec > 0 {
        s.push('.');
        s.push_str(&"0".repeat(min_dec));
        s.push_str(&(if n.get("decimal-replacement").map(|r| r == " ").unwrap_or(false) { "?" } else { "#" }).repeat(dec - min_dec));
    }
    let mut f = n.num::<f64>("display-factor").unwrap_or(1.0);
    while f >= 1000.0 {
        s.push(',');
        f /= 1000.0;
    }
    s
}

fn section(n: &Node) -> String {
    let date = matches!(n.name.as_str(), "date-style" | "time-style");
    let percent = n.name == "percentage-style";
    // [h]:mm, hours that carry on past 24
    let mut elapsed = n.name == "time-style" && !n.on("truncate-on-overflow", true);
    let mut out = String::new();
    for k in &n.kids {
        let long = k.get("style") == Some("long");
        let two = |s: &str| if long { s.repeat(2) } else { s.to_string() };
        let mut unit = |s: String| if std::mem::take(&mut elapsed) { format!("[{}]", s) } else { s };
        match k.name.as_str() {
            "text-properties" => {
                if let Some((c, _)) = k.get("color").and_then(|c| COLOURS.iter().find(|x| x.1.eq_ignore_ascii_case(c))) {
                    let _ = write!(out, "[{}]", c);
                }
            }
            "text" => out.push_str(&text(k, date, percent)),
            "fill-character" => {
                out.push('*');
                out.push(k.text.chars().next().unwrap_or(' '));
            }
            "number" => out.push_str(&digits(k)),
            "scientific-number" => {
                let dec: usize = k.num("decimal-places").unwrap_or(0);
                let int = "0".repeat(k.num::<usize>("min-integer-digits").unwrap_or(1).max(1));
                let _ = write!(out, "{}{}{}E+{}", int, if dec > 0 { "." } else { "" }, "0".repeat(dec), "0".repeat(k.num::<usize>("min-exponent-digits").unwrap_or(2).max(1)));
            }
            "fraction" => {
                let q = |a: &str| "?".repeat(k.num::<usize>(a).unwrap_or(1).max(1));
                let _ = write!(out, "# {}/{}", q("min-numerator-digits"), k.get("denominator-value").map(|v| v.to_string()).unwrap_or_else(|| q("min-denominator-digits")));
            }
            "currency-symbol" => out.push_str(&literal(&k.text, false)),
            "text-content" => out.push('@'),
            "day" => out.push_str(&two("d")),
            "day-of-week" => out.push_str(if long { "dddd" } else { "ddd" }),
            "month" => out.push_str(match (k.on("textual", false), long) {
                (true, true) => "mmmm",
                (true, false) => "mmm",
                (false, true) => "mm",
                _ => "m",
            }),
            "year" => out.push_str(if long { "yyyy" } else { "yy" }),
            "hours" => out.push_str(&unit(two("h"))),
            "minutes" => out.push_str(&unit(two("m"))),
            "seconds" => {
                out.push_str(&unit(two("s")));
                let d: usize = k.num("decimal-places").unwrap_or(0);
                if d > 0 {
                    let _ = write!(out, ".{}", "0".repeat(d));
                }
            }
            "am-pm" => out.push_str("AM/PM"),
            "boolean" => out.push_str("General"),
            _ => {}
        }
    }
    out
}

/// The Excel format code of a data style. `all` finds the styles it refers to for particular
/// values (positive, negative, zero).
pub fn code(n: &Node, all: &HashMap<String, Node>) -> String {
    // the exact code, kept by Tabula when it saved the file (lost if another program saved it)
    if let Some(c) = n.get("tabula-code") {
        return c.to_string();
    }
    let maps: Vec<(String, String)> = n
        .all("map")
        .filter_map(|m| {
            let c = m.get("condition")?.trim().trim_start_matches("value()").replace("!=", "<>").replace(' ', "");
            Some((c, section(all.get(m.get("apply-style-name")?)?)))
        })
        .collect();
    let main = section(n);
    let conds: Vec<&str> = maps.iter().map(|m| m.0.as_str()).collect();
    let mut parts: Vec<String> = match conds.as_slice() {
        [] | [">=0"] | [">0"] | [">0", "<0"] | [">0", "<0", "=0"] => maps.iter().map(|m| m.1.clone()).collect(),
        _ => maps.iter().map(|m| format!("[{}]{}", m.0, m.1)).collect(),
    };
    if conds == [">0"] {
        // everything else, zero included, uses the main style
        parts[0] = format!("[>0]{}", parts[0]);
    }
    parts.push(main);
    let s = parts.join(";");
    if s.is_empty() { "General".into() } else { s }
}

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

fn split(code: &str) -> Vec<String> {
    let mut out = vec![String::new()];
    let mut q = false;
    let mut it = code.chars();
    while let Some(c) = it.next() {
        match c {
            '"' => q = !q,
            '\\' if !q => {
                out.last_mut().unwrap().push(c);
                if let Some(n) = it.next() {
                    out.last_mut().unwrap().push(n);
                }
                continue;
            }
            ';' if !q => {
                out.push(String::new());
                continue;
            }
            _ => {}
        }
        out.last_mut().unwrap().push(c);
    }
    out
}

struct Part {
    kind: &'static str,
    body: String,
    cond: Option<String>,
    elapsed: bool,
}

fn part(s: &str) -> Part {
    let ch: Vec<char> = s.chars().collect();
    let date = crate::numfmt::is_date_format(s);
    let mut p = Part { kind: "number", body: String::new(), cond: None, elapsed: false };
    let mut lit = String::new();
    let mut color = String::new();
    let (mut has_date, mut has_num, mut has_text, mut seen_h) = (false, false, false, false);
    fn flush(lit: &mut String, body: &mut String) {
        if !lit.is_empty() {
            let _ = write!(body, "<number:text>{}</number:text>", esc(lit));
            lit.clear();
        }
    }
    let mut i = 0;
    while i < ch.len() {
        let c = ch[i];
        match c {
            '"' => {
                i += 1;
                while i < ch.len() && ch[i] != '"' {
                    lit.push(ch[i]);
                    i += 1;
                }
                i += 1;
                continue;
            }
            '\\' => {
                lit.extend(ch.get(i + 1));
                i += 2;
                continue;
            }
            '_' => {
                flush(&mut lit, &mut p.body);
                if let Some(w) = ch.get(i + 1) {
                    let _ = write!(p.body, "<number:text loext:blank-width-char=\"{}\"> </number:text>", esc(&w.to_string()));
                }
                i += 2;
                continue;
            }
            '*' => {
                flush(&mut lit, &mut p.body);
                let _ = write!(p.body, "<number:fill-character>{}</number:fill-character>", esc(&ch.get(i + 1).copied().unwrap_or(' ').to_string()));
                i += 2;
                continue;
            }
            '[' => {
                let end = ch[i..].iter().position(|x| *x == ']').map(|e| i + e).unwrap_or(ch.len() - 1);
                let inner: String = ch[i + 1..end.max(i + 1)].iter().collect();
                let low = inner.to_lowercase();
                i = end + 1;
                if let Some((_, h)) = COLOURS.iter().find(|x| x.0.eq_ignore_ascii_case(&inner)) {
                    color = format!("<style:text-properties fo:color=\"{}\"/>", h);
                } else if inner.starts_with(['<', '>', '=']) {
                    p.cond = Some(inner);
                } else if let Some(cur) = inner.strip_prefix('$') {
                    lit.push_str(cur.split('-').next().unwrap_or(""));
                } else if !low.is_empty() && low.chars().all(|x| matches!(x, 'h' | 'm' | 's')) {
                    flush(&mut lit, &mut p.body);
                    p.elapsed = true;
                    has_date = true;
                    seen_h |= low.starts_with('h');
                    let tag = if low.starts_with('h') { "hours" } else if low.starts_with('m') { "minutes" } else { "seconds" };
                    let _ = write!(p.body, "<number:{}{}/>", tag, if low.len() > 1 { " number:style=\"long\"" } else { "" });
                }
                continue;
            }
            '@' => {
                flush(&mut lit, &mut p.body);
                has_text = true;
                p.body.push_str("<number:text-content/>");
                i += 1;
                continue;
            }
            '%' => {
                p.kind = "percentage";
                lit.push('%');
                i += 1;
                continue;
            }
            _ => {}
        }
        if s[s.char_indices().nth(i).map(|x| x.0).unwrap_or(0)..].to_lowercase().starts_with("general") {
            flush(&mut lit, &mut p.body);
            has_num = true;
            p.body.push_str("<number:number number:min-integer-digits=\"1\"/>");
            i += 7;
            continue;
        }
        if date {
            let l = c.to_ascii_lowercase();
            if l == 'a' {
                let rest: String = ch[i..].iter().collect::<String>().to_lowercase();
                if let Some(n) = [("am/pm", 5), ("a/p", 3)].iter().find(|x| rest.starts_with(x.0)).map(|x| x.1) {
                    flush(&mut lit, &mut p.body);
                    p.body.push_str("<number:am-pm/>");
                    i += n;
                    continue;
                }
            }
            if matches!(l, 'd' | 'm' | 'y' | 'h' | 's') {
                flush(&mut lit, &mut p.body);
                let st = i;
                while i < ch.len() && ch[i].to_ascii_lowercase() == l {
                    i += 1;
                }
                let n = i - st;
                let long = if n >= 2 { " number:style=\"long\"" } else { "" };
                match l {
                    'd' => {
                        has_date = true;
                        p.kind = "date";
                        let _ = if n <= 2 { write!(p.body, "<number:day{}/>", long) } else { write!(p.body, "<number:day-of-week{}/>", if n > 3 { long } else { "" }) };
                    }
                    'y' => {
                        has_date = true;
                        p.kind = "date";
                        let _ = write!(p.body, "<number:year{}/>", if n > 2 { long } else { "" });
                    }
                    'h' => {
                        seen_h = true;
                        has_date = true;
                        let _ = write!(p.body, "<number:hours{}/>", long);
                    }
                    's' => {
                        has_date = true;
                        let mut d = 0;
                        if ch.get(i) == Some(&'.') {
                            d = ch[i + 1..].iter().take_while(|x| **x == '0').count();
                            i += if d > 0 { d + 1 } else { 0 };
                        }
                        let _ = write!(p.body, "<number:seconds{}{}/>", long, if d > 0 { format!(" number:decimal-places=\"{}\"", d) } else { String::new() });
                    }
                    _ => {
                        has_date = true;
                        let next_s = ch[i..].iter().find(|x| x.is_ascii_alphabetic()).map(|x| x.eq_ignore_ascii_case(&'s')).unwrap_or(false);
                        if n <= 2 && (seen_h || next_s) {
                            seen_h = false;
                            let _ = write!(p.body, "<number:minutes{}/>", long);
                        } else {
                            p.kind = "date";
                            let _ = write!(p.body, "<number:month{}{}/>", if n == 2 || n > 3 { long } else { "" }, if n > 2 { " number:textual=\"true\"" } else { "" });
                        }
                    }
                }
                continue;
            }
            lit.push(c);
            i += 1;
            continue;
        }
        if matches!(c, '0' | '#' | '?') || (c == '.' && matches!(ch.get(i + 1), Some('0' | '#' | '?'))) {
            flush(&mut lit, &mut p.body);
            has_num = true;
            let st = i;
            while i < ch.len() && matches!(ch[i], '0' | '#' | '?' | ',' | '.') {
                i += 1;
            }
            let run: String = ch[st..i].iter().collect();
            // a fraction: # ?/? or ?/8
            let mut j = i;
            while j < ch.len() && matches!(ch[j], ' ' | '?' | '#' | '0') {
                j += 1;
            }
            if ch.get(j) == Some(&'/') && matches!(ch.get(j + 1), Some('?' | '#' | '0'..='9')) {
                let num = ch[i..j].iter().filter(|x| **x != ' ').count().max(if ch[i..j].contains(&'?') { 0 } else { run.len() });
                let mut k = j + 1;
                while k < ch.len() && (matches!(ch[k], '?' | '#') || ch[k].is_ascii_digit()) {
                    k += 1;
                }
                let den: String = ch[j + 1..k].iter().collect();
                let d = match den.parse::<u32>() {
                    Ok(v) if v > 0 => format!("number:denominator-value=\"{}\" number:min-denominator-digits=\"{}\"", v, den.len()),
                    _ => format!("number:min-denominator-digits=\"{}\"", den.len()),
                };
                let _ = write!(p.body, "<number:fraction number:min-integer-digits=\"0\" number:min-numerator-digits=\"{}\" {}/>", num.max(1), d);
                i = k;
                continue;
            }
            let scale = run.len() - run.trim_end_matches(',').len();
            let run = run.trim_end_matches(',');
            let (int, dec) = run.split_once('.').unwrap_or((run, ""));
            let dec: String = dec.replace(['.', ','], "");
            let min_int = int.chars().filter(|x| matches!(x, '0' | '?')).count();
            let blank = int.chars().filter(|x| *x == '?').count();
            if matches!(ch.get(i), Some('E' | 'e')) && matches!(ch.get(i + 1), Some('+' | '-')) {
                let st = i + 2;
                i = st;
                while i < ch.len() && matches!(ch[i], '0' | '#') {
                    i += 1;
                }
                let _ = write!(p.body, "<number:scientific-number number:decimal-places=\"{}\" number:min-integer-digits=\"{}\" number:min-exponent-digits=\"{}\"/>", dec.len(), min_int.max(1), (i - st).max(1));
                continue;
            }
            let _ = write!(
                p.body,
                "<number:number number:decimal-places=\"{}\" number:min-decimal-places=\"{}\" number:min-integer-digits=\"{}\"{}{}{}/>",
                dec.len(),
                dec.chars().filter(|x| *x == '0').count(),
                min_int,
                if int.contains(',') { " number:grouping=\"true\"" } else { "" },
                if blank > 0 { format!(" loext:max-blank-integer-digits=\"{}\"", blank) } else { String::new() },
                if scale > 0 { format!(" number:display-factor=\"{}\"", 1000u64.pow(scale.min(5) as u32)) } else { String::new() }
            );
            continue;
        }
        lit.push(c);
        i += 1;
    }
    flush(&mut lit, &mut p.body);
    if has_date && p.kind != "date" {
        p.kind = "time";
    } else if has_text && !has_num && !has_date {
        p.kind = "text";
    }
    p.body.insert_str(0, &color);
    p
}

/// The data style for a format code; None for General.
pub fn style_xml(name: &str, code: &str) -> Option<String> {
    if code.trim().is_empty() || code.eq_ignore_ascii_case("general") {
        return None;
    }
    let mut parts: Vec<Part> = split(code).iter().take(4).map(|s| part(s)).collect();
    // without conditions of their own: above zero (or zero too), below zero, zero, text
    if parts.iter().all(|p| p.cond.is_none()) {
        let c: &[&str] = match parts.len() {
            2 => &[">=0"],
            3 => &[">0", "<0"],
            4 => &[">0", "<0", "=0"],
            _ => &[],
        };
        for (p, c) in parts.iter_mut().zip(c) {
            p.cond = Some(c.to_string());
        }
    }
    let main = parts.pop()?;
    let mut out = String::new();
    let mut maps = String::new();
    for (i, p) in parts.iter().enumerate() {
        let extra = if p.elapsed { " number:truncate-on-overflow=\"false\"" } else { "" };
        let _ = write!(out, "<number:{0}-style style:name=\"{1}P{2}\" style:volatile=\"true\"{3}>{4}</number:{0}-style>", p.kind, name, i, extra, p.body);
        let cond = p.cond.clone().unwrap_or_else(|| "<0".into()).replace("<>", "!=");
        let _ = write!(maps, "<style:map style:condition=\"value(){}\" style:apply-style-name=\"{}P{}\"/>", esc(&cond), name, i);
    }
    let extra = if main.elapsed { " number:truncate-on-overflow=\"false\"" } else { "" };
    let _ = write!(out, "<number:{0}-style style:name=\"{1}\" tabula:tabula-code=\"{2}\"{3}>{4}{5}</number:{0}-style>", main.kind, name, esc(code), extra, main.body, maps);
    Some(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::io::xlsx_styles::parse_xml;

    /// Through ODF and back without the kept code, as when another program has saved the file:
    /// the format may be spelt differently but must show every value the same.
    #[test]
    fn codes_survive() {
        for c in [
            "0", "0.00", "#,##0", "#,##0.00", "0%", "0.00%", "£#,##0.00", "\"£\"#,##0;(\"£\"#,##0)", "\"£\"#,##0;(\"£\"#,##0);\"-\"", "_-* #,##0.00_-;\\-* #,##0.00_-;_-* \"-\"??_-;_-@_-", "#,##0;[Red]-#,##0", "dd/mm/yyyy", "d-mmm-yy", "dddd, d mmmm yyyy", "hh:mm:ss",
            "h:mm AM/PM", "[h]:mm:ss", "dd/mm/yyyy hh:mm", "0.00E+00", "# ?/?", "# ??/??", "@", "0.0#", "000", "#,##0,\"k\"", "[>=1000]#,##0,\"k\";0", "mm:ss.0", "0\" units\"", "[$€-407]#,##0.00", "mmm-yy", "#",
        ] {
            let x = style_xml("N1", c).unwrap();
            let root = parse_xml(format!("<r>{}</r>", x.replace(" tabula:tabula-code=", " x=")).as_bytes()).unwrap();
            let all: HashMap<String, Node> = root.kids[0].kids.iter().map(|k| (k.get("name").unwrap().to_string(), k.clone())).collect();
            let back = code(&all["N1"], &all);
            for v in [0.0, 1.0, 0.5, -0.25, 1234.5, -1234.567, 46000.75, 0.0001] {
                let v = crate::value::Value::Number(v);
                let show = |c: &str| {
                    let f = crate::numfmt::format_value(&v, c);
                    (f.text, f.color)
                };
                assert_eq!(show(&back), show(c), "{} became {} ({:?})", c, back, v);
            }
            let kept = parse_xml(format!("<r>{}</r>", x).as_bytes()).unwrap();
            let all: HashMap<String, Node> = kept.kids[0].kids.iter().map(|k| (k.get("name").unwrap().to_string(), k.clone())).collect();
            assert_eq!(code(&all["N1"], &all), c);
        }
    }
}
