//! Data > Get Data: reading files of data so that parts of them can be put on a sheet. Text files
//! are split by delimiters or into columns of fixed width; from the others come their tables.

use crate::address::{CellRef, MAX_COLS, MAX_ROWS, Range};
use crate::ops::{ColFmt, SplitMode, TcOptions, put_converted};
use crate::value::Value;
use crate::workbook::Workbook;
use std::path::Path;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Field {
    pub text: String,
    /// What it is in a workbook, with its number format.
    pub value: Option<(Value, String)>,
}

impl From<String> for Field {
    fn from(text: String) -> Self {
        Field { text, value: None }
    }
}

pub type Rows = Vec<Vec<Field>>;

/// Something in a file that can be imported by itself: a table, a page or a sheet.
#[derive(Clone, Debug)]
pub struct Part {
    pub name: String,
    pub rows: Rows,
}

/// The kinds of file, as the Get Data menu lists them: what they're called and their extensions.
pub const KINDS: [(&str, &[&str]); 7] = [
    ("Text or CSV", &["csv", "txt", "tsv", "tab", "prn", "asc", "dat", "log"]),
    ("PDF", &["pdf"]),
    ("Workbook", &["xlsx", "xlsm", "xls", "ods"]),
    ("Web page", &["html", "htm", "xhtml", "mht"]),
    ("JSON", &["json", "jsonl", "ndjson", "geojson"]),
    ("XML", &["xml"]),
    ("Word document", &["docx"]),
];

pub fn kind_of(path: &Path) -> Option<usize> {
    let e = crate::io::ext(path);
    KINDS.iter().position(|k| k.1.contains(&e.as_str()))
}

// ---------------------------------------------------------------------------
// Text files
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Encoding {
    Auto,
    Utf8,
    Utf16,
    Windows1252,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Split {
    Auto,
    By(Vec<char>),
    /// Columns that start after these many characters.
    Fixed(Vec<usize>),
}

#[derive(Clone, Debug)]
pub struct TextOptions {
    pub encoding: Encoding,
    pub split: Split,
    pub quote: Option<char>,
    /// Several delimiters together count as one.
    pub merge: bool,
    /// Lines to leave out at the top.
    pub skip: usize,
}

impl Default for TextOptions {
    fn default() -> Self {
        TextOptions { encoding: Encoding::Auto, split: Split::Auto, quote: Some('"'), merge: false, skip: 0 }
    }
}

fn utf16(b: &[u8], little: bool) -> String {
    let u: Vec<u16> = b.chunks_exact(2).map(|p| if little { u16::from_le_bytes([p[0], p[1]]) } else { u16::from_be_bytes([p[0], p[1]]) }).collect();
    String::from_utf16_lossy(&u)
}

pub fn decode(b: &[u8], e: Encoding) -> String {
    let t = match e {
        Encoding::Utf8 => String::from_utf8_lossy(b).into_owned(),
        Encoding::Windows1252 => encoding_rs::WINDOWS_1252.decode(b).0.into_owned(),
        Encoding::Utf16 => match b {
            [0xFE, 0xFF, rest @ ..] => utf16(rest, false),
            [0xFF, 0xFE, rest @ ..] => utf16(rest, true),
            // no mark: letters of the alphabet have their empty byte second
            _ => utf16(b, b.iter().skip(1).step_by(2).filter(|x| **x == 0).count() >= b.iter().step_by(2).filter(|x| **x == 0).count()),
        },
        Encoding::Auto => {
            let marked = b.starts_with(&[0xFF, 0xFE]) || b.starts_with(&[0xFE, 0xFF]);
            let head = &b[..b.len().min(4000)];
            if marked || head.len() > 3 && head.iter().filter(|x| **x == 0).count() * 3 > head.len() {
                decode(b, Encoding::Utf16)
            } else if std::str::from_utf8(b).is_ok() {
                decode(b, Encoding::Utf8)
            } else {
                decode(b, Encoding::Windows1252)
            }
        }
    };
    t.strip_prefix('\u{feff}').map(|s| s.to_string()).unwrap_or(t)
}

/// The delimiter that splits the first lines into the same number of fields, and most of them.
fn guess_delim(text: &str, ext: &str) -> Option<char> {
    if matches!(ext, "tsv" | "tab") {
        return Some('\t');
    }
    let head: String = text.lines().take(50).collect::<Vec<_>>().join("\n");
    let mut best: Option<(char, (usize, usize))> = None;
    for d in [',', '\t', ';', '|'] {
        let rows = split_text(&head, &[d], Some('"'), false);
        let counts: Vec<usize> = rows.iter().filter(|r| r.iter().any(|f| !f.is_empty())).map(|r| r.len()).collect();
        let mut sorted = counts.clone();
        sorted.sort_unstable();
        let usual = sorted.get(sorted.len() / 2).copied().unwrap_or(0);
        if usual < 2 {
            continue;
        }
        let agree = counts.iter().filter(|c| **c == usual).count() * 10 / counts.len().max(1);
        if best.is_none_or(|b| (agree, usual) > b.1) {
            best = Some((d, (agree, usual)));
        }
    }
    best.map(|b| b.0)
}

/// Where columns start in text lined up with spaces.
pub fn guess_breaks(text: &str) -> Vec<usize> {
    let ls: Vec<Vec<char>> = text.lines().filter(|l| !l.trim().is_empty()).take(200).map(|l| l.chars().collect()).collect();
    let most = ls.iter().map(|l| l.len()).max().unwrap_or(0);
    // a column ends where every line has a space (or has ended), two or more wide, or one that lasts
    let blank = |p: usize| ls.iter().all(|l| l.get(p).is_none_or(|c| *c == ' '));
    (1..most).filter(|p| blank(p - 1) && !blank(*p) && ls.iter().any(|l| l.len() > *p && l[..*p].iter().any(|c| *c != ' '))).collect()
}

/// Text split into rows of fields. A quoted field can have delimiters and line breaks in it.
pub fn split_text(text: &str, delims: &[char], quote: Option<char>, merge: bool) -> Vec<Vec<String>> {
    let mut out = vec![];
    let mut row: Vec<String> = vec![];
    let mut cur = String::new();
    let mut quoted = false;
    let mut after = false;
    let mut it = text.chars().peekable();
    while let Some(c) = it.next() {
        if quoted {
            if Some(c) == quote {
                if it.peek() == Some(&c) {
                    it.next();
                    cur.push(c);
                } else {
                    quoted = false;
                }
            } else {
                cur.push(c);
            }
            continue;
        }
        if Some(c) == quote && cur.trim().is_empty() {
            cur.clear();
            quoted = true;
            after = false;
        } else if c == '\n' || c == '\r' {
            if c == '\r' && it.peek() == Some(&'\n') {
                it.next();
            }
            row.push(std::mem::take(&mut cur));
            out.push(std::mem::take(&mut row));
            after = false;
        } else if delims.contains(&c) {
            if !(merge && after) {
                row.push(std::mem::take(&mut cur));
            }
            after = true;
        } else {
            cur.push(c);
            after = false;
        }
    }
    if !cur.is_empty() || !row.is_empty() {
        row.push(cur);
        out.push(row);
    }
    out
}

/// A text file's rows, and how it was split.
pub fn text_rows(text: &str, ext: &str, o: &TextOptions) -> (Rows, Split) {
    // the lines left out
    let mut rest = text;
    for _ in 0..o.skip {
        rest = rest.find('\n').map_or("", |i| &rest[i + 1..]);
    }
    let split = match &o.split {
        Split::Auto => match guess_delim(rest, ext) {
            Some(d) => Split::By(vec![d]),
            None => {
                let b = guess_breaks(rest);
                // (prose has gaps too, but not many lines with the same ones)
                if b.is_empty() || rest.lines().filter(|l| !l.trim().is_empty()).count() < 3 { Split::By(vec![]) } else { Split::Fixed(b) }
            }
        },
        Split::Fixed(b) if b.is_empty() => Split::Fixed(guess_breaks(rest)),
        s => s.clone(),
    };
    let rows = match &split {
        Split::Fixed(b) => rest.lines().map(|l| crate::ops::split_line(l, &SplitMode::Fixed { breaks: b.clone() })).collect(),
        Split::By(d) => split_text(rest, d, o.quote, o.merge),
        Split::Auto => vec![],
    };
    (rows.into_iter().map(|r| r.into_iter().map(Field::from).collect()).collect(), split)
}

// ---------------------------------------------------------------------------
// JSON
// ---------------------------------------------------------------------------

#[derive(Debug, PartialEq)]
enum Json {
    Null,
    Bool(bool),
    /// As written, so that long numbers keep their digits.
    Num(String),
    Str(String),
    List(Vec<Json>),
    Obj(Vec<(String, Json)>),
}

struct JsonReader<'a> {
    b: &'a [u8],
    s: &'a str,
    at: usize,
    depth: usize,
}

impl JsonReader<'_> {
    fn space(&mut self) {
        while self.b.get(self.at).is_some_and(|c| c.is_ascii_whitespace()) {
            self.at += 1;
        }
    }
    fn wrong<T>(&self) -> Result<T, String> {
        let line = self.s[..self.s.floor_char_boundary(self.at)].matches('\n').count() + 1;
        Err(format!("This file isn't valid JSON: there's a problem at line {}.", line))
    }
    fn string(&mut self) -> Result<String, String> {
        let mut out = String::new();
        self.at += 1;
        loop {
            let from = self.at;
            while self.b.get(self.at).is_some_and(|c| !matches!(c, b'"' | b'\\')) {
                self.at += 1;
            }
            out.push_str(&self.s[from..self.at]);
            match self.b.get(self.at) {
                Some(b'"') => {
                    self.at += 1;
                    return Ok(out);
                }
                Some(b'\\') => {
                    let c = self.b.get(self.at + 1).copied().unwrap_or(0);
                    self.at += 2;
                    match c {
                        b'n' => out.push('\n'),
                        b't' => out.push('\t'),
                        b'r' | b'b' | b'f' => {}
                        b'u' => {
                            let mut unit = || -> Option<u32> {
                                let v = u32::from_str_radix(self.s.get(self.at..self.at + 4)?, 16).ok();
                                self.at += 4;
                                v
                            };
                            let Some(mut u) = unit() else { return self.wrong() };
                            if (0xD800..0xDC00).contains(&u) && self.s.get(self.at..self.at + 2) == Some("\\u") {
                                self.at += 2;
                                let low = u32::from_str_radix(self.s.get(self.at..self.at + 4).unwrap_or(""), 16).unwrap_or(0);
                                self.at += 4;
                                u = 0x10000 + ((u - 0xD800) << 10) + low.saturating_sub(0xDC00);
                            }
                            out.push(char::from_u32(u).unwrap_or('\u{fffd}'));
                        }
                        b'"' | b'\\' | b'/' => out.push(c as char),
                        _ => return self.wrong(),
                    }
                }
                _ => return self.wrong(),
            }
        }
    }
    fn value(&mut self) -> Result<Json, String> {
        self.space();
        if self.depth > 200 {
            return self.wrong();
        }
        match self.b.get(self.at) {
            Some(b'"') => Ok(Json::Str(self.string()?)),
            Some(open @ (b'[' | b'{')) => {
                let (obj, end) = (*open == b'{', if *open == b'{' { b'}' } else { b']' });
                self.at += 1;
                self.depth += 1;
                let (mut list, mut pairs) = (vec![], vec![]);
                loop {
                    self.space();
                    if self.b.get(self.at) == Some(&end) && list.is_empty() && pairs.is_empty() {
                        break;
                    }
                    if obj {
                        if self.b.get(self.at) != Some(&b'"') {
                            return self.wrong();
                        }
                        let k = self.string()?;
                        self.space();
                        if self.b.get(self.at) != Some(&b':') {
                            return self.wrong();
                        }
                        self.at += 1;
                        pairs.push((k, self.value()?));
                    } else {
                        list.push(self.value()?);
                    }
                    self.space();
                    match self.b.get(self.at) {
                        Some(b',') => self.at += 1,
                        Some(c) if *c == end => break,
                        _ => return self.wrong(),
                    }
                }
                self.at += 1;
                self.depth -= 1;
                Ok(if obj { Json::Obj(pairs) } else { Json::List(list) })
            }
            Some(_) => {
                let from = self.at;
                while self.b.get(self.at).is_some_and(|c| c.is_ascii_alphanumeric() || matches!(c, b'-' | b'+' | b'.')) {
                    self.at += 1;
                }
                match &self.s[from..self.at] {
                    "true" => Ok(Json::Bool(true)),
                    "false" => Ok(Json::Bool(false)),
                    "null" => Ok(Json::Null),
                    n if n.parse::<f64>().is_ok() => Ok(Json::Num(n.into())),
                    _ => {
                        self.at = from;
                        self.wrong()
                    }
                }
            }
            None => self.wrong(),
        }
    }
}

fn json_field(j: &Json) -> Field {
    match j {
        Json::Null => Field::default(),
        Json::Bool(b) => Field { text: if *b { "TRUE" } else { "FALSE" }.into(), value: Some((Value::Bool(*b), String::new())) },
        Json::Num(n) => {
            let v = n.parse::<f64>().ok().filter(|_| n.bytes().filter(|c| c.is_ascii_digit()).count() <= 15 && !n.contains(['e', 'E']));
            Field { text: n.clone(), value: v.map(|v| (Value::Number(v), String::new())) }
        }
        // text in the file is text, whatever it looks like (dates apart)
        Json::Str(s) => Field { text: s.clone(), value: (!looks_like_date(s)).then(|| (Value::Text(s.clone()), String::new())) },
        Json::List(l) => l.iter().map(|x| json_field(x).text).collect::<Vec<_>>().join(", ").into(),
        Json::Obj(p) => p.iter().map(|(k, v)| format!("{}: {}", k, json_field(v).text)).collect::<Vec<_>>().join(", ").into(),
    }
}

fn looks_like_date(s: &str) -> bool {
    let b = s.as_bytes();
    b.len() >= 10 && b[4] == b'-' && b[7] == b'-' && b[..10].iter().enumerate().all(|(i, c)| i == 4 || i == 7 || c.is_ascii_digit())
}

/// Objects as rows, with a column for each key. An object inside one has its keys after a dot.
fn json_table(items: &[Json]) -> Rows {
    let mut cols: Vec<String> = vec![];
    let mut at: std::collections::HashMap<String, usize> = Default::default();
    let mut rows: Rows = vec![];
    fn put(name: &str, j: &Json, row: &mut Vec<Field>, cols: &mut Vec<String>, at: &mut std::collections::HashMap<String, usize>) {
        if let Json::Obj(p) = j {
            for (k, v) in p {
                put(&if name.is_empty() { k.clone() } else { format!("{}.{}", name, k) }, v, row, cols, at);
            }
            return;
        }
        let i = *at.entry(name.to_string()).or_insert_with(|| {
            cols.push(name.to_string());
            cols.len() - 1
        });
        if row.len() <= i {
            row.resize(i + 1, Field::default());
        }
        row[i] = json_field(j);
    }
    for j in items {
        let mut row = vec![];
        match j {
            Json::Obj(_) => put("", j, &mut row, &mut cols, &mut at),
            j => put("Value", j, &mut row, &mut cols, &mut at),
        }
        rows.push(row);
    }
    rows.insert(0, cols.into_iter().map(Field::from).collect());
    rows
}

fn json_parts(text: &str) -> Result<Vec<Part>, String> {
    let mut r = JsonReader { b: text.as_bytes(), s: text, at: 0, depth: 0 };
    let mut all = vec![r.value()?];
    // one after another, a line each (JSON Lines)
    loop {
        r.space();
        if r.at >= r.b.len() {
            break;
        }
        all.push(r.value()?);
    }
    let one = if all.len() > 1 { Json::List(all) } else { all.pop().unwrap() };
    let mut out = vec![];
    // every list of objects in the file is a table; lists in the rows of another aren't
    fn find(name: &str, j: &Json, out: &mut Vec<Part>) {
        match j {
            Json::List(l) if !l.is_empty() => {
                if l.iter().all(|x| matches!(x, Json::List(_))) {
                    let rows = l.iter().map(|x| if let Json::List(c) = x { c.iter().map(json_field).collect() } else { vec![] }).collect();
                    out.push(Part { name: name.into(), rows });
                } else {
                    out.push(Part { name: name.into(), rows: json_table(l) });
                }
            }
            Json::Obj(p) => p.iter().for_each(|(k, v)| find(&if name == "Data" { k.clone() } else { format!("{}.{}", name, k) }, v, out)),
            _ => {}
        }
    }
    find("Data", &one, &mut out);
    if !matches!(one, Json::List(_)) {
        // and the file as a list of what it says
        let Json::Obj(p) = &one else { return Ok(vec![Part { name: "Data".into(), rows: vec![vec![json_field(&one)]] }]) };
        let mut rows: Rows = vec![vec!["Name".to_string().into(), "Value".to_string().into()]];
        rows.extend(p.iter().map(|(k, v)| vec![k.clone().into(), json_field(v)]));
        out.push(Part { name: "Everything, by name".into(), rows });
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// XML, web pages and Word documents
// ---------------------------------------------------------------------------

use crate::io::xlsx_styles::Node;

fn xml_parts(b: &[u8]) -> Result<Vec<Part>, String> {
    let doc = crate::io::xlsx_styles::parse_xml(b).ok_or("This file isn't valid XML.")?;
    // elements that repeat inside another are the rows of a table
    let mut found: Vec<(String, Vec<&Node>)> = vec![];
    fn go<'a>(n: &'a Node, found: &mut Vec<(String, Vec<&'a Node>)>) {
        let mut by: Vec<(&str, Vec<&Node>)> = vec![];
        for k in &n.kids {
            match by.iter_mut().find(|b| b.0 == k.name) {
                Some(b) => b.1.push(k),
                None => by.push((&k.name, vec![k])),
            }
        }
        for (name, v) in by {
            let rows = v.len() > 1 && v.iter().any(|k| !k.kids.is_empty() || k.attrs().next().is_some());
            if rows {
                match found.iter_mut().find(|f| f.0 == name) {
                    Some(f) => f.1.extend(v),
                    None => found.push((name.to_string(), v)),
                }
            } else {
                v.into_iter().for_each(|k| go(k, found));
            }
        }
    }
    go(&doc, &mut found);
    if found.is_empty() {
        let mut all = vec![];
        fn deepest<'a>(n: &'a Node, all: &mut Vec<&'a Node>) {
            if n.kids.is_empty() { all.push(n) } else { n.kids.iter().for_each(|k| deepest(k, all)) }
        }
        deepest(&doc, &mut all);
        let rows = std::iter::once(("Name".to_string(), "Value".to_string())).chain(all.iter().map(|n| (n.name.clone(), n.text.trim().to_string()))).map(|(a, b)| vec![a.into(), b.into()]).collect();
        return Ok(vec![Part { name: "Data".into(), rows }]);
    }
    let mut out: Vec<Part> = found
        .into_iter()
        .map(|(name, nodes)| {
            let mut cols: Vec<String> = vec![];
            let mut rows: Rows = vec![];
            fn put(name: String, text: &str, row: &mut Vec<Field>, cols: &mut Vec<String>) {
                let i = cols.iter().position(|c| *c == name).unwrap_or_else(|| {
                    cols.push(name);
                    cols.len() - 1
                });
                if row.len() <= i {
                    row.resize(i + 1, Field::default());
                }
                if !row[i].text.is_empty() {
                    row[i].text.push_str(", ");
                }
                row[i].text.push_str(text.trim());
            }
            fn cells(n: &Node, before: &str, row: &mut Vec<Field>, cols: &mut Vec<String>) {
                let named = |k: &str| if before.is_empty() { k.to_string() } else { format!("{}.{}", before, k) };
                for (k, v) in n.attrs() {
                    put(named(k), v, row, cols);
                }
                for k in &n.kids {
                    if k.kids.is_empty() && k.attrs().next().is_none() {
                        put(named(&k.name), &k.text, row, cols);
                    } else {
                        cells(k, &named(&k.name), row, cols);
                    }
                }
                if !n.text.trim().is_empty() && (n.kids.is_empty() || before.is_empty()) {
                    put(if before.is_empty() { n.name.clone() } else { before.to_string() }, &n.text, row, cols);
                }
            }
            for n in nodes {
                let mut row = vec![];
                cells(n, "", &mut row, &mut cols);
                rows.push(row);
            }
            rows.insert(0, cols.into_iter().map(Field::from).collect());
            Part { name, rows }
        })
        .collect();
    out.sort_by_key(|p| std::cmp::Reverse(p.rows.len()));
    Ok(out)
}

fn html_parts(text: &str) -> Vec<Part> {
    let low = text.to_ascii_lowercase();
    let mut out: Vec<Part> = vec![];
    let mut at = 0;
    while let Some(i) = low[at..].find("<table") {
        let from = at + i;
        // up to the end of this one, with any inside it
        let (mut depth, mut p) = (0, from);
        let end = loop {
            let open = low[p..].find("<table").map(|x| p + x);
            let shut = low[p..].find("</table").map(|x| p + x);
            match (open, shut) {
                (Some(o), Some(s)) if o < s => {
                    depth += 1;
                    p = o + 6;
                }
                (_, Some(s)) => {
                    depth -= 1;
                    p = s + 7;
                    if depth <= 0 {
                        break p;
                    }
                }
                _ => break low.len(),
            }
        };
        if let Some(rows) = crate::htmlclip::parse_html_table(&text[from..end]) {
            let title = low[from..end].find("<caption").and_then(|c| {
                let t = &text[from + c..end];
                let t = &t[t.find('>')? + 1..];
                Some(t[..t.find('<')?].trim().to_string()).filter(|t| !t.is_empty())
            });
            out.push(Part { name: title.unwrap_or_else(|| format!("Table {}", out.len() + 1)), rows: rows.into_iter().map(|r| r.into_iter().map(|c| c.text.into()).collect()).collect() });
        }
        at = end.max(from + 6);
    }
    out
}

fn docx_parts(path: &Path) -> Result<Vec<Part>, String> {
    let bad = "This file can't be read as a Word document.";
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).map_err(|e| e.to_string())?).map_err(|_| bad)?;
    let mut b = vec![];
    std::io::Read::read_to_end(&mut z.by_name("word/document.xml").map_err(|_| bad)?, &mut b).map_err(|_| bad)?;
    let doc = crate::io::xlsx_styles::parse_xml(&b).ok_or(bad)?;
    fn words(n: &Node, out: &mut String) {
        for k in &n.kids {
            match k.name.as_str() {
                "t" => out.push_str(&k.text),
                "tab" => out.push('\t'),
                "br" | "cr" => out.push('\n'),
                "p" => {
                    if !out.is_empty() {
                        out.push('\n');
                    }
                    words(k, out);
                }
                "del" | "tbl" => {}
                _ => words(k, out),
            }
        }
    }
    let mut tables = vec![];
    doc.find_all("tbl", &mut tables);
    let mut out = vec![];
    for (i, t) in tables.iter().enumerate() {
        let mut rows: Rows = vec![];
        for tr in t.all("tr") {
            let mut row: Vec<Field> = vec![];
            for tc in tr.all("tc") {
                let p = tc.kid("tcPr");
                // the lower cells of a merged one are empty
                let under = p.and_then(|p| p.kid("vMerge")).is_some_and(|m| m.get("val") != Some("restart"));
                let mut s = String::new();
                words(tc, &mut s);
                row.push(if under { Field::default() } else { s.trim().to_string().into() });
                let span = p.and_then(|p| p.kid("gridSpan")).and_then(|g| g.num::<usize>("val")).unwrap_or(1).clamp(1, 1000);
                row.extend((1..span).map(|_| Field::default()));
            }
            rows.push(row);
        }
        out.push(Part { name: format!("Table {}", i + 1), rows });
    }
    // the text around the tables, a line each
    let mut rows: Rows = vec![];
    if let Some(body) = doc.kid("document").and_then(|d| d.kid("body")) {
        for p in body.all("p") {
            let mut s = String::new();
            words(p, &mut s);
            if !s.trim().is_empty() {
                rows.push(vec![s.trim().to_string().into()]);
            }
        }
    }
    if !rows.is_empty() {
        out.push(Part { name: "Text".into(), rows });
    }
    if out.is_empty() { Err("There's no text in this document.".into()) } else { Ok(out) }
}

/// A web page saved as one file (.mht): the page inside it.
fn mht(text: &str) -> String {
    let Some(i) = text.to_ascii_lowercase().find("content-type: text/html") else { return text.to_string() };
    let part = &text[i..];
    let (head, body) = part.split_once("\r\n\r\n").or_else(|| part.split_once("\n\n")).unwrap_or(("", part));
    let head = head.to_ascii_lowercase();
    let body = body.split("\n------").next().unwrap_or(body);
    if head.contains("quoted-printable") {
        let joined = body.replace("=\r\n", "").replace("=\n", "");
        let b = joined.as_bytes();
        let mut out = vec![];
        let mut i = 0;
        while i < b.len() {
            let hex = (b[i] == b'=').then(|| b.get(i + 1..i + 3).and_then(|h| std::str::from_utf8(h).ok()).and_then(|h| u8::from_str_radix(h, 16).ok())).flatten();
            out.push(hex.unwrap_or(b[i]));
            i += if hex.is_some() { 3 } else { 1 };
        }
        return decode(&out, Encoding::Auto);
    }
    if head.contains("base64") {
        use base64::Engine;
        let t: String = body.chars().filter(|c| c.is_ascii_alphanumeric() || matches!(c, '+' | '/' | '=')).collect();
        if let Ok(b) = base64::engine::general_purpose::STANDARD.decode(t) {
            return decode(&b, Encoding::Auto);
        }
    }
    body.to_string()
}

fn workbook_parts(path: &Path, password: Option<&str>) -> Result<Vec<Part>, String> {
    let wb = crate::io::open_with(path, password)?;
    let mut out = vec![];
    for (si, sh) in wb.sheets.iter().enumerate() {
        let (rows, cols) = sh.data_extent();
        let take = |g: Range| -> Rows {
            (g.r1..=g.r2)
                .map(|r| {
                    (g.c1..=g.c2)
                        .map(|c| match sh.value_ref(r, c) {
                            None | Some(Value::Empty) => Field::default(),
                            Some(v) => Field { text: wb.display(si, r, c).text.trim().to_string(), value: Some((v.clone(), wb.style(sh.style_id(r, c)).num_fmt.clone())) },
                        })
                        .collect()
                })
                .collect()
        };
        for t in &sh.tables {
            out.push(Part { name: format!("{} (table on {})", t.name, sh.name), rows: take(t.range) });
        }
        if rows > 0 && cols > 0 {
            out.push(Part { name: sh.name.clone(), rows: take(Range::new(0, 0, rows - 1, cols - 1)) });
        }
    }
    if out.is_empty() { Err("There's nothing in this workbook.".into()) } else { Ok(out) }
}

/// What can be imported from a file that isn't text.
pub fn parts(path: &Path, password: Option<&str>) -> Result<Vec<Part>, String> {
    let read = || std::fs::read(path).map_err(|e| e.to_string());
    let mut v = match kind_of(path).map(|k| KINDS[k].0) {
        Some("PDF") => {
            let found = crate::pdfread::read(path, password)?;
            let tables: Vec<&crate::pdfread::Found> = found.iter().filter(|f| f.table.is_some()).collect();
            let plain = |r: &[Vec<String>]| -> Rows { r.iter().map(|r| r.iter().cloned().map(Field::from).collect()).collect() };
            let mut v = vec![];
            // a table that goes on over several pages
            if tables.len() > 1 && tables.iter().all(|t| t.rows[0].len() == tables[0].rows[0].len()) {
                let mut rows = plain(&tables[0].rows);
                for t in &tables[1..] {
                    let same_top = t.rows[0] == tables[0].rows[0];
                    rows.extend(plain(&t.rows[same_top as usize..]));
                }
                v.push(Part { name: "All tables, one after another".into(), rows });
            }
            for (i, t) in tables.iter().enumerate() {
                v.push(Part { name: format!("Table {} (page {})", i + 1, t.page), rows: plain(&t.rows) });
            }
            for p in found.iter().filter(|f| f.table.is_none()) {
                v.push(Part { name: format!("Page {}, all of its text", p.page), rows: plain(&p.rows) });
            }
            v
        }
        Some("Workbook") => workbook_parts(path, password)?,
        Some("Web page") => {
            let t = decode(&read()?, Encoding::Auto);
            let v = html_parts(&if crate::io::ext(path) == "mht" { mht(&t) } else { t });
            if v.is_empty() {
                return Err("There are no tables in this web page.".into());
            }
            v
        }
        Some("JSON") => json_parts(&decode(&read()?, Encoding::Auto))?,
        Some("XML") => xml_parts(&read()?)?,
        Some("Word document") => docx_parts(path)?,
        _ => return Err("Tabula can't import this kind of file.".into()),
    };
    v.retain(|p| p.rows.iter().any(|r| r.iter().any(|f| !f.text.is_empty())));
    if v.is_empty() { Err("There's nothing to import in this file.".into()) } else { Ok(v) }
}

// ---------------------------------------------------------------------------
// Onto the sheet
// ---------------------------------------------------------------------------

/// Whether the first row looks like headings: all text, over something that isn't.
pub fn has_headings(rows: &Rows) -> bool {
    let is_num = |f: &Field| match &f.value {
        Some((v, _)) => !matches!(v, Value::Text(_) | Value::Empty),
        None => crate::value::parse_number_text(&f.text).is_some(),
    };
    let Some(top) = rows.first().filter(|r| r.iter().filter(|f| !f.text.is_empty()).count() > 1 || r.len() == 1) else { return false };
    let mut names: Vec<String> = top.iter().filter(|f| !f.text.is_empty()).map(|f| f.text.to_lowercase()).collect();
    let n = names.len();
    names.sort();
    names.dedup();
    rows.len() > 1 && names.len() == n && !top.iter().any(is_num) && (rows[1..].iter().take(50).any(|r| r.iter().any(is_num)) || n == rows[1].iter().filter(|f| !f.text.is_empty()).count())
}

/// Puts rows on a sheet from a cell on, each column as its format says. Returns the cells filled.
pub fn put(wb: &mut Workbook, sheet: usize, at: (u32, u32), rows: &Rows, formats: &[ColFmt], headings: bool) -> Option<Range> {
    let o = TcOptions { mode: SplitMode::Fixed { breaks: vec![] }, formats: vec![], decimal_sep: '.', thousands_sep: ',', trailing_minus: true };
    let mut far: Option<(u32, u32)> = None;
    for (i, row) in rows.iter().enumerate() {
        let r = at.0 + i as u32;
        if r >= MAX_ROWS {
            break;
        }
        let mut c = at.1;
        for (k, f) in row.iter().enumerate() {
            let fmt = formats.get(k).unwrap_or(&ColFmt::General);
            if *fmt == ColFmt::Skip {
                continue;
            }
            if c >= MAX_COLS {
                break;
            }
            if !f.text.is_empty() || f.value.is_some() {
                match (&f.value, fmt) {
                    _ if headings && i == 0 => put_text(wb, sheet, r, c, f.text.trim()),
                    (Some((v, nf)), ColFmt::General) => {
                        let sid = wb.sheets[sheet].style_id(r, c);
                        let keep = nf.is_empty() || nf.eq_ignore_ascii_case("general");
                        let sid = if keep { sid } else { wb.intern_style(crate::workbook::Style { num_fmt: nf.clone(), ..wb.style(sid).clone() }) };
                        let cell = wb.sheets[sheet].cell_mut(r, c);
                        (cell.value, cell.formula, cell.ast, cell.style) = (v.clone(), None, None, sid);
                    }
                    // (what begins with = in a file of data isn't a formula to run)
                    (None, ColFmt::General) if f.text.starts_with('=') => put_text(wb, sheet, r, c, &f.text),
                    // exact where there's nothing to tidy: spaces inside a field stay
                    // (12.50- is a negative number to accounting programs)
                    (None, ColFmt::General) if !f.text.trim_end().ends_with('-') => wb.set_input(sheet, r, c, if crate::value::parse_number_text(&f.text).is_some() { f.text.trim() } else { &f.text }),
                    _ => put_converted(wb, sheet, r, c, f.text.trim(), fmt, &o),
                }
                let m = far.get_or_insert((r, c));
                *m = (m.0.max(r), m.1.max(c));
            }
            c += 1;
        }
    }
    far.map(|(r, c)| Range::new(at.0, at.1, r, c))
}

fn put_text(wb: &mut Workbook, sheet: usize, r: u32, c: u32, t: &str) {
    let cell = wb.sheets[sheet].cell_mut(r, c);
    (cell.value, cell.formula, cell.ast) = (if t.is_empty() { Value::Empty } else { Value::Text(t.into()) }, None, None);
}

/// A name for a new sheet from a file's or a part's.
pub fn sheet_name(wb: &Workbook, path: &Path, part: Option<&str>) -> String {
    let stem = path.file_stem().map(|s| s.to_string_lossy().to_string()).unwrap_or_else(|| "Import".into());
    let from = part.map(|p| p.to_string()).unwrap_or(stem);
    let n: String = from.chars().map(|c| if matches!(c, '[' | ']' | ':' | '*' | '?' | '/' | '\\') { ' ' } else { c }).take(28).collect();
    let n = n.trim().trim_matches('\'').to_string();
    wb.unique_sheet_name(if n.is_empty() { "Import" } else { &n })
}

pub fn cell_name(at: (u32, u32)) -> String {
    CellRef::new(at.0, at.1).to_a1()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn texts(r: &Rows) -> String {
        r.iter().map(|r| r.iter().map(|f| f.text.as_str()).collect::<Vec<_>>().join("/")).collect::<Vec<_>>().join("|")
    }

    #[test]
    fn text_files() {
        let auto = |t: &str| text_rows(t, "txt", &TextOptions::default());
        assert_eq!(texts(&auto("a,b\n1,\"x, y\"\n\"line\nbreak\",\"say \"\"hi\"\"\"").0), "a/b|1/x, y|line\nbreak/say \"hi\"");
        assert_eq!(auto("a;b\n1,5;2\n3,5;4").1, Split::By(vec![';']));
        assert_eq!(texts(&auto("Name       Qty\nTea          5\nOat milk    10\n").0), "Name/Qty|Tea/5|Oat milk/10");
        assert_eq!(texts(&auto("Just one line of words").0), "Just one line of words");
        let o = TextOptions { skip: 1, split: Split::By(vec![' ']), merge: true, ..Default::default() };
        assert_eq!(texts(&text_rows("title\na   b\nc d", "txt", &o).0), "a/b|c/d");
        // encodings
        assert_eq!(decode(b"caf\xe9", Encoding::Auto), "café");
        assert_eq!(decode("\u{feff}café".as_bytes(), Encoding::Auto), "café");
        assert_eq!(decode(&[0xFF, 0xFE, b'a', 0, b'b', 0], Encoding::Auto), "ab");
    }

    #[test]
    fn json() {
        let p = json_parts(r#"{"made":"2024","rows":[{"id":"007","n":1.5,"at":{"town":"Bath"}},{"id":"008","ok":true,"tags":["a","b"]}]}"#).unwrap();
        assert_eq!(p[0].name, "rows");
        assert_eq!(texts(&p[0].rows), "id/n/at.town/ok/tags|007/1.5/Bath|008///TRUE/a, b");
        assert_eq!(p[0].rows[1][0].value, Some((Value::Text("007".into()), String::new())));
        assert_eq!(texts(&json_parts("[[1,2],[3,4]]").unwrap()[0].rows), "1/2|3/4");
        assert_eq!(texts(&json_parts("{\"a\":1}\n{\"a\":\"\\u00e9\\n\"}").unwrap()[0].rows), "a|1|é\n");
        assert!(json_parts("{\"a\":\n oops}").unwrap_err().contains("line 2"));
    }

    #[test]
    fn xml_and_html() {
        let p = xml_parts(b"<shop><info>x</info><items><item id='1'><name>Tea</name><price cur='GBP'>2.5</price></item><item id='2'><name>Milk</name></item></items></shop>").unwrap();
        assert_eq!((p[0].name.as_str(), texts(&p[0].rows).as_str()), ("item", "id/name/price.cur/price|1/Tea/GBP/2.5|2/Milk"));
        let p = html_parts("<p>x</p><table><caption>One</caption><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table><TABLE><tr><td>z</td></tr></TABLE>");
        assert_eq!(p.len(), 2);
        assert_eq!((p[0].name.as_str(), p[1].name.as_str()), ("One", "Table 2"));
        assert_eq!(texts(&p[1].rows), "z");
    }

    #[test]
    fn onto_a_sheet() {
        let (rows, _) = text_rows("Code,When,Total,Note\n007,03/04/2024,\"1,200\",=1+1\n", "csv", &TextOptions::default());
        assert!(has_headings(&rows));
        let mut wb = Workbook::new();
        let g = put(&mut wb, 0, (1, 1), &rows, &[ColFmt::Text, ColFmt::Date("MDY".into()), ColFmt::General, ColFmt::General], true).unwrap();
        assert_eq!(g.to_a1(), "B2:E3");
        let sh = &wb.sheets[0];
        assert_eq!(sh.value(2, 1), Value::Text("007".into()));
        assert_eq!(sh.value(2, 2), Value::Number(45355.0));
        assert_eq!(sh.value(2, 3), Value::Number(1200.0));
        assert_eq!(sh.value(2, 4), Value::Text("=1+1".into()));
        let g = put(&mut wb, 0, (9, 0), &rows, &[ColFmt::Skip, ColFmt::Skip], false).unwrap();
        assert_eq!(g.to_a1(), "A10:B11");
    }
}
