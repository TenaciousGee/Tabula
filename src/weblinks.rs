//! Links on cells (Insert > Link): to web pages, email addresses, files, and places in the
//! workbook. (Links to other workbooks in formulas are in links.rs.)

use crate::address::{Range, parse_range};
use crate::value::Value;
use crate::workbook::*;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct WebLink {
    pub range: Range,
    /// The web address, mailto: address or file. Empty for a place in this workbook.
    pub target: String,
    /// The place in the workbook ("Sheet2!A1" or a name), or the part of the page or file after #.
    pub place: String,
    pub tip: String,
}

/// The colour Excel gives links.
pub const BLUE: u32 = 0x0563C1;

impl WebLink {
    /// A link from what's typed: "#Sheet2!A1", "www.example.com", "someone@example.com" and so on.
    pub fn new(range: Range, typed: &str) -> WebLink {
        let t = typed.trim();
        let l = WebLink { range, ..Default::default() };
        if let Some(p) = t.strip_prefix('#') {
            return WebLink { place: p.to_string(), ..l };
        }
        let scheme = t.split_once(':').is_some_and(|(s, _)| s.len() > 1 && s.chars().all(|c| c.is_ascii_alphanumeric() || matches!(c, '+' | '-' | '.')));
        let t = if scheme {
            t.to_string()
        } else if t.contains('@') && !t.contains(['/', ' ']) {
            format!("mailto:{}", t)
        } else if t.to_lowercase().starts_with("www.") {
            format!("https://{}", t)
        } else {
            t.to_string()
        };
        match t.split_once('#') {
            Some((a, b)) => WebLink { target: a.to_string(), place: b.to_string(), ..l },
            None => WebLink { target: t, ..l },
        }
    }

    /// The address as it's typed and shown.
    pub fn address(&self) -> String {
        if self.place.is_empty() { self.target.clone() } else { format!("{}#{}", self.target, self.place) }
    }
}

impl Sheet {
    pub fn link_at(&self, r: u32, c: u32) -> Option<&WebLink> {
        self.links.iter().rev().find(|l| l.range.contains(r, c))
    }

    /// Takes links off a block of cells, leaving the rest of any that go beyond it.
    pub fn clear_links(&mut self, g: Range) {
        if self.links.iter().all(|l| l.range.intersect(&g).is_none()) {
            return;
        }
        let old = std::mem::take(&mut self.links);
        for l in old {
            self.links.extend(crate::validation::subtract(l.range, g).into_iter().map(|range| WebLink { range, ..l.clone() }));
        }
    }
}

/// The link a cell follows when it's clicked: its own, or that of a HYPERLINK formula.
pub fn follow(wb: &Workbook, si: usize, r: u32, c: u32) -> Option<WebLink> {
    use crate::formula::parser::Expr;
    let sh = &wb.sheets[si];
    if let Some(l) = sh.link_at(r, c) {
        return Some(l.clone());
    }
    let Expr::Func(n, args) = &**sh.get(r, c)?.ast.as_ref()? else { return None };
    if n != "HYPERLINK" {
        return None;
    }
    let mut ev = crate::formula::eval::Evaluator::new(wb);
    ev.use_stored = true;
    let to = match ev.eval_one(si, r, c, args.first()?)? {
        Value::Text(t) if !t.trim().is_empty() => t,
        _ => return None,
    };
    Some(WebLink::new(Range::cell(r, c), &to))
}

/// Where a place in the workbook is.
pub fn place(wb: &Workbook, si: usize, p: &str) -> Option<(usize, Range)> {
    let p = p.trim();
    if let Some((s, cells)) = p.rsplit_once('!') {
        let s = s.trim_matches('\'').replace("''", "'");
        if let (Some(i), Some(g)) = (wb.sheet_index(&s), parse_range(&cells.replace('$', ""))) {
            return Some((i, g));
        }
    } else if let Some(g) = parse_range(&p.replace('$', "")) {
        return Some((si, g));
    }
    crate::names::area(wb, si, p)
}

/// Whether an address is one to open without asking: a web page or an email.
pub fn is_web(target: &str) -> bool {
    let t = target.to_lowercase();
    ["http://", "https://", "mailto:"].iter().any(|s| t.starts_with(s))
}

/// "Sheet2!A1" as OpenDocument writes it, "Sheet2.A1", and back.
pub fn place_to_odf(p: &str) -> String {
    match p.rsplit_once('!') {
        Some((s, c)) => format!("{}.{}", s, c.replace('$', "")),
        None => p.to_string(),
    }
}

pub fn place_from_odf(wb: &Workbook, p: &str) -> String {
    let t = p.trim_start_matches('$');
    if let Some((s, c)) = t.rsplit_once('.') {
        let name = s.trim_matches('\'').replace("''", "'");
        let c = c.replace('$', "");
        // (each end of a range may name the sheet)
        if wb.sheet_index(&name).is_some() || parse_range(&c).is_some() {
            return format!("{}!{}", crate::formula::parser::quote_sheet(&name), c);
        }
    }
    if wb.sheet_index(t).is_some() { format!("{}!A1", crate::formula::parser::quote_sheet(t)) } else { p.to_string() }
}

// ---------------------------------------------------------------------------
// Excel 97-2003 (HLINK records)
// ---------------------------------------------------------------------------

const STD: [u8; 16] = [0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B];
const URL: [u8; 16] = [0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11, 0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B];
const FILE: [u8; 16] = [0x03, 0x03, 0, 0, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46];

fn wide(s: &str) -> Vec<u8> {
    s.encode_utf16().chain([0]).flat_map(|c| c.to_le_bytes()).collect()
}

fn from_wide(b: &[u8]) -> String {
    let u: Vec<u16> = b.chunks_exact(2).map(|c| u16::from_le_bytes([c[0], c[1]])).take_while(|c| *c != 0).collect();
    String::from_utf16_lossy(&u)
}

/// A link as HLINK and (with a tip) HLINKTOOLTIP records.
pub fn to_xls(l: &WebLink) -> Option<Vec<(u16, Vec<u8>)>> {
    let g = l.range;
    if g.r1 > 65535 || g.c1 > 255 {
        return None;
    }
    let area: Vec<u8> = [g.r1, g.r2.min(65535), g.c1, g.c2.min(255)].iter().flat_map(|v| (*v as u16).to_le_bytes()).collect();
    let mut d = area.clone();
    d.extend(STD);
    d.extend(2u32.to_le_bytes());
    let web = l.target.split_once(':').is_some_and(|x| x.0.len() > 1);
    let absolute = web || l.target.starts_with(['/', '\\']);
    let flags = (!l.target.is_empty()) as u32 | (absolute as u32) << 1 | ((!l.place.is_empty()) as u32) << 3;
    d.extend(flags.to_le_bytes());
    if web {
        let u = wide(&l.target);
        d.extend(URL);
        d.extend((u.len() as u32).to_le_bytes());
        d.extend(u);
    } else if !l.target.is_empty() {
        let mut t = l.target.as_str();
        let mut up = 0u16;
        while let Some(x) = t.strip_prefix("../") {
            t = x;
            up += 1;
        }
        let ansi: Vec<u8> = t.chars().map(|c| if c.is_ascii() { c as u8 } else { b'?' }).chain([0]).collect();
        let full: Vec<u8> = t.encode_utf16().flat_map(|c| c.to_le_bytes()).collect();
        d.extend(FILE);
        d.extend(up.to_le_bytes());
        d.extend((ansi.len() as u32).to_le_bytes());
        d.extend(ansi);
        d.extend([0xFF, 0xFF, 0xAD, 0xDE]);
        d.extend([0; 20]);
        d.extend((full.len() as u32 + 6).to_le_bytes());
        d.extend((full.len() as u32).to_le_bytes());
        d.extend(3u16.to_le_bytes());
        d.extend(full);
    }
    if !l.place.is_empty() {
        let w = wide(&l.place);
        d.extend((w.len() as u32 / 2).to_le_bytes());
        d.extend(w);
    }
    if d.len() > 8000 {
        return None;
    }
    let mut out = vec![(0x01B8, d)];
    if !l.tip.is_empty() {
        let mut t = 0x0800u16.to_le_bytes().to_vec();
        t.extend(area);
        t.extend(wide(&l.tip.chars().take(255).collect::<String>()));
        out.push((0x0800, t));
    }
    Some(out)
}

pub fn from_xls(d: &[u8]) -> Option<WebLink> {
    let u16a = |i: usize| d.get(i..i + 2).map(|b| u16::from_le_bytes([b[0], b[1]]) as u32);
    let u32a = |i: usize| d.get(i..i + 4).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]));
    let range = Range { r1: u16a(0)?, r2: u16a(2)?, c1: u16a(4)?, c2: u16a(6)? };
    let flags = u32a(28)?;
    let mut at = 32;
    let string = |at: &mut usize| -> Option<String> {
        let n = u32a(*at)? as usize * 2;
        let s = from_wide(d.get(*at + 4..(*at + 4).checked_add(n)?)?);
        *at += 4 + n;
        Some(s)
    };
    let mut l = WebLink { range, ..Default::default() };
    if flags & 0x10 != 0 {
        string(&mut at)?;
    }
    if flags & 0x80 != 0 {
        string(&mut at)?;
    }
    if flags & 1 != 0 && flags & 0x100 != 0 {
        l.target = string(&mut at)?;
    } else if flags & 1 != 0 {
        let id = d.get(at..at + 16)?;
        at += 16;
        if id == URL {
            let n = u32a(at)? as usize;
            l.target = from_wide(d.get(at + 4..at.checked_add(4 + n)?)?);
            at += 4 + n;
        } else if id == FILE {
            let up = u16a(at)? as usize;
            let n = u32a(at + 2)? as usize;
            let ansi = d.get(at + 6..at.checked_add(6 + n)?)?;
            at += 6 + n + 24;
            let more = u32a(at)? as usize;
            at += 4;
            let name = if more > 6 {
                let n = u32a(at)? as usize;
                from_wide(d.get(at + 6..at.checked_add(6 + n)?)?)
            } else {
                ansi.iter().take_while(|b| **b != 0).map(|b| *b as char).collect()
            };
            at += more;
            l.target = format!("{}{}", "../".repeat(up.min(50)), name.replace('\\', "/"));
        } else {
            return None;
        }
    }
    if flags & 8 != 0 {
        l.place = string(&mut at)?;
    }
    Some(l)
}

/// The cells and text of an HLINKTOOLTIP record.
pub fn tip_from_xls(d: &[u8]) -> Option<(Range, String)> {
    let v = |i: usize| d.get(i..i + 2).map(|b| u16::from_le_bytes([b[0], b[1]]) as u32);
    Some((Range { r1: v(2)?, r2: v(4)?, c1: v(6)?, c2: v(8)? }, from_wide(d.get(10..)?)))
}
