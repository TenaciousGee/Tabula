//! Protected sheets and workbooks: what's allowed, the password's check, how each format keeps
//! them, and whether a change breaks the rules. (Files that need a password to open are in crypt.rs;
//! this protection only guards against changes, and what's in the file can be read.)

use crate::address::{Range, parse_range};
use crate::crypt::{Hash, random, same, utf16, xor_check};
use crate::io::xlsx_styles::{Node, parse_xml};
use crate::workbook::*;
use base64::Engine;
use base64::engine::general_purpose::STANDARD as B64;

/// Excel's words when something protected is changed.
pub const SHEET_SAYS: &str = "The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet (Review > Unprotect Sheet). You might be asked for a password.";
pub const BOOK_SAYS: &str = "The workbook's structure is protected, so sheets can't be added, deleted, renamed, moved, hidden or shown. To make a change, use Review > Protect Workbook.";
const SPIN: u32 = 100_000;

/// What a password is checked against. The formats keep different digests of it, so all are made
/// when it's known, and those a file has are kept when it isn't. None at all: no password.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Key {
    /// Excel's old 16-bit check
    pub old: Option<u16>,
    pub spun: Option<Spun>,
    /// OpenDocument's digests, with the names it gives them (two when one's made from the other)
    pub odf: Option<(Vec<u8>, String, Option<String>)>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Spun {
    pub name: String,
    pub salt: Vec<u8>,
    pub value: Vec<u8>,
    pub turns: u32,
}

const ODF_SHA1: &str = "http://www.w3.org/2000/09/xmldsig#sha1";
const ODF_OLD: &str = "http://docs.oasis-open.org/office/ns/table/legacy-hash-excel";

fn old_check(password: &str) -> u16 {
    let b: Vec<u8> = password.chars().map(|c| crate::formula::functions::code_1252(c) as u8).collect();
    xor_check(&b)
}

impl Key {
    pub fn new(password: &str) -> Key {
        if password.is_empty() {
            return Key::default();
        }
        let salt = random::<16>().to_vec();
        Key {
            old: Some(old_check(password)),
            spun: Some(Spun { value: Hash::Sha512.spun(&salt, password, SPIN, false), name: "SHA-512".into(), salt, turns: SPIN }),
            odf: Some((Hash::Sha1.of(&[&utf16(password)]), ODF_SHA1.into(), None)),
        }
    }

    pub fn is_set(&self) -> bool {
        self.old.is_some() || self.spun.is_some() || self.odf.is_some()
    }

    /// Whether a password is the right one: by the strongest check there is.
    pub fn opens(&self, password: &str) -> bool {
        if let Some(s) = &self.spun {
            if let Some(h) = Hash::named(&s.name) {
                return same(&h.spun(&s.salt, password, s.turns, false), &s.value);
            }
        }
        if let Some((v, one, two)) = &self.odf {
            let digest = |n: &str, b: &[u8]| if n.ends_with("sha256") { Hash::Sha256.of(&[b]) } else { Hash::Sha1.of(&[b]) };
            let old = old_check(password).to_be_bytes();
            return match two {
                _ if one == ODF_OLD => same(v, &two.as_ref().map(|t| digest(t, &old)).unwrap_or(old.to_vec())),
                _ => same(v, &digest(one, &utf16(password))) || same(v, &digest(one, password.as_bytes())),
            };
        }
        self.old.is_none_or(|o| o == old_check(password))
    }

    /// From the attributes of an .xlsx element, whose names start with `p` in the workbook's.
    fn from_xlsx(n: &Node, p: &str) -> Key {
        let at = |a: &str| if p.is_empty() { n.get(a) } else { n.get(&format!("{}{}{}", p, a[..1].to_uppercase(), &a[1..])) };
        let b = |a: &str| at(a).and_then(|v| B64.decode(v).ok());
        Key {
            old: at("password").and_then(|v| u16::from_str_radix(v, 16).ok()).filter(|v| *v != 0),
            spun: at("algorithmName").zip(b("hashValue")).map(|(a, value)| Spun { name: a.into(), salt: b("saltValue").unwrap_or_default(), value, turns: at("spinCount").and_then(|s| s.parse().ok()).unwrap_or(0) }),
            odf: None,
        }
    }

    fn to_xlsx(&self, p: &str) -> String {
        let at = |a: &str, v: String| if p.is_empty() { format!(" {}=\"{}\"", a, v) } else { format!(" {}{}{}=\"{}\"", p, a[..1].to_uppercase(), &a[1..], v) };
        // (what Excel 2013 and later write; the old check would only make the password easier to find)
        if let Some(s) = &self.spun {
            return [at("algorithmName", crate::io::xlsx_extra::esc(&s.name)), at("hashValue", B64.encode(&s.value)), at("saltValue", B64.encode(&s.salt)), at("spinCount", s.turns.to_string())].concat();
        }
        self.old.map(|o| at("password", format!("{:04X}", o))).unwrap_or_default()
    }

    fn from_odf(get: &dyn Fn(&str) -> Option<String>) -> Key {
        let Some(v) = get("protection-key").and_then(|v| B64.decode(v.trim()).ok()).filter(|v| !v.is_empty()) else { return Key::default() };
        let one = get("protection-key-digest-algorithm").unwrap_or_else(|| ODF_SHA1.into());
        Key { odf: Some((v, one, get("protection-key-digest-algorithm-2"))), ..Default::default() }
    }

    fn to_odf(&self) -> String {
        let made = self.odf.clone().or_else(|| self.old.map(|o| (Hash::Sha1.of(&[&o.to_be_bytes()]), ODF_OLD.to_string(), Some(ODF_SHA1.to_string()))));
        let Some((v, one, two)) = made else { return String::new() };
        let two = two.map(|t| format!(" loext:protection-key-digest-algorithm-2=\"{}\"", t)).unwrap_or_default();
        format!(" table:protection-key=\"{}\" table:protection-key-digest-algorithm=\"{}\"{}", B64.encode(v), one, two)
    }

    fn fits(&self, ext: &str) -> bool {
        match ext {
            "xls" => self.old.is_some(),
            "ods" => self.odf.is_some() || self.old.is_some(),
            "xlsx" | "xlsm" => self.spun.is_some() || self.old.is_some(),
            _ => true,
        }
    }
}

/// What people may do on a protected sheet, in the order of Excel's Protect Sheet dialog.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Allow {
    SelectLocked,
    SelectUnlocked,
    FormatCells,
    FormatColumns,
    FormatRows,
    InsertColumns,
    InsertRows,
    InsertLinks,
    DeleteColumns,
    DeleteRows,
    Sort,
    AutoFilter,
    Pivots,
    Objects,
    Scenarios,
}

use Allow::*;

/// Each with its attribute in an .xlsx file, its bit in an .xls file, its name in LibreOffice's
/// .ods files, and what the dialog says.
pub const ALLOW: [(Allow, &str, u32, &str, &str); 15] = [
    (SelectLocked, "selectLockedCells", 10, "select-protected-cells", "Select locked cells"),
    (SelectUnlocked, "selectUnlockedCells", 14, "select-unprotected-cells", "Select unlocked cells"),
    (FormatCells, "formatCells", 2, "", "Format cells"),
    (FormatColumns, "formatColumns", 3, "", "Format columns"),
    (FormatRows, "formatRows", 4, "", "Format rows"),
    (InsertColumns, "insertColumns", 5, "insert-columns", "Insert columns"),
    (InsertRows, "insertRows", 6, "insert-rows", "Insert rows"),
    (InsertLinks, "insertHyperlinks", 7, "", "Insert links"),
    (DeleteColumns, "deleteColumns", 8, "delete-columns", "Delete columns"),
    (DeleteRows, "deleteRows", 9, "delete-rows", "Delete rows"),
    (Sort, "sort", 11, "", "Sort"),
    (AutoFilter, "autoFilter", 12, "use-autofilter", "Use AutoFilter"),
    (Pivots, "pivotTables", 13, "use-pivot", "Use PivotTables and charts"),
    (Objects, "objects", 0, "", "Edit charts and notes"),
    (Scenarios, "scenarios", 1, "", "Edit scenarios"),
];

#[derive(Clone, Debug, PartialEq)]
pub struct SheetProtection {
    pub key: Key,
    /// One bit for each `Allow`.
    pub allowed: u32,
}

impl SheetProtection {
    /// As Excel suggests: cells may be selected, and nothing else.
    pub fn new(password: &str) -> SheetProtection {
        SheetProtection { key: Key::new(password), allowed: 1 << SelectLocked as u32 | 1 << SelectUnlocked as u32 }
    }

    pub fn may(&self, a: Allow) -> bool {
        self.allowed >> a as u32 & 1 != 0
    }

    pub fn set(&mut self, a: Allow, on: bool) {
        self.allowed = self.allowed & !(1 << a as u32) | (on as u32) << a as u32;
    }
}

/// Cells people may change on a protected sheet though they're locked (Allow Edit Ranges).
#[derive(Clone, Debug, PartialEq)]
pub struct EditRange {
    pub ranges: Vec<Range>,
    /// Changing them takes a password of their own.
    pub password: bool,
    /// The rest of the element as it was in the file.
    pub rest: String,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct BookProtection {
    pub key: Key,
    pub structure: bool,
    pub windows: bool,
}

impl Sheet {
    pub fn protected(&self) -> bool {
        self.protection.is_some()
    }

    /// Whether the sheet's protection, if any, leaves something allowed.
    pub fn may(&self, a: Allow) -> bool {
        self.protection.as_ref().is_none_or(|p| p.may(a))
    }
}

/// Whether a cell can't be changed: locked, on a protected sheet, and in no range left open.
pub fn locked(wb: &Workbook, si: usize, r: u32, c: u32) -> bool {
    let sh = &wb.sheets[si];
    sh.protected() && wb.style(sh.style_id(r, c)).locked && !sh.edit_ranges.iter().any(|e| !e.password && e.ranges.iter().any(|g| g.contains(r, c)))
}

/// Whether a cell can be selected.
pub fn selectable(wb: &Workbook, si: usize, r: u32, c: u32) -> bool {
    let sh = &wb.sheets[si];
    match &sh.protection {
        None => true,
        Some(p) if p.may(SelectLocked) => true,
        Some(p) => p.may(SelectUnlocked) && !locked(wb, si, r, c),
    }
}

/// Whether a cell's formula isn't to be shown.
pub fn formula_hidden(wb: &Workbook, si: usize, r: u32, c: u32) -> bool {
    let sh = &wb.sheets[si];
    sh.protected() && sh.get(r, c).is_some_and(|x| x.formula.is_some()) && wb.style(sh.style_id(r, c)).hidden
}

/// Whether any of a block of cells is locked.
pub fn any_locked(wb: &Workbook, si: usize, g: Range) -> bool {
    let sh = &wb.sheets[si];
    if !sh.protected() {
        return false;
    }
    if (g.rows() as u64) * (g.cols() as u64) > 2_000_000 {
        // whole rows or columns: by what they're formatted as
        let of = |id: u32| wb.style(id).locked;
        return if g.is_full_cols() { (g.c1..=g.c2).any(|c| of(sh.col_styles.get(&c).copied().unwrap_or(0))) } else { true };
    }
    (g.r1..=g.r2).any(|r| (g.c1..=g.c2).any(|c| locked(wb, si, r, c)))
}

/// Why `new` isn't a change that `old`'s protection allows, if it isn't. `si` is the sheet being
/// worked on: elsewhere, formulas may have been adjusted to follow what they refer to.
pub fn refusal(old: &Workbook, new: &Workbook, si: usize) -> Option<&'static str> {
    if old.protection.as_ref().is_some_and(|p| p.structure) {
        let list = |w: &Workbook| w.sheets.iter().map(|s| (s.name.clone(), s.hidden, s.tab_color)).collect::<Vec<_>>();
        if list(old) != list(new) {
            return Some(BOOK_SAYS);
        }
    }
    for (i, a) in old.sheets.iter().enumerate() {
        let Some(p) = &a.protection else { continue };
        // the same sheet now: where it was, or by its name if sheets were moved
        let same_place = old.sheets.len() == new.sheets.len() && new.sheets[i].name == a.name;
        let Some(j) = (if same_place { Some(i) } else { new.sheet_index(&a.name) }) else { continue };
        let b = &new.sheets[j];
        if b.protection != a.protection {
            // (protecting and unprotecting is done elsewhere, with the password)
            return Some(SHEET_SAYS);
        }
        let (mut content, mut looks, mut bad) = (false, false, false);
        // (a PivotTable rewrites its own cells)
        let pivots: Vec<Range> = if p.may(Pivots) { a.pivots.iter().chain(&b.pivots).filter_map(|v| v.out).collect() } else { vec![] };
        a.cells.each_difference(&b.cells, |(r, c), x, y| {
            if pivots.iter().any(|g| g.contains(r, c)) {
                return;
            }
            let text = |x: Option<&Cell>| x.map(|x| (x.formula.clone(), if x.formula.is_some() { crate::value::Value::Empty } else { x.value.clone() })).unwrap_or((None, crate::value::Value::Empty));
            let (s, t) = (text(x), text(y));
            if s != t && !(i != si && s.0.is_some() && t.0.is_some()) {
                content = true;
                bad |= locked(old, i, r, c);
            }
            if old.style(a.style_id(r, c)) != new.style(b.style_id(r, c)) {
                looks = true;
                // what's typed or pasted into cells that may be changed can bring its format
                bad |= !p.may(FormatCells) && locked(old, i, r, c);
            }
        });
        let formats = a.row_styles != b.row_styles || a.col_styles != b.col_styles || a.cond_formats.len() != b.cond_formats.len();
        if bad
            || !p.may(FormatCells) && (formats || looks && !content)
            || !p.may(FormatColumns) && (a.col_widths != b.col_widths || a.hidden_cols != b.hidden_cols || a.def_col_width != b.def_col_width)
            || !p.may(FormatRows) && (a.row_heights != b.row_heights || a.hidden_rows != b.hidden_rows)
            || !p.may(Objects) && (a.comments != b.comments || a.charts.len() != b.charts.len())
            || !p.may(Pivots) && a.pivots.len() != b.pivots.len()
            || !p.may(InsertLinks) && a.links != b.links
            || !p.may(Allow::AutoFilter) && a.autofilter != b.autofilter
            || a.autofilter.as_ref().map(|f| f.range) != b.autofilter.as_ref().map(|f| f.range)
            || a.merges != b.merges
            || a.row_outline != b.row_outline
            || a.col_outline != b.col_outline
            || a.collapsed_rows != b.collapsed_rows
            || a.collapsed_cols != b.collapsed_cols
            || a.validations != b.validations
            || a.tables.iter().map(|t| t.range).ne(b.tables.iter().map(|t| t.range))
        {
            return Some(SHEET_SAYS);
        }
    }
    None
}

// ---- .xlsx ----

/// What a sheet's XML, without its cells, says.
pub fn sheet_from_xlsx(xml: &str, sh: &mut Sheet) {
    let re = crate::io::xlsx_charts::cached_re(r"<(?:\w+:)?sheetProtection\s[^>]*>").unwrap();
    let node = |t: &str, name: &str| {
        let t = if t.ends_with("/>") { t.to_string() } else { format!("{}/>", t.trim_end_matches('>')) };
        parse_xml(t.as_bytes()).and_then(|n| n.kid(name).cloned())
    };
    if let Some(n) = re.find(xml).and_then(|m| node(m.as_str(), "sheetProtection")).filter(|n| n.on("sheet", false)) {
        let mut p = SheetProtection { key: Key::from_xlsx(&n, ""), allowed: 0 };
        for (a, name, ..) in ALLOW {
            // (each says what's locked, and only some are unless said)
            p.set(a, !n.on(name, !matches!(a, SelectLocked | SelectUnlocked | Objects | Scenarios)));
        }
        sh.protection = Some(p);
    }
    let re = crate::io::xlsx_charts::cached_re(r"(?s)<(?:\w+:)?protectedRange\s[^>]*>").unwrap();
    for m in re.find_iter(xml) {
        let Some(n) = node(m.as_str(), "protectedRange") else { continue };
        let ranges: Vec<Range> = n.get("sqref").unwrap_or("").split_whitespace().filter_map(parse_range).collect();
        let rest = ["name", "securityDescriptor", "password", "algorithmName", "hashValue", "saltValue", "spinCount"].iter().filter_map(|a| Some(format!(" {}=\"{}\"", a, crate::io::xlsx_extra::esc(n.get(a)?)))).collect();
        sh.edit_ranges.push(EditRange { ranges, password: Key::from_xlsx(&n, "").is_set(), rest });
    }
}

/// The elements for a sheet: sheetProtection and protectedRanges.
pub fn sheet_to_xlsx(sh: &Sheet) -> [String; 2] {
    let lock = sh.protection.as_ref().map(|p| {
        let mut s = format!("<sheetProtection{} sheet=\"1\"", p.key.to_xlsx(""));
        for (a, name, ..) in ALLOW {
            let usual = matches!(a, SelectLocked | SelectUnlocked | Objects | Scenarios);
            if p.may(a) != usual {
                s.push_str(&format!(" {}=\"{}\"", name, !p.may(a) as u8));
            }
        }
        s + "/>"
    });
    let open: String = sh.edit_ranges.iter().filter(|e| !e.ranges.is_empty()).map(|e| format!("<protectedRange sqref=\"{}\"{}/>", e.ranges.iter().map(|g| g.to_a1()).collect::<Vec<_>>().join(" "), e.rest)).collect();
    [lock.unwrap_or_default(), if open.is_empty() { open } else { format!("<protectedRanges>{}</protectedRanges>", open) }]
}

pub fn book_from_xlsx(xml: &str, wb: &mut Workbook) {
    let tag = |n: &str| crate::io::xlsx_charts::cached_re(&format!(r"<(?:\w+:)?{}\s[^>]*>", n)).unwrap().find(xml).map(|m| format!("{}/>", m.as_str().trim_end_matches('>').trim_end_matches('/')));
    if let Some(n) = tag("workbookProtection").and_then(|t| parse_xml(t.as_bytes())).and_then(|n| n.kid("workbookProtection").cloned()) {
        let p = BookProtection { key: Key { odf: None, ..Key::from_xlsx(&n, "workbook") }, structure: n.on("lockStructure", false), windows: n.on("lockWindows", false) };
        if p.structure || p.windows {
            wb.protection = Some(p);
        }
    }
    wb.sharing = tag("fileSharing").filter(|t| t.starts_with("<fileSharing"));
}

pub fn book_to_xlsx(xml: String, wb: &Workbook) -> String {
    let mut s = xml;
    if let Some(p) = &wb.protection {
        let e = format!("<workbookProtection{}{}{}/>", p.key.to_xlsx("workbook"), if p.structure { " lockStructure=\"1\"" } else { "" }, if p.windows { " lockWindows=\"1\"" } else { "" });
        if let Some(at) = s.find("<bookViews").or_else(|| s.find("<sheets")) {
            s.insert_str(at, &e);
        }
    }
    if let Some(e) = &wb.sharing {
        if let Some(at) = s.find("<workbookPr").or_else(|| s.find("<workbookProtection")).or_else(|| s.find("<bookViews")) {
            s.insert_str(at, e);
        }
    }
    s
}

// ---- .ods ----

/// From a table's attributes and the start of what's in it.
pub fn sheet_from_odf(attrs: &[(String, String)], inside: &str) -> Option<SheetProtection> {
    let get = |k: &str| attrs.iter().find(|a| a.0.split(':').next_back() == Some(k)).map(|a| a.1.clone());
    if get("protected").as_deref() != Some("true") {
        return None;
    }
    let mut p = SheetProtection { key: Key::from_odf(&get), allowed: 1 << SelectLocked as u32 | 1 << SelectUnlocked as u32 };
    let start = inside.trim_start();
    if start.starts_with("<loext:table-protection") || start.starts_with("<table:table-protection") {
        let tag = &start[..start.find('>').unwrap_or(0)];
        for (a, _, _, name, _) in ALLOW {
            let name = if name.is_empty() { format!("tabula:{}", own_name(a)) } else { format!(":{}", name) };
            p.set(a, tag.contains(&format!("{}=\"true\"", name)));
        }
    }
    Some(p)
}

fn own_name(a: Allow) -> String {
    ALLOW[a as usize].1.to_string()
}

/// A table's attributes, and the element that comes first in it.
pub fn sheet_to_odf(sh: &Sheet) -> (String, String) {
    let Some(p) = &sh.protection else { return Default::default() };
    let mut s = String::from("<loext:table-protection");
    for (a, _, _, name, _) in ALLOW.iter().filter(|a| p.may(a.0)) {
        s.push_str(&if name.is_empty() { format!(" tabula:{}=\"true\"", own_name(*a)) } else { format!(" loext:{}=\"true\"", name) });
    }
    (format!(" table:protected=\"true\"{}", p.key.to_odf()), s + "/>")
}

pub fn book_from_odf(attrs: &[(String, String)]) -> Option<BookProtection> {
    let get = |k: &str| attrs.iter().find(|a| a.0.split(':').next_back() == Some(k)).map(|a| a.1.clone());
    (get("structure-protected").as_deref() == Some("true")).then(|| BookProtection { key: Key::from_odf(&get), structure: true, windows: false })
}

pub fn book_to_odf(wb: &Workbook) -> String {
    wb.protection.as_ref().filter(|p| p.structure).map(|p| format!(" table:structure-protected=\"true\"{}", p.key.to_odf())).unwrap_or_default()
}

// ---- .xls ----

/// The records at the start of a sheet, and the one near its end with what's allowed.
pub fn sheet_to_xls(sh: &Sheet) -> (Vec<(u16, u16)>, Option<Vec<u8>>) {
    let Some(p) = &sh.protection else { return (vec![], None) };
    let mut v = vec![(0x0012, 1)];
    if !p.may(Scenarios) {
        v.push((0x00DD, 1));
    }
    if !p.may(Objects) {
        v.push((0x0063, 1));
    }
    if let Some(o) = p.key.old {
        v.push((0x0013, o));
    }
    let mut d = vec![0u8; 12];
    d[..2].copy_from_slice(&0x0867u16.to_le_bytes());
    d.extend([2, 0, 1, 0xFF, 0xFF, 0xFF, 0xFF]);
    d.extend(ALLOW.iter().filter(|a| p.may(a.0)).fold(0u32, |x, a| x | 1 << a.2).to_le_bytes());
    (v, Some(d))
}

/// What the records of a sheet or of the workbook say, gathered as they're read.
#[derive(Default)]
pub struct XlsLocks {
    on: bool,
    windows: bool,
    objects: bool,
    scenarios: bool,
    old: u16,
    feature: Option<u32>,
}

impl XlsLocks {
    /// True if the record is one of these.
    pub fn take(&mut self, id: u16, d: &[u8]) -> bool {
        let v = d.get(..2).map_or(0, |b| u16::from_le_bytes([b[0], b[1]]));
        match id {
            0x0012 => self.on = v != 0,
            0x0019 => self.windows = v != 0,
            0x0063 => self.objects = v != 0,
            0x00DD => self.scenarios = v != 0,
            0x0013 => self.old = v,
            0x0867 if d.get(12) == Some(&2) => self.feature = d.get(19..23).map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]])),
            _ => return false,
        }
        true
    }

    fn key(&self) -> Key {
        Key { old: Some(self.old).filter(|o| *o != 0), ..Default::default() }
    }

    pub fn sheet(&self) -> Option<SheetProtection> {
        if !self.on {
            return None;
        }
        let mut p = SheetProtection { key: self.key(), ..SheetProtection::new("") };
        if let Some(f) = self.feature {
            ALLOW.iter().for_each(|a| p.set(a.0, f >> a.2 & 1 != 0));
        }
        p.set(Objects, !self.objects);
        p.set(Scenarios, !self.scenarios);
        Some(p)
    }

    pub fn book(&self) -> Option<BookProtection> {
        (self.on || self.windows).then(|| BookProtection { key: self.key(), structure: self.on, windows: self.windows })
    }
}

/// What a file of this type can't keep of the workbook's protection.
pub fn losses(wb: &Workbook, ext: &str) -> Vec<String> {
    let mut out = vec![];
    if ext == "csv" || ext == "tsv" || ext == "txt" {
        return out;
    }
    let keys = wb.sheets.iter().filter_map(|s| s.protection.as_ref().map(|p| &p.key)).chain(wb.protection.as_ref().map(|p| &p.key));
    if keys.into_iter().any(|k| k.is_set() && !k.fits(ext)) {
        out.push("the password that takes protection off (Tabula can only carry it over if you unprotect and protect again here; the protection stays, without a password)".into());
    }
    if ext != "xlsx" && ext != "xlsm" {
        if wb.sheets.iter().any(|s| !s.edit_ranges.is_empty()) {
            out.push("ranges that may be edited on protected sheets (their cells become locked)".into());
        }
        if wb.sharing.is_some() {
            out.push("the password or advice about changing the file".into());
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keys() {
        // (what other programs make of these: openpyxl, LibreOffice)
        assert_eq!((old_check("Pässword1"), old_check("Bookpass")), (0xE3FA, 0x9673));
        assert_eq!(B64.encode(Key::new("Pässword1").odf.unwrap().0), "any9ycWDVBi+6UZ2VpJFt7me1wo=");
        let k = Key::new("Pässword1");
        assert!(k.opens("Pässword1") && !k.opens("pässword1"));
        for part in [Key { spun: None, odf: None, ..k.clone() }, Key { spun: None, old: None, ..k.clone() }] {
            assert!(part.opens("Pässword1") && !part.opens("password1") && part.is_set());
        }
        assert!(Key::default().opens("anything") && !Key::new("").is_set());
    }
}
