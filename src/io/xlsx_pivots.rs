//! PivotTables in .xlsx files, as Excel's own.
//!
//! Each one is a definition (which fields go where, and the lines of the report) and a cache
//! (what the source's columns hold). Tabula leaves the records themselves out, as Excel does
//! when "Save source data with file" is off, and asks for the report to be refreshed when the
//! file is opened. Excel's own ones are read into Tabula's when it can do all that they do;
//! the others are kept as they are and written back.

use super::xlsx_charts::{cached_re, read_part, rels_of};
use super::xlsx_extra::{edit_sheet, esc, sheet_files};
use super::xlsx_styles::{Node, builtin, parse_xml};
use crate::address::{MAX_COLS, Range, parse_range};
use crate::chart::DataRef;
use crate::pivot::*;
use crate::pivot_calc::{self, Op, PERIODS, TopUnit, ValueTest};
use crate::value::Value;
use crate::workbook::*;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::path::Path;
use std::sync::Arc;

const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RNS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// Who last refreshed the reports: a file that Excel has saved since says someone else.
const OWNER: &str = "Tabula";
/// The number Excel has for the "Values" that stand among the column fields.
const VALUES: i64 = -2;
const FILL: u32 = 0xDDEBF7;
const LINE: u32 = 0x9BC2E6;

const AGGS: [(&str, Agg); 11] = [
    ("sum", Agg::Sum),
    ("count", Agg::Count),
    ("average", Agg::Average),
    ("max", Agg::Max),
    ("min", Agg::Min),
    ("product", Agg::Product),
    ("countNums", Agg::CountNums),
    ("stdDev", Agg::StdDev),
    ("stdDevp", Agg::StdDevP),
    ("var", Agg::Var),
    ("varp", Agg::VarP),
];
const SHOWN: [(&str, ShowAs); 8] = [
    ("percentOfTotal", ShowAs::PctGrand),
    ("percentOfCol", ShowAs::PctCol),
    ("percentOfRow", ShowAs::PctRow),
    ("percent", ShowAs::PctOf),
    ("difference", ShowAs::Diff),
    ("percentDiff", ShowAs::PctDiff),
    ("runTotal", ShowAs::Running),
    ("index", ShowAs::Index),
];
/// The calculations that came with Excel 2010, which go in an extension.
const SHOWN_SINCE: [(&str, ShowAs); 6] = [
    ("percentOfParentRow", ShowAs::PctParentRow),
    ("percentOfParentCol", ShowAs::PctParentCol),
    ("percentOfParent", ShowAs::PctParent),
    ("percentOfRunningTotal", ShowAs::PctRunning),
    ("rankAscending", ShowAs::RankAsc),
    ("rankDescending", ShowAs::RankDesc),
];
/// What a base item is when it's the one before or after.
const PREVIOUS: usize = 1048828;
const NEXT: usize = 1048829;
/// The most ranges of numbers worth listing.
const MOST_RANGES: usize = 30_000;
/// From the shortest to the longest, as a file has them.
const GROUPS: [(&str, DateGroup, &str); 7] = [
    ("seconds", DateGroup::Seconds, "Seconds"),
    ("minutes", DateGroup::Minutes, "Minutes"),
    ("hours", DateGroup::Hours, "Hours"),
    ("days", DateGroup::YearDays, "Days"),
    ("months", DateGroup::Months, "Months"),
    ("quarters", DateGroup::Quarters, "Quarters"),
    ("years", DateGroup::Years, "Years"),
];
/// The attributes and names of chosen subtotals.
const SUBS: [(Agg, &str, &str); 11] = [
    (Agg::Sum, "sumSubtotal", "sum"),
    (Agg::Count, "countASubtotal", "countA"),
    (Agg::Average, "avgSubtotal", "avg"),
    (Agg::Max, "maxSubtotal", "max"),
    (Agg::Min, "minSubtotal", "min"),
    (Agg::Product, "productSubtotal", "product"),
    (Agg::CountNums, "countSubtotal", "count"),
    (Agg::StdDev, "stdDevSubtotal", "stdDev"),
    (Agg::StdDevP, "stdDevPSubtotal", "stdDevP"),
    (Agg::Var, "varSubtotal", "var"),
    (Agg::VarP, "varPSubtotal", "varP"),
];

/// Excel's names for a filter's tests of labels, figures and dates, and for the same in the
/// AutoFilter that goes with each.
const TESTS: [(Op, &str, &str, &str); 14] = [
    (Op::Equal, "Equal", "Equal", "equal"),
    (Op::NotEqual, "NotEqual", "NotEqual", "notEqual"),
    (Op::Begins, "BeginsWith", "", "equal"),
    (Op::NotBegins, "NotBeginsWith", "", "notEqual"),
    (Op::Ends, "EndsWith", "", "equal"),
    (Op::NotEnds, "NotEndsWith", "", "notEqual"),
    (Op::Contains, "Contains", "", "equal"),
    (Op::NotContains, "NotContains", "", "notEqual"),
    (Op::Greater, "GreaterThan", "NewerThan", "greaterThan"),
    (Op::GreaterEq, "GreaterThanOrEqual", "NewerThanOrEqual", "greaterThanOrEqual"),
    (Op::Less, "LessThan", "OlderThan", "lessThan"),
    (Op::LessEq, "LessThanOrEqual", "OlderThanOrEqual", "lessThanOrEqual"),
    (Op::Between, "Between", "Between", ""),
    (Op::NotBetween, "NotBetween", "NotBetween", ""),
];

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

/// A name as an attribute, where line breaks are spelt out.
pub(super) fn name_attr(s: &str) -> String {
    esc(s).replace('\r', "_x000d_").replace('\n', "_x000a_").replace('\t', "_x0009_")
}

pub(super) fn iso(n: f64) -> String {
    let days = n.floor();
    let secs = ((n - days) * 86400.0).round() as u32;
    let (days, secs) = if secs >= 86400 { (days + 1.0, 0) } else { (days, secs) };
    let (y, m, d) = crate::numfmt::serial_to_ymd(days).unwrap_or((1900, 1, 1));
    format!("{:04}-{:02}-{:02}T{:02}:{:02}:{:02}", y, m, d, secs / 3600, secs / 60 % 60, secs % 60)
}

/// The column of a PivotTable's source, or a grouping of one, as the file has it.
struct Item {
    x: usize,
    label: String,
    hidden: bool,
    /// Listed for form's sake, with nothing in the source under it.
    spare: bool,
}

/// What goes in the file for one PivotTable: its two parts, with places for the numbers of
/// formats (`{F:0.00}`), which depend on the rest of the file.
struct Written {
    si: usize,
    table: String,
    cache: String,
    slices: Vec<WrittenSlice>,
}

/// What a slicer has of one report's field: its items by their places in the cache, or for a
/// timeline nothing more than its dates.
#[derive(Clone)]
pub struct WrittenSlice {
    pub cache: String,
    /// What the file calls the field.
    pub field: String,
    pub items: String,
    pub count: usize,
}

/// A report that's been put in the file.
pub struct Placed {
    pub si: usize,
    pub name: String,
    /// The number of what's known of its source.
    pub cache: usize,
    pub slices: Vec<WrittenSlice>,
    /// The slicers it has when it's one that Tabula only keeps.
    pub kept: Vec<String>,
}

/// What's to be saved of the workbook's PivotTables.
pub struct Plan {
    /// By sheet and PivotTable: whether Excel can have it, or why not.
    made: Vec<((usize, usize), Result<Written, &'static str>)>,
    kept: Vec<(usize, usize)>,
}

fn format_slot(f: &str) -> String {
    format!("\u{1}{}\u{2}", f)
}

impl Plan {
    pub fn new(wb: &Workbook) -> Plan {
        let now = crate::numfmt::now_serial();
        let mut made = vec![];
        for (si, sh) in wb.sheets.iter().enumerate() {
            for (pi, p) in sh.pivots.iter().enumerate() {
                made.push(((si, pi), define(wb, si, p, now)));
            }
        }
        // a report whose cells have all been cleared has been deleted
        let kept = wb
            .sheets
            .iter()
            .enumerate()
            .flat_map(|(si, sh)| sh.kept_pivots.iter().enumerate().filter(|(_, k)| k.blank || sh.cells.range((k.at.r1, 0)..=(k.at.r2, MAX_COLS)).any(|((r, c), x)| k.at.contains(*r, *c) && !x.value.is_empty())).map(move |(ki, _)| (si, ki)))
            .collect();
        Plan { made, kept }
    }

    pub fn is_empty(&self) -> bool {
        self.kept.is_empty() && self.made.iter().all(|m| m.1.is_err())
    }

    /// The sheet and name of each PivotTable that will be in the file.
    pub fn names(&self, wb: &Workbook) -> Vec<(String, String)> {
        let made = self.made.iter().filter(|m| m.1.is_ok()).map(|((s, p), _)| (*s, &wb.sheets[*s].pivots[*p].name));
        made.chain(self.kept.iter().map(|(s, k)| (*s, &wb.sheets[*s].kept_pivots[*k].name))).map(|(s, n)| (wb.sheets[s].name.clone(), n.clone())).collect()
    }

    /// The reports that each slicer can be joined to in the file, which have to share what's
    /// known of their source: those that share it with the most, or the first.
    fn sharing(&self, cache: &str) -> (Vec<(usize, usize)>, Vec<(usize, usize)>) {
        let all: Vec<_> = self.made.iter().filter_map(|m| m.1.as_ref().ok().filter(|w| w.slices.iter().any(|s| s.cache == cache)).map(|w| (m.0, &w.cache))).collect();
        let Some(best) = all.iter().rev().max_by_key(|a| all.iter().filter(|b| a.1 == b.1).count()).map(|a| a.1) else { return (vec![], vec![]) };
        let (yes, no): (Vec<_>, Vec<_>) = all.into_iter().partition(|a| a.1 == best);
        (yes.into_iter().map(|a| a.0).collect(), no.into_iter().map(|a| a.0).collect())
    }

    /// The slicers that Excel can't have, for Tabula's own note of them.
    pub fn slicer_note(&self, wb: &Workbook) -> String {
        let here = |s: &crate::slicer::Slicer| s.kept.is_some() || crate::slicer::table_of(wb, &s.cache).is_some() || !self.sharing(&s.cache).0.is_empty();
        wb.sheets.iter().flat_map(|sh| sh.slicers.iter().filter(|s| !here(s)).map(|s| crate::slicer::to_string(wb, &sh.name, s))).collect::<Vec<_>>().join("\n")
    }

    /// Tabula's own note of its PivotTables, with a mark on those Excel has too.
    pub fn meta(&self, wb: &Workbook) -> String {
        self.made.iter().map(|((si, pi), m)| format!("{}{}", to_string(&wb.sheets[*si].name, &wb.sheets[*si].pivots[*pi]), if m.is_ok() { ";native=1" } else { "" })).collect::<Vec<_>>().join("\n")
    }

    pub fn warnings(&self, wb: &Workbook) -> Vec<String> {
        self.made
            .iter()
            .filter_map(|((si, pi), m)| Some((wb.sheets[*si].pivots.get(*pi)?, wb.sheets[*si].name.as_str(), m.as_ref().err()?)))
            .map(|(p, sheet, why)| format!("Excel will show '{}' on '{}' as ordinary cells, because {}. It's still a PivotTable in Tabula.", p.name, sheet, why))
            .chain(crate::slicer::all(wb).flat_map(|s| {
                let apart = self.sharing(&s.cache).1;
                apart.into_iter().map(|(si, pi)| format!("In Excel, '{}' won't filter '{}' on '{}', because its groups or calculations aren't the same as in the others. It still will in Tabula.", s.caption, wb.sheets[si].pivots[pi].name, wb.sheets[si].name)).collect::<Vec<_>>()
            }))
            .collect()
    }

    /// Adds the parts to a saved file, and what refers to them.
    pub fn add(&self, parts: &mut Vec<(String, Vec<u8>)>, wb: &Workbook) -> Vec<Placed> {
        let mut placed = vec![];
        if self.is_empty() {
            return placed;
        }
        let files = sheet_files(parts);
        let mut formats = Formats::new(parts);
        let mut out: Vec<(usize, String, String, Option<Arc<[u8]>>)> = vec![];
        for ((si, pi), w) in self.made.iter().filter_map(|m| Some((m.0, m.1.as_ref().ok()?))) {
            out.push((w.si, formats.fill(&w.table), formats.fill(&w.cache), None));
            let slices = w.slices.iter().filter(|s| self.sharing(&s.cache).0.contains(&(si, pi))).cloned().collect();
            placed.push(Placed { si, name: wb.sheets[si].pivots[pi].name.clone(), cache: 0, slices, kept: vec![] });
        }
        for (si, ki) in &self.kept {
            let k = &wb.sheets[*si].kept_pivots[*ki];
            let (t, c) = kept_again(k, &mut formats);
            out.push((*si, t, c, k.records.clone()));
            placed.push(Placed { si: *si, name: k.name.clone(), cache: 0, slices: vec![], kept: k.slicers.clone() });
        }
        // slicers know what they're of by a number that's in an extension
        let sliced: HashSet<String> = out.iter().zip(&placed).filter(|(_, p)| !p.slices.is_empty() || !p.kept.is_empty()).map(|(o, _)| o.2.clone()).collect();
        formats.save(parts);
        let head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        let rels = |body: String| format!("{}<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{}</Relationships>", head, body).into_bytes();
        let rel = |id: &str, kind: &str, target: String| format!("<Relationship Id=\"{}\" Type=\"{}/{}\" Target=\"{}\"/>", id, RNS, kind, target);
        let typed = |part: String, kind: &str| format!("<Override PartName=\"/{}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.{}+xml\"/>", part, kind);
        let (mut caches, mut book_rels, mut types) = (String::new(), String::new(), String::new());
        let mut done: Vec<(String, usize)> = vec![];
        for (i, (si, table, cache, records)) in out.into_iter().enumerate() {
            let Some(file) = files.get(si) else { continue };
            let n = i + 1;
            // PivotTables made from the same source share what's known of it
            let id = match done.iter().find(|d| d.0 == cache) {
                Some(d) => d.1,
                None => {
                    let id = done.len() + 1;
                    let name = format!("xl/pivotCache/pivotCacheDefinition{}.xml", id);
                    let end = cache.rfind("</").filter(|_| sliced.contains(&cache));
                    let whole = end.map_or_else(|| cache.clone(), |e| format!("{}<extLst><ext uri=\"{{725AE2AE-9491-48be-B2B4-4EB974FC3084}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:pivotCacheDefinition pivotCacheId=\"{}\"/></ext></extLst>{}", &cache[..e], id, &cache[e..]));
                    parts.push((name.clone(), format!("{}{}", head, whole).into_bytes()));
                    types.push_str(&typed(name.clone(), "pivotCacheDefinition"));
                    if let Some(r) = records {
                        let rname = format!("xl/pivotCache/pivotCacheRecords{}.xml", id);
                        parts.push((rname.clone(), r.to_vec()));
                        parts.push((format!("xl/pivotCache/_rels/pivotCacheDefinition{}.xml.rels", id), rels(rel("rId1", "pivotCacheRecords", format!("pivotCacheRecords{}.xml", id)))));
                        types.push_str(&typed(rname, "pivotCacheRecords"));
                    }
                    let _ = write!(caches, "<pivotCache cacheId=\"{0}\" r:id=\"rIdPivotCache{0}\"/>", id);
                    book_rels.push_str(&rel(&format!("rIdPivotCache{}", id), "pivotCacheDefinition", format!("pivotCache/pivotCacheDefinition{}.xml", id)));
                    done.push((cache, id));
                    id
                }
            };
            placed[i].cache = id;
            let table = cached_re(r#"cacheId="\d*""#).unwrap().replacen(&table, 1, format!("cacheId=\"{}\"", id).as_str()).to_string();
            let name = format!("xl/pivotTables/pivotTable{}.xml", n);
            parts.push((name.clone(), format!("{}{}", head, table).into_bytes()));
            parts.push((format!("xl/pivotTables/_rels/pivotTable{}.xml.rels", n), rels(rel("rId1", "pivotCacheDefinition", format!("../pivotCache/pivotCacheDefinition{}.xml", id)))));
            types.push_str(&typed(name, "pivotTable"));
            edit_sheet(parts, file, "pivotTables", "", &rel(&format!("rIdPivot{}", n), "pivotTable", format!("../pivotTables/pivotTable{}.xml", n)));
        }
        let mut edit = |n: &str, f: &dyn Fn(String) -> String| {
            if let Some(p) = parts.iter_mut().find(|p| p.0 == n) {
                p.1 = f(String::from_utf8_lossy(&p.1).to_string()).into_bytes();
            }
        };
        edit("[Content_Types].xml", &|s| s.replacen("</Types>", &format!("{}</Types>", types), 1));
        edit("xl/_rels/workbook.xml.rels", &|s| s.replacen("</Relationships>", &format!("{}</Relationships>", book_rels), 1));
        edit("xl/workbook.xml", &|s| {
            let at = s.find("<extLst").or_else(|| s.find("</workbook>")).unwrap_or(s.len());
            let s = format!("{}<pivotCaches>{}</pivotCaches>{}", &s[..at], caches, &s[at..]);
            if s.contains("xmlns:r=") { s } else { s.replacen("<workbook ", &format!("<workbook xmlns:r=\"{}\" ", RNS), 1) }
        });
        placed
    }
}

/// The number formats of the file being saved, with any that have to be added.
struct Formats {
    known: Vec<(u32, String)>,
    added: Vec<(u32, String)>,
}

impl Formats {
    fn new(parts: &[(String, Vec<u8>)]) -> Formats {
        let s = parts.iter().find(|p| p.0 == "xl/styles.xml").map(|p| String::from_utf8_lossy(&p.1).to_string()).unwrap_or_default();
        Formats { known: custom_formats(&s), added: vec![] }
    }
    fn id(&mut self, f: &str) -> u32 {
        if f.is_empty() || f.eq_ignore_ascii_case("general") {
            return 0;
        }
        // (the others that are built in depend on the computer's region)
        if let Some(i) = (1..=49).find(|i| !matches!(i, 5..=8 | 22 | 37..=44) && builtin(*i).as_deref() == Some(f)) {
            return i;
        }
        if let Some(k) = self.known.iter().chain(&self.added).find(|k| k.1 == f) {
            return k.0;
        }
        let id = self.known.iter().chain(&self.added).map(|k| k.0 + 1).max().unwrap_or(0).max(164);
        self.added.push((id, f.to_string()));
        id
    }
    /// Puts the numbers in where `format_slot` left places for them.
    fn fill(&mut self, s: &str) -> String {
        let mut o = String::new();
        let mut rest = s;
        while let Some((a, b)) = rest.split_once('\u{1}') {
            let (f, after) = b.split_once('\u{2}').unwrap_or((b, ""));
            let _ = write!(o, "{}{}", a, self.id(f));
            rest = after;
        }
        o + rest
    }
    fn save(&self, parts: &mut [(String, Vec<u8>)]) {
        let Some(p) = parts.iter_mut().find(|p| p.0 == "xl/styles.xml").filter(|_| !self.added.is_empty()) else { return };
        let s = String::from_utf8_lossy(&p.1).to_string();
        let new: String = self.added.iter().map(|(id, f)| format!("<numFmt numFmtId=\"{}\" formatCode=\"{}\"/>", id, esc(f))).collect();
        let count = self.known.len() + self.added.len();
        p.1 = if s.contains("</numFmts>") {
            let s = cached_re(r#"<numFmts count="\d+""#).unwrap().replace(&s, format!("<numFmts count=\"{}\"", count).as_str()).to_string();
            s.replacen("</numFmts>", &format!("{}</numFmts>", new), 1)
        } else {
            let at = s.find("<styleSheet").and_then(|i| s[i..].find('>').map(|j| i + j + 1)).unwrap_or(s.len());
            format!("{}<numFmts count=\"{}\">{}</numFmts>{}", &s[..at], count, new, &s[at..])
        }
        .into_bytes();
    }
}

fn custom_formats(styles: &str) -> Vec<(u32, String)> {
    let Some(doc) = styles.find("<numFmts").and_then(|a| styles[a..].find("</numFmts>").map(|b| &styles[a..a + b + 10])).and_then(|x| parse_xml(x.as_bytes())) else { return vec![] };
    doc.kid("numFmts").map(|n| n.all("numFmt").filter_map(|f| Some((f.num("numFmtId")?, f.get("formatCode")?.to_string()))).collect()).unwrap_or_default()
}

/// A column's values as the cache lists them.
///
/// `order` puts the ones it has first, in the places it gives them by their `value_key`.
fn shared_items(src: &SourceData, col: u32, listed: bool, order: &HashMap<String, usize>, made: &[String]) -> (String, HashMap<String, usize>, Vec<String>) {
    let vals: Vec<&Value> = src.records.iter().map(|r| &r[col as usize].0).collect();
    let nums: Vec<f64> = vals.iter().filter_map(|v| if let Value::Number(n) = v { Some(*n) } else { None }).collect();
    let (min, max) = nums.iter().fold((f64::INFINITY, f64::NEG_INFINITY), |(a, b), n| (a.min(*n), b.max(*n)));
    // times on their own have no date to give
    let dates = src.is_date(col) && min >= 61.0 && max < 2958465.0;
    let blank = |v: &Value| v.is_empty() || matches!(v, Value::Text(t) if t.is_empty());
    let blanks = vals.iter().any(|v| blank(v));
    let text = !made.is_empty() || vals.iter().any(|v| !blank(v) && !matches!(v, Value::Number(_)));
    let mut a = String::new();
    let on = |a: &mut String, n: &str, v: u8| {
        let _ = write!(a, " {}=\"{}\"", n, v);
    };
    if !text && !blanks {
        on(&mut a, "containsSemiMixedTypes", 0);
    }
    if dates && !text || nums.is_empty() && !text {
        on(&mut a, "containsNonDate", 0);
    }
    if dates {
        on(&mut a, "containsDate", 1);
    }
    if !text {
        on(&mut a, "containsString", 0);
    }
    if blanks {
        on(&mut a, "containsBlank", 1);
    }
    if text && !nums.is_empty() {
        on(&mut a, "containsMixedTypes", 1);
    }
    if !nums.is_empty() && !dates {
        on(&mut a, "containsNumber", 1);
        if nums.iter().all(|n| n.fract() == 0.0) {
            on(&mut a, "containsInteger", 1);
        }
        let _ = write!(a, " minValue=\"{}\" maxValue=\"{}\"", min, max);
    } else if dates {
        let _ = write!(a, " minDate=\"{}\" maxDate=\"{}\"", iso(min.floor()), iso(max.floor() + 1.0));
    }
    if vals.iter().any(|v| matches!(v, Value::Text(t) if t.chars().count() > 255)) {
        on(&mut a, "longText", 1);
    }
    let mut at = HashMap::new();
    if !listed {
        // plain text needs saying nothing about
        return (if text { "<sharedItems/>".into() } else { format!("<sharedItems{}/>", a) }, at, vec![]);
    }
    let mut all: Vec<String> = vec![];
    let mut vals = vals;
    if !order.is_empty() {
        vals.sort_by_key(|v| order.get(&value_key(v, src.is_date(col))).copied().unwrap_or(usize::MAX));
    }
    for v in vals {
        let n = at.len();
        let mut new = false;
        at.entry(value_key(v, src.is_date(col))).or_insert_with(|| {
            new = true;
            n
        });
        if !new {
            continue;
        }
        let mut items = String::new();
        let _ = match v {
            _ if blank(v) => write!(items, "<m/>"),
            Value::Number(n) if dates => write!(items, "<d v=\"{}\"/>", iso(*n)),
            Value::Number(n) => write!(items, "<n v=\"{}\"/>", n),
            Value::Bool(b) => write!(items, "<b v=\"{}\"/>", *b as u8),
            Value::Error(e) => write!(items, "<e v=\"{}\"/>", e.as_str()),
            Value::Text(t) => write!(items, "<s v=\"{}\"/>", name_attr(t)),
            Value::Empty => Ok(()),
        };
        all.push(items);
    }
    let more: String = made.iter().map(|n| format!("<s v=\"{}\" f=\"1\"/>", name_attr(n))).collect();
    (format!("<sharedItems{} count=\"{}\">{}{}</sharedItems>", a, at.len() + made.len(), all.concat(), more), at, all)
}

/// The `<filters>` of a report's fields.
fn filters_xml(p: &Pivot, q: &Pivot, field_at: &dyn Fn(&PField) -> usize) -> String {
    let test = |op: &Op| TESTS.iter().find(|t| t.0 == *op).unwrap_or(&TESTS[0]);
    let custom = |op: &Op, a: String, b: String| -> String {
        let one = |o: &str, v: &str| if o == "equal" { format!("<customFilter val=\"{}\"/>", name_attr(v)) } else { format!("<customFilter operator=\"{}\" val=\"{}\"/>", o, name_attr(v)) };
        match op {
            Op::Between => format!("<customFilters and=\"1\">{}{}</customFilters>", one("greaterThanOrEqual", &a), one("lessThanOrEqual", &b)),
            Op::NotBetween => format!("<customFilters>{}{}</customFilters>", one("lessThan", &a), one("greaterThan", &b)),
            _ => format!("<customFilters>{}</customFilters>", one(test(op).3, &a)),
        }
    };
    let mut all: Vec<String> = vec![];
    for s in q.slices.iter().filter(|s| s.dates) {
        let Some(LabelFilter::Date { a, b, .. }) = &s.field.label else { continue };
        // (Excel wants to be told that it goes by whole days)
        all.push(format!("<filter fld=\"{}\" type=\"dateBetween\" evalOrder=\"-1\" id=\"{}\" name=\"{}\"><autoFilter ref=\"A1\"><filterColumn colId=\"0\">{}</filterColumn></autoFilter><extLst><ext uri=\"{{0605FD5F-26C8-4aeb-8148-2DB25E43C511}}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:pivotFilter useWholeDay=\"1\"/></ext></extLst></filter>", s.field.col, all.len() + 1, name_attr(&s.field.name), custom(&Op::Between, a.to_string(), b.to_string())));
    }
    for f in q.rows.iter().chain(&q.cols) {
        let mut add = |kind: String, more: String, inner: String| {
            all.push(format!("<filter fld=\"{}\" type=\"{}\" evalOrder=\"-1\" id=\"{}\"{}><autoFilter ref=\"A1\"><filterColumn colId=\"0\">{}</filterColumn></autoFilter></filter>", field_at(f), kind, all.len() + 1, more, inner));
        };
        match &f.label {
            Some(LabelFilter::Text { op, a, b }) => {
                let like = match op {
                    Op::Begins | Op::NotBegins => format!("{}*", a),
                    Op::Ends | Op::NotEnds => format!("*{}", a),
                    Op::Contains | Op::NotContains => format!("*{}*", a),
                    _ => a.clone(),
                };
                let second = if op.two() { format!(" stringValue2=\"{}\"", name_attr(b)) } else { String::new() };
                add(format!("caption{}", test(op).1), format!(" stringValue1=\"{}\"{}", name_attr(a), second), custom(op, like, b.clone()));
            }
            Some(LabelFilter::Date { op, a, b }) => add(format!("date{}", test(op).2), String::new(), custom(op, a.to_string(), b.to_string())),
            Some(LabelFilter::Period(n)) => add(n.clone(), String::new(), format!("<dynamicFilter type=\"{}\"/>", esc(n))),
            None => {}
        }
        let Some((v, vi)) = f.value.as_ref().and_then(|v| p.values.iter().position(|x| x.name == v.by).map(|i| (v, i))) else { continue };
        let by = format!(" iMeasureFld=\"{}\"", vi);
        match &v.test {
            ValueTest::Compare { op, a, b } => add(format!("value{}", test(op).1), by, custom(op, a.to_string(), b.to_string())),
            ValueTest::Top { bottom, n, unit } => {
                let kind = ["count", "percent", "sum"][*unit as usize];
                let how = format!("{}{}", if *bottom { " top=\"0\"" } else { "" }, if *unit == TopUnit::Percent { " percent=\"1\"" } else { "" });
                add(kind.into(), by, format!("<top10{} val=\"{1}\" filterVal=\"{1}\"/>", how, n));
            }
        }
    }
    if all.is_empty() { String::new() } else { format!("<filters count=\"{}\">{}</filters>", all.len(), all.concat()) }
}

/// Works out how Excel would describe a PivotTable, or why it can't.
fn define(wb: &Workbook, si: usize, p: &Pivot, now: f64) -> Result<Written, &'static str> {
    let out = p.out.ok_or("it hasn't been filled in yet")?;
    let source = Some(&p.named).filter(|n| !n.is_empty()).and_then(|n| named_cells(wb, si, n)).unwrap_or_else(|| p.source.clone());
    let src = read_source(wb, &source).map_err(|_| "its source data can't be read")?;
    let n = src.headers.len() as u32;
    if p.rows.iter().chain(&p.cols).chain(&p.filters).any(|f| f.col >= n && p.hand(f.col).is_none()) || p.hands.iter().any(|h| p.root(h.base) >= n) || p.items.iter().any(|i| i.col >= n) || p.values.iter().any(|v| v.col >= n && !(CALC..CALC + p.calcs.len() as u32).contains(&v.col)) {
        return Err("its source has fewer columns than it had");
    }
    if p.items_clash().is_some() {
        return Err("Excel can't have calculated items in a report like it");
    }
    let mut formulas = vec![];
    for (k, c) in p.calcs.iter().enumerate() {
        let f = pivot_calc::compile(&c.formula, &src.headers, &p.calcs, Some(k)).map_err(|_| "one of its calculated fields has a formula that can't be worked out")?;
        formulas.push(super::xlsx_tables::add_prefixes(&f.text));
    }
    // Excel has its own ways of grouping dates
    let mut q = p.clone();
    let mut spans: HashMap<u32, Span> = HashMap::new();
    // fields that only slicers filter
    let mut off: Vec<PField> = vec![];
    for s in p.slices.iter().filter(|s| !s.dates && p.reported(&s.field).is_none()) {
        if !off.iter().any(|f| f.col == s.field.col && f.group == s.field.group) {
            off.push(PField { sort: ItemSort::Asc, ..s.field.clone() });
        }
    }
    if off.iter().any(|f| f.col >= n && p.hand(f.col).is_none()) || p.slices.iter().any(|s| s.dates && s.field.col >= n) {
        return Err("its source has fewer columns than it had");
    }
    adopt(wb, si, p, &src, &mut off);
    for (k, list) in [&mut q.rows, &mut q.cols, &mut q.filters, &mut off].into_iter().enumerate() {
        let mut new: Vec<PField> = vec![];
        let had = list.len();
        for (i, mut f) in std::mem::take(list).into_iter().enumerate() {
            if !src.is_date(f.col) {
                f.group = DateGroup::None;
            }
            if let Some(b) = f.bands.filter(|_| f.group == DateGroup::None) {
                match Span::new(&src, f.col, &b) {
                    Some(s) if s.n > MOST_RANGES => return Err("it groups numbers into more ranges than Excel can have"),
                    Some(s) => {
                        let nums = src.records.iter().map(|r| r[f.col as usize].0.as_number_opt());
                        if nums.clone().any(|n| n.is_none()) && nums.flatten().any(|n| n < s.start) {
                            return Err("the numbers it groups have both blanks and some below the first range");
                        }
                        spans.insert(f.col, s);
                    }
                    None => f.bands = None,
                }
            }
            match f.group {
                DateGroup::Days => {
                    if f.label.is_some() {
                        return Err("it filters the labels of dates grouped by day, which Excel does differently");
                    }
                    if src.records.iter().any(|r| matches!(r[f.col as usize].0, Value::Number(n) if n.fract() != 0.0)) {
                        return Err("it groups times of day into days, which Excel does differently");
                    }
                    let days = labels_by_value(p, &src, &f);
                    f.group = DateGroup::None;
                    let plain = labels_by_value(p, &src, &f);
                    let swap = |l: &String| days.iter().find(|d| d.1 == l).and_then(|d| plain.get(d.0)).cloned().unwrap_or_else(|| l.clone());
                    f.hidden = f.hidden.iter().map(swap).collect();
                    f.order = f.order.iter().map(swap).collect();
                    f.collapsed = f.collapsed.iter().map(swap).collect();
                    f.names = f.names.iter().map(|(a, b)| (swap(a), b.clone())).collect();
                    for v in q.values.iter_mut().filter(|v| v.base == f.name) {
                        if let BaseItem::Item(i) = &mut v.base_item {
                            *i = swap(i);
                        }
                    }
                }
                DateGroup::YearMonths => {
                    if f.filtered() || !matches!(f.sort, ItemSort::Asc | ItemSort::Desc) {
                        return Err("it filters or sorts by 'Years and Months', which are two separate fields in Excel");
                    }
                    if !f.collapsed.is_empty() && k < 2 && i + 1 < had {
                        return Err("it collapses groups of 'Years and Months', which are two separate fields in Excel");
                    }
                    if p.values.iter().any(|v| v.show_as.by_field() && v.base == f.name) {
                        return Err("it compares values by 'Years and Months', which are two separate fields in Excel");
                    }
                    // the values keep their place among the fields
                    if (k == 0) == q.data_rows && k < 2 {
                        q.data_at = q.data_at.map(|a| if a > i { a + 1 } else { a });
                    }
                    f.collapsed.clear();
                    f.names.clear();
                    new.push(PField { group: DateGroup::Years, name: "Years".into(), ..f.clone() });
                    f.group = DateGroup::Months;
                }
                _ => {}
            }
            new.push(f);
        }
        *list = new;
    }
    let used: Vec<&PField> = q.rows.iter().chain(&q.cols).chain(&q.filters).chain(&off).collect();
    // the fields: the source's columns, then groups beyond the first of each date
    let mut groups: Vec<(u32, Vec<DateGroup>)> = vec![];
    for c in 0..n {
        let runs = used.iter().any(|f| f.col == c && f.group == DateGroup::Runs);
        let mut g: Vec<DateGroup> = GROUPS.iter().map(|g| g.1).filter(|g| used.iter().any(|f| f.col == c && f.group == *g)).collect();
        if runs {
            if !g.is_empty() {
                return Err("it groups the same dates by a number of days and in other ways");
            }
            g.push(DateGroup::Runs);
        }
        if !g.is_empty() {
            if used.iter().any(|f| f.col == c && f.group == DateGroup::None) {
                return Err("it uses the same dates both grouped and not");
            }
            let first = used.iter().find(|f| f.col == c && f.group != DateGroup::None).and_then(|f| f.bands);
            if used.iter().any(|f| f.col == c && f.bands != first) {
                return Err("it groups the same dates from or to different ones");
            }
            let span = src.records.iter().filter_map(|r| r[c as usize].0.as_number_opt());
            if span.clone().any(|n| !(61.0..2958465.0).contains(&n)) {
                return Err("some of the dates it groups are beyond the years Excel can group");
            }
            groups.push((c, g));
        }
        if (p.hands.iter().any(|h| h.base == c) || p.items.iter().any(|i| i.col == c)) && (spans.contains_key(&c) || groups.iter().any(|g| g.0 == c)) {
            return Err("it groups the same column both by hand and by date or range");
        }
    }
    let mut names: Vec<String> = src.headers.clone();
    let mut extra: Vec<(u32, DateGroup)> = vec![];
    for (c, g) in &groups {
        for g in &g[1..] {
            extra.push((*c, *g));
            let base = GROUPS.iter().find(|x| x.1 == *g).map(|x| x.2).unwrap_or("Dates");
            let mut name = base.to_string();
            let mut k = 2;
            while names.iter().any(|x| x.eq_ignore_ascii_case(&name)) {
                name = format!("{}{}", base, k);
                k += 1;
            }
            names.push(name);
        }
    }
    let first_hand = names.len();
    names.extend(p.hands.iter().map(|h| h.name.clone()));
    let first_calc = names.len();
    names.extend(p.calcs.iter().map(|c| c.name.clone()));
    let field_at = |f: &PField| -> usize {
        if f.col >= HAND {
            return first_hand + (f.col - HAND) as usize;
        }
        match extra.iter().position(|e| *e == (f.col, f.group)) {
            Some(k) => n as usize + k,
            None => f.col as usize,
        }
    };
    // ---- the cache ----
    let mut cache_fields = String::new();
    let mut places: HashMap<u32, HashMap<String, usize>> = HashMap::new();
    // by column, the items of the groups made by hand, and which each of its own is in
    let mut hand_items: Vec<(Vec<String>, String)> = vec![Default::default(); p.hands.len()];
    let mut dates_of: HashMap<u32, (Dates, bool)> = HashMap::new();
    let mut group_xml: Vec<(u32, DateGroup, String)> = vec![];
    for (c, g) in &groups {
        let bands = used.iter().find(|f| f.col == *c).and_then(|f| f.bands);
        let days: Vec<f64> = src.records.iter().filter_map(|r| r[*c as usize].0.as_number_opt()).collect();
        let d = Dates::new(&src, *c, bands.as_ref()).ok_or("it has no dates to group")?;
        let blanks = days.len() < src.records.len();
        if blanks && days.iter().any(|n| *n < d.start) {
            return Err("the dates it groups have both blanks and some before the first");
        }
        if d.stop <= d.start || !(61.0..2958465.0).contains(&d.start) || !(61.0..2958466.0).contains(&d.stop) {
            return Err("it groups dates between ones that Excel can't");
        }
        if g[0] == DateGroup::Runs && d.runs() > MOST_RANGES {
            return Err("it groups dates into more runs than Excel can have");
        }
        dates_of.insert(*c, (d, blanks));
        let auto = bands.map(|b| format!("{}{}", if b.start.is_some() { " autoStart=\"0\"" } else { "" }, if b.end.is_some() { " autoEnd=\"0\"" } else { "" })).unwrap_or_default();
        for g in g {
            let mut items: Vec<String> = vec![if blanks { "(blank)".into() } else { d.below() }];
            items.extend(date_items(*g, &d));
            items.push(d.above());
            let by = GROUPS.iter().find(|x| x.1 == *g).map(|x| x.0).unwrap_or("days");
            let every = if *g == DateGroup::Runs { format!(" groupInterval=\"{}\"", d.by) } else { String::new() };
            let list: String = items.iter().map(|i| format!("<s v=\"{}\"/>", esc(i))).collect();
            group_xml.push((*c, *g, format!("<rangePr{} groupBy=\"{}\" startDate=\"{}\" endDate=\"{}\"{}/><groupItems count=\"{}\">{}</groupItems>", auto, by, iso(d.start), iso(d.end), every, items.len(), list)));
        }
    }
    let group_of = |c: u32, g: DateGroup| group_xml.iter().find(|x| x.0 == c && x.1 == g).map(|x| x.2.as_str()).unwrap_or("");
    let own_format = |c: u32| src.fmts.get(c as usize).filter(|f| !f.is_empty()).cloned().unwrap_or_else(|| "General".into());
    for (i, h) in names.iter().enumerate() {
        if i < n as usize {
            let c = i as u32;
            let hand = p.hands.iter().position(|h| h.base == c);
            // Excel counts a base item by its place in the report, but LibreOffice by its place
            // in this list: the two are kept the same
            let compared = used.iter().find(|f| f.col == c && f.group == DateGroup::None && f.bands.is_none() && q.values.iter().any(|v| v.show_as.by_item() && v.base == f.name));
            let order: HashMap<String, usize> = compared.map_or_else(HashMap::new, |f| {
                let at: HashMap<String, usize> = field_items(p, &src, f).into_iter().enumerate().map(|(i, l)| (l, i)).collect();
                labels_by_value(p, &src, f).into_iter().filter_map(|(k, l)| Some((k, *at.get(&l)?))).collect()
            });
            let made: Vec<String> = p.items.iter().filter(|i| i.col == c).map(|i| i.name.clone()).collect();
            let (shared, mut at, each) = shared_items(&src, c, hand.is_some() || !made.is_empty() || used.iter().any(|f| f.col == c), &order, &made);
            for k in (0..p.hands.len()).filter(|k| p.root(HAND + *k as u32) == c) {
                let own = Labels::new(p, &src, &PField { col: c, ..Default::default() });
                let field = used.iter().find(|f| f.col == HAND + k as u32).map_or_else(|| PField { col: HAND + k as u32, ..Default::default() }, |f| (*f).clone());
                let grouped = Labels::new(p, &src, &field);
                let labels = field_items(p, &src, &field);
                let mut listed = vec![String::new(); labels.len()];
                let places_in: HashMap<&str, usize> = labels.iter().enumerate().map(|(i, l)| (l.as_str(), i)).collect();
                let mut firsts: Vec<Option<&Vec<(Value, String)>>> = vec![None; each.len()];
                for r in &src.records {
                    firsts[at[&value_key(&r[c as usize].0, own.is_date)]].get_or_insert(r);
                }
                let mut map = String::new();
                for (x, r) in firsts.iter().enumerate() {
                    let Some(r) = r else { continue };
                    let l = grouped.label(r);
                    let g = places_in[l.as_str()];
                    if listed[g].is_empty() {
                        listed[g] = if l == own.label(r) { each[x].clone() } else { format!("<s v=\"{}\"/>", name_attr(&l)) };
                    }
                    let _ = write!(map, "<x v=\"{}\"/>", g);
                }
                for n in &made {
                    let l = grouped.group_of(n);
                    let g = places_in[l.as_str()];
                    if listed[g].is_empty() {
                        listed[g] = format!("<s v=\"{}\"/>", name_attr(&l));
                    }
                    let _ = write!(map, "<x v=\"{}\"/>", g);
                }
                let xml = format!("<discretePr count=\"{}\">{}</discretePr><groupItems count=\"{}\">{}</groupItems>", each.len() + made.len(), map, labels.len(), listed.concat());
                hand_items[k] = (labels, xml);
            }
            for n in made {
                at.insert(format!("f{}", n), at.len());
            }
            places.insert(c, at);
            let fmt = if src.is_date(c) { format_slot(&own_format(c)) } else { "0".into() };
            let _ = write!(cache_fields, "<cacheField name=\"{}\" numFmtId=\"{}\">{}", name_attr(h), fmt, shared);
            if let Some((_, g)) = groups.iter().find(|g| g.0 == c) {
                let par = extra.iter().rposition(|e| e.0 == c).map(|k| format!(" par=\"{}\"", n as usize + k)).unwrap_or_default();
                let _ = write!(cache_fields, "<fieldGroup{} base=\"{}\">{}</fieldGroup>", par, c, group_of(c, g[0]));
            } else if let Some(k) = hand {
                let _ = write!(cache_fields, "<fieldGroup par=\"{}\"/>", first_hand + k);
            } else if let Some(s) = spans.get(&c) {
                let auto = used.iter().find(|f| f.col == c).and_then(|f| f.bands).map(|b| format!("{}{}", if b.start.is_some() { " autoStart=\"0\"" } else { "" }, if b.end.is_some() { " autoEnd=\"0\"" } else { "" })).unwrap_or_default();
                let blanks = src.records.iter().any(|r| r[c as usize].0.as_number_opt().is_none());
                let list: String = (0..=s.n + 1).map(|i| format!("<s v=\"{}\"/>", if i == 0 && blanks { "(blank)".into() } else { esc(&s.label(i)) })).collect();
                let _ = write!(cache_fields, "<fieldGroup base=\"{}\"><rangePr{} startNum=\"{}\" endNum=\"{}\" groupInterval=\"{}\"/><groupItems count=\"{}\">{}</groupItems></fieldGroup>", c, auto, s.start, s.end, s.by, s.n + 2, list);
            }
            cache_fields.push_str("</cacheField>");
        } else if i >= first_calc {
            let _ = write!(cache_fields, "<cacheField name=\"{}\" numFmtId=\"0\" formula=\"{}\" databaseField=\"0\"/>", name_attr(h), name_attr(&formulas[i - first_calc]));
        } else if i >= first_hand {
            let k = i - first_hand;
            let _ = write!(cache_fields, "<cacheField name=\"{}\" numFmtId=\"0\" databaseField=\"0\"><fieldGroup{} base=\"{}\">{}</fieldGroup></cacheField>", name_attr(h), p.hands.iter().position(|h| h.base == HAND + k as u32).map(|j| format!(" par=\"{}\"", first_hand + j)).unwrap_or_default(), p.root(HAND + k as u32), hand_items[k].1);
        } else {
            let (c, g) = extra[i - n as usize];
            let _ = write!(cache_fields, "<cacheField name=\"{}\" numFmtId=\"0\" databaseField=\"0\"><fieldGroup base=\"{}\">{}</fieldGroup></cacheField>", esc(h), c, group_of(c, g));
        }
    }
    let mut made_items = String::new();
    for i in &p.items {
        let field = used.iter().find(|f| f.col == i.col).map_or_else(|| PField { col: i.col, ..Default::default() }, |f| (*f).clone());
        let head = &src.headers[i.col as usize];
        let f = pivot_calc::read_item(&i.formula, &[&field.name, head], &field_items(p, &src, &field), &i.name).map_err(|_| "one of its calculated items has a formula that can't be worked out")?;
        let _ = write!(
            made_items,
            "<calculatedItem formula=\"{}\"><pivotArea cacheIndex=\"1\" outline=\"0\" fieldPosition=\"0\"><references count=\"1\"><reference field=\"{}\" count=\"1\"><x v=\"{}\"/></reference></references></pivotArea></calculatedItem>",
            name_attr(&super::xlsx_tables::add_prefixes(&f.text(head))),
            i.col,
            places[&i.col][&format!("f{}", i.name)]
        );
    }
    if !made_items.is_empty() {
        made_items = format!("<calculatedItems count=\"{}\">{}</calculatedItems>", p.items.len(), made_items);
    }
    let table = wb.sheets.iter().find(|s| s.name == source.sheet).and_then(|s| s.tables.iter().find(|t| t.header && t.without_totals() == source.range && (p.named.is_empty() || t.name.eq_ignore_ascii_case(&p.named)))).map(|t| t.name.clone());
    let named = table.or_else(|| Some(p.named.clone()).filter(|n| !n.is_empty()));
    let from = match named {
        Some(t) => format!("name=\"{}\"", esc(&t)),
        None => format!("ref=\"{}\" sheet=\"{}\"", source.range.to_a1(), esc(&source.sheet)),
    };
    // a protected sheet's reports can't be refreshed
    let refresh = if wb.sheets[si].protection.is_some() { "" } else { " refreshOnLoad=\"1\"" };
    let cache = format!(
        "<pivotCacheDefinition xmlns=\"{}\" xmlns:r=\"{}\" saveData=\"0\"{} refreshedBy=\"{}\" refreshedDate=\"{}\" createdVersion=\"8\" refreshedVersion=\"8\" minRefreshableVersion=\"3\" recordCount=\"{}\"><cacheSource type=\"worksheet\"><worksheetSource {}/></cacheSource><cacheFields count=\"{}\">{}</cacheFields>{}</pivotCacheDefinition>",
        NS,
        RNS,
        refresh,
        OWNER,
        now,
        src.records.len(),
        from,
        names.len(),
        cache_fields,
        made_items
    );
    // ---- the report ----
    let items_of = |f: &PField| -> Vec<Item> {
        let mut v: Vec<Item> = vec![];
        let there = field_items(p, &src, f);
        if f.col >= HAND {
            let labels = &hand_items[(f.col - HAND) as usize].0;
            return there.into_iter().filter_map(|label| Some(Item { x: labels.iter().position(|l| *l == label)?, hidden: f.hidden.contains(&label), label, spare: false })).collect();
        }
        if f.group != DateGroup::None || f.bands.is_some() {
            let labels = if let Some(s) = spans.get(&f.col).filter(|_| f.bands.is_some()) {
                (0..=s.n + 1).map(|i| if i == 0 && there.iter().any(|t| t == "(blank)") { "(blank)".into() } else { s.label(i) }).collect()
            } else {
                let (d, blanks) = &dates_of[&f.col];
                let mut labels: Vec<String> = vec![if *blanks { "(blank)".into() } else { d.below() }];
                labels.extend(date_items(f.group, d));
                labels.push(d.above());
                labels
            };
            let there: HashSet<&String> = there.iter().collect();
            v.extend(labels.into_iter().enumerate().map(|(x, label)| Item { x, hidden: f.hidden.contains(&label), spare: !there.contains(&label), label }));
            match f.sort {
                ItemSort::Desc => v.reverse(),
                ItemSort::Manual => v.sort_by_key(|i| f.order.iter().position(|o| *o == i.label).unwrap_or(usize::MAX)),
                _ => {}
            }
            return v;
        }
        let labels = labels_by_value(p, &src, f);
        let mut by_label: HashMap<&str, Vec<usize>> = HashMap::new();
        for (key, x) in &places[&f.col] {
            let l = labels.get(key).map_or_else(|| key.strip_prefix('f').unwrap_or(""), |l| l.as_str());
            by_label.entry(l).or_default().push(*x);
        }
        for l in there {
            let mut xs = by_label.remove(l.as_str()).unwrap_or_default();
            xs.sort();
            v.extend(xs.into_iter().map(|x| Item { x, label: l.clone(), hidden: f.hidden.contains(&l), spare: false }));
        }
        v
    };
    let lists: Vec<(usize, &PField, &str, Vec<Item>)> = [(&q.rows, "axisRow"), (&q.cols, "axisCol"), (&q.filters, "axisPage"), (&off, "")].into_iter().flat_map(|(l, axis)| l.iter().map(move |f| (f, axis))).map(|(f, axis)| (field_at(f), f, axis, items_of(f))).collect();
    let form = |l: PLayout| match l {
        PLayout::Compact => "",
        PLayout::Outline => " compact=\"0\"",
        PLayout::Tabular => " compact=\"0\" outline=\"0\"",
    };
    let forms = form(p.layout);
    let subs = if !p.subtotals { " defaultSubtotal=\"0\"" } else if p.below { " subtotalTop=\"0\"" } else { "" };
    let mut fields = String::new();
    for i in 0..names.len() {
        let data = if p.values.iter().any(|v| if v.col >= CALC { first_calc + (v.col - CALC) as usize } else { v.col as usize } == i) { " dataField=\"1\"" } else { "" };
        if i >= first_calc {
            let _ = write!(fields, "<pivotField{} dragToRow=\"0\" dragToCol=\"0\" dragToPage=\"0\"{} showAll=\"0\" defaultSubtotal=\"0\"/>", data, forms);
            continue;
        }
        let Some((_, f, axis, items)) = lists.iter().find(|l| l.0 == i) else {
            // both sides of a grouping list their items even when they aren't in the report
            let list = if i >= first_hand { Some(hand_items[i - first_hand].0.len()) } else { Some(i as u32).filter(|c| p.hands.iter().any(|h| h.base == *c) || p.items.iter().any(|x| x.col == *c)).map(|c| places[&c].len()) };
            if let Some(n) = list {
                let made = if i < first_hand { p.items.iter().filter(|x| x.col as usize == i).count() } else { 0 };
                let items: String = (0..n).map(|x| format!("<item{} x=\"{}\"/>", if x + made >= n { " f=\"1\"" } else { "" }, x)).collect();
                let _ = write!(fields, "<pivotField{}{} showAll=\"0\"{}><items count=\"{}\">{}{}</items></pivotField>", data, forms, subs, n + p.subtotals as usize, items, if p.subtotals { "<item t=\"default\"/>" } else { "" });
                continue;
            }
            let _ = write!(fields, "<pivotField{}{} showAll=\"0\"{}/>", data, forms, subs);
            continue;
        };
        let mut a = if axis.is_empty() { String::new() } else { format!(" axis=\"{}\"", axis) };
        if f.name != names[i] && !names.iter().any(|h| h.eq_ignore_ascii_case(&f.name)) {
            let _ = write!(a, " name=\"{}\"", name_attr(&f.name));
        }
        let fmt = own_format(f.col);
        if f.group == DateGroup::None && f.bands.is_none() && !fmt.eq_ignore_ascii_case("general") {
            let _ = write!(a, " numFmtId=\"{}\"", format_slot(&fmt));
        }
        a.push_str(data);
        a.push_str(form(f.form.unwrap_or(p.layout)));
        if f.gap {
            a.push_str(" insertBlankRow=\"1\"");
        }
        let one = *axis == "axisPage" && !f.hidden.is_empty() && items.iter().filter(|i| !i.hidden && !i.spare).count() == 1;
        if *axis == "axisPage" && !f.hidden.is_empty() && !one {
            a.push_str(" multipleItemSelectionAllowed=\"1\"");
        }
        if !f.all || !axis.starts_with("axis") || *axis == "axisPage" {
            a.push_str(" showAll=\"0\"");
        }
        if *axis != "axisPage" && f.value.as_ref().is_some_and(|v| p.values.iter().any(|x| x.name == v.by)) {
            a.push_str(" measureFilter=\"1\"");
        }
        let by_value = matches!(f.sort, ItemSort::ValueAsc | ItemSort::ValueDesc) && !p.values.is_empty();
        match f.sort {
            ItemSort::Manual => {}
            _ if axis.is_empty() => {}
            ItemSort::Desc | ItemSort::ValueDesc => a.push_str(" sortType=\"descending\""),
            _ => a.push_str(" sortType=\"ascending\""),
        }
        // chosen subtotals of the innermost field would come at the end of the report in Excel,
        // and there are none here
        let last = q.rows.last().is_some_and(|x| std::ptr::eq(x, *f)) || q.cols.last().is_some_and(|x| std::ptr::eq(x, *f));
        let chosen: Vec<Option<&(Agg, &str, &str)>> = match &f.subs {
            Subtotals::By(l) if !last => SUBS.iter().filter(|s| l.contains(&s.0)).map(Some).collect(),
            Subtotals::None => vec![],
            Subtotals::Report if !p.subtotals => vec![],
            _ => vec![None],
        };
        if chosen.is_empty() {
            a.push_str(" defaultSubtotal=\"0\"");
        }
        for c in chosen.iter().flatten() {
            let _ = write!(a, " {}=\"1\"", c.1);
        }
        if !f.top.unwrap_or(!p.below) {
            a.push_str(" subtotalTop=\"0\"");
        }
        let mut list: String = items
            .iter()
            .map(|i| format!("<item{}{}{}{} x=\"{}\"/>", f.names.get(&i.label).map(|n| format!(" n=\"{}\"", name_attr(n))).unwrap_or_default(), if p.items.iter().any(|x| x.col == f.col && x.name == i.label) { " f=\"1\"" } else { "" }, if i.hidden && !one { " h=\"1\"" } else { "" }, if *axis != "axisPage" && f.collapsed.contains(&i.label) { " sd=\"0\"" } else { "" }, i.x))
            .collect();
        for c in &chosen {
            let _ = write!(list, "<item t=\"{}\"/>", c.map_or("default", |c| c.2));
        }
        let _ = write!(fields, "<pivotField{}><items count=\"{}\">{}</items>", a, items.len() + chosen.len(), list);
        if by_value {
            let _ = write!(fields, "<autoSortScope><pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><references count=\"1\"><reference field=\"4294967294\" count=\"1\" selected=\"0\"><x v=\"{}\"/></reference></references></pivotArea></autoSortScope>", p.values.iter().position(|v| v.name == f.sort_by).unwrap_or(0));
        }
        fields.push_str("</pivotField>");
    }
    let place = |axis: &str, k: usize, label: &str| lists.iter().filter(|l| l.2 == axis).nth(k).and_then(|l| l.3.iter().position(|i| i.label == label)).unwrap_or(0);
    let x = |v: usize| if v == 0 { "<x/>".to_string() } else { format!("<x v=\"{}\"/>", v) };
    let res = compute(&q, &src);
    let nv = p.values.len();
    // lines give only what differs from the line above
    let lines = |axis: &str, list: &[AxisLine], values_at: Option<usize>| -> String {
        let mut o = String::new();
        let mut before: Vec<usize> = vec![];
        for l in list {
            let i = l.vi.filter(|v| *v > 0).map(|v| format!(" i=\"{}\"", v)).unwrap_or_default();
            // the places of its items, and of its value among them
            let mut full: Vec<usize> = l.path.iter().enumerate().map(|(k, t)| place(axis, k, t)).collect();
            let _ = match l.kind {
                Line::Grand => write!(o, "<i t=\"grand\"{}><x/></i>", i),
                Line::Subtotal | Line::Blank => write!(o, "<i t=\"{}\"{}{}>{}</i>", if l.kind == Line::Blank { "blank" } else { l.agg.and_then(|a| SUBS.iter().find(|s| s.0 == a)).map_or("default", |s| s.2) }, if l.level > 0 { format!(" r=\"{}\"", l.level) } else { String::new() }, i, x(full.last().copied().unwrap_or(0))),
                Line::Item => {
                    if let (Some(at), Some(v)) = (values_at, l.vi) {
                        full.insert(at.min(full.len()), v);
                    }
                    let same = full.iter().zip(&before).take_while(|(a, b)| a == b).count().min(full.len().saturating_sub(1));
                    let xs: String = full[same..].iter().map(|v| x(*v)).collect();
                    let r = if same > 0 { format!(" r=\"{}\"", same) } else { String::new() };
                    before = full;
                    if xs.is_empty() { write!(o, "<i/>") } else { write!(o, "<i{}{}>{}</i>", r, i, xs) }
                }
            };
        }
        o
    };
    let rows = lines("axisRow", &res.row_items, q.values_at(true));
    let cols = lines("axisCol", &res.col_items, q.values_at(false));
    let empty = q.rows.is_empty() && q.cols.is_empty() && nv == 0;
    let mut o = String::new();
    let table_form = match p.layout {
        PLayout::Compact => " outline=\"1\" outlineData=\"1\"",
        PLayout::Outline => " compact=\"0\" outline=\"1\" outlineData=\"1\" compactData=\"0\"",
        PLayout::Tabular => " compact=\"0\" compactData=\"0\"",
    };
    let totals = format!("{}{}{}{}{}{}", if p.page_wrap > 0 { format!(" pageWrap=\"{}\"", p.page_wrap) } else { String::new() }, if p.page_over { " pageOverThenDown=\"1\"" } else { "" }, if q.values_at(true).is_some() { " dataOnRows=\"1\"" } else { "" }, if p.buttons { "" } else { " showDrill=\"0\"" }, if p.grand_rows { "" } else { " rowGrandTotals=\"0\"" }, if p.grand_cols { "" } else { " colGrandTotals=\"0\"" });
    let _ = write!(
        o,
        "<pivotTableDefinition xmlns=\"{}\" name=\"{}\" cacheId=\"0\" applyNumberFormats=\"0\" applyBorderFormats=\"0\" applyFontFormats=\"0\" applyPatternFormats=\"0\" applyAlignmentFormats=\"0\" applyWidthHeightFormats=\"1\" dataCaption=\"Values\" updatedVersion=\"8\" minRefreshableVersion=\"3\" useAutoFormatting=\"1\"{} itemPrintTitles=\"1\" createdVersion=\"8\" indent=\"0\"{} multipleFieldFilters=\"{}\">",
        NS,
        name_attr(if p.name.is_empty() { "PivotTable" } else { &p.name }),
        totals,
        table_form,
        // more than one kind of filter on a field has to be allowed
        q.rows.iter().chain(&q.cols).any(|f| !f.hidden.is_empty() as u8 + f.label.is_some() as u8 + f.value.is_some() as u8 + q.slices.iter().any(|s| s.dates && s.field.col == f.col && s.field.label.is_some()) as u8 > 1) as u8
    );
    let filters = filters_xml(p, &q, &field_at);
    let mut slices = vec![];
    for s in &p.slices {
        let field = if s.dates { s.field.col as usize } else { field_at(&s.field) };
        let mut w = WrittenSlice { cache: s.cache.clone(), field: names[field].clone(), items: String::new(), count: 0 };
        if let Some(l) = lists.iter().find(|l| l.0 == field && !s.dates) {
            let look = crate::slicer::all(wb).find(|x| x.cache == s.cache);
            let f = PField { sort: if look.is_some_and(|x| x.desc) { ItemSort::Desc } else { ItemSort::Asc }, ..l.1.clone() };
            // what there's something under goes by the field as the file has it
            let mut t = q.clone();
            for x in t.slices.iter_mut().filter(|x| x.cache == s.cache) {
                x.field = f.clone();
            }
            let has = t.slice_has(&src, &s.cache);
            for i in items_of(&f) {
                let _ = write!(w.items, "<i x=\"{}\"{}{}/>", i.x, if i.hidden { "" } else { " s=\"1\"" }, if has.contains(&i.label) { "" } else { " nd=\"1\"" });
                w.count += 1;
            }
        }
        slices.push(w);
    }
    // where the report is, below its filters
    let top = p.anchor.0 + p.filter_rows();
    let at = if empty { Range::new(top, p.anchor.1, top + 17, p.anchor.1 + 2) } else { Range::new(top, p.anchor.1, out.r2.max(top), if p.filters.is_empty() { out.c2 } else { out.c2.min(p.anchor.1 + res.label_cols.max(1) + res.col_items.len().max(1) as u32 - 1) }) };
    let clash = |g: &Range| at.intersect(g).is_some();
    if wb.sheets[si].pivots.iter().any(|x| !std::ptr::eq(x, p) && x.out.as_ref().is_some_and(clash)) || wb.sheets[si].kept_pivots.iter().any(|k| clash(&k.at)) || wb.sheets[si].tables.iter().any(|t| clash(&t.range)) {
        return Err("it overlaps another table");
    }
    // room for the two lines a year and its months take in Excel
    if q.rows.len() > p.rows.len() {
        let grown = Range::new(at.r1, at.c1, p.anchor.0 + res.height.max(1) - 1, (p.anchor.1 + res.width.max(1) - 1).max(at.c2));
        if wb.sheets[si].cells.range((at.r1, 0)..=(grown.r2, MAX_COLS)).any(|((r, c), x)| grown.contains(*r, *c) && !out.contains(*r, *c) && !x.value.is_empty()) {
            return Err("its years and months take more rows in Excel, where there's something else on the sheet");
        }
    }
    // (as older versions of Excel lay it out, with a line above the headings)
    let spare = q.cols.is_empty() && !empty && at.rows() as usize == res.row_items.len() + 2;
    let header = if spare || res.header_rows == 2 && q.cols.is_empty() { (1, 2) } else if q.cols.is_empty() { (if nv > 1 && !p.data_rows { 0 } else { 1 }, 1) } else { (1, res.header_rows) };
    let _ = write!(o, "<location ref=\"{}\" firstHeaderRow=\"{}\" firstDataRow=\"{}\" firstDataCol=\"{}\"", at.to_a1(), header.0, header.1, if empty { 0 } else { res.label_cols });
    if !q.filters.is_empty() {
        let across = (0..q.filters.len()).map(|i| p.filter_cell(i).1 / 3 + 1).max().unwrap_or(1);
        let _ = write!(o, " rowPageCount=\"{}\" colPageCount=\"{}\"", p.filter_rows() - 1, across);
    }
    let _ = write!(o, "/><pivotFields count=\"{}\">{}</pivotFields>", names.len(), fields);
    let field_list = |l: &[PField], values: Option<usize>| -> (usize, String) {
        let mut v: Vec<i64> = l.iter().map(|f| field_at(f) as i64).collect();
        if let Some(at) = values {
            v.insert(at, VALUES);
        }
        (v.len(), v.iter().map(|x| format!("<field x=\"{}\"/>", x)).collect())
    };
    if !empty {
        let (k, l) = field_list(&q.rows, q.values_at(true));
        if k > 0 {
            let _ = write!(o, "<rowFields count=\"{}\">{}</rowFields>", k, l);
        }
        let _ = write!(o, "<rowItems count=\"{}\">{}</rowItems>", res.row_items.len(), rows);
        let (k, l) = field_list(&q.cols, q.values_at(false));
        if k > 0 {
            let _ = write!(o, "<colFields count=\"{}\">{}</colFields>", k, l);
        }
        let _ = if res.col_items.is_empty() { write!(o, "<colItems count=\"1\"><i/></colItems>") } else { write!(o, "<colItems count=\"{}\">{}</colItems>", res.col_items.len(), cols) };
    }
    if !q.filters.is_empty() {
        let _ = write!(o, "<pageFields count=\"{}\">", q.filters.len());
        for (i, f, _, items) in lists.iter().filter(|l| l.2 == "axisPage") {
            let shown: Vec<usize> = items.iter().enumerate().filter(|(_, x)| !x.hidden && !x.spare).map(|x| x.0).collect();
            let item = if !f.hidden.is_empty() && shown.len() == 1 { format!(" item=\"{}\"", shown[0]) } else { String::new() };
            let _ = write!(o, "<pageField fld=\"{}\"{} hier=\"-1\"/>", i, item);
        }
        o.push_str("</pageFields>");
    }
    if nv > 0 {
        let _ = write!(o, "<dataFields count=\"{}\">", nv);
        for (vi, v) in p.values.iter().enumerate() {
            // Excel won't have a value called the same as a column of the source
            let mut name = v.name.clone();
            while names.iter().any(|h| h.eq_ignore_ascii_case(&name)) || p.values[..vi].iter().any(|x| x.name.eq_ignore_ascii_case(&name)) {
                name.push(' ');
            }
            let _ = write!(o, "<dataField name=\"{}\" fld=\"{}\"", name_attr(&name), if v.col >= CALC { first_calc as u32 + v.col - CALC } else { v.col });
            if v.agg != Agg::Sum {
                let _ = write!(o, " subtotal=\"{}\"", AGGS.iter().find(|a| a.1 == v.agg).map(|a| a.0).unwrap_or("sum"));
            }
            if let Some(s) = SHOWN.iter().find(|s| s.1 == v.show_as) {
                let _ = write!(o, " showDataAs=\"{}\"", s.0);
            }
            let mut base = (0, 0);
            if v.show_as.by_field() {
                let list = lists.iter().find(|l| l.1.name == v.base && l.2 != "axisPage");
                base.0 = list.map(|l| l.0).or_else(|| names.iter().position(|n| *n == v.base)).ok_or("it compares values by a field that isn't there now")?;
                if v.show_as.by_item() {
                    base.1 = match &q.values[vi].base_item {
                        BaseItem::Previous => PREVIOUS,
                        BaseItem::Next => NEXT,
                        BaseItem::Item(i) => match list {
                            Some(l) => l.3.iter().position(|x| x.label == *i).ok_or("it compares values with an item that isn't in its source now")?,
                            None => 0,
                        },
                    };
                }
            }
            let _ = write!(o, " baseField=\"{}\" baseItem=\"{}\"", base.0, base.1);
            let f = value_fmt(p, &src, vi);
            if !f.is_empty() && !f.eq_ignore_ascii_case("general") {
                let _ = write!(o, " numFmtId=\"{}\"", format_slot(&f));
            }
            match SHOWN_SINCE.iter().find(|s| s.1 == v.show_as) {
                Some(s) => {
                    let _ = write!(o, "><extLst><ext uri=\"{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:dataField pivotShowAs=\"{}\"/></ext></extLst></dataField>", s.0);
                }
                None => o.push_str("/>"),
            }
        }
        o.push_str("</dataFields>");
    }
    o.push_str("<pivotTableStyleInfo name=\"PivotStyleLight16\" showRowHeaders=\"1\" showColHeaders=\"1\" showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/>");
    o.push_str(&filters);
    if p.values_row {
        o.push_str("</pivotTableDefinition>");
        return Ok(Written { si, table: o, cache, slices });
    }
    o.push_str("<extLst><ext uri=\"{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:pivotTableDefinition hideValuesRow=\"1\"/></ext></extLst></pivotTableDefinition>");
    Ok(Written { si, table: o, cache, slices })
}

/// Reports that a slicer joins have to have their fields listed and grouped alike in the file,
/// so each takes in what the others have of columns it doesn't use itself.
fn adopt(wb: &Workbook, si: usize, p: &Pivot, src: &SourceData, off: &mut Vec<PField>) {
    if p.slices.is_empty() {
        return;
    }
    let all: Vec<&Pivot> = wb.sheets.iter().flat_map(|s| &s.pivots).filter(|x| x.out.is_some() && x.source == p.source && x.named == p.named).collect();
    let mut near: Vec<&Pivot> = vec![wb.sheets[si].pivots.iter().find(|x| x.name == p.name).unwrap_or(p)];
    let mut k = 0;
    while k < near.len() {
        let caches: Vec<&String> = near[k].slices.iter().map(|s| &s.cache).collect();
        for x in &all {
            if !near.iter().any(|n| std::ptr::eq(*n, *x)) && x.slices.iter().any(|s| caches.contains(&&s.cache)) {
                near.push(x);
            }
        }
        k += 1;
    }
    let plain = |f: &PField| match f.group {
        DateGroup::YearMonths => vec![DateGroup::Years, DateGroup::Months],
        DateGroup::Days => vec![DateGroup::None],
        g => vec![if src.is_date(f.col) { g } else { DateGroup::None }],
    };
    let mut want: Vec<(u32, DateGroup, Option<Bands>)> = vec![];
    let own: Vec<(u32, DateGroup, Option<Bands>)> = p.rows.iter().chain(&p.cols).chain(&p.filters).chain(off.iter()).flat_map(|f| plain(f).into_iter().map(|g| (f.col, g, f.bands))).collect();
    for x in near {
        for f in x.rows.iter().chain(&x.cols).chain(&x.filters).chain(x.slices.iter().filter(|s| !s.dates).map(|s| &s.field)).filter(|f| f.col < HAND) {
            want.extend(plain(f).into_iter().map(|g| (f.col, g, f.bands)));
        }
    }
    // dates that a timeline goes by are listed, whatever else is done with them
    for s in all.iter().flat_map(|x| &x.slices).filter(|s| s.dates) {
        if p.slices.iter().any(|m| m.cache == s.cache) && !want.iter().chain(&own).any(|w| w.0 == s.field.col) {
            want.push((s.field.col, DateGroup::None, None));
        }
    }
    for (col, group, bands) in want {
        let mine: Vec<_> = own.iter().copied().chain(off.iter().map(|f| (f.col, f.group, f.bands))).filter(|o| o.0 == col).collect();
        // (they stay apart when they do different things with a column)
        let fits = mine.iter().all(|o| o.2 == bands && (o.1 == DateGroup::None) == (group == DateGroup::None) && (o.1 == DateGroup::Runs) == (group == DateGroup::Runs));
        let by_hand = p.hands.iter().any(|h| h.base == col) || p.items.iter().any(|i| i.col == col);
        if col < src.headers.len() as u32 && fits && !mine.iter().any(|o| o.1 == group) && !(by_hand && (group != DateGroup::None || bands.is_some())) {
            off.push(PField { col, name: src.headers[col as usize].clone(), group, bands, ..Default::default() });
        }
    }
}

/// One of Excel's own PivotTables, moved to where its cells and its source are now.
fn kept_again(k: &KeptPivot, formats: &mut Formats) -> (String, String) {
    let set = |tag: &str, a: &str, v: &str| -> String {
        let re = cached_re(&format!(r#"\s{}="[^"]*""#, a)).unwrap();
        let new = format!(" {}=\"{}\"", a, v);
        if re.is_match(tag) { re.replace(tag, regex::NoExpand(&new)).to_string() } else { tag.to_string() }
    };
    let ids: HashMap<String, u32> = k.formats.iter().map(|(id, f)| (id.to_string(), formats.id(f))).collect();
    let numbers = |s: &str| cached_re(r#"numFmtId="(\d+)""#).unwrap().replace_all(s, |c: &regex::Captures| format!("numFmtId=\"{}\"", ids.get(&c[1]).map(|i| i.to_string()).unwrap_or_else(|| c[1].to_string()))).to_string();
    let t = cached_re(r"<(?:\w+:)?location\s[^>]*>").unwrap().replace(&k.table, |c: &regex::Captures| set(&c[0], "ref", &k.at.to_a1())).to_string();
    let c = match &k.source {
        Some(s) => cached_re(r"<(?:\w+:)?worksheetSource\s[^>]*>").unwrap().replace(&k.cache, |c: &regex::Captures| set(&set(&c[0], "ref", &s.range.to_a1()), "sheet", &esc(&s.sheet))).to_string(),
        None => k.cache.to_string(),
    };
    (numbers(&t), numbers(&c))
}

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

/// Reads the PivotTables. `own` is Tabula's note of those it saved.
pub fn read(path: &Path, wb: &mut Workbook, own: Option<String>) {
    let own: Vec<(bool, String, Pivot)> = own.unwrap_or_default().lines().filter_map(|l| from_string(l.trim()).map(|(s, p)| (l.contains(";native=1"), s, p))).collect();
    let mut natives: Vec<(usize, Native)> = vec![];
    let mut links: Vec<super::xlsx_slicers::Link> = vec![];
    if let Some(mut z) = std::fs::File::open(path).ok().and_then(|f| zip::ZipArchive::new(f).ok()).filter(|z| z.file_names().any(|n| n.contains("pivotTable"))) {
        links = super::xlsx_slicers::links(&mut z, wb);
        for (name, part) in super::xlsx_extra::sheet_parts(&mut z).unwrap_or_default() {
            let Some(si) = wb.sheet_index(&name) else { continue };
            let mut tables: Vec<String> = rels_of(&mut z, &part).into_values().filter(|r| r.1.ends_with("/pivotTable")).map(|r| r.0).collect();
            tables.sort();
            natives.extend(tables.iter().filter_map(|t| Native::load(&mut z, t)).map(|n| (si, n)));
        }
    }
    let mut mine: HashSet<(usize, String)> = HashSet::new();
    for (native, sheet, p) in own {
        let Some(si) = wb.sheet_index(&sheet) else { continue };
        // Tabula's note holds until another program has saved the file
        if !native || natives.iter().any(|(s, n)| *s == si && n.name == p.name && n.owner == OWNER) {
            if native {
                mine.insert((si, p.name.clone()));
            }
            wb.sheets[si].pivots.push(p);
        }
    }
    natives.retain(|(si, n)| !mine.contains(&(*si, n.name.clone())));
    let mut lost = vec![];
    for (si, n) in natives {
        dress(wb, si, &n);
        let links: Vec<&super::xlsx_slicers::Link> = links.iter().filter(|l| l.pivots.iter().any(|(s, name)| *s == si && *name == n.name)).collect();
        match n.pivot(wb, si, &links) {
            Ok(p) => wb.sheets[si].pivots.push(p),
            Err(why) => match n.keep(wb, si, &why).map(|k| KeptPivot { slicers: links.iter().map(|l| l.cache.clone()).collect(), ..k }) {
                Some(k) => wb.sheets[si].kept_pivots.push(k),
                None => lost.push(format!("the PivotTable '{}' on '{}' ({}; its cells stay as they are)", n.name, wb.sheets[si].name, why)),
            },
        }
    }
    wb.lost.extend(lost);
}

/// A PivotTable as it is in the file.
struct Native {
    name: String,
    owner: String,
    at: Range,
    table: String,
    cache: String,
    records: Option<Vec<u8>>,
    t: Node,
    c: Node,
    formats: Vec<(u32, String)>,
}

impl Native {
    fn load(z: &mut zip::ZipArchive<std::fs::File>, part: &str) -> Option<Native> {
        let table = read_part(z, part)?;
        let cache_part = rels_of(z, part).into_values().find(|r| r.1.ends_with("/pivotCacheDefinition"))?.0;
        let cache = read_part(z, &cache_part)?;
        let records = rels_of(z, &cache_part).into_values().find(|r| r.1.ends_with("/pivotCacheRecords")).and_then(|r| {
            let mut b = vec![];
            std::io::Read::read_to_end(&mut z.by_name(&r.0).ok()?, &mut b).ok()?;
            Some(b)
        });
        let t = parse_xml(table.as_bytes())?.kid("pivotTableDefinition")?.clone();
        let c = parse_xml(cache.as_bytes())?.kid("pivotCacheDefinition")?.clone();
        let formats = read_part(z, "xl/styles.xml").map(|s| custom_formats(&s)).unwrap_or_default();
        Some(Native { name: t.get("name")?.to_string(), owner: c.get("refreshedBy").unwrap_or("").to_string(), at: parse_range(t.kid("location")?.get("ref")?)?, table, cache, records, t, c, formats })
    }

    /// The cells it summarises.
    fn source(&self, wb: &Workbook, si: usize) -> Result<(DataRef, String), String> {
        let s = self.c.kid("cacheSource").ok_or("its source isn't given")?;
        let Some(w) = s.kid("worksheetSource").filter(|w| s.get("type") == Some("worksheet") && w.get("id").is_none()) else { return Err("its data is outside this workbook".into()) };
        if let Some(n) = w.get("name") {
            return named_cells(wb, si, n).map(|r| (r, n.to_string())).ok_or_else(|| format!("the table or name '{}' it's made from isn't in the workbook", n));
        }
        let sheet = w.get("sheet").and_then(|n| wb.sheet_index(n)).ok_or("the sheet it's made from isn't in the workbook")?;
        let r = w.get("ref").and_then(parse_range).ok_or("its source isn't given")?;
        Ok((DataRef::new(&wb.sheets[sheet].name, r), String::new()))
    }

    /// As one of Tabula's, or what Tabula hasn't got.
    fn pivot(&self, wb: &Workbook, si: usize, links: &[&super::xlsx_slicers::Link]) -> Result<Pivot, String> {
        let (source, named) = self.source(wb, si)?;
        let src = read_source(wb, &source)?;
        let no = |s: &str| -> Result<(), String> { Err(s.to_string()) };
        let t = &self.t;
        if t.kid("pivotHierarchies").is_some() || self.c.kid("cacheHierarchies").is_some() {
            no("it's made from a data model")?;
        }
        let kids = |n: &Node, list: &str, one: &str| -> Vec<Node> { n.kid(list).map(|l| l.all(one).cloned().collect()).unwrap_or_default() };
        let cache = kids(&self.c, "cacheFields", "cacheField");
        let fields = kids(t, "pivotFields", "pivotField");
        if cache.len() != fields.len() {
            no("its fields don't match its source")?;
        }
        let name_of = |i: usize| super::xlsx_fast::decode_x(cache[i].get("name").unwrap_or("").to_string());
        // calculated fields, which only the values can show
        let calc_at: Vec<usize> = (0..cache.len()).filter(|i| cache[*i].get("formula").is_some()).collect();
        let calcs: Vec<CalcField> = calc_at.iter().map(|i| CalcField { name: name_of(*i), formula: super::xlsx_fast::decode_x(cache[*i].get("formula").unwrap_or("").to_string()).replace("_xlfn.", "").trim().to_string() }).collect();
        for (k, c) in calcs.iter().enumerate() {
            if let Err(e) = pivot_calc::compile(&c.formula, &src.headers, &calcs, Some(k)) {
                return Err(format!("the formula of its calculated field '{}' can't be worked out ({})", c.name, e.trim_end_matches('.')));
            }
        }
        let mut start_as = Pivot::new(&self.name, source, (self.at.r1, self.at.c1));
        start_as.named = named;
        struct Hands {
            hands: Vec<(HandGroups, Vec<(String, String)>)>,
        }
        let mut start = Hands { hands: vec![] };
        // the fields that stand for a column's items grouped by hand
        let hand_at: Vec<usize> = (0..cache.len()).filter(|i| cache[*i].kid("fieldGroup").is_some_and(|g| g.kid("discretePr").is_some())).collect();
        for i in &hand_at {
            start.hands.push(read_groups(&src, &cache, &fields, *i)?);
        }
        // each was read as groups of the column's own items; those made from groups are of those
        let flat = start.hands.clone();
        for (k, i) in hand_at.iter().enumerate() {
            let Some(j) = hand_at.iter().position(|j| j != i && cache[*j].kid("fieldGroup").and_then(|g| g.num::<usize>("par")) == Some(*i)) else { continue };
            if flat[j].0.base != flat[k].0.base {
                no("its groups don't match its source")?;
            }
            let mut groups: Vec<(String, Vec<String>)> = vec![];
            for (item, low) in &flat[j].1 {
                let high = flat[k].1.iter().find(|x| x.0 == *item).map(|x| x.1.clone()).unwrap_or_else(|| low.clone());
                if high == *low {
                    continue;
                }
                match groups.iter_mut().find(|g| g.0 == high) {
                    Some(g) if !g.1.contains(low) => g.1.push(low.clone()),
                    Some(_) => {}
                    None => groups.push((high, vec![low.clone()])),
                }
            }
            groups.iter_mut().for_each(|g| g.1.sort());
            start.hands[k].0.base = HAND + j as u32;
            start.hands[k].0.groups = groups;
        }
        let mut start = Pivot { hands: start.hands.into_iter().map(|h| h.0).collect(), ..start_as };
        if (0..start.hands.len()).any(|k| start.hands[..k].iter().any(|h| h.base == start.hands[k].base)) {
            no("it groups the same items by hand in two ways")?;
        }
        for c in kids(&self.c, "calculatedItems", "calculatedItem") {
            let mut refs = vec![];
            c.find_all("reference", &mut refs);
            let one = |f: Option<&Node>| f.and_then(|f| f.kid("x")).and_then(|x| x.num::<usize>("v"));
            let (Some(field), Some(x), 1) = (refs.first().and_then(|r| r.num::<usize>("field")), one(refs.first().copied()), refs.len()) else {
                return Err("a formula of its calculated items is for some of its cells only".into());
            };
            let from = cache.get(field).ok_or("its fields don't match its source")?;
            let head = name_of(field);
            let col = src.headers.iter().position(|h| h.eq_ignore_ascii_case(head.trim())).ok_or_else(|| format!("its source has no column called '{}' now", head))? as u32;
            let name = from.kid("sharedItems").and_then(|s| s.kids.get(x)).and_then(|k| k.get("v")).map(|v| super::xlsx_fast::decode_x(v.to_string())).ok_or("one of its calculated items has no name")?;
            let formula = super::xlsx_fast::decode_x(c.get("formula").unwrap_or("").to_string()).replace("_xlfn.", "");
            start.items.push(CalcItem { col, name, formula });
        }
        // each field's column and grouping
        let place = |i: usize| -> Result<(u32, DateGroup, Option<Bands>), String> {
            let f = cache.get(i).ok_or("its fields don't match its source")?;
            if f.get("formula").is_some() {
                return Err("a calculated field is among its labels".into());
            }
            if let Some(k) = hand_at.iter().position(|h| *h == i) {
                return Ok((HAND + k as u32, DateGroup::None, None));
            }
            let mut base = i;
            let mut group = DateGroup::None;
            let mut bands = None;
            if let Some(g) = f.kid("fieldGroup").filter(|g| !g.kids.is_empty()) {
                let r = g.kid("rangePr").ok_or("it groups items in a way Tabula doesn't")?;
                if matches!(r.get("groupBy"), None | Some("range")) {
                    let end = |auto: &str, n: &str| if r.on(auto, true) { None } else { r.num(n) };
                    bands = Some(Bands { start: end("autoStart", "startNum"), end: end("autoEnd", "endNum"), by: r.num("groupInterval").unwrap_or(1.0) });
                } else {
                    group = GROUPS.iter().find(|x| Some(x.0) == r.get("groupBy")).map(|x| x.1).ok_or("it groups dates in a way Tabula doesn't")?;
                    let end = |auto: &str, n: &str| if r.on(auto, true) { None } else { r.get(n).and_then(serial_of) };
                    let by = r.num("groupInterval").unwrap_or(1.0);
                    if by > 1.0 {
                        if group != DateGroup::YearDays {
                            return Err("it groups dates by several months, years or hours at a time".into());
                        }
                        group = DateGroup::Runs;
                    }
                    let b = Bands { start: end("autoStart", "startDate"), end: end("autoEnd", "endDate"), by };
                    bands = Some(b).filter(|b| b.start.is_some() || b.end.is_some() || by > 1.0);
                }
                base = g.num("base").unwrap_or(i);
            } else if !f.on("databaseField", true) {
                return Err("it groups items in a way Tabula doesn't".into());
            }
            if base >= cache.len() {
                return Err("its fields don't match its source".into());
            }
            let head = name_of(base);
            let col = src.headers.iter().position(|h| h.eq_ignore_ascii_case(head.trim())).ok_or_else(|| format!("its source has no column called '{}' now", head))? as u32;
            if group != DateGroup::None && !src.is_date(col) {
                return Err("it groups dates in a column that isn't all dates".into());
            }
            if group == DateGroup::None && bands.is_some_and(|b| Span::new(&src, col, &b).is_none()) {
                return Err("it groups numbers in a column that isn't all numbers".into());
            }
            Ok((col, group, bands))
        };
        // the labels that a field's items stand for, by their numbers
        let shared_labels = |i: usize, base: &PField, there: &[String]| -> Vec<Option<String>> {
            let labels = labels_by_value(&start, &src, base);
            let (col, group) = (base.col, base.group);
            if col >= HAND {
                group_names(&fields[i], &cache[i], &labels, src.is_date(start.root(col))).into_iter().map(Some).collect()
            } else if let Some(now) = base.bands.filter(|_| group == DateGroup::None).and_then(|b| Span::new(&src, col, &b)) {
                // the ranges as they were when the file was saved
                let g = cache[i].kid("fieldGroup");
                let r = g.and_then(|g| g.kid("rangePr"));
                let n = g.and_then(|g| g.kid("groupItems")).map_or(0, |g| g.kids.len()).saturating_sub(2);
                let num = |a: &str, or: f64| r.and_then(|r| r.num(a)).unwrap_or(or);
                let then = Span { start: num("startNum", now.start), end: num("endNum", now.end), n, ..now };
                (0..n + 2).map(|k| Some(if k == 0 && there.iter().any(|t| t == "(blank)") { "(blank)".into() } else { then.label(k) })).collect()
            } else if group != DateGroup::None {
                let g = cache[i].kid("fieldGroup");
                let list = g.and_then(|g| g.kid("groupItems")).map(|g| g.kids.iter().map(|k| k.get("v").unwrap_or("").to_string()).collect::<Vec<_>>()).unwrap_or_default();
                let last = list.len().saturating_sub(1);
                let Some(now) = Dates::new(&src, col, base.bands.as_ref()) else { return vec![] };
                // runs go from where they did when the file was saved
                let start = g.and_then(|g| g.kid("rangePr")).and_then(|r| r.get("startDate")).and_then(serial_of).unwrap_or(now.start);
                let then = Dates { start, ..now };
                // the others go by their place, whatever language they're in
                let named = if matches!(group, DateGroup::Years | DateGroup::Runs) { vec![] } else { date_items(group, &now) };
                list.into_iter()
                    .enumerate()
                    .map(|(k, v)| match group {
                        _ if k == 0 => Some(if there.iter().any(|t| t == "(blank)") { "(blank)".into() } else { now.below() }),
                        _ if k == last => Some(now.above()),
                        DateGroup::Years => Some(v),
                        DateGroup::Runs => Some(then.run(k - 1)),
                        _ => named.get(k - 1).cloned(),
                    })
                    .collect()
            } else {
                cache[i].kid("sharedItems").map(|s| s.kids.iter().map(|k| if k.on("f", false) { k.get("v").map(|v| super::xlsx_fast::decode_x(v.to_string())) } else { shared_key(k, src.is_date(col)).and_then(|k| labels.get(&k).cloned()) }).collect()).unwrap_or_default()
            }
        };
        let value_names: Vec<String> = kids(t, "dataFields", "dataField").iter().map(|d| d.get("name").map(|n| super::xlsx_fast::decode_x(n.to_string())).unwrap_or_else(|| name_of(d.num("fld").unwrap_or(0)))).collect();
        let read_field = |i: usize, one: Option<usize>| -> Result<PField, String> {
            let (col, group, bands) = place(i)?;
            let f = &fields[i];
            let mut base = PField { col, name: f.get("name").map(|s| s.to_string()).unwrap_or_else(|| name_of(i)), group, bands, all: f.on("showAll", true) && one.is_none(), gap: f.on("insertBlankRow", false), ..Default::default() };
            let there = field_items(&start, &src, &base);
            let shared = shared_labels(i, &base, &there);
            if col < HAND {
                for it in f.kid("items").map(|l| l.kids.as_slice()).unwrap_or(&[]) {
                    if let (Some(n), Some(Some(l))) = (it.get("n"), it.num::<usize>("x").and_then(|x| shared.get(x))) {
                        let n = super::xlsx_fast::decode_x(n.to_string());
                        if n != *l {
                            base.names.insert(l.clone(), n);
                        }
                    }
                }
            }
            let there = field_items(&start, &src, &base);
            let mut order: Vec<String> = vec![];
            let (mut hidden, mut shown, mut collapsed) = (HashSet::new(), HashSet::new(), HashSet::new());
            for (k, it) in f.kid("items").map(|l| l.kids.iter().filter(|k| matches!(k.get("t"), None | Some("data"))).collect::<Vec<_>>()).unwrap_or_default().into_iter().enumerate() {
                let Some(l) = it.num::<usize>("x").and_then(|x| shared.get(x).cloned().flatten()) else { continue };
                if !it.on("sd", true) {
                    collapsed.insert(l.clone());
                }
                let off = if let Some(one) = one { one != k } else { it.on("h", false) };
                if off { hidden.insert(l.clone()) } else { shown.insert(l.clone()) };
                if !order.contains(&l) {
                    order.push(l);
                }
            }
            if hidden.iter().any(|h| shown.contains(h)) {
                return Err("it shows some items and not others that look the same here".into());
            }
            let all = there;
            hidden.retain(|h| all.contains(h));
            if !all.is_empty() && hidden.len() == all.len() {
                return Err("none of its items are shown".into());
            }
            let mut out = PField { hidden, collapsed, ..base };
            let down = f.get("sortType") == Some("descending");
            match (f.get("sortType"), f.kid("autoSortScope")) {
                (Some("ascending" | "descending"), Some(s)) => {
                    let mut refs = vec![];
                    s.find_all("reference", &mut refs);
                    let by = refs.first().and_then(|r| r.kid("x")).map_or(0, |x| x.num::<usize>("v").unwrap_or(0));
                    let by_first = refs.len() == 1 && refs[0].get("field") == Some("4294967294") && by < value_names.len();
                    if !by_first {
                        return Err("it sorts by the figures of one row or column".into());
                    }
                    if by > 0 {
                        out.sort_by = value_names[by].clone();
                    }
                    out.sort = if down { ItemSort::ValueDesc } else { ItemSort::ValueAsc };
                }
                (Some("ascending"), _) => {}
                (Some("descending"), _) => out.sort = ItemSort::Desc,
                _ => {
                    let usual: Vec<&String> = all.iter().filter(|a| order.contains(a)).collect();
                    let now: Vec<&String> = order.iter().filter(|o| all.contains(o)).collect();
                    if now.iter().rev().eq(usual.iter()) && now.len() > 1 {
                        out.sort = ItemSort::Desc;
                    } else if now != usual {
                        out.sort = ItemSort::Manual;
                        out.order = now.into_iter().cloned().collect();
                    }
                }
            }
            Ok(out)
        };
        let axis = |list: &str| -> Vec<i64> { kids(t, list, "field").iter().map(|f| f.num("x").unwrap_or(0)).collect() };
        let (mut rows, mut cols) = (axis("rowFields"), axis("colFields"));
        let place_of = |l: &mut Vec<i64>| {
            let i = l.iter().position(|x| *x == VALUES);
            l.retain(|x| *x != VALUES);
            i
        };
        let (down, across) = (place_of(&mut rows), place_of(&mut cols));
        let mut p = start.clone();
        let several = kids(t, "dataFields", "dataField").len() > 1;
        p.data_rows = several && down.is_some();
        p.data_at = down.map(|i| (i, rows.len())).or(across.map(|i| (i, cols.len()))).filter(|(i, n)| several && i < n).map(|x| x.0);
        p.buttons = t.on("showDrill", true);
        p.values_row = several && down.is_none() && cols.is_empty() && t.kid("location").and_then(|l| l.num::<u32>("firstDataRow")) == Some(2);
        for i in &rows {
            p.rows.push(read_field(*i as usize, None)?);
        }
        for i in &cols {
            p.cols.push(read_field(*i as usize, None)?);
        }
        for f in kids(t, "pageFields", "pageField") {
            p.filters.push(read_field(f.num("fld").unwrap_or(0), f.num("item"))?);
        }
        for d in kids(t, "dataFields", "dataField") {
            let i: usize = d.num("fld").unwrap_or(0);
            let col = match calc_at.iter().position(|c| *c == i) {
                Some(k) => CALC + k as u32,
                None => place(i)?.0,
            };
            let mut more = vec![];
            d.find_all("dataField", &mut more);
            let show = more.iter().find_map(|m| m.get("pivotShowAs")).or(d.get("showDataAs")).unwrap_or("normal");
            let show_as = SHOWN.iter().chain(&SHOWN_SINCE).find(|s| s.0 == show).map(|s| s.1);
            let show_as = show_as.or((show == "normal").then_some(ShowAs::Normal)).ok_or("it shows values in a way Tabula doesn't")?;
            let (mut base, mut base_item) = (String::new(), BaseItem::Previous);
            if show_as.by_field() {
                let b: usize = d.num("baseField").unwrap_or(0);
                if b >= cache.len() {
                    no("its fields don't match its source")?;
                }
                let shown = p.rows.iter().zip(&rows).chain(p.cols.iter().zip(&cols)).find(|x| *x.1 == b as i64).map(|x| x.0.clone());
                base = shown.as_ref().map(|f| f.name.clone()).unwrap_or_else(|| name_of(b));
                let k: usize = d.num("baseItem").unwrap_or(0);
                base_item = match k {
                    _ if !show_as.by_item() => BaseItem::Previous,
                    PREVIOUS => BaseItem::Previous,
                    NEXT => BaseItem::Next,
                    _ => {
                        let x = fields[b].kid("items").and_then(|l| l.kids.get(k)).and_then(|i| i.num::<usize>("x"));
                        let label = shown.and_then(|f| shared_labels(b, &f, &field_items(&start, &src, &f)).get(x?).cloned().flatten());
                        BaseItem::Item(label.unwrap_or_default())
                    }
                };
            }
            let agg = d.get("subtotal").unwrap_or("sum");
            let agg = AGGS.iter().find(|a| a.0 == agg).map(|a| a.1).ok_or("it summarises values in a way Tabula doesn't")?;
            let num_fmt = match d.num::<u32>("numFmtId") {
                Some(id) if id > 0 => self.formats.iter().find(|f| f.0 == id).map(|f| f.1.clone()).or_else(|| builtin(id)).unwrap_or_default(),
                _ if show_as.is_share() => String::new(),
                _ => "General".into(),
            };
            let name = d.get("name").map(|n| super::xlsx_fast::decode_x(n.to_string())).unwrap_or_else(|| name_of(i));
            p.values.push(PValue { col, name, agg, show_as, num_fmt, base, base_item });
        }
        p.calcs = calcs;
        let mut timed: Vec<i64> = vec![];
        for l in links {
            let Some(i) = (0..cache.len()).find(|i| name_of(*i).eq_ignore_ascii_case(&l.field)) else { continue };
            if l.dates {
                let (col, ..) = place(i)?;
                if !src.is_date(col) {
                    no("a timeline goes by a column that isn't all dates")?;
                }
                if l.range.is_some() {
                    timed.push(i as i64);
                }
                let label = l.range.map(|(a, b)| LabelFilter::Date { op: Op::Between, a, b });
                p.slices.push(Slice { cache: l.cache.clone(), field: PField { col, name: name_of(i), label, ..Default::default() }, dates: true, on: false });
                continue;
            }
            let all = [(&p.rows, &rows), (&p.cols, &cols)].into_iter().flat_map(|(l, at)| l.iter().zip(at.iter())).find(|x| *x.1 == i as i64).map(|x| x.0.clone());
            let field = match all.or_else(|| kids(t, "pageFields", "pageField").iter().position(|f| f.num::<usize>("fld") == Some(i)).map(|k| p.filters[k].clone())) {
                Some(f) => f,
                None => read_field(i, None)?,
            };
            let field = PField { col: field.col, name: name_of(i), group: field.group, bands: field.bands, hidden: field.hidden, names: field.names, ..Default::default() };
            let on = p.reported(&field).is_some();
            p.slices.push(Slice { cache: l.cache.clone(), field, dates: false, on });
        }
        for f in kids(t, "filters", "filter") {
            let fld: i64 = f.num("fld").unwrap_or(-1);
            if timed.contains(&fld) && f.get("type").is_some_and(|t| t.starts_with("date")) {
                continue;
            }
            if f.get("iMeasureHier").is_some() || f.get("mpFld").is_some() {
                no("it's made from a data model")?;
            }
            let field = match (rows.iter().position(|x| *x == fld), cols.iter().position(|x| *x == fld)) {
                (Some(i), _) => &mut p.rows[i],
                (_, Some(i)) => &mut p.cols[i],
                // (one on a field that isn't in the report does nothing)
                _ => continue,
            };
            let dated = field.group == DateGroup::None && src.is_date(field.col);
            match read_filter(&f, &p.values).filter(|x| dated || !matches!(x, Filter::Label(LabelFilter::Date { .. } | LabelFilter::Period(_)))) {
                Some(Filter::Label(l)) if field.label.is_none() => field.label = Some(l),
                Some(Filter::Value(v)) if field.value.is_none() => field.value = Some(v),
                _ => no("it has a kind of filter Tabula doesn't")?,
            }
        }
        // the form the report is laid out in
        let outer_rows = &rows[..rows.len().saturating_sub(1)];
        let outer_cols = &cols[..cols.len().saturating_sub(1)];
        let form = |i: &i64| {
            let f = &fields[*i as usize];
            match (f.on("compact", true), f.on("outline", true)) {
                (_, false) => PLayout::Tabular,
                (true, _) => PLayout::Compact,
                _ => PLayout::Outline,
            }
        };
        p.layout = match outer_rows.first().map(form) {
            Some(f) => f,
            None if t.on("compact", true) => PLayout::Compact,
            None => rows.first().or(cols.first()).map(form).unwrap_or(PLayout::Tabular),
        };
        // the report goes by its outermost field, and the others say where they differ
        let on = |i: &i64, a: &str| fields[*i as usize].on(a, true);
        let chosen = |i: &i64| -> Vec<Agg> { SUBS.iter().filter(|s| fields[*i as usize].on(s.1, false)).map(|s| s.0).collect() };
        let outer: Vec<i64> = outer_rows.iter().chain(outer_cols).copied().collect();
        p.subtotals = outer.iter().find(|i| chosen(i).is_empty()).is_none_or(|i| on(i, "defaultSubtotal"));
        p.below = p.subtotals && p.layout != PLayout::Tabular && outer_rows.first().is_some_and(|i| !on(i, "subtotalTop"));
        for (list, at) in [(&mut p.rows, &rows), (&mut p.cols, &cols)] {
            let n = at.len();
            for (k, (f, i)) in list.iter_mut().zip(at).enumerate() {
                let by = chosen(i);
                if k + 1 == n {
                    if !by.is_empty() && n > 1 {
                        no("it adds up its innermost field at the end")?;
                    }
                    f.gap = false;
                    continue;
                }
                f.subs = match (by.is_empty(), on(i, "defaultSubtotal")) {
                    (false, _) => Subtotals::By(by),
                    (_, d) if d == p.subtotals => Subtotals::Report,
                    (_, true) => Subtotals::Automatic,
                    _ => Subtotals::None,
                };
            }
        }
        for (f, i) in p.rows.iter_mut().zip(&rows).take(rows.len().saturating_sub(1)) {
            f.form = Some(form(i)).filter(|x| *x != p.layout);
            let own_line = form(i) != PLayout::Tabular;
            f.top = Some(on(i, "subtotalTop")).filter(|t| own_line && *t == p.below && f.subs != Subtotals::None);
        }
        p.cols.iter_mut().for_each(|f| f.gap = false);
        p.grand_rows = t.on("rowGrandTotals", true);
        p.grand_cols = t.on("colGrandTotals", true);
        if !p.filters.is_empty() {
            p.page_wrap = t.num("pageWrap").unwrap_or(0);
            p.page_over = t.on("pageOverThenDown", false);
            let n = p.filter_rows();
            if self.at.r1 < n {
                no("its filters are out of place")?;
            }
            p.anchor.0 = self.at.r1 - n;
        }
        p.out = Some(Range::new(p.anchor.0, p.anchor.1, self.at.r2, if p.filters.is_empty() { self.at.c2 } else { self.at.c2.max(p.anchor.1 + 1 + (0..p.filters.len()).map(|i| p.filter_cell(i).1).max().unwrap_or(0)) }));
        Ok(p)
    }

    fn keep(&self, wb: &Workbook, si: usize, why: &str) -> Option<KeptPivot> {
        let s = self.c.kid("cacheSource")?;
        let w = s.kid("worksheetSource").filter(|w| s.get("type") == Some("worksheet") && w.get("id").is_none())?;
        let source = match (w.get("sheet").and_then(|n| wb.sheet_index(n)), w.get("ref").and_then(parse_range)) {
            (Some(i), Some(r)) => Some(DataRef::new(&wb.sheets[i].name, r)),
            _ => None,
        };
        // formats refer to a list this file won't have, and the extensions to slicers and the like
        let without = |s: &str, names: &[&str]| -> String {
            names.iter().fold(s.to_string(), |s, n| cached_re(&format!(r"(?s)<(?:\w+:)?{0}[\s>].*?</(?:\w+:)?{0}>", n)).unwrap().replace_all(&s, "").to_string())
        };
        let bare = |s: String| s.find("?>").filter(|_| s.trim_start_matches('\u{feff}').starts_with("<?xml")).map(|i| s[i + 2..].trim_start().to_string()).unwrap_or(s);
        let mut table = bare(without(&self.table, &["formats", "conditionalFormats", "chartFormats"]));
        if let Some(a) = table.rfind("<extLst>").filter(|a| table[*a..].ends_with("</extLst></pivotTableDefinition>")) {
            let values = table[a..].contains("hideValuesRow=\"1\"");
            table.truncate(a);
            if values {
                table.push_str("<extLst><ext uri=\"{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:pivotTableDefinition hideValuesRow=\"1\"/></ext></extLst>");
            }
            table.push_str("</pivotTableDefinition>");
        }
        let mut cache = bare(self.cache.clone());
        if let Some(a) = cache.rfind("<extLst>").filter(|a| cache[*a..].ends_with("</extLst></pivotCacheDefinition>")) {
            cache.truncate(a);
            cache.push_str("</pivotCacheDefinition>");
        }
        // the records are found by the first relationship
        let rid = cached_re(r#"(<(?:\w+:)?pivotCacheDefinition\s[^>]*?\br:id=)"[^"]*""#).unwrap();
        cache = if self.records.is_some() { rid.replace(&cache, "$1\"rId1\"").to_string() } else { cached_re(r#"\sr:id="[^"]*""#).unwrap().replacen(&cache, 1, "").to_string() };
        let used = |id: u32| [&table, &cache].iter().any(|s| s.contains(&format!("numFmtId=\"{}\"", id)));
        Some(KeptPivot {
            name: self.name.clone(),
            at: self.at,
            blank: !wb.sheets[si].cells.range((self.at.r1, 0)..=(self.at.r2, MAX_COLS)).any(|((r, c), x)| self.at.contains(*r, *c) && !x.value.is_empty()),
            source,
            why: why.to_string(),
            formats: self.formats.iter().filter(|f| used(f.0)).cloned().collect(),
            slicers: vec![],
            records: self.records.as_ref().map(|r| r.as_slice().into()),
            table: table.into(),
            cache: cache.into(),
        })
    }
}

/// The names of a column's groups, by number: what they've been called since, if anything, or
/// the items that stand for themselves.
fn group_names(field: &Node, cache: &Node, labels: &HashMap<String, String>, is_date: bool) -> Vec<String> {
    let mut names: Vec<String> = cache
        .kid("fieldGroup")
        .and_then(|g| g.kid("groupItems"))
        .map(|g| {
            g.kids
                .iter()
                .map(|k| {
                    let v = super::xlsx_fast::decode_x(k.get("v").unwrap_or("").to_string());
                    shared_key(k, is_date).and_then(|k| labels.get(&k).cloned()).unwrap_or(if k.name == "m" { "(blank)".into() } else { v })
                })
                .collect()
        })
        .unwrap_or_default();
    for it in field.kid("items").map(|l| l.kids.as_slice()).unwrap_or(&[]) {
        if let (Some(n), Some(x)) = (it.get("n"), it.num::<usize>("x")) {
            if let Some(name) = names.get_mut(x) {
                *name = super::xlsx_fast::decode_x(n.to_string());
            }
        }
    }
    names
}

/// The groups made by hand that a field of the file stands for.
fn read_groups(src: &SourceData, cache: &[Node], fields: &[Node], i: usize) -> Result<(HandGroups, Vec<(String, String)>), String> {
    let wrong = || "its fields don't match its source".to_string();
    let g = cache[i].kid("fieldGroup").ok_or_else(wrong)?;
    let from: usize = g.num("base").ok_or_else(wrong)?;
    let base = cache.get(from).ok_or_else(wrong)?;
    if !base.on("databaseField", true) || base.kid("fieldGroup").is_some_and(|g| !g.kids.is_empty()) {
        return Err("it groups by hand what's grouped into ranges or dates".into());
    }
    let name = |n: &Node| super::xlsx_fast::decode_x(n.get("name").unwrap_or("").to_string());
    let head = name(base);
    let col = src.headers.iter().position(|h| h.eq_ignore_ascii_case(head.trim())).ok_or_else(|| format!("its source has no column called '{}' now", head))? as u32;
    let plain = Pivot::new("", DataRef::new("", Range::cell(0, 0)), (0, 0));
    let labels = labels_by_value(&plain, src, &PField { col, ..Default::default() });
    let is_date = src.is_date(col);
    let names = group_names(&fields[i], &cache[i], &labels, is_date);
    let items: Vec<String> = base.kid("sharedItems").map(|s| s.kids.iter().map(|k| shared_key(k, is_date).and_then(|k| labels.get(&k).cloned()).unwrap_or_else(|| k.get("v").unwrap_or("").to_string())).collect()).unwrap_or_default();
    let mut groups: Vec<(String, Vec<String>)> = names.iter().map(|n| (n.clone(), vec![])).collect();
    for (item, x) in items.into_iter().zip(g.kid("discretePr").map(|d| d.kids.as_slice()).unwrap_or(&[])) {
        let into = groups.get_mut(x.num::<usize>("v").unwrap_or(0)).ok_or_else(wrong)?;
        into.1.push(item);
    }
    let mut one: HashSet<&String> = HashSet::new();
    if names.iter().any(|n| !one.insert(n)) {
        return Err("two of its groups have the same name".into());
    }
    let each = groups.iter().flat_map(|(n, items)| items.iter().map(move |i| (i.clone(), n.clone()))).collect();
    groups.retain(|(n, items)| !items.is_empty() && !(items.len() == 1 && items[0] == *n));
    Ok((HandGroups { name: name(&cache[i]), base: col, groups }, each))
}

enum Filter {
    Label(LabelFilter),
    Value(ValueFilter),
}

fn read_filter(f: &Node, values: &[PValue]) -> Option<Filter> {
    let kind = f.get("type")?;
    let column = f.kid("autoFilter").and_then(|a| a.kid("filterColumn"));
    // the figures it tests against, which only the AutoFilter has
    let number = |i: usize| -> Option<f64> { column?.kid("customFilters")?.all("customFilter").nth(i)?.num("val") };
    let by = || values.get(f.num::<usize>("iMeasureFld").unwrap_or(0)).map(|v| v.name.clone());
    if let Some(t) = kind.strip_prefix("caption") {
        let op = TESTS.iter().find(|x| x.1 == t)?.0;
        let text = |a: &str| f.get(a).map(|v| super::xlsx_fast::decode_x(v.to_string()));
        return Some(Filter::Label(LabelFilter::Text { op, a: text("stringValue1").unwrap_or_default(), b: text("stringValue2").unwrap_or_default() }));
    }
    if let Some(t) = kind.strip_prefix("value") {
        let op = TESTS.iter().find(|x| x.1 == t)?.0;
        return Some(Filter::Value(ValueFilter { by: by()?, test: ValueTest::Compare { op, a: number(0)?, b: if op.two() { number(1)? } else { 0.0 } } }));
    }
    if let Some(op) = kind.strip_prefix("date").and_then(|t| TESTS.iter().find(|x| !x.2.is_empty() && x.2 == t)) {
        return Some(Filter::Label(LabelFilter::Date { op: op.0, a: number(0)?, b: if op.0.two() { number(1)? } else { 0.0 } }));
    }
    let unit = match kind {
        "count" => TopUnit::Items,
        "percent" => TopUnit::Percent,
        "sum" => TopUnit::Sum,
        k => return PERIODS.iter().find(|p| p.0 == k).map(|p| Filter::Label(LabelFilter::Period(p.0.to_string()))),
    };
    let top = column?.kid("top10")?;
    Some(Filter::Value(ValueFilter { by: by()?, test: ValueTest::Top { bottom: !top.on("top", true), n: top.num("val")?, unit } }))
}

/// The key of an item in the cache's list.
fn shared_key(k: &Node, is_date: bool) -> Option<String> {
    let v = k.get("v").unwrap_or("");
    Some(match k.name.as_str() {
        "n" => value_key(&Value::Number(v.parse().ok()?), is_date),
        "s" => value_key(&Value::Text(super::xlsx_fast::decode_x(v.to_string())), false),
        "b" => value_key(&Value::Bool(matches!(v, "1" | "true")), false),
        "d" => value_key(&Value::Number(serial_of(v)?), is_date),
        "e" => format!("e{}", v),
        _ => value_key(&Value::Empty, false),
    })
}

pub(super) fn serial_of(v: &str) -> Option<f64> {
    let d = chrono::NaiveDateTime::parse_from_str(v.trim_end_matches('Z'), "%Y-%m-%dT%H:%M:%S%.f").ok().or_else(|| chrono::NaiveDate::parse_from_str(v, "%Y-%m-%d").ok()?.and_hms_opt(0, 0, 0))?;
    let days = (d.date() - chrono::NaiveDate::from_ymd_opt(1899, 12, 30)?).num_days() as f64;
    let secs = chrono::Timelike::num_seconds_from_midnight(&d.time()) as f64;
    Some(days + secs / 86400.0)
}

/// Excel draws a PivotTable's look over its cells, which have no colours of their own; here
/// the cells take it on.
fn dress(wb: &mut Workbook, si: usize, n: &Native) {
    let Some(style) = n.t.kid("pivotTableStyleInfo").and_then(|s| s.get("name")).filter(|s| *s != "None") else { return };
    // (the usual one is in this blue: others at least have their bold)
    let blue = style == "PivotStyleLight16";
    let at = n.at;
    if at.rows() * at.cols() > 2_000_000 {
        return;
    }
    let head = n.t.kid("location").and_then(|l| l.num::<u32>("firstDataRow")).unwrap_or(1);
    let levels = n.t.kid("rowFields").map_or(0, |f| f.kids.len());
    let mut lines: Vec<(u32, bool, bool)> = (0..head).map(|r| (at.r1 + r, true, r + 1 == head)).collect();
    let mut bold: Vec<u32> = vec![];
    for (k, i) in n.t.kid("rowItems").map(|r| r.kids.as_slice()).unwrap_or(&[]).iter().enumerate() {
        let row = at.r1 + head + k as u32;
        match i.get("t") {
            Some("blank") => {}
            Some("grand") => lines.push((row, false, true)),
            Some(_) => bold.push(row),
            None if i.num::<usize>("r").unwrap_or(0) + i.kids.len() < levels => bold.push(row),
            None => {}
        }
    }
    lines.extend(bold.into_iter().map(|r| (r, false, false)));
    for (r, top, ruled) in lines.into_iter().filter(|l| l.0 <= at.r2) {
        for c in at.c1..=at.c2 {
            let mut s = wb.style(wb.sheets[si].style_id(r, c)).clone();
            s.bold = true;
            if blue && (top || ruled) && s.fill.is_none() {
                s.fill = Some(FILL);
                let line = Border { style: BorderStyle::Thin, color: LINE };
                if ruled && top {
                    s.bottom = line;
                } else if ruled {
                    s.top = line;
                }
            }
            let id = wb.intern_style(s);
            wb.sheets[si].cell_mut(r, c).style = id;
        }
    }
}
