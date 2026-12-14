//! PivotTables: definition, source reading, aggregation and the cell layout Excel produces
//! (Compact or Tabular form, subtotals, grand totals, report filters, "Show Values As").

use std::collections::{HashMap, HashSet};

use crate::address::Range;
use crate::chart::DataRef;
use crate::numfmt;
use crate::value::{Value, XlError};
use crate::workbook::Workbook;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum Agg {
    #[default]
    Sum,
    Count,
    Average,
    Max,
    Min,
    Product,
    CountNums,
    StdDev,
    StdDevP,
    Var,
    VarP,
}

impl Agg {
    pub const ALL: [Agg; 11] = [Agg::Sum, Agg::Count, Agg::Average, Agg::Max, Agg::Min, Agg::Product, Agg::CountNums, Agg::StdDev, Agg::StdDevP, Agg::Var, Agg::VarP];
    pub fn name(&self) -> &'static str {
        match self {
            Agg::Sum => "Sum",
            Agg::Count => "Count",
            Agg::Average => "Average",
            Agg::Max => "Max",
            Agg::Min => "Min",
            Agg::Product => "Product",
            Agg::CountNums => "Count Numbers",
            Agg::StdDev => "StdDev",
            Agg::StdDevP => "StdDevp",
            Agg::Var => "Var",
            Agg::VarP => "Varp",
        }
    }
    pub fn from_name(s: &str) -> Agg {
        Agg::ALL.iter().copied().find(|a| a.name().eq_ignore_ascii_case(s)).unwrap_or_default()
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum ShowAs {
    #[default]
    Normal,
    PctGrand,
    PctCol,
    PctRow,
}

impl ShowAs {
    pub const ALL: [ShowAs; 4] = [ShowAs::Normal, ShowAs::PctGrand, ShowAs::PctCol, ShowAs::PctRow];
    pub fn name(&self) -> &'static str {
        match self {
            ShowAs::Normal => "No Calculation",
            ShowAs::PctGrand => "% of Grand Total",
            ShowAs::PctCol => "% of Column Total",
            ShowAs::PctRow => "% of Row Total",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum DateGroup {
    #[default]
    None,
    Years,
    Quarters,
    Months,
    YearMonths,
    Days,
}

impl DateGroup {
    pub const ALL: [DateGroup; 6] = [DateGroup::None, DateGroup::Years, DateGroup::Quarters, DateGroup::Months, DateGroup::YearMonths, DateGroup::Days];
    pub fn name(&self) -> &'static str {
        match self {
            DateGroup::None => "None",
            DateGroup::Years => "Years",
            DateGroup::Quarters => "Quarters",
            DateGroup::Months => "Months",
            DateGroup::YearMonths => "Years and Months",
            DateGroup::Days => "Days",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum ItemSort {
    #[default]
    Asc,
    Desc,
    ValueDesc,
    ValueAsc,
}

impl ItemSort {
    pub const ALL: [ItemSort; 4] = [ItemSort::Asc, ItemSort::Desc, ItemSort::ValueDesc, ItemSort::ValueAsc];
    pub fn name(&self) -> &'static str {
        match self {
            ItemSort::Asc => "Ascending (A to Z)",
            ItemSort::Desc => "Descending (Z to A)",
            ItemSort::ValueDesc => "By value, largest first",
            ItemSort::ValueAsc => "By value, smallest first",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum PLayout {
    #[default]
    Compact,
    Tabular,
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct PField {
    /// Column offset within the source range.
    pub col: u32,
    pub name: String,
    pub sort: ItemSort,
    /// Item labels that are filtered out.
    pub hidden: HashSet<String>,
    pub group: DateGroup,
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct PValue {
    pub col: u32,
    /// Display name such as "Sum of Net".
    pub name: String,
    pub agg: Agg,
    pub show_as: ShowAs,
    /// Number format; empty means automatic (source format for sums, General for counts).
    pub num_fmt: String,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Area {
    Filters,
    Columns,
    Rows,
    Values,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Pivot {
    pub name: String,
    pub source: DataRef,
    /// Top-left cell of the report.
    pub anchor: (u32, u32),
    pub rows: Vec<PField>,
    pub cols: Vec<PField>,
    pub values: Vec<PValue>,
    pub filters: Vec<PField>,
    pub layout: PLayout,
    pub grand_rows: bool,
    pub grand_cols: bool,
    pub subtotals: bool,
    /// Cells written by the last refresh.
    pub out: Option<Range>,
}

impl Pivot {
    pub fn new(name: &str, source: DataRef, anchor: (u32, u32)) -> Self {
        Pivot { name: name.into(), source, anchor, rows: vec![], cols: vec![], values: vec![], filters: vec![], layout: PLayout::Compact, grand_rows: true, grand_cols: true, subtotals: true, out: None }
    }
    pub fn area_fields(&self, a: Area) -> Vec<String> {
        match a {
            Area::Filters => self.filters.iter().map(|f| f.name.clone()).collect(),
            Area::Columns => self.cols.iter().map(|f| f.name.clone()).collect(),
            Area::Rows => self.rows.iter().map(|f| f.name.clone()).collect(),
            Area::Values => self.values.iter().map(|f| f.name.clone()).collect(),
        }
    }
    pub fn uses(&self, col: u32) -> bool {
        self.rows.iter().chain(self.cols.iter()).chain(self.filters.iter()).any(|f| f.col == col) || self.values.iter().any(|v| v.col == col)
    }
    /// Remove every use of a source column.
    pub fn remove_col(&mut self, col: u32) {
        self.rows.retain(|f| f.col != col);
        self.cols.retain(|f| f.col != col);
        self.filters.retain(|f| f.col != col);
        self.values.retain(|f| f.col != col);
    }
    /// Add a field to an area (Excel's rules: a field may appear once in Rows/Columns/Filters,
    /// but several times in Values).
    pub fn add(&mut self, src: &SourceData, col: u32, area: Area, at: Option<usize>) {
        let name = src.headers.get(col as usize).cloned().unwrap_or_default();
        if area == Area::Values {
            let numeric = src.is_numeric(col);
            let agg = if numeric { Agg::Sum } else { Agg::Count };
            let mut vname = format!("{} of {}", agg.name(), name);
            let mut k = 2;
            while self.values.iter().any(|v| v.name == vname) {
                vname = format!("{} of {}{}", agg.name(), name, k);
                k += 1;
            }
            let v = PValue { col, name: vname, agg, show_as: ShowAs::Normal, num_fmt: String::new() };
            let at = at.unwrap_or(self.values.len()).min(self.values.len());
            self.values.insert(at, v);
            return;
        }
        // moving between label areas keeps the field's settings
        let existing = self.rows.iter().chain(self.cols.iter()).chain(self.filters.iter()).find(|f| f.col == col).cloned();
        self.rows.retain(|f| f.col != col);
        self.cols.retain(|f| f.col != col);
        self.filters.retain(|f| f.col != col);
        let f = existing.unwrap_or(PField { col, name, ..Default::default() });
        let list = match area {
            Area::Rows => &mut self.rows,
            Area::Columns => &mut self.cols,
            _ => &mut self.filters,
        };
        let at = at.unwrap_or(list.len()).min(list.len());
        list.insert(at, f);
    }
}

// ---------------------------------------------------------------------------
// Source data
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, Default)]
pub struct SourceData {
    pub headers: Vec<String>,
    /// Per record: per column (value, display text).
    pub records: Vec<Vec<(Value, String)>>,
    pub fmts: Vec<String>,
    /// Sheet row of each record (for Show Details).
    pub rows: Vec<u32>,
}

impl SourceData {
    pub fn is_numeric(&self, col: u32) -> bool {
        let mut nums = 0;
        let mut texts = 0;
        for r in &self.records {
            match r.get(col as usize).map(|x| &x.0) {
                Some(Value::Number(_)) => nums += 1,
                Some(Value::Text(t)) if !t.is_empty() => texts += 1,
                _ => {}
            }
        }
        nums > 0 && texts == 0
    }
    pub fn is_date(&self, col: u32) -> bool {
        self.is_numeric(col) && self.fmts.get(col as usize).map(|f| numfmt::is_date_format(f)).unwrap_or(false)
    }
}

/// Field names from the source's header row (duplicates get a number, as in Excel).
pub fn read_headers(wb: &Workbook, src: &DataRef) -> Result<Vec<String>, String> {
    let si = wb.sheet_index(&src.sheet).ok_or_else(|| format!("The source sheet '{}' no longer exists.", src.sheet))?;
    let r = src.range;
    let mut headers: Vec<String> = vec![];
    for c in r.c1..=r.c2 {
        let t = wb.display(si, r.r1, c).text.trim().to_string();
        if t.is_empty() {
            return Err(format!("The PivotTable field name is not valid. Column {} of the source range has no heading; every column needs one.", crate::address::col_to_letters(c)));
        }
        let mut name = t.clone();
        let mut k = 2;
        while headers.contains(&name) {
            name = format!("{}{}", t, k);
            k += 1;
        }
        headers.push(name);
    }
    Ok(headers)
}

pub fn read_source(wb: &Workbook, src: &DataRef) -> Result<SourceData, String> {
    let si = wb.sheet_index(&src.sheet).ok_or_else(|| format!("The source sheet '{}' no longer exists.", src.sheet))?;
    let sh = &wb.sheets[si];
    let r = src.range;
    if r.rows() < 2 {
        return Err("A PivotTable needs a header row and at least one row of data.".into());
    }
    let headers = read_headers(wb, src)?;
    let mut records = vec![];
    let mut rows = vec![];
    let mut fmts = vec![String::new(); headers.len()];
    for rr in r.r1 + 1..=r.r2 {
        let rec: Vec<(Value, String)> = (r.c1..=r.c2).map(|c| (sh.value(rr, c), wb.display(si, rr, c).text)).collect();
        if rec.iter().all(|(v, _)| v.is_empty()) {
            continue;
        }
        for (i, c) in (r.c1..=r.c2).enumerate() {
            if fmts[i].is_empty() && matches!(rec[i].0, Value::Number(_)) {
                fmts[i] = wb.style(sh.style_id(rr, c)).num_fmt.clone();
                if fmts[i].is_empty() {
                    fmts[i] = "General".into();
                }
            }
        }
        records.push(rec);
        rows.push(rr);
    }
    Ok(SourceData { headers, records, fmts, rows })
}

// ---------------------------------------------------------------------------
// Items
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, PartialEq)]
enum SortKey {
    Num(f64),
    Text(String),
    Blank,
}

fn cmp_key(a: &SortKey, b: &SortKey) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    match (a, b) {
        (SortKey::Num(x), SortKey::Num(y)) => x.partial_cmp(y).unwrap_or(Equal),
        (SortKey::Num(_), _) => Less,
        (_, SortKey::Num(_)) => Greater,
        (SortKey::Text(x), SortKey::Text(y)) => x.cmp(y),
        (SortKey::Text(_), SortKey::Blank) => Less,
        (SortKey::Blank, SortKey::Text(_)) => Greater,
        (SortKey::Blank, SortKey::Blank) => Equal,
    }
}

const MONTHS: [&str; 12] = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

fn item_of(v: &Value, disp: &str, group: DateGroup, is_date: bool) -> (String, SortKey) {
    match v {
        Value::Empty => ("(blank)".into(), SortKey::Blank),
        Value::Text(t) if t.is_empty() => ("(blank)".into(), SortKey::Blank),
        Value::Number(n) if is_date && group != DateGroup::None => {
            let Some((y, m, _)) = numfmt::serial_to_ymd(*n) else { return (disp.to_string(), SortKey::Num(*n)) };
            match group {
                DateGroup::Years => (y.to_string(), SortKey::Num(y as f64)),
                DateGroup::Quarters => (format!("Qtr{}", (m - 1) / 3 + 1), SortKey::Num(((m - 1) / 3) as f64)),
                DateGroup::Months => (MONTHS[(m - 1) as usize].to_string(), SortKey::Num(m as f64)),
                DateGroup::YearMonths => (format!("{} {}", MONTHS[(m - 1) as usize], y), SortKey::Num(y as f64 * 12.0 + m as f64)),
                DateGroup::Days | DateGroup::None => (numfmt::format_number(n.floor(), "dd/mm/yyyy").text, SortKey::Num(n.floor())),
            }
        }
        Value::Number(n) => (if disp.is_empty() { crate::value::number_to_string(*n) } else { disp.trim().to_string() }, SortKey::Num(*n)),
        Value::Bool(b) => ((if *b { "TRUE" } else { "FALSE" }).into(), SortKey::Text(if *b { "true" } else { "false" }.into())),
        Value::Error(e) => (e.as_str().into(), SortKey::Text(e.as_str().to_lowercase())),
        Value::Text(t) => (t.replace('\n', " ").trim().to_string(), SortKey::Text(t.to_lowercase())),
    }
}

/// Distinct items of a source column in display order (for filter lists).
pub fn field_items(src: &SourceData, f: &PField) -> Vec<String> {
    let is_date = src.is_date(f.col);
    let mut seen: HashMap<String, SortKey> = HashMap::new();
    for r in &src.records {
        let (v, t) = &r[f.col as usize];
        let (l, k) = item_of(v, t, f.group, is_date);
        seen.entry(l).or_insert(k);
    }
    let mut v: Vec<(String, SortKey)> = seen.into_iter().collect();
    v.sort_by(|a, b| cmp_key(&a.1, &b.1).then(a.0.cmp(&b.0)));
    if f.sort == ItemSort::Desc {
        v.reverse();
    }
    v.into_iter().map(|x| x.0).collect()
}

// ---------------------------------------------------------------------------
// Aggregation
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
struct Acc {
    n: usize,
    nums: usize,
    sum: f64,
    sumsq: f64,
    min: f64,
    max: f64,
    prod: f64,
}

impl Default for Acc {
    fn default() -> Self {
        Acc { n: 0, nums: 0, sum: 0.0, sumsq: 0.0, min: f64::INFINITY, max: f64::NEG_INFINITY, prod: 1.0 }
    }
}

impl Acc {
    fn add(&mut self, v: &Value) {
        if v.is_empty() {
            return;
        }
        self.n += 1;
        if let Value::Number(x) = v {
            self.nums += 1;
            self.sum += x;
            self.sumsq += x * x;
            self.min = self.min.min(*x);
            self.max = self.max.max(*x);
            self.prod *= x;
        }
    }
    fn get(&self, a: Agg) -> Value {
        let n = self.nums as f64;
        let var_s = if self.nums > 1 { Some(((self.sumsq - self.sum * self.sum / n) / (n - 1.0)).max(0.0)) } else { None };
        let var_p = if self.nums > 0 { Some(((self.sumsq - self.sum * self.sum / n) / n).max(0.0)) } else { None };
        match a {
            Agg::Sum => Value::Number(self.sum),
            Agg::Count => Value::Number(self.n as f64),
            Agg::CountNums => Value::Number(n),
            Agg::Average => if self.nums == 0 { Value::Error(XlError::Div0) } else { Value::Number(self.sum / n) },
            Agg::Max => Value::Number(if self.nums == 0 { 0.0 } else { self.max }),
            Agg::Min => Value::Number(if self.nums == 0 { 0.0 } else { self.min }),
            Agg::Product => Value::Number(if self.nums == 0 { 0.0 } else { self.prod }),
            Agg::StdDev => var_s.map(|v| Value::Number(v.sqrt())).unwrap_or(Value::Error(XlError::Div0)),
            Agg::StdDevP => var_p.map(|v| Value::Number(v.sqrt())).unwrap_or(Value::Error(XlError::Div0)),
            Agg::Var => var_s.map(Value::Number).unwrap_or(Value::Error(XlError::Div0)),
            Agg::VarP => var_p.map(Value::Number).unwrap_or(Value::Error(XlError::Div0)),
        }
    }
}

// ---------------------------------------------------------------------------
// Layout
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Role {
    Header,
    ColItem,
    RowItem { level: u8, parent: bool },
    Value,
    SubtotalLabel,
    Subtotal,
    GrandLabel,
    Grand,
    FilterName,
    FilterValue,
    Placeholder,
}

#[derive(Clone, Debug)]
pub struct OutCell {
    pub r: u32,
    pub c: u32,
    pub v: Value,
    pub role: Role,
    pub fmt: String,
}

#[derive(Clone, Debug, Default)]
pub struct PivotResult {
    pub cells: Vec<OutCell>,
    pub height: u32,
    pub width: u32,
    /// First row of the table proper (below any report filters).
    pub table_r: u32,
    pub header_rows: u32,
    pub label_cols: u32,
    /// Value cell -> (row item path, column item path) for Show Details.
    pub keys: HashMap<(u32, u32), (Vec<String>, Vec<String>)>,
}

#[derive(Clone, Debug)]
struct Node {
    label: String,
    key: SortKey,
    children: Vec<Node>,
}

type Key = (Vec<String>, Vec<String>);

fn build_tree(paths: &[(Vec<String>, Vec<SortKey>)], level: usize, fields: &[PField], prefix: &[String], total: &dyn Fn(&[String]) -> f64) -> Vec<Node> {
    if level >= fields.len() {
        return vec![];
    }
    let mut order: Vec<(String, SortKey)> = vec![];
    let mut groups: HashMap<String, Vec<(Vec<String>, Vec<SortKey>)>> = HashMap::new();
    for (p, k) in paths {
        let l = &p[level];
        if !groups.contains_key(l) {
            order.push((l.clone(), k[level].clone()));
        }
        groups.entry(l.clone()).or_default().push((p.clone(), k.clone()));
    }
    let f = &fields[level];
    match f.sort {
        ItemSort::Asc => order.sort_by(|a, b| cmp_key(&a.1, &b.1).then(a.0.cmp(&b.0))),
        ItemSort::Desc => order.sort_by(|a, b| cmp_key(&b.1, &a.1).then(b.0.cmp(&a.0))),
        ItemSort::ValueAsc | ItemSort::ValueDesc => {
            let mut t: Vec<(String, SortKey, f64)> = order
                .into_iter()
                .map(|(l, k)| {
                    let mut p = prefix.to_vec();
                    p.push(l.clone());
                    let v = total(&p);
                    (l, k, v)
                })
                .collect();
            let desc = f.sort == ItemSort::ValueDesc;
            t.sort_by(|a, b| {
                let o = a.2.partial_cmp(&b.2).unwrap_or(std::cmp::Ordering::Equal);
                (if desc { o.reverse() } else { o }).then(cmp_key(&a.1, &b.1))
            });
            order = t.into_iter().map(|(l, k, _)| (l, k)).collect();
        }
    }
    order
        .into_iter()
        .map(|(l, k)| {
            let mut p = prefix.to_vec();
            p.push(l.clone());
            let children = build_tree(&groups[&l], level + 1, fields, &p, total);
            Node { label: l, key: k, children }
        })
        .collect()
}

#[derive(Clone, Debug)]
struct ColEntry {
    path: Vec<String>,
    vi: usize,
    kind: u8, // 0 leaf, 1 subtotal, 2 grand
}

fn flatten_cols(nodes: &[Node], prefix: &[String], depth: usize, nc: usize, nv: usize, subtotals: bool, out: &mut Vec<ColEntry>) {
    for n in nodes {
        let mut p = prefix.to_vec();
        p.push(n.label.clone());
        if depth + 1 >= nc {
            for vi in 0..nv.max(1) {
                out.push(ColEntry { path: p.clone(), vi, kind: 0 });
            }
        } else {
            flatten_cols(&n.children, &p, depth + 1, nc, nv, subtotals, out);
            if subtotals {
                for vi in 0..nv.max(1) {
                    out.push(ColEntry { path: p.clone(), vi, kind: 1 });
                }
            }
        }
    }
}

fn value_fmt(p: &Pivot, src: &SourceData, vi: usize) -> String {
    let v = &p.values[vi];
    if !v.num_fmt.is_empty() {
        return v.num_fmt.clone();
    }
    if v.show_as != ShowAs::Normal {
        return "0.00%".into();
    }
    match v.agg {
        Agg::Count | Agg::CountNums => "General".into(),
        _ => {
            let f = src.fmts.get(v.col as usize).cloned().unwrap_or_default();
            if f.is_empty() || numfmt::is_date_format(&f) && !matches!(v.agg, Agg::Max | Agg::Min) { "General".into() } else { f }
        }
    }
}

/// Compute the report. Cell coordinates are relative to the pivot's anchor.
pub fn compute(p: &Pivot, src: &SourceData) -> PivotResult {
    let mut res = PivotResult::default();
    let put = |res: &mut PivotResult, r: u32, c: u32, v: Value, role: Role, fmt: &str| {
        res.height = res.height.max(r + 1);
        res.width = res.width.max(c + 1);
        res.cells.push(OutCell { r, c, v, role, fmt: fmt.to_string() });
    };
    // report filters
    let mut r0 = 0;
    for f in &p.filters {
        let items = field_items(src, f);
        let visible: Vec<&String> = items.iter().filter(|i| !f.hidden.contains(*i)).collect();
        let label = if f.hidden.is_empty() { "(All)".to_string() } else if visible.len() == 1 { visible[0].clone() } else { "(Multiple Items)".to_string() };
        put(&mut res, r0, 0, Value::Text(f.name.clone()), Role::FilterName, "");
        put(&mut res, r0, 1, Value::Text(label), Role::FilterValue, "");
        r0 += 1;
    }
    if !p.filters.is_empty() {
        r0 += 1;
    }
    res.table_r = r0;
    let (nr, nc, nv) = (p.rows.len(), p.cols.len(), p.values.len());
    if nr == 0 && nc == 0 && nv == 0 {
        put(&mut res, r0, 0, Value::Text(p.name.clone()), Role::Placeholder, "");
        put(&mut res, r0 + 1, 0, Value::Text("To build a report, choose fields from the PivotTable Field List".into()), Role::Placeholder, "");
        return res;
    }
    // per-record item labels
    let is_date: Vec<bool> = (0..src.headers.len() as u32).map(|c| src.is_date(c)).collect();
    let lab = |rec: &Vec<(Value, String)>, f: &PField| -> (String, SortKey) {
        let (v, t) = &rec[f.col as usize];
        item_of(v, t, f.group, is_date[f.col as usize])
    };
    let mut accs: HashMap<Key, Vec<Acc>> = HashMap::new();
    let mut row_paths: Vec<(Vec<String>, Vec<SortKey>)> = vec![];
    let mut col_paths: Vec<(Vec<String>, Vec<SortKey>)> = vec![];
    let mut seen_r: HashSet<Vec<String>> = HashSet::new();
    let mut seen_c: HashSet<Vec<String>> = HashSet::new();
    'rec: for rec in &src.records {
        for f in p.rows.iter().chain(p.cols.iter()).chain(p.filters.iter()) {
            if !f.hidden.is_empty() && f.hidden.contains(&lab(rec, f).0) {
                continue 'rec;
            }
        }
        let (rp, rk): (Vec<String>, Vec<SortKey>) = p.rows.iter().map(|f| lab(rec, f)).unzip();
        let (cp, ck): (Vec<String>, Vec<SortKey>) = p.cols.iter().map(|f| lab(rec, f)).unzip();
        for i in 0..=nr {
            for j in 0..=nc {
                let e = accs.entry((rp[..i].to_vec(), cp[..j].to_vec())).or_insert_with(|| vec![Acc::default(); nv]);
                for (vi, v) in p.values.iter().enumerate() {
                    e[vi].add(&rec[v.col as usize].0);
                }
            }
        }
        if seen_r.insert(rp.clone()) {
            row_paths.push((rp, rk));
        }
        if seen_c.insert(cp.clone()) {
            col_paths.push((cp, ck));
        }
    }
    let get = |rp: &[String], cp: &[String], vi: usize| -> Value {
        let Some(a) = accs.get(&(rp.to_vec(), cp.to_vec())) else { return Value::Empty };
        let v = a[vi].get(p.values[vi].agg);
        let base = |k: Key| -> Option<f64> { accs.get(&k).and_then(|a| a[vi].get(p.values[vi].agg).as_number_opt()) };
        let div = |d: Option<f64>| -> Value {
            match (v.as_number_opt(), d) {
                (Some(x), Some(d)) if d != 0.0 => Value::Number(x / d),
                (Some(_), _) => Value::Error(XlError::Div0),
                _ => v.clone(),
            }
        };
        match p.values[vi].show_as {
            ShowAs::Normal => v,
            ShowAs::PctGrand => div(base((vec![], vec![]))),
            ShowAs::PctCol => div(base((vec![], cp.to_vec()))),
            ShowAs::PctRow => div(base((rp.to_vec(), vec![]))),
        }
    };
    let total_r = |pfx: &[String]| -> f64 { if nv == 0 { 0.0 } else { accs.get(&(pfx.to_vec(), vec![])).map(|a| a[0].get(p.values[0].agg).as_number_opt().unwrap_or(0.0)).unwrap_or(0.0) } };
    let total_c = |pfx: &[String]| -> f64 { if nv == 0 { 0.0 } else { accs.get(&(vec![], pfx.to_vec())).map(|a| a[0].get(p.values[0].agg).as_number_opt().unwrap_or(0.0)).unwrap_or(0.0) } };
    let rtree = build_tree(&row_paths, 0, &p.rows, &[], &total_r);
    let ctree = build_tree(&col_paths, 0, &p.cols, &[], &total_c);
    // column entries
    let mut centries: Vec<ColEntry> = vec![];
    if nc > 0 {
        flatten_cols(&ctree, &[], 0, nc, nv, p.subtotals && nc > 1, &mut centries);
        if p.grand_cols {
            for vi in 0..nv.max(1) {
                centries.push(ColEntry { path: vec![], vi, kind: 2 });
            }
        }
    } else {
        for vi in 0..nv {
            centries.push(ColEntry { path: vec![], vi, kind: 0 });
        }
    }
    let compact = p.layout == PLayout::Compact;
    let label_cols: u32 = if nr == 0 { 1 } else if compact { 1 } else { nr as u32 };
    res.label_cols = label_cols;
    let fmts: Vec<String> = (0..nv).map(|vi| value_fmt(p, src, vi)).collect();
    // header rows
    let mut r = r0;
    if nc > 0 {
        let vname = if nv == 1 { p.values[0].name.clone() } else { String::new() };
        if !vname.is_empty() {
            put(&mut res, r, 0, Value::Text(vname), Role::Header, "");
        } else {
            put(&mut res, r, 0, Value::Empty, Role::Header, "");
        }
        put(&mut res, r, label_cols, Value::Text(if compact { "Column Labels".into() } else { p.cols.iter().map(|f| f.name.clone()).collect::<Vec<_>>().join(" / ") }), Role::Header, "");
        for c in label_cols + 1..label_cols + centries.len() as u32 {
            put(&mut res, r, c, Value::Empty, Role::Header, "");
        }
        r += 1;
        let levels = nc + usize::from(nv > 1);
        for lv in 0..levels {
            let is_value_row = nv > 1 && lv == nc;
            let last = lv + 1 == levels;
            // label part of the row
            if last {
                if nr == 0 {
                    put(&mut res, r, 0, Value::Empty, Role::Header, "");
                } else if compact {
                    put(&mut res, r, 0, Value::Text("Row Labels".into()), Role::Header, "");
                } else {
                    for (i, f) in p.rows.iter().enumerate() {
                        put(&mut res, r, i as u32, Value::Text(f.name.clone()), Role::Header, "");
                    }
                }
            } else {
                for c in 0..label_cols {
                    put(&mut res, r, c, Value::Empty, Role::Header, "");
                }
            }
            let mut prev: Option<Vec<String>> = None;
            for (k, e) in centries.iter().enumerate() {
                let c = label_cols + k as u32;
                let text = if is_value_row {
                    match e.kind {
                        2 => format!("Total {}", p.values[e.vi].name),
                        1 => format!("{} {}", e.path.last().cloned().unwrap_or_default(), p.values[e.vi].name),
                        _ => p.values[e.vi].name.clone(),
                    }
                } else {
                    match e.kind {
                        2 => if lv == 0 && e.vi == 0 { "Grand Total".into() } else { String::new() },
                        1 => if lv + 1 == e.path.len() && e.vi == 0 { format!("{} Total", e.path.last().unwrap()) } else { String::new() },
                        _ => {
                            let pfx = e.path[..=lv.min(e.path.len() - 1)].to_vec();
                            let show = prev.as_ref() != Some(&pfx) && lv < e.path.len();
                            prev = Some(pfx);
                            if show { e.path[lv].clone() } else { String::new() }
                        }
                    }
                };
                if e.kind != 0 {
                    prev = None;
                }
                put(&mut res, r, c, if text.is_empty() { Value::Empty } else { Value::Text(text) }, Role::ColItem, "");
            }
            r += 1;
        }
    } else {
        if nr == 0 {
            put(&mut res, r, 0, Value::Empty, Role::Header, "");
        } else if compact {
            put(&mut res, r, 0, Value::Text("Row Labels".into()), Role::Header, "");
        } else {
            for (i, f) in p.rows.iter().enumerate() {
                put(&mut res, r, i as u32, Value::Text(f.name.clone()), Role::Header, "");
            }
        }
        for (k, e) in centries.iter().enumerate() {
            put(&mut res, r, label_cols + k as u32, Value::Text(p.values[e.vi].name.clone()), Role::Header, "");
        }
        r += 1;
    }
    res.header_rows = r - r0;
    // body
    let write_values = |res: &mut PivotResult, r: u32, rp: &[String], role: Role| {
        for (k, e) in centries.iter().enumerate() {
            if nv == 0 {
                continue;
            }
            let c = label_cols + k as u32;
            let v = get(rp, &e.path, e.vi);
            res.height = res.height.max(r + 1);
            res.width = res.width.max(c + 1);
            res.cells.push(OutCell { r, c, v, role, fmt: fmts[e.vi].clone() });
            res.keys.insert((r, c), (rp.to_vec(), e.path.clone()));
        }
    };
    if nr == 0 {
        put(&mut res, r, 0, Value::Text("Total".into()), Role::GrandLabel, "");
        write_values(&mut res, r, &[], Role::Grand);
        r += 1;
    } else {
        fn walk(nodes: &[Node], prefix: &[String], depth: usize, p: &Pivot, r: &mut u32, res: &mut PivotResult, emit: &mut dyn FnMut(&mut PivotResult, u32, &[String], Role), put_label: &mut dyn FnMut(&mut PivotResult, u32, u32, String, Role)) {
            let nr = p.rows.len();
            let compact = p.layout == PLayout::Compact;
            for (ni, n) in nodes.iter().enumerate() {
                let mut path = prefix.to_vec();
                path.push(n.label.clone());
                let leaf = depth + 1 >= nr;
                if compact {
                    put_label(res, *r, 0, n.label.clone(), Role::RowItem { level: depth as u8, parent: !leaf });
                    if leaf || p.subtotals {
                        emit(res, *r, &path, if leaf { Role::Value } else { Role::Subtotal });
                    }
                    *r += 1;
                    if !leaf {
                        walk(&n.children, &path, depth + 1, p, r, res, emit, put_label);
                    }
                } else {
                    if leaf {
                        put_label(res, *r, depth as u32, n.label.clone(), Role::RowItem { level: depth as u8, parent: false });
                        emit(res, *r, &path, Role::Value);
                        *r += 1;
                    } else {
                        put_label(res, *r, depth as u32, n.label.clone(), Role::RowItem { level: depth as u8, parent: true });
                        walk(&n.children, &path, depth + 1, p, r, res, emit, put_label);
                        if p.subtotals {
                            put_label(res, *r, depth as u32, format!("{} Total", n.label), Role::SubtotalLabel);
                            emit(res, *r, &path, Role::Subtotal);
                            *r += 1;
                        }
                    }
                }
                let _ = ni;
            }
        }
        let mut emit = |res: &mut PivotResult, r: u32, rp: &[String], role: Role| write_values(res, r, rp, role);
        let mut put_label = |res: &mut PivotResult, r: u32, c: u32, t: String, role: Role| {
            res.height = res.height.max(r + 1);
            res.width = res.width.max(c + 1);
            res.cells.push(OutCell { r, c, v: Value::Text(t), role, fmt: String::new() });
        };
        walk(&rtree, &[], 0, p, &mut r, &mut res, &mut emit, &mut put_label);
        if p.grand_rows {
            put(&mut res, r, 0, Value::Text("Grand Total".into()), Role::GrandLabel, "");
            for c in 1..label_cols {
                put(&mut res, r, c, Value::Empty, Role::GrandLabel, "");
            }
            write_values(&mut res, r, &[], Role::Grand);
            r += 1;
        }
    }
    res.height = res.height.max(r);
    let _ = ctree.iter().map(|n| &n.key).count();
    res
}

/// What a PivotChart plots: one category per innermost row item, one series per innermost
/// column item (or per value field), leaving out subtotals and grand totals.
pub fn chart_series(p: &Pivot, res: &PivotResult) -> crate::chart::PivotSeries {
    let (nr, nc, nv) = (p.rows.len(), p.cols.len(), p.values.len());
    let mut out = crate::chart::PivotSeries::default();
    if nv == 0 {
        return out;
    }
    let vals: HashMap<(u32, u32), &Value> = res.cells.iter().map(|c| ((c.r, c.c), &c.v)).collect();
    let mut rows: Vec<u32> = vec![];
    let mut cols: Vec<u32> = vec![];
    for ((r, c), (rp, cp)) in &res.keys {
        if rp.len() == nr && cp.len() == nc {
            if !rows.contains(r) {
                rows.push(*r);
            }
            if !cols.contains(c) {
                cols.push(*c);
            }
        }
    }
    rows.sort();
    cols.sort();
    // with no row fields the single body row is a grand total; keep it as one category
    for r in &rows {
        let label = cols.iter().find_map(|c| res.keys.get(&(*r, *c))).map(|(rp, _)| rp.join(" - ")).unwrap_or_default();
        out.cats.push(if label.is_empty() { "Total".into() } else { label });
    }
    for c in &cols {
        let k = (c - res.label_cols) as usize;
        let vi = k % nv;
        let cp = rows.iter().find_map(|r| res.keys.get(&(*r, *c))).map(|(_, cp)| cp.clone()).unwrap_or_default();
        let name = if cp.is_empty() { p.values[vi].name.clone() } else if nv > 1 { format!("{} - {}", cp.join(" - "), p.values[vi].name) } else { cp.join(" - ") };
        let data = rows.iter().map(|r| vals.get(&(*r, *c)).and_then(|v| v.as_number_opt())).collect();
        out.series.push((name, data));
    }
    out.fmt = res.cells.iter().find(|c| c.role == Role::Value && !c.fmt.is_empty()).map(|c| c.fmt.clone()).unwrap_or_default();
    out
}

/// Records behind a value cell (Show Details / double-click).
pub fn detail_rows(p: &Pivot, src: &SourceData, rp: &[String], cp: &[String]) -> Vec<usize> {
    let is_date: Vec<bool> = (0..src.headers.len() as u32).map(|c| src.is_date(c)).collect();
    let lab = |rec: &Vec<(Value, String)>, f: &PField| -> String {
        let (v, t) = &rec[f.col as usize];
        item_of(v, t, f.group, is_date[f.col as usize]).0
    };
    let mut out = vec![];
    'rec: for (i, rec) in src.records.iter().enumerate() {
        for f in p.rows.iter().chain(p.cols.iter()).chain(p.filters.iter()) {
            if !f.hidden.is_empty() && f.hidden.contains(&lab(rec, f)) {
                continue 'rec;
            }
        }
        for (k, item) in rp.iter().enumerate() {
            if lab(rec, &p.rows[k]) != *item {
                continue 'rec;
            }
        }
        for (k, item) in cp.iter().enumerate() {
            if lab(rec, &p.cols[k]) != *item {
                continue 'rec;
            }
        }
        out.push(i);
    }
    out
}

// ---------------------------------------------------------------------------
// Persistence (a compact text form, stored in the workbook's custom properties)
// ---------------------------------------------------------------------------

fn esc(s: &str) -> String {
    let mut o = String::new();
    for ch in s.chars() {
        match ch {
            '%' | ';' | '|' | ',' | '=' | '\n' | '~' => o.push_str(&format!("%{:02X}", ch as u32)),
            _ => o.push(ch),
        }
    }
    o
}

fn unesc(s: &str) -> String {
    let mut o = String::new();
    let b: Vec<char> = s.chars().collect();
    let mut i = 0;
    while i < b.len() {
        if b[i] == '%' && i + 2 < b.len() {
            let h: String = b[i + 1..i + 3].iter().collect();
            if let Ok(n) = u32::from_str_radix(&h, 16) {
                if let Some(c) = char::from_u32(n) {
                    o.push(c);
                    i += 3;
                    continue;
                }
            }
        }
        o.push(b[i]);
        i += 1;
    }
    o
}

fn enum_idx<T: PartialEq + Copy>(all: &[T], v: T) -> usize {
    all.iter().position(|x| *x == v).unwrap_or(0)
}

fn field_str(f: &PField) -> String {
    let mut hidden: Vec<&String> = f.hidden.iter().collect();
    hidden.sort();
    format!("{},{},{},{},{}", f.col, esc(&f.name), enum_idx(&ItemSort::ALL, f.sort), enum_idx(&DateGroup::ALL, f.group), hidden.iter().map(|h| esc(h)).collect::<Vec<_>>().join("~"))
}

fn field_parse(s: &str) -> Option<PField> {
    let p: Vec<&str> = s.split(',').collect();
    if p.len() < 5 {
        return None;
    }
    Some(PField {
        col: p[0].parse().ok()?,
        name: unesc(p[1]),
        sort: *ItemSort::ALL.get(p[2].parse::<usize>().ok()?)?,
        group: *DateGroup::ALL.get(p[3].parse::<usize>().ok()?)?,
        hidden: if p[4].is_empty() { HashSet::new() } else { p[4].split('~').map(unesc).collect() },
    })
}

/// Serialise a pivot (with the sheet it lives on) to one line.
pub fn to_string(sheet: &str, p: &Pivot) -> String {
    let list = |v: &[PField]| v.iter().map(field_str).collect::<Vec<_>>().join("|");
    let vals = p.values.iter().map(|v| format!("{},{},{},{},{}", v.col, esc(&v.name), enum_idx(&Agg::ALL, v.agg), enum_idx(&ShowAs::ALL, v.show_as), esc(&v.num_fmt))).collect::<Vec<_>>().join("|");
    let out = p.out.map(|r| r.to_a1()).unwrap_or_default();
    format!(
        "v=1;sheet={};name={};src={};at={},{};rows={};cols={};vals={};filt={};lay={};gr={};gc={};sub={};out={}",
        esc(sheet),
        esc(&p.name),
        esc(&p.source.to_formula()),
        p.anchor.0,
        p.anchor.1,
        list(&p.rows),
        list(&p.cols),
        vals,
        list(&p.filters),
        if p.layout == PLayout::Tabular { 1 } else { 0 },
        p.grand_rows as u8,
        p.grand_cols as u8,
        p.subtotals as u8,
        out
    )
}

pub fn from_string(s: &str) -> Option<(String, Pivot)> {
    let mut kv: HashMap<&str, &str> = HashMap::new();
    for part in s.split(';') {
        if let Some((k, v)) = part.split_once('=') {
            kv.insert(k, v);
        }
    }
    let list = |k: &str| -> Vec<PField> { kv.get(k).filter(|s| !s.is_empty()).map(|s| s.split('|').filter_map(field_parse).collect()).unwrap_or_default() };
    let (a, b) = kv.get("at")?.split_once(',')?;
    let source = DataRef::parse(&unesc(kv.get("src")?))?;
    let mut p = Pivot::new(&unesc(kv.get("name")?), source, (a.parse().ok()?, b.parse().ok()?));
    p.rows = list("rows");
    p.cols = list("cols");
    p.filters = list("filt");
    p.values = kv
        .get("vals")
        .filter(|s| !s.is_empty())
        .map(|s| {
            s.split('|')
                .filter_map(|v| {
                    let q: Vec<&str> = v.split(',').collect();
                    if q.len() < 5 {
                        return None;
                    }
                    Some(PValue { col: q[0].parse().ok()?, name: unesc(q[1]), agg: *Agg::ALL.get(q[2].parse::<usize>().ok()?)?, show_as: *ShowAs::ALL.get(q[3].parse::<usize>().ok()?)?, num_fmt: unesc(q[4]) })
                })
                .collect()
        })
        .unwrap_or_default();
    p.layout = if kv.get("lay") == Some(&"1") { PLayout::Tabular } else { PLayout::Compact };
    p.grand_rows = kv.get("gr") != Some(&"0");
    p.grand_cols = kv.get("gc") != Some(&"0");
    p.subtotals = kv.get("sub") != Some(&"0");
    p.out = kv.get("out").and_then(|s| crate::address::parse_range(s));
    Some((unesc(kv.get("sheet")?), p))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn wb() -> Workbook {
        let mut wb = Workbook::new();
        let rows = [
            ["Date", "Account", "Dept", "Net"],
            ["01/01/2024", "Rent", "Finance", "100"],
            ["15/01/2024", "Travel", "Sales", "50"],
            ["02/02/2024", "Rent", "Finance", "100"],
            ["03/02/2024", "Travel", "Ops", "30"],
            ["04/04/2024", "Software", "Sales", "80"],
        ];
        for (r, row) in rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                wb.set_input(0, r as u32, c as u32, v);
            }
        }
        wb
    }

    fn cell(res: &PivotResult, r: u32, c: u32) -> Value {
        res.cells.iter().rev().find(|x| x.r == r && x.c == c).map(|x| x.v.clone()).unwrap_or(Value::Empty)
    }

    fn setup() -> (SourceData, Pivot) {
        let wb = wb();
        let dr = DataRef::new("Sheet1", Range::new(0, 0, 5, 3));
        let src = read_source(&wb, &dr).unwrap();
        (src, Pivot::new("PivotTable1", dr, (0, 0)))
    }

    #[test]
    fn simple_sum_by_account() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        assert_eq!(p.values[0].name, "Sum of Net");
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 0, 0), Value::Text("Row Labels".into()));
        assert_eq!(cell(&res, 0, 1), Value::Text("Sum of Net".into()));
        assert_eq!(cell(&res, 1, 0), Value::Text("Rent".into()));
        assert_eq!(cell(&res, 1, 1), Value::Number(200.0));
        assert_eq!(cell(&res, 2, 0), Value::Text("Software".into()));
        assert_eq!(cell(&res, 3, 1), Value::Number(80.0));
        assert_eq!(cell(&res, 4, 0), Value::Text("Grand Total".into()));
        assert_eq!(cell(&res, 4, 1), Value::Number(360.0));
    }

    #[test]
    fn columns_and_grand_totals() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 2, Area::Columns, None);
        p.add(&src, 3, Area::Values, None);
        let res = compute(&p, &src);
        // header: Sum of Net | Column Labels ; Row Labels | Finance | Ops | Sales | Grand Total
        assert_eq!(cell(&res, 0, 1), Value::Text("Column Labels".into()));
        assert_eq!(cell(&res, 1, 1), Value::Text("Finance".into()));
        assert_eq!(cell(&res, 1, 4), Value::Text("Grand Total".into()));
        // Travel row: Ops 30, Sales 50, total 80
        assert_eq!(cell(&res, 4, 0), Value::Text("Travel".into()));
        assert_eq!(cell(&res, 4, 2), Value::Number(30.0));
        assert_eq!(cell(&res, 4, 3), Value::Number(50.0));
        assert_eq!(cell(&res, 4, 4), Value::Number(80.0));
        assert_eq!(cell(&res, 4, 1), Value::Empty);
        assert_eq!(cell(&res, 5, 4), Value::Number(360.0));
    }

    #[test]
    fn date_grouping_and_filters() {
        let (src, mut p) = setup();
        p.add(&src, 0, Area::Rows, None);
        p.rows[0].group = DateGroup::Months;
        p.add(&src, 3, Area::Values, None);
        p.add(&src, 2, Area::Filters, None);
        p.filters[0].hidden.insert("Sales".into());
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 0, 1), Value::Text("(Multiple Items)".into()));
        assert_eq!(res.table_r, 2);
        assert_eq!(cell(&res, 3, 0), Value::Text("Jan".into()));
        assert_eq!(cell(&res, 3, 1), Value::Number(100.0));
        assert_eq!(cell(&res, 4, 0), Value::Text("Feb".into()));
        assert_eq!(cell(&res, 4, 1), Value::Number(130.0));
        assert_eq!(cell(&res, 5, 0), Value::Text("Grand Total".into()));
    }

    #[test]
    fn tabular_subtotals_and_show_as() {
        let (src, mut p) = setup();
        p.layout = PLayout::Tabular;
        p.add(&src, 2, Area::Rows, None);
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        p.values[0].show_as = ShowAs::PctGrand;
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 0, 0), Value::Text("Dept".into()));
        assert_eq!(cell(&res, 0, 1), Value::Text("Account".into()));
        assert_eq!(cell(&res, 1, 0), Value::Text("Finance".into()));
        assert_eq!(cell(&res, 1, 1), Value::Text("Rent".into()));
        assert_eq!(cell(&res, 2, 0), Value::Text("Finance Total".into()));
        if let Value::Number(n) = cell(&res, 2, 2) {
            assert!((n - 200.0 / 360.0).abs() < 1e-9);
        } else {
            panic!()
        }
        let keys = res.keys.get(&(1, 2)).unwrap();
        assert_eq!(detail_rows(&p, &src, &keys.0, &keys.1).len(), 2);
    }

    #[test]
    fn sort_by_value_and_counts() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        p.add(&src, 1, Area::Values, None);
        assert_eq!(p.values[1].agg, Agg::Count);
        p.rows[0].sort = ItemSort::ValueDesc;
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 1, 0), Value::Text("Rent".into()));
        assert_eq!(cell(&res, 2, 0), Value::Text("Software".into()));
        assert_eq!(cell(&res, 2, 2), Value::Number(1.0));
    }

    #[test]
    fn pivot_chart_uses_leaf_rows() {
        let (src, mut p) = setup();
        p.add(&src, 2, Area::Rows, None);
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        let res = compute(&p, &src);
        let cs = chart_series(&p, &res);
        assert_eq!(cs.cats, vec!["Finance - Rent", "Ops - Travel", "Sales - Software", "Sales - Travel"]);
        assert_eq!(cs.series.len(), 1);
        assert_eq!(cs.series[0].1, vec![Some(200.0), Some(30.0), Some(80.0), Some(50.0)]);
        p.add(&src, 2, Area::Columns, None);
        let res = compute(&p, &src);
        let cs = chart_series(&p, &res);
        assert_eq!(cs.series.iter().map(|s| s.0.clone()).collect::<Vec<_>>(), vec!["Finance", "Ops", "Sales"]);
    }

    #[test]
    fn persistence_round_trip() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 2, Area::Filters, None);
        p.filters[0].hidden.insert("Sales; ops|x".into());
        p.add(&src, 3, Area::Values, None);
        p.values[0].num_fmt = "#,##0.00;[Red]-#,##0.00".into();
        p.layout = PLayout::Tabular;
        p.out = Some(Range::new(0, 0, 5, 2));
        let s = to_string("Pivot Sheet", &p);
        let (sh, q) = from_string(&s).unwrap();
        assert_eq!(sh, "Pivot Sheet");
        assert_eq!(q, p);
    }
}
