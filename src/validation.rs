//! Data validation (Excel's Data > Data Validation): rules on what may be typed into cells,
//! an input message shown when such a cell is selected, and an error alert for entries
//! that break the rule.

use crate::address::Range;
use crate::value::{Value, parse_number_text};
use crate::workbook::Workbook;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum DvKind {
    #[default]
    Any,
    Whole,
    Decimal,
    List,
    Date,
    Time,
    TextLength,
    Custom,
}

impl DvKind {
    pub const ALL: [DvKind; 8] = [DvKind::Any, DvKind::Whole, DvKind::Decimal, DvKind::List, DvKind::Date, DvKind::Time, DvKind::TextLength, DvKind::Custom];
    pub fn label(&self) -> &'static str {
        match self {
            DvKind::Any => "Any value",
            DvKind::Whole => "Whole number",
            DvKind::Decimal => "Decimal",
            DvKind::List => "List",
            DvKind::Date => "Date",
            DvKind::Time => "Time",
            DvKind::TextLength => "Text length",
            DvKind::Custom => "Custom",
        }
    }
    pub fn xlsx(&self) -> &'static str {
        match self {
            DvKind::Any => "none",
            DvKind::Whole => "whole",
            DvKind::Decimal => "decimal",
            DvKind::List => "list",
            DvKind::Date => "date",
            DvKind::Time => "time",
            DvKind::TextLength => "textLength",
            DvKind::Custom => "custom",
        }
    }
    pub fn from_xlsx(s: &str) -> DvKind {
        DvKind::ALL.into_iter().find(|k| k.xlsx() == s).unwrap_or(DvKind::Any)
    }
    /// Rules compared against limits (with a Data operator).
    pub fn has_op(&self) -> bool {
        matches!(self, DvKind::Whole | DvKind::Decimal | DvKind::Date | DvKind::Time | DvKind::TextLength)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum DvOp {
    #[default]
    Between,
    NotBetween,
    Equal,
    NotEqual,
    Greater,
    Less,
    GreaterEq,
    LessEq,
}

impl DvOp {
    pub const ALL: [DvOp; 8] = [DvOp::Between, DvOp::NotBetween, DvOp::Equal, DvOp::NotEqual, DvOp::Greater, DvOp::Less, DvOp::GreaterEq, DvOp::LessEq];
    pub fn label(&self) -> &'static str {
        match self {
            DvOp::Between => "between",
            DvOp::NotBetween => "not between",
            DvOp::Equal => "equal to",
            DvOp::NotEqual => "not equal to",
            DvOp::Greater => "greater than",
            DvOp::Less => "less than",
            DvOp::GreaterEq => "greater than or equal to",
            DvOp::LessEq => "less than or equal to",
        }
    }
    pub fn xlsx(&self) -> &'static str {
        match self {
            DvOp::Between => "between",
            DvOp::NotBetween => "notBetween",
            DvOp::Equal => "equal",
            DvOp::NotEqual => "notEqual",
            DvOp::Greater => "greaterThan",
            DvOp::Less => "lessThan",
            DvOp::GreaterEq => "greaterThanOrEqual",
            DvOp::LessEq => "lessThanOrEqual",
        }
    }
    pub fn from_xlsx(s: &str) -> DvOp {
        DvOp::ALL.into_iter().find(|k| k.xlsx() == s).unwrap_or(DvOp::Between)
    }
    pub fn two_values(&self) -> bool {
        matches!(self, DvOp::Between | DvOp::NotBetween)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum DvAlert {
    #[default]
    Stop,
    Warning,
    Information,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Validation {
    pub ranges: Vec<Range>,
    pub kind: DvKind,
    pub op: DvOp,
    /// Minimum / value / list source / formula: as typed (a formula starts with '=').
    /// Relative references are relative to the top-left cell of the first range.
    pub f1: String,
    /// Maximum (between / not between).
    pub f2: String,
    pub ignore_blank: bool,
    pub dropdown: bool,
    pub show_input: bool,
    pub input_title: String,
    pub input_msg: String,
    pub show_error: bool,
    pub alert: DvAlert,
    pub error_title: String,
    pub error_msg: String,
}

impl Default for Validation {
    fn default() -> Self {
        Validation {
            ranges: vec![],
            kind: DvKind::Any,
            op: DvOp::Between,
            f1: String::new(),
            f2: String::new(),
            ignore_blank: true,
            dropdown: true,
            show_input: true,
            input_title: String::new(),
            input_msg: String::new(),
            show_error: true,
            alert: DvAlert::Stop,
            error_title: String::new(),
            error_msg: String::new(),
        }
    }
}

/// Parts of `a` not covered by `b` (at most four rectangles).
pub fn subtract(a: Range, b: Range) -> Vec<Range> {
    let Some(i) = a.intersect(&b) else { return vec![a] };
    let mut out = Vec::new();
    if i.r1 > a.r1 {
        out.push(Range::new(a.r1, a.c1, i.r1 - 1, a.c2));
    }
    if i.r2 < a.r2 {
        out.push(Range::new(i.r2 + 1, a.c1, a.r2, a.c2));
    }
    if i.c1 > a.c1 {
        out.push(Range::new(i.r1, a.c1, i.r2, i.c1 - 1));
    }
    if i.c2 < a.c2 {
        out.push(Range::new(i.r1, i.c2 + 1, i.r2, a.c2));
    }
    out
}

fn as_text(v: &Value) -> String {
    match v {
        Value::Text(t) => t.clone(),
        Value::Empty => String::new(),
        v => v.display_raw(),
    }
}

impl Validation {
    pub fn contains(&self, r: u32, c: u32) -> bool {
        self.ranges.iter().any(|g| g.contains(r, c))
    }

    fn anchor(&self) -> (u32, u32) {
        self.ranges.first().map(|g| (g.r1, g.c1)).unwrap_or((0, 0))
    }

    /// A rule formula as it applies to cell (r, c).
    fn formula_for(&self, f: &str, r: u32, c: u32) -> String {
        let (ar, ac) = self.anchor();
        crate::formula::refs::shift_formula(f.strip_prefix('=').unwrap_or(f), r as i64 - ar as i64, c as i64 - ac as i64)
    }

    /// The value of a limit for cell (r, c).
    fn limit(&self, wb: &Workbook, si: usize, r: u32, c: u32, text: &str) -> Option<f64> {
        let t = text.trim();
        if t.is_empty() {
            return None;
        }
        if t.starts_with('=') {
            return match crate::formula::eval::eval_formula_at(wb, si, r, c, &self.formula_for(t, r, c)) {
                Value::Number(n) => Some(n),
                Value::Bool(b) => Some(if b { 1.0 } else { 0.0 }),
                _ => None,
            };
        }
        parse_number_text(t).map(|x| x.0)
    }

    /// The choices of a List rule for cell (r, c).
    pub fn list_items(&self, wb: &Workbook, si: usize, r: u32, c: u32) -> Vec<Value> {
        let src = self.f1.trim();
        if let Some(f) = src.strip_prefix('=') {
            let f = self.formula_for(&format!("={}", f), r, c);
            return crate::formula::eval::eval_formula_values_at(wb, si, r, c, &f).into_iter().filter(|v| !v.is_empty()).collect();
        }
        src.split(',')
            .map(|s| s.trim())
            .filter(|s| !s.is_empty())
            .map(|s| match parse_number_text(s) {
                Some((n, _)) if !s.chars().any(|ch| ch.is_alphabetic()) => Value::Number(n),
                _ => Value::Text(s.to_string()),
            })
            .collect()
    }

    /// Does `v` (about to go into cell (r, c)) meet the rule?
    pub fn check(&self, wb: &Workbook, si: usize, r: u32, c: u32, v: &Value) -> bool {
        let blank = matches!(v, Value::Empty) || matches!(v, Value::Text(t) if t.is_empty());
        if blank {
            return self.ignore_blank || self.kind == DvKind::Any;
        }
        let cmp = |x: f64| -> bool {
            let a = self.limit(wb, si, r, c, &self.f1);
            let b = self.limit(wb, si, r, c, &self.f2);
            match (self.op, a, b) {
                (DvOp::Between, Some(a), Some(b)) => x >= a.min(b) && x <= a.max(b),
                (DvOp::NotBetween, Some(a), Some(b)) => x < a.min(b) || x > a.max(b),
                (DvOp::Equal, Some(a), _) => x == a,
                (DvOp::NotEqual, Some(a), _) => x != a,
                (DvOp::Greater, Some(a), _) => x > a,
                (DvOp::Less, Some(a), _) => x < a,
                (DvOp::GreaterEq, Some(a), _) => x >= a,
                (DvOp::LessEq, Some(a), _) => x <= a,
                _ => false,
            }
        };
        match self.kind {
            DvKind::Any => true,
            DvKind::Whole => matches!(v, Value::Number(n) if n.fract() == 0.0 && cmp(*n)),
            DvKind::Decimal | DvKind::Date => matches!(v, Value::Number(n) if cmp(*n)),
            DvKind::Time => matches!(v, Value::Number(n) if cmp(if *n >= 1.0 && n.fract() == 0.0 { *n } else { n.fract() })),
            DvKind::TextLength => cmp(as_text(v).chars().count() as f64),
            DvKind::List => {
                let t = as_text(v).to_lowercase();
                self.list_items(wb, si, r, c).iter().any(|it| match (it, v) {
                    (Value::Number(a), Value::Number(b)) => a == b,
                    _ => as_text(it).to_lowercase() == t,
                })
            }
            DvKind::Custom => match {
                // judged with the new entry in place (copies of a workbook share their cells)
                let mut w2 = wb.clone();
                let cell = w2.sheets[si].cells.entry_or_default((r, c));
                cell.value = v.clone();
                cell.formula = None;
                cell.ast = None;
                crate::formula::eval::eval_formula_at(&w2, si, r, c, &self.formula_for(&self.f1, r, c))
            } {
                Value::Bool(b) => b,
                Value::Number(n) => n != 0.0,
                _ => false,
            },
        }
    }

    /// Excel's default error message for this rule.
    pub fn default_error(&self) -> String {
        match self.kind {
            DvKind::List => "This value doesn't match the data validation restrictions defined for this cell. Choose a value from the list.".into(),
            _ => "This value doesn't match the data validation restrictions defined for this cell.".into(),
        }
    }
}

impl crate::workbook::Sheet {
    /// The validation rule covering a cell.
    pub fn validation_at(&self, r: u32, c: u32) -> Option<&Validation> {
        self.validations.iter().find(|v| v.contains(r, c))
    }

    /// Give `areas` the rule `v` (None clears them), taking them out of any other rule.
    pub fn set_validation(&mut self, areas: &[Range], v: Option<Validation>) {
        for old in self.validations.iter_mut() {
            let mut rs = old.ranges.clone();
            for a in areas {
                rs = rs.into_iter().flat_map(|g| subtract(g, *a)).collect();
            }
            if rs != old.ranges {
                // keep relative formulas pointing at the same cells from the new top-left cell
                let (ar, ac) = old.anchor();
                if let Some(first) = rs.first() {
                    let (dr, dc) = (ar as i64 - first.r1 as i64, ac as i64 - first.c1 as i64);
                    for f in [&mut old.f1, &mut old.f2] {
                        if f.starts_with('=') {
                            *f = format!("={}", crate::formula::refs::shift_formula(&f[1..], -dr, -dc));
                        }
                    }
                }
                old.ranges = rs;
            }
        }
        self.validations.retain(|v| !v.ranges.is_empty());
        if let Some(mut v) = v {
            if v.kind != DvKind::Any || v.show_input && (!v.input_title.is_empty() || !v.input_msg.is_empty()) {
                v.ranges = areas.to_vec();
                self.validations.push(v);
            }
        }
    }
}

/// Cells on a sheet whose contents break their validation rule (for Circle Invalid Data).
pub fn invalid_cells(wb: &Workbook, si: usize, limit: usize) -> Vec<(u32, u32)> {
    let sh = &wb.sheets[si];
    let (mr, mc) = sh.data_extent();
    let mut out = Vec::new();
    for v in &sh.validations {
        if v.kind == DvKind::Any {
            continue;
        }
        for g in &v.ranges {
            let (r2, c2) = (g.r2.min(mr.saturating_sub(1)), g.c2.min(mc.saturating_sub(1)));
            if g.r1 > r2 || g.c1 > c2 {
                continue;
            }
            for r in g.r1..=r2 {
                let cells: Vec<u32> = sh.row_cells(r, g.c1, c2).map(|((_, c), _)| *c).collect();
                for c in cells {
                    let val = sh.value_ref(r, c).cloned().unwrap_or(Value::Empty);
                    if !v.check(wb, si, r, c, &val) {
                        out.push((r, c));
                        if out.len() >= limit {
                            return out;
                        }
                    }
                }
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rules() {
        let mut wb = Workbook::new();
        wb.set_input(0, 0, 5, "Red");
        wb.set_input(0, 1, 5, "Green");
        wb.set_input(0, 2, 5, "10");
        wb.recalc();
        let a1 = |kind, op, f1: &str, f2: &str| Validation { ranges: vec![Range::new(0, 0, 9, 0)], kind, op, f1: f1.into(), f2: f2.into(), ..Default::default() };
        let whole = a1(DvKind::Whole, DvOp::Between, "1", "10");
        assert!(whole.check(&wb, 0, 3, 0, &Value::Number(5.0)));
        assert!(!whole.check(&wb, 0, 3, 0, &Value::Number(5.5)));
        assert!(!whole.check(&wb, 0, 3, 0, &Value::Number(11.0)));
        assert!(!whole.check(&wb, 0, 3, 0, &Value::Text("x".into())));
        assert!(whole.check(&wb, 0, 3, 0, &Value::Empty));
        // limit from a cell
        let dec = a1(DvKind::Decimal, DvOp::LessEq, "=$F$3", "");
        assert!(dec.check(&wb, 0, 0, 0, &Value::Number(9.5)));
        assert!(!dec.check(&wb, 0, 0, 0, &Value::Number(10.5)));
        let list = a1(DvKind::List, DvOp::Between, "Yes, No,Maybe", "");
        assert!(list.check(&wb, 0, 0, 0, &Value::Text("no".into())));
        assert!(!list.check(&wb, 0, 0, 0, &Value::Text("Perhaps".into())));
        let rlist = a1(DvKind::List, DvOp::Between, "=$F$1:$F$2", "");
        assert_eq!(rlist.list_items(&wb, 0, 0, 0), vec![Value::Text("Red".into()), Value::Text("Green".into())]);
        assert!(rlist.check(&wb, 0, 4, 0, &Value::Text("green".into())));
        let len = a1(DvKind::TextLength, DvOp::LessEq, "3", "");
        assert!(len.check(&wb, 0, 0, 0, &Value::Text("abc".into())));
        assert!(!len.check(&wb, 0, 0, 0, &Value::Text("abcd".into())));
        // custom with a relative reference: A(n) must be greater than F(n)
        let custom = a1(DvKind::Custom, DvOp::Between, "=A1>F1", "");
        wb.set_input(0, 2, 0, "11");
        wb.recalc();
        assert!(custom.check(&wb, 0, 2, 0, &Value::Number(11.0)));
        assert!(!custom.check(&wb, 0, 2, 0, &Value::Number(9.0)));
        let date = a1(DvKind::Date, DvOp::GreaterEq, "01/01/2024", "");
        assert!(date.check(&wb, 0, 0, 0, &Value::Number(45300.0)));
        assert!(!date.check(&wb, 0, 0, 0, &Value::Number(45000.0)));
    }

    #[test]
    fn set_and_invalid() {
        let mut wb = Workbook::new();
        let v = Validation { kind: DvKind::Whole, op: DvOp::Greater, f1: "0".into(), ..Default::default() };
        wb.sheets[0].set_validation(&[Range::new(0, 0, 9, 1)], Some(v));
        wb.sheets[0].set_validation(&[Range::new(4, 0, 4, 1)], None);
        assert_eq!(wb.sheets[0].validations[0].ranges.len(), 2);
        assert!(wb.sheets[0].validation_at(4, 0).is_none());
        assert!(wb.sheets[0].validation_at(5, 1).is_some());
        wb.set_input(0, 0, 0, "5");
        wb.set_input(0, 1, 0, "-1");
        wb.set_input(0, 2, 1, "abc");
        wb.recalc();
        assert_eq!(invalid_cells(&wb, 0, 100), vec![(1, 0), (2, 1)]);
    }
}
