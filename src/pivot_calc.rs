//! What a PivotTable works out beyond adding up its source: calculated fields, and the filters
//! that go by an item's label, its date or its figures.

use crate::formula::eval::Evaluator;
use crate::formula::parser::{Expr, parse};
use crate::numfmt::serial_to_naive;
use crate::value::{Value, XlError, parse_number_text};
use crate::workbook::Workbook;
use chrono::{Datelike, Duration, NaiveDate};
use std::collections::HashSet;

/// A field worked out from the totals of others, as Excel does: `=Net/Units` in a group is the
/// group's total Net over its total Units.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct CalcField {
    pub name: String,
    /// Without the equals sign.
    pub formula: String,
}

/// Calculated fields count as columns numbered from here, after any a source can have.
pub const CALC: u32 = 1 << 20;

pub struct Compiled {
    ast: Expr,
    /// The columns its placeholders stand for.
    uses: Vec<u32>,
    /// The formula with every field's name as Excel writes it.
    pub text: String,
    /// The same with a mark for each of them.
    marked: String,
}

const MARK: &str = "_PF";

fn plain_name(n: &str) -> bool {
    n.chars().next().is_some_and(|c| c.is_alphabetic() || c == '_') && n.chars().all(|c| c.is_alphanumeric() || c == '_')
}

/// A field's name as it goes in a formula.
pub fn quoted(n: &str) -> String {
    if plain_name(n) && !n.eq_ignore_ascii_case("true") && !n.eq_ignore_ascii_case("false") { n.to_string() } else { format!("'{}'", n.replace('\'', "''")) }
}

/// A calculated item's formula, ready to work out from the figures of the items it uses.
pub struct ItemFormula {
    made: Compiled,
    items: Vec<String>,
}

impl ItemFormula {
    pub fn value(&self, blank: &Workbook, figure: &dyn Fn(&str) -> Value) -> Value {
        match self.made.with(&Evaluator::new(blank), &|c| self.items.get(c as usize).map_or(Value::Error(XlError::Ref), |i| figure(i))) {
            Value::Bool(b) => Value::Number(b as u8 as f64),
            Value::Text(_) => Value::Error(XlError::Value),
            Value::Empty => Value::Number(0.0),
            v => v,
        }
    }
    /// As Excel writes it, with the field's name before each item.
    pub fn text(&self, field: &str) -> String {
        let names: Vec<String> = self.items.iter().map(|i| format!("{}[{}]", quoted(field), quoted(i))).collect();
        self.made.text_with(&names)
    }
}

/// Reads a calculated item's formula. It can use the other items of its field, by name alone,
/// after the field's name (`Region[North]`), or by place (`Region[1]`, or `Region[-1]` for the
/// one before it). `order` is the field's items in order, and `itself` the one it's for.
pub fn read_item(formula: &str, fields: &[&str], order: &[String], itself: &str) -> Result<ItemFormula, String> {
    let c: Vec<char> = formula.chars().collect();
    let mut plain = String::new();
    let mut i = 0;
    let mut quote = None;
    while i < c.len() {
        if let Some(q) = quote {
            quote = Some(q).filter(|q| *q != c[i]);
            plain.push(c[i]);
            i += 1;
            continue;
        }
        if c[i] != '[' {
            quote = Some(c[i]).filter(|q| matches!(q, '\'' | '"'));
            plain.push(c[i]);
            i += 1;
            continue;
        }
        // take the field's name away from before the bracket
        let before = plain.trim_end();
        let field = fields.iter().flat_map(|f| [quoted(f), f.to_string(), format!("'{}'", f.replace('\'', "''"))]).find(|f| !f.is_empty() && before.to_lowercase().ends_with(&f.to_lowercase()));
        let Some(field) = field else { return Err("A calculated item can only use the items of its own field.".into()) };
        plain = before[..before.len() - field.len()].to_string();
        let mut inside = String::new();
        i += 1;
        let mut quoted_in = false;
        loop {
            match c.get(i) {
                Some(']') if !quoted_in => break,
                Some(ch) => {
                    quoted_in ^= *ch == '\'';
                    inside.push(*ch);
                }
                None => return Err("A square bracket isn't closed.".into()),
            }
            i += 1;
        }
        i += 1;
        let t = inside.trim();
        let name = t.strip_prefix('\'').and_then(|x| x.strip_suffix('\'')).map(|x| x.replace("''", "'")).unwrap_or_else(|| t.to_string());
        let by_name = order.iter().find(|o| o.eq_ignore_ascii_case(&name) || o.to_lowercase() == name.to_lowercase());
        let item = match (by_name, t.parse::<i64>()) {
            (Some(o), _) => o.clone(),
            (None, Ok(n)) => {
                let at = if t.starts_with(['+', '-']) { order.iter().position(|o| o == itself).unwrap_or(order.len()) as i64 + n } else { n - 1 };
                match usize::try_from(at).ok().and_then(|a| order.get(a)) {
                    Some(o) => o.clone(),
                    None => {
                        plain.push_str("(#REF!)");
                        continue;
                    }
                }
            }
            _ => return Err(format!("There's no item called '{}'.", name)),
        };
        plain.push_str(&format!("'{}'", item.replace('\'', "''")));
    }
    let made = compile(&plain, order, &[], None).map_err(|e| e.replace("There's no field called", "There's no item called").replace("A calculated field can only use the PivotTable's fields", "A calculated item can only use the items of its field").replace("a field's name", "an item's name").replace("=Net/Units", "=North+South"))?;
    if made.uses.iter().any(|u| order[*u as usize].eq_ignore_ascii_case(itself)) {
        return Err("A calculated item can't use itself.".into());
    }
    Ok(ItemFormula { made, items: order.to_vec() })
}

pub(crate) fn item_formula(formula: &str, field: &str, head: &str, order: &[String], itself: &str) -> Result<ItemFormula, XlError> {
    read_item(formula, &[field, head], order, itself).map_err(|_| XlError::Name)
}

/// Reads a calculated field's formula. `itself` is the field it's for, which it can't use.
pub fn compile(formula: &str, headers: &[String], calcs: &[CalcField], itself: Option<usize>) -> Result<Compiled, String> {
    let names: Vec<(u32, &str)> = headers.iter().enumerate().map(|(i, h)| (i as u32, h.as_str())).chain(calcs.iter().enumerate().map(|(i, c)| (CALC + i as u32, c.name.as_str()))).collect();
    let find = |n: &str| names.iter().find(|x| x.1.trim().eq_ignore_ascii_case(n.trim()) || x.1.to_lowercase() == n.to_lowercase()).map(|x| x.0);
    let c: Vec<char> = formula.trim().trim_start_matches('=').chars().collect();
    let word = |ch: char| ch.is_alphanumeric() || ch == '_' || ch == '.';
    let (mut code, mut text, mut uses) = (String::new(), String::new(), Vec::<u32>::new());
    let put = |col: u32, code: &mut String, text: &mut String, uses: &mut Vec<u32>| {
        let k = uses.iter().position(|u| *u == col).unwrap_or_else(|| {
            uses.push(col);
            uses.len() - 1
        });
        code.push_str(&format!("{}{}_", MARK, k));
        text.push_str(&quoted(names.iter().find(|n| n.0 == col).map_or("", |n| n.1)));
    };
    let mut i = 0;
    while i < c.len() {
        if c[i] == '"' {
            let end = (i + 1..c.len()).find(|k| c[*k] == '"').unwrap_or(c.len() - 1);
            let s: String = c[i..=end].iter().collect();
            code.push_str(&s);
            text.push_str(&s);
            i = end + 1;
        } else if c[i] == '#' {
            // an error, as a place that isn't there gives
            let end = (i..c.len()).find(|k| matches!(c[*k], '!' | '?')).unwrap_or(c.len() - 1);
            let s: String = c[i..=end].iter().collect();
            code.push_str(&s);
            text.push_str(&s);
            i = end + 1;
        } else if c[i] == '\'' {
            let mut n = String::new();
            i += 1;
            loop {
                match c.get(i) {
                    Some('\'') if c.get(i + 1) == Some(&'\'') => {
                        n.push('\'');
                        i += 2;
                    }
                    Some('\'') => {
                        i += 1;
                        break;
                    }
                    Some(ch) => {
                        n.push(*ch);
                        i += 1;
                    }
                    None => return Err("A quotation mark round a field's name isn't closed.".into()),
                }
            }
            let col = find(&n).ok_or_else(|| format!("There's no field called '{}'.", n))?;
            put(col, &mut code, &mut text, &mut uses);
        } else if word(c[i]) && !c[i].is_ascii_digit() && c[i] != '.' {
            // the longest name that starts here, such as Net or Net Paid
            let rest: String = c[i..].iter().collect();
            let hit = names
                .iter()
                .filter(|(_, n)| !n.is_empty() && rest.chars().count() >= n.chars().count())
                .filter(|(_, n)| {
                    let k = n.chars().count();
                    let head: String = c[i..i + k].iter().collect();
                    let after = c.get(i + k);
                    head.to_lowercase() == n.to_lowercase() && !after.is_some_and(|a| word(*a) || *a == '(')
                })
                .max_by_key(|(_, n)| n.chars().count());
            if let Some((col, n)) = hit {
                put(*col, &mut code, &mut text, &mut uses);
                i += n.chars().count();
                continue;
            }
            let end = (i..c.len()).find(|k| !word(c[*k])).unwrap_or(c.len());
            let w: String = c[i..end].iter().collect();
            let called = c[end..].iter().find(|x| !x.is_whitespace()) == Some(&'(');
            if !called && !w.eq_ignore_ascii_case("true") && !w.eq_ignore_ascii_case("false") {
                return Err(format!("There's no field called '{}'.", w));
            }
            code.push_str(&w);
            text.push_str(&w);
            i = end;
        } else if word(c[i]) {
            // a number, with any exponent
            let end = (i..c.len()).find(|k| !word(c[*k]) && !(matches!(c[*k], '+' | '-') && *k > i && matches!(c[*k - 1], 'e' | 'E') && c[i..*k - 1].iter().all(|x| x.is_ascii_digit() || *x == '.'))).unwrap_or(c.len());
            let w: String = c[i..end].iter().collect();
            code.push_str(&w);
            text.push_str(&w);
            i = end;
        } else {
            code.push(c[i]);
            text.push(c[i]);
            i += 1;
        }
    }
    if code.trim().is_empty() {
        return Err("Type a formula, such as =Net/Units.".into());
    }
    let ast = parse(&code).map_err(|_| "That formula isn't complete, or has something in the wrong place.".to_string())?;
    check(&ast)?;
    let out = Compiled { ast, uses, text: text.trim().to_string(), marked: code };
    if let Some(me) = itself {
        let mut seen = HashSet::new();
        if leads_to(&out.uses, me, headers, calcs, &mut seen) {
            return Err("A calculated field can't use itself.".into());
        }
    }
    let w = Workbook::new();
    let ev = Evaluator::new(&w);
    if out.with(&ev, &|_| Value::Number(1.0)) == Value::Error(XlError::Name) {
        return Err("The formula uses a function Tabula doesn't have.".into());
    }
    Ok(out)
}

fn leads_to(uses: &[u32], me: usize, headers: &[String], calcs: &[CalcField], seen: &mut HashSet<u32>) -> bool {
    uses.iter().filter(|u| **u >= CALC).any(|u| {
        let k = (*u - CALC) as usize;
        k == me || seen.insert(*u) && calcs.get(k).is_some_and(|c| compile(&c.formula, headers, calcs, None).is_ok_and(|x| leads_to(&x.uses, me, headers, calcs, seen)))
    })
}

/// Only fields, figures and functions: Excel takes no cells or names here.
fn check(e: &Expr) -> Result<(), String> {
    match e {
        Expr::Name(n) if n.starts_with(MARK) => Ok(()),
        Expr::Ref(_) | Expr::Name(_) | Expr::Table(_) | Expr::Range(..) | Expr::Call(..) | Expr::Given(_) => Err("A calculated field can only use the PivotTable's fields, not cells or names.".into()),
        Expr::Neg(a) | Expr::Pct(a) => check(a),
        Expr::Bin(_, a, b) => check(a).and(check(b)),
        Expr::Func(_, a) => a.iter().try_for_each(check),
        Expr::Array(rows) => rows.iter().flatten().try_for_each(check),
        Expr::Num(_) | Expr::Str(_) | Expr::Bool(_) | Expr::Err(_) | Expr::Missing => Ok(()),
    }
}

fn filled(e: &Expr, f: &dyn Fn(usize) -> Expr) -> Expr {
    let b = |x: &Expr| Box::new(filled(x, f));
    match e {
        Expr::Name(n) => n.strip_prefix(MARK).and_then(|r| r.trim_end_matches('_').parse().ok()).map(f).unwrap_or(Expr::Err(XlError::Name)),
        Expr::Neg(a) => Expr::Neg(b(a)),
        Expr::Pct(a) => Expr::Pct(b(a)),
        Expr::Bin(o, x, y) => Expr::Bin(*o, b(x), b(y)),
        Expr::Func(n, a) => Expr::Func(n.clone(), a.iter().map(|x| filled(x, f)).collect()),
        Expr::Array(r) => Expr::Array(r.iter().map(|r| r.iter().map(|x| filled(x, f)).collect()).collect()),
        x => x.clone(),
    }
}

impl Compiled {
    /// The formula with other names for what it uses, by number.
    fn text_with(&self, names: &[String]) -> String {
        let mut out = String::new();
        let mut rest = self.marked.as_str();
        while let Some((a, b)) = rest.split_once(MARK) {
            let (k, after) = b.split_once('_').unwrap_or((b, ""));
            out.push_str(a);
            out.push_str(k.parse::<usize>().ok().and_then(|k| self.uses.get(k)).and_then(|u| names.get(*u as usize)).map_or("", |n| n.as_str()));
            rest = after;
        }
        (out + rest).trim().to_string()
    }
    fn with(&self, ev: &Evaluator, value: &dyn Fn(u32) -> Value) -> Value {
        let vals: Vec<Expr> = self
            .uses
            .iter()
            .map(|c| match value(*c) {
                Value::Number(n) => Expr::Num(n),
                Value::Error(e) => Expr::Err(e),
                _ => Expr::Num(0.0),
            })
            .collect();
        ev.eval_one(0, 0, 0, &filled(&self.ast, &|k| vals.get(k).cloned().unwrap_or(Expr::Num(0.0)))).unwrap_or(Value::Error(XlError::Value))
    }
}

/// A PivotTable's calculated fields, ready to work out.
pub struct Calcs {
    fields: Vec<Option<Compiled>>,
    blank: Workbook,
}

impl Calcs {
    pub fn new(headers: &[String], calcs: &[CalcField]) -> Calcs {
        Calcs { fields: calcs.iter().enumerate().map(|(i, c)| compile(&c.formula, headers, calcs, Some(i)).ok()).collect(), blank: Workbook::new() }
    }
    /// The source columns that a field's figures come from, through any other calculated fields.
    pub fn columns(&self, col: u32, out: &mut Vec<u32>) {
        if col < CALC {
            if !out.contains(&col) {
                out.push(col);
            }
        } else if let Some(Some(c)) = self.fields.get((col - CALC) as usize) {
            for u in &c.uses {
                self.columns(*u, out);
            }
        }
    }
    /// A field's figure from the totals of the source's columns.
    pub fn value(&self, col: u32, sum: &dyn Fn(u32) -> f64) -> Value {
        self.at(&Evaluator::new(&self.blank), col, sum)
    }
    fn at(&self, ev: &Evaluator, col: u32, sum: &dyn Fn(u32) -> f64) -> Value {
        if col < CALC {
            return Value::Number(sum(col));
        }
        match self.fields.get((col - CALC) as usize) {
            Some(Some(c)) => match c.with(ev, &|u| self.at(ev, u, sum)) {
                Value::Bool(b) => Value::Number(b as u8 as f64),
                Value::Text(_) => Value::Error(XlError::Value),
                Value::Empty => Value::Number(0.0),
                v => v,
            },
            _ => Value::Error(XlError::Name),
        }
    }
}

// ---------------------------------------------------------------------------
// Filters
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Op {
    Equal,
    NotEqual,
    Begins,
    NotBegins,
    Ends,
    NotEnds,
    Contains,
    NotContains,
    Greater,
    GreaterEq,
    Less,
    LessEq,
    Between,
    NotBetween,
}

impl Op {
    pub const ALL: [Op; 14] = [Op::Equal, Op::NotEqual, Op::Begins, Op::NotBegins, Op::Ends, Op::NotEnds, Op::Contains, Op::NotContains, Op::Greater, Op::GreaterEq, Op::Less, Op::LessEq, Op::Between, Op::NotBetween];
    /// Those that suit figures and dates.
    pub const NUMBERS: [Op; 8] = [Op::Equal, Op::NotEqual, Op::Greater, Op::GreaterEq, Op::Less, Op::LessEq, Op::Between, Op::NotBetween];
    pub fn name(&self) -> &'static str {
        match self {
            Op::Equal => "equals",
            Op::NotEqual => "does not equal",
            Op::Begins => "begins with",
            Op::NotBegins => "does not begin with",
            Op::Ends => "ends with",
            Op::NotEnds => "does not end with",
            Op::Contains => "contains",
            Op::NotContains => "does not contain",
            Op::Greater => "is greater than",
            Op::GreaterEq => "is greater than or equal to",
            Op::Less => "is less than",
            Op::LessEq => "is less than or equal to",
            Op::Between => "is between",
            Op::NotBetween => "is not between",
        }
    }
    pub fn date_name(&self) -> &'static str {
        match self {
            Op::Greater => "is after",
            Op::GreaterEq => "is after or equal to",
            Op::Less => "is before",
            Op::LessEq => "is before or equal to",
            o => o.name(),
        }
    }
    pub fn two(&self) -> bool {
        matches!(self, Op::Between | Op::NotBetween)
    }
    fn order(&self, by: impl Fn(bool) -> std::cmp::Ordering) -> bool {
        use std::cmp::Ordering::*;
        // compared with the first figure, or (true) the second
        match self {
            Op::Equal => by(false) == Equal,
            Op::NotEqual => by(false) != Equal,
            Op::Greater => by(false) == Greater,
            Op::GreaterEq => by(false) != Less,
            Op::Less => by(false) == Less,
            Op::LessEq => by(false) != Greater,
            Op::Between => by(false) != Less && by(true) != Greater,
            Op::NotBetween => by(false) == Less || by(true) == Greater,
            _ => false,
        }
    }
    pub fn numbers(&self, x: f64, a: f64, b: f64) -> bool {
        self.order(|second| {
            let y = if second { b } else { a };
            if (x - y).abs() <= 1e-11 * x.abs().max(y.abs()) { std::cmp::Ordering::Equal } else { x.partial_cmp(&y).unwrap_or(std::cmp::Ordering::Less) }
        })
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum LabelFilter {
    Text { op: Op, a: String, b: String },
    Date { op: Op, a: f64, b: f64 },
    /// One of Excel's periods, such as "thisMonth" or "Q1".
    Period(String),
}

/// Excel's periods, by their names in files.
pub const PERIODS: [(&str, &str); 32] = [
    ("tomorrow", "Tomorrow"),
    ("today", "Today"),
    ("yesterday", "Yesterday"),
    ("nextWeek", "Next Week"),
    ("thisWeek", "This Week"),
    ("lastWeek", "Last Week"),
    ("nextMonth", "Next Month"),
    ("thisMonth", "This Month"),
    ("lastMonth", "Last Month"),
    ("nextQuarter", "Next Quarter"),
    ("thisQuarter", "This Quarter"),
    ("lastQuarter", "Last Quarter"),
    ("nextYear", "Next Year"),
    ("thisYear", "This Year"),
    ("lastYear", "Last Year"),
    ("yearToDate", "Year to Date"),
    ("Q1", "Any Quarter 1"),
    ("Q2", "Any Quarter 2"),
    ("Q3", "Any Quarter 3"),
    ("Q4", "Any Quarter 4"),
    ("M1", "Any January"),
    ("M2", "Any February"),
    ("M3", "Any March"),
    ("M4", "Any April"),
    ("M5", "Any May"),
    ("M6", "Any June"),
    ("M7", "Any July"),
    ("M8", "Any August"),
    ("M9", "Any September"),
    ("M10", "Any October"),
    ("M11", "Any November"),
    ("M12", "Any December"),
];

fn in_period(name: &str, d: NaiveDate, today: NaiveDate) -> bool {
    let months = |d: NaiveDate| d.year() * 12 + d.month0() as i32;
    let quarters = |d: NaiveDate| d.year() * 4 + d.month0() as i32 / 3;
    // weeks start on Sunday, as in Excel
    let week = |d: NaiveDate| d - Duration::days(d.weekday().num_days_from_sunday() as i64);
    let days = (d - today).num_days();
    match name {
        "tomorrow" => days == 1,
        "today" => days == 0,
        "yesterday" => days == -1,
        "nextWeek" => (week(d) - week(today)).num_days() == 7,
        "thisWeek" => week(d) == week(today),
        "lastWeek" => (week(d) - week(today)).num_days() == -7,
        "nextMonth" => months(d) == months(today) + 1,
        "thisMonth" => months(d) == months(today),
        "lastMonth" => months(d) == months(today) - 1,
        "nextQuarter" => quarters(d) == quarters(today) + 1,
        "thisQuarter" => quarters(d) == quarters(today),
        "lastQuarter" => quarters(d) == quarters(today) - 1,
        "nextYear" => d.year() == today.year() + 1,
        "thisYear" => d.year() == today.year(),
        "lastYear" => d.year() == today.year() - 1,
        "yearToDate" => d.year() == today.year() && days <= 0,
        n => match (n.split_at(1), n[1..].parse::<u32>()) {
            (("Q", _), Ok(q)) => d.month0() / 3 + 1 == q,
            (("M", _), Ok(m)) => d.month() == m,
            _ => true,
        },
    }
}

impl LabelFilter {
    /// Whether an item is let through, by its label and the value behind it.
    pub fn passes(&self, label: &str, v: &Value) -> bool {
        match self {
            LabelFilter::Text { op, a, b } => {
                let l = label.to_lowercase();
                let like = |pattern: String| crate::formula::criteria::wildcard_match(&pattern.to_lowercase(), &l);
                match op {
                    Op::Equal => like(a.clone()),
                    Op::NotEqual => !like(a.clone()),
                    Op::Begins => like(format!("{}*", a)),
                    Op::NotBegins => !like(format!("{}*", a)),
                    Op::Ends => like(format!("*{}", a)),
                    Op::NotEnds => !like(format!("*{}", a)),
                    Op::Contains => like(format!("*{}*", a)),
                    Op::NotContains => !like(format!("*{}*", a)),
                    _ => op.order(|second| {
                        let y = if second { b } else { a };
                        match (parse_number_text(label), parse_number_text(y)) {
                            (Some(x), Some(y)) => x.0.partial_cmp(&y.0).unwrap_or(std::cmp::Ordering::Less),
                            _ => l.cmp(&y.to_lowercase()),
                        }
                    }),
                }
            }
            LabelFilter::Date { op, a, b } => v.as_number_opt().filter(|_| matches!(v, Value::Number(_))).is_some_and(|n| op.numbers(n.floor(), *a, *b)),
            LabelFilter::Period(p) => match v {
                Value::Number(n) => serial_to_naive(*n).is_some_and(|d| in_period(p, d, chrono::Local::now().date_naive())),
                _ => false,
            },
        }
    }
    /// In words, for menus.
    pub fn describe(&self) -> String {
        let date = |n: f64| crate::numfmt::format_number(n, "dd/mm/yyyy").text;
        match self {
            LabelFilter::Text { op, a, b } if op.two() => format!("{} {} and {}", op.name(), a, b),
            LabelFilter::Text { op, a, .. } => format!("{} {}", op.name(), a),
            LabelFilter::Date { op, a, b } if op.two() => format!("{} {} and {}", op.date_name(), date(*a), date(*b)),
            LabelFilter::Date { op, a, .. } => format!("{} {}", op.date_name(), date(*a)),
            LabelFilter::Period(p) => PERIODS.iter().find(|x| x.0 == p).map_or(p.clone(), |x| x.1.to_string()),
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TopUnit {
    Items,
    Percent,
    Sum,
}

#[derive(Clone, Debug, PartialEq)]
pub enum ValueTest {
    Compare { op: Op, a: f64, b: f64 },
    Top { bottom: bool, n: f64, unit: TopUnit },
}

/// Keeps the items of a field by their figures, within each group they're in.
#[derive(Clone, Debug, PartialEq)]
pub struct ValueFilter {
    /// The name of the value it goes by.
    pub by: String,
    pub test: ValueTest,
}

impl ValueFilter {
    /// Which of a group's items are let through.
    pub fn keep(&self, items: &[(String, Value)]) -> HashSet<String> {
        let nums: Vec<(&String, f64)> = items.iter().filter_map(|(l, v)| if let Value::Number(n) = v { Some((l, *n)) } else { None }).collect();
        match &self.test {
            ValueTest::Compare { op, a, b } => items
                .iter()
                .filter(|(_, v)| match v {
                    Value::Number(n) => op.numbers(*n, *a, *b),
                    _ => *op == Op::NotEqual,
                })
                .map(|x| x.0.clone())
                .collect(),
            ValueTest::Top { bottom, n, unit } => {
                let mut v = nums;
                v.sort_by(|a, b| if *bottom { a.1.total_cmp(&b.1) } else { b.1.total_cmp(&a.1) });
                let total: f64 = v.iter().map(|x| x.1).sum();
                let enough = if *unit == TopUnit::Percent { total * n / 100.0 } else { *n };
                let mut out = HashSet::new();
                let (mut sum, mut last) = (0.0, None);
                for (i, (l, x)) in v.iter().enumerate() {
                    let full = match unit {
                        TopUnit::Items => i as f64 >= *n,
                        _ => sum >= enough - 1e-9 * enough.abs(),
                    };
                    // those that tie with the last one in come too
                    if full && last != Some(*x) {
                        break;
                    }
                    out.insert((*l).clone());
                    sum += x;
                    last = Some(*x);
                }
                out
            }
        }
    }
    pub fn describe(&self) -> String {
        match &self.test {
            ValueTest::Compare { op, a, b } if op.two() => format!("{} {} {} and {}", self.by, op.name(), a, b),
            ValueTest::Compare { op, a, .. } => format!("{} {} {}", self.by, op.name(), a),
            ValueTest::Top { bottom, n, unit } => {
                let which = if *bottom { "Bottom" } else { "Top" };
                match unit {
                    TopUnit::Items => format!("{} {} by {}", which, n, self.by),
                    TopUnit::Percent => format!("{} {}% by {}", which, n, self.by),
                    TopUnit::Sum => format!("{} items adding up to {} by {}", which, n, self.by),
                }
            }
        }
    }
}

// ---------------------------------------------------------------------------
// As text, for Tabula's own note in a file (the caller escapes the parts)
// ---------------------------------------------------------------------------

pub fn label_parts(f: &LabelFilter) -> Vec<String> {
    let k = |o: &Op| Op::ALL.iter().position(|x| x == o).unwrap_or(0).to_string();
    match f {
        LabelFilter::Text { op, a, b } => vec!["t".into(), k(op), a.clone(), b.clone()],
        LabelFilter::Date { op, a, b } => vec!["d".into(), k(op), a.to_string(), b.to_string()],
        LabelFilter::Period(p) => vec!["p".into(), p.clone()],
    }
}

pub fn label_from(p: &[String]) -> Option<LabelFilter> {
    let op = || Op::ALL.get(p.get(1)?.parse::<usize>().ok()?).copied();
    Some(match p.first()?.as_str() {
        "t" => LabelFilter::Text { op: op()?, a: p.get(2)?.clone(), b: p.get(3)?.clone() },
        "d" => LabelFilter::Date { op: op()?, a: p.get(2)?.parse().ok()?, b: p.get(3)?.parse().ok()? },
        "p" => LabelFilter::Period(p.get(1)?.clone()),
        _ => return None,
    })
}

pub fn value_parts(f: &ValueFilter) -> Vec<String> {
    match &f.test {
        ValueTest::Compare { op, a, b } => vec!["c".into(), f.by.clone(), Op::ALL.iter().position(|x| x == op).unwrap_or(0).to_string(), a.to_string(), b.to_string()],
        ValueTest::Top { bottom, n, unit } => vec!["t".into(), f.by.clone(), (*bottom as u8).to_string(), n.to_string(), (*unit as u8).to_string()],
    }
}

pub fn value_from(p: &[String]) -> Option<ValueFilter> {
    let test = match p.first()?.as_str() {
        "c" => ValueTest::Compare { op: *Op::ALL.get(p.get(2)?.parse::<usize>().ok()?)?, a: p.get(3)?.parse().ok()?, b: p.get(4)?.parse().ok()? },
        "t" => ValueTest::Top { bottom: p.get(2)? == "1", n: p.get(3)?.parse().ok()?, unit: *[TopUnit::Items, TopUnit::Percent, TopUnit::Sum].get(p.get(4)?.parse::<usize>().ok()?)? },
        _ => return None,
    };
    Some(ValueFilter { by: p.get(1)?.clone(), test })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn work(f: &str) -> Result<Value, String> {
        let heads: Vec<String> = ["Net", "Net Paid", "Units", "A-B", "2020"].iter().map(|s| s.to_string()).collect();
        let calcs = vec![CalcField { name: "Double".into(), formula: "Net*2".into() }, CalcField { name: "Loop".into(), formula: "Loop+1".into() }];
        let c = compile(f, &heads, &calcs, None)?;
        let all = Calcs::new(&heads, &[calcs[0].clone(), CalcField { name: "X".into(), formula: c.text.clone() }]);
        let sums = [100.0, 40.0, 8.0, 3.0, 7.0];
        Ok(all.value(CALC + 1, &|c| sums[c as usize]))
    }

    #[test]
    fn formulas_use_fields_by_name() {
        let n = |x: f64| Ok(Value::Number(x));
        assert_eq!(work("=Net/Units"), n(12.5));
        assert_eq!(work("net paid + 'Net Paid'"), n(80.0));
        assert_eq!(work("'A-B'*2+'2020'-2020"), n(-2007.0));
        assert_eq!(work("IF(Net>50,SUM(Net,Units),0)"), n(108.0));
        assert_eq!(work("Double+1.5E+2"), n(350.0));
        assert_eq!(work("Net/(Units-8)"), Ok(Value::Error(XlError::Div0)));
        assert!(work("B4*2").unwrap_err().contains("no field called 'B4'"));
        assert!(work("'Other'*2").unwrap_err().contains("no field called 'Other'"));
        assert!(work("Net*").is_err() && work("").is_err() && work("NOTAFUNCTION(Net)").is_err());
        let heads = vec!["Net".to_string()];
        let c = vec![CalcField { name: "One".into(), formula: "Two+1".into() }, CalcField { name: "Two".into(), formula: "One+1".into() }];
        assert!(compile("Two+1", &heads, &c, Some(0)).is_err());
        assert_eq!(compile("net*2", &heads, &c, Some(0)).unwrap().text, "Net*2");
    }

    #[test]
    fn filters_let_the_right_items_through() {
        let t = |op, a: &str, l: &str| LabelFilter::Text { op, a: a.into(), b: "m".into() }.passes(l, &Value::Empty);
        assert!(t(Op::Begins, "no", "North") && !t(Op::NotBegins, "no", "North") && t(Op::Contains, "?r", "North"));
        assert!(t(Op::Greater, "9", "10") && !t(Op::Greater, "b", "Apples") && t(Op::Between, "a", "East") && !t(Op::Between, "a", "West"));
        let v: Vec<(String, Value)> = [("a", 5.0), ("b", 50.0), ("c", 20.0), ("d", 20.0), ("e", 5.0)].iter().map(|x| (x.0.to_string(), Value::Number(x.1))).collect();
        let top = |bottom, n, unit| {
            let mut k: Vec<String> = ValueFilter { by: String::new(), test: ValueTest::Top { bottom, n, unit } }.keep(&v).into_iter().collect();
            k.sort();
            k.concat()
        };
        assert_eq!([top(false, 1.0, TopUnit::Items), top(false, 2.0, TopUnit::Items), top(true, 1.0, TopUnit::Items)], ["b", "bcd", "ae"]);
        assert_eq!([top(false, 50.0, TopUnit::Percent), top(false, 60.0, TopUnit::Sum)], ["b", "bcd"]);
        let d = |s: &str| NaiveDate::parse_from_str(s, "%Y-%m-%d").unwrap();
        let today = d("2026-12-29"); // a Tuesday
        assert!(in_period("thisWeek", d("2026-12-27"), today) && !in_period("thisWeek", d("2026-12-26"), today));
        assert!(in_period("nextMonth", d("2027-01-31"), today) && in_period("lastQuarter", d("2026-07-01"), today) && in_period("M6", d("1999-06-02"), today));
        assert!(PERIODS.iter().all(|p| (0..800).any(|k| in_period(p.0, today - Duration::days(400 - k), today))));
    }
}
