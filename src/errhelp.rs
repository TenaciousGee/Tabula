//! What an error in a cell means, what's causing it here, and what to try.

use crate::formula::engine::formula_refs;
use crate::formula::eval::{Ctx, EV, Evaluator, Key};
use crate::formula::functions::FUNCTION_NAMES;
use crate::formula::parser::{BinOp, Expr};
use crate::trace::{Node, address, filled};
use crate::value::{Value, XlError};
use crate::workbook::Workbook;
use std::collections::HashSet;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Help {
    /// #N/A
    pub code: String,
    /// "Value not available"
    pub title: String,
    /// What it means in general.
    pub meaning: String,
    /// What's behind it in this cell, as far as that can be told.
    pub causes: Vec<String>,
    pub tries: Vec<String>,
    /// The cell where the error started, when it came from another one.
    pub origin: Option<(Key, String)>,
}

fn general(e: XlError) -> (&'static str, &'static str) {
    match e {
        XlError::NA => ("Value not available", "A formula looked for something and didn't find it, or a value it needs is missing."),
        XlError::Div0 => ("Divided by zero", "A number is being divided by zero, or by an empty cell, which counts as zero."),
        XlError::Value => ("Wrong kind of value", "The formula was given something it can't use, usually text where it needs a number."),
        XlError::Ref => ("Cell no longer there", "The formula refers to cells that don't exist, often because they've been deleted or lie outside the range it was given."),
        XlError::Name => ("Name not recognised", "The formula has a word in it that isn't a function, a name or a cell."),
        XlError::Num => ("Number not possible", "The calculation has no answer, or one that's too large or too small to show."),
        XlError::Null => ("Ranges don't meet", "The formula asks for the cells that two ranges share, and they share none. A space between two ranges means this: a comma may have been meant."),
        XlError::Spill => ("No room for the results", "The formula gives several results, and something is in the way of the cells they'd fill."),
        XlError::Calc => ("Nothing to give back", "The formula worked, but its result is empty or of a kind that a cell can't show."),
    }
}

/// An expression in a few words.
fn say(e: &Expr) -> String {
    match e {
        Expr::Ref(r) => r.to_text().replace('$', ""),
        Expr::Name(n) => n.clone(),
        Expr::Table(t) => t.to_text(false),
        Expr::Num(n) => crate::value::number_to_string(*n),
        Expr::Str(s) => format!("\"{}\"", s),
        Expr::Func(n, _) => format!("{}(…)", n.to_uppercase()),
        _ => "that part of the formula".into(),
    }
}

fn show(v: &Value) -> String {
    match v {
        Value::Empty => "nothing (an empty cell)".into(),
        Value::Text(t) if t.is_empty() => "empty text".into(),
        Value::Text(t) => format!("\"{}\"", t.chars().take(40).collect::<String>()),
        v => v.display_raw(),
    }
}

fn number(t: &str) -> bool {
    crate::value::parse_number_text(t.trim()).is_some()
}

struct Look<'a> {
    wb: &'a Workbook,
    ev: Evaluator<'a>,
    at: Key,
    causes: Vec<String>,
    tries: Vec<String>,
    /// A cell with an error that this formula reads.
    from: Option<Key>,
}

impl<'a> Look<'a> {
    fn cx(&self) -> Ctx<'a, '_> {
        Ctx { ev: &self.ev, sheet: self.at.0, row: self.at.1, col: self.at.2, vars: None }
    }

    /// The error a part of the formula gives, if it does, and the cell it reads it from.
    fn error(&self, e: &Expr) -> Option<(XlError, Option<Key>)> {
        match self.cx().eval(e) {
            EV::V(Value::Error(x)) => Some((x, None)),
            EV::A(a) => a.data.iter().find_map(|v| if let Value::Error(x) = v { Some((*x, None)) } else { None }),
            EV::R(s, g) => filled(self.wb, &Node { sheet: s, range: g }, 20_000).into_iter().find_map(|k| if let Value::Error(x) = self.ev.cell_value(k.0, k.1, k.2) { Some((x, Some(k))) } else { None }),
            _ => None,
        }
    }

    fn value(&self, e: &Expr) -> Value {
        self.cx().eval_scalar(e)
    }

    /// Goes down to the part of the formula the error comes from, and explains that.
    fn dig(&mut self, e: &Expr, want: XlError) {
        let kids: Vec<&Expr> = match e {
            Expr::Neg(x) | Expr::Pct(x) => vec![x],
            Expr::Bin(_, a, b) | Expr::Range(a, b) => vec![a, b],
            Expr::Func(n, args) => match (n.to_uppercase().as_str(), args.len()) {
                // only the side that's taken
                ("IF", 2..) if self.error(&args[0]).is_none() => {
                    let yes = self.value(&args[0]).to_bool().unwrap_or(false);
                    args.get(if yes { 1 } else { 2 }).into_iter().collect()
                }
                ("IFERROR" | "IFNA", 2) => vec![&args[1]],
                ("IFERROR" | "IFNA", _) => vec![],
                _ => args.iter().collect(),
            },
            Expr::Array(rows) => rows.iter().flatten().collect(),
            Expr::Name(n) => {
                if let Some(d) = crate::names::lookup(self.wb, self.at.0, n).and_then(|d| d.at(self.at.1, self.at.2)) {
                    if self.error(&d).is_some() && !matches!(*d, Expr::Name(_)) {
                        self.dig(&d, want);
                        return;
                    }
                }
                vec![]
            }
            _ => vec![],
        };
        let bad: Vec<(&Expr, Option<Key>)> = kids.iter().filter_map(|k| self.error(k).filter(|x| x.0 == want).map(|x| (*k, x.1))).collect();
        if let Some((k, from)) = bad.first() {
            match from {
                Some(c) => self.from = self.from.or(Some(*c)),
                None => self.dig(k, want),
            }
            return;
        }
        self.explain(e, want);
    }

    fn cause(&mut self, s: String) {
        if !self.causes.contains(&s) && self.causes.len() < 4 {
            self.causes.push(s);
        }
    }

    fn attempt(&mut self, s: impl Into<String>) {
        let s = s.into();
        if !self.tries.contains(&s) {
            self.tries.push(s);
        }
    }

    /// Text where numbers are needed.
    fn texts(&mut self, args: &[&Expr]) {
        for a in args {
            let v = match self.cx().eval(a) {
                EV::V(v) => v,
                EV::R(s, g) if g.rows() == 1 && g.cols() == 1 => self.ev.cell_value(s, g.r1, g.c1),
                EV::R(s, g) => {
                    let t = filled(self.wb, &Node { sheet: s, range: g }, 5000).into_iter().find(|k| matches!(self.ev.cell_value(k.0, k.1, k.2), Value::Text(t) if !number(&t)));
                    if let Some(k) = t {
                        let (a, v) = (self.place(k), show(&self.ev.cell_value(k.0, k.1, k.2)));
                        self.cause(format!("{} has the text {} in it, where a number is needed.", a, v));
                    }
                    continue;
                }
                _ => continue,
            };
            if let Value::Text(t) = &v {
                if !number(t) {
                    let it = say(a);
                    self.cause(if t.trim().is_empty() { format!("{} looks empty, but has {} in it, which isn't a number.", it, if t.is_empty() { "empty text" } else { "a space" }) } else { format!("{} is the text {}, where a number is needed.", it, show(&v)) });
                }
            }
        }
    }

    /// B5, or Sheet2!B5 when it's on another sheet.
    fn place(&self, k: Key) -> String {
        let n = Node::cell(k.0, k.1, k.2);
        if k.0 == self.at.0 { n.range.to_a1() } else { address(self.wb, &n) }
    }

    /// A lookup that found nothing: is it there in another form?
    fn missing(&mut self, what: &Expr, list: &Expr) {
        let v = self.value(what);
        let name = if matches!(what, Expr::Str(_) | Expr::Num(_)) { show(&v) } else { format!("{} ({})", say(what), show(&v)) };
        let place = say(list);
        if v.is_empty() || v == Value::Text(String::new()) {
            self.cause(format!("What it looks for, {}, is empty.", say(what)));
            self.attempt("Fill in the value to look for.");
            return;
        }
        self.cause(format!("It looked for {} in {} and didn't find it.", name, place));
        if let EV::R(s, g) = self.cx().eval(list) {
            let raw = v.display_raw();
            let near = filled(self.wb, &Node { sheet: s, range: g }, 100_000).into_iter().find_map(|k| {
                let c = self.ev.cell_value(k.0, k.1, k.2);
                match (&v, &c) {
                    (Value::Number(n), Value::Text(t)) if crate::value::parse_number_text(t.trim()).is_some_and(|x| x.0 == *n) => Some((k, 0)),
                    (Value::Text(t), Value::Number(n)) if crate::value::parse_number_text(t.trim()).is_some_and(|x| x.0 == *n) => Some((k, 1)),
                    (Value::Text(a), Value::Text(b)) if a != b && a.split_whitespace().collect::<Vec<_>>().join(" ").to_lowercase() == b.split_whitespace().collect::<Vec<_>>().join(" ").to_lowercase() => Some((k, 2)),
                    _ => None,
                }
            });
            if let Some((k, how)) = near {
                let p = self.place(k);
                match how {
                    0 => {
                        self.cause(format!("{} is there in {}, but as text, not as a number, so they don't match.", raw, p));
                        self.attempt("Turn the text into numbers with Data > Text to Columns, or look for the value as text by adding &\"\" to it.");
                    }
                    1 => {
                        self.cause(format!("{} is there as a number in {}, but the value looked for is text, so they don't match.", raw, p));
                        self.attempt("Use VALUE(…) round the value looked for, or turn it into a number.");
                    }
                    _ => {
                        self.cause(format!("{} has nearly the same text: the spaces are different.", p));
                        self.attempt("Take out the extra spaces, or use TRIM(…) round the value looked for.");
                    }
                }
                return;
            }
        }
        self.attempt(format!("Check the spelling, and that {} takes in every row of the list.", place));
    }

    fn explain(&mut self, e: &Expr, want: XlError) {
        match (want, e) {
            (XlError::Div0, Expr::Bin(BinOp::Div, _, b)) => {
                let v = self.value(b);
                self.cause(match (&v, b.as_ref()) {
                    (_, Expr::Num(_)) => "It divides by 0.".into(),
                    (Value::Empty, _) => format!("It divides by {}, which is empty.", say(b)),
                    _ => format!("It divides by {}, which is 0.", say(b)),
                });
                let d = say(b);
                if matches!(b.as_ref(), Expr::Ref(_) | Expr::Name(_)) {
                    self.attempt(format!("Check the number in {}, or that it's the right cell.", d));
                    self.attempt(format!("To show nothing until there's a number, use =IF({}=0,\"\",…) round the formula.", d));
                } else {
                    self.attempt("To show something else, use =IFERROR(…,0) round the formula.");
                }
            }
            (XlError::Div0, Expr::Func(n, args)) => {
                let n = n.to_uppercase();
                if n.starts_with("AVERAGE") {
                    self.cause(if n.contains("IF") { "No cells with numbers meet the condition, so there's nothing to average.".into() } else { format!("There are no numbers to average in {}.", args.first().map(say).unwrap_or_default()) });
                    self.attempt("Check that the range has numbers in it, and not numbers kept as text.");
                } else if n.starts_with("STDEV") || n.starts_with("VAR") {
                    self.cause("It needs at least two numbers to work out how they vary.".into());
                } else if n == "MOD" && args.len() > 1 {
                    let d = say(&args[1]);
                    self.cause(format!("It divides by {}, which is 0 or empty.", d));
                } else {
                    self.cause(format!("{} has to divide by zero with the values it was given.", n));
                }
                self.attempt("To show something else, use =IFERROR(…,0) round the formula.");
            }
            (XlError::NA, Expr::Func(n, args)) => {
                let n = n.to_uppercase();
                match (n.as_str(), args.len()) {
                    ("VLOOKUP" | "HLOOKUP" | "XLOOKUP" | "MATCH" | "XMATCH" | "LOOKUP", 2..) => {
                        // where it looks: the table's first column or row
                        let list = args[1].clone();
                        let side = match (n.as_str(), self.cx().eval(&list)) {
                            ("VLOOKUP", EV::R(s, g)) => Some((s, crate::address::Range::new(g.r1, g.c1, g.r2, g.c1))),
                            ("HLOOKUP", EV::R(s, g)) => Some((s, crate::address::Range::new(g.r1, g.c1, g.r1, g.c2))),
                            _ => None,
                        };
                        let list = match (side, &list) {
                            (Some((s, g)), Expr::Ref(r)) => Expr::Ref(crate::formula::parser::RefTok { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, sheet: r.sheet.clone().or_else(|| (s != self.at.0).then(|| self.wb.sheets[s].name.clone())), ..r.clone() }),
                            _ => list,
                        };
                        self.missing(&args[0], &list);
                        let near = match n.as_str() {
                            "VLOOKUP" | "HLOOKUP" => args.get(3).is_none_or(|a| self.value(a).to_bool().unwrap_or(true)),
                            "MATCH" => args.get(2).is_none_or(|a| self.value(a).to_number().unwrap_or(1.0) != 0.0),
                            _ => false,
                        };
                        if near {
                            self.cause(format!("It's set to find the nearest match, which works only when the list is sorted. Use {} for an exact one.", if n == "MATCH" { "0 as its last part" } else { "FALSE as its last part" }));
                        }
                        self.attempt("To show something else when it isn't found, use =IFNA(…,\"Not found\") round the formula.");
                    }
                    ("NA", _) => self.cause("The formula gives #N/A on purpose, with NA(), to mark a value that isn't available.".into()),
                    ("IFS" | "SWITCH", _) => {
                        self.cause(format!("None of the {} in {} is met.", if n == "IFS" { "conditions" } else { "values" }, n));
                        self.attempt(if n == "IFS" { "Add TRUE and a result at the end, for everything else." } else { "Add a result on its own at the end, for everything else." });
                    }
                    _ => self.cause(format!("{} couldn't find what it needs in the values it was given.", n)),
                }
            }
            (XlError::Name, Expr::Func(n, _)) if !FUNCTION_NAMES.contains(&n.to_uppercase().trim_start_matches("_XLFN.")) => {
                let u = n.to_uppercase();
                let u = u.trim_start_matches("_XLFN.").to_string();
                self.cause(format!("{} isn't a function that Tabula has.", u));
                match FUNCTION_NAMES.iter().map(|f| (strsim(f, &u), f)).min().filter(|x| x.0 <= 2) {
                    Some((_, f)) => self.attempt(format!("Did you mean {}?", f)),
                    None => self.attempt("Check the spelling in Insert Function (Shift+F3), which lists them all."),
                }
            }
            (XlError::Name, Expr::Name(n)) => {
                self.cause(format!("There's no name \"{}\" in this workbook.", n));
                self.attempt("If it's meant to be text, put it in double quotes.");
                self.attempt("If it's a name, check it in Formulas > Name Manager.");
            }
            (XlError::Ref, Expr::Ref(r)) => {
                self.cause(match &r.sheet {
                    Some(s) if !r.invalid => format!("There's no sheet called \"{}\".", s),
                    _ => "Cells or a sheet that the formula used have been deleted, so it has #REF! where they were.".into(),
                });
                self.attempt("Press Ctrl+Z if you've just deleted something, or edit the formula to point at the right cells.");
            }
            (XlError::Ref, Expr::Func(n, args)) => {
                let n = n.to_uppercase();
                match (n.as_str(), args.len()) {
                    ("VLOOKUP" | "HLOOKUP", 3..) => {
                        if let (EV::R(_, g), Ok(k)) = (self.cx().eval(&args[1]), self.value(&args[2]).to_number()) {
                            let (have, what) = if n == "VLOOKUP" { (g.cols(), "column") } else { (g.rows(), "row") };
                            self.cause(format!("It asks for {} {} of {}, which has only {}.", what, k, say(&args[1]), have));
                        }
                    }
                    ("INDEX", 2..) => self.cause(format!("It asks for a row or column outside {}.", say(&args[0]))),
                    ("OFFSET", _) => self.cause("It moves off the edge of the sheet.".into()),
                    ("INDIRECT", 1..) => {
                        let v = show(&self.value(&args[0]));
                        self.cause(format!("{} isn't the address of any cells in this workbook.", v));
                    }
                    _ => self.cause(format!("{} was given cells that don't exist.", n)),
                }
            }
            (XlError::Value, Expr::Bin(op, a, b)) => {
                self.texts(&[a, b]);
                if self.causes.is_empty() {
                    self.cause(format!("One side of the {} isn't a number.", match op { BinOp::Add => "+", BinOp::Sub => "-", BinOp::Mul => "*", BinOp::Div => "/", _ => "^" }));
                }
                self.attempt("Put a number there, or use SUM, which leaves text out.");
            }
            (XlError::Value, Expr::Neg(x) | Expr::Pct(x)) => self.texts(&[x]),
            (XlError::Value, Expr::Func(n, args)) => {
                let n = n.to_uppercase();
                match n.as_str() {
                    "FIND" | "SEARCH" if args.len() > 1 => {
                        let (a, b) = (show(&self.value(&args[0])), say(&args[1]));
                        self.cause(format!("{} isn't in {}.", a, b));
                        self.attempt("To show something else when it isn't there, use =IFERROR(…,\"\") round the formula.");
                    }
                    "VALUE" | "DATEVALUE" | "TIMEVALUE" | "NUMBERVALUE" if !args.is_empty() => {
                        let v = show(&self.value(&args[0]));
                        self.cause(format!("{} can't be read as a {}.", v, match n.as_str() { "DATEVALUE" => "date", "TIMEVALUE" => "time", _ => "number" }));
                    }
                    _ => {
                        let a: Vec<&Expr> = args.iter().collect();
                        self.texts(&a);
                        if let Some(h) = crate::formula::help::get(&n) {
                            self.attempt(format!("{} expects {}. See what each part is for in Insert Function (Shift+F3).", n, h.syntax()));
                        }
                        if self.causes.is_empty() {
                            self.cause(format!("{} was given a value of the wrong kind, too many or too few values, or ranges of different sizes.", n));
                        }
                    }
                }
            }
            (XlError::Num, Expr::Func(n, args)) => {
                let n = n.to_uppercase();
                let neg = args.iter().find(|a| self.value(a).to_number().is_ok_and(|v| v < 0.0)).map(|a| (say(a), show(&self.value(a))));
                match (n.as_str(), neg) {
                    ("SQRT" | "LN" | "LOG" | "LOG10", Some((a, v))) => {
                        self.cause(format!("{} can't take a negative number: {} is {}.", n, a, v));
                        self.attempt("Check the sign, or use ABS(…) to take it off.");
                    }
                    ("LN" | "LOG" | "LOG10", None) => self.cause(format!("{} needs a number above 0.", n)),
                    ("IRR" | "XIRR" | "RATE", _) => {
                        self.cause(format!("{} found no rate that fits. The cash flows need at least one amount paid out (negative) and one received (positive).", n));
                        self.attempt("Try giving it a guess, such as 0.1, as its last part.");
                    }
                    ("LARGE" | "SMALL", _) => self.cause(format!("There aren't that many numbers in {}.", args.first().map(say).unwrap_or_default())),
                    ("DATEDIF", _) => self.cause("The start date is after the end date, or the unit isn't one it knows.".into()),
                    _ => self.cause(format!("{} can't give an answer for the numbers it was given.", n)),
                }
            }
            (XlError::Num, Expr::Bin(..)) => self.cause("The result is too large, or it's a root of a negative number.".into()),
            (XlError::Calc, Expr::Func(n, _)) if n.eq_ignore_ascii_case("FILTER") => {
                self.cause("No rows meet FILTER's condition.".into());
                self.attempt("Give it a third part to show instead, such as \"None\".");
            }
            (XlError::Ref, Expr::Err(_)) => {
                self.cause("Cells or a sheet that the formula used have been deleted, so it has #REF! where they were.".into());
                self.attempt("Press Ctrl+Z if you've just deleted something, or edit the formula to point at the right cells.");
            }
            (_, Expr::Err(_)) => self.cause("The error is written in the formula itself.".into()),
            _ => {}
        }
    }
}

/// How many letters differ between two words.
fn strsim(a: &str, b: &str) -> usize {
    let (a, b): (Vec<char>, Vec<char>) = (a.chars().collect(), b.chars().collect());
    let mut row: Vec<usize> = (0..=b.len()).collect();
    for i in 1..=a.len() {
        let mut last = row[0];
        row[0] = i;
        for j in 1..=b.len() {
            let v = (last + (a[i - 1] != b[j - 1]) as usize).min(row[j] + 1).min(row[j - 1] + 1);
            last = row[j];
            row[j] = v;
        }
    }
    row[b.len()]
}

/// What's in the way of a formula's results.
fn blocked(wb: &Workbook, at: Key) -> Option<String> {
    let mut ev = Evaluator::new(wb);
    ev.use_stored = true;
    let (_, arr) = ev.eval_fresh(at.0, at.1, at.2);
    let a = arr?;
    let sh = &wb.sheets[at.0];
    let (r2, c2) = (at.1 as usize + a.rows - 1, at.2 as usize + a.cols - 1);
    if r2 >= crate::address::MAX_ROWS as usize || c2 >= crate::address::MAX_COLS as usize {
        return Some("The results would run off the edge of the sheet.".into());
    }
    let g = crate::address::Range::new(at.1, at.2, r2 as u32, c2 as u32);
    if let Some(m) = sh.merges.iter().find(|m| m.intersect(&g).is_some()) {
        return Some(format!("There are merged cells ({}) where the results go ({}).", m.to_a1(), g.to_a1()));
    }
    sh.cells.range((g.r1, 0)..=(g.r2, u32::MAX)).find(|(k, c)| **k != (at.1, at.2) && g.contains(k.0, k.1) && (c.formula.is_some() || !c.value.is_empty())).map(|(k, _)| format!("The results need {}, and {} isn't empty.", g.to_a1(), crate::address::Range::cell(k.0, k.1).to_a1()))
}

/// Explains the error in a cell. None when there isn't one.
pub fn explain(wb: &Workbook, at: Key) -> Option<Help> {
    let Value::Error(e) = wb.sheets.get(at.0)?.value(at.1, at.2) else { return None };
    let mut seen = HashSet::from([at]);
    let mut k = at;
    let (mut causes, mut tries);
    loop {
        let mut ev = Evaluator::new(wb);
        ev.use_stored = true;
        let mut l = Look { wb, ev, at: k, causes: vec![], tries: vec![], from: None };
        let cell = wb.sheets[k.0].get(k.1, k.2);
        match cell.and_then(|c| c.ast.clone()) {
            Some(a) => {
                if cell.and_then(|c| c.formula.as_deref()).is_some_and(crate::links::has_external) {
                    l.cause("It uses another workbook, which may not be where the link says, or the error is in that workbook.".into());
                    l.attempt("See Data > Edit Links to check the link or update its values.");
                }
                l.dig(&a, e);
                // read some other way (such as through a condition): any cell it reads with this error
                if l.from.is_none() && l.causes.is_empty() {
                    l.from = formula_refs(wb, k, &a).refs.iter().find_map(|(s, g)| filled(wb, &Node { sheet: *s, range: *g }, 20_000).into_iter().find(|x| *x != k && wb.sheets[x.0].value(x.1, x.2) == Value::Error(e)));
                }
            }
            None if cell.is_some_and(|c| c.formula.is_some()) => {
                l.cause("The formula has something in it that Tabula can't read.".into());
                l.attempt("Edit the cell (F2) and check its brackets, commas and quotes.");
            }
            None => {
                l.cause("The error was typed or pasted in as a value, so there's no formula to put right.".into());
                l.attempt("Type the right value over it.");
            }
        }
        if e == XlError::Spill {
            l.causes.extend(blocked(wb, k));
            l.attempt("Clear or move what's in the way, and the results appear.");
        }
        let next = l.from;
        (causes, tries) = (l.causes, l.tries);
        match next {
            Some(n) if seen.len() < 5000 && seen.insert(n) => k = n,
            _ => break,
        }
    }
    let (title, meaning) = general(e);
    let origin = (k != at).then(|| {
        let n = Node::cell(k.0, k.1, k.2);
        (k, if k.0 == at.0 { n.range.to_a1() } else { address(wb, &n) })
    });
    tries.truncate(3);
    Some(Help { code: e.as_str().into(), title: title.into(), meaning: meaning.into(), causes, tries, origin })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn help(cells: &[(&str, &str)]) -> Help {
        let mut wb = Workbook::new();
        let mut last = (0, 0, 0);
        for (a, v) in cells {
            let p = crate::address::parse_range(a).unwrap();
            wb.set_input(0, p.r1, p.c1, v);
            last = (0, p.r1, p.c1);
        }
        wb.recalc_full();
        explain(&wb, last).unwrap_or_else(|| panic!("no error in {:?}: {:?}", cells, wb.sheets[0].value(last.1, last.2)))
    }
    fn why(cells: &[(&str, &str)]) -> String {
        help(cells).causes.join(" ")
    }

    #[test]
    fn dividing() {
        assert_eq!(why(&[("A1", "5"), ("C1", "=A1/B1")]), "It divides by B1, which is empty.");
        assert_eq!(why(&[("A1", "5"), ("B1", "0"), ("C1", "=ROUND(1+A1/B1,2)")]), "It divides by B1, which is 0.");
        assert!(why(&[("A1", "abc"), ("C1", "=AVERAGE(A1:A9)")]).contains("no numbers to average in A1:A9"));
        // only the side of an IF that's used
        assert_eq!(why(&[("A1", "5"), ("C1", "=IF(A1>1,A1/B1,A1/B2)")]), "It divides by B1, which is empty.");
    }

    #[test]
    fn looking_up() {
        let list = [("A1", "apple"), ("A2", "pear "), ("A3", "'42"), ("B1", "1"), ("B2", "2"), ("B3", "3")];
        let with = |f: &str| {
            let mut v = list.to_vec();
            v.push(("D1", f));
            why(&v)
        };
        assert_eq!(with("=VLOOKUP(\"fig\",A1:B3,2,FALSE)"), "It looked for \"fig\" in A1:A3 and didn't find it.");
        assert!(with("=VLOOKUP(\"pear\",A1:B3,2,FALSE)").contains("A2 has nearly the same text"));
        assert!(with("=XLOOKUP(42,A1:A3,B1:B3)").contains("42 is there in A3, but as text"));
        assert!(with("=MATCH(C1,A1:A3,0)").contains("C1, is empty"));
        assert!(with("=VLOOKUP(\"apple\",A1:B3,5,FALSE)").contains("column 5 of A1:B3, which has only 2"));
    }

    #[test]
    fn other_kinds() {
        let h = help(&[("A1", "=SUMM(B1:B3)")]);
        assert!(h.causes[0].contains("SUMM isn't a function"));
        assert_eq!(h.tries[0], "Did you mean SUM?");
        assert!(why(&[("A1", "=Ratee*2")]).contains("no name \"Ratee\""));
        assert_eq!(why(&[("A1", "n/a yet"), ("B1", "=A1+1")]), "A1 is the text \"n/a yet\", where a number is needed.");
        assert!(why(&[("A1", "-4"), ("B1", "=SQRT(A1)")]).contains("A1 is -4"));
        assert!(why(&[("A1", "=#REF!+1")]).contains("deleted"));
        assert!(why(&[("A2", "x"), ("A1", "=SEQUENCE(3)")]).contains("A1:A3, and A2 isn't empty"));
        assert!(why(&[("A1", "#N/A")]).contains("typed or pasted"));
        assert!(why(&[("A1", "abc"), ("B1", "=FIND(\"z\",A1)")]).contains("\"z\" isn't in A1"));
    }

    #[test]
    fn from_another_cell() {
        let h = help(&[("A1", "1"), ("A2", "=A1/B9"), ("A3", "=A2+1"), ("A4", "=SUM(A1:A3)")]);
        assert_eq!(h.origin, Some(((0, 1, 0), "A2".into())));
        assert_eq!(h.causes, ["It divides by B9, which is empty."]);
        let mut wb = Workbook::new();
        wb.set_input(0, 0, 0, "1");
        assert!(explain(&wb, (0, 0, 0)).is_none());
    }
}
