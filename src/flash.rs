//! Flash Fill: works out from one or more examples how a column is made from the text beside it,
//! and does the same for the other rows.
//!
//! A result is put together from pieces: text that's always the same, and parts of the other
//! cells. Where a part starts and ends is described in several ways at once ("the second word",
//! "after the @", "the last four characters"); the descriptions that fit every example stay, and
//! the simplest of them that suits most of the other rows wins.

use crate::address::Range;
use crate::value::Value;
use crate::workbook::Workbook;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

/// The longest result, and the longest source cell, that are looked at (in characters).
const LONGEST: usize = 160;
/// How many of the columns nearest the one to fill are used.
const COLUMNS: usize = 24;
/// Rows used to tell which of the possible rules suits the data.
const TRIED: usize = 24;

#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
enum Kind {
    /// Between spaces.
    Word,
    Letters,
    Digits,
}

/// A place in a text. Counts are from 1, or from the end when negative.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
enum Place {
    At(i32),
    Start(Kind, i32),
    End(Kind, i32),
    Before(char, i32),
    After(char, i32),
    /// So many characters from the piece's other end.
    Long(i32),
}

#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
enum Case {
    Same,
    Upper,
    Lower,
    Title,
}

#[derive(Clone, PartialEq, Eq, Hash, Debug)]
enum Piece {
    Text(String),
    Part { col: usize, from: Place, to: Place, case: Case },
}

/// A cell's text with what's needed to find places in it.
struct Source {
    s: Vec<char>,
    runs: [Vec<(usize, usize)>; 3],
}

fn is(kind: Kind, c: char) -> bool {
    match kind {
        Kind::Word => !c.is_whitespace(),
        Kind::Letters => c.is_alphabetic(),
        Kind::Digits => c.is_ascii_digit(),
    }
}

impl Source {
    fn new(t: &str) -> Source {
        let s: Vec<char> = t.chars().take(LONGEST * 4).collect();
        let runs = [Kind::Word, Kind::Letters, Kind::Digits].map(|k| {
            let mut v = vec![];
            let mut from = None;
            for (i, c) in s.iter().enumerate() {
                match (is(k, *c), from) {
                    (true, None) => from = Some(i),
                    (false, Some(f)) => {
                        v.push((f, i));
                        from = None;
                    }
                    _ => {}
                }
            }
            v.extend(from.map(|f| (f, s.len())));
            v
        });
        Source { s, runs }
    }

    fn find(&self, p: Place) -> Option<usize> {
        let nth = |len: usize, n: i32| if n > 0 { (n as usize <= len).then(|| n as usize - 1) } else { len.checked_sub(n.unsigned_abs() as usize) };
        let sign = |c: char, n: i32| {
            if n > 0 { self.s.iter().enumerate().filter(|x| *x.1 == c).nth(n as usize - 1).map(|x| x.0) } else { self.s.iter().enumerate().rev().filter(|x| *x.1 == c).nth(n.unsigned_abs() as usize - 1).map(|x| x.0) }
        };
        match p {
            Place::At(n) if n >= 0 => (n as usize <= self.s.len()).then_some(n as usize),
            // (-1 is the end, -2 before the last character)
            Place::At(n) => (self.s.len() + 1).checked_sub(n.unsigned_abs() as usize),
            Place::Start(k, n) => nth(self.runs[k as usize].len(), n).map(|i| self.runs[k as usize][i].0),
            Place::End(k, n) => nth(self.runs[k as usize].len(), n).map(|i| self.runs[k as usize][i].1),
            Place::Before(c, n) => sign(c, n),
            Place::After(c, n) => sign(c, n).map(|i| i + 1),
            Place::Long(_) => None,
        }
    }

    /// Every way of saying where a place is, with how far-fetched each is.
    fn describe(&self, at: usize) -> Vec<(Place, u32)> {
        let n = self.s.len();
        let mut v = vec![(Place::At(at as i32), if at == 0 { 0 } else { 60 }), (Place::At(at as i32 - n as i32 - 1), if at == n { 0 } else { 60 })];
        let count = |i: usize, len: usize| [(i as i32 + 1, i as u32 * 3), (i as i32 - len as i32, 2 + (len - 1 - i) as u32 * 3)];
        for (k, cost) in [(Kind::Word, 10), (Kind::Letters, 16), (Kind::Digits, 14)] {
            let r = &self.runs[k as usize];
            if let Some(i) = r.iter().position(|x| x.0 == at) {
                v.extend(count(i, r.len()).map(|(n, c)| (Place::Start(k, n), cost + c)));
            }
            if let Some(i) = r.iter().position(|x| x.1 == at) {
                v.extend(count(i, r.len()).map(|(n, c)| (Place::End(k, n), cost + c)));
            }
        }
        let mut sign = |i: usize, before: bool| {
            let c = self.s[i];
            if c.is_alphanumeric() {
                return;
            }
            let all: Vec<usize> = (0..n).filter(|j| self.s[*j] == c).collect();
            let k = all.iter().position(|j| *j == i).unwrap();
            v.extend(count(k, all.len()).map(|(n, x)| (if before { Place::Before(c, n) } else { Place::After(c, n) }, 13 + x)));
        };
        if at < n {
            sign(at, true);
        }
        if at > 0 {
            sign(at - 1, false);
        }
        v
    }
}

fn cased(s: &[char], c: Case) -> String {
    match c {
        Case::Same => s.iter().collect(),
        Case::Upper => s.iter().flat_map(|c| c.to_uppercase()).collect(),
        Case::Lower => s.iter().flat_map(|c| c.to_lowercase()).collect(),
        Case::Title => {
            let mut new = true;
            let mut o = String::new();
            for c in s {
                if new { o.extend(c.to_uppercase()) } else { o.extend(c.to_lowercase()) }
                new = !c.is_alphanumeric() && *c != '\'';
            }
            o
        }
    }
}

fn make(p: &Piece, row: &[Source]) -> Option<String> {
    match p {
        Piece::Text(t) => Some(t.clone()),
        Piece::Part { col, from, to, case } => {
            let s = &row[*col];
            let (a, b) = match (from, to) {
                (Place::Long(n), t) => {
                    let b = s.find(*t)?;
                    (b.saturating_sub(*n as usize), b)
                }
                (f, Place::Long(n)) => {
                    let a = s.find(*f)?;
                    (a, (a + *n as usize).min(s.s.len()))
                }
                (f, t) => (s.find(*f)?, s.find(*t)?),
            };
            (a < b).then(|| cased(&s.s[a..b], *case))
        }
    }
}

/// A rule that has been worked out.
pub struct Rule {
    pieces: Vec<Piece>,
    /// Good enough to offer without being asked: more than scraps and fixed text.
    pub sure: bool,
}

impl Rule {
    fn run(&self, row: &[Source]) -> Option<String> {
        let v: Option<Vec<String>> = self.pieces.iter().map(|p| make(p, row)).collect();
        v.map(|v| v.concat()).filter(|t| !t.is_empty())
    }

    pub fn apply(&self, row: &[String]) -> Option<String> {
        self.run(&row.iter().map(|t| Source::new(t)).collect::<Vec<_>>())
    }
}

struct Search<'a> {
    rows: &'a [Vec<Source>],
    outs: &'a [Vec<char>],
    tries: &'a [Vec<Source>],
    /// How far each column is from the one filled.
    far: &'a [u32],
    known: HashMap<Vec<usize>, Option<(u32, Rc<Step>)>>,
    fit: HashMap<Piece, u32>,
    left: usize,
}

struct Step {
    piece: Option<Piece>,
    next: Option<Rc<Step>>,
}

impl Search<'_> {
    /// The cheapest way to make the rest of every example, from where each has got to.
    fn best(&mut self, at: Vec<usize>) -> Option<(u32, Rc<Step>)> {
        if at.iter().zip(self.outs).all(|(a, o)| *a == o.len()) {
            return Some((0, Rc::new(Step { piece: None, next: None })));
        }
        if at.iter().zip(self.outs).any(|(a, o)| *a >= o.len()) {
            return None;
        }
        if let Some(k) = self.known.get(&at) {
            return k.clone();
        }
        if self.left == 0 {
            return None;
        }
        self.left -= 1;
        // the cheapest piece for each place it can lead to
        let mut ways: HashMap<Vec<usize>, (u32, Piece)> = HashMap::new();
        let mut offer = |to: Vec<usize>, cost: u32, p: Piece| {
            let e = ways.entry(to).or_insert_with(|| (cost, p.clone()));
            if cost < e.0 {
                *e = (cost, p);
            }
        };
        let out: &[char] = &self.outs[0][at[0]..];
        // ---- the same text every time: up to a letter or digit, or one run of them
        let first = out[0].is_alphanumeric();
        for n in 1..=out.len() {
            if out[n - 1].is_alphanumeric() != first {
                break;
            }
            if !at.iter().zip(self.outs).all(|(a, o)| o[*a..].starts_with(&out[..n])) {
                break;
            }
            let cost = if first { 80 + 120 * n as u32 } else { 20 + 6 * n as u32 };
            offer(at.iter().map(|a| a + n).collect(), cost, Piece::Text(out[..n].iter().collect()));
        }
        // ---- parts of the cells in the row
        let same = |a: char, b: char| a == b || a.to_lowercase().eq(b.to_lowercase());
        let mut seen: HashSet<Piece> = HashSet::new();
        for col in 0..self.rows[0].len() {
            let src = &self.rows[0][col];
            let far = 8 * self.far[col].min(6);
            for a in 0..src.s.len() {
                let most = src.s[a..].iter().zip(out).take_while(|(x, y)| same(**x, **y)).count();
                if most == 0 {
                    continue;
                }
                let starts = src.describe(a);
                for n in 1..=most {
                    let b = a + n;
                    let (want, have) = (&out[..n], &src.s[a..b]);
                    let edge = |i: usize| i == 0 || i == src.s.len() || src.s[i - 1].is_alphanumeric() != src.s[i].is_alphanumeric() || src.s[i - 1].is_alphabetic() != src.s[i].is_alphabetic();
                    // (a scrap from the middle of a word is hardly ever meant, unless it's of digits)
                    let digits = have.iter().all(|c| c.is_ascii_digit());
                    if !edge(a) && !edge(b) && !digits {
                        continue;
                    }
                    let text: String = want.iter().collect();
                    let cases: Vec<(Case, u32)> = [(Case::Same, 0), (Case::Title, 25), (Case::Upper, 26), (Case::Lower, 26)].into_iter().filter(|(c, _)| cased(have, *c) == text).collect();
                    if cases.is_empty() {
                        continue;
                    }
                    let scrap = if n == 1 && !(edge(a) && edge(b)) { 25 } else { 0 };
                    let mut pairs: Vec<(Place, Place, u32)> = vec![];
                    let ends = src.describe(b);
                    for (p, x) in &starts {
                        for (q, y) in &ends {
                            pairs.push((*p, *q, x + y));
                        }
                        pairs.push((*p, Place::Long(n as i32), x + 32));
                    }
                    pairs.extend(ends.iter().map(|(q, y)| (Place::Long(n as i32), *q, y + 32)));
                    for (from, to, cost) in pairs {
                        for (case, extra) in &cases {
                            let p = Piece::Part { col, from, to, case: *case };
                            if !seen.insert(p.clone()) {
                                continue;
                            }
                            let mut next = vec![at[0] + n];
                            let ok = (1..self.rows.len()).all(|k| match make(&p, &self.rows[k]) {
                                Some(t) => {
                                    let t: Vec<char> = t.chars().collect();
                                    next.push(at[k] + t.len());
                                    self.outs[k][at[k]..].starts_with(&t)
                                }
                                None => false,
                            });
                            if ok {
                                // how many of the rows still to fill lack such a part
                                let miss = {
                                    let tries = self.tries;
                                    *self.fit.entry(p.clone()).or_insert_with(|| if tries.is_empty() { 0 } else { (tries.iter().filter(|r| make(&p, r).is_none()).count() * 90 / tries.len()) as u32 })
                                };
                                offer(next, 40 + cost + extra + far + scrap + miss, p);
                            }
                        }
                    }
                }
            }
        }
        let mut found: Option<(u32, Rc<Step>)> = None;
        let mut ways: Vec<_> = ways.into_iter().collect();
        ways.sort_by(|a, b| (a.1.0, &a.0).cmp(&(b.1.0, &b.0)));
        for (to, (cost, piece)) in ways {
            if found.as_ref().is_some_and(|f| f.0 <= cost) {
                break;
            }
            if let Some((rest, next)) = self.best(to) {
                if found.as_ref().is_none_or(|f| cost + rest < f.0) {
                    found = Some((cost + rest, Rc::new(Step { piece: Some(piece), next: Some(next) })));
                }
            }
        }
        self.known.insert(at, found.clone());
        found
    }
}

/// Works out a rule from examples (a row's texts and what's made of them). `others` are rows it's
/// to be used for, and `far` how far away each column is.
pub fn learn(examples: &[(Vec<String>, String)], others: &[Vec<String>], far: &[u32]) -> Option<Rule> {
    if examples.is_empty() || examples.iter().any(|(_, o)| o.is_empty() || o.chars().count() > LONGEST) {
        return None;
    }
    let src = |v: &Vec<String>| v.iter().map(|t| Source::new(t)).collect::<Vec<_>>();
    // the shortest first: it has the fewest pieces to try
    let mut ex: Vec<&(Vec<String>, String)> = examples.iter().collect();
    ex.sort_by_key(|e| e.1.len());
    ex.truncate(40);
    let rows: Vec<Vec<Source>> = ex.iter().map(|e| src(&e.0)).collect();
    let outs: Vec<Vec<char>> = ex.iter().map(|e| e.1.chars().collect()).collect();
    let step = (others.len() / TRIED).max(1);
    let tries: Vec<Vec<Source>> = others.iter().step_by(step).take(TRIED).map(src).collect();
    let mut s = Search { rows: &rows, outs: &outs, tries: &tries, far, known: HashMap::new(), fit: HashMap::new(), left: 4000 };
    let (_, mut at) = s.best(vec![0; ex.len()])?;
    let mut pieces = vec![];
    while let Some(p) = &at.piece {
        pieces.push(p.clone());
        let next = at.next.clone()?;
        at = next;
    }
    // nothing taken from the row: it's no pattern
    let parts: Vec<&Piece> = pieces.iter().filter(|p| matches!(p, Piece::Part { .. })).collect();
    if parts.is_empty() {
        return None;
    }
    let whole = |p: &&Piece| matches!(p, Piece::Part { from, to, .. } if !matches!(from, Place::Long(_)) && !matches!(to, Place::Long(_)));
    let sure = parts.iter().any(|p| whole(p)) && parts.len() <= 6;
    Some(Rule { pieces, sure })
}

/// What Flash Fill would put in, by row.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Found {
    pub col: u32,
    pub cells: Vec<(u32, String)>,
    /// Whether they're to be text whatever they look like, as the examples are.
    pub text: bool,
    pub sure: bool,
}

/// Works out the blank cells of a column from those filled in and the columns beside it.
///
/// `typed` is an entry still being typed at (r, c): its row is worked out too, and has to start
/// with what's typed. `within` limits the rows filled.
pub fn suggest(wb: &Workbook, si: usize, r: u32, c: u32, typed: Option<&str>, within: Option<(u32, u32)>) -> Option<Found> {
    let sh = &wb.sheets[si];
    // the block of data the column belongs to
    let table = sh.table_at(r, c).map(|t| t.data());
    let reg = table.unwrap_or_else(|| sh.current_region(r, c));
    if reg.rows() < 2 || reg.cols() < 2 {
        return None;
    }
    let text = |r: u32, c: u32| wb.display(si, r, c).text.trim().to_string();
    let mut cols: Vec<u32> = (reg.c1..=reg.c2).filter(|x| *x != c).collect();
    cols.sort_by_key(|x| (x.abs_diff(c), *x));
    // the columns next to it, as far as the first empty one on each side
    let blank = |x: u32| sh.cells.range((reg.r1, 0)..=(reg.r2, u32::MAX)).all(|(k, v)| k.1 != x || v.value.is_empty());
    let wide = Range { r1: reg.r1, c1: reg.c1, r2: reg.r2, c2: reg.c2 };
    let left = (wide.c1..c).rev().take_while(|x| c - x <= COLUMNS as u32).find(|x| blank(*x)).map_or(wide.c1, |x| x + 1);
    let right = (c + 1..=wide.c2).take_while(|x| x - c <= COLUMNS as u32).find(|x| blank(*x)).map_or(wide.c2 + 1, |x| x);
    cols.retain(|x| (left..right).contains(x));
    cols.truncate(COLUMNS);
    if cols.is_empty() {
        return None;
    }
    let far: Vec<u32> = cols.iter().map(|x| x.abs_diff(c) - 1).collect();
    let row = |r: u32| cols.iter().map(|x| text(r, *x)).collect::<Vec<String>>();
    let mut given: Vec<(u32, Vec<String>, String)> = vec![];
    let mut blanks: Vec<u32> = vec![];
    let mut as_text = false;
    for i in reg.r1..=reg.r2 {
        if sh.filtered_rows.contains(&i) || (typed.is_some() && i == r) {
            continue;
        }
        match sh.get(i, c) {
            Some(cell) if !cell.value.is_empty() || cell.formula.is_some() => {
                // a column of formulas isn't filled by example
                if cell.formula.is_some() || sh.is_spill_target(i, c) {
                    return None;
                }
                let t = text(i, c);
                if !t.is_empty() && !matches!(cell.value, Value::Error(_)) {
                    // (the text as it is, for a long one that's cut short)
                    given.push((i, row(i), t));
                    if i > reg.r1 || given.len() == 1 {
                        as_text = matches!(cell.value, Value::Text(_));
                    }
                }
            }
            _ if sh.merge_at(i, c).is_some() => {}
            _ => blanks.push(i),
        }
    }
    let first = given.first()?.0;
    // what's above the first example is left: it's most likely headings
    blanks.retain(|i| *i > first && within.is_none_or(|(a, b)| (a..=b).contains(i)));
    let work = |given: &[(u32, Vec<String>, String)], extra: Option<&str>| -> Option<Found> {
        let mut ex: Vec<(Vec<String>, String)> = given.iter().map(|g| (g.1.clone(), g.2.clone())).collect();
        ex.extend(extra.map(|t| (row(r), t.to_string())));
        let filled: Vec<(u32, Vec<String>)> = blanks.iter().map(|i| (*i, row(*i))).filter(|x| x.1.iter().any(|t| !t.is_empty())).collect();
        let step = (filled.len() / TRIED).max(1);
        let others: Vec<Vec<String>> = filled.iter().step_by(step).take(TRIED).map(|x| x.1.clone()).collect();
        let rule = learn(&ex, &others, &far)?;
        let mut cells: Vec<(u32, String)> = filled.iter().filter_map(|(i, v)| rule.apply(v).map(|t| (*i, t))).collect();
        let sure = rule.sure && cells.len() * 2 >= filled.len();
        if typed.is_some() {
            let own = match extra {
                Some(t) => t.to_string(),
                None => rule.apply(&row(r))?,
            };
            if !typed.is_some_and(|t| own.starts_with(t)) {
                return None;
            }
            cells.insert(0, (r, own));
        }
        Some(Found { col: c, cells, text: as_text, sure })
    };
    let mut tries: Vec<&[(u32, Vec<String>, String)]> = vec![&given];
    // the first row may be a heading, which follows no rule
    if table.is_none() && given.len() > 1 && first == reg.r1 {
        tries.push(&given[1..]);
    }
    for g in &tries {
        if let Some(f) = work(g, None) {
            return Some(f).filter(|f| !f.cells.is_empty());
        }
    }
    // the entry may show what the examples so far left open
    let whole = typed.filter(|t| t.chars().count() > 2)?;
    tries.into_iter().find_map(|g| work(g, Some(whole)))
}

/// Puts the results in. Returns how many cells changed.
pub fn put(wb: &mut Workbook, si: usize, f: &Found) -> usize {
    for (r, t) in &f.cells {
        if f.text && wb.style(wb.sheets[si].style_id(*r, f.col)).num_fmt != "@" {
            let c = wb.sheets[si].cell_mut(*r, f.col);
            c.value = Value::Text(t.clone());
            (c.formula, c.ast) = (None, None);
        } else {
            // (a result that starts with = is still text)
            let t = if t.starts_with(['=', '+']) { format!("'{}", t) } else { t.clone() };
            wb.set_input(si, *r, f.col, &t);
        }
    }
    f.cells.len()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Fills the rows without a result from those with one.
    fn fill(rows: &[(&[&str], &str)]) -> Vec<String> {
        let mut wb = Workbook::new();
        let c = rows[0].0.len() as u32;
        for (r, (v, out)) in rows.iter().enumerate() {
            for (k, t) in v.iter().enumerate() {
                wb.sheets[0].cell_mut(r as u32, k as u32).value = Value::Text(t.to_string());
            }
            if !out.is_empty() {
                wb.sheets[0].cell_mut(r as u32, c).value = Value::Text(out.to_string());
            }
        }
        suggest(&wb, 0, rows.len() as u32 - 1, c, None, None).map(|f| f.cells.into_iter().map(|x| x.1).collect()).unwrap_or_default()
    }

    #[test]
    fn names() {
        // one example is enough for these
        assert_eq!(fill(&[(&["Nancy", "Freehafer"], "Nancy Freehafer"), (&["Andy", "Kim"], ""), (&["Jo", "Van Dyke"], "")]), ["Andy Kim", "Jo Van Dyke"]);
        assert_eq!(fill(&[(&["Nancy Freehafer"], "Nancy"), (&["Andy Kim"], ""), (&["Mariya Sergienko"], "")]), ["Andy", "Mariya"]);
        assert_eq!(fill(&[(&["Nancy Freehafer"], "Freehafer"), (&["Andy B Kim"], "")]), ["Kim"]);
        assert_eq!(fill(&[(&["Freehafer, Nancy"], "Nancy Freehafer"), (&["Van Dyke, Jo"], "")]), ["Jo Van Dyke"]);
        assert_eq!(fill(&[(&["Nancy Freehafer"], "N. Freehafer"), (&["Andy Kim"], "")]), ["A. Kim"]);
        assert_eq!(fill(&[(&["Nancy Freehafer"], "NF"), (&["Andy Kim"], "")]), ["AK"]);
        assert_eq!(fill(&[(&["Nancy", "Freehafer"], "FREEHAFER, Nancy"), (&["Andy", "Kim"], "")]), ["KIM, Andy"]);
        assert_eq!(fill(&[(&["nancy freehafer"], "Nancy Freehafer"), (&["andy kim"], "")]), ["Andy Kim"]);
        // a heading doesn't count as an example
        assert_eq!(fill(&[(&["First", "Last"], "Whole name"), (&["Nancy", "Freehafer"], "Nancy Freehafer"), (&["Andy", "Kim"], "")]), ["Andy Kim"]);
    }

    #[test]
    fn codes() {
        assert_eq!(fill(&[(&["nancy.f@example.com"], "example.com"), (&["andy@shop.co.uk"], "")]), ["shop.co.uk"]);
        assert_eq!(fill(&[(&["nancy.freehafer@example.com"], "Nancy Freehafer"), (&["andy.kim@shop.co.uk"], "")]), ["Andy Kim"]);
        assert_eq!(fill(&[(&["Nancy", "Freehafer"], "nancy.freehafer@example.com"), (&["Andy", "Kim"], "")]), ["andy.kim@example.com"]);
        assert_eq!(fill(&[(&["2065550147"], "(206) 555-0147"), (&["3125559876"], "")]), ["(312) 555-9876"]);
        assert_eq!(fill(&[(&["AB-1234-X"], "1234"), (&["CDE-77-Y"], "")]), ["77"]);
        assert_eq!(fill(&[(&["25/12/2026"], "2026"), (&["01/02/1999"], "")]), ["1999"]);
        assert_eq!(fill(&[(&["Order 5521 (paid)"], "paid"), (&["Order 9 (not paid)"], "")]), ["not paid"]);
        assert_eq!(fill(&[(&["10 High Street, Leeds, LS1 4AB"], "LS1 4AB"), (&["2 Mill Lane, York, YO1 7HH"], "")]), ["YO1 7HH"]);
    }

    #[test]
    fn a_second_example_settles_it() {
        // the first alone could be the first or the shorter part
        let v = fill(&[(&["Ann Ann", "x"], "Ann"), (&["Bob Hill", "y"], "Hill"), (&["Cy Lee", "z"], "")]);
        assert_eq!(v, ["Lee"]);
    }

    #[test]
    fn no_pattern() {
        assert!(fill(&[(&["Nancy"], "zebra"), (&["Andy"], "")]).is_empty());
        assert!(fill(&[(&["Nancy Hill"], "Nancy"), (&["Andy Kim"], "lamp"), (&["Jo Lee"], "")]).is_empty());
    }

    #[test]
    fn while_typing() {
        let mut wb = Workbook::new();
        for (r, (a, b)) in [("Nancy", "Freehafer"), ("Andy", "Kim"), ("Jan", "Kotas")].iter().enumerate() {
            wb.set_input(0, r as u32, 0, a);
            wb.set_input(0, r as u32, 1, b);
        }
        wb.set_input(0, 0, 2, "Nancy Freehafer");
        let f = suggest(&wb, 0, 1, 2, Some("An"), None).unwrap();
        assert!(f.sure);
        assert_eq!(f.cells, [(1, "Andy Kim".to_string()), (2, "Jan Kotas".to_string())]);
        assert!(suggest(&wb, 0, 1, 2, Some("Zo"), None).is_none());
        assert_eq!(put(&mut wb, 0, &f), 2);
        assert_eq!(wb.sheets[0].value(2, 2), Value::Text("Jan Kotas".into()));
    }

    #[test]
    fn numbers_stay_numbers() {
        let mut wb = Workbook::new();
        for (r, t) in ["AB-1234-X", "CD-0077-Y"].iter().enumerate() {
            wb.set_input(0, r as u32, 0, t);
        }
        wb.set_input(0, 0, 1, "1234");
        let f = suggest(&wb, 0, 1, 1, None, None).unwrap();
        put(&mut wb, 0, &f);
        assert_eq!(wb.sheets[0].value(1, 1), Value::Number(77.0));
    }

    #[test]
    fn quick_on_long_text() {
        let a = "The quick brown fox jumps over the lazy dog, and then the slow red hen walks round the old barn (twice) at 10:45 on Monday";
        let t = std::time::Instant::now();
        fill(&[(&[a, a, a], a), (&[a, a, a], "")]);
        fill(&[(&[a, a, a], "Quick fox 10 dog barn Monday hen old red"), (&[a, a, a], "")]);
        assert!(t.elapsed().as_secs_f32() < 10.0, "{:?}", t.elapsed());
        eprintln!("{:?}", t.elapsed());
    }

    #[test]
    fn quick_on_a_long_column() {
        let mut wb = Workbook::new();
        for r in 0..30_000u32 {
            wb.sheets[0].cell_mut(r, 0).value = Value::Text(format!("Name{} Family{}", r, r * 7));
            wb.sheets[0].cell_mut(r, 1).value = Value::Text(format!("Place {}", r % 90));
        }
        wb.set_input(0, 0, 2, "Family0");
        let t = std::time::Instant::now();
        let f = suggest(&wb, 0, 1, 2, Some("Fam"), None).unwrap();
        assert_eq!(f.cells.len(), 29_999);
        eprintln!("30,000 rows: {:?}", t.elapsed());
        assert!(t.elapsed().as_secs() < 5);
    }
}
