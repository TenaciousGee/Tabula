//! Telling when two pieces of text are nearly the same: what the FUZZY functions and Fix
//! Misspellings go by.
//!
//! The distance is Damerau-Levenshtein (optimal string alignment): how many letters have to be
//! added, taken out, changed or swapped with the next to turn one into the other. Capitals,
//! accents and extra spaces don't count.

use std::collections::HashMap;

/// How alike two entries have to be to be a close match, unless the user says otherwise.
pub const CLOSE: f64 = 0.75;

fn plain(c: char) -> &'static str {
    match c {
        'à' | 'á' | 'â' | 'ã' | 'ä' | 'å' | 'ā' | 'ă' | 'ą' => "a",
        'ç' | 'ć' | 'č' => "c",
        'ď' | 'đ' | 'ð' => "d",
        'è' | 'é' | 'ê' | 'ë' | 'ē' | 'ė' | 'ę' | 'ě' => "e",
        'ğ' => "g",
        'ì' | 'í' | 'î' | 'ï' | 'ī' | 'į' | 'ı' => "i",
        'ł' | 'ľ' | 'ĺ' => "l",
        'ñ' | 'ń' | 'ň' => "n",
        'ò' | 'ó' | 'ô' | 'õ' | 'ö' | 'ø' | 'ō' | 'ő' => "o",
        'ř' | 'ŕ' => "r",
        'ś' | 'š' | 'ş' | 'ș' => "s",
        'ť' | 'ţ' | 'ț' => "t",
        'ù' | 'ú' | 'û' | 'ü' | 'ū' | 'ů' | 'ű' => "u",
        'ý' | 'ÿ' => "y",
        'ź' | 'ż' | 'ž' => "z",
        'æ' => "ae",
        'œ' => "oe",
        'ß' => "ss",
        '’' | '‘' => "'",
        '\u{2013}' | '\u{2014}' => "-",
        // accents written as characters of their own
        '\u{300}'..='\u{36f}' => "",
        _ => "\0",
    }
}

/// Text as it's compared: small letters without accents, and single spaces.
pub fn normal(s: &str) -> Vec<char> {
    let mut out: Vec<char> = Vec::with_capacity(s.len());
    for c in s.chars().flat_map(|c| c.to_lowercase()) {
        if c.is_whitespace() {
            if out.last().is_some_and(|l| *l != ' ') {
                out.push(' ');
            }
            continue;
        }
        if c.is_ascii() {
            out.push(c);
            continue;
        }
        match plain(c) {
            "\0" => out.push(c),
            p => out.extend(p.chars()),
        }
    }
    if out.last() == Some(&' ') {
        out.pop();
    }
    out
}

/// The changes between two pieces of text, or None if there are more than `most`.
fn distance_within(a: &[char], b: &[char], most: usize) -> Option<usize> {
    if a.len().abs_diff(b.len()) > most {
        return None;
    }
    let mut two: Vec<usize> = vec![];
    let mut last: Vec<usize> = (0..=b.len()).collect();
    for i in 1..=a.len() {
        let mut now = vec![i; b.len() + 1];
        for j in 1..=b.len() {
            let same = a[i - 1] == b[j - 1];
            let mut d = (last[j] + 1).min(now[j - 1] + 1).min(last[j - 1] + !same as usize);
            if i > 1 && j > 1 && a[i - 1] == b[j - 2] && a[i - 2] == b[j - 1] {
                d = d.min(two[j - 2] + 1);
            }
            now[j] = d;
        }
        if now.iter().min().is_some_and(|m| *m > most) && last.iter().min().is_some_and(|m| *m > most) {
            return None;
        }
        two = std::mem::replace(&mut last, now);
    }
    last.last().copied().filter(|d| *d <= most)
}

pub fn distance(a: &str, b: &str) -> usize {
    distance_within(&normal(a), &normal(b), usize::MAX - 1).unwrap_or(0)
}

/// The words in order of the alphabet, to compare entries with their words the other way round.
fn sorted(a: &[char]) -> Option<Vec<char>> {
    let mut w: Vec<&[char]> = a.split(|c| *c == ' ' || *c == ',').filter(|w| !w.is_empty()).collect();
    if w.len() < 2 {
        return None;
    }
    w.sort();
    Some(w.join(&' '))
}

/// What the same words in another order lose.
const ORDER: f64 = 0.05;

/// How alike, from 0 to 1. Less than `least` may come back as 0, which is quicker.
fn alike(a: &[char], b: &[char], least: f64) -> f64 {
    let n = a.len().max(b.len());
    if n == 0 {
        return 1.0;
    }
    if a.is_empty() || b.is_empty() {
        return 0.0;
    }
    let one = |a: &[char], b: &[char], least: f64| {
        let n = a.len().max(b.len());
        // (a little over, so that rounding never turns a match away)
        let most = ((1.0 - least).max(0.0) * n as f64 + 1e-9).floor() as usize;
        distance_within(a, b, most).map_or(0.0, |d| 1.0 - d as f64 / n as f64)
    };
    let s = one(a, b, least);
    if s >= 1.0 - ORDER {
        return s;
    }
    match (sorted(a), sorted(b)) {
        (Some(x), Some(y)) if x != a || y != b => s.max(one(&x, &y, (least + ORDER).min(1.0)) - ORDER),
        _ => s,
    }
}

pub fn similarity(a: &str, b: &str) -> f64 {
    alike(&normal(a), &normal(b), 0.0)
}

/// A value to look for among many.
pub struct Wanted {
    text: Vec<char>,
    least: f64,
}

impl Wanted {
    pub fn new(text: &str, least: f64) -> Wanted {
        Wanted { text: normal(text), least }
    }

    /// How alike an entry is, if it's alike enough.
    pub fn score(&self, entry: &str) -> Option<f64> {
        let s = alike(&self.text, &normal(entry), self.least);
        (s >= self.least - 1e-9 && s > 0.0).then_some(s)
    }
}

// ---------------------------------------------------------------------------
// Fix Misspellings
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, PartialEq)]
pub struct Fix {
    pub from: String,
    pub to: String,
    /// How many cells have it.
    pub count: usize,
    pub score: f64,
    /// Clear enough to suggest: a spelling that's on the list of right ones, or used more.
    pub sure: bool,
}

/// How many different entries are compared with one another.
pub const MOST: usize = 20_000;

/// The numbers in an entry: "Unit 12" isn't a misspelling of "Unit 13".
fn digits(s: &[char]) -> Vec<char> {
    s.iter().copied().filter(|c| c.is_numeric()).collect()
}

/// Entries that look like misspellings of another. `known` are the right spellings; without
/// them, the spellings used most are taken to be right.
pub fn misspelt(entries: &[(String, usize)], known: Option<&[String]>, least: f64) -> Vec<Fix> {
    use rayon::prelude::*;
    struct E<'a> {
        text: &'a str,
        n: Vec<char>,
        digits: Vec<char>,
        count: usize,
    }
    let make = |text: &'_ str, count: usize| {
        let n = normal(text);
        (digits(&n), n, count)
    };
    let mut all: Vec<E> = entries.iter().map(|(t, c)| { let (digits, n, count) = make(t, *c); E { text: t, n, digits, count } }).filter(|e| e.n.iter().any(|c| c.is_alphabetic())).collect();
    // the most used first; among equals, the one that comes first in the data
    all.sort_by_key(|e| std::cmp::Reverse(e.count));
    all.truncate(MOST);
    let best = |e: &E, among: &[E]| -> Option<(usize, f64)> {
        let mut found: Option<(usize, f64)> = None;
        for (i, k) in among.iter().enumerate() {
            let need = found.map_or(least, |f| f.1);
            if k.digits != e.digits || (k.n.len().abs_diff(e.n.len())) as f64 > (1.0 - need) * k.n.len().max(e.n.len()) as f64 + 1e-9 {
                continue;
            }
            let s = alike(&e.n, &k.n, need);
            if s >= least - 1e-9 && found.is_none_or(|f| s > f.1 + 1e-9) {
                found = Some((i, s));
            }
        }
        found
    };
    let mut out: Vec<Fix> = match known {
        Some(k) => {
            let k: Vec<E> = k.iter().map(|t| { let (digits, n, count) = make(t, 0); E { text: t, n, digits, count } }).filter(|e| !e.n.is_empty()).collect();
            let right: std::collections::HashSet<&str> = k.iter().map(|e| e.text).collect();
            all.par_iter()
                .filter(|e| !right.contains(e.text))
                .filter_map(|e| best(e, &k).map(|(i, score)| Fix { from: e.text.into(), to: k[i].text.into(), count: e.count, score, sure: true }))
                .collect()
        }
        None => {
            let near: Vec<Option<(usize, f64)>> = (0..all.len()).into_par_iter().map(|i| best(&all[i], &all[..i])).collect();
            let mut out = vec![];
            for (i, m) in near.iter().enumerate() {
                let Some((mut j, score)) = *m else { continue };
                // a misspelling of a misspelling goes to the right one, if it's near enough too
                while let Some((k, _)) = near[j] {
                    if alike(&all[i].n, &all[k].n, least) < least - 1e-9 {
                        break;
                    }
                    j = k;
                }
                let (e, k) = (&all[i], &all[j]);
                if near[j].is_some() {
                    continue;
                }
                let score = if near[i].is_some_and(|n| n.0 == j) { score } else { alike(&e.n, &k.n, least) };
                out.push(Fix { from: e.text.into(), to: k.text.into(), count: e.count, score, sure: k.count > e.count });
            }
            out
        }
    };
    let order: HashMap<&str, usize> = entries.iter().enumerate().map(|(i, e)| (e.0.as_str(), i)).collect();
    out.sort_by(|a, b| b.sure.cmp(&a.sure).then(crate::value::cmp_text_ci(&a.to, &b.to)).then(b.score.total_cmp(&a.score)).then(order.get(a.from.as_str()).cmp(&order.get(b.from.as_str()))));
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn distances() {
        for (a, b, d) in [("France", "Rfance", 1), ("France", "franec", 1), ("kitten", "sitting", 3), ("", "abc", 3), ("Same", " same ", 0), ("São Paulo", "sao  paulo", 0), ("ab", "ba", 1), ("Germany", "Germny", 1)] {
            assert_eq!(distance(a, b), d, "{a} {b}");
            assert_eq!(distance(b, a), d, "{b} {a}");
        }
        assert!((similarity("France", "Rfance") - 5.0 / 6.0).abs() < 1e-9);
        assert_eq!(similarity("France", "FRANCE"), 1.0);
        assert!((similarity("John Smith", "Smith, John") - 0.95).abs() < 1e-9);
        assert!(similarity("France", "Germany") < 0.4);
        // the quick way agrees with the slow way
        for (a, b) in [("Untied Kingdm", "United Kingdom"), ("Iran", "Iraq"), ("a", "b"), ("Smith John", "Jon Smith")] {
            let s = similarity(a, b);
            assert_eq!(Wanted::new(a, 0.5).score(b), (s >= 0.5).then_some(s), "{a} {b}");
        }
    }

    #[test]
    fn misspellings() {
        let e: Vec<(String, usize)> = [("France", 9), ("Rfance", 1), ("franec", 2), ("Germany", 5), ("Germny", 1), ("Spain", 3), ("Unit 12", 4), ("Unit 13", 1), ("france", 1), ("2024", 3), ("2025", 1)].iter().map(|(t, n)| (t.to_string(), *n)).collect();
        let f = misspelt(&e, None, CLOSE);
        let got: Vec<(&str, &str, bool)> = f.iter().map(|f| (f.from.as_str(), f.to.as_str(), f.sure)).collect();
        assert_eq!(got, [("france", "France", true), ("Rfance", "France", true), ("franec", "France", true), ("Germny", "Germany", true)]);
        let known = ["France".to_string(), "Spain".to_string(), "Germany".into()];
        let f = misspelt(&[("Spian".into(), 7), ("Spain".into(), 1), ("Portugal".into(), 1)], Some(&known), CLOSE);
        assert_eq!((f.len(), f[0].from.as_str(), f[0].to.as_str(), f[0].count), (1, "Spian", "Spain", 7));
        // neither used more than the other: found, but not taken for granted
        assert!(!misspelt(&[("Smith".into(), 1), ("Smyth".into(), 1)], None, CLOSE)[0].sure);
    }
}
