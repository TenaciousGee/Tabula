//! What each worksheet function does and expects: the help in Insert Function, the prompt under a
//! formula as it's typed and the list of functions to complete a name with.

use std::sync::OnceLock;

pub struct Help {
    pub name: &'static str,
    /// The parameters as they're shown, `[…]` for those that can be left out. A last one of `...`
    /// means that those before it go on repeating.
    pub params: Vec<&'static str>,
    pub group: &'static str,
    pub what: &'static str,
    /// What each parameter is, in order (a repeated one has a line of its own only once).
    pub about: Vec<(&'static str, &'static str)>,
    /// A formula that works anywhere.
    pub example: &'static str,
}

/// name(params) | group | what it does | parameter: its help ; … | example
const TABLE: &str = include_str!("help.txt");

pub fn all() -> &'static [Help] {
    static ALL: OnceLock<Vec<Help>> = OnceLock::new();
    ALL.get_or_init(|| {
        let mut v: Vec<Help> = TABLE
            .lines()
            .filter(|l| !l.trim().is_empty() && !l.starts_with('#'))
            .filter_map(|l| {
                let f: Vec<&'static str> = l.split('|').map(str::trim).collect();
                let (name, p) = f.first()?.split_once('(')?;
                let p = p.strip_suffix(')')?;
                Some(Help {
                    name,
                    params: if p.is_empty() { vec![] } else { p.split(", ").collect() },
                    group: f.get(1)?,
                    what: f.get(2)?,
                    about: f.get(3)?.split("; ").filter_map(|a| a.split_once(": ")).collect(),
                    example: f.get(4)?,
                })
            })
            .collect();
        v.sort_by_key(|h| h.name);
        v
    })
}

pub fn get(name: &str) -> Option<&'static Help> {
    let u = name.to_uppercase();
    let u = u.strip_prefix("_XLFN.").unwrap_or(&u);
    let a = all();
    a.binary_search_by(|h| h.name.cmp(u)).ok().map(|i| &a[i])
}

impl Help {
    pub fn syntax(&self) -> String {
        format!("{}({})", self.name, self.params.join(", "))
    }

    /// How many of the parameters at the end repeat.
    fn repeats(&self) -> usize {
        let p = &self.params;
        if p.last() != Some(&"...") {
            return 0;
        }
        // [name2], ... or [range2], [criteria2], ...
        let digit = |s: &str| s.trim_end_matches(']').chars().last().filter(|c| c.is_ascii_digit());
        let last = p.len().checked_sub(2).and_then(|i| digit(p[i]));
        p[..p.len() - 1].iter().rev().take_while(|s| last.is_some() && digit(s) == last).count().max(1)
    }

    /// Which of the parameters shown the i-th argument (from 0) is.
    pub fn param_at(&self, i: usize) -> Option<usize> {
        let n = self.repeats();
        if n == 0 {
            return (i < self.params.len()).then_some(i);
        }
        let fixed = self.params.len() - 1;
        Some(if i < fixed { i } else { fixed - n + (i - fixed) % n })
    }

    /// What the i-th argument is for.
    pub fn about_arg(&self, i: usize) -> Option<(&'static str, &'static str)> {
        let p = self.params.get(self.param_at(i)?)?.trim_matches(['[', ']']);
        let bare = p.trim_end_matches(|c: char| c.is_ascii_digit());
        self.about.iter().find(|a| a.0 == p).or_else(|| self.about.iter().find(|a| a.0.trim_end_matches(|c: char| c.is_ascii_digit()) == bare)).copied()
    }
}

/// Where the cursor is in a formula being typed.
#[derive(Debug, Default, PartialEq)]
pub struct Spot {
    /// The function whose brackets it's within, and which argument (from 0).
    pub inside: Option<(String, usize)>,
    /// The word it's at the end of, which may be the start of a function's name, and where the
    /// word starts.
    pub word: Option<(String, usize)>,
}

/// Works out the place of the cursor (a byte offset) in a formula that may be half written.
pub fn spot(text: &str, caret: usize) -> Spot {
    if !text.starts_with(['=', '+', '-', '@']) || caret == 0 {
        return Spot::default();
    }
    let mut caret = caret.min(text.len());
    while !text.is_char_boundary(caret) {
        caret -= 1;
    }
    let t = &text[..caret];
    let word_char = |c: char| c.is_alphanumeric() || c == '.' || c == '_';
    // open brackets: the function's name (or none), where it starts and the arguments so far
    let mut open: Vec<(Option<(usize, usize)>, usize)> = vec![];
    let (mut quote, mut square) = (None, 0usize);
    let mut word: Option<usize> = None;
    for (i, c) in t.char_indices() {
        if let Some(q) = quote {
            if c == q {
                quote = None;
            }
            continue;
        }
        if square > 0 {
            match c {
                '[' => square += 1,
                ']' => square -= 1,
                _ => {}
            }
            continue;
        }
        if word_char(c) {
            word.get_or_insert(i);
            continue;
        }
        match c {
            '"' | '\'' => quote = Some(c),
            '[' => square = 1,
            '(' => open.push((word.map(|w| (w, i)), 0)),
            '{' => open.push((None, 0)),
            ')' | '}' => {
                open.pop();
            }
            ',' => {
                if let Some(o) = open.last_mut() {
                    o.1 += 1;
                }
            }
            _ => {}
        }
        word = None;
    }
    let mut at = Spot::default();
    if quote.is_none() && square == 0 {
        if let Some(w) = word {
            let s = &t[w..];
            let before = t[..w].chars().last();
            if s.starts_with(|c: char| c.is_alphabetic()) && !matches!(before, Some('$' | '!' | '#' | ']' | '\'' | ':')) && !text[caret..].starts_with(|c: char| word_char(c) || c == '(' || c == '!' || c == '[') {
                at.word = Some((s.to_string(), w));
            }
        }
    }
    at.inside = open.iter().rev().find_map(|(n, a)| n.map(|(from, to)| (t[from..to].to_uppercase(), *a)));
    at
}

/// Functions whose name starts with what's typed, the shortest first.
pub fn starting(word: &str) -> Vec<&'static Help> {
    let u = word.to_uppercase();
    all().iter().filter(|h| h.name.starts_with(&u)).collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::functions::FUNCTION_NAMES;

    #[test]
    fn every_function_has_help() {
        for n in FUNCTION_NAMES {
            let h = get(n).unwrap_or_else(|| panic!("no help for {n}"));
            assert!(h.what.ends_with('.'), "{n}");
            for i in 0..h.params.iter().filter(|p| **p != "...").count() {
                assert!(h.about_arg(i).is_some(), "{n}: argument {i}");
            }
        }
        assert_eq!(all().len(), FUNCTION_NAMES.len());
    }

    #[test]
    fn examples_work() {
        let wb = crate::workbook::Workbook::new();
        for h in all() {
            let v = crate::formula::eval::eval_formula_at(&wb, 0, 9, 9, h.example.trim_start_matches('='));
            let error = matches!(v, crate::value::Value::Error(_));
            assert_eq!(error, h.name == "NA", "{}: {} gives {:?}", h.name, h.example, v);
            assert!(h.example.contains(&format!("{}(", h.name)), "{}", h.name);
        }
    }

    #[test]
    fn finds_the_argument() {
        let at = |t: &str| spot(t, t.len());
        let arg = |n: &str, i| Some((n.to_string(), i));
        assert_eq!(at("=SUM(").inside, arg("SUM", 0));
        assert_eq!(at("=IF(A1>2,\"a,(b\",").inside, arg("IF", 2));
        assert_eq!(at("=IF(SUM(1,2),").inside, arg("IF", 1));
        assert_eq!(at("=IF((1+2").inside, arg("IF", 0));
        assert_eq!(at("=1+vlook").word, Some(("vlook".into(), 3)));
        assert_eq!(at("=SUM(1,ma"), Spot { inside: arg("SUM", 1), word: Some(("ma".into(), 7)) });
        assert_eq!(at("=INDEX({1,2;3,4},").inside, arg("INDEX", 1));
        assert_eq!(at("=SUM(1)"), Spot::default());
        assert_eq!(at("SUM("), Spot::default());
        assert_eq!(at("=SUM(T[a,b],").inside, arg("SUM", 1));
        let h = get("sumifs").unwrap();
        assert_eq!((0..7).filter_map(|i| h.param_at(i)).collect::<Vec<_>>(), [0, 1, 2, 3, 4, 3, 4]);
        assert_eq!(get("SUM").unwrap().param_at(9), Some(1));
        assert_eq!(get("ABS").unwrap().param_at(1), None);
    }
}
