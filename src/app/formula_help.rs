//! Help with formulas: the prompt and the list of functions while one is typed, and the pane in
//! Insert Function.

use super::App;
use super::formula_hl::md_escape;
use crate::{ArgVM, Dlg, HintVM, State};
use slint::{ComponentHandle, Model, ModelRc, SharedString, VecModel};
use tabula::formula::help;

/// How many of the list's entries show at once.
const SHOWN: usize = 9;

fn styled(md: &str) -> slint::StyledText {
    slint::StyledText::from_markdown(md).unwrap_or_default()
}

/// SUMIF(range, criteria, [sum_range]) with one parameter in bold.
fn syntax_md(h: &help::Help, now: Option<usize>) -> String {
    let mut md = String::new();
    md_escape(h.name, &mut md);
    md.push_str("\\(");
    for (i, p) in h.params.iter().enumerate() {
        if i > 0 {
            md.push_str(", ");
        }
        if now == Some(i) {
            md.push_str("**");
            md_escape(p, &mut md);
            md.push_str("**");
        } else {
            md_escape(p, &mut md);
        }
    }
    md.push_str("\\)");
    md
}

#[derive(Clone, Debug, Default)]
pub struct Hints {
    /// What the word at the cursor may become: the name, whether it's a function and what it does.
    list: Vec<(String, bool, String)>,
    sel: usize,
    /// Where the word is in the formula.
    word: (usize, usize),
    /// The text for which Esc closed the list.
    closed: String,
}

impl App {
    /// The cursor has moved in the formula being typed, or its text has changed.
    pub fn update_hints(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let old = std::mem::take(&mut self.hints);
        let text = if self.edit.is_some() && self.settings.formula_help { self.edit_text() } else { String::new() };
        let caret = (st.get_edit_cursor().max(0) as usize).min(text.len());
        let at = help::spot(&text, caret);
        // ---- the function it's in
        let found = at.inside.as_ref().and_then(|(n, i)| help::get(n).map(|h| (h, *i)));
        match found {
            Some((h, i)) => {
                let p = h.param_at(i);
                st.set_hint_syntax(styled(&syntax_md(h, p)));
                let mut md = String::new();
                match h.about_arg(i) {
                    Some((n, t)) => {
                        md.push_str("**");
                        // (number3, not number1, for the third)
                        let n = p.and_then(|p| h.params.get(p)).map_or(n, |x| x.trim_matches(['[', ']']));
                        md_escape(n, &mut md);
                        md.push_str("**: ");
                        md_escape(t, &mut md);
                    }
                    None if h.params.is_empty() => md.push_str("It has nothing to fill in: close the bracket\\."),
                    None => md.push_str("That's more than the function takes\\."),
                }
                st.set_hint_about(styled(&md));
                st.set_hint_on(true);
            }
            None => st.set_hint_on(false),
        }
        // ---- what the word may be
        self.hints.closed = if old.closed == text { old.closed.clone() } else { String::new() };
        if let Some((w, start)) = at.word.filter(|_| self.hints.closed.is_empty() && !text.is_empty()) {
            let u = w.to_uppercase();
            let names = self.usable_names();
            let whole = matches!(u.as_str(), "TRUE" | "FALSE") || names.iter().any(|n| n.to_uppercase() == u);
            if !whole {
                let mut list: Vec<(String, bool, String)> = names.into_iter().filter(|n| n.to_uppercase().starts_with(&u)).map(|n| (n, false, "A name in this workbook".into())).collect();
                list.extend(help::starting(&w).iter().map(|h| (h.name.to_string(), true, h.what.to_string())));
                self.hints.sel = old.list.get(old.sel).filter(|_| old.word.0 == start && old.word.1 == caret).and_then(|x| list.iter().position(|y| y.0 == x.0)).unwrap_or(0);
                self.hints.list = list;
                self.hints.word = (start, caret);
            }
        }
        self.show_hint_list();
    }

    fn show_hint_list(&self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let h = &self.hints;
        // the part of the list round the chosen entry
        let from = h.sel.saturating_sub(SHOWN - 1).min(h.list.len().saturating_sub(SHOWN));
        let rows: Vec<HintVM> = h.list.iter().enumerate().skip(from).take(SHOWN).map(|(i, x)| HintVM { name: x.0.as_str().into(), what: x.2.as_str().into(), function: x.1, selected: i == h.sel, index: i as i32 }).collect();
        st.set_hint_more(if h.list.len() > SHOWN { format!("{} of {}", h.sel + 1, h.list.len()) } else { String::new() }.into());
        st.set_hint_list(ModelRc::new(VecModel::from(rows)));
    }

    /// The list's keys: up, down, Tab to use an entry and Esc to close it.
    pub fn hint_key(&mut self, key: &str) -> bool {
        if self.hints.list.is_empty() {
            return false;
        }
        let n = self.hints.list.len();
        match key {
            "up" => self.hints.sel = self.hints.sel.checked_sub(1).unwrap_or(n - 1),
            "down" => self.hints.sel = (self.hints.sel + 1) % n,
            "esc" => {
                self.hints.closed = self.edit_text();
                self.hints.list.clear();
            }
            _ => {
                self.hint_use(self.hints.sel);
                return true;
            }
        }
        self.show_hint_list();
        true
    }

    /// Puts an entry of the list in place of the word at the cursor.
    pub fn hint_use(&mut self, i: usize) {
        let Some((name, function, _)) = self.hints.list.get(i).cloned() else { return };
        let (a, b) = self.hints.word;
        let mut t = self.edit_text();
        if b > t.len() || !t.is_char_boundary(a) || !t.is_char_boundary(b) {
            return;
        }
        let new = if function { format!("{}(", name) } else { name };
        t.replace_range(a..b, &new);
        let caret = (a + new.len()) as i32;
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_edit_text(t.into());
        st.set_edit_cursor(caret);
        st.set_edit_caret(caret);
        st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
        self.hints = Hints::default();
        self.on_edit_changed();
    }

    // ---- Insert Function

    pub fn open_function(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let mut groups: Vec<&str> = help::all().iter().map(|h| h.group).collect();
        groups.sort();
        groups.dedup();
        let mut v = vec![SharedString::from("All")];
        v.extend(groups.iter().map(|g| SharedString::from(*g)));
        d.set_fn_groups(ModelRc::new(VecModel::from(v)));
        d.set_fn_group(0);
        d.set_fn_search("".into());
        self.fn_filter();
    }

    /// The functions that match the search and the category: those named so, then those whose
    /// description has the words.
    pub fn fn_filter(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let group = d.get_fn_groups().row_data(d.get_fn_group().max(0) as usize).filter(|_| d.get_fn_group() > 0);
        let q = d.get_fn_search().trim().to_lowercase();
        let words: Vec<&str> = q.split_whitespace().collect();
        let of_group = |h: &&help::Help| group.as_ref().is_none_or(|g| h.group == g.as_str());
        let mut list: Vec<&help::Help> = help::all().iter().filter(of_group).filter(|h| h.name.to_lowercase().starts_with(&q)).collect();
        for h in help::all().iter().filter(of_group) {
            let text = format!("{} {}", h.name, h.what).to_lowercase();
            if !list.iter().any(|x| x.name == h.name) && words.iter().all(|w| text.contains(w)) {
                list.push(h);
            }
        }
        d.set_fn_list(ModelRc::new(VecModel::from(list.iter().map(|h| SharedString::from(h.name)).collect::<Vec<_>>())));
        d.set_fn_sel(if list.is_empty() { -1 } else { 0 });
        self.fn_show();
    }

    pub fn fn_step(&mut self, by: i32) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let n = d.get_fn_list().row_count() as i32;
        d.set_fn_sel((d.get_fn_sel() + by).clamp(0, (n - 1).max(0)));
        self.fn_show();
    }

    /// The help for the function selected.
    pub fn fn_show(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let h = d.get_fn_list().row_data(d.get_fn_sel().max(0) as usize).and_then(|n| help::get(&n));
        d.set_fn_name(h.map_or("", |h| h.name).into());
        let Some(h) = h else { return };
        d.set_fn_syntax(h.syntax().into());
        d.set_fn_what(h.what.into());
        d.set_fn_kind(h.group.into());
        let args: Vec<ArgVM> = h
            .about
            .iter()
            .map(|(n, t)| {
                let p = h.params.iter().find(|p| p.trim_matches(['[', ']']) == *n);
                ArgVM { name: (*n).into(), what: (*t).into(), optional: p.is_some_and(|p| p.starts_with('[')) }
            })
            .collect();
        d.set_fn_args(ModelRc::new(VecModel::from(args)));
        d.set_fn_repeats(h.params.last() == Some(&"..."));
        d.set_fn_example(h.example.into());
        let blank = tabula::workbook::Workbook::new();
        let f = h.example.trim_start_matches('=');
        let mut v = tabula::formula::eval::eval_formula_values_at(&blank, 0, 9, 9, f);
        if v.len() <= 1 {
            v = vec![tabula::formula::eval::eval_formula_at(&blank, 0, 9, 9, f)];
        }
        let text = |v: &tabula::value::Value| match v {
            tabula::value::Value::Number(n) => {
                // a date or a time as one
                let code = match h.name {
                    "DATE" | "DATEVALUE" | "EDATE" | "EOMONTH" | "WORKDAY" | "TODAY" => "dd/mm/yyyy",
                    "NOW" => "dd/mm/yyyy hh:mm",
                    "TIME" | "TIMEVALUE" => "hh:mm",
                    _ => "General",
                };
                tabula::numfmt::format_number(*n, code).text
            }
            v => v.to_text().unwrap_or_else(|e| e.as_str().to_string()),
        };
        d.set_fn_result(v.iter().take(6).map(text).collect::<Vec<_>>().join(", ").into());
    }
}
