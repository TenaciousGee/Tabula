//! What Tabula makes of text that's typed, pasted or read from a text file, and which of those
//! conversions the user has stopped (File > Options > Data).

use crate::value::InputFormat;
use std::sync::atomic::{AtomicU32, Ordering};

pub struct Kind {
    /// What it's called in the settings file.
    pub key: &'static str,
    pub label: &'static str,
    pub example: &'static str,
}

const fn k(key: &'static str, label: &'static str, example: &'static str) -> Kind {
    Kind { key, label, example }
}

pub const KINDS: [Kind; 12] = [
    k("zeros", "Remove leading zeros", "00540 becomes 540"),
    k("long", "Round long numbers to 15 digits", "card numbers lose their last digits"),
    k("exponent", "Read E between digits as scientific notation", "12E5 becomes 1.20E+06"),
    k("dates", "Turn text that looks like a date into a date", "1-2 or 3/4 becomes a day of the year"),
    k("times", "Turn text that looks like a time into a time", "10:30"),
    k("plus", "Remove a plus sign in front of a number", "+441234567890 becomes 441234567890"),
    k("percent", "Turn percentages into numbers", "5% becomes 0.05, shown as 5%"),
    k("currency", "Turn amounts with a currency sign into numbers", "£5 becomes 5, shown as £5"),
    k("commas", "Turn numbers with thousands separators into numbers", "1,234 becomes 1234"),
    k("brackets", "Read a number in brackets as negative", "(12) becomes -12"),
    k("logical", "Turn the words true and false into logical values", "true becomes TRUE"),
    k("links", "Turn web and email addresses into links", "www.example.com"),
];

static STOPPED: AtomicU32 = AtomicU32::new(0);

/// Which are stopped, a bit for each of `KINDS`.
pub fn set_stopped(bits: u32) {
    STOPPED.store(bits, Ordering::Relaxed);
}

pub fn stopped() -> u32 {
    STOPPED.load(Ordering::Relaxed)
}

pub fn is_stopped(key: &str) -> bool {
    let s = stopped();
    s != 0 && KINDS.iter().position(|k| k.key == key).is_some_and(|i| s >> i & 1 == 1)
}

/// Whether text that could be read as a number, date and so on is to be left as it is.
pub fn stays(text: &str) -> bool {
    if stopped() == 0 {
        return false;
    }
    let t = text.trim();
    if t.eq_ignore_ascii_case("true") || t.eq_ignore_ascii_case("false") {
        return is_stopped("logical");
    }
    let Some((_, f)) = crate::value::parse_number_text(t) else { return false };
    let (date, time) = (matches!(f, InputFormat::Date(_)), matches!(f, InputFormat::Time(_)));
    if date || time {
        return is_stopped(if date { "dates" } else { "times" });
    }
    let bare = t.trim_start_matches(['(', '-', '+', '£', '$', '€', '¥', ' ']);
    let whole: &str = bare.split(['.', 'e', 'E', '%', ')']).next().unwrap_or("");
    let digits = bare.split(['e', 'E']).next().unwrap_or("").chars().filter(|c| c.is_ascii_digit()).skip_while(|c| *c == '0').count();
    (whole.len() > 1 && whole.starts_with('0') && is_stopped("zeros"))
        || (digits > 15 && is_stopped("long"))
        || (f == InputFormat::Scientific && is_stopped("exponent"))
        || (t.starts_with('+') && is_stopped("plus"))
        || (t.contains('%') && is_stopped("percent"))
        || (t.contains(['£', '$', '€', '¥']) && is_stopped("currency"))
        || (whole.contains(',') && is_stopped("commas"))
        || (t.starts_with('(') && is_stopped("brackets"))
}
