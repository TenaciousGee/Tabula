//! Cell values, Excel error kinds and Excel-compatible coercions.

use std::fmt;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum XlError {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    NA,
    Spill,
    Calc,
}

impl XlError {
    pub fn as_str(&self) -> &'static str {
        match self {
            XlError::Null => "#NULL!",
            XlError::Div0 => "#DIV/0!",
            XlError::Value => "#VALUE!",
            XlError::Ref => "#REF!",
            XlError::Name => "#NAME?",
            XlError::Num => "#NUM!",
            XlError::NA => "#N/A",
            XlError::Spill => "#SPILL!",
            XlError::Calc => "#CALC!",
        }
    }
    pub fn parse(s: &str) -> Option<XlError> {
        Some(match s.to_ascii_uppercase().as_str() {
            "#NULL!" => XlError::Null,
            "#DIV/0!" => XlError::Div0,
            "#VALUE!" => XlError::Value,
            "#REF!" => XlError::Ref,
            "#NAME?" => XlError::Name,
            "#NUM!" => XlError::Num,
            "#N/A" => XlError::NA,
            "#SPILL!" => XlError::Spill,
            "#CALC!" => XlError::Calc,
            _ => return None,
        })
    }
    /// ERROR.TYPE code
    pub fn code(&self) -> f64 {
        match self {
            XlError::Null => 1.0,
            XlError::Div0 => 2.0,
            XlError::Value => 3.0,
            XlError::Ref => 4.0,
            XlError::Name => 5.0,
            XlError::Num => 6.0,
            XlError::NA => 7.0,
            XlError::Spill => 9.0,
            XlError::Calc => 14.0,
        }
    }
}

impl fmt::Display for XlError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.as_str())
    }
}

#[derive(Clone, Debug, PartialEq, Default)]
pub enum Value {
    #[default]
    Empty,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(XlError),
}

impl Value {
    pub fn is_empty(&self) -> bool {
        matches!(self, Value::Empty)
    }
    pub fn is_error(&self) -> bool {
        matches!(self, Value::Error(_))
    }
    pub fn as_number_opt(&self) -> Option<f64> {
        if let Value::Number(n) = self { Some(*n) } else { None }
    }

    /// Coerce to number the way arithmetic operators do.
    pub fn to_number(&self) -> Result<f64, XlError> {
        match self {
            Value::Empty => Ok(0.0),
            Value::Number(n) => Ok(*n),
            Value::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            Value::Text(s) => {
                if s.is_empty() {
                    return Err(XlError::Value);
                }
                parse_number_text(s).map(|(n, _)| n).ok_or(XlError::Value)
            }
            Value::Error(e) => Err(*e),
        }
    }

    /// Coerce to text the way the & operator does.
    pub fn to_text(&self) -> Result<String, XlError> {
        match self {
            Value::Empty => Ok(String::new()),
            Value::Number(n) => Ok(number_to_string(*n)),
            Value::Text(s) => Ok(s.clone()),
            Value::Bool(b) => Ok(if *b { "TRUE".into() } else { "FALSE".into() }),
            Value::Error(e) => Err(*e),
        }
    }

    pub fn to_bool(&self) -> Result<bool, XlError> {
        match self {
            Value::Empty => Ok(false),
            Value::Number(n) => Ok(*n != 0.0),
            Value::Bool(b) => Ok(*b),
            Value::Text(s) => match s.to_ascii_uppercase().as_str() {
                "TRUE" => Ok(true),
                "FALSE" => Ok(false),
                _ => Err(XlError::Value),
            },
            Value::Error(e) => Err(*e),
        }
    }

    /// Raw text for editing / CSV export.
    pub fn display_raw(&self) -> String {
        match self {
            Value::Empty => String::new(),
            Value::Number(n) => number_to_string(*n),
            Value::Text(s) => s.clone(),
            Value::Bool(b) => if *b { "TRUE".into() } else { "FALSE".into() },
            Value::Error(e) => e.as_str().into(),
        }
    }
}

/// Round to 15 significant digits as Excel does internally when presenting numbers.
pub fn round15(n: f64) -> f64 {
    if n == 0.0 || !n.is_finite() {
        return n;
    }
    let s = format!("{:.14e}", n);
    s.parse().unwrap_or(n)
}

/// Excel's conversion of a number to text (used by &, CONCATENATE, etc.): up to 15 significant digits.
pub fn number_to_string(n: f64) -> String {
    if n == 0.0 {
        return "0".into();
    }
    let n = round15(n);
    let a = n.abs();
    if a >= 1e21 || a < 1e-9 {
        // Scientific like Excel General: 1.23456789012346E+21
        let s = format!("{:.14E}", n);
        let (m, e) = s.split_once('E').unwrap();
        let m = trim_zeros(m);
        let e: i32 = e.parse().unwrap();
        return format!("{}E{}{:02}", m, if e < 0 { "-" } else { "+" }, e.abs());
    }
    // 15 significant digits in total, like Excel
    let int_digits = if a >= 1.0 { (a.log10().floor() as i32) + 1 } else { 0 };
    let lead_zeros = if a < 1.0 { (-a.log10()).floor() as i32 } else { 0 };
    let decimals = (15 - int_digits + lead_zeros).clamp(0, 30) as usize;
    let s = format!("{:.*}", decimals, n);
    trim_zeros(&s)
}

fn trim_zeros(s: &str) -> String {
    if s.contains('.') {
        let t = s.trim_end_matches('0').trim_end_matches('.');
        t.to_string()
    } else {
        s.to_string()
    }
}

/// Number format hint produced when parsing typed input.
#[derive(Clone, Debug, PartialEq)]
pub enum InputFormat {
    None,
    Percent(usize),
    Currency(String, usize),
    Thousands(usize),
    Date(String),
    Time(String),
    Scientific,
}

/// Parse text the way Excel coerces typed text into numbers (UK locale: day/month/year).
pub fn parse_number_text(s: &str) -> Option<(f64, InputFormat)> {
    let t = s.trim();
    if t.is_empty() {
        return None;
    }
    // quick rejections: every number has a digit, and a word such as "K0001" isn't a date
    if !t.bytes().any(|b| b.is_ascii_digit()) {
        return None;
    }
    if t.as_bytes()[0].is_ascii_alphabetic() && !t.contains([' ', '-', '/', ',', '.']) && !(t.len() > 1 && t[1..].starts_with(|c: char| c.is_ascii_digit()) && t.starts_with(['e', 'E'])) {
        return None;
    }
    // Plain number
    if let Some(n) = parse_plain(t) {
        let fmt = if t.to_ascii_uppercase().contains('E') && !t.starts_with('£') { InputFormat::Scientific } else { InputFormat::None };
        return Some((n, fmt));
    }
    // Parentheses negative
    if t.starts_with('(') && t.ends_with(')') {
        if let Some((n, f)) = parse_number_text(&t[1..t.len() - 1]) {
            return Some((-n, f));
        }
    }
    // Leading minus with currency e.g. -£5
    if let Some(rest) = t.strip_prefix('-') {
        if let Some((n, f)) = parse_number_text(rest) {
            if !matches!(f, InputFormat::Date(_) | InputFormat::Time(_)) {
                return Some((-n, f));
            }
        }
    }
    // Percent
    if let Some(p) = t.strip_suffix('%') {
        if let Some(n) = parse_plain(p.trim()).or_else(|| parse_thousands(p.trim())) {
            let dec = decimals_of(p);
            return Some((n / 100.0, InputFormat::Percent(dec)));
        }
    }
    // Currency
    for sym in ["£", "$", "€", "¥"] {
        if let Some(r) = t.strip_prefix(sym) {
            let r = r.trim();
            if let Some(n) = parse_plain(r).or_else(|| parse_thousands(r)) {
                return Some((n, InputFormat::Currency(sym.to_string(), decimals_of(r))));
            }
        }
    }
    // Thousands separators
    if let Some(n) = parse_thousands(t) {
        return Some((n, InputFormat::Thousands(decimals_of(t))));
    }
    // Dates and times
    if let Some((n, f)) = crate::numfmt::parse_datetime_text(t) {
        return Some((n, f));
    }
    None
}

fn decimals_of(s: &str) -> usize {
    s.split_once('.').map(|(_, d)| d.chars().take_while(|c| c.is_ascii_digit()).count()).unwrap_or(0)
}

fn parse_plain(t: &str) -> Option<f64> {
    let b = t.as_bytes();
    if b.is_empty() {
        return None;
    }
    // reject things Rust accepts but Excel does not (inf, nan, hex...)
    let ok = b.iter().all(|c| c.is_ascii_digit() || matches!(c, b'.' | b'-' | b'+' | b'e' | b'E'));
    if !ok || !b.iter().any(|c| c.is_ascii_digit()) {
        return None;
    }
    t.parse::<f64>().ok().filter(|n| n.is_finite())
}

fn parse_thousands(t: &str) -> Option<f64> {
    if !t.contains(',') {
        return None;
    }
    let (int, frac) = match t.split_once('.') {
        Some((a, b)) => (a, Some(b)),
        None => (t, None),
    };
    let (neg, int) = match int.strip_prefix('-') {
        Some(r) => (true, r),
        None => (false, int),
    };
    let groups: Vec<&str> = int.split(',').collect();
    if groups[0].is_empty() || groups[0].len() > 3 || !groups[0].bytes().all(|c| c.is_ascii_digit()) {
        return None;
    }
    for g in &groups[1..] {
        if g.len() != 3 || !g.bytes().all(|c| c.is_ascii_digit()) {
            return None;
        }
    }
    let mut s = groups.concat();
    if let Some(f) = frac {
        if !f.bytes().all(|c| c.is_ascii_digit()) {
            return None;
        }
        s.push('.');
        s.push_str(f);
    }
    let n: f64 = s.parse().ok()?;
    Some(if neg { -n } else { n })
}

/// Excel comparison ordering for sorting and comparison operators.
/// Numbers < Text < Booleans; text is case-insensitive.
pub fn compare_values(a: &Value, b: &Value) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    fn rank(v: &Value) -> u8 {
        match v {
            Value::Number(_) | Value::Empty => 0,
            Value::Text(_) => 1,
            Value::Bool(_) => 2,
            Value::Error(_) => 3,
        }
    }
    // Empty compares as 0 against numbers, "" against text, FALSE against bools
    let (a, b) = match (a, b) {
        (Value::Empty, Value::Text(_)) => (Value::Text(String::new()), b.clone()),
        (Value::Text(_), Value::Empty) => (a.clone(), Value::Text(String::new())),
        (Value::Empty, Value::Bool(_)) => (Value::Bool(false), b.clone()),
        (Value::Bool(_), Value::Empty) => (a.clone(), Value::Bool(false)),
        _ => (a.clone(), b.clone()),
    };
    let (ra, rb) = (rank(&a), rank(&b));
    if ra != rb {
        return ra.cmp(&rb);
    }
    match (&a, &b) {
        (Value::Text(x), Value::Text(y)) => cmp_text_ci(x, y),
        (Value::Bool(x), Value::Bool(y)) => x.cmp(y),
        _ => {
            let x = a.to_number().unwrap_or(0.0);
            let y = b.to_number().unwrap_or(0.0);
            x.partial_cmp(&y).unwrap_or(Equal)
        }
    }
}

pub fn cmp_text_ci(a: &str, b: &str) -> std::cmp::Ordering {
    a.to_lowercase().cmp(&b.to_lowercase())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn numtext() {
        assert_eq!(number_to_string(0.1 + 0.2), "0.3");
        assert_eq!(number_to_string(1234.5), "1234.5");
        assert_eq!(number_to_string(-3.0), "-3");
        assert_eq!(number_to_string(605.51), "605.51");
        assert_eq!(number_to_string(0.000123), "0.000123");
        assert_eq!(number_to_string(123456789.123456789), "123456789.123457");
        assert_eq!(number_to_string(1.0/3.0), "0.333333333333333");
        assert_eq!(parse_number_text("1,234.5").unwrap().0, 1234.5);
        assert_eq!(parse_number_text("50%").unwrap().0, 0.5);
        assert_eq!(parse_number_text("£1,000").unwrap().0, 1000.0);
        assert_eq!(parse_number_text("(12)").unwrap().0, -12.0);
        assert!(parse_number_text("abc").is_none());
        assert_eq!(parse_number_text("31/12/2024").unwrap().0, 45657.0);
    }
}
