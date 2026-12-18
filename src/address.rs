//! Cell addressing: column letters, A1 references and ranges.
//! Rows and columns are zero based internally.

pub const MAX_ROWS: u32 = 1_048_576;
pub const MAX_COLS: u32 = 16_384;

pub fn col_to_letters(mut col: u32) -> String {
    let mut s = Vec::new();
    col += 1;
    while col > 0 {
        let r = (col - 1) % 26;
        s.push(b'A' + r as u8);
        col = (col - 1) / 26;
    }
    s.reverse();
    String::from_utf8(s).unwrap()
}

pub fn letters_to_col(s: &str) -> Option<u32> {
    if s.is_empty() || s.len() > 3 {
        return None;
    }
    let mut v: u32 = 0;
    for c in s.chars() {
        let c = c.to_ascii_uppercase();
        if !c.is_ascii_uppercase() {
            return None;
        }
        v = v * 26 + (c as u32 - 'A' as u32 + 1);
    }
    if v == 0 || v > MAX_COLS {
        return None;
    }
    Some(v - 1)
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub struct CellRef {
    pub row: u32,
    pub col: u32,
}

impl CellRef {
    pub fn new(row: u32, col: u32) -> Self {
        CellRef { row, col }
    }
    pub fn to_a1(&self) -> String {
        format!("{}{}", col_to_letters(self.col), self.row + 1)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Default)]
pub struct Range {
    pub r1: u32,
    pub c1: u32,
    pub r2: u32,
    pub c2: u32,
}

impl Range {
    pub fn new(r1: u32, c1: u32, r2: u32, c2: u32) -> Self {
        Range { r1: r1.min(r2), c1: c1.min(c2), r2: r1.max(r2), c2: c1.max(c2) }
    }
    pub fn cell(r: u32, c: u32) -> Self {
        Range { r1: r, c1: c, r2: r, c2: c }
    }
    pub fn rows(&self) -> u32 {
        self.r2 - self.r1 + 1
    }
    pub fn cols(&self) -> u32 {
        self.c2 - self.c1 + 1
    }
    pub fn contains(&self, r: u32, c: u32) -> bool {
        r >= self.r1 && r <= self.r2 && c >= self.c1 && c <= self.c2
    }
    pub fn is_full_cols(&self) -> bool {
        self.r1 == 0 && self.r2 == MAX_ROWS - 1
    }
    pub fn is_full_rows(&self) -> bool {
        self.c1 == 0 && self.c2 == MAX_COLS - 1
    }
    pub fn to_a1(&self) -> String {
        if self.r1 == self.r2 && self.c1 == self.c2 {
            return CellRef::new(self.r1, self.c1).to_a1();
        }
        if self.is_full_cols() {
            return format!("{}:{}", col_to_letters(self.c1), col_to_letters(self.c2));
        }
        if self.is_full_rows() {
            return format!("{}:{}", self.r1 + 1, self.r2 + 1);
        }
        format!("{}:{}", CellRef::new(self.r1, self.c1).to_a1(), CellRef::new(self.r2, self.c2).to_a1())
    }
    /// Absolute A1 form ($A$1 or $A$1:$B$5), as charts store their references.
    pub fn to_a1_abs(&self) -> String {
        let one = |r: u32, c: u32| format!("${}${}", col_to_letters(c), r + 1);
        if self.r1 == self.r2 && self.c1 == self.c2 { one(self.r1, self.c1) } else { format!("{}:{}", one(self.r1, self.c1), one(self.r2, self.c2)) }
    }
    pub fn intersect(&self, o: &Range) -> Option<Range> {
        let r1 = self.r1.max(o.r1);
        let c1 = self.c1.max(o.c1);
        let r2 = self.r2.min(o.r2);
        let c2 = self.c2.min(o.c2);
        if r1 <= r2 && c1 <= c2 { Some(Range { r1, c1, r2, c2 }) } else { None }
    }
}

/// Parse "A1", "$B$2" (returns ref plus absolute flags).
pub fn parse_a1(s: &str) -> Option<(CellRef, bool, bool)> {
    let b = s.as_bytes();
    let mut i = 0;
    let col_abs = b.first() == Some(&b'$');
    if col_abs {
        i += 1;
    }
    let cs = i;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        i += 1;
    }
    let col = letters_to_col(&s[cs..i])?;
    let row_abs = b.get(i) == Some(&b'$');
    if row_abs {
        i += 1;
    }
    let rs = i;
    while i < b.len() && b[i].is_ascii_digit() {
        i += 1;
    }
    if i != b.len() || rs == i {
        return None;
    }
    let row: u32 = s[rs..i].parse().ok()?;
    if row == 0 || row > MAX_ROWS {
        return None;
    }
    Some((CellRef::new(row - 1, col), col_abs, row_abs))
}

/// Parse a range like "A1:B5", "A:C", "3:7" or single cell "C4" (no sheet prefix).
pub fn parse_range(s: &str) -> Option<Range> {
    let s = s.trim().replace('$', "");
    if let Some((a, b)) = s.split_once(':') {
        if let (Some(x), Some(y)) = (parse_a1(a), parse_a1(b)) {
            return Some(Range::new(x.0.row, x.0.col, y.0.row, y.0.col));
        }
        if let (Some(x), Some(y)) = (letters_to_col(a), letters_to_col(b)) {
            return Some(Range::new(0, x, MAX_ROWS - 1, y));
        }
        if let (Ok(x), Ok(y)) = (a.parse::<u32>(), b.parse::<u32>()) {
            if x >= 1 && y >= 1 && x <= MAX_ROWS && y <= MAX_ROWS {
                return Some(Range::new(x - 1, 0, y - 1, MAX_COLS - 1));
            }
        }
        None
    } else {
        parse_a1(&s).map(|(c, _, _)| Range::cell(c.row, c.col))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn letters() {
        assert_eq!(col_to_letters(0), "A");
        assert_eq!(col_to_letters(25), "Z");
        assert_eq!(col_to_letters(26), "AA");
        assert_eq!(col_to_letters(16383), "XFD");
        assert_eq!(letters_to_col("XFD"), Some(16383));
        assert_eq!(letters_to_col("XFE"), None);
        assert_eq!(parse_range("A1:B3"), Some(Range::new(0, 0, 2, 1)));
    }
}
