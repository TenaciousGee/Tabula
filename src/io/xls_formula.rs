//! Formulas as .xls files keep them: a list of tokens in the order they're worked out.
//!
//! Excel 97-2003 knows none of the functions added since (IFERROR, SUMIFS, XLOOKUP...) and has
//! smaller sheets, so not every formula can be written; `encode` says when one can't.

use crate::formula::parser::{BinOp, Expr, RefKind, RefTok, quote_sheet};
use crate::value::XlError;

/// What a function wants of an argument: a reference, one value, or an array.
#[derive(Clone, Copy, PartialEq)]
enum Class {
    R,
    V,
    A,
}
use Class::*;

/// Functions that can be written: name, number, arguments when their count is fixed, what each
/// argument is (the last repeats), and whether the result can be a reference.
type Func = (&'static str, u16, Option<u8>, &'static [Class], bool);
const FUNCS: &[Func] = &[
    ("ABS", 24, Some(1), &[V], false),
    ("INT", 25, Some(1), &[V], false),
    ("SIN", 15, Some(1), &[V], false),
    ("COS", 16, Some(1), &[V], false),
    ("TAN", 17, Some(1), &[V], false),
    ("ATAN", 18, Some(1), &[V], false),
    ("PI", 19, Some(0), &[V], false),
    ("SQRT", 20, Some(1), &[V], false),
    ("EXP", 21, Some(1), &[V], false),
    ("LN", 22, Some(1), &[V], false),
    ("LOG10", 23, Some(1), &[V], false),
    ("SIGN", 26, Some(1), &[V], false),
    ("ROUND", 27, Some(2), &[V], false),
    ("REPT", 30, Some(2), &[V], false),
    ("MID", 31, Some(3), &[V], false),
    ("LEN", 32, Some(1), &[V], false),
    ("VALUE", 33, Some(1), &[V], false),
    ("TRUE", 34, Some(0), &[V], false),
    ("FALSE", 35, Some(0), &[V], false),
    ("MOD", 39, Some(2), &[V], false),
    ("TEXT", 48, Some(2), &[V], false),
    ("RAND", 63, Some(0), &[V], false),
    ("DATE", 65, Some(3), &[V], false),
    ("TIME", 66, Some(3), &[V], false),
    ("DAY", 67, Some(1), &[V], false),
    ("MONTH", 68, Some(1), &[V], false),
    ("YEAR", 69, Some(1), &[V], false),
    ("HOUR", 71, Some(1), &[V], false),
    ("MINUTE", 72, Some(1), &[V], false),
    ("SECOND", 73, Some(1), &[V], false),
    ("NOW", 74, Some(0), &[V], false),
    ("UPPER", 113, Some(1), &[V], false),
    ("LOWER", 112, Some(1), &[V], false),
    ("PROPER", 114, Some(1), &[V], false),
    ("EXACT", 117, Some(2), &[V], false),
    ("TRIM", 118, Some(1), &[V], false),
    ("REPLACE", 119, Some(4), &[V], false),
    ("CODE", 121, Some(1), &[V], false),
    ("CHAR", 111, Some(1), &[V], false),
    ("ISNUMBER", 128, Some(1), &[V], false),
    ("ISTEXT", 127, Some(1), &[V], false),
    ("ISERR", 126, Some(1), &[V], false),
    ("ISERROR", 3, Some(1), &[V], false),
    ("ISNA", 2, Some(1), &[V], false),
    ("ISBLANK", 129, Some(1), &[V], false),
    ("ISLOGICAL", 198, Some(1), &[V], false),
    ("ISNONTEXT", 190, Some(1), &[V], false),
    ("NOT", 38, Some(1), &[V], false),
    ("TODAY", 221, Some(0), &[V], false),
    ("DATEVALUE", 140, Some(1), &[V], false),
    ("TIMEVALUE", 141, Some(1), &[V], false),
    ("ROUNDUP", 212, Some(2), &[V], false),
    ("ROUNDDOWN", 213, Some(2), &[V], false),
    ("FACT", 184, Some(1), &[V], false),
    ("POWER", 337, Some(2), &[V], false),
    ("CLEAN", 162, Some(1), &[V], false),
    ("ODD", 298, Some(1), &[V], false),
    ("EVEN", 279, Some(1), &[V], false),
    ("CEILING", 288, Some(2), &[V], false),
    ("FLOOR", 285, Some(2), &[V], false),
    ("RADIANS", 342, Some(1), &[V], false),
    ("DEGREES", 343, Some(1), &[V], false),
    ("COMBIN", 276, Some(2), &[V], false),
    ("NA", 10, Some(0), &[V], false),
    ("LEFT", 115, None, &[V], false),
    ("RIGHT", 116, None, &[V], false),
    ("SEARCH", 82, None, &[V], false),
    ("FIND", 124, None, &[V], false),
    ("SUBSTITUTE", 120, None, &[V], false),
    ("WEEKDAY", 70, None, &[V], false),
    ("LOG", 109, None, &[V], false),
    ("TRUNC", 197, None, &[V], false),
    ("DOLLAR", 13, None, &[V], false),
    ("FIXED", 14, None, &[V], false),
    ("CONCATENATE", 336, None, &[V], false),
    ("DAYS360", 220, None, &[V], false),
    ("PMT", 59, None, &[V], false),
    ("PV", 56, None, &[V], false),
    ("FV", 57, None, &[V], false),
    ("NPER", 58, None, &[V], false),
    ("RATE", 60, None, &[V], false),
    ("SUM", 4, None, &[R], false),
    ("AVERAGE", 5, None, &[R], false),
    ("MIN", 6, None, &[R], false),
    ("MAX", 7, None, &[R], false),
    ("COUNT", 0, None, &[R], false),
    ("COUNTA", 169, None, &[R], false),
    ("PRODUCT", 183, None, &[R], false),
    ("STDEV", 12, None, &[R], false),
    ("VAR", 46, None, &[R], false),
    ("MEDIAN", 227, None, &[R], false),
    ("AND", 36, None, &[R], false),
    ("OR", 37, None, &[R], false),
    ("STDEVP", 193, None, &[R], false),
    ("VARP", 194, None, &[R], false),
    ("ROW", 8, None, &[R], false),
    ("COLUMN", 9, None, &[R], false),
    ("N", 131, Some(1), &[R], false),
    ("T", 130, Some(1), &[R], false),
    ("ROWS", 76, Some(1), &[R], false),
    ("COLUMNS", 77, Some(1), &[R], false),
    ("COUNTIF", 346, Some(2), &[R, V], false),
    ("COUNTBLANK", 347, Some(1), &[R], false),
    ("LARGE", 325, Some(2), &[R, V], false),
    ("SMALL", 326, Some(2), &[R, V], false),
    ("SUMIF", 345, None, &[R, V, R], false),
    ("VLOOKUP", 102, None, &[V, R, R, V], false),
    ("HLOOKUP", 101, None, &[V, R, R, V], false),
    ("LOOKUP", 28, None, &[V, R, R], false),
    ("MATCH", 64, None, &[V, R, R], false),
    ("SUBTOTAL", 344, None, &[V, R], false),
    ("RANK", 216, None, &[V, R, V], false),
    ("NPV", 11, None, &[V, R], false),
    ("IRR", 62, None, &[R, V], false),
    ("SUMPRODUCT", 228, None, &[A], false),
    ("INDEX", 29, None, &[R, V], true),
    ("IF", 1, None, &[V, R], true),
    ("CHOOSE", 100, None, &[V, R], true),
    ("OFFSET", 78, None, &[R, V], true),
    ("INDIRECT", 148, None, &[V], true),
];

/// Every function by its number, with its count of arguments (255 = it varies).
const NAMES: [&str; 381] = [
    "COUNT:255", "IF:3", "ISNA:1", "ISERROR:1", "SUM:255", "AVERAGE:255", "MIN:255", "MAX:255", "ROW:1", "COLUMN:1", "NA:0", "NPV:254",
    "STDEV:255", "DOLLAR:2", "FIXED:3", "SIN:1", "COS:1", "TAN:1", "ATAN:1", "PI:0", "SQRT:1", "EXP:1", "LN:1", "LOG10:1",
    "ABS:1", "INT:1", "SIGN:1", "ROUND:2", "LOOKUP:3", "INDEX:4", "REPT:2", "MID:3", "LEN:1", "VALUE:1", "TRUE:0", "FALSE:0",
    "AND:255", "OR:255", "NOT:1", "MOD:2", "DCOUNT:3", "DSUM:3", "DAVERAGE:3", "DMIN:3", "DMAX:3", "DSTDEV:3", "VAR:255", "DVAR:3",
    "TEXT:2", "LINEST:4", "TREND:4", "LOGEST:4", "GROWTH:4", "GOTO:1", "HALT:1", "RETURN:1", "PV:5", "FV:5", "NPER:5", "PMT:5",
    "RATE:6", "MIRR:3", "IRR:2", "RAND:0", "MATCH:3", "DATE:3", "TIME:3", "DAY:1", "MONTH:1", "YEAR:1", "WEEKDAY:2", "HOUR:1",
    "MINUTE:1", "SECOND:1", "NOW:0", "AREAS:1", "ROWS:1", "COLUMNS:1", "OFFSET:5", "ABSREF:2", "RELREF:2", "ARGUMENT:3", "SEARCH:3", "TRANSPOSE:1",
    "ERROR:2", "STEP:0", "TYPE:1", "ECHO:1", "SET.NAME:2", "CALLER:0", "DEREF:1", "WINDOWS:2", "SERIES:2", "DOCUMENTS:2", "ACTIVE.CELL:0", "SELECTION:0",
    "RESULT:1", "ATAN2:2", "ASIN:1", "ACOS:1", "CHOOSE:255", "HLOOKUP:4", "VLOOKUP:4", "LINKS:2", "INPUT:7", "ISREF:1", "GET.FORMULA:1", "GET.NAME:2",
    "SET.VALUE:2", "LOG:2", "EXEC:4", "CHAR:1", "LOWER:1", "UPPER:1", "PROPER:1", "LEFT:2", "RIGHT:2", "EXACT:2", "TRIM:1", "REPLACE:4",
    "SUBSTITUTE:4", "CODE:1", "NAMES:3", "DIRECTORY:1", "FIND:3", "CELL:2", "ISERR:1", "ISTEXT:1", "ISNUMBER:1", "ISBLANK:1", "T:1", "N:1",
    "FOPEN:2", "FCLOSE:1", "FSIZE:1", "FREADLN:1", "FREAD:2", "FWRITELN:2", "FWRITE:2", "FPOS:2", "DATEVALUE:1", "TIMEVALUE:1", "SLN:3", "SYD:4",
    "DDB:5", "GET.DEF:3", "REFTEXT:2", "TEXTREF:2", "INDIRECT:2", "REGISTER:255", "CALL:255", "ADD.BAR:1", "ADD.MENU:4", "ADD.COMMAND:5", "ENABLE.COMMAND:5", "CHECK.COMMAND:5",
    "RENAME.COMMAND:5", "SHOW.BAR:1", "DELETE.MENU:3", "DELETE.COMMAND:4", "GET.CHART.ITEM:3", "DIALOG.BOX:1", "CLEAN:1", "MDETERM:1", "MINVERSE:1", "MMULT:1", "FILES:2", "IPMT:6",
    "PPMT:6", "COUNTA:255", "CANCEL.KEY:2", "FOR:4", "WHILE:1", "BREAK:0", "NEXT:0", "INITIATE:2", "REQUEST:2", "POKE:3", "EXECUTE:2", "TERMINATE:1",
    "RESTART:1", "HELP:1", "GET.BAR:4", "PRODUCT:255", "FACT:1", "GET.CELL:2", "GET.WORKSPACE:1", "GET.WINDOW:2", "GET.DOCUMENT:2", "DPRODUCT:3", "ISNONTEXT:1", "GET.NOTE:3",
    "NOTE:4", "STDEVP:255", "VARP:255", "DSTDEVP:3", "DVARP:3", "TRUNC:2", "ISLOGICAL:1", "DCOUNTA:3", "DELETE.BAR:1", "UNREGISTER:1", "", "",
    "USDOLLAR:2", "FINDB:3", "SEARCHB:3", "REPLACEB:4", "LEFTB:2", "RIGHTB:2", "MIDB:3", "LENB:3", "ROUNDUP:2", "ROUNDDOWN:2", "ASC:1", "DBCS:1",
    "RANK:3", "", "", "ADDRESS:5", "DAYS360:3", "TODAY:0", "VDB:7", "ELSE:0", "ELSE.IF:1", "END.IF:0", "FOR.CELL:3", "MEDIAN:255",
    "SUMPRODUCT:255", "SINH:1", "COSH:1", "TANH:1", "ASINH:1", "ACOSH:1", "ATANH:1", "DGET:3", "CREATE.OBJECT:11", "VOLATILE:1", "LAST.ERROR:0", "CUSTOM.UNDO:2",
    "CUSTOM.REPEAT:3", "FORMULA.CONVERT:5", "GET.LINK.INFO:4", "TEXT.BOX:4", "INFO:1", "GROUP:0", "GET.OBJECT:5", "DB:5", "PAUSE:1", "", "", "RESUME:1",
    "FREQUENCY:2", "ADD.TOOLBAR:2", "DELETE.TOOLBAR:1", "User:255", "RESET.TOOLBAR:1", "EVALUATE:1", "GET.TOOLBAR:2", "GET.TOOL:3", "SPELLING.CHECK:3", "ERROR.TYPE:1", "APP.TITLE:1", "WINDOW.TITLE:1",
    "SAVE.TOOLBAR:2", "ENABLE.TOOL:3", "PRESS.TOOL:3", "REGISTER.ID:3", "GET.WORKBOOK:2", "AVEDEV:255", "BETADIST:5", "GAMMALN:1", "BETAINV:5", "BINOMDIST:4", "CHIDIST:2", "CHIINV:2",
    "COMBIN:2", "CONFIDENCE:3", "CRITBINOM:3", "EVEN:1", "EXPONDIST:3", "FDIST:3", "FINV:3", "FISHER:1", "FISHERINV:1", "FLOOR:2", "GAMMADIST:4", "GAMMAINV:3",
    "CEILING:2", "HYPGEOMDIST:4", "LOGNORMDIST:3", "LOGINV:3", "NEGBINOMDIST:3", "NORMDIST:4", "NORMSDIST:1", "NORMINV:3", "NORMSINV:1", "STANDARDIZE:3", "ODD:1", "PERMUT:2",
    "POISSON:3", "TDIST:3", "WEIBULL:4", "SUMXMY2:2", "SUMX2MY2:2", "SUMX2PY2:2", "CHITEST:2", "CORREL:2", "COVAR:2", "FORECAST:3", "FTEST:2", "INTERCEPT:2",
    "PEARSON:2", "RSQ:2", "STEYX:2", "SLOPE:2", "TTEST:4", "PROB:4", "DEVSQ:255", "GEOMEAN:255", "HARMEAN:255", "SUMSQ:255", "KURT:255", "SKEW:255",
    "ZTEST:3", "LARGE:2", "SMALL:2", "QUARTILE:2", "PERCENTILE:2", "PERCENTRANK:3", "MODE:255", "TRIMMEAN:2", "TINV:2", "", "MOVIE.COMMAND:4", "GET.MOVIE:3",
    "CONCATENATE:255", "POWER:2", "PIVOT.ADD.DATA:9", "GET.PIVOT.TABLE:2", "GET.PIVOT.FIELD:3", "GET.PIVOT.ITEM:4", "RADIANS:1", "DEGREES:1", "SUBTOTAL:255", "SUMIF:3", "COUNTIF:2", "COUNTBLANK:1",
    "SCENARIO.GET:2", "OPTIONS.LISTS.GET:1", "ISPMT:4", "DATEDIF:3", "DATESTRING:1", "NUMBERSTRING:2", "ROMAN:2", "OPEN.DIALOG:4", "SAVE.DIALOG:5", "VIEW.GET:2", "GETPIVOTDATA:128", "HYPERLINK:2",
    "PHONETIC:1", "AVERAGEA:255", "MAXA:255", "MINA:255", "STDEVPA:255", "VARPA:255", "STDEVA:255", "VARA:255", "BAHTTEXT:1", "THAIDAYOFWEEK:1", "THAIDIGIT:1", "THAIMONTHOFYEAR:1",
    "THAINUMSOUND:1", "THAINUMSTRING:1", "THAISTRINGLENGTH:1", "ISTHAIDIGIT:1", "ROUNDBAHTDOWN:1", "ROUNDBAHTUP:1", "THAIYEAR:1", "RTD:255", "CUBEVALUE:255",
];

pub fn error_code(e: &XlError) -> u8 {
    match e {
        XlError::Null => 0x00,
        XlError::Div0 => 0x07,
        XlError::Value => 0x0F,
        XlError::Ref => 0x17,
        XlError::Name => 0x1D,
        XlError::Num => 0x24,
        _ => 0x2A,
    }
}

pub struct Encoder<'a> {
    /// Finds a sheet's number by name.
    pub sheet: &'a dyn Fn(&str) -> Option<u16>,
    /// The top left cell of a conditional format, which references are counted from. Cell
    /// formulas have none.
    pub base: Option<(u32, u32)>,
    /// A defined name's number, whether it's a block of cells, and the sheet it belongs to if
    /// that's another one.
    pub name: &'a dyn Fn(&str) -> Option<(u16, bool, Option<u16>)>,
}

/// A defined name as an .xls file keeps it.
pub struct NameTokens {
    pub sheet: Option<usize>,
    /// Its place in its list.
    pub at: usize,
    pub tokens: Vec<u8>,
}

/// References that move are kept as so many cells away: those to the left of or above the cell go
/// round the edge of the sheet, which is nearer in an .xls file.
fn narrow(f: &str) -> String {
    use crate::address::{MAX_COLS, MAX_ROWS};
    crate::formula::parser::rewrite_refs(f, |r| {
        let mut r = r.clone();
        let near = |v: &mut u32, abs: bool, small: u32, big: u32| {
            if !abs && *v >= big - small / 2 {
                *v -= big - small;
            }
        };
        let [c1, r1, c2, r2] = r.abs;
        if r.kind != RefKind::Cols {
            near(&mut r.r1, r1, 65536, MAX_ROWS);
            near(&mut r.r2, r2, 65536, MAX_ROWS);
        }
        if r.kind != RefKind::Rows {
            near(&mut r.c1, c1, 256, MAX_COLS);
            near(&mut r.c2, c2, 256, MAX_COLS);
        }
        r
    })
}

/// The names an .xls file can hold, in the order they're numbered (from 1). A name that needs one
/// that can't be held can't be either.
pub fn name_table(wb: &crate::workbook::Workbook) -> Vec<NameTokens> {
    let sheet = |n: &str| wb.sheet_index(n).and_then(|i| u16::try_from(i).ok());
    let mut list: Vec<(Option<usize>, usize)> = std::iter::once(None)
        .chain((0..wb.sheets.len()).map(Some))
        .flat_map(|s| crate::names::list(wb, s).iter().enumerate().filter(|(_, d)| !d.frozen && !d.name.starts_with("_xlnm.")).map(move |(k, _)| (s, k)).collect::<Vec<_>>())
        .collect();
    loop {
        let out: Vec<NameTokens> = list
            .iter()
            .filter_map(|&(s, k)| {
                let d = &crate::names::list(wb, s)[k];
                let find = |raw: &str| name_number(wb, s.unwrap_or(0), raw, |f| list.iter().position(|x| *x == f));
                let e = Encoder { sheet: &sheet, base: None, name: &find };
                let mut t = vec![];
                if d.relative {
                    e.expr(&crate::formula::parse(&narrow(&d.refers)).ok()?, R, &mut t)?;
                } else {
                    e.expr(d.ast.as_ref()?, R, &mut t)?;
                }
                Some(NameTokens { sheet: s, at: k, tokens: t })
            })
            .collect();
        if out.len() == list.len() {
            return out;
        }
        list = out.iter().map(|n| (n.sheet, n.at)).collect();
    }
}

/// Finds a name used on a sheet, by where it is among those a file holds.
pub fn name_number(wb: &crate::workbook::Workbook, sheet: usize, raw: &str, place: impl Fn((Option<usize>, usize)) -> Option<usize>) -> Option<(u16, bool, Option<u16>)> {
    let f = crate::names::find(wb, sheet, raw)?;
    let i = u16::try_from(place(f)? + 1).ok()?;
    let d = &crate::names::list(wb, f.0)[f.1];
    Some((i, !gives_one(wb, f.0.unwrap_or(sheet), d.ast.as_deref()?, 0), f.0.filter(|s| *s != sheet).map(|s| s as u16)))
}

/// Whether something is sure to be one value rather than a block of them.
fn gives_one(wb: &crate::workbook::Workbook, sheet: usize, e: &Expr, depth: u32) -> bool {
    let one = |e: &Expr| gives_one(wb, sheet, e, depth);
    match e {
        Expr::Bin(_, a, b) => one(a) && one(b),
        Expr::Neg(x) | Expr::Pct(x) => one(x),
        Expr::Func(n, _) => FUNCS.iter().any(|f| f.0 == n && !f.4),
        Expr::Num(_) | Expr::Str(_) | Expr::Bool(_) => true,
        Expr::Ref(r) => r.invalid || r.kind == RefKind::Cell,
        Expr::Name(n) => depth < 20 && crate::names::lookup(wb, sheet, n).and_then(|d| d.ast.as_deref()).is_some_and(|a| gives_one(wb, sheet, a, depth + 1)),
        _ => false,
    }
}

impl Encoder<'_> {
    /// The tokens of a formula, or None if an .xls file can't hold it.
    pub fn encode(&self, e: &Expr) -> Option<Vec<u8>> {
        let mut out = vec![];
        if volatile(e) {
            out.extend([0x19, 1, 0, 0]);
        }
        self.expr(e, V, &mut out)?;
        (out.len() <= 1800).then_some(out)
    }

    /// The tokens of a formula that may give a block of cells, such as a list's source.
    pub fn encode_cells(&self, e: &Expr) -> Option<Vec<u8>> {
        let mut out = vec![];
        if volatile(e) {
            out.extend([0x19, 1, 0, 0]);
        }
        self.expr(e, R, &mut out)?;
        (out.len() <= 1800).then_some(out)
    }

    fn reference(&self, r: &RefTok, cx: Class, out: &mut Vec<u8>) -> Option<()> {
        if r.invalid {
            let class = match cx {
                R => 0,
                V => 0x20,
                A => 0x40,
            };
            match &r.sheet {
                Some(s) => {
                    let s = (self.sheet)(s).unwrap_or(0);
                    out.push(0x3C + class);
                    out.extend(s.to_le_bytes());
                }
                None => out.push(0x2A + class),
            }
            out.extend([0; 4]);
            return Some(());
        }
        let area = r.kind != RefKind::Cell && (r.kind != RefKind::Area || (r.r1, r.c1) != (r.r2, r.c2));
        // one value from a block of cells means something else in old files
        if area && cx == V {
            return None;
        }
        let class = match cx {
            R => 0,
            V => 0x20,
            A => 0x40,
        };
        let r2 = if r.kind == RefKind::Cols { 65535 } else { r.r2 };
        let c2 = if r.kind == RefKind::Rows { 255 } else { r.c2 };
        if r2 > 65535 || c2 > 255 {
            return None;
        }
        let whole_c = r.kind == RefKind::Cols;
        let whole_r = r.kind == RefKind::Rows;
        let row = |v: u32, abs: bool| match self.base {
            Some(b) if !abs => (v as i64 - b.0 as i64) as u16,
            _ => v as u16,
        };
        let col = |v: u32, abs: bool, row_abs: bool| {
            let c = match self.base {
                Some(b) if !abs => ((v as i64 - b.1 as i64) as u8) as u16,
                _ => v as u16,
            };
            c | (!abs as u16) << 14 | (!row_abs as u16) << 15
        };
        let [ac1, ar1, ac2, ar2] = r.abs;
        let (ar1, ar2, ac1, ac2) = (ar1 || whole_c, ar2 || whole_c, ac1 || whole_r, ac2 || whole_r);
        if let Some(s) = &r.sheet {
            if self.base.is_some() || s.contains('[') {
                return None;
            }
            let x = (self.sheet)(s)?;
            out.push(if area { 0x3B } else { 0x3A } + class);
            out.extend(x.to_le_bytes());
        } else {
            out.push(if area { 0x25 } else { 0x24 } + class + if self.base.is_some() { 8 } else { 0 });
        }
        let v: Vec<u16> = if area { vec![row(r.r1, ar1), row(r2, ar2), col(r.c1, ac1, ar1), col(c2, ac2, ar2)] } else { vec![row(r.r1, ar1), col(r.c1, ac1, ar1)] };
        out.extend(v.iter().flat_map(|v| v.to_le_bytes()));
        Some(())
    }

    /// An operand, in the brackets it needs so that it reads as it's worked out.
    fn operand(&self, e: &Expr, level: u8, cx: Class, out: &mut Vec<u8>) -> Option<()> {
        self.expr(e, cx, out)?;
        if precedence(e) < level {
            out.push(0x15);
        }
        Some(())
    }

    fn expr(&self, e: &Expr, cx: Class, out: &mut Vec<u8>) -> Option<()> {
        // sums inside an argument that may be a reference work on single values
        let inner = if cx == A { A } else { V };
        match e {
            Expr::Call(..) | Expr::Given(_) => return None,
            Expr::Num(n) if n.fract() == 0.0 && (0.0..=65535.0).contains(n) => {
                out.push(0x1E);
                out.extend((*n as u16).to_le_bytes());
            }
            Expr::Num(n) => {
                out.push(0x1F);
                out.extend(n.to_le_bytes());
            }
            Expr::Str(s) => {
                let u: Vec<u16> = s.encode_utf16().collect();
                if u.len() > 255 {
                    return None;
                }
                out.extend([0x17, u.len() as u8, 1]);
                out.extend(u.iter().flat_map(|c| c.to_le_bytes()));
            }
            Expr::Bool(b) => out.extend([0x1D, *b as u8]),
            Expr::Err(e) => out.extend([0x1C, error_code(e)]),
            Expr::Missing => out.push(0x16),
            Expr::Ref(r) => self.reference(r, cx, out)?,
            Expr::Neg(x) => {
                self.operand(x, 6, inner, out)?;
                out.push(0x13);
            }
            Expr::Pct(x) => {
                self.operand(x, 7, inner, out)?;
                out.push(0x14);
            }
            Expr::Bin(op, a, b) => {
                let p = precedence(e);
                self.operand(a, p, inner, out)?;
                self.operand(b, p + 1, inner, out)?;
                out.push(match op {
                    BinOp::Add => 0x03,
                    BinOp::Sub => 0x04,
                    BinOp::Mul => 0x05,
                    BinOp::Div => 0x06,
                    BinOp::Pow => 0x07,
                    BinOp::Concat => 0x08,
                    BinOp::Lt => 0x09,
                    BinOp::Le => 0x0A,
                    BinOp::Eq => 0x0B,
                    BinOp::Ge => 0x0C,
                    BinOp::Gt => 0x0D,
                    BinOp::Ne => 0x0E,
                });
            }
            Expr::Func(name, args) => {
                let f = FUNCS.iter().find(|f| f.0 == name)?;
                let args: &[Expr] = if matches!(args.as_slice(), [Expr::Missing]) && f.2 == Some(0) { &[] } else { args };
                if args.len() > 30 || f.2.is_some_and(|n| n as usize != args.len()) {
                    return None;
                }
                for (i, a) in args.iter().enumerate() {
                    let want = f.3[i.min(f.3.len() - 1)];
                    let want = match (want, cx) {
                        (V, A) => A,
                        // what IF or CHOOSE hands on is wanted as the whole is
                        (R, _) if matches!(f.1, 1 | 100) => cx,
                        (w, _) => w,
                    };
                    self.expr(a, want, out)?;
                }
                let class = match cx {
                    A => 0x40,
                    R if f.4 => 0,
                    _ => 0x20,
                };
                match f.2 {
                    Some(_) => out.push(0x21 + class),
                    None => out.extend([0x22 + class, args.len() as u8]),
                }
                out.extend(f.1.to_le_bytes());
            }
            Expr::Name(n) => {
                let (i, block, on) = (self.name)(n)?;
                if block && cx == V {
                    return None;
                }
                let class = match cx {
                    R => 0,
                    V => 0x20,
                    A => 0x40,
                };
                match on {
                    Some(s) => {
                        out.push(0x39 + class);
                        out.extend(s.to_le_bytes());
                    }
                    None => out.push(0x23 + class),
                }
                out.extend(i.to_le_bytes());
                out.extend([0, 0]);
            }
            Expr::Table(_) | Expr::Array(_) | Expr::Range(..) => return None,
        }
        Some(())
    }
}

fn volatile(e: &Expr) -> bool {
    match e {
        Expr::Func(n, a) => matches!(n.as_str(), "TODAY" | "NOW" | "RAND" | "OFFSET" | "INDIRECT") || a.iter().any(volatile),
        Expr::Neg(x) | Expr::Pct(x) => volatile(x),
        Expr::Bin(_, a, b) => volatile(a) || volatile(b),
        _ => false,
    }
}

fn precedence(e: &Expr) -> u8 {
    match e {
        Expr::Bin(op, ..) => match op {
            BinOp::Eq | BinOp::Ne | BinOp::Lt | BinOp::Le | BinOp::Gt | BinOp::Ge => 1,
            BinOp::Concat => 2,
            BinOp::Add | BinOp::Sub => 3,
            BinOp::Mul | BinOp::Div => 4,
            BinOp::Pow => 5,
        },
        Expr::Neg(_) => 6,
        Expr::Pct(_) => 7,
        _ => 9,
    }
}

/// What the numbers in a formula stand for elsewhere in its file.
pub trait Lookup {
    fn sheet(&self, _i: u16) -> Option<String> {
        None
    }
    fn name(&self, _i: u16) -> Option<String> {
        None
    }
    /// A function of an add-in.
    fn add_in(&self, _book: u16, _i: u16) -> Option<String> {
        None
    }
}

/// The values of an array such as {1,2;3,4}, which come after the tokens.
fn array(b: &[u8], at: &mut usize) -> Option<String> {
    let u16_at = |i: usize| Some(u16::from_le_bytes([*b.get(i)?, *b.get(i + 1)?]));
    let (cols, rows) = (*b.get(*at)? as usize + 1, u16_at(*at + 1)? as usize + 1);
    *at += 3;
    let mut out = String::from("{");
    for k in 0..cols * rows {
        if k > 0 {
            out.push(if k % cols == 0 { ';' } else { ',' });
        }
        let t = *b.get(*at)?;
        *at += 1;
        if t == 2 {
            let n = u16_at(*at)? as usize;
            let (s, len) = text(b.get(*at + 2..)?, n)?;
            out.push_str(&s);
            *at += 2 + len;
            continue;
        }
        match t {
            1 => out.push_str(&f64::from_le_bytes(b.get(*at..*at + 8)?.try_into().ok()?).to_string()),
            4 => out.push_str(if *b.get(*at)? != 0 { "TRUE" } else { "FALSE" }),
            0x10 => out.push_str(error_name(*b.get(*at)?)),
            _ => {}
        }
        *at += 8;
    }
    out.push('}');
    Some(out)
}

/// A quoted text after its flag byte, and how many bytes it took.
fn text(b: &[u8], n: usize) -> Option<(String, usize)> {
    let wide = b.first()? & 1 != 0;
    let s = b.get(1..1 + if wide { n * 2 } else { n })?;
    let u: Vec<u16> = if wide { s.chunks(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect() } else { s.iter().map(|c| *c as u16).collect() };
    Some((format!("\"{}\"", String::from_utf16_lossy(&u).replace('"', "\"\"")), 1 + s.len()))
}

fn error_name(k: u8) -> &'static str {
    match k {
        0 => "#NULL!",
        7 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        _ => "#N/A",
    }
}

/// The text of a formula, seen from the cell at `base`. `extra` is what follows its tokens.
pub fn decode(b: &[u8], extra: &[u8], base: (u32, u32), look: &dyn Lookup) -> Option<String> {
    let mut extra_at = 0;
    let mut st: Vec<String> = vec![];
    let mut i = 0;
    let u16_at = |i: usize| Some(u16::from_le_bytes([*b.get(i)?, *b.get(i + 1)?]));
    let cell = |row: u16, col: u16, near: bool| {
        let (rel_c, rel_r) = (col & 0x4000 != 0, col & 0x8000 != 0);
        let r = if near && rel_r { (base.0 as i64 + row as i16 as i64).rem_euclid(65536) as u32 } else { row as u32 };
        let c = if near && rel_c { (base.1 as i64 + (col & 0xFF) as u8 as i8 as i64).rem_euclid(256) as u32 } else { (col & 0xFF) as u32 };
        // (whole columns and rows are told apart by the caller)
        format!("{}{}{}{}", if rel_c { "" } else { "$" }, crate::address::col_to_letters(c), if rel_r { "" } else { "$" }, r + 1)
    };
    // a block of cells; one as tall or wide as the sheet is a set of columns or rows
    let area = |r1: u16, r2: u16, c1: u16, c2: u16, near: bool| {
        let (a, b) = (cell(r1, c1, near), cell(r2, c2, near));
        let line = |s: String, digits: bool| s.chars().filter(|c| c.is_ascii_digit() == digits && *c != '$').collect::<String>();
        let d = |c: u16, bit: u16| if c & bit == 0 { "$" } else { "" };
        if (r1, r2) == (0, 65535) && c1 & c2 & 0x8000 == 0 {
            format!("{}{}:{}{}", d(c1, 0x4000), line(a, false), d(c2, 0x4000), line(b, false))
        } else if (c1 & 0xFF, c2 & 0xFF) == (0, 255) && c1 & c2 & 0x4000 == 0 {
            format!("{}{}:{}{}", d(c1, 0x8000), line(a, true), d(c2, 0x8000), line(b, true))
        } else {
            format!("{}:{}", a, b)
        }
    };
    let call = |st: &mut Vec<String>, id: u16, n: Option<usize>| -> Option<()> {
        if id & 0x7FFF == 255 {
            // a function given by name: one from an add-in, or since 2003
            let mut args = st.split_off(st.len().checked_sub(n?)?);
            let f = args.remove(0).to_uppercase();
            st.push(format!("{}({})", f.trim_start_matches("_XLFN.").trim_start_matches("_XLWS."), args.join(",")));
            return Some(());
        }
        let (name, argc) = NAMES.get((id & 0x7FFF) as usize)?.rsplit_once(':')?;
        let n = n.or_else(|| argc.parse().ok().filter(|n| *n < 255))?;
        let args = st.split_off(st.len().checked_sub(n)?);
        st.push(format!("{}({})", name, args.join(",")));
        Some(())
    };
    while i < b.len() {
        let t = b[i];
        i += 1;
        match if t >= 0x40 { t & 0x1F | 0x20 } else { t } {
            op @ 0x03..=0x11 => {
                let y = st.pop()?;
                let x = st.pop()?;
                st.push(format!("{}{}{}", x, ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":"][op as usize - 3], y));
            }
            0x12 => {
                let x = st.pop()?;
                st.push(format!("+{}", x));
            }
            0x13 => {
                let x = st.pop()?;
                st.push(format!("-{}", x));
            }
            0x14 => {
                let x = st.pop()?;
                st.push(format!("{}%", x));
            }
            0x15 => {
                let x = st.pop()?;
                st.push(format!("({})", x));
            }
            0x16 => st.push(String::new()),
            0x17 => {
                let (t, n) = text(b.get(i + 1..)?, *b.get(i)? as usize)?;
                st.push(t);
                i += 1 + n;
            }
            0x20 => {
                st.push(array(extra, &mut extra_at)?);
                i += 7;
            }
            0x23 => {
                st.push(look.name(u16_at(i)?)?);
                i += 4;
            }
            0x39 => {
                st.push(look.add_in(u16_at(i)?, u16_at(i + 2)?)?);
                i += 6;
            }
            // (notes on how a reference was worked out)
            0x26..=0x28 => i += 6,
            0x29 => i += 2,
            0x2A => {
                st.push("#REF!".into());
                i += 4;
            }
            0x2B => {
                st.push("#REF!".into());
                i += 8;
            }
            0x3C => {
                st.push(format!("{}!#REF!", quote_sheet(&look.sheet(u16_at(i)?)?)));
                i += 6;
            }
            0x3D => {
                st.push(format!("{}!#REF!", quote_sheet(&look.sheet(u16_at(i)?)?)));
                i += 10;
            }
            0x19 => {
                let f = *b.get(i)?;
                let n = u16_at(i + 1)? as usize;
                i += 3;
                if f & 0x04 != 0 {
                    i += (n + 1) * 2;
                } else if f & 0x10 != 0 {
                    call(&mut st, 4, Some(1))?;
                }
            }
            0x1C => {
                st.push(error_name(*b.get(i)?).into());
                i += 1;
            }
            0x1D => {
                st.push(if *b.get(i)? != 0 { "TRUE" } else { "FALSE" }.into());
                i += 1;
            }
            0x1E => {
                st.push(u16_at(i)?.to_string());
                i += 2;
            }
            0x1F => {
                st.push(f64::from_le_bytes(b.get(i..i + 8)?.try_into().ok()?).to_string());
                i += 8;
            }
            0x21 => {
                call(&mut st, u16_at(i)?, None)?;
                i += 2;
            }
            0x22 => {
                call(&mut st, u16_at(i + 1)?, Some((*b.get(i)? & 0x7F) as usize))?;
                i += 3;
            }
            k @ (0x24 | 0x2C) => {
                st.push(cell(u16_at(i)?, u16_at(i + 2)?, k == 0x2C));
                i += 4;
            }
            k @ (0x25 | 0x2D) => {
                st.push(area(u16_at(i)?, u16_at(i + 2)?, u16_at(i + 4)?, u16_at(i + 6)?, k == 0x2D));
                i += 8;
            }
            0x3A => {
                st.push(format!("{}!{}", quote_sheet(&look.sheet(u16_at(i)?)?), cell(u16_at(i + 2)?, u16_at(i + 4)?, false)));
                i += 6;
            }
            0x3B => {
                st.push(format!("{}!{}", quote_sheet(&look.sheet(u16_at(i)?)?), area(u16_at(i + 2)?, u16_at(i + 4)?, u16_at(i + 6)?, u16_at(i + 8)?, false)));
                i += 10;
            }
            _ => return None,
        }
    }
    (st.len() == 1).then(|| st.pop()).flatten()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn there_and_back() {
        let sheet = |s: &str| (s == "My Sheet").then_some(1u16);
        struct L;
        impl Lookup for L {
            fn sheet(&self, i: u16) -> Option<String> {
                (i == 1).then(|| "My Sheet".to_string())
            }
        }
        for f in ["A1>4", "AND(G3>4,$A3<10)", "SUM(A1:B9)*-(C1+2)", "IF(A1=\"a\"\"b\",1.5,B2%)", "MOD(ROW(),2)=0", "SEARCH(\"x\",A1)", "(A1+B1)*C1", "2^(3+1)", "A1-(B1-C1)", "LOG10(A1)+DAYS360(A1,B1)", "SUMPRODUCT((A1:A9=1)*B1:B9)", "VLOOKUP(A1,$D$1:$E$9,2,FALSE)", "TODAY()-A1", "SUM($A:$A)+SUM(3:$4)", "SUM(B:D)", "SUM(A1:D1)"] {
            for base in [None, Some((2u32, 1u32))] {
                let e = crate::formula::parse(f).unwrap();
                let t = Encoder { sheet: &sheet, base, name: &|_| None }.encode(&e).unwrap_or_else(|| panic!("{} can't be written", f));
                assert_eq!(decode(&t, &[], base.unwrap_or((0, 0)), &L).as_deref(), Some(f));
            }
        }
        let none = |_: &str| None;
        let cell = |f: &str| Encoder { sheet: &sheet, base: None, name: &none }.encode(&crate::formula::parse(f).unwrap());
        assert_eq!(decode(&cell("SUM('My Sheet'!A1:B2)+'My Sheet'!$C$3").unwrap(), &[], (0, 0), &L).as_deref(), Some("SUM('My Sheet'!A1:B2)+'My Sheet'!$C$3"));
        // functions since 2003, cells beyond the old sheet, and blocks used as arrays
        for f in ["IFERROR(A1,0)", "SUMIFS(A:A,B:B,1)", "A70000", "IW1", "A1:A3*2", "SUM(A1:A3*2)", "FILTER(A1:A3,B1:B3)", "Other!A1"] {
            assert!(cell(f).is_none(), "{}", f);
        }
    }

    /// The two tables of functions agree.
    #[test]
    fn numbers_match_names() {
        for f in FUNCS {
            let (n, c) = NAMES[f.1 as usize].rsplit_once(':').unwrap();
            assert_eq!(n, f.0);
            if let Some(k) = f.2 {
                assert_eq!(c.parse::<u8>().unwrap(), k, "{}", n);
            }
        }
    }
}
