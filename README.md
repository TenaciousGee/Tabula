# Tabula

A fast, focused spreadsheet for Linux, written in Rust with a [Slint](https://slint.dev) UI.
Tabula deliberately covers the core of Microsoft Excel that accountants use every day,
with Excel's grid, ribbon layout, keyboard shortcuts and formula behaviour.

![icon](assets/tabula-128.png)

## Install

```bash
./install.sh            # installs dependencies, builds, installs to ~/.local
./install.sh --system   # system-wide install to /usr/local (uses sudo)
./install.sh --no-deps  # skip system packages (you manage them yourself)
./install.sh --uninstall
```

The script supports apt (Debian/Ubuntu/Mint), dnf (Fedora/RHEL), pacman (Arch/Manjaro) and
zypper (openSUSE). It installs Rust via rustup if needed (Rust 1.95+ is required), builds a
release binary, then installs the binary, icons, a desktop entry and file associations for
`.xlsx`, `.xls`, `.ods` and `.csv`.

It also installs the **Carlito** and **Liberation** fonts, which are metric-compatible with
Calibri, Arial and Times New Roman, so column widths and layouts match Excel.

To build manually: `cargo build --release`, then run `target/release/tabula [file]`.

## Features

**Files:** open and save `.xlsx`, `.ods`, `.xls` and `.csv` (also `.tsv`/`.txt`).
XLSX keeps formulas, number formats, fonts, fills, borders, alignment, merged cells,
column widths/row heights, frozen panes, row/column groups, AutoFilter and conditional formatting.
Recent files appear on the File tab.

**Grid:** Excel's full extent of 1,048,576 rows × 16,384 columns (A to XFD), lettered columns and
numbered rows, smooth pixel scrolling (trackpads scroll per pixel, wheel notches by 3 rows),
zoom (10–400%), frozen panes drawn as separate panes so selections never bleed into them,
hidden rows/columns, text overflow into empty neighbouring cells, and `####` when a number doesn't fit.
The scroll bars span a standard working area of 1,000 rows × 100 columns (or the data plus a margin,
if larger), so dragging a thumb to the end always reaches the end of the sheet's working area.

**Sheet tabs:** add, rename (double-click), delete, duplicate, reorder, colour, hide and unhide.
The ☰ button, or right-clicking the navigation arrows, lists every sheet so you can jump straight to one.
A draggable splitter sets how much room the tabs get versus the horizontal scroll bar,
which always keeps a minimum width. Double-click the splitter to reset it.

**Mouse editing like Excel:** drag the border of a selection (the pointer becomes a hand) to move cells,
or hold Ctrl to copy. You're asked before existing data is overwritten.
Drag the fill handle (the small square at the bottom-right) to extend a series:
1, 2, 3 → 4, 5…; Jan → Feb…; Monday → Tuesday…; Q1 → Q2…; Item 9 → Item 10; 1st → 2nd; dates by day or month.
Formulas are copied with relative references. Ctrl+drag swaps copy and series for single cells;
dragging back over the selection erases. Double-click the fill handle to fill down alongside adjacent data.
The formula bar can be expanded by dragging its bottom edge (or Ctrl+Shift+U / the ˅ button).

**Ribbon:** File (backstage), Home, Formulas, Data and View tabs laid out like Excel 365,
with a quick-access toolbar, formula bar with Name Box, status bar with Sum/Average/Count and zoom.

**Editing:** Cut/Copy/Paste (and to/from other apps as tab-separated text), Paste Special
(All, Formulas, Values, Formats, Values & number formats, All except borders, Column widths,
Values as negative; Add/Subtract/Multiply/Divide; Skip blanks; Transpose), Paste Values,
Paste as Negative, Paste Transpose, Paste Formatting, Format Painter, Fill Down/Right,
Undo/Redo, Find & Replace, Go To, Insert/Delete cells/rows/columns (references adjust like Excel),
formula point-mode (click or arrow to insert references), F4 absolute/relative cycling,
automatic closing of brackets.

**Data:** Sort A→Z / Z→A and multi-level Custom Sort (Excel ordering: numbers, text, logicals,
errors, blanks last), AutoFilter with value checklists, search and custom conditions,
Remove Duplicates, the full three-step Text to Columns wizard (delimited or fixed width with automatic
detection; break lines you click, drag and double-click; text qualifier; per-column General / Text /
Date (DMY, MDY, YMD, MYD, DYM, YDM) / Do not import; destination; decimal and thousands separators;
trailing minus; overwrite warning), Group/Ungroup rows and columns
with outline buttons and level buttons, Show/Hide Detail.

**Formatting:** Format Cells dialog with Number (General, Number, Currency, Accounting, Date,
Time, Percentage, Fraction, Scientific, Text, Custom), Alignment, Font, Border, Fill and
Protection tabs. The number-format engine follows Excel's format codes: sections, conditions,
colours, thousands scaling, fractions, elapsed time, accounting alignment and so on.
Conditional Formatting covers cell-value rules, text rules, duplicates/unique, top/bottom N and %,
above/below average, blanks/errors, formula rules, 2- and 3-colour scales and data bars, plus
a Rules Manager.

**Formulas:** functionally identical to Excel, including dynamic-array spilling (`#SPILL!`),
Excel's error values, type coercion, comparison rules, 15-digit precision and the 1900 date
system. Operators: `+ - * / ^ & % = <> < > <= >=` and range `:`.

| Category | Functions |
|---|---|
| Maths | SUM, SUMIF, SUMIFS, SUMPRODUCT, SUMSQ, PRODUCT, SUBTOTAL, ROUND, ROUNDUP, ROUNDDOWN, MROUND, INT, TRUNC, MOD, ABS, SIGN, SQRT, POWER, EXP, LN, LOG, LOG10, PI, CEILING, CEILING.MATH, FLOOR, FLOOR.MATH, EVEN, ODD, RAND, RANDBETWEEN, SEQUENCE |
| Counting & statistics | COUNT, COUNTA, COUNTBLANK, COUNTIF, COUNTIFS, AVERAGE, AVERAGEA, AVERAGEIF, AVERAGEIFS, MIN, MAX, MINA, MAXA, MINIFS, MAXIFS, MEDIAN, MODE, LARGE, SMALL, RANK, RANK.EQ, STDEV(.S/.P), VAR(.S/.P) |
| Logical | IF (nested), IFS, IFERROR, IFNA, AND, OR, NOT, XOR, SWITCH, CHOOSE, TRUE, FALSE |
| Lookup | XLOOKUP (all match and search modes), XMATCH, INDEX, MATCH, VLOOKUP, HLOOKUP, LOOKUP, OFFSET, INDIRECT, ROW(S), COLUMN(S), ADDRESS, TRANSPOSE, UNIQUE, FILTER, SORT |
| Text | LEFT, RIGHT, MID, LEN, CONCATENATE, CONCAT, TEXTJOIN, FIND, SEARCH (wildcards), TRIM, CLEAN, UPPER, LOWER, PROPER, SUBSTITUTE, REPLACE, REPT, EXACT, TEXT, VALUE, NUMBERVALUE, FIXED, DOLLAR, CHAR, CODE, T, N, TEXTBEFORE, TEXTAFTER, TEXTSPLIT |
| Date & time | DATE, DAY, MONTH, YEAR, EOMONTH, EDATE, TODAY, NOW, WEEKDAY, WEEKNUM, ISOWEEKNUM, DAYS, DATEDIF, NETWORKDAYS, WORKDAY, YEARFRAC, DATEVALUE, TIMEVALUE, TIME, HOUR, MINUTE, SECOND |
| Financial | PMT, IPMT, PPMT, PV, FV, NPER, RATE, NPV, IRR, XNPV, XIRR, SLN |
| Information | ISBLANK, ISNUMBER, ISTEXT, ISNONTEXT, ISLOGICAL, ISERROR, ISERR, ISNA, ISEVEN, ISODD, ISFORMULA, NA, ERROR.TYPE |
| Database | DSUM, DCOUNT, DCOUNTA, DAVERAGE, DMAX, DMIN, DGET |

The criteria syntax (`">=100"`, `"<>"`, `"="`, wildcards `* ? ~`), SUBTOTAL's 1–11 / 101–111
behaviour with filtered and hidden rows, and whole-column references (`SUMIFS(E:E, B:B, "Rent")`)
all behave as in Excel.

## Keyboard shortcuts (same as Excel)

| Action | Keys |
|---|---|
| Move / extend / jump to edge | Arrows, Shift+Arrows, Ctrl+Arrows, Ctrl+Shift+Arrows |
| Page down/up, screen right/left | PgDn/PgUp, Alt+PgDn/Alt+PgUp |
| Next / previous sheet | Ctrl+PgDn / Ctrl+PgUp |
| Start of row, A1 (or pane corner), last used cell | Home, Ctrl+Home, Ctrl+End |
| Edit cell, cancel, commit and move | F2, Esc, Enter/Shift+Enter, Tab/Shift+Tab |
| New line in a cell, fill the selection | Alt+Enter, Ctrl+Enter |
| Toggle absolute references | F4 (while editing) |
| Repeat last action | F4 (not editing) |
| Select region / all, column, row | Ctrl+A, Ctrl+Shift+*, Ctrl+Shift+Space, Ctrl+Space, Shift+Space |
| Copy, Cut, Paste, Paste Special, Paste Values | Ctrl+C, Ctrl+X, Ctrl+V, Ctrl+Alt+V, Ctrl+Shift+V |
| Undo / Redo | Ctrl+Z / Ctrl+Y |
| Fill down / right | Ctrl+D / Ctrl+R |
| Today's date / current time | Ctrl+; / Ctrl+Shift+; |
| Copy formula / value from above | Ctrl+' / Ctrl+Shift+" |
| AutoSum | Alt+= |
| Format Cells, Font tab | Ctrl+1, Ctrl+Shift+F |
| Bold, Italic, Underline, Strikethrough | Ctrl+B/2, Ctrl+I/3, Ctrl+U/4, Ctrl+5 |
| General, Currency, Percent, Scientific, Date, Time, Number | Ctrl+Shift+~ $ % ^ # @ ! |
| Outline border / remove borders | Ctrl+Shift+& / Ctrl+Shift+_ |
| Insert / delete cells | Ctrl+Shift++ / Ctrl+- |
| Hide / unhide rows, columns | Ctrl+9, Ctrl+Shift+9, Ctrl+0, Ctrl+Shift+0 |
| Group / ungroup, toggle outline symbols | Alt+Shift+→ / Alt+Shift+←, Ctrl+8 |
| Toggle AutoFilter, open filter dropdown | Ctrl+Shift+L, Alt+↓ |
| Find, Replace, Go To, Find next | Ctrl+F, Ctrl+H, Ctrl+G or F5, Shift+F4 |
| Show formulas, calculate | Ctrl+`, F9 |
| New, Open, Save, Save As, Close | Ctrl+N, Ctrl+O, Ctrl+S, F12, Ctrl+W |
| Insert sheet, insert function | Shift+F11, Shift+F3 |
| Collapse / expand ribbon | Ctrl+F1 |
| Expand / collapse formula bar | Ctrl+Shift+U |
| Ribbon key tips | Alt, then letters (e.g. Alt H B A = All Borders, Alt A S S = Sort, Alt W F F = Freeze Panes, Alt H O I = AutoFit column). Excel 2003 sequences such as Alt E S (Paste Special) also work, and the Paste Special dialog accepts V, T, F, E etc. |

Mouse actions also work like Excel: drag to select, Shift-click to extend, drag header borders
to resize, double-click a border to AutoFit, right-click for context menus,
Ctrl+mouse wheel to zoom and Shift+wheel to scroll sideways.

## Notes and current limitations

- **.xls (Excel 97–2003)** is saved with values and formatting. Formulas are written as their
  results, because the old format can't store modern functions; Tabula warns you when this
  happens. Save as `.xlsx` to keep formulas.
- **.ods**: groups and conditional formatting aren't written yet (you get a warning).
  Microsoft-only functions such as XLOOKUP are written with LibreOffice's `COM.MICROSOFT.`
  names, so they need LibreOffice 24.8 or later.
- **XLSX import** reads values, formulas, styles, widths, merges, frozen panes, hidden sheets and AutoFilter
  ranges. Existing conditional-format rules and outline groups in imported XLSX files aren't
  read yet. Rules you create in Tabula are saved.
- Not included (by design, to keep it lean): charts, pivot tables, macros/VBA, printing, comments,
  data validation, tables (Ctrl+T), Flash Fill and Name Manager.
- Dates are entered and shown in UK order (dd/mm/yyyy), and the currency buttons default to £.

## Project layout

```
src/address.rs      A1 references, ranges, grid limits
src/value.rs        values, errors, Excel coercion and comparison rules
src/numfmt.rs       number-format engine and serial dates
src/workbook.rs     workbook / sheet / cell / style model
src/formula/        lexer & parser, evaluator (spilling, recalc), functions, criteria, reference rewriting
src/ops.rs          paste special, sort, filter, dedupe, text to columns, insert/delete, grouping, find
src/fill.rs         fill-handle AutoFill series
src/condfmt.rs      conditional formatting evaluation
src/io/             xlsx, xls (BIFF8 writer), ods, csv
src/app/            UI controller: rendering, keyboard/mouse, commands, dialogs
ui/                 Slint UI (ribbon, grid, dialogs, icons)
tests/              formula semantics and file round-trip tests
```

Run the tests with `cargo test`.
