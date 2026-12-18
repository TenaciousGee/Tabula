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

### Standalone

Tabula is a single self-contained binary. It does not use or need LibreOffice, and it needs no
extra fonts or dialog tools at run time:

- **Fonts are embedded.** Carlito and Caladea (metric-compatible with Calibri and Cambria),
  Liberation Sans/Serif/Mono (Arial, Times New Roman, Courier New), Inter for the interface and
  DejaVu for symbols are compiled into the binary, so column widths and layouts match Excel on
  any distribution. Their licences (SIL OFL and the Bitstream Vera licence) are in
  `assets/fonts/`.
- **File dialogs.** If your desktop provides an XDG portal, zenity or kdialog, Tabula uses your
  native Open/Save dialogs; otherwise it uses its own built-in dialog. The installer adds the
  portal and zenity as optional extras (skip them with `--minimal`). To force the built-in
  dialog, run with `TABULA_BUILTIN_DIALOGS=1`.
- **Printing.** Tabula lays out the pages and writes the PDF itself (with the embedded fonts).
  To send pages to a printer it hands that PDF to CUPS (`lp`), which almost every desktop
  distribution already has; the installer adds the CUPS client as an optional extra. Without it,
  Print still offers **Save as PDF**.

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

**Quick Access Toolbar:** the buttons at the left of the title bar are yours to choose. The arrow
at their end ticks commands on and off, and More Commands… adds, removes and reorders them from a
list of about 25. The default is Save, Save As, Clear Filter, Undo and Redo, and Reset to Default
brings that back. Your choice is kept in `~/.config/tabula/settings`.

**Tooltips:** every ribbon button, the Quick Access Toolbar, the formula bar buttons, the sheet
tab buttons and the chart Format pane show an Excel-style tooltip (name, shortcut and a
one-line description) when you rest the pointer on them. Menus, including the right-click
menus, show an icon beside each command.

**Notes (Review tab):** New/Edit Note (Shift+F2), Delete (selection, whole sheet or whole
workbook), Previous/Next Note, Show/Hide Note and Show All Notes. Cells with a note get Excel's
red triangle, and resting the pointer on the cell shows the note. Notes move with inserted and
deleted rows and columns, and are kept in `.xlsx` and `.ods` files.

**External links (Data > Edit Links, or Review > Edit Links):** formulas such as
`='[Budget.xlsx]Totals'!B4` or `=SUM('/home/me/[Budget.xlsx]Totals'!B1:B9)` are recognised.
Opening a workbook with links tells you how many there are. Edit Links lists each source workbook
with its folder, status (OK / Source not found) and number of linking cells, plus every cell that
uses the selected link (click to go there). You can Update Values from the source, Change Source,
Break Link or Break All (the formulas become their current values). Linked cells keep their last
values between updates, as in Excel, and links are saved as genuine Excel external links.

**Calculation (Formulas tab):** Calculation Options switches between Automatic and Manual. In
Manual mode the status bar shows **Calculate** when results are out of date; F9 calculates the
workbook and Shift+F9 the active sheet. Ctrl+Alt+F9 (or Calculation Options > Calculate Every
Formula) recalculates every formula from scratch. **Enable Iterative Calculation** (also in
Calculation Options) repeats circular references until they settle (up to 100 times, or the
file's own settings). These settings are saved in `.xlsx` files.

**Speed on large workbooks:** Tabula keeps a map of which cells each formula reads. A change
recalculates only the formulas that depend on it, directly or through other formulas, not the
whole workbook. Those formulas are put in order and split into levels that don't depend on each
other, and each level is calculated in parallel on all your CPU cores. SUMIFS, COUNTIFS,
AVERAGEIFS and the other *IFS functions, XLOOKUP, XMATCH, MATCH and VLOOKUP/HLOOKUP with exact
matching use hash indexes of their ranges, built once and shared by every formula that reads the
same range, so thousands of lookups over full columns stay quick. Opening a file keeps the results
Excel saved (as Excel does); only formulas without a saved result, volatile functions (TODAY,
NOW, RAND, OFFSET, INDIRECT…) and whatever depends on them are calculated. Undo snapshots share
unchanged cells, so they cost almost nothing even on very large sheets.

**Circular references:** a formula that reads a range including its own cell (for example
`=(SUMIFS(F:F,$R:$R,$B60)*1000)/$C60` in F60) is a circular reference. Excel and Tabula start
each cell in the loop from its previous result, so cells outside the loop (such as `$C60`)
are always calculated first. The status bar names a cell in the loop, as Excel does.

**Printing (Ctrl+P, File > Print, Page Layout tab):** a Print dialog with live page preview,
printer choice (any CUPS printer, or Save as PDF), copies, what to print (active sheet, whole
workbook or the selection), Ignore Print Area, orientation, paper size (A4, A5, A3, Letter,
Legal), margins (Normal, Wide, Narrow), scaling (percentage, or fit the sheet, all columns or all
rows on one page), gridlines, row and column headings, page numbers and horizontal centring. Pages
break down then across, as Excel does, and include fills, borders, wrapped and overflowing text,
merged cells and charts. Page Layout > Print Area sets or clears the print area from the
selection. Print areas and page settings are saved in `.xlsx` files.

**Opening and saving large files:** files open and save in the background, so the window keeps
responding. A short progress bar at the right of the status bar, beside the view buttons, shows how far it
has got. Opening a
file from the desktop (or the command line) shows a small Tabula window with a progress bar until
the workbook is ready; small files skip it and open straight away. Closing Tabula while a save is
running waits for the save to finish, so the file is never left half written.

**Page Break Preview (View tab, or the button beside the zoom slider):** the sheet shows its
printed pages, each labelled "Page N", with everything outside the print area greyed out.
Automatic page breaks are dashed blue lines, manual ones and the print area's edge are solid.
Drag any of them: an automatic break becomes a manual one where you drop it, a break dragged off
the print area is removed, and dragging the edge changes the print area. Page Layout > Breaks (and
the right-click menu in this view) inserts a break above and left of the active cell, removes one,
or resets them all. Manual breaks move with inserted and deleted rows, are used for printing and
PDFs, and are saved in `.xlsx` along with the view, so Excel opens the sheet the same way. As in
Excel, a sheet set to fit on a number of pages ignores manual breaks.

**Sheet tabs:** add, rename (double-click), delete, duplicate, reorder, colour, hide and unhide.
A coloured tab is filled with its colour, and its name is drawn in black or white, whichever is
easier to read on that colour. The active tab has bold text and an underline.
The ☰ button, or right-clicking the navigation arrows, lists every sheet so you can jump straight to one.
A draggable splitter sets how much room the tabs get versus the horizontal scroll bar,
which always keeps a minimum width. Double-click the splitter to reset it.

**Charts (Insert tab):** Column, Bar, Line, Pie, Doughnut, Area and Scatter, each with clustered,
stacked and 100% stacked variants where Excel has them. Tabula picks up headings and category labels
from the selection the way Excel does, skips text-only columns, and keeps charts live: change the
data and the chart redraws. Click a chart to select it, drag it to move, drag its handles to resize,
and press Delete to remove it (Ctrl+C / Ctrl+X / Ctrl+V copy, cut and paste charts). The **Chart Design**
tab adds or removes the title, axis titles, data labels, gridlines and legend, changes colours and
chart type, switches rows and columns, and edits the data range (Select Data). Alt+F1 inserts a chart
beside the data and F11 puts one on its own sheet. Charts are saved in `.xlsx` as real Excel charts
and read back from `.xlsx` files made by Excel or other programs.

**Chart data ranges:** with a chart selected, its ranges are outlined on the sheet as in Excel
(purple for category labels, blue for values, green for series names). Drag the handle at a
range's bottom-right corner to make it longer or shorter. With the whole chart selected, ranges
running alongside it follow, so every series and the labels stay the same length; with one series
selected (click its line, bars or slices), only that series' range changes, so each series can
cover its own cells. In the Format pane (Chart Design > Format
Selection), each series has Series name, Series values and Category labels fields; the
range button beside each one lets you click and drag across the cells to use instead of typing.
**Select Data Source** (Chart Design > Select Data, or right-click a chart) works as in Excel: the
chart data range with a button to pick it on the sheet, Switch Row/Column, Legend Entries (Series)
with Add, Edit, Remove and Move Up/Down, the Horizontal (Category) Axis Labels with Edit, a tick box
to show or hide each series and category, and Hidden and Empty Cells (show empty cells as gaps,
zero or a connecting line, and whether data in hidden rows and columns is plotted). Edit Series
takes the series name (a cell or text) and values, and for scatter charts the X values; every
range box has a button that hides the dialog while you drag across the cells (Esc brings it back).
Changes show in the chart as you make them, and Cancel puts the chart back as it was. Choosing a
series in the list selects it on the chart too (outlined, with its cells shaded on the sheet), and
clicking a series on the chart behind the dialog selects it in the list, so it's always clear which
is which. The sheet behind is only lightly dimmed so the chart stays easy to see.

**Dialogs** can be moved: drag them by their title bar.

**Start-up window** (File > Options > Start-up): open Tabula maximised, or at the size and position
it had when it was last closed (the default). The window's place is saved when Tabula closes.

**Selecting chart elements:** the outline follows the element itself, as in Excel: a selected line
gets a soft halo along its path (curves included) with a handle on every data point, each bar or
slice of a selected series is outlined, and a single selected point or slice is outlined on its own.

**Quick Format:** click a chart element (a series, the title, the legend, an axis, the data labels
or the plot area) and a small panel opens beside it: a colour palette for its line, fill or text,
the line weight for line series, Markers, Smooth and Labels for a series, Bold for text, and More
Options… for the full Format pane. Clicking a series also shades its cells in the sheet (name in
green, categories in purple, values in blue), so you can see where its data comes from.

**Resizing columns and rows:** while you drag a column or row border, a label beside it shows the
new size in points and pixels, for example "Width: 48.00 pt (64 px)".

**Chart Filters** (Chart Design tab or the chart's right-click menu) tick boxes choose which series
and which categories the chart shows, without touching the data. A single series can also be
hidden with "Show this series in the chart" in the Format pane. Hidden series keep their colours.

**PivotTables (Insert > PivotTable):** choose the source range and a new or existing sheet, then build
the report in the **PivotTable Fields** pane: tick fields, or drag them between Filters, Columns, Rows
and Values (drag a field out of the areas to remove it). Value fields can be summarised by Sum, Count,
Average, Max, Min, Product, Count Numbers, StdDev/StdDevp and Var/Varp, shown as % of grand, column or
row total, and given a number format. Row and column fields can be sorted A to Z, Z to A or by value,
filtered to chosen items, and dates grouped by years, quarters, months, years and months, or days.
The **PivotTable Analyze** tab has Refresh (Alt+F5) and Refresh All (Ctrl+Alt+F5), Change Data Source,
Compact or Tabular layout, subtotals and grand totals on or off, Show Details (double-clicking a value
does the same: the records behind it open on a new sheet), Clear and PivotChart. As in Excel, the
cells of a PivotTable can't be typed over; select the whole report and press Delete to remove it.

**Formatting chart elements:** click any part of a selected chart (a series, a single bar or
slice, the title, legend, either axis, the plot area or the data labels) to select it, or pick it
from the Current Selection list on the Chart Design tab. Double-click, or press Format Selection,
to open the **Format** pane. For a series you can point its name at a different cell (or type
a name), change its values and category labels, and set fill, border or line colour, line width,
markers and data labels. You can also colour one data point, reorder series, and add or remove
them. Axes take a title, fixed minimum, maximum and major unit, a number format, font size and
colour, and can hide their labels. The title, legend and data labels take a font size, colour and
bold, and the chart and plot areas take fill and border colours. An automatic title follows the
series name until you type your own. All of this is saved in `.xlsx` and read back.

**Multiple selections:** hold Ctrl while clicking or dragging (cells, column or row headings) to
add more areas to the selection. Formatting, borders, Format Cells, clearing (Delete), Ctrl+Enter
and the status bar totals apply to every area, and a chart made from areas that line up (for
example dates in A and amounts in E) uses them as one table. As in Excel, copying several
separate areas isn't allowed.

**Mouse editing like Excel:** drag the border of a selection (the pointer becomes a hand) to move cells,
or hold Ctrl to copy. You're asked before existing data is overwritten.
Drag the fill handle (the small square at the bottom-right) to extend a series:
1, 2, 3 → 4, 5…; Jan → Feb…; Monday → Tuesday…; Q1 → Q2…; Item 9 → Item 10; 1st → 2nd; dates by day or month.
Formulas are copied with relative references. Ctrl+drag swaps copy and series for single cells;
dragging back over the selection erases. Double-click the fill handle to fill down alongside adjacent data.
The formula bar can be expanded by dragging its bottom edge (or Ctrl+Shift+U / the ˅ button).

**Ribbon:** File (backstage), Home, Insert, Page Layout, Formulas, Data, Review and View tabs laid out like Excel 365,
with a quick-access toolbar, formula bar with Name Box, status bar with Sum/Average/Count and zoom.

**Editing:** Cut/Copy/Paste (and to/from other apps as tab-separated text), Paste Special
(All, Formulas, Values, Formats, Values & number formats, All except borders, Column widths,
Values as negative; Add/Subtract/Multiply/Divide; Skip blanks; Transpose), Paste Values,
Paste as Negative, Paste Transpose, Paste Formatting, Format Painter, Fill Down/Right,
Undo/Redo, Find & Replace, Go To, Insert/Delete cells/rows/columns (references adjust like Excel),
formula point-mode (click or arrow to insert references), F4 absolute/relative cycling,
automatic closing of brackets. The right-click menu groups the paste choices as a row of icons
under "Paste Options:" (Paste, Values, Formatting, Values and Formats, Transpose, Column Widths,
As Negative, Paste Special…), each with a tooltip.

**Data:** Sort A→Z / Z→A and multi-level Custom Sort (Excel ordering: numbers, text, logicals,
errors, blanks last), AutoFilter with value checklists, search and custom conditions,
Remove Duplicates, the full three-step Text to Columns wizard (delimited or fixed width with automatic
detection; break lines you click, drag and double-click; text qualifier; per-column General / Text /
Date (DMY, MDY, YMD, MYD, DYM, YDM) / Do not import; destination; decimal and thousands separators;
trailing minus; overwrite warning), **Convert to Text** (next to Text to Columns, and on the
right-click menu): one click does what the wizard does with Delimited, Tab and column format Text,
turning numbers, dates and formula results in the selected columns into text, Group/Ungroup rows and columns
with outline buttons and level buttons, Show/Hide Detail.

**Formatting:** Format Cells dialog with Number (General, Number, Currency, Accounting, Date,
Time, Percentage, Fraction, Scientific, Text, Custom), Alignment, Font, Border, Fill and
Protection tabs. The number-format engine follows Excel's format codes: sections, conditions,
colours, thousands scaling, fractions, elapsed time, accounting alignment and so on.
Conditional Formatting covers cell-value rules, text rules, duplicates/unique, top/bottom N and %,
above/below average, blanks/errors, formula rules, 2- and 3-colour scales and data bars, plus
a Rules Manager.

**AutoFit:** double-click the boundary to the right of a column heading to fit the column to
its longest entry (at most half your screen's width, so a long note doesn't make a column
unusable). Double-click the boundary below a row number to fit the row: a row grows only for
text with Wrap Text on; otherwise it goes back to the standard height. With several whole
columns or rows selected, all of them are fitted.

**Formula references in colour:** when you edit a cell holding a formula (F2, double-click, or
click into the formula bar), each reference in the formula is drawn in its own colour, and the
cells it refers to are outlined and lightly shaded in the same colour, as in Excel. The same
reference written twice keeps one colour. Click or drag in the sheet to insert references as
usual.

**Data validation (Data > Data Validation):** Excel's three tabs.
- **Settings:** allow Any value, Whole number, Decimal, List, Date, Time, Text length or Custom
  (a formula that must be TRUE). Use between, not between, equal to, greater than and so on;
  limits can be values or formulas (`=$B$1`). Lists can be typed (`Yes,No,Maybe`) or come from
  a range, including on another sheet (`=Lists!$A$1:$A$20`). There are also Ignore blank and
  In-cell dropdown options.
- **Input Message:** a title and message shown beside the cell when it's selected.
- **Error Alert:** Stop (Retry / Cancel), Warning ("Continue?" Yes / No / Cancel) or Information
  (OK / Cancel), with your own title and message.

A list cell shows a dropdown arrow; click it or press Alt+Down to choose. The button's arrow
offers **Circle Invalid Data** (red circles round entries that break their rule) and **Clear
Validation Circles**. A circle disappears when you correct its cell. Rules move with inserted and
deleted rows and columns, and are kept in `.xlsx` files, including lists on other sheets.

**Options (File > Options):**
- **Theme:** Light, Dark, or Use desktop setting. The desktop setting reads KDE Plasma's colour
  scheme, the XDG desktop portal (GNOME, KDE and others) and GNOME's own setting, and Tabula
  follows changes while it's open.
- **Accent colour:** ten presets, your desktop's accent colour, or any colour as a hex code.
- **Other choices:** an accent-coloured or neutral title bar, and standard, faint, strong or
  custom gridlines. In the dark theme you can choose a dark sheet (text and borders with no colour
  of their own, or set to black, are shown light) or keep the sheet white as Excel does.

Settings are kept in `~/.config/tabula/settings`.

**Window icon:** the window identifies itself as `tabula`, matching the installed
`tabula.desktop`, so KDE, GNOME and other desktops show Tabula's icon on the title bar and task
bar.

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
| Show formulas, calculate workbook / sheet | Ctrl+`, F9 / Shift+F9 |
| Recalculate every formula | Ctrl+Alt+F9 |
| Open a validation list (or AutoFilter) | Alt+Down |
| Print, print preview | Ctrl+P, Ctrl+F2 |
| New or edit note | Shift+F2 |
| New, Open, Save, Save As, Close | Ctrl+N, Ctrl+O, Ctrl+S, F12, Ctrl+W |
| Insert sheet, insert function | Shift+F11, Shift+F3 |
| Insert chart beside the data / on its own sheet | Alt+F1 / F11 |
| Refresh PivotTable / refresh all | Alt+F5 / Ctrl+Alt+F5 |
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
  Microsoft-only functions such as XLOOKUP are written with the standard `COM.MICROSOFT.`
  names that the ODF format uses. Tabula reads them back itself; if you open such a file in
  another program, LibreOffice needs version 24.8 or later to understand them.
- **XLSX import** reads values, formulas, styles, widths, merges, frozen panes, hidden sheets and AutoFilter
  ranges. Existing conditional-format rules and outline groups in imported XLSX files aren't
  read yet. Rules you create in Tabula are saved.
- **PivotTables in files:** a PivotTable is saved as its current values and formatting, so any
  spreadsheet program shows the report. Tabula also stores the PivotTable's layout in the file
  (`.xlsx` and `.ods`), so it can still be refreshed and rearranged after reopening in Tabula. Excel
  sees it as ordinary cells rather than a live PivotTable.
- **Charts in files:** `.xlsx` keeps charts. `.ods` and `.xls` don't store them yet (you get a warning).
  A chart that came from Excel and hasn't been changed in Tabula is written back exactly as Excel
  wrote it, together with its style and colour parts, so combo charts, trendlines, error bars,
  styles and other details Tabula doesn't edit are kept. Its references follow renamed sheets and
  inserted or deleted rows and columns, and the values cached in the chart (series names,
  categories and values) are refreshed from the sheet, so Excel shows the right legend names.
  Series names come from their cells even when those rows or columns are hidden (for example
  inside a collapsed group), as in Excel, and a chart set to "Show data in hidden rows and
  columns" keeps that setting.
  A chart you edit in Tabula is rebuilt from Tabula's model; line and scatter series keep straight
  or smoothed lines exactly as they were. Chart sheets stay chart sheets.
  A PivotChart reopens as an ordinary chart of the PivotTable's cells.
- **Notes vs threaded comments:** Tabula's notes are Excel's classic notes. Threaded comments
  (Excel 365's reply chains) aren't read. `.xls` files don't keep notes (you get a warning).
- **Links in `.ods`/`.xls`:** only `.xlsx` stores links to other workbooks; the other formats
  save those cells as values (you get a warning).
- **Chart Filters** are kept by Tabula in `.xlsx` files. Excel shows every series and category
  when it opens the file.
- **Groups:** row and column groups (Data > Group) are read from and saved to `.xlsx`, including
  nested levels and collapsed groups.
- **Dates:** Excel's built-in short date follows your computer's region (06/12/2026 in the UK), as
  it does in Excel, and is saved back as Excel's own short date.
- **Page breaks in `.ods`/`.xls`:** only `.xlsx` keeps manual page breaks and the Page Break
  Preview view.
- **Data validation in `.ods`/`.xls`:** only `.xlsx` keeps validation rules; the other formats
  warn you that they won't be saved.
- **Opening very large `.xlsx` files** is dominated by reading the file. Tabula keeps Excel's
  saved results rather than recalculating everything, as Excel does. A formula that Tabula
  calculates differently from Excel only shows the difference after it is recalculated.
- Not included (by design, to keep it lean): macros/VBA, tables (Ctrl+T), Flash Fill and
  Name Manager.
- Dates are entered and shown in UK order (dd/mm/yyyy), and the currency buttons default to £.

## Project layout

```
src/address.rs      A1 references, ranges, grid limits
src/value.rs        values, errors, Excel coercion and comparison rules
src/numfmt.rs       number-format engine and serial dates
src/workbook.rs     workbook / sheet / cell / style model
src/chart.rs        chart model, series detection and drawing
src/pivot.rs        PivotTable model, aggregation and layout
src/formula/        lexer & parser, evaluator, functions, criteria, reference rewriting
src/formula/engine.rs  dependency graph and parallel, incremental recalculation
src/cellstore.rs    cell storage in shared blocks (cheap undo) with change tracking
src/validation.rs   data validation rules
src/ops.rs          paste special, sort, filter, dedupe, text to columns, insert/delete, grouping, find
src/fill.rs         fill-handle AutoFill series
src/condfmt.rs      conditional formatting evaluation
src/links.rs        links to other workbooks: finding, updating, changing and breaking them
src/print.rs        page layout for printing (breaks, scaling, headings, charts, page numbers)
src/pdf.rs          PDF writer with embedded TrueType fonts
src/fonts.rs        embedded fonts and text measurement for printing
src/io/             xlsx, xls (BIFF8 writer), ods, csv
src/app/            UI controller: rendering, keyboard/mouse, commands, dialogs, settings/themes
ui/                 Slint UI (ribbon, grid, dialogs, icons)
tests/              formula semantics and file round-trip tests
```

Run the tests with `cargo test`.
