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
  Liberation Sans/Serif/Mono (Arial, Times New Roman, Courier New), Inter and IBM Plex Sans (for the interface and for cells) and
  DejaVu for symbols are compiled into the binary, so column widths and layouts match Excel on
  any distribution. Their licences are in `assets/fonts/`.
- **File dialogs.** If your desktop provides an XDG portal, zenity or kdialog, Tabula uses your
  native Open/Save dialogs; otherwise it uses its own built-in dialog. The installer adds the
  portal and zenity as optional extras (skip them with `--minimal`). To force the built-in
  dialog, run with `TABULA_BUILTIN_DIALOGS=1`.
- **Printing.** Tabula lays out the pages and writes the PDF itself (with the embedded fonts).
  To send pages to a printer it hands that PDF to CUPS (`lp`), which almost every desktop
  distribution already has; the installer adds the CUPS client as an optional extra. Without it,
  Print still offers **Save as PDF**.

To build manually: `cargo build --release`, then run `target/release/tabula [file]`. That needs more than
8 GB of memory; `cargo build --profile light` (in `target/light`) needs about 6 GB. `install.sh` chooses by how much is
free, and `TABULA_BUILD=light ./install.sh` chooses for it.

## Features

**Files:** open and save `.xlsx`, `.ods`, `.xls` and `.csv` (also `.tsv`/`.txt`).
XLSX keeps formulas, number formats, fonts, fills, borders, alignment, merged cells,
column widths/row heights, frozen panes, row/column groups, AutoFilter and conditional formatting.
Recent files appear on the File tab.

**Grid:** Excel's full extent of 1,048,576 rows × 16,384 columns (A to XFD), lettered columns and
numbered rows, smooth pixel scrolling (trackpads scroll per pixel, wheel notches by 3 rows),
zoom (10–400%), frozen panes drawn as separate panes so selections never bleed into them,
hidden rows/columns, text overflow into empty neighbouring cells (across a frozen pane too), and `####` when a number doesn't fit.
The scroll bars span a standard working area of 1,000 rows × 100 columns (or the data plus a margin,
if larger), so dragging a thumb to the end always reaches the end of the sheet's working area.

**Sheet tabs:** double-click a tab, or right-click it and choose Rename, to rename it in place;
Enter or clicking elsewhere keeps the new name, Esc cancels.

**Formula bar height:** drag the handle under the formula bar to make it taller or shorter; it
snaps to whole rows of text, from 1 to 10, and stays that height (also next time Tabula opens)
until you change it. Double-click the handle to fit it to the formula or text in view, or back to
one row when the bar is empty. Ctrl+Shift+U switches between one row and three.

**Formatting from the row above** (File > Options > Editing): when you type into a cell with no
formatting of its own, it can take the formatting of the cell above: all formats, the font, the
borders and shading, the font, borders and shading together, or just the number format.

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

Other things that keep large models quick: following a long chain (a running balance down
100,000 rows) beside formulas over whole columns finds the affected formulas with an interval
index rather than rescanning every column reference at each step, and ranges wider than a few
columns (whole rows such as `$5:$5`, a year of weekly columns) are checked only against the
columns that changed; dynamic-array formulas
(an XLOOKUP returning several columns, FILTER, UNIQUE) are found through an index of their
spill areas, however many there are; SUM, AVERAGE, COUNT, MIN, MAX
and similar over one whole reference (such as `=A2/SUM(A:A)` down a column) are worked out once
per step and shared; formulas that pick their cells at run time (OFFSET, INDIRECT) and those
depending on them are shared out between all threads; and a small batch of slow formulas (a few
heavy SUMPRODUCTs) is split between threads too, while quick ones stay on one thread to avoid
the overhead.

**Calculation progress:** a recalculation that takes more than a moment carries on in the
background, and the status bar shows **Calculating (N threads)** with a bar and the percentage
done, as Excel does. Before the first formula is calculated it may briefly show **Preparing
calculation** while Tabula works out which formulas are affected and in what order. N is the
number of CPU threads actually working on the current batch of formulas (one when the formulas
have to be calculated one after another, such as a running balance). While it runs the sheet can
still be scrolled, editing waits until it has finished, and **Esc** stops it within a moment,
including during the preparation. The status bar then shows **Calculate**: F9, or the next
edit, calculates only the formulas still owed, not the whole workbook. Undo and Redo keep the
record of which formulas depend on which cells, so the first edit after an undo is as quick as
any other. The formulas of a file being opened show the same threads and percentage in the
status bar, or in the small loading window when a file is opened from the desktop.

If a recalculation seems slow, start Tabula from a terminal with `TABULA_PROFILE=1 tabula
file.xlsx` and make the edit: the terminal shows how long each stage took (finding the affected
formulas, linking them up, and each batch of formulas), which pinpoints the cause.
Opening a file this way also prints a line for each sheet by name, largest first: its cells,
formulas and blank formatted cells, where its contents and its formatting end, and the time
spent reading it, parsing its formulas and storing it. Formatting that ends far below the
contents means there are unused rows worth deleting.
`cargo run --release --example edit_file -- file.xlsx "Sheet!D13=5"` does the same without the
window.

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

**Excel formatting:** fonts, fills, number formats, alignment, turned text, theme colours and
their tints (with Excel's own arithmetic), all 13 border types, formats of whole rows and
columns, conditional formatting (colour scales, icon sets and data bars included), gridlines
turned off, zoom and the workbook's default style are read from .xlsx files and saved again.
A cell's own format always counts, as in Excel, even when it's based on a named style such as
Comma or Currency. Two cells share the border between them, so it's drawn once, with Excel's
widths and dash patterns.

**Aligning everything:** Home > Alignment > Align All Cells lines up every cell on every sheet to
the top, middle or bottom, whatever is selected (each can also go on the Quick Access Toolbar).
Options > "Align cells to the top in new spreadsheets" does it for new ones.

**Defined names (Formulas tab):** give a cell, a range, a value or a formula a name, such as
`VAT_Rate`, and use it in formulas: `=B2*VAT_Rate`. Select cells and type a name in the Name Box, or
use Define Name, or Create from Selection (Ctrl+Shift+F3) to make names from labels. The Name
Manager (Ctrl+F3) lists, changes and deletes them; renaming a name updates the formulas using it. A
name can belong to the whole workbook or to one sheet (`Budget!Rate`). The Name Box's arrow and
Go To jump to a name's cells, F3 puts a name in the formula you're typing, and names work in data
validation, conditional formatting, and the data of charts from Excel, including names that grow
with their data (`OFFSET`).

**Tables (Insert > Table, Ctrl+T, or Home > Format as Table):** a table has a name, headings, a
banded style and its own filter buttons, and grows when you type below or beside it, or press Tab
in its last cell. A formula typed in an empty column fills the whole column, and new rows get it
too. Formulas can use names instead of cells: `=SUM(Sales[Amount])`, `=[@Qty]*[@Price]`,
`=Sales[[#Totals],[Amount]]`; renaming the table or a heading updates them. The Table Design tab
has the table's name and size, header and total rows, banding, Convert to Range, and all 60 of
Excel's styles plus any of the workbook's own, in the workbook's theme colours.

**Narrow windows:** as the window gets narrower, ribbon buttons drop their labels in stages and
show just their icons (the tooltips still name them). When a tab still doesn't fit, arrows appear
at the ends of the ribbon: click them, or turn the mouse wheel over the ribbon, to reach the rest.

**Opening and saving large files:** files open and save in the background, so the window keeps
responding. A short progress bar at the right of the status bar, beside the view buttons, shows how far it
has got. Opening a
file from the desktop (or the command line) shows a small Tabula window with a progress bar until
the workbook is ready; small files skip it and open straight away. Closing Tabula while a save is
running waits for the save to finish, so the file is never left half written.

**Fast opening of .xlsx files:** the cells are read straight from each sheet's XML, every sheet
at once on its own thread, and a large sheet is split into pieces read in parallel too. Shared
formulas (Excel saves a filled-down formula once and marks the rest as copies) are expanded for
each cell. Formulas are
parsed, and the record of which formulas depend on which cells is built, on every thread. A
2.4 million-cell workbook that took 11 seconds to open now takes about 2 on two cores, and
machines with more cores gain more. Ordinary references, numbers and names in formulas are picked out by a
direct scanner rather than regular expressions, which are kept for unusual ones. The umya-based reader remains as a fallback for anything the
fast reader can't handle, and `TABULA_UMYA=1` forces it. The fast reader also keeps all the text
of rich-text cells and decodes Excel's `_x000D_` character codes, both of which umya missed.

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
Ctrl+click or Shift+click selects several tabs, to colour, delete, hide, move or copy them together.
(Typing and formatting still go to the sheet in view only.) Right-click > **Move or Copy** takes
sheets to another place, to a new workbook or to another one open in Tabula, and **Export to New
File** saves them as a file. They keep their formatting, charts, tables and names. Formulas that use a
sheet left behind become links to this workbook, or keep their results if it hasn't been saved yet.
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

**Start-up window** (File > Options > General): open Tabula maximised, or at the size and position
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
Average, Max, Min, Product, Count Numbers, StdDev/StdDevp and Var/Varp, and given a number format.
**Show Values As** in Value Field Settings has all of Excel's calculations: % of grand, column, row or
parent total, % of an item, difference and % difference from an item (or the previous or next one),
running total and % running total, ranks and Index. Row and column fields can be sorted A to Z, Z to A or by value,
filtered to chosen items, and grouped.
The arrow on a report's headings sorts and filters each field: **Label Filters** (begins with, contains,
is between and so on), **Date Filters** (before, after, this month, last quarter and so on), **Value
Filters** (items whose Sum of Net is over 1,000, say) and **Top 10** (the top or bottom few, by number,
percentage or sum, within each group). As in Excel, a field has one kind of filter at a time and totals
cover only what's showing. **Calculated Field** adds a value worked out from the others, such as
`=Net/Units`; it uses each group's totals, so a grand total is worked out afresh and not added up.
**Group** (Alt+Shift+→, or right-click a label) puts the selected labels together as a group, which can be
renamed, in a field of its own such as Region2, and groups can go into groups; with one number selected it
asks for a start, an end and a size and puts the numbers into ranges such as 0-99 and 100-199; and with one
date, it groups by any of seconds, minutes, hours, days, months, quarters and years, or by a number of days
such as weeks, from and to the dates you choose. **Ungroup** (Alt+Shift+←) undoes either.
Some Linux desktops use those keys to move windows, so both are on the PivotTable Analyze tab too.
Right-click a label for **Subtotals and Layout** (a field's own subtotals, such as Average and Max on a line
each, its own form, blank lines after items, and items with no data), **Rename Item** (the source keeps its own
name) and **Calculated Item**, such as `=North+South`, which can also use `Region[1]` for the first item or
`Region[-1]` for the one before. As in Excel, totals count calculated items too, and they can't go with
averages, filters on the same field, or ranges. Report Layout also arranges several filters in columns or rows.
The **PivotTable Analyze** tab has Refresh (Alt+F5) and Refresh All (Ctrl+Alt+F5), Change Data Source,
Compact, Outline or Tabular layout, subtotals and grand totals on or off, Show Details (double-clicking a value
does the same: the records behind it open on a new sheet), Clear and PivotChart. As in Excel, the
cells of a PivotTable can't be typed over; select the whole report and press Delete to remove it.
A PivotTable made from a table follows it as it grows.

**Slicers and timelines (Insert > Slicer, Insert > Timeline):** panels on the sheet that filter a
PivotTable, or for slicers a table, by clicking. Click an item to see only that, Ctrl+click to add or
remove one, Shift+click or drag for a run of them; the button with ticks (Alt+S) lets plain clicks choose
several, and the funnel (Alt+C) clears the filter. Items with nothing left to show are pale. On a timeline,
click a year, quarter, month or day, drag across several, or drag an end of what's chosen; the list at the
right changes between years, quarters, months and days. The field needn't be in the report. Move one by its
heading or edge, resize it by its handles, and press Delete to remove it. The **Slicer** (or **Timeline**)
tab has its caption, settings (sorting, items with no data), styles, columns and sizes, and **Report
Connections**, which lets one filter several PivotTables made from the same data.
Groups collapse to their totals with the button beside their name, a double-click on it, or Collapse
Field for all of them. With several values, **Σ Values** in the fields pane stands for them: drag it to
Rows to put them down the side, or above or below other fields. Subtotals can go at the top or the
bottom of each group; with several values down the rows they're always at the bottom, as in Excel.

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
dragging back over the selection erases. Double-click the fill handle to fill down to the
last row of data in the sheet. While you drag, a count of rows and columns follows the pointer.
The formula bar can be expanded by dragging its bottom edge (or Ctrl+Shift+U / the ˅ button).

**Ribbon:** File (backstage), Home, Insert, Page Layout, Formulas, Data, Review and View tabs laid out like Excel 365,
with a quick-access toolbar, formula bar with Name Box, status bar with Sum/Average/Count and zoom.

**Editing:** Cut/Copy/Paste (and to/from other apps as tab-separated text), Paste Special
(All, Formulas, Values, Formats, Values & number formats, All except borders, Column widths,
Values as negative; Add/Subtract/Multiply/Divide; Skip blanks; Transpose), Paste Values,
Paste as Negative, Paste Transpose, Paste Formatting, Format Painter, Fill Down/Right,
Undo/Redo, Find & Replace, Go To, Insert/Delete cells/rows/columns (references adjust like Excel),
formula point-mode (click or arrow to insert references), F4 absolute/relative cycling,
automatic closing of brackets.

**What goes with cells:** copying, moving and filling cells takes their data validation, conditional
formatting, notes and merged areas along (filling leaves out notes and merged areas). Paste Special >
Validation copies the rules alone.

**Pasting from other programs:** a table copied from Word, LibreOffice, a web page or Google
Sheets pastes as rows and columns, keeping bold and italic and any line breaks inside a cell; text
pastes split at tabs and line breaks (quoted fields with line breaks, as Excel writes them, stay
in one cell). Copying cells in Tabula puts an HTML table on the clipboard as well as text, so they
paste into word processors as a table. On Wayland desktops Tabula reads the clipboard directly,
and falls back to `wl-paste` or `xclip` if it has to.

**Insert and Paste** (right-click a row or column heading): inserts as many rows or columns as
were copied at that point and pastes them in. It's greyed out when nothing has been copied.

The right-click menu for cells, rows and columns starts with two lines of buttons: font, font size
and Wrap Text, then bold, italic, underline, borders, fill colour, font colour and a list of number formats
(accounting, percent, comma and more). The menu stays open behind the lists and palettes they open, and closes as soon as you
choose something from one or press a button. Click elsewhere or press Esc to close whichever is in front.

**Your own tools on the right-click menu** (File > Options > General > Choose Menu Tools): choose from 49 tools, such as
alignment, merging, decimal places, sorting and AutoSum, for those two lines, and add a third if you like. Select a line or a
tool on the right and double-click a tool on the left to add it there; Up and Down reorder them and move them between lines.
The window shows how the menu will look. A line with nothing on it isn't shown. **Reset to Default** puts back the two lines
Tabula comes with.

The right-click menu groups the paste choices as a row of icons under "Paste Options:" (Paste,
Values, Formatting, Values and Formats, Transpose, Column Widths, As Negative), each with a
tooltip, with Paste Special… below them.

**Flash Fill:** type an example or two of what you want beside your data, such as a first name taken from
a full name, and Tabula works out the rest: parts of a cell, several cells joined, initials, capitals, email
addresses or phone numbers laid out differently. While you type the next one, the others show in grey:
Enter fills them in and Esc turns them down. Or press Ctrl+E (Data > Flash Fill, also on Home > Fill) to fill
the blank cells below your examples. The results are plain values, so they don't change with the data.
File > Options > Editing turns the offers off.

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

**Conditional formatting:** Home > Conditional Formatting has Excel's menu, with galleries of data
bars, colour scales and icon sets, and short windows for the usual rules.
- **New Rule** offers Excel's six kinds: all cells by value (2- and 3-colour scales, data bars, 20
  icon sets), cells that contain (a value, text, a date such as last week, blanks or errors), top or
  bottom, above or below average (or 1 to 3 standard deviations from it), unique or duplicate, and
  a formula. Any rule's format is chosen in Format Cells.
- **Data bars** can have a gradient or solid fill, a border, their own colours for negative numbers,
  an axis, a direction, and set limits. **Icon sets** can mix icons from any set, leave some out, turn
  the order round and hide the numbers.
- **Manage Rules** lists the rules of the selection or of any sheet, in order: add, edit, duplicate,
  delete, move up or down, change what they apply to (several ranges, separated by commas) and Stop
  If True. Nothing changes until OK or Apply.
- All of it is saved in `.xlsx` and `.ods`, and is printed.

**AutoFit:** double-click the boundary to the right of a column heading to fit the column to
its longest entry (at most half your screen's width, so a long note doesn't make a column
unusable). Double-click the boundary below a row number to fit the row: a row grows only for
text with Wrap Text on; otherwise it goes back to the standard height. With several whole
columns or rows selected, all of them are fitted.

**Help with formulas:** as you type a formula, a list shows the functions and names that start with
what you've typed (Tab puts one in, the up and down arrows choose, Esc closes the list). Within a
function's brackets, a prompt shows what it expects, with the current argument in bold and explained.
Insert Function (Shift+F3 or *fx*) explains each function beside the list: what it does, each argument
and a worked example. Search it by name or by what you want to do. File > Options > Editing turns the
prompts off.

**Track Calculation:** select a cell and choose Formulas > Track Calculation (also on the right-click menu).
A window over the sheet shows the whole way through the cell, from the first inputs to the final results, as
a row of steps to click. Below are what feeds the current step and what uses it: click one to step into it.
Go To shows the step on its sheet, or tick "Go there as I step". The sheet outlines the current step in orange,
what feeds it in blue, what uses it in green and the rest of the way in purple. Names, tables, other sheets,
OFFSET and INDIRECT, charts, PivotTables and links to other workbooks are all followed. Where there are several
ways, the longest is shown first; stepping into another cell shows the way through that one.

**Errors explained:** selecting a cell with an error such as #N/A or #DIV/0! shows what it means, what's behind
it in this cell, what to try, and the cell it started in when it came from another one. It goes away when you
move on or start editing. File > Options > Editing turns it off.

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

**Links (Insert > Link, or Ctrl+K):** link a cell to a web page, an email address, a file or another
place in the workbook, with a ScreenTip if you like. Click once to follow a link; click and hold to
select its cell. A web or email address typed into a cell becomes a link (Ctrl+Z takes off just the
link). The `HYPERLINK` function works too. Tabula asks before it opens anything other than a web page
or an email.

**Passwords (Review > File Password, or File > Set Password):** encrypt the file so that it can't be
opened without a password, change the password, or remove it. This takes effect the next time you
save. **Save As** has the same choice in its own dialog; the desktop's file dialog, which has nowhere to
type a password, is behind its System Dialog button. Tabula asks for the password of a protected file
when you open it. A lost password can't be recovered.

| File | Encryption written | Also opened |
|---|---|---|
| `.xlsx` | AES-256 with SHA-512, as Excel 2013 and later write it | Every kind from Excel 2007 on |
| `.xls` | RC4, 128 bits (**weak**, but all the format has); up to 15 characters | Every kind from Excel 97 on |
| `.ods` | AES-256 (OpenDocument 1.2 and later) | LibreOffice's older Blowfish and newer AES-GCM files |

Excel itself can't open a password-protected `.ods` file: use `.xlsx` for people with Excel. A `.csv`
file can't have a password, and Tabula tells you before saving one.

**Protection (Review > Protect Sheet, Protect Workbook):** stop a sheet from being changed except in
the ways you tick (Excel's own list: format cells, insert rows, sort, use AutoFilter and so on) and in
cells that aren't locked (Format Cells > Protection). Tab moves between the cells that can be changed.
Formulas set to Hidden aren't shown. Protecting the workbook stops sheets from being added, deleted,
renamed, moved, hidden or shown. Both can have a password, both are kept in `.xlsx`, `.xls` and `.ods`,
and protection from Excel and LibreOffice files is followed. This guards against changes, not
against reading: use a file password for that.

**Cell styles (Home > Cell Styles):** Excel's gallery of built-in styles (Good, Bad and Neutral, Data and
Model, Titles and Headings, Themed and Number Format), with Excel's own definitions, in the workbook's
theme colours. Right-click one to apply, modify, duplicate or delete it, or add your own with New Cell
Style, which starts from how the selected cell looks. Changing a style changes the cells that have it,
apart from anything you've since set on them by hand. Merge Styles from a File copies another
workbook's styles. Styles are read from and saved to `.xlsx` and `.ods` files, so Excel and LibreOffice
show them by name. In `.xls` files cells keep their look but not the style's name.

**Colours and the standard style:** a new workbook has the theme and standard style Excel has had since
2023: the same twelve theme colours and Aptos Narrow 11. A file you open keeps its own. Aptos Narrow
isn't a font that can be given away, so on screen and on paper Carlito stands in for it. The colour palette has, from the top,
Theme Colours, Standard Colours, Recent Colours, No Fill (or Automatic) and More Colours, which opens
the extended range underneath, with a box for a hex or R, G, B value. A small dot marks the colours
used by cells on the current sheet.

**Auto Save (the switch at the left of the title bar, or File > Auto Save):** the switch turns it on with the
interval you last used, 5 minutes to begin with. File > Auto Save has the choices: off, every 1, 2, 5, 10, 15, 20, 30 or 60 minutes, or an interval of
your own from 1 to 1,440 minutes. The time runs from your first unsaved change. Tabula waits until
you've finished typing, and doesn't save by itself (it tells you why in the status bar) if the workbook has never
been saved, if something in it would be lost, or if another program has changed the file.
Every save, automatic or not, writes a new file and then swaps it in, so a save that's cut short
leaves the old one whole.

**Options (File > Options, or the gear at the right of the title bar):** settings are in sections, chosen
on the left:

- **General:** how the window opens, how new spreadsheets start, the quick links, and the tools on the right-click menu.
- **Appearance:** light, dark or the desktop's theme, the accent colour, the title bar, the colour
  palette and the font of the ribbon, menus and dialogs. "Use desktop setting" follows KDE Plasma, GNOME
  and others through the desktop portal, and changes with them while Tabula is open.
- **Sheet View:** Focus Cell, gridlines, and whether the sheet stays white in the dark theme.
- **Editing:** formatting from the row above, and Flash Fill.
- **Formulas:** help while typing, explanations of errors, and Track Calculation.
- **Data:** automatic data conversion (below).
- **Saving:** Auto Save.

Changes show straight away; Cancel puts everything back. They're kept in `~/.config/tabula/settings`.

**Automatic data conversion (Options > Data):** each thing Tabula makes of text by itself can be stopped on its
own: removing leading zeros, rounding numbers of 16 digits or more, reading 12E5 as scientific notation,
dates, times, a plus sign in front of a number, percentages, currency, thousands separators, brackets for
negatives, true and false, and links. This covers typing, pasting, opening CSV and text files, and
importing. What's stopped stays as text, exactly as it was. A cell that already has a number or date
format still takes numbers and dates.

**Focus Cell (View > Focus Cell, Alt+W, E, F):** highlights the row and column of the selected cell, in one of
ten colours. It can also show only while Find and Replace is open. It's never printed or saved.

**Import Data (Data > Import Data):** brings in data from CSV and text files, PDFs, other workbooks (.xlsx,
.xls, .ods), saved web pages, JSON, XML and Word documents. A window shows what was found before anything
goes on the sheet: which table, page or sheet to take, how text is split (worked out by itself, by any
character, or into fixed widths), its encoding, lines to leave out, and what each column is (General, Text,
a date in a given order, or left out). It goes on a new sheet or from a cell of this one, as a table if you
like. A PDF's tables are worked out from where its text is; pages that are pictures (scans) can't be read.

**Fix Misspellings (Data > Fix Misspellings):** finds entries nearly the same as another, such as Rfance and
franec for France, and renames the ones you tick. The right spellings are those used most, or a list you
give. Each can be given another replacement, and one Undo brings them all back. Entries whose numbers
differ (Unit 12 and Unit 13) are never taken for each other.

**Find Unused Data (Review > Find Unused Data):** lists whole sheets that aren't connected to the rest of the
workbook: no formula, chart, PivotTable, rule or link elsewhere uses anything on them, and they take no data
from other sheets or workbooks. A sheet with even one used cell is never listed, so data brought in from
another system and only partly used is left alone. Go To shows a sheet, only empty ones are ticked to start
with, and one Undo brings back what's deleted.

**Window icon:** the window identifies itself as `tabula`, matching the installed
`tabula.desktop`, so KDE, GNOME and other desktops show Tabula's icon on the title bar and task
bar.

**Formulas:** work as they do in Excel, including dynamic-array spilling (`#SPILL!`),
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

**GROUPBY** works as in Excel, with all eight arguments: headings, totals and subtotals at either end, sorting by
labels or results, a filter, and hierarchies or tables. Its function can be any of Tabula's without its
brackets (`SUM`, `PERCENTOF`), a `LAMBDA`, or several in `HSTACK` (side by side) or `VSTACK` (one above another),
with names of your own beside them. `LAMBDA`, `LET`, `HSTACK`, `VSTACK`, `PERCENTOF` and `ARRAYTOTEXT` came with it,
and a `LAMBDA` can be given a name in Name Manager.

**Fuzzy matching** (Tabula's own functions: Excel shows #NAME? for them once it recalculates):

- `=FUZZYCOMPARE(A2,"France")` gives Match, Close match or No match. Give a range to check a whole column.
- `=FUZZYSEARCH("Rfance",A2:A99,B2:B99)` finds the closest entry and answers from another column. It can say
  what to give when nothing's close, how close is close enough, and which match to take (0 for them all).
- `=FUZZYMATCH` gives the position, `=FUZZYSCORE` how alike two entries are (0 to 1), and `=FUZZYDISTANCE` the number of
  letters to add, take out, change or swap (Damerau-Levenshtein).

Capitals, accents and extra spaces don't count, and the same words in another order are a close match.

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
| Fill down / right, Flash Fill | Ctrl+D / Ctrl+R, Ctrl+E |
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
| Stop a long calculation | Esc |
| Open a validation list (or AutoFilter) | Alt+Down |
| Print, print preview | Ctrl+P, Ctrl+F2 |
| New or edit note | Shift+F2 |
| Insert or edit link | Ctrl+K |
| New, Open, Save, Save As, Close | Ctrl+N, Ctrl+O, Ctrl+S, F12, Ctrl+W |
| Insert sheet, insert function | Shift+F11, Shift+F3 |
| Name Manager, names from selection, use a name | Ctrl+F3, Ctrl+Shift+F3, F3 |
| Insert chart beside the data / on its own sheet | Alt+F1 / F11 |
| Refresh PivotTable / refresh all | Alt+F5 / Ctrl+Alt+F5 |
| Collapse / expand ribbon | Ctrl+F1 |
| Expand / collapse formula bar | Ctrl+Shift+U |
| Ribbon key tips | Alt, then letters (e.g. Alt H B A = All Borders, Alt A S S = Sort, Alt W F F = Freeze Panes, Alt H O I = AutoFit column). Excel 2003 sequences such as Alt E S (Paste Special) also work, and the Paste Special dialog accepts V, T, F, E etc. |

Mouse actions also work like Excel: drag to select, Shift-click to extend, drag header borders
to resize, double-click a border to AutoFit, right-click for context menus,
Ctrl+mouse wheel to zoom and Shift+wheel to scroll sideways.

## Notes and current limitations

- **.ods** files are read and written with all their formatting: fonts, colours, number formats,
  alignment, every border type, column and row sizes and formats, merged cells, groups,
  conditional formats, notes, filters, frozen panes, zoom, tab colours, page setup and page
  breaks. A file saved by Tabula and opened again is exactly as it was. Things OpenDocument has no
  place for (Excel's exact format code, centre across selection, accounting underlines) are kept
  in attributes of Tabula's own, which LibreOffice drops if it saves the file.
  Microsoft-only functions such as XLOOKUP are written with the standard `COM.MICROSOFT.`
  names; LibreOffice needs version 24.8 or later to understand them.
- **.xls (Excel 97–2003)** files are also read and written with their formatting, and with the
  formulas the old format knows (such as SUM, IF, VLOOKUP and SUMPRODUCT). A formula with a newer
  function, such as IFERROR, SUMIFS or XLOOKUP, is saved as its current value. Of conditional
  formats, .xls holds comparisons and formulas (up to three on the same cells) but no colour
  scales, data bars or icons. It has room for 56 colours, 65,536 rows and
  256 columns.
- **Before saving over a file**, Tabula lists anything that would be lost, whether it's something the
  format can't hold or something in the original that Tabula doesn't load, and offers Save As
  instead. Auto Save leaves such a file alone. Tabula doesn't load pictures, shapes and text boxes,
  sparklines, form controls, embedded files, the text of headers and footers, formatting of single
  words within a cell, replies in threaded comments, scenarios, connections to outside data, macros, or
  the chart kinds added in Excel 2016 (waterfall, treemap and so on).
- **Document properties** such as author and title aren't kept, and that isn't listed.
- **XLSX import** reads values, formulas, styles, widths, merges, frozen panes, hidden sheets and AutoFilter
  ranges, conditional formats and groups.
- **Filters:** what each column of an AutoFilter is set to is read from `.xlsx` files and saved
  back: ticked values and dates, one or two conditions, and cell or text colour. Excel's Top 10,
  above/below average, relative date ("this month") and icon filters are kept as they are; Tabula
  goes on showing the values they let through, so change or reapply those in Excel. As in Excel,
  opening a file shows the rows that were showing when it was saved; Reapply filters again.
  An `.xls` file holds one or two conditions, or up to two ticked (or unticked) values, for each
  column; for a longer list or a colour, the rows stay hidden but the filter's setting goes, and
  you're told before saving.
- **Links on cells** are kept in all three formats. In `.ods` they can only be on text, so links on
  numbers, formulas and blank cells are listed as lost.
- **Protection:** a password set in Excel can't be worked out from the file, so when a protected `.xlsx`
  file is saved as `.xls` or `.ods` the protection stays but its password goes (you're told; unprotect
  and protect again in Tabula to keep one). LibreOffice reads passwords with accented letters
  differently from Excel in `.xls` files. Ranges with a password of their own (Excel's Allow Edit
  Ranges) stay locked in Tabula. A password *to modify* a file is kept, but Tabula doesn't ask for it.
- **Tables** are kept in `.xlsx` files with their style, filter, totals and calculated columns, and
  in `.ods` files that Tabula opens again (other programs see a named range, without the style).
  Formulas using a table's name become ordinary references in `.ods` and `.xls`. The dropdown of
  functions in the totals row isn't there yet: type a formula such as `=SUBTOTAL(101,[Amount])`.
- **Defined names** are kept in `.xlsx`, `.ods` and `.xls` files (comments not in `.xls`). A name
  that refers to another workbook, or uses a function Tabula doesn't have, is
  kept as it is, and formulas using it keep their saved results. In `.ods` and `.xls` files a chart
  drawn from names is saved with the cells they stand for at the time.
- **PivotTables in files:** in `.xlsx` files they're Excel's own PivotTables, both ways. Tabula's open in
  Excel as real ones, with its field list, which refresh when the file is opened; so Excel asks whether to
  save when you close it. The source's records aren't stored a second time inside the PivotTable, so a copy
  of the report sheet alone can't be refreshed. 'Years and Months' becomes Excel's two fields, Years and the
  date in months. Grouping date-times into days, and dates used both grouped and not, are things Excel
  does differently: those stay as ordinary cells in Excel, and you're told.
  Excel's own PivotTables are live in Tabula, including compact, outline and tabular forms, page filters,
  dates grouped in every way Excel has, numbers in ranges, groups made by hand and groups of those, collapsed
  groups, values down the rows, calculated fields and items, chosen subtotals, fields each in their own form,
  blank lines, renamed items, items with no data, all the Show Values As calculations, label, date, value and top
  10 filters, and items put in order by hand. Those that use something Tabula hasn't got (subtotals
  of the innermost field, sorting by the figures of one row or column, or calculated items with another formula
  for some cells) show as Excel saved them and go back into the file
  untouched, moving with their cells; Alt+F5 on one says what it is. PivotTables from a
  data model, another workbook or a database stay only as cells, which you're told before saving.
  Slicers and timelines are Excel's own in `.xlsx` files too, both ways. Excel lets one filter several
  PivotTables only when they have the same groups, calculated fields and items; you're told of any it won't
  filter there. Those of PivotTables Tabula can only show are kept but can't be clicked, and those of a data
  model are lost, which you're told. LibreOffice has no slicers: it shows a note in their place, and doesn't
  apply what they hide of fields that aren't in the report. `.ods` files keep them for Tabula alone, and
  `.xls` files can't.
  In `.ods` files a PivotTable is saved as its cells, and Tabula alone can refresh it after reopening.
- **Charts in files:** `.xlsx`, `.ods` and `.xls` all keep charts, and chart sheets. In `.ods` and `.xls`
  files trendlines, error bars and combined or 3-D types from Excel are left out, which you're told.
  An `.xls` file has 56 colours and four line widths for everything in it, so a chart's are matched to
  the nearest. Chart Filters aren't kept there.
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
  (Excel 365's reply chains) become ordinary notes. Notes are kept in `.xlsx`, `.ods` and `.xls`.
- **Links in `.xls`:** links to other workbooks are saved as values (you get a warning).
- **Chart Filters** are kept by Tabula in `.xlsx` files. Excel shows every series and category
  when it opens the file.
- **Groups:** row and column groups (Data > Group) are read from and saved to `.xlsx`, including
  nested levels and collapsed groups.
- **Dates:** Excel's built-in short date follows your computer's region (06/12/2026 in the UK), as
  it does in Excel, and is saved back as Excel's own short date.
- **Page Break Preview:** only `.xlsx` remembers that a sheet was left in this view.
- **Data validation** is kept in `.xlsx`, `.ods` and `.xls`. In `.xls` files a rule that uses cells on
  another sheet is saved through `INDIRECT`, because that format doesn't allow them directly (Tabula
  turns it back when it opens the file). Rules an `.xls` file can't hold, such as a typed list longer
  than 255 characters, are listed in a warning before you save.
- **Opening very large `.xlsx` files** is dominated by reading the file. Tabula keeps Excel's
  saved results rather than recalculating everything, as Excel does. A formula that Tabula
  calculates differently from Excel only shows the difference after it is recalculated.
- Not included (by design, to keep it lean): macros (VBA). An `.xlsm` file opens without its macros, and is
  saved as a new `.xlsx` file.
- Dates are entered and shown in UK order (dd/mm/yyyy), and the currency buttons default to £.

## Project layout

```
src/address.rs      A1 references, ranges, grid limits
src/value.rs        values, errors, Excel coercion and comparison rules
src/numfmt.rs       number-format engine and serial dates
src/workbook.rs     workbook / sheet / cell / style model
src/chart.rs        chart model, series detection and drawing
src/pivot.rs        PivotTable model, aggregation and layout
src/pivot_calc.rs   calculated fields, and filters by label, date and figures
src/io/xlsx_pivots.rs  PivotTables in .xlsx files, as Excel's own
src/slicer.rs       slicers and timelines: what they filter, and drawing them
src/io/xlsx_slicers.rs  the same in .xlsx files
src/formula/        lexer & parser, evaluator, functions, criteria, reference rewriting
src/formula/engine.rs  dependency graph and parallel, incremental recalculation
src/calcprogress.rs    threads in use and percentage done, for the status bar
src/cellstore.rs    cell storage in shared blocks (cheap undo) with change tracking
src/names.rs        defined names
src/weblinks.rs     links on cells
src/crypt.rs        files protected with a password: decrypting and encrypting
src/protect.rs      protected sheets and workbooks
src/carry.rs        what goes along with copied cells
src/io/ods_charts.rs charts in .ods files
src/io/xls_notes.rs what's drawn on a sheet in .xls files: notes, charts, filter arrows
src/io/xls_charts.rs charts in .xls files
src/io/xls_filters.rs filters in .xls files
src/io/rules.rs     data validation in .ods and .xls files
src/validation.rs   data validation rules
src/ops.rs          paste special, sort, filter, dedupe, text to columns, insert/delete, grouping, find
src/fill.rs         fill-handle AutoFill series
src/trace.rs        what feeds a cell, what uses it and the way through it
src/errhelp.rs      what an error means and what's behind it
src/fuzzy.rs        how alike two pieces of text are, and finding misspellings
src/import.rs       reading files of data for Import Data (src/pdfread.rs: tables in PDFs)
src/bloat.rs        finding sheets the rest of the workbook doesn't use
src/convert.rs      the automatic conversions, and which are stopped
src/flash.rs        Flash Fill: working out a pattern from examples
src/condfmt.rs      conditional formatting evaluation
src/cf_icons.rs     the icons of icon sets
src/io/xlsx_cond.rs conditional formatting in .xlsx files
src/sheetcopy.rs    sheets as a whole: renaming, deleting, taking them to another workbook
src/formula/help.*  what each function does and expects
src/links.rs        links to other workbooks: finding, updating, changing and breaking them
src/print.rs        page layout for printing (breaks, scaling, headings, charts, page numbers)
src/pdf.rs          PDF writer with embedded TrueType fonts
src/fonts.rs        embedded fonts and text measurement for printing
src/io/             xlsx, xls (BIFF8), ods and csv readers and writers
src/app/            UI controller: rendering, keyboard/mouse, commands, dialogs, settings/themes
ui/                 Slint UI (ribbon, grid, dialogs, icons)
tests/              formula semantics and file round-trip tests
```

Run the tests with `cargo test`.

## Licence

Copyright (C) 2026-2027 Gary Belcher

Tabula is free software: you can redistribute it and/or modify it under the terms of the GNU General
Public License, version 3, as published by the Free Software Foundation. It's distributed in the hope
that it will be useful, but without any warranty; without even the implied warranty of merchantability
or fitness for a particular purpose. The full licence is in `LICENSE`.

Other people's work in Tabula keeps its own licence:

- **[Slint](https://slint.dev)**, which draws the interface, is used under the GNU General Public License,
  version 3. This and the other Rust crates are listed, with their licences, in `THIRD-PARTY-LICENSES.txt`.
- **Fonts** (`assets/fonts/`): Carlito, IBM Plex Sans, Inter and Liberation under the SIL Open Font License
  1.1, Caladea under the Apache License 2.0, and DejaVu under the Bitstream Vera licence.
- **Office theme** (`src/io/office_theme.xml`) from
  [openxlsx-data](https://github.com/JanMarvin/openxlsx-data), and the **files used for testing**: see
  `tests/data/README.md` and `tests/data/LICENSES.txt`.

Microsoft and Excel are trademarks of the Microsoft group of companies. Tabula is an independent program,
not made, endorsed or supported by Microsoft.
