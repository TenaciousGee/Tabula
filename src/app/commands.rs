//! Named commands (ribbon, menus, shortcuts) and popup menu definitions.

use super::{App, EditMode, Pending, from_color};
use crate::{Dlg, MenuEntryVM, State};
use slint::{ComponentHandle, ModelRc, VecModel};
use tabula::address::{MAX_COLS, MAX_ROWS, Range};
use tabula::formula::refs::Axis;
use tabula::ops::{self, PasteOpts, PasteWhat};
use tabula::workbook::*;

pub(crate) const FONTS: &[&str] = &[
    "Calibri", "Aptos Narrow", "Arial", "Cambria", "Candara", "Consolas", "Courier New", "Georgia", "IBM Plex Sans", "Inter", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
    "Carlito", "Liberation Sans", "Liberation Serif", "DejaVu Sans", "Noto Sans", "Noto Serif",
];
const SIZES: &[&str] = &["8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28", "36", "48", "72"];

pub const ACCOUNTING_GBP: &str = "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-";
pub const COMMA_STYLE: &str = "_-* #,##0.00_-;-* #,##0.00_-;_-* \"-\"??_-;_-@_-";

/// The icon shown beside a menu command (empty for none).
pub(crate) fn menu_icon(cmd: &str) -> &'static str {
    let c = cmd.split(':').next().unwrap_or(cmd);
    match c {
        "cut" | "chart-cut" => "cut",
        "copy" | "chart-copy" => "copy",
        "paste" | "paste-formulas" => "paste",
        "paste-special" => "paste-special",
        "paste-values" => "paste-values",
        "paste-formats" => "paste-formats",
        "paste-values-formats" => "paste-values-formats",
        "paste-transpose" => "paste-transpose",
        "paste-widths" => "paste-widths",
        "paste-negative" => "paste-negative",
        "convert-text" => "convert-text",
        "text-to-columns" => "text-cols",
        "track" => "track",
        "flash-fill" => "flash-fill",
        "save-as" => "save-as",
        "page-break-preview" | "view-normal" => "page-break-preview",
        "break-insert" | "break-remove" | "breaks-reset" => "page-break",
        "insert-cells-dialog" | "insert-cols" | "insert-rows" | "new-sheet" => "insert",
        "delete-cells-dialog" | "delete-cols" | "delete-rows" | "tab-delete" | "chart-delete" | "pv-delete" => "delete",
        "clear-contents" | "clear-formats" | "clear-all" | "pv-clear" | "filter-clear" => "clear",
        "filter-by-value" | "filter" => "filter",
        "sort-az" => "sort-az",
        "sort-za" => "sort-za",
        "sort-dialog" => "sort",
        "format-cells" | "chart-format" => "format",
        "col-width" | "row-height" | "autofit-cols" | "autofit-rows" => "width",
        "hide-cols" | "hide-rows" | "tab-hide" => "hide-detail",
        "unhide-cols" | "unhide-rows" | "unhide-sheet" => "show-detail",
        "group" => "group",
        "ungroup" => "ungroup",
        "note-new" | "note-edit" => "comment-new",
        "note-delete" | "notes-delete-all" | "notes-delete-sheet" => "comment-delete",
        "note-toggle" | "notes-show-all" => "comment-show",
        "note-next" => "comment-next",
        "note-prev" => "comment-prev",
        "print-preview" => "preview",
        "data-validation" => "validation",
        "dv-circle" | "dv-uncircle" => "circle-invalid",
        "pivot-refresh" | "pivot-refresh-all" => "refresh",
        "pivot-details" => "details",
        "pivot-field-list" => "field-list",
        "chart-select-data" | "chart-data" => "select-data",
        "chart-switch" => "switch-rc",
        "chart-filter" => "chart-filter",
        "chart-title-edit" => "add-element",
        "tab-rename" | "tab-duplicate" | "sheet-list" => "sheet",
        "palette-tab" => "colours",
        "print" | "print-dialog" => "print",
        "print-area-set" | "print-area-clear" | "print-area-add" => "print-area",
        "edit-links" | "link-find" | "link" | "link-open" => "links",
        "link-remove" => "break-link",
        "freeze" | "freeze-panes" | "freeze-top-row" | "freeze-first-col" | "unfreeze" => "freeze",
        "find" | "replace" | "goto" | "goto-special" => "find",
        "import" => "import",
        "spelling" => "spelling",
        "bloat" => "unused",
        "merge-center" | "merge-across" | "merge-cells" | "unmerge" => "merge",
        "calculate" | "calculate-sheet" | "calculate-full" => "calc",
        "insert-fn" => "func",
        _ => "",
    }
}

pub(crate) fn mi(label: &str, cmd: &str) -> MenuEntryVM {
    MenuEntryVM { label: label.into(), cmd: cmd.into(), separator: false, checked: false, shortcut: "".into(), icon: menu_icon(cmd).into(), ..Default::default() }
}
/// An entry with a list of its own beside it.
pub(crate) fn fly(label: &str, list: &str) -> MenuEntryVM {
    MenuEntryVM { submenu: list.into(), ..mi(label, "") }
}
pub(crate) fn mk(label: &str, cmd: &str, sc: &str) -> MenuEntryVM {
    MenuEntryVM { label: label.into(), cmd: cmd.into(), separator: false, checked: false, shortcut: sc.into(), icon: menu_icon(cmd).into(), ..Default::default() }
}
/// A menu entry shown greyed out (and not clickable) when `disabled`.
pub(crate) fn off(mut e: MenuEntryVM, disabled: bool) -> MenuEntryVM {
    e.disabled = disabled;
    e
}
/// The lines of buttons (see menu_tools) at the top of a cell's context menu.
fn format_row() -> MenuEntryVM {
    MenuEntryVM { cmd: "@format-row".into(), ..Default::default() }
}
pub(crate) fn sep() -> MenuEntryVM {
    MenuEntryVM { label: "".into(), cmd: "".into(), separator: true, checked: false, shortcut: "".into(), icon: "".into(), ..Default::default() }
}
pub(crate) fn chk(label: &str, cmd: &str, on: bool) -> MenuEntryVM {
    MenuEntryVM { label: label.into(), cmd: cmd.into(), separator: false, checked: on, shortcut: "".into(), icon: menu_icon(cmd).into(), ..Default::default() }
}

const FN_FINANCIAL: &[&str] = &["FV", "IPMT", "IRR", "NPER", "NPV", "PMT", "PPMT", "PV", "RATE", "SLN", "XIRR", "XNPV"];
const FN_LOGICAL: &[&str] = &["AND", "FALSE", "IF", "IFERROR", "IFNA", "IFS", "LAMBDA", "LET", "NOT", "OR", "SWITCH", "TRUE", "XOR"];
const FN_TEXT: &[&str] = &[
    "ARRAYTOTEXT", "CHAR", "CLEAN", "CODE", "CONCAT", "CONCATENATE", "DOLLAR", "EXACT", "FIND", "FIXED", "FUZZYCOMPARE", "FUZZYDISTANCE", "FUZZYSCORE", "LEFT", "LEN", "LOWER", "MID", "NUMBERVALUE", "PROPER", "REPLACE", "REPT",
    "RIGHT", "SEARCH", "SUBSTITUTE", "T", "TEXT", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TRIM", "UPPER", "VALUE",
];
const FN_DATE: &[&str] = &[
    "DATE", "DATEDIF", "DATEVALUE", "DAY", "DAYS", "EDATE", "EOMONTH", "HOUR", "ISOWEEKNUM", "MINUTE", "MONTH", "NETWORKDAYS", "NOW", "SECOND", "TIME", "TIMEVALUE",
    "TODAY", "WEEKDAY", "WEEKNUM", "WORKDAY", "YEAR", "YEARFRAC",
];
const FN_LOOKUP: &[&str] = &["ADDRESS", "CHOOSE", "COLUMN", "COLUMNS", "FILTER", "FUZZYMATCH", "FUZZYSEARCH", "GROUPBY", "HLOOKUP", "HSTACK", "INDEX", "INDIRECT", "LOOKUP", "MATCH", "OFFSET", "ROW", "ROWS", "SORT", "TRANSPOSE", "UNIQUE", "VLOOKUP", "VSTACK", "XLOOKUP", "XMATCH"];
const FN_MATH: &[&str] = &[
    "ABS", "CEILING", "CEILING.MATH", "EVEN", "EXP", "FLOOR", "FLOOR.MATH", "INT", "LN", "LOG", "LOG10", "MOD", "MROUND", "ODD", "PERCENTOF", "PI", "POWER", "PRODUCT", "RAND",
    "RANDBETWEEN", "ROUND", "ROUNDDOWN", "ROUNDUP", "SEQUENCE", "SIGN", "SQRT", "SUBTOTAL", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "SUMSQ", "TRUNC",
];
const FN_MORE: &[&str] = &[
    "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "LARGE", "MAX", "MAXIFS", "MEDIAN", "MIN", "MINIFS",
    "MODE", "MODE.SNGL", "RANK.EQ", "SMALL", "STDEV.P", "STDEV.S", "VAR.P", "VAR.S", "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DSUM", "ISBLANK", "ISERR",
    "ISERROR", "ISEVEN", "ISFORMULA", "ISLOGICAL", "ISNA", "ISNONTEXT", "ISNUMBER", "ISODD", "ISTEXT", "N", "NA", "ERROR.TYPE",
];

impl App {
    pub fn open_menu(&mut self, kind: &str, x: f32, y: f32) {
        if kind == "cell-styles" {
            self.open_cell_styles(x, y);
            return;
        }
        // Insert and Paste needs something copied, here or in another program
        let can_insert_paste = matches!(kind, "context-row" | "context-col")
            && (self.clip.is_some() || self.read_system_clipboard().0.map(|t| !t.trim().is_empty()).unwrap_or(false));
        let sh = self.wb.sheet();
        let st_now = self.wb.style(sh.style_id(sh.cursor.0, sh.cursor.1)).clone();
        let items: Vec<MenuEntryVM> = match kind {
            "paste" => vec![
                mk("Paste", "paste", "Ctrl+V"),
                mi("Paste Formulas", "paste-formulas"),
                mk("Paste Values", "paste-values", "Ctrl+Shift+V"),
                mi("Paste Formatting", "paste-formats"),
                mi("Values and Source Formatting", "paste-values-formats"),
                mi("Transpose", "paste-transpose"),
                mi("Paste as Negative", "paste-negative"),
                mi("Column Widths", "paste-widths"),
                sep(),
                mk("Paste Special…", "paste-special", "Ctrl+Alt+V"),
            ],
            "font-name" => FONTS.iter().map(|f| chk(f, &format!("font:{}", f), st_now.font_name == *f)).collect(),
            "font-size" => SIZES.iter().map(|s| chk(s, &format!("size:{}", s), super::fmt_pt(st_now.font_size) == *s)).collect(),
            "underline" => vec![mi("Underline", "underline"), mi("Double Underline", "underline-double")],
            "borders" => vec![
                mi("Bottom Border", "border-bottom"),
                mi("Top Border", "border-top"),
                mi("Left Border", "border-left"),
                mi("Right Border", "border-right"),
                sep(),
                mi("No Border", "border-none"),
                mi("All Borders", "border-all"),
                mi("Outside Borders", "border-outside"),
                mi("Thick Box Border", "border-thick-box"),
                sep(),
                mi("Bottom Double Border", "border-bottom_double"),
                mi("Thick Bottom Border", "border-thick-bottom"),
                mi("Top and Bottom Border", "border-top_bottom"),
                mi("Top and Double Bottom Border", "border-top_double_bottom"),
                sep(),
                mi("More Borders…", "format-cells:border"),
            ],
            "valign-all" => vec![mi("Top Align All Cells", "valign-all-top"), mi("Middle Align All Cells", "valign-all-middle"), mi("Bottom Align All Cells", "valign-all-bottom")],
            "merge" => vec![mi("Merge & Centre", "merge-center"), mi("Merge Across", "merge-across"), mi("Merge Cells", "merge-cells"), mi("Unmerge Cells", "unmerge")],
            "numfmt" => vec![
                mi("General", "fmt-general"),
                mi("Number", "fmt:0.00"),
                mi("Currency", "fmt:£#,##0.00"),
                mi("Accounting", "fmt-accounting"),
                mi("Short Date", "fmt:dd/mm/yyyy"),
                mi("Long Date", "fmt:dddd, d mmmm yyyy"),
                mi("Time", "fmt:hh:mm:ss"),
                mi("Percentage", "fmt:0.00%"),
                mi("Fraction", "fmt:# ?/?"),
                mi("Scientific", "fmt:0.00E+00"),
                mi("Text", "fmt:@"),
                sep(),
                mi("More Number Formats…", "format-cells:number"),
            ],
            "number-style" => {
                let f = st_now.num_fmt.as_str();
                let glyph = |mut m: MenuEntryVM, g: &str| {
                    m.icon = g.into();
                    m
                };
                vec![
                    glyph(chk("Accounting (£)", "fmt-accounting", f == ACCOUNTING_GBP), "glyph-pound"),
                    glyph(chk("Percent Style", "fmt-percent", f == "0%"), "glyph-percent"),
                    glyph(chk("Comma Style", "fmt-comma", f == COMMA_STYLE), "glyph-comma"),
                    sep(),
                    mi("Accounting ($)", "fmt:_-$* #,##0.00_-;-$* #,##0.00_-;_-$* \"-\"??_-;_-@_-"),
                    mi("Accounting (€)", "fmt:_-€* #,##0.00_-;-€* #,##0.00_-;_-€* \"-\"??_-;_-@_-"),
                    mi("Accounting (¥)", "fmt:_-¥* #,##0_-;-¥* #,##0_-;_-¥* \"-\"_-;_-@_-"),
                    sep(),
                    chk("General", "fmt-general", f == "General"),
                    mi("More Number Formats…", "format-cells:number"),
                ]
            }
            "currency" => vec![
                mi("£ English (United Kingdom)", "fmt-accounting"),
                mi("$ English (United States)", "fmt:_-$* #,##0.00_-;-$* #,##0.00_-;_-$* \"-\"??_-;_-@_-"),
                mi("€ Euro", "fmt:_-€* #,##0.00_-;-€* #,##0.00_-;_-€* \"-\"??_-;_-@_-"),
                mi("¥ Japanese", "fmt:_-¥* #,##0_-;-¥* #,##0_-;_-¥* \"-\"_-;_-@_-"),
                sep(),
                mi("More Accounting Formats…", "format-cells:number"),
            ],
            "cell-style" => vec![mi("Apply", "cs-apply"), mi("Modify…", "cs-modify"), mi("Duplicate…", "cs-duplicate"), mi("Delete", "cs-delete")],
            "cond" => vec![
                fly("Highlight Cells Rules", "cf-highlight"),
                fly("Top/Bottom Rules", "cf-top"),
                sep(),
                fly("Data Bars", "cf-bars"),
                fly("Colour Scales", "cf-scales"),
                fly("Icon Sets", "cf-icons"),
                sep(),
                mi("New Rule…", "cf-new"),
                fly("Clear Rules", "cf-clear"),
                mi("Manage Rules…", "cf-manage"),
            ],
            "insert" => vec![mi("Insert Cells…", "insert-cells-dialog"), mi("Insert Sheet Rows", "insert-rows"), mi("Insert Sheet Columns", "insert-cols"), sep(), mk("Insert Sheet", "new-sheet", "Shift+F11")],
            "delete" => vec![mi("Delete Cells…", "delete-cells-dialog"), mi("Delete Sheet Rows", "delete-rows"), mi("Delete Sheet Columns", "delete-cols"), sep(), mi("Delete Sheet", "delete-sheet")],
            "format" => vec![
                mi("Row Height…", "row-height"),
                mi("AutoFit Row Height", "autofit-rows"),
                mi("Column Width…", "col-width"),
                mi("AutoFit Column Width", "autofit-cols"),
                mi("Default Width…", "default-width"),
                sep(),
                mk("Hide Rows", "hide-rows", "Ctrl+9"),
                mk("Hide Columns", "hide-cols", "Ctrl+0"),
                mk("Unhide Rows", "unhide-rows", "Ctrl+Shift+9"),
                mi("Unhide Columns", "unhide-cols"),
                sep(),
                mi("Rename Sheet", "rename-sheet"),
                mi("Move or Copy Sheet…", "sheet-move"),
                mi("Export Sheet to New File…", "sheet-export"),
                mi("Tab Colour…", "palette-tab"),
                mi("Hide Sheet", "hide-sheet"),
                mi("Unhide Sheet…", "unhide-sheet"),
                sep(),
                mk("Format Cells…", "format-cells", "Ctrl+1"),
            ],
            "autosum" => vec![mk("Sum", "autosum", "Alt+="), mi("Average", "autosum:AVERAGE"), mi("Count Numbers", "autosum:COUNT"), mi("Max", "autosum:MAX"), mi("Min", "autosum:MIN"), sep(), mi("More Functions…", "insert-function")],
            "fill" => vec![mk("Down", "fill-down", "Ctrl+D"), mk("Right", "fill-right", "Ctrl+R"), mi("Up", "fill-up"), mi("Left", "fill-left"), sep(), mk("Flash Fill", "flash-fill", "Ctrl+E")],
            "clear" => vec![mi("Clear All", "clear-all"), mi("Clear Formats", "clear-formats"), mk("Clear Contents", "clear-contents", "Delete")],
            "sortfilter" => vec![
                mi("Sort A to Z", "sort-az"),
                mi("Sort Z to A", "sort-za"),
                mi("Custom Sort…", "sort-dialog"),
                sep(),
                MenuEntryVM { label: "Filter".into(), cmd: "filter".into(), separator: false, checked: sh.filter_at(sh.cursor.0, sh.cursor.1).is_some() || sh.autofilter.is_some(), shortcut: "Ctrl+Shift+L".into(), icon: "filter".into(), ..Default::default() },
                mi("Clear", "filter-clear"),
                mi("Reapply", "filter-reapply"),
            ],
            "find" => vec![mk("Find…", "find", "Ctrl+F"), mk("Replace…", "replace", "Ctrl+H"), mk("Go To…", "goto", "Ctrl+G")],
            "import" => self.import_menu(),
            k if k.starts_with("import-col:") => self.import_col_menu(k[11..].parse().unwrap_or(0)),
            "focus-cell" => self.focus_menu(),
            "group" => vec![mk("Group…", "group", "Alt+Shift+→")],
            "ungroup" => vec![mk("Ungroup…", "ungroup", "Alt+Shift+←"), mi("Clear Outline", "clear-outline")],
            "freeze" => vec![
                if sh.freeze_rows > 0 || sh.freeze_cols > 0 { mi("Unfreeze Panes", "unfreeze") } else { mi("Freeze Panes", "freeze-panes") },
                mi("Freeze Top Row", "freeze-top-row"),
                mi("Freeze First Column", "freeze-first-col"),
            ],
            "context-cell" | "context-col" | "context-row" => {
                let mut v = vec![format_row(), sep(), mk("Cut", "cut", "Ctrl+X"), mk("Copy", "copy", "Ctrl+C"), MenuEntryVM { label: "Paste Options:".into(), cmd: "@paste-row".into(), ..Default::default() }, mk("Paste Special…", "paste-special", "Ctrl+Alt+V"), sep(), mi("Convert to Text", "convert-text"), sep()];
                match kind {
                    "context-col" => {
                        v.extend([mi("Insert", "insert-cols"), off(mi("Insert and Paste", "insert-paste-cols"), !can_insert_paste), mi("Delete", "delete-cols"), mi("Clear Contents", "clear-contents"), sep(), mi("Format Cells…", "format-cells"), mi("Column Width…", "col-width"), mi("Hide", "hide-cols"), mi("Unhide", "unhide-cols"), sep(), mi("Group", "group")]);
                    }
                    "context-row" => {
                        v.extend([mi("Insert", "insert-rows"), off(mi("Insert and Paste", "insert-paste-rows"), !can_insert_paste), mi("Delete", "delete-rows"), mi("Clear Contents", "clear-contents"), sep(), mi("Format Cells…", "format-cells"), mi("Row Height…", "row-height"), mi("Hide", "hide-rows"), mi("Unhide", "unhide-rows"), sep(), mi("Group", "group")]);
                    }
                    _ => {
                        v.extend([
                            mi("Insert…", "insert-cells-dialog"),
                            mi("Delete…", "delete-cells-dialog"),
                            mi("Clear Contents", "clear-contents"),
                            sep(),
                            mi("Filter by Selected Cell's Value", "filter-by-value"),
                            mi("Sort A to Z", "sort-az"),
                            mi("Sort Z to A", "sort-za"),
                            sep(),
                            mk("Format Cells…", "format-cells", "Ctrl+1"),
                            sep(),
                        ]);
                        let has_note = self.wb.sheet().comments.contains_key(&self.cursor());
                        if has_note {
                            v.extend([mk("Edit Note", "note-edit", "Shift+F2"), mi("Delete Note", "note-delete"), mi(if self.wb.sheet().comments.get(&self.cursor()).map(|c| c.visible).unwrap_or(false) { "Hide Note" } else { "Show Note" }, "note-toggle")]);
                        } else {
                            v.push(mk("New Note", "note-new", "Shift+F2"));
                        }
                        v.push(chk("Show All Notes", "notes-show-all", self.show_all_notes));
                        v.push(mi("Track Calculation…", "track"));
                        v.push(sep());
                        let (r, c) = self.cursor();
                        if self.wb.sheet().link_at(r, c).is_some() {
                            v.extend([mk("Edit Link…", "link", "Ctrl+K"), mi("Open Link", "link-open"), mi("Remove Link", "link-remove")]);
                        } else {
                            if tabula::weblinks::follow(&self.wb, self.wb.active, r, c).is_some() {
                                v.push(mi("Open Link", "link-open"));
                            }
                            v.push(mk("Link…", "link", "Ctrl+K"));
                        }
                    }
                }
                if self.pbp_on() {
                    v.extend([sep(), mi("Insert Page Break", "break-insert"), mi("Remove Page Break", "break-remove"), mi("Reset All Page Breaks", "breaks-reset"), sep(), mi("Set Print Area", "print-area-set"), mi("Reset Print Area", "print-area-clear")]);
                }
                v
            }
            "tab" => {
                let any_hidden = self.wb.sheets.iter().any(|s| s.hidden);
                let many = self.tabs_selected().len() > 1;
                let mut v = vec![
                    mi("Insert Sheet", "new-sheet"),
                    mi(if many { "Delete Sheets" } else { "Delete" }, "tab-delete"),
                    off(mi("Rename", "tab-rename"), many),
                    mi("Duplicate", "tab-duplicate"),
                    mi("Move or Copy…", "sheet-move"),
                    mi("Export to New File…", "sheet-export"),
                    mi("Move Left", "tab-move-left"),
                    mi("Move Right", "tab-move-right"),
                    mi("Tab Colour…", "palette-tab"),
                    sep(),
                    off(mi(if sh.protected() { "Unprotect Sheet…" } else { "Protect Sheet…" }, "protect-sheet"), many),
                    sep(),
                    mi(if many { "Hide Sheets" } else { "Hide" }, "tab-hide"),
                ];
                if any_hidden {
                    v.push(mi("Unhide…", "unhide-sheet"));
                }
                v.push(sep());
                if self.visible_sheets().len() > 1 {
                    v.push(mi("Select All Sheets", "tabs-all"));
                }
                if many {
                    v.push(mi("Ungroup Sheets", "tabs-one"));
                }
                v.push(mi("Go To Sheet…", "sheet-list"));
                v
            }
            "names" | "goto-names" => {
                let to = if kind == "names" { "use-name" } else { "goto-name" };
                let cells = |n: &String| kind == "names" || tabula::names::area(&self.wb, self.wb.active, n).is_some();
                let mut v: Vec<MenuEntryVM> = self.usable_names().iter().filter(|n| cells(n)).map(|n| mi(n, &format!("{}:{}", to, n))).collect();
                if v.is_empty() {
                    v.push(mi("Define Name…", "name-define"));
                } else {
                    v.extend([sep(), mk("Name Manager…", "name-manager", "Ctrl+F3")]);
                }
                v
            }
            k if k.starts_with("fn:") => {
                let list: &[&str] = match &k[3..] {
                    "financial" => FN_FINANCIAL,
                    "logical" => FN_LOGICAL,
                    "text" => FN_TEXT,
                    "date" => FN_DATE,
                    "lookup" => FN_LOOKUP,
                    "math" => FN_MATH,
                    _ => FN_MORE,
                };
                list.iter().map(|f| mi(f, &format!("insert-fn:{}", f))).collect()
            }
            k if k.starts_with("slicer") => self.slicer_menu(k),
            k => self.object_menu(k),
        };
        let mut items = if kind == "context-cell" && self.active_pivot().is_some() {
            // (most of a cell's own menu can't be done to a report's cells)
            let mut v = vec![format_row(), sep()];
            v.extend(self.object_menu("pivot-context"));
            v.extend(items.into_iter().filter(|m| m.separator || matches!(m.cmd.as_str(), "copy" | "format-cells" | "link-open") || m.cmd.starts_with("note")));
            v.dedup_by(|a, b| a.separator && b.separator);
            if v.last().is_some_and(|m| m.separator) {
                v.pop();
            }
            v
        } else {
            items
        };
        // its own lines of buttons, or none and the line under them
        if items.first().is_some_and(|m| m.cmd == "@format-row") && !self.push_menu_tools() {
            items.drain(..2);
        }
        if items.is_empty() {
            return;
        }
        let ui = self.ui();
        let st = ui.global::<State>();
        // a list from the context menu's formatting buttons opens in front of it
        if st.get_menu_open() && !kind.starts_with("context-") && slint::Model::row_data(&st.get_menu_items(), 0).is_some_and(|m| m.cmd == "@format-row") {
            st.set_sub_items(ModelRc::new(VecModel::from(items)));
            st.set_sub_x(x);
            st.set_sub_y(y);
            st.set_sub_open(true);
            return;
        }
        st.set_sub_open(false);
        st.set_fly("".into());
        st.set_menu_items(ModelRc::new(VecModel::from(items)));
        st.set_menu_x(x);
        st.set_menu_y(y);
        st.set_menu_open(true);
    }

    /// The list or gallery beside a menu's entry.
    pub fn open_fly(&mut self, kind: &str, left: f32, right: f32, y: f32) {
        let in_table = self.wb.sheet().table_at(self.wb.sheet().cursor.0, self.wb.sheet().cursor.1).is_some();
        let items = match kind {
            "cf-highlight" => vec![
                mi("Greater Than…", "cfq:>"),
                mi("Less Than…", "cfq:<"),
                mi("Between…", "cfq:between"),
                mi("Equal To…", "cfq:="),
                mi("Text that Contains…", "cfq:text"),
                mi("A Date Occurring…", "cfq:date"),
                mi("Duplicate Values…", "cfq:dup"),
                sep(),
                mi("More Rules…", "cf-contain-more"),
            ],
            "cf-top" => vec![
                mi("Top 10 Items…", "cfq:top"),
                mi("Top 10%…", "cfq:top%"),
                mi("Bottom 10 Items…", "cfq:bottom"),
                mi("Bottom 10%…", "cfq:bottom%"),
                mi("Above Average…", "cfq:above"),
                mi("Below Average…", "cfq:below"),
                sep(),
                mi("More Rules…", "cf-top-more"),
            ],
            "cf-bars" => vec![mi("More Rules…", "cf-bar-more")],
            "cf-scales" => vec![mi("More Rules…", "cf-scale-more")],
            "cf-icons" => vec![mi("More Rules…", "cf-icon-more")],
            "cf-clear" => vec![
                mi("Clear Rules from Selected Cells", "cf-clear-sel"),
                mi("Clear Rules from Entire Sheet", "cf-clear-sheet"),
                off(mi("Clear Rules from This Table", "cf-clear-table"), !in_table),
            ],
            _ => vec![],
        };
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_fly_items(ModelRc::new(VecModel::from(items)));
        st.set_fly_gallery(ModelRc::new(VecModel::from(self.cond_gallery(kind).unwrap_or_default())));
        st.set_fly_x(right);
        st.set_fly_left(left);
        st.set_fly_y(y);
        st.set_fly(kind.into());
    }

    pub fn open_palette(&mut self, target: &str, x: f32, y: f32) {
        let __ui = self.ui();
        let st = __ui.global::<State>();
        st.set_palette_target(target.into());
        self.refresh_palette();
        st.set_palette_auto_text(
            match target {
                "fill" => "No Fill",
                "tab" => "No Colour",
                t if t.starts_with("ce-") || t.starts_with("cb-") => "",
                _ => "Automatic",
            }
            .into(),
        );
        st.set_palette_x(x);
        st.set_palette_y(y);
        st.set_palette_open(true);
    }

    pub fn pick_color(&mut self, target: &str, c: slint::Color) {
        let rgbv = from_color(c);
        let none = target.ends_with(":none");
        let target = target.trim_end_matches(":none");
        // (after the change, so that undoing it leaves the recent colours be)
        let recent = (!none).then_some(rgbv & 0xFFFFFF);
        if let Some(key) = target.strip_prefix("chart:") {
            let v = if none { "auto".to_string() } else { format!("#{:06X}", rgbv & 0xFFFFFF) };
            self.fmt_set(key, &v);
            if let Some(c) = recent {
                self.note_colour(c);
            }
            return;
        }
        match target {
            "fill" => {
                self.last_fill = if none { None } else { Some(rgbv) };
                self.command("fill-last");
            }
            "font" => {
                self.last_font_color = if none { 0 } else { rgbv };
                if none {
                    self.style_cmd(|s| s.font_color = None);
                } else {
                    self.command("font-color-last");
                }
            }
            "tab" => {
                self.checkpoint();
                for i in self.tabs_selected() {
                    self.wb.sheets[i].tab_color = if none { None } else { Some(rgbv) };
                }
            }
            "ce-c1" => self.ui().global::<Dlg>().set_ce_c1(c),
            "ce-c2" => self.ui().global::<Dlg>().set_ce_c2(c),
            "ce-c3" => self.ui().global::<Dlg>().set_ce_c3(c),
            "cb-color" => self.ui().global::<Dlg>().set_cb_color(c),
            "cb-border-color" => self.ui().global::<Dlg>().set_cb_border_color(c),
            "cb-neg-color" => self.ui().global::<Dlg>().set_cb_neg_color(c),
            "cb-neg-border-color" => self.ui().global::<Dlg>().set_cb_neg_border_color(c),
            "cb-axis-color" => self.ui().global::<Dlg>().set_cb_axis_color(c),
            _ => {}
        }
        if let Some(c) = recent {
            self.note_colour(c);
        }
        self.refresh();
    }

    pub fn style_cmd(&mut self, f: impl Fn(&mut Style)) {
        self.checkpoint();
        self.style_cmd_quiet(f);
    }

    /// The same, as part of a change that can already be undone.
    pub fn style_cmd_quiet(&mut self, f: impl Fn(&mut Style)) {
        let si = self.wb.active;
        let fit = self.rows_to_fit();
        for sel in self.sel_areas() {
            ops::modify_style(&mut self.wb, si, sel, &f);
        }
        self.fit_rows(fit);
        self.wb.dirty = true;
    }

    fn set_numfmt(&mut self, fmt: &str) {
        let f = fmt.to_string();
        self.style_cmd(move |s| s.num_fmt = f.clone());
    }

    fn toggle_style(&mut self, get: impl Fn(&Style) -> bool, set: impl Fn(&mut Style, bool)) {
        let sh = self.wb.sheet();
        let on = get(self.wb.style(sh.style_id(sh.cursor.0, sh.cursor.1)));
        self.style_cmd(move |s| set(s, !on));
    }

    fn change_decimals(&mut self, delta: i32) {
        let sh = self.wb.sheet();
        let (r, c) = sh.cursor;
        let cur = self.wb.style(sh.style_id(r, c)).num_fmt.clone();
        let new = if cur.eq_ignore_ascii_case("general") {
            let v = sh.value(r, c);
            let d = match v {
                tabula::value::Value::Number(n) => {
                    let s = tabula::numfmt::general_display(n);
                    s.split_once('.').map(|(_, d)| d.len()).unwrap_or(0) as i32
                }
                _ => 0,
            };
            let nd = (d + delta).max(0) as usize;
            if nd == 0 { "0".to_string() } else { format!("0.{}", "0".repeat(nd)) }
        } else {
            adjust_decimals(&cur, delta)
        };
        self.set_numfmt(&new);
    }

    fn merge(&mut self, mode: &str) {
        self.checkpoint();
        let sel = self.sel();
        let si = self.wb.active;
        let sh = &mut self.wb.sheets[si];
        let had = sh.merges.iter().any(|m| m.intersect(&sel).is_some());
        sh.merges.retain(|m| m.intersect(&sel).is_none());
        if mode == "unmerge" || (mode == "merge-center" && had) {
            return;
        }
        if sel.rows() * sel.cols() <= 1 || sel.is_full_cols() || sel.is_full_rows() {
            return;
        }
        let ranges: Vec<Range> = if mode == "merge-across" { (sel.r1..=sel.r2).map(|r| Range::new(r, sel.c1, r, sel.c2)).collect() } else { vec![sel] };
        let mut lost = false;
        for m in &ranges {
            for r in m.r1..=m.r2 {
                for c in m.c1..=m.c2 {
                    if (r, c) != (m.r1, m.c1) && !sh.is_blank_at(r, c) {
                        lost = true;
                    }
                }
            }
        }
        for m in ranges {
            if m.cols() * m.rows() > 1 {
                for r in m.r1..=m.r2 {
                    for c in m.c1..=m.c2 {
                        if (r, c) != (m.r1, m.c1) {
                            if let Some(cell) = sh.cells.get_mut(&(r, c)) {
                                cell.value = tabula::value::Value::Empty;
                                cell.formula = None;
                                cell.ast = None;
                            }
                        }
                    }
                }
                sh.merges.push(m);
            }
        }
        if mode == "merge-center" {
            ops::modify_style(&mut self.wb, si, Range::cell(sel.r1, sel.c1), |s| s.h_align = HAlign::Center);
        }
        if lost {
            self.status = "Merging cells only keeps the upper-left value".into();
        }
        self.after_change();
    }

    fn border_cmd(&mut self, which: &str) {
        self.checkpoint();
        let sel = self.sel();
        let si = self.wb.active;
        let (kind, style) = match which {
            "thick-box" => ("outside", BorderStyle::Thick),
            "thick-bottom" => ("bottom", BorderStyle::Thick),
            other => (other, BorderStyle::Thin),
        };
        let _ = sel;
        for a in self.sel_areas() {
            ops::set_borders(&mut self.wb, si, a, kind, style, 0);
        }
        self.last_border = which.to_string();
        self.last_action = Some(format!("border-{}", which));
        self.wb.dirty = true;
    }

    fn insert_delete_rows_cols(&mut self, rows: bool, insert: bool) {
        let sel = self.sel();
        if !self.may_insert_delete(rows, insert, sel) {
            return;
        }
        self.checkpoint();
        let si = self.wb.active;
        if rows {
            let n = sel.rows() as i64;
            tabula::ops::insert_delete(&mut self.wb, si, Axis::Rows, sel.r1, if insert { n } else { -n });
        } else {
            let n = sel.cols() as i64;
            tabula::ops::insert_delete(&mut self.wb, si, Axis::Cols, sel.c1, if insert { n } else { -n });
        }
        // (what protection allows here was settled first)
        self.guard_due = false;
        self.after_change();
    }

    /// Insert and Paste (right-click a row or column heading): makes room for what was copied,
    /// as many rows (or columns) as it has, at the clicked row (or column), and pastes it there.
    fn insert_and_paste(&mut self, rows: bool) {
        if self.wb.sheet().protected() {
            self.refuse();
            return;
        }
        let si = self.wb.active;
        let sel = self.sel();
        let at = if rows { sel.r1 } else { sel.c1 };
        let axis = if rows { Axis::Rows } else { Axis::Cols };
        let (sys_text, sys_html) = self.read_system_clipboard();
        let use_internal = match (&self.clip, &sys_text) {
            (Some(c), Some(t)) => normalise(&c.text) == normalise(t),
            (Some(_), None) => true,
            _ => false,
        };
        let out;
        if use_internal {
            let mut clip = self.clip.clone().unwrap();
            let n = if rows { clip.range.rows() } else { clip.range.cols() };
            self.checkpoint();
            tabula::ops::insert_delete(&mut self.wb, si, axis, at, n as i64);
            // the copied cells moved too if they were below (or right of) the new ones
            if clip.src_sheet == si {
                if rows && clip.range.r1 >= at {
                    clip.moved_by(n, 0);
                } else if !rows && clip.range.c1 >= at {
                    clip.moved_by(0, n);
                }
            }
            let dest = if rows { Range::cell(at, clip.range.c1) } else { Range::cell(clip.range.r1, at) };
            out = ops::paste(&mut self.wb, &clip, si, dest, PasteOpts::default());
            if clip.cut {
                self.clip = None;
                self.marquee = false;
            } else {
                self.clip = Some(clip);
            }
        } else {
            // from another program: as many rows (or columns) as the text or table has
            let grid = match sys_html.as_deref().and_then(tabula::htmlclip::parse_html_table) {
                Some(g) => g,
                None => match sys_text.as_deref().filter(|t| !t.trim().is_empty()) {
                    Some(t) => tabula::htmlclip::parse_tsv(t).into_iter().map(|r| r.into_iter().map(|t| tabula::htmlclip::PastedCell { text: t, ..Default::default() }).collect()).collect(),
                    None => {
                        self.status = "Copy some cells first, then Insert and Paste them".into();
                        return;
                    }
                },
            };
            let n = if rows { grid.len() } else { grid.iter().map(|r| r.len()).max().unwrap_or(1) } as u32;
            self.checkpoint();
            tabula::ops::insert_delete(&mut self.wb, si, axis, at, n.max(1) as i64);
            out = if rows { ops::paste_grid(&mut self.wb, si, at, 0, &grid) } else { ops::paste_grid(&mut self.wb, si, 0, at, &grid) };
        }
        // the new rows (or columns) are selected
        if rows {
            self.set_selection((out.r1, 0), (out.r2, MAX_COLS - 1), (out.r1, out.c1));
        } else {
            self.set_selection((0, out.c1), (MAX_ROWS - 1, out.c2), (out.r1, out.c1));
        }
        self.after_change();
    }

    /// Shift cells (Insert/Delete dialog options 0 and 1).
    pub fn shift_cells(&mut self, insert: bool, down: bool) {
        self.checkpoint();
        let si = self.wb.active;
        let sel = self.sel();
        let (ur, uc) = self.wb.sheet().used_extent();
        if down {
            let n = sel.rows();
            let band_end = ur.max(sel.r2 + 1);
            if insert {
                let src = Range::new(sel.r1, sel.c1, band_end, sel.c2);
                let clip = ops::copy(&self.wb, si, src, true);
                ops::paste(&mut self.wb, &clip, si, Range::cell((sel.r1 + n).min(MAX_ROWS - 1), sel.c1), PasteOpts::default());
                // the new cells get the rules of those above (or, at the top, those moved down)
                let like = if sel.r1 > 0 { sel.r1 - 1 } else { (sel.r1 + n).min(MAX_ROWS - 1) };
                tabula::carry::spread(&mut self.wb, si, Range::new(like, sel.c1, like, sel.c2), sel);
            } else {
                ops::clear_contents(&mut self.wb, si, sel);
                ops::clear_formats(&mut self.wb, si, sel);
                tabula::carry::clear(&mut self.wb.sheets[si], sel);
                if sel.r2 + 1 < band_end {
                    let src = Range::new(sel.r2 + 1, sel.c1, band_end, sel.c2);
                    let clip = ops::copy(&self.wb, si, src, true);
                    ops::paste(&mut self.wb, &clip, si, Range::cell(sel.r1, sel.c1), PasteOpts::default());
                }
            }
        } else {
            let n = sel.cols();
            let band_end = uc.max(sel.c2 + 1);
            if insert {
                let src = Range::new(sel.r1, sel.c1, sel.r2, band_end);
                let clip = ops::copy(&self.wb, si, src, true);
                ops::paste(&mut self.wb, &clip, si, Range::cell(sel.r1, (sel.c1 + n).min(MAX_COLS - 1)), PasteOpts::default());
                let like = if sel.c1 > 0 { sel.c1 - 1 } else { (sel.c1 + n).min(MAX_COLS - 1) };
                tabula::carry::spread(&mut self.wb, si, Range::new(sel.r1, like, sel.r2, like), sel);
            } else {
                ops::clear_contents(&mut self.wb, si, sel);
                ops::clear_formats(&mut self.wb, si, sel);
                tabula::carry::clear(&mut self.wb.sheets[si], sel);
                if sel.c2 + 1 < band_end {
                    let src = Range::new(sel.r1, sel.c2 + 1, sel.r2, band_end);
                    let clip = ops::copy(&self.wb, si, src, true);
                    ops::paste(&mut self.wb, &clip, si, Range::cell(sel.r1, sel.c1), PasteOpts::default());
                }
            }
        }
        self.after_change();
    }

    pub fn do_paste(&mut self, opts: PasteOpts) {
        if self.clip.is_none() && self.chart_clip.is_some() && self.paste_chart() {
            return;
        }
        let si = self.wb.active;
        let sel = self.sel();
        // external clipboard text takes precedence if it differs from our copy
        let (sys_text, sys_html) = self.read_system_clipboard();
        let use_internal = match (&self.clip, &sys_text) {
            (Some(c), Some(t)) => normalise(&c.text) == normalise(t),
            (Some(_), None) => true,
            _ => false,
        };
        if use_internal {
            let clip = self.clip.clone().unwrap();
            self.checkpoint();
            let out = ops::paste(&mut self.wb, &clip, si, sel, opts);
            if clip.cut && opts.what == PasteWhat::All {
                self.clip = None;
                self.marquee = false;
            }
            self.set_selection((out.r1, out.c1), (out.r2, out.c2), (out.r1, out.c1));
            if !matches!(opts.what, PasteWhat::Formats | PasteWhat::ColumnWidths | PasteWhat::Validation) {
                tabula::tables::after_entry(&mut self.wb, si, out);
            }
            self.after_change();
        } else {
            // from another program: a table (Word, LibreOffice, a web page) keeps its rows and
            // columns; otherwise plain text, split at tabs and line breaks
            let table = sys_html.as_deref().and_then(tabula::htmlclip::parse_html_table);
            if table.is_none() && sys_text.as_deref().map(|t| t.is_empty()).unwrap_or(true) {
                self.status = "There's nothing on the clipboard to paste".into();
                return;
            }
            self.checkpoint();
            let (r, c) = (sel.r1, sel.c1);
            let out = match &table {
                Some(grid) => ops::paste_grid(&mut self.wb, si, r, c, grid),
                None => ops::paste_text(&mut self.wb, si, r, c, sys_text.as_deref().unwrap_or("")),
            };
            self.set_selection((out.r1, out.c1), (out.r2, out.c2), (out.r1, out.c1));
            // rows with a cell of several lines grow to show them, as Excel's do
            let multi: Vec<u32> = match &table {
                Some(grid) => grid.iter().enumerate().filter(|(_, r)| r.iter().any(|c| c.text.contains('\n'))).map(|(i, _)| out.r1 + i as u32).collect(),
                None => tabula::htmlclip::parse_tsv(sys_text.as_deref().unwrap_or("")).iter().enumerate().filter(|(_, r)| r.iter().any(|c| c.contains('\n'))).map(|(i, _)| out.r1 + i as u32).collect(),
            };
            for r in multi {
                self.autofit_row(r);
            }
            tabula::tables::after_entry(&mut self.wb, si, out);
            self.after_change();
            self.widen_for_numbers(out.r1, out.r2, out.c1, out.c2);
        }
    }

    /// What another program has put on the clipboard: (text, HTML). Uses the desktop's
    /// clipboard directly (Wayland or X11), then wl-paste or xclip if that fails.
    pub fn read_system_clipboard(&mut self) -> (Option<String>, Option<String>) {
        if self.sys_clip.is_none() {
            self.sys_clip = arboard::Clipboard::new().ok();
        }
        let mut text = self.sys_clip.as_mut().and_then(|c| c.get_text().ok());
        let mut html = self.sys_clip.as_mut().and_then(|c| c.get().html().ok());
        if text.is_none() && html.is_none() {
            let run = |cmd: &str, args: &[&str]| -> Option<String> {
                let out = std::process::Command::new(cmd).args(args).stderr(std::process::Stdio::null()).output().ok()?;
                (out.status.success() && !out.stdout.is_empty()).then(|| String::from_utf8_lossy(&out.stdout).to_string())
            };
            if std::env::var_os("WAYLAND_DISPLAY").is_some() {
                text = run("wl-paste", &["--no-newline", "--type", "text/plain;charset=utf-8"]).or_else(|| run("wl-paste", &["--no-newline"]));
                html = run("wl-paste", &["--no-newline", "--type", "text/html"]);
            }
            if text.is_none() {
                text = run("xclip", &["-selection", "clipboard", "-o"]);
                html = html.or_else(|| run("xclip", &["-selection", "clipboard", "-o", "-t", "text/html"]));
            }
        }
        (text, html)
    }

    fn do_copy(&mut self, cut: bool) {
        if self.multi_area() {
            self.message("Tabula", "This action won't work on multiple selections.");
            return;
        }
        let si = self.wb.active;
        let sel = self.sel();
        let clip = ops::copy(&self.wb, si, sel, cut);
        // text for anything, and an HTML table so the cells paste into word processors as a table
        let html = {
            let grid = tabula::htmlclip::parse_tsv(&clip.text);
            let w = clip.range.cols() as usize;
            let rows: Vec<Vec<(String, bool, bool)>> = grid
                .into_iter()
                .enumerate()
                .map(|(i, r)| {
                    r.into_iter()
                        .enumerate()
                        .map(|(j, t)| {
                            let st = clip.cells.get(i * w + j).and_then(|c| c.as_ref()).map(|c| self.wb.style(c.style));
                            (t, st.map(|s| s.bold).unwrap_or(false), st.map(|s| s.italic).unwrap_or(false))
                        })
                        .collect()
                })
                .collect();
            tabula::htmlclip::html_table(&rows)
        };
        if self.sys_clip.is_none() {
            self.sys_clip = arboard::Clipboard::new().ok();
        }
        if let Some(c) = self.sys_clip.as_mut() {
            if c.set().html(html, Some(clip.text.clone())).is_err() {
                let _ = c.set_text(clip.text.clone());
            }
        }
        self.clip = Some(clip);
        self.chart_clip = None;
        self.marquee = true;
    }

    fn sort_quick(&mut self, asc: bool) {
        let si = self.wb.active;
        let sel = self.sel();
        let (region, header) = if let Some(af) = self.wb.sheet().filter_at(sel.r1, sel.c1).cloned() {
            (af.range, true)
        } else {
            let reg = ops::data_region(self.wb.sheet(), sel);
            let hdr = ops::guess_header(&self.wb, si, reg);
            (reg, hdr)
        };
        let col = self.cursor().1;
        self.checkpoint();
        ops::sort_range(&mut self.wb, si, region, &[ops::SortKey { col, ascending: asc }], header);
        self.after_change();
        tabula::ops::apply_filters(&mut self.wb, si);
    }

    fn autosum(&mut self, func: &str) {
        let (r, c) = self.cursor();
        let si = self.wb.active;
        let f = ops::autosum_formula(&self.wb, si, r, c).replacen("SUM", func, 1);
        let sel = self.sel();
        if sel.rows() > 1 && sel.cols() == 1 {
            // Excel puts the total below a selected column of numbers
            let target = sel.r2 + 1;
            self.checkpoint();
            let fs = format!("={}({}:{})", func, tabula::address::CellRef::new(sel.r1, sel.c1).to_a1(), tabula::address::CellRef::new(sel.r2, sel.c1).to_a1());
            self.wb.set_input(si, target, sel.c1, &fs);
            self.after_change();
            return;
        }
        self.begin_edit(EditMode::Enter, Some(f.clone()));
        // caret inside the parentheses if nothing found
        if f.ends_with("()") {
            let __ui = self.ui();
            let st = __ui.global::<State>();
            st.set_edit_caret(f.len() as i32 - 1);
            st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
        }
    }

    fn select_group_targets(&self) -> Option<(bool, u32, u32)> {
        let sel = self.sel();
        if sel.is_full_rows() {
            Some((true, sel.r1, sel.r2))
        } else if sel.is_full_cols() {
            Some((false, sel.c1, sel.c2))
        } else {
            None
        }
    }

    pub fn command(&mut self, cmd: &str) {
        let si = self.wb.active;
        let ui = self.ui();
        let st = ui.global::<State>();
        if !cmd.starts_with("dialog") && cmd != "edit-commit" && cmd != "edit-cancel" && self.edit.is_some() && !cmd.starts_with("insert-fn:") && !cmd.starts_with("use-name:") && cmd != "insert-function" && cmd != "fn-ok" {
            self.commit_edit(0, 0, false);
        }
        self.status.clear();
        if matches!(cmd, "sort-az" | "sort-za" | "sort-dialog" | "sort-ok" | "flt-sort-az" | "flt-sort-za") && !self.may(tabula::protect::Allow::Sort) {
            self.refresh();
            return;
        }
        let repeatable = ["bold", "italic", "underline", "strike", "fill-last", "font-color-last", "wrap", "merge-center", "insert-rows", "insert-cols", "delete-rows", "delete-cols"];
        if repeatable.contains(&cmd) || cmd.starts_with("fmt") || cmd.starts_with("align") || cmd.starts_with("valign") {
            self.last_action = Some(cmd.to_string());
        }
        match cmd {
            "backstage" => st.set_backstage(true),
            "backstage-close" => st.set_backstage(false),
            "toggle-ribbon" => st.set_ribbon_collapsed(!st.get_ribbon_collapsed()),
            "undo" => {
                if self.edit.is_none() {
                    self.undo();
                }
            }
            "redo" => self.redo(),
            "copy" => self.do_copy(false),
            "cut" => self.do_copy(true),
            "paste" => self.do_paste(PasteOpts::default()),
            "paste-values" => self.do_paste(PasteOpts { what: PasteWhat::Values, ..Default::default() }),
            "paste-formulas" => self.do_paste(PasteOpts { what: PasteWhat::Formulas, ..Default::default() }),
            "paste-formats" => self.do_paste(PasteOpts { what: PasteWhat::Formats, ..Default::default() }),
            "paste-transpose" => self.do_paste(PasteOpts { transpose: true, ..Default::default() }),
            "paste-negative" => self.do_paste(PasteOpts { what: PasteWhat::Negative, ..Default::default() }),
            "paste-widths" => self.do_paste(PasteOpts { what: PasteWhat::ColumnWidths, ..Default::default() }),
            "paste-special" => self.open_dialog("paste-special"),
            "paste-values-formats" => self.do_paste(PasteOpts { what: PasteWhat::ValuesAndFormats, ..Default::default() }),
            "flash-fill" => self.flash_fill(),
            "convert-text" => {
                self.checkpoint();
                let sel = self.sel();
                ops::convert_to_text(&mut self.wb, si, sel);
                self.after_change();
                self.status = "Converted the selection to text".into();
            }
            "format-painter" => {
                if self.painter.is_some() {
                    self.painter = None;
                } else {
                    self.painter = Some(ops::copy(&self.wb, si, self.sel(), false));
                    self.status = "Click a cell or drag over cells to apply the format".into();
                }
            }
            "bold" => self.toggle_style(|s| s.bold, |s, v| s.bold = v),
            "italic" => self.toggle_style(|s| s.italic, |s, v| s.italic = v),
            "underline" => self.toggle_style(|s| s.underline != Underline::None, |s, v| s.underline = if v { Underline::Single } else { Underline::None }),
            "underline-double" => self.toggle_style(|s| s.underline == Underline::Double, |s, v| s.underline = if v { Underline::Double } else { Underline::None }),
            "strike" => self.toggle_style(|s| s.strike, |s, v| s.strike = v),
            "font-grow" | "font-shrink" => {
                let grow = cmd == "font-grow";
                self.style_cmd(move |s| {
                    let sizes = [80u16, 90, 100, 105, 110, 120, 140, 160, 180, 200, 220, 240, 260, 280, 360, 480, 720];
                    s.font_size = if grow { *sizes.iter().find(|x| **x > s.font_size).unwrap_or(&(s.font_size + 20)) } else { *sizes.iter().rev().find(|x| **x < s.font_size).unwrap_or(&s.font_size.max(20)) };
                });
            }
            "fill-last" => {
                let f = self.last_fill;
                self.style_cmd(move |s| s.fill = f);
            }
            "font-color-last" => {
                let c = self.last_font_color;
                self.style_cmd(move |s| s.font_color = if c == 0 { None } else { Some(c) });
            }
            "border-last" => {
                let b = self.last_border.clone();
                self.border_cmd(&b);
            }
            "align-left" | "align-center" | "align-right" => {
                let a = match cmd {
                    "align-left" => HAlign::Left,
                    "align-center" => HAlign::Center,
                    _ => HAlign::Right,
                };
                let sh = self.wb.sheet();
                let cur = self.wb.style(sh.style_id(sh.cursor.0, sh.cursor.1)).h_align;
                self.style_cmd(move |s| s.h_align = if cur == a { HAlign::General } else { a });
            }
            "valign-top" => self.style_cmd(|s| s.v_align = VAlign::Top),
            "valign-middle" => self.style_cmd(|s| s.v_align = VAlign::Center),
            "valign-bottom" => self.style_cmd(|s| s.v_align = VAlign::Bottom),
            "valign-all-top" | "valign-all-middle" | "valign-all-bottom" => {
                let (to, name) = match cmd {
                    "valign-all-top" => (VAlign::Top, "top"),
                    "valign-all-middle" => (VAlign::Center, "middle"),
                    _ => (VAlign::Bottom, "bottom"),
                };
                self.checkpoint();
                self.wb.restyle_all(|s| s.v_align = to);
                self.wb.dirty = true;
                self.status = format!("Every cell on {} aligned to the {}", if self.wb.sheets.len() == 1 { "the sheet".to_string() } else { format!("all {} sheets", self.wb.sheets.len()) }, name);
            }
            "wrap" => self.toggle_style(|s| s.wrap, |s, v| s.wrap = v),
            "indent-inc" => self.style_cmd(|s| {
                s.indent = (s.indent + 1).min(15);
                if s.h_align == HAlign::General || s.h_align == HAlign::Center {
                    s.h_align = HAlign::Left;
                }
            }),
            "indent-dec" => self.style_cmd(|s| s.indent = s.indent.saturating_sub(1)),
            "merge-center" | "merge-across" | "merge-cells" | "unmerge" => self.merge(cmd),
            "fmt-general" => self.set_numfmt("General"),
            "fmt-accounting" => self.set_numfmt(ACCOUNTING_GBP),
            "fmt-comma" => self.set_numfmt(COMMA_STYLE),
            "fmt-percent" => self.set_numfmt("0%"),
            "fmt-currency" => self.set_numfmt("£#,##0.00_);(£#,##0.00)"),
            "fmt-scientific" => self.set_numfmt("0.00E+00"),
            "fmt-date" => self.set_numfmt("d-mmm-yy"),
            "fmt-time" => self.set_numfmt("h:mm AM/PM"),
            "fmt-number" => self.set_numfmt("#,##0.00"),
            "dec-inc" => self.change_decimals(1),
            "dec-dec" => self.change_decimals(-1),
            "border-none" | "border-all" | "border-outside" | "border-thick-box" | "border-bottom" | "border-top" | "border-left" | "border-right" | "border-bottom_double" | "border-thick-bottom" | "border-top_bottom" | "border-top_double_bottom" => {
                let w = cmd.trim_start_matches("border-").to_string();
                self.border_cmd(&w);
            }
            "insert-rows" => self.insert_delete_rows_cols(true, true),
            "insert-paste-rows" => self.insert_and_paste(true),
            "insert-paste-cols" => self.insert_and_paste(false),
            "insert-cols" => self.insert_delete_rows_cols(false, true),
            "delete-rows" => self.insert_delete_rows_cols(true, false),
            "delete-cols" => self.insert_delete_rows_cols(false, false),
            "insert-cells-dialog" | "delete-cells-dialog" => {
                let sel = self.sel();
                let insert = cmd.starts_with("insert");
                if sel.is_full_rows() {
                    self.insert_delete_rows_cols(true, insert);
                } else if sel.is_full_cols() {
                    self.insert_delete_rows_cols(false, insert);
                } else {
                    self.open_dialog(if insert { "insert-cells" } else { "delete-cells" });
                }
            }
            "clear-contents" => {
                if self.pivot_blocks_clear() {
                    self.refresh();
                    return;
                }
                self.checkpoint();
                for sel in self.sel_areas() {
                    ops::clear_contents(&mut self.wb, si, sel);
                }
                self.after_change();
            }
            "clear-formats" => {
                self.checkpoint();
                for sel in self.sel_areas() {
                    ops::clear_formats(&mut self.wb, si, sel);
                }
                self.after_change();
            }
            "clear-all" => {
                self.checkpoint();
                for sel in self.sel_areas() {
                    ops::clear_contents(&mut self.wb, si, sel);
                    ops::clear_formats(&mut self.wb, si, sel);
                    tabula::carry::clear(self.wb.sheet_mut(), sel);
                }
                self.after_change();
            }
            "fill-down" | "fill-right" | "fill-up" | "fill-left" => {
                let mut sel = self.sel();
                if sel.rows() == 1 && sel.cols() == 1 {
                    // single cell: copy from the neighbour (Excel behaviour)
                    let (r, c) = (sel.r1, sel.c1);
                    match cmd {
                        "fill-down" if r > 0 => sel = Range::new(r - 1, c, r, c),
                        "fill-right" if c > 0 => sel = Range::new(r, c - 1, r, c),
                        _ => {}
                    }
                }
                self.checkpoint();
                match cmd {
                    "fill-down" => ops::fill(&mut self.wb, si, sel, true),
                    "fill-right" => ops::fill(&mut self.wb, si, sel, false),
                    "fill-up" => {
                        let clip = ops::copy(&self.wb, si, Range::new(sel.r2, sel.c1, sel.r2, sel.c2), false);
                        ops::paste(&mut self.wb, &clip, si, Range::new(sel.r1, sel.c1, sel.r2 - 1.min(sel.r2), sel.c2), PasteOpts::default());
                    }
                    _ => {
                        let clip = ops::copy(&self.wb, si, Range::new(sel.r1, sel.c2, sel.r2, sel.c2), false);
                        ops::paste(&mut self.wb, &clip, si, Range::new(sel.r1, sel.c1, sel.r2, sel.c2.saturating_sub(1).max(sel.c1)), PasteOpts::default());
                    }
                }
                self.after_change();
            }
            "autosum" => self.autosum("SUM"),
            c if c.starts_with("autosum:") => {
                let f = c[8..].to_string();
                self.autosum(&f);
            }
            "insert-date" => {
                let d = tabula::numfmt::format_number(tabula::numfmt::today_serial(), "dd/mm/yyyy").text;
                self.begin_edit(EditMode::Enter, Some(d));
            }
            "insert-time" => {
                let t = tabula::numfmt::format_number(tabula::numfmt::now_serial().fract(), "hh:mm").text;
                self.begin_edit(EditMode::Enter, Some(t));
            }
            "copy-formula-above" | "copy-value-above" => {
                let (r, c) = self.cursor();
                if r > 0 {
                    let t = if cmd == "copy-formula-above" { self.wb.input_text(si, r - 1, c) } else { self.wb.display(si, r - 1, c).text };
                    self.begin_edit(EditMode::Edit, Some(t));
                }
            }
            "select-all" => {
                self.set_selection((0, 0), (MAX_ROWS - 1, MAX_COLS - 1), self.cursor());
            }
            "ctrl-a" => {
                let (r, c) = self.cursor();
                let reg = self.wb.sheet().current_region(r, c);
                let sel = self.sel();
                if reg != sel && !(reg.rows() == 1 && reg.cols() == 1 && self.wb.sheet().is_blank_at(r, c)) {
                    self.set_selection((reg.r1, reg.c1), (reg.r2, reg.c2), (r, c));
                } else {
                    self.set_selection((0, 0), (MAX_ROWS - 1, MAX_COLS - 1), (r, c));
                }
            }
            "select-region" => {
                let (r, c) = self.cursor();
                let reg = self.wb.sheet().current_region(r, c);
                self.set_selection((reg.r1, reg.c1), (reg.r2, reg.c2), (r, c));
            }
            "select-cols" => {
                let sel = self.sel();
                self.set_selection((0, sel.c1), (MAX_ROWS - 1, sel.c2), self.cursor());
            }
            "select-rows" => {
                let sel = self.sel();
                self.set_selection((sel.r1, 0), (sel.r2, MAX_COLS - 1), self.cursor());
            }
            "hide-rows" | "unhide-rows" | "hide-cols" | "unhide-cols" => {
                self.checkpoint();
                let sel = self.sel();
                let sh = self.wb.sheet_mut();
                match cmd {
                    "hide-rows" => (sel.r1..=sel.r2.min(sel.r1 + 1_048_575)).for_each(|r| {
                        sh.hidden_rows.insert(r);
                    }),
                    "unhide-rows" => {
                        let lo = sel.r1;
                        let hi = sel.r2;
                        sh.hidden_rows.retain(|r| *r < lo || *r > hi);
                        if lo == hi && lo > 0 {
                            // unhide around a single selected row (Excel's typical use is selecting across hidden rows)
                        }
                    }
                    "hide-cols" => (sel.c1..=sel.c2).for_each(|c| {
                        sh.hidden_cols.insert(c);
                    }),
                    _ => {
                        let (lo, hi) = (sel.c1, sel.c2);
                        sh.hidden_cols.retain(|c| *c < lo || *c > hi);
                    }
                }
                self.wb.dirty = true;
            }
            "row-height" => {
                let (r, _) = self.cursor();
                let h = self.wb.sheet().row_height(r);
                self.prompt("row-height", "Row Height", "Row height (points):", &format!("{}", (h * 0.75 * 100.0).round() / 100.0));
            }
            "col-width" => {
                let (_, c) = self.cursor();
                let w = self.wb.sheet().col_width(c);
                self.prompt("col-width", "Column Width", "Column width (characters):", &format!("{:.2}", ((w - 5.0) / 7.0).max(0.0)));
            }
            "default-width" => self.prompt("default-width", "Standard Width", "Standard column width:", "8.43"),
            "autofit-cols" => {
                self.checkpoint();
                let sel = self.sel();
                let (c1, c2) = (sel.c1, sel.c2.min(sel.c1 + 500));
                for c in c1..=c2 {
                    self.autofit_col(c);
                }
            }
            "autofit-rows" => {
                self.checkpoint();
                let sel = self.sel();
                let (ur, _) = self.wb.sheet().used_extent();
                let r2 = sel.r2.min(ur.max(sel.r1 + 1));
                for r in sel.r1..=r2.min(sel.r1 + 100_000) {
                    self.autofit_row(r);
                }
            }
            "focus-grid" => self.focus_grid(),
            "rename-sheet" | "tab-rename" => {
                // rename in place on the tab itself, as in Excel
                let i = if cmd == "tab-rename" { self.tab_menu_index } else { si };
                if i < self.wb.sheets.len() {
                    self.last_active = None;
                    if i != si {
                        self.wb.active = i;
                    }
                    self.ensure_tab_visible();
                    st.set_renaming_tab(-1);
                    st.set_renaming_tab(i as i32);
                }
            }
            "palette-tab" => {
                if self.tab_menu_index >= self.wb.sheets.len() {
                    self.tab_menu_index = si;
                }
                self.open_palette("tab", 300.0, 400.0);
            }
            "new-sheet" => {
                self.checkpoint();
                let name = self.wb.unique_sheet_name(&format!("Sheet{}", self.wb.sheets.len() + 1));
                let at = (si + 1).min(self.wb.sheets.len());
                self.wb.sheets.insert(at, Sheet::new(&name));
                self.wb.active = at;
                self.after_change();
            }
            "next-sheet" | "prev-sheet" => {
                let vis = self.visible_sheets();
                if let Some(p) = vis.iter().position(|i| *i == si) {
                    let np = if cmd == "next-sheet" { (p + 1).min(vis.len() - 1) } else { p.saturating_sub(1) };
                    self.wb.active = vis[np];
                    if np < self.tab_first {
                        self.tab_first = np;
                    }
                }
            }
            "tabs-left" => self.tab_first = self.tab_first.saturating_sub(1),
            "tabs-right" => self.tab_first = (self.tab_first + 1).min(self.visible_sheets().len().saturating_sub(1)),
            "sheet-list" => {
                let vis = self.visible_sheets();
                let d = ui.global::<Dlg>();
                d.set_sheets_title("Activate".into());
                d.set_sheets_items(ModelRc::new(VecModel::from(vis.iter().map(|i| slint::SharedString::from(self.wb.sheets[*i].name.as_str())).collect::<Vec<_>>())));
                d.set_sheets_sel(vis.iter().position(|i| *i == si).unwrap_or(0) as i32);
                self.sheet_list = vis;
                self.set_dialog("sheets");
            }
            "unhide-sheet" => {
                let hidden: Vec<usize> = (0..self.wb.sheets.len()).filter(|i| self.wb.sheets[*i].hidden).collect();
                if hidden.is_empty() {
                    self.status = "There are no hidden sheets".into();
                } else {
                    let d = ui.global::<Dlg>();
                    d.set_sheets_title("Unhide".into());
                    d.set_sheets_items(ModelRc::new(VecModel::from(hidden.iter().map(|i| slint::SharedString::from(self.wb.sheets[*i].name.as_str())).collect::<Vec<_>>())));
                    d.set_sheets_sel(0);
                    self.sheet_list = hidden;
                    self.set_dialog("sheets");
                }
            }
            c if c.starts_with("fbar-rows:") => {
                // the formula bar's height, kept for next time
                let n = c[10..].parse::<u8>().unwrap_or(1).clamp(1, 10);
                if self.settings.fbar_rows != n {
                    self.settings.fbar_rows = n;
                    self.settings.save();
                }
                st.set_fbar_rows(n as i32);
            }
            "toggle-fbar-size" => {
                let n: u8 = if st.get_fbar_rows() > 1 { 1 } else { 3 };
                st.set_fbar_rows(n as i32);
                self.settings.fbar_rows = n;
                self.settings.save();
            }
            "freeze-panes" => {
                self.checkpoint();
                let (r, c) = self.cursor();
                let sh = self.wb.sheet_mut();
                // rows above and columns left of the active cell stay visible
                sh.freeze_rows = r;
                sh.freeze_cols = c;
                sh.top_row = sh.top_row.max(r);
                sh.left_col = sh.left_col.max(c);
            }
            "freeze-toggle" => {
                let sh = self.wb.sheet();
                if sh.freeze_rows > 0 || sh.freeze_cols > 0 {
                    self.command("unfreeze");
                } else {
                    self.command("freeze-panes");
                }
                return;
            }
            "unfreeze" => {
                self.checkpoint();
                let sh = self.wb.sheet_mut();
                sh.freeze_rows = 0;
                sh.freeze_cols = 0;
            }
            "freeze-top-row" => {
                self.checkpoint();
                let sh = self.wb.sheet_mut();
                sh.freeze_rows = sh.top_row + 1;
                sh.freeze_cols = 0;
            }
            "freeze-first-col" => {
                self.checkpoint();
                let sh = self.wb.sheet_mut();
                sh.freeze_cols = sh.left_col + 1;
                sh.freeze_rows = 0;
            }
            "toggle-gridlines" => {
                let sh = self.wb.sheet_mut();
                sh.show_gridlines = !sh.show_gridlines;
            }
            "toggle-headings" => st.set_show_headings(!st.get_show_headings()),
            "toggle-formula-bar" => st.set_show_formula_bar(!st.get_show_formula_bar()),
            "toggle-outline-symbols" => self.show_outline = !self.show_outline,
            "zoom-in" | "zoom-out" | "zoom-100" => {
                let sh = self.wb.sheet_mut();
                let z = (sh.zoom * 100.0).round() as i32;
                let steps = [10, 25, 50, 75, 85, 100, 115, 125, 150, 175, 200, 250, 300, 400];
                let nz = match cmd {
                    "zoom-in" => *steps.iter().find(|s| **s > z).unwrap_or(&400),
                    "zoom-out" => *steps.iter().rev().find(|s| **s < z).unwrap_or(&10),
                    _ => 100,
                };
                sh.zoom = nz as f32 / 100.0;
            }
            "zoom-selection" => {
                let sel = self.sel();
                let sh = self.wb.sheet();
                let w: f32 = (sel.c1..=sel.c2.min(sel.c1 + 300)).map(|c| sh.col_width(c)).sum();
                let h: f32 = (sel.r1..=sel.r2.min(sel.r1 + 3000)).map(|r| sh.row_height(r)).sum();
                let z = (self.view_w / w.max(1.0)).min(self.view_h / h.max(1.0)).clamp(0.1, 4.0);
                let sh = self.wb.sheet_mut();
                sh.zoom = z;
                sh.top_row = sel.r1;
                sh.left_col = sel.c1;
            }
            "show-formulas" => self.show_formulas = !self.show_formulas,
            "calculate" | "calculate-sheet" => {
                self.status = "Calculated".into();
                self.run_calc(super::calc::CalcKind::Now);
            }
            "calculate-full" => {
                self.status = "Calculated every formula".into();
                self.run_calc(super::calc::CalcKind::Full);
            }
            "calc-iterate" => {
                self.checkpoint();
                self.wb.iterate = !self.wb.iterate;
                self.run_calc(super::calc::CalcKind::Full);
                self.status = if self.wb.iterate { format!("Iterative calculation on (up to {} times, until changes are under {})", self.wb.iterate_count, self.wb.iterate_delta) } else { "Iterative calculation off".into() };
            }
            "calc-auto" => {
                self.wb.manual_calc = false;
                self.run_calc(super::calc::CalcKind::Now);
                self.wb.dirty = true;
                self.status = "Calculation: Automatic".into();
            }
            "calc-manual" => {
                self.wb.manual_calc = true;
                self.wb.dirty = true;
                self.status = "Calculation: Manual. Press F9 to calculate".into();
            }
            "sort-az" => self.sort_quick(true),
            "sort-za" => self.sort_quick(false),
            "filter" => {
                self.checkpoint();
                let sel = self.sel();
                let on = ops::toggle_autofilter(&mut self.wb, si, sel);
                self.status = if on { "Filter applied: use the drop-down arrows in the header row".into() } else { String::new() };
            }
            "filter-clear" => {
                self.checkpoint();
                let (r, c) = self.cursor();
                let sh = self.wb.sheet_mut();
                // the table's the cell is in; otherwise the sheet's own
                if let Some(af) = sh.filter_at_mut(r, c) {
                    af.filters.clear();
                } else if let Some(af) = sh.autofilter.as_mut() {
                    af.filters.clear();
                }
                ops::apply_filters(&mut self.wb, si);
            }
            "filter-reapply" => ops::apply_filters(&mut self.wb, si),
            "filter-by-value" => {
                let (r, c) = self.cursor();
                if self.wb.sheet().filter_at(r, c).is_none() {
                    let sel = Range::cell(r, c);
                    ops::toggle_autofilter(&mut self.wb, si, sel);
                }
                let key = self.wb.display(si, r, c).text.trim().to_lowercase();
                if let Some(af) = self.wb.sheet_mut().filter_at_mut(r, c) {
                    af.filters.insert(c, ColFilter::Values([key].into_iter().collect()));
                }
                ops::apply_filters(&mut self.wb, si);
            }
            "group" | "ungroup" => {
                let ungroup = cmd == "ungroup";
                if self.active_pivot().is_some() {
                    self.pivot_group(ungroup);
                } else {
                    match self.select_group_targets() {
                        Some((rows, lo, hi)) => {
                            self.checkpoint();
                            ops::group(self.wb.sheet_mut(), rows, lo, hi, ungroup);
                        }
                        None => {
                            let d = ui.global::<Dlg>();
                            d.set_input_choices(ModelRc::new(VecModel::from(vec!["Rows".into(), "Columns".into()])));
                            d.set_input_choice(0);
                            d.set_input_title(if ungroup { "Ungroup".into() } else { "Group".into() });
                            self.input_purpose = cmd.to_string();
                            self.set_dialog("input");
                        }
                    }
                }
            }
            "clear-outline" => {
                self.checkpoint();
                let sh = self.wb.sheet_mut();
                sh.row_outline.clear();
                sh.col_outline.clear();
                sh.collapsed_rows.clear();
                sh.collapsed_cols.clear();
            }
            "show-detail" | "hide-detail" => {
                let collapse = cmd == "hide-detail";
                let sel = self.sel();
                let (cr, cc) = self.cursor();
                self.checkpoint();
                let sh = self.wb.sheet_mut();
                let row_groups = ops::outline_groups(&sh.row_outline);
                let mut done = false;
                // innermost group touching the active row (or its summary row)
                if let Some((l, s, e)) = row_groups.iter().filter(|(_, s, e)| (cr >= *s && cr <= e + 1) || (sel.r1 <= *s && sel.r2 >= *e)).max_by_key(|g| g.0) {
                    ops::set_group_collapsed(sh, true, *l, *s, *e, collapse);
                    done = true;
                }
                if !done {
                    let col_groups = ops::outline_groups(&sh.col_outline);
                    if let Some((l, s, e)) = col_groups.iter().filter(|(_, s, e)| cc >= *s && cc <= e + 1).max_by_key(|g| g.0) {
                        ops::set_group_collapsed(sh, false, *l, *s, *e, collapse);
                    }
                }
            }
            "text-to-columns" => self.open_dialog("text-to-columns"),
            "remove-duplicates" => self.open_dialog("dedupe"),
            "sort-dialog" => self.open_dialog("sort"),
            "find" => {
                ui.global::<Dlg>().set_find_replace_mode(false);
                self.open_dialog("find");
            }
            "replace" => {
                ui.global::<Dlg>().set_find_replace_mode(true);
                self.open_dialog("find");
            }
            "goto" => self.open_dialog("goto"),
            "insert-function" => self.open_dialog("function"),
            c if c.starts_with("insert-fn:") => {
                let f = &c[10..];
                self.insert_function_text(f);
                return;
            }
            "format-cells" => self.open_format_cells(None),
            c if c.starts_with("format-cells:") => {
                let tab = match &c[13..] {
                    "number" => 0,
                    "alignment" => 1,
                    "font" => 2,
                    "border" => 3,
                    "fill" => 4,
                    _ => 0,
                };
                self.open_format_cells(Some(tab));
            }
            c if c.starts_with("fmt:") => {
                let f = c[4..].to_string();
                self.set_numfmt(&f);
            }
            c if c.starts_with("font:") => {
                let f = c[5..].to_string();
                self.style_cmd(move |s| s.font_name = f.clone());
            }
            c if c.starts_with("size:") => {
                if let Ok(v) = c[5..].parse::<f32>() {
                    let t = (v * 10.0).round() as u16;
                    self.style_cmd(move |s| s.font_size = t.clamp(10, 4090));
                }
            }
            "save" => {
                self.save(false);
            }
            "save-as" => {
                self.save(true);
            }
            "open" => {
                st.set_backstage(false);
                self.request(Pending::Open(None));
            }
            c if c.starts_with("open-recent:") => {
                st.set_backstage(false);
                let i: usize = c[12..].parse().unwrap_or(0);
                if let Some(p) = self.recent.get(i).cloned() {
                    self.request(Pending::Open(Some(p.into())));
                }
            }
            "new" => {
                st.set_backstage(false);
                // Excel opens a new window for a new workbook
                if let Ok(exe) = std::env::current_exe() {
                    let _ = std::process::Command::new(exe).spawn();
                }
            }
            "close" => {
                st.set_backstage(false);
                self.request(Pending::Close);
            }
            "exit" => {
                st.set_backstage(false);
                self.request(Pending::Exit);
            }
            "unsupported" => self.status = "That shortcut's feature is not part of Tabula's core set".into(),
            "select-all-grid" => {}
            "edit-commit" => self.commit_edit(0, 0, false),
            "edit-cancel" => self.cancel_edit(),
            _ => {
                if !self.name_command(cmd) && !self.link_command(cmd) && !self.protect_command(cmd) && !self.autosave_command(cmd) && !self.table_command(cmd) && !self.styles_command(cmd) && !self.cond_command(cmd) && !self.sheets_command(cmd) && !self.track_command(cmd) && !self.slicer_command(cmd) && !self.object_command(cmd) && !self.dialog_command(cmd) {
                    self.status = format!("Unknown command: {}", cmd);
                }
            }
        }
        self.refresh();
    }

    pub fn insert_function_text(&mut self, f: &str) {
        self.insert_formula_text(&format!("{}(", f));
    }

    pub fn prompt(&mut self, purpose: &str, title: &str, label: &str, value: &str) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        d.set_input_title(title.into());
        d.set_input_label(label.into());
        d.set_input_text(value.into());
        d.set_input_choices(ModelRc::new(VecModel::from(Vec::<slint::SharedString>::new())));
        self.input_purpose = purpose.to_string();
        self.set_dialog("input");
    }

    /// Run an action that may need a "Save changes?" prompt first.
    pub fn request(&mut self, p: Pending) {
        if self.saving() {
            self.after_save = Some(p);
            self.status = "Waiting for the save to finish…".into();
            return;
        }
        if self.wb.dirty && !matches!(p, Pending::Open(_)) || (self.wb.dirty && matches!(p, Pending::Open(_)) && self.has_content()) {
            let __ui = self.ui();
            let d = __ui.global::<Dlg>();
            d.set_msg_title("Tabula".into());
            d.set_msg_text(format!("Do you want to save the changes you made to {}?", self.file_title().trim_end_matches(" •")).into());
            d.set_msg_buttons(3);
            self.pending = Some(p);
            self.set_dialog("message");
            return;
        }
        self.run_pending(p);
    }

    fn has_content(&self) -> bool {
        self.wb.sheets.iter().any(|s| !s.cells.is_empty())
    }

    pub fn run_pending(&mut self, p: Pending) {
        match p {
            Pending::Exit => {
                self.remember_window();
                let _ = slint::quit_event_loop();
            }
            Pending::Close => {
                self.wb = self.new_workbook();
                self.undo.clear();
                self.redo.clear();
                self.clip = None;
                self.marquee = false;
            }
            Pending::Open(path) => {
                if path.is_none() && !super::filedlg::native_dialogs_available() {
                    self.fd_open(false, "");
                    self.refresh();
                    return;
                }
                let path = match path {
                    Some(p) => Some(p),
                    None => rfd::FileDialog::new()
                        .set_title("Open")
                        .add_filter("All spreadsheets", &["xlsx", "xlsm", "xls", "ods", "csv", "tsv", "txt"])
                        .add_filter("Excel Workbook", &["xlsx", "xlsm"])
                        .add_filter("Excel 97-2003 Workbook", &["xls"])
                        .add_filter("OpenDocument Spreadsheet", &["ods"])
                        .add_filter("CSV / Text", &["csv", "tsv", "txt"])
                        .pick_file(),
                };
                if let Some(p) = path {
                    self.open_path(&p);
                }
            }
        }
        self.refresh();
    }

    pub fn open_path(&mut self, p: &std::path::Path) {
        self.start_open(p);
    }

    /// Tell the user when a workbook takes values from other workbooks (as Excel's security bar does).
    pub fn note_links(&mut self) {
        let links = tabula::links::list(&self.wb);
        if !links.is_empty() {
            let cells: usize = links.iter().map(|l| l.cells.len()).sum();
            self.status = format!(
                "This workbook has links to {} other workbook{} ({} cell{}), showing saved values. Data > Edit Links to update or break them.",
                links.len(),
                if links.len() == 1 { "" } else { "s" },
                cells,
                if cells == 1 { "" } else { "s" }
            );
        }
    }

    /// Returns true if saved.
    pub fn save(&mut self, as_new: bool) -> bool {
        self.ui().global::<State>().set_backstage(false);
        let needs_dialog = as_new || self.wb.path.is_none() || matches!(self.wb.path.as_ref().map(|p| tabula::io::ext(p)), Some(e) if e == "xlsm");
        if !needs_dialog {
            let p = self.wb.path.clone().unwrap();
            // say what would go before it goes, not after
            if self.lossy_ok.as_ref() != Some(&p) {
                let mut gone = self.wb.lost.clone();
                gone.extend(tabula::io::losses(&self.wb, &tabula::io::ext(&p)));
                if !gone.is_empty() {
                    let ui = self.ui();
                    let d = ui.global::<Dlg>();
                    d.set_msg_title("Keep everything?".into());
                    d.set_msg_text(
                        format!(
                            "Saving over {} will lose:\n{}\n\n{}",
                            p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default(),
                            gone.iter().map(|g| format!("•  {}", g)).collect::<Vec<_>>().join("\n"),
                            if self.wb.lost.is_empty() { "Use Save As to make an .xlsx file, which keeps all of this." } else { "Use Save As to make a new file and leave this one as it is." }
                        )
                        .into(),
                    );
                    d.set_msg_buttons(4);
                    self.set_dialog("message");
                    return false;
                }
            }
            return self.save_to(&p);
        }
        let base = self.wb.path.as_ref().and_then(|p| p.file_stem()).map(|s| s.to_string_lossy().to_string()).unwrap_or_else(|| "Book1".into());
        // (the desktop's own dialog has nowhere for a password, so it's a button in this one)
        let ext = self.wb.path.as_ref().map(|p| tabula::io::ext(p)).filter(|e| matches!(e.as_str(), "ods" | "xls")).unwrap_or_else(|| "xlsx".into());
        self.fd_open(true, &format!("{}.{}", base, ext));
        false
    }

    /// The desktop's Save As dialog; what's chosen there, if anything.
    pub fn system_save_dialog(&mut self, name: &str) -> Option<std::path::PathBuf> {
        let base = std::path::Path::new(name).file_stem().map(|s| s.to_string_lossy().to_string()).unwrap_or_else(|| "Book1".into());
        let dlg = rfd::FileDialog::new()
            .set_title("Save As")
            .set_file_name(format!("{}.xlsx", base))
            .add_filter("Excel Workbook (*.xlsx)", &["xlsx"])
            .add_filter("OpenDocument Spreadsheet (*.ods)", &["ods"])
            .add_filter("Excel 97-2003 Workbook (*.xls)", &["xls"])
            .add_filter("CSV (Comma delimited) (*.csv)", &["csv"]);
        let mut p = dlg.save_file()?;
        if p.extension().is_none() {
            p.set_extension("xlsx");
        }
        Some(p)
    }

    /// Starts saving; returns true if the save has started (it finishes in the background).
    pub fn save_to(&mut self, path: &std::path::Path) -> bool {
        self.start_save(path)
    }

    pub fn set_font_from_combo(&mut self, f: &str) {
        let f = f.to_string();
        self.style_cmd(move |s| s.font_name = f.clone());
        self.refresh();
    }
}

fn normalise(s: &str) -> String {
    s.replace("\r\n", "\n").trim_end().to_string()
}

/// Add or remove a decimal place in every numeric section of a format code.
pub fn adjust_decimals(fmt: &str, delta: i32) -> String {
    let mut out = String::new();
    let mut in_q = false;
    let mut in_b = false;
    let sections: Vec<String> = {
        let mut v = vec![String::new()];
        for ch in fmt.chars() {
            match ch {
                '"' => in_q = !in_q,
                '[' if !in_q => in_b = true,
                ']' if !in_q => in_b = false,
                ';' if !in_q && !in_b => {
                    v.push(String::new());
                    continue;
                }
                _ => {}
            }
            v.last_mut().unwrap().push(ch);
        }
        v
    };
    for (i, sec) in sections.iter().enumerate() {
        if i > 0 {
            out.push(';');
        }
        // find the last run of digit placeholders
        let chars: Vec<char> = sec.chars().collect();
        let mut last_digit = None;
        let mut q = false;
        for (j, c) in chars.iter().enumerate() {
            if *c == '"' {
                q = !q;
            }
            if !q && matches!(c, '0' | '#' | '?') {
                last_digit = Some(j);
            }
        }
        let Some(ld) = last_digit else {
            out.push_str(sec);
            continue;
        };
        let has_dot = chars[..=ld].iter().rposition(|c| *c == '.').map(|d| chars[d + 1..=ld].iter().all(|c| matches!(c, '0' | '#' | '?'))).unwrap_or(false);
        let mut s: String;
        if delta > 0 {
            s = chars[..=ld].iter().collect();
            if !has_dot {
                s.push('.');
            }
            s.push('0');
            s.extend(chars[ld + 1..].iter());
        } else if has_dot {
            let dot = chars[..=ld].iter().rposition(|c| *c == '.').unwrap();
            let decimals = ld - dot;
            if decimals <= 1 {
                s = chars[..dot].iter().collect();
            } else {
                s = chars[..ld].iter().collect();
            }
            s.extend(chars[ld + 1..].iter());
        } else {
            s = sec.clone();
        }
        out.push_str(&s);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn decimals() {
        assert_eq!(adjust_decimals("#,##0.00", 1), "#,##0.000");
        assert_eq!(adjust_decimals("#,##0.0", -1), "#,##0");
        assert_eq!(adjust_decimals("0%", 1), "0.0%");
    }
}
