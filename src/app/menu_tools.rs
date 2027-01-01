// Copyright (C) 2026-2027 Gary Belcher
// SPDX-License-Identifier: GPL-3.0-only

//! The lines of buttons at the top of the right-click menu of cells, rows and columns. There can
//! be up to three, each with any tools, chosen in Options > General and kept in the settings file.

use super::App;
use crate::{Dlg, MenuEntryVM, MenuToolVM, State, ToolRowVM};
use slint::{ComponentHandle, ModelRc, VecModel};

pub type Lines = [Vec<String>; 3];

pub struct Tool {
    pub id: &'static str,
    label: &'static str,
    /// An icon's name, or after "=" the characters shown in place of one.
    look: &'static str,
    tip: &'static str,
    body: &'static str,
    /// The command (empty when the button only opens its list).
    cmd: &'static str,
    /// The list under its arrow, or "palette-…" for colours.
    list: &'static str,
}

const fn t(id: &'static str, label: &'static str, look: &'static str, tip: &'static str, body: &'static str, cmd: &'static str, list: &'static str) -> Tool {
    Tool { id, label, look, tip, body, cmd, list }
}

pub const TOOLS: &[Tool] = &[
    t("font", "Font", "=Aa", "Font", "Pick a new font for your text.", "", "font-name"),
    t("size", "Font Size", "=12", "Font Size", "Change the size of your text.", "", "font-size"),
    t("font-grow", "Increase Font Size", "=A⁺", "Increase Font Size (Ctrl+Shift+>)", "Make your text a bit bigger.", "font-grow", ""),
    t("font-shrink", "Decrease Font Size", "=A⁻", "Decrease Font Size (Ctrl+Shift+<)", "Make your text a bit smaller.", "font-shrink", ""),
    t("bold", "Bold", "=B", "Bold (Ctrl+B)", "Make your text bold.", "bold", ""),
    t("italic", "Italic", "=I", "Italic (Ctrl+I)", "Italicise your text.", "italic", ""),
    t("underline", "Underline", "=U", "Underline (Ctrl+U)", "Underline your text. Use the arrow for a double underline.", "underline", "underline"),
    t("strike", "Strikethrough", "=ab", "Strikethrough (Ctrl+5)", "Cross text out by drawing a line through it.", "strike", ""),
    t("borders", "Borders", "borders", "Borders", "Apply borders to the selected cells. Use the arrow for more border styles.", "border-last", "borders"),
    t("fill", "Fill Colour", "fill", "Fill Colour", "Colour the background of cells to make them stand out.", "fill-last", "palette-fill"),
    t("font-color", "Font Colour", "=A", "Font Colour", "Change the colour of your text.", "font-color-last", "palette-font"),
    t("wrap", "Wrap Text", "wrap", "Wrap Text", "Wrap extra-long text onto several lines so you can see all of it.", "wrap", ""),
    t("align-left", "Align Left", "align-left", "Align Left (Ctrl+L)", "Align your content to the left.", "align-left", ""),
    t("align-center", "Centre", "align-center", "Centre (Ctrl+E)", "Centre your content.", "align-center", ""),
    t("align-right", "Align Right", "align-right", "Align Right (Ctrl+R)", "Align your content to the right.", "align-right", ""),
    t("valign-top", "Top Align", "align-top", "Top Align", "Align text to the top of the cell.", "valign-top", ""),
    t("valign-middle", "Middle Align", "align-middle", "Middle Align", "Centre text between the top and bottom of the cell.", "valign-middle", ""),
    t("valign-bottom", "Bottom Align", "align-bottom", "Bottom Align", "Align text to the bottom of the cell.", "valign-bottom", ""),
    t("indent-dec", "Decrease Indent", "indent-dec", "Decrease Indent", "Move your content closer to the cell border.", "indent-dec", ""),
    t("indent-inc", "Increase Indent", "indent-inc", "Increase Indent", "Move your content further from the cell border.", "indent-inc", ""),
    t("merge", "Merge & Centre", "merge", "Merge & Centre", "Combine the selected cells into one larger cell and centre its contents.", "merge-center", "merge"),
    t("number-style", "Number Format", "=£%", "Number Format", "Show values as money, as percentages or with a thousands separator.", "", "number-style"),
    t("accounting", "Accounting Number Format", "=£", "Accounting Number Format", "Show values as money with the currency symbols lined up. Use the arrow to pick another currency.", "fmt-accounting", "currency"),
    t("percent", "Percent Style", "=%", "Percent Style (Ctrl+Shift+%)", "Show values as percentages.", "fmt-percent", ""),
    t("comma", "Comma Style", "=,000", "Comma Style", "Show values with a thousands separator.", "fmt-comma", ""),
    t("dec-inc", "Increase Decimal", "=.0\n←.00", "Increase Decimal", "Show more decimal places for a more precise value.", "dec-inc", ""),
    t("dec-dec", "Decrease Decimal", "=.00\n→.0", "Decrease Decimal", "Show fewer decimal places.", "dec-dec", ""),
    t("format-painter", "Format Painter", "painter", "Format Painter", "Copy the look of the selection and apply it to other cells.", "format-painter", ""),
    t("format-cells", "Format Cells", "format", "Format Cells (Ctrl+1)", "Every choice of number format, alignment, font, border and fill.", "format-cells", ""),
    t("cut", "Cut", "cut", "Cut (Ctrl+X)", "Move the selection to the clipboard.", "cut", ""),
    t("copy", "Copy", "copy", "Copy (Ctrl+C)", "Copy the selection to the clipboard.", "copy", ""),
    t("paste", "Paste", "paste", "Paste (Ctrl+V)", "Paste from the clipboard.", "paste", "paste"),
    t("paste-values", "Paste Values", "paste-values", "Paste Values (Ctrl+Shift+V)", "Paste only the values, without formulas or formatting.", "paste-values", ""),
    t("undo", "Undo", "undo", "Undo (Ctrl+Z)", "Reverse your last action.", "undo", ""),
    t("redo", "Redo", "redo", "Redo (Ctrl+Y)", "Do again what you just undid.", "redo", ""),
    t("autosum", "AutoSum", "autosum", "AutoSum (Alt+=)", "Add up the cells above or to the left. Use the arrow for Average, Count, Max and Min.", "autosum", "autosum"),
    t("fill-cells", "Fill", "fill-down", "Fill", "Continue a pattern or copy values into adjacent cells.", "", "fill"),
    t("clear", "Clear", "clear", "Clear", "Delete everything in the cells, or remove just the formats, contents or notes.", "", "clear"),
    t("insert-cells", "Insert Cells", "insert", "Insert Cells (Ctrl++)", "Insert cells, rows or columns.", "insert-cells-dialog", ""),
    t("delete-cells", "Delete Cells", "delete", "Delete Cells (Ctrl+-)", "Delete cells, rows or columns.", "delete-cells-dialog", ""),
    t("sort-az", "Sort A to Z", "sort-az", "Sort A to Z", "Sort from lowest to highest.", "sort-az", ""),
    t("sort-za", "Sort Z to A", "sort-za", "Sort Z to A", "Sort from highest to lowest.", "sort-za", ""),
    t("filter", "Filter", "filter", "Filter (Ctrl+Shift+L)", "Turn filtering on or off for the current range.", "filter", ""),
    t("filter-clear", "Clear Filter", "filter-clear", "Clear Filter", "Clear the filters in the current range so every row shows again.", "filter-clear", ""),
    t("convert-text", "Convert to Text", "convert-text", "Convert to Text", "Turn the selected cells into text.", "convert-text", ""),
    t("flash-fill", "Flash Fill", "flash-fill", "Flash Fill (Ctrl+E)", "Fill in a column from an example or two.", "flash-fill", ""),
    t("note", "Note", "comment-new", "Note (Shift+F2)", "Add a note to this cell, or edit the one it has.", "note-new", ""),
    t("validation", "Data Validation", "validation", "Data Validation", "Choose what can be typed into cells.", "data-validation", ""),
    t("track", "Track Calculation", "track", "Track Calculation", "Follow a cell back to its data and on to what uses it.", "track", ""),
];

pub fn tool(id: &str) -> Option<&'static Tool> {
    TOOLS.iter().find(|t| t.id == id)
}

pub fn default_lines() -> Lines {
    parse("font,size,wrap;bold,italic,underline,borders,fill,font-color,number-style;")
}

/// Lines as the settings file has them: "font,size;bold,italic;". Tools this version doesn't know,
/// and second copies, are left out.
pub fn parse(text: &str) -> Lines {
    let mut out = Lines::default();
    for (i, line) in text.split(';').take(3).enumerate() {
        for id in line.split(',').map(str::trim) {
            if tool(id).is_some() && !out.iter().any(|l| l.iter().any(|x| x == id)) {
                out[i].push(id.to_string());
            }
        }
    }
    out
}

pub fn text(lines: &Lines) -> String {
    lines.iter().map(|l| l.join(",")).collect::<Vec<_>>().join(";")
}

/// The most room a line may take, so that the menu stays a menu.
const MOST: i32 = 420;

/// The room a line's buttons need.
fn room(line: &[String]) -> i32 {
    let each = |id: &String| match id.as_str() {
        "font" => 130,
        "size" => 50,
        "number-style" => 41,
        "comma" | "dec-inc" | "dec-dec" => 34,
        id => tool(id).map_or(0, |t| if t.list.is_empty() { 26 } else { 35 }),
    };
    let gap = if line.iter().any(|x| x == "font") { 4 } else { 1 };
    line.iter().map(each).sum::<i32>() + gap * (line.len() as i32 - 1).max(0)
}

/// The menu's width with these lines.
fn menu_width(lines: &Lines) -> f32 {
    (lines.iter().map(|l| room(l)).max().unwrap_or(0) + 20).max(260) as f32
}

fn rows(lines: &Lines) -> ModelRc<ToolRowVM> {
    let vm = |id: &String| {
        let t = tool(id)?;
        let glyph = t.look.strip_prefix('=');
        Some(MenuToolVM {
            id: t.id.into(),
            icon: if glyph.is_some() { "" } else { t.look }.into(),
            glyph: glyph.unwrap_or("").into(),
            tip: t.tip.into(),
            body: t.body.into(),
            cmd: t.cmd.into(),
            list: t.list.into(),
        })
    };
    let v: Vec<ToolRowVM> = lines
        .iter()
        .filter(|l| !l.is_empty())
        .map(|l| ToolRowVM { tools: ModelRc::new(VecModel::from(l.iter().filter_map(vm).collect::<Vec<_>>())), spread: room(l) > 200, stretch: l.iter().any(|x| x == "font") })
        .collect();
    ModelRc::new(VecModel::from(v))
}

/// Where a place in the window's list is: the line, and the tool in it (None for its heading).
fn place(lines: &Lines, sel: usize) -> (usize, Option<usize>) {
    let mut at = sel;
    for (i, l) in lines.iter().enumerate() {
        if at <= l.len() {
            return (i, at.checked_sub(1));
        }
        at -= l.len() + 1;
    }
    (2, lines[2].len().checked_sub(1))
}

fn index(lines: &Lines, line: usize, at: usize) -> usize {
    lines[..line].iter().map(|l| l.len() + 1).sum::<usize>() + 1 + at
}

/// Adds after the selected tool, or at the end of the line whose heading is selected.
fn add(lines: &mut Lines, sel: usize, id: &str) -> Result<usize, usize> {
    let (line, at) = place(lines, sel);
    let at = at.map_or(lines[line].len(), |a| a + 1);
    lines[line].insert(at, id.to_string());
    if room(&lines[line]) > MOST {
        lines[line].remove(at);
        return Err(line);
    }
    Ok(index(lines, line, at))
}

/// Moves a tool along its line, and from the end of one line to the next. Err has a line with no room.
fn shift(lines: &mut Lines, sel: usize, up: bool) -> Result<usize, usize> {
    let (line, Some(at)) = place(lines, sel) else { return Ok(sel) };
    let (to, new) = match up {
        true if at > 0 => (line, at - 1),
        true if line > 0 => (line - 1, lines[line - 1].len()),
        false if at + 1 < lines[line].len() => (line, at + 1),
        false if line < 2 => (line + 1, 0),
        _ => return Ok(sel),
    };
    let id = lines[line].remove(at);
    lines[to].insert(new, id);
    if to != line && room(&lines[to]) > MOST {
        let id = lines[to].remove(new);
        lines[line].insert(at, id);
        return Err(to);
    }
    Ok(index(lines, to, new))
}

const LINE: [&str; 3] = ["First line", "Second line", "Third line"];

impl App {
    /// Gives the menu its lines. False if there are none.
    pub fn push_menu_tools(&self) -> bool {
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_menu_tools(rows(&self.settings.menu_tools));
        st.set_menu_tools_width(menu_width(&self.settings.menu_tools));
        self.settings.menu_tools.iter().any(|l| !l.is_empty())
    }

    fn mt_free(&self) -> Vec<&'static Tool> {
        TOOLS.iter().filter(|t| !self.menu_edit.iter().flatten().any(|x| x == t.id)).collect()
    }

    fn push_mt_dialog(&self, sel: usize, note: &str) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let entry = |t: &Tool| {
            let glyph = t.look.strip_prefix('=');
            // (two-line characters are for the button itself)
            let g = glyph.unwrap_or("").split('\n').next_back().unwrap_or("").trim_start_matches(['←', '→']);
            MenuEntryVM { label: t.label.into(), cmd: t.id.into(), icon: if glyph.is_some() { "" } else { t.look }.into(), shortcut: g.into(), ..Default::default() }
        };
        let mut cur = vec![];
        for (i, l) in self.menu_edit.iter().enumerate() {
            let label = if l.is_empty() { format!("{} (empty, so not shown)", LINE[i]) } else { LINE[i].to_string() };
            cur.push(MenuEntryVM { label: label.into(), cmd: "@line".into(), ..Default::default() });
            cur.extend(l.iter().filter_map(|id| tool(id)).map(entry));
        }
        d.set_mt_cur(ModelRc::new(VecModel::from(cur)));
        d.set_mt_avail(ModelRc::new(VecModel::from(self.mt_free().into_iter().map(entry).collect::<Vec<_>>())));
        d.set_mt_cur_sel(sel as i32);
        d.set_mt_rows(rows(&self.menu_edit));
        d.set_mt_width(menu_width(&self.menu_edit));
        d.set_mt_note(note.into());
    }

    pub fn menu_tools_command(&mut self, cmd: &str) -> bool {
        let (free, sel) = {
            let ui = self.ui();
            let d = ui.global::<Dlg>();
            (d.get_mt_avail_sel().max(0) as usize, d.get_mt_cur_sel().max(0) as usize)
        };
        let done = |app: &App, r: Result<usize, usize>| match r {
            Ok(s) => app.push_mt_dialog(s, ""),
            Err(l) => app.push_mt_dialog(sel, &format!("There's no more room on the {}. Remove something from it first, or use another line.", LINE[l].to_lowercase())),
        };
        match cmd {
            "mt-open" => {
                self.menu_edit = self.settings.menu_tools.clone();
                self.ui().global::<Dlg>().set_mt_avail_sel(0);
                // the line most likely to be wanted: the first with nothing on it
                let line = self.menu_edit.iter().position(|l| l.is_empty()).unwrap_or(0);
                self.push_mt_dialog(index(&self.menu_edit, line, 0) - 1, "");
                self.set_dialog("menu-tools");
            }
            "mt-add" => {
                let list = self.mt_free();
                if let Some(t) = list.get(free) {
                    let r = add(&mut self.menu_edit, sel, t.id);
                    if r.is_ok() {
                        self.ui().global::<Dlg>().set_mt_avail_sel(free.min(list.len().saturating_sub(2)) as i32);
                    }
                    done(self, r);
                }
            }
            "mt-remove" => {
                if let (line, Some(at)) = place(&self.menu_edit, sel) {
                    if at < self.menu_edit[line].len() {
                        self.menu_edit[line].remove(at);
                        // the next on the line, or the one before (its heading when none is left)
                        let left = self.menu_edit[line].len();
                        done(self, Ok(if at < left { sel } else { sel - 1 }));
                    }
                }
            }
            "mt-up" | "mt-down" => {
                let r = shift(&mut self.menu_edit, sel, cmd == "mt-up");
                done(self, r);
            }
            "mt-default" => {
                self.menu_edit = default_lines();
                self.ui().global::<Dlg>().set_mt_avail_sel(0);
                self.push_mt_dialog(0, "");
            }
            "mt-ok" => {
                self.settings.menu_tools = std::mem::take(&mut self.menu_edit);
                self.settings.save();
                self.set_dialog("");
                self.focus_grid();
            }
            _ => return false,
        }
        true
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn kept_in_the_settings_file() {
        let d = default_lines();
        assert_eq!(text(&d), "font,size,wrap;bold,italic,underline,borders,fill,font-color,number-style;");
        assert_eq!(parse(&text(&d)), d);
        assert_eq!(menu_width(&d), 260.0);
        let p = parse("bold, nonsense,bold;;cut,bold;copy");
        assert_eq!(text(&p), "bold;;cut");
        assert_eq!(text(&parse("")), ";;");
        // every tool can be found by its name, once
        for t in TOOLS {
            assert_eq!(TOOLS.iter().filter(|u| u.id == t.id).count(), 1, "{}", t.id);
            assert!(!t.cmd.is_empty() || !t.list.is_empty(), "{}", t.id);
        }
    }

    #[test]
    fn moving_between_lines() {
        let mut l = parse("font,size;bold;");
        // on the third line's heading
        assert_eq!(add(&mut l, 5, "cut"), Ok(6));
        assert_eq!(add(&mut l, 1, "wrap"), Ok(2));
        assert_eq!(text(&l), "font,wrap,size;bold;cut");
        // down off the end of the first line, and back
        assert_eq!(shift(&mut l, 3, false), Ok(4));
        assert_eq!(text(&l), "font,wrap;size,bold;cut");
        assert_eq!(shift(&mut l, 4, true), Ok(3));
        assert_eq!(text(&l), "font,wrap,size;bold;cut");
        // nowhere to go, and a heading stays
        assert_eq!(shift(&mut l, 1, true), Ok(1));
        assert_eq!(shift(&mut l, 7, false), Ok(7));
        assert_eq!(shift(&mut l, 0, false), Ok(0));
        assert_eq!(text(&l), "font,wrap,size;bold;cut");
    }

    #[test]
    fn a_full_line_takes_no_more() {
        let mut l = Lines::default();
        let mut full = None;
        for t in TOOLS {
            let n = l[0].len();
            if add(&mut l, 0, t.id) == Err(0) {
                full = Some((t.id, n));
                break;
            }
        }
        let (id, n) = full.unwrap();
        assert_eq!(l[0].len(), n);
        assert_eq!(add(&mut l, n + 1, id), Ok(n + 2));
        assert_eq!(shift(&mut l, n + 2, true), Err(0));
        assert_eq!((l[0].len(), l[1].len()), (n, 1));
    }
}
