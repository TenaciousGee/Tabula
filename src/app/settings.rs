//! Preferences (File > Options): light, dark or follow-the-desktop theme, accent colour,
//! title bar, gridlines and the sheet colour in dark mode. Saved in ~/.config/tabula/settings.
//!
//! "Follow the desktop" reads KDE Plasma's colour scheme (kdeglobals), the XDG desktop portal
//! (GNOME, KDE and others) and GNOME's own setting, and is checked again every few seconds so
//! a change of desktop theme is picked up while Tabula is open.

use super::App;
use crate::{Dlg, Theme};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use std::process::Command;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum ThemeMode {
    #[default]
    System,
    Light,
    Dark,
}

/// Accent colour presets (name, colour). The first is Tabula's own.
pub const ACCENTS: [(&str, u32); 10] = [
    ("Tabula violet", 0x5A4FCF),
    ("Blue", 0x2B6CD4),
    ("Teal", 0x0F8B8D),
    ("Green", 0x217346),
    ("Orange", 0xC25E00),
    ("Red", 0xC0392B),
    ("Pink", 0xC2185B),
    ("Purple", 0x8E44AD),
    ("Slate", 0x4A5568),
    ("Graphite", 0x3C3C3C),
];

/// Fonts for the ribbon, menus and dialogs: what each is called in Options, and its family.
/// The first is Tabula's own. (All are built in: see the top of ui/app.slint.)
pub const FONTS: [(&str, &str); 2] = [("Inter (Default)", "Inter"), ("IBM Plex Sans", "IBM Plex Sans")];

#[derive(Clone, Debug, PartialEq)]
pub struct Settings {
    pub theme: ThemeMode,
    /// Which of `FONTS` the interface is in.
    pub font: usize,
    /// None: use the desktop's accent colour (falls back to Tabula violet).
    pub accent: Option<u32>,
    /// Title bar in the accent colour (true) or neutral (false).
    pub accent_title: bool,
    /// Gridline colour (None: theme default).
    pub gridlines: Option<u32>,
    /// In dark mode, keep the sheet itself white (as Excel does by default).
    pub light_sheet_in_dark: bool,
    /// Quick Access Toolbar commands, in order.
    pub qat: Vec<String>,
    /// The lines of buttons at the top of the right-click menu.
    pub menu_tools: super::menu_tools::Lines,
    /// Open maximised (true), or at the size and position Tabula had when it was last closed.
    pub start_maximised: bool,
    /// The window when Tabula was last closed.
    pub window: Option<WindowGeom>,
    /// When typing into a cell with no formatting of its own, copy this much of the formatting
    /// of the cell above (0 off, 1 all, 2 font, 3 borders and shading, 4 font, borders and
    /// shading, 5 number format).
    pub format_above: u8,
    /// Rows of text the formula bar shows (1 to 10).
    pub fbar_rows: u8,
    /// New spreadsheets have their cells aligned to the top rather than the bottom.
    pub new_top: bool,
    /// Saving by itself: 0 off, 1 at one of the set intervals, 2 at the interval chosen by the user.
    pub autosave: u8,
    /// Which of the two (1 or 2) the switch in the title bar turns on: the last one used.
    pub autosave_last: u8,
    /// The set interval and the user's own, in minutes.
    pub autosave_every: u32,
    pub autosave_own: u32,
    /// Colour palettes always show the extended colours (More Colours) underneath.
    pub more_colours: bool,
    /// The prompt and list of functions while a formula is typed.
    pub formula_help: bool,
    /// Offer Flash Fill while typing.
    pub flash_fill: bool,
    /// Explain an error when its cell is selected.
    pub error_help: bool,
    /// The tracker goes to each step on the sheet by itself.
    pub track_follow: bool,
    /// Focus Cell: the selected cell's row and column are highlighted, always or with Find.
    pub focus_cell: bool,
    pub focus_find: bool,
    /// Which of `datatools::FOCUS`.
    pub focus_colour: usize,
    /// Automatic conversions that are stopped, a bit for each of `convert::KINDS`.
    pub stopped: u32,
}

/// The main window's place on screen (physical pixels), kept between sessions.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct WindowGeom {
    pub x: i32,
    pub y: i32,
    pub w: u32,
    pub h: u32,
    pub maximised: bool,
}

impl Default for Settings {
    fn default() -> Self {
        Settings { theme: ThemeMode::System, font: 0, accent: Some(ACCENTS[0].1), accent_title: true, gridlines: None, light_sheet_in_dark: false, menu_tools: super::menu_tools::default_lines(), qat: super::qat::QAT_DEFAULT.iter().map(|s| s.to_string()).collect(), start_maximised: false, window: None, format_above: 0, fbar_rows: 1, new_top: false, autosave: 0, autosave_last: 1, autosave_every: 5, autosave_own: 3, more_colours: false, formula_help: true, flash_fill: true, error_help: true, track_follow: false, focus_cell: false, focus_find: true, focus_colour: 0, stopped: 0 }
    }
}

fn path() -> std::path::PathBuf {
    super::config_dir().join("settings")
}

fn hex(s: &str) -> Option<u32> {
    u32::from_str_radix(s.trim().trim_start_matches('#'), 16).ok().filter(|v| *v <= 0xFFFFFF)
}

impl Settings {
    pub fn font_family(&self) -> &'static str {
        FONTS[self.font.min(FONTS.len() - 1)].1
    }

    /// How long changes wait before they're saved, if they are.
    pub fn autosave_minutes(&self) -> Option<u32> {
        match self.autosave {
            1 => Some(self.autosave_every),
            2 => Some(self.autosave_own),
            _ => None,
        }
    }

    /// Sets how the intervals are chosen (or off), remembering the choice for the switch.
    pub fn set_autosave(&mut self, mode: u8) {
        self.autosave = mode.min(2);
        if self.autosave > 0 {
            self.autosave_last = self.autosave;
        }
    }

    pub fn load() -> Settings {
        let mut s = Settings::default();
        let Ok(text) = std::fs::read_to_string(path()) else { return s };
        for line in text.lines() {
            let Some((k, v)) = line.split_once('=') else { continue };
            let v = v.trim();
            match k.trim() {
                "theme" => {
                    s.theme = match v {
                        "light" => ThemeMode::Light,
                        "dark" => ThemeMode::Dark,
                        _ => ThemeMode::System,
                    }
                }
                "font" => s.font = FONTS.iter().position(|f| f.1 == v).unwrap_or(0),
                "accent" => s.accent = if v == "desktop" { None } else { hex(v).or(s.accent) },
                "title" => s.accent_title = v != "neutral",
                "gridlines" => s.gridlines = if v == "default" { None } else { hex(v) },
                "sheet_in_dark" => s.light_sheet_in_dark = v == "light",
                "autosave" => {
                    s.set_autosave(match v {
                        "set" => 1,
                        "own" => 2,
                        _ => 0,
                    })
                }
                "autosave_last" => s.autosave_last = if v == "own" { 2 } else { 1 },
                "autosave_minutes" => s.autosave_every = v.parse().ok().filter(|m| super::protect_ui::INTERVALS.contains(m)).unwrap_or(5),
                "autosave_own_minutes" => s.autosave_own = v.parse().unwrap_or(3).clamp(1, 1440),
                "new_align" => s.new_top = v == "top",
                "more_colours" => s.more_colours = v == "always",
                "formula_help" => s.formula_help = v != "off",
                "flash_fill" => s.flash_fill = v != "off",
                "error_help" => s.error_help = v != "off",
                "track_follow" => s.track_follow = v == "on",
                "focus_cell" => s.focus_cell = v == "on",
                "focus_find" => s.focus_find = v != "off",
                "focus_colour" => s.focus_colour = super::datatools::FOCUS.iter().position(|f| f.0 == v).unwrap_or(0),
                "stop_converting" => s.stopped = v.split(',').filter_map(|k| tabula::convert::KINDS.iter().position(|x| x.key == k.trim())).fold(0, |a, i| a | 1 << i),
                "startup" => s.start_maximised = v == "maximised",
                "format_above" => {
                    s.format_above = match v {
                        "all" => 1,
                        "font" => 2,
                        "borders" => 3,
                        "font-borders" => 4,
                        "number" => 5,
                        _ => 0,
                    }
                }
                "formula_bar_rows" => s.fbar_rows = v.parse::<u8>().unwrap_or(1).clamp(1, 10),
                "window" => {
                    let p: Vec<&str> = v.split(',').map(|x| x.trim()).collect();
                    if p.len() == 5 {
                        if let (Ok(x), Ok(y), Ok(w), Ok(h)) = (p[0].parse(), p[1].parse(), p[2].parse(), p[3].parse()) {
                            s.window = Some(WindowGeom { x, y, w, h, maximised: p[4] == "max" });
                        }
                    }
                }
                "menu_tools" => s.menu_tools = super::menu_tools::parse(v),
                "qat" => s.qat = v.split(',').map(|c| c.trim().to_string()).filter(|c| super::qat::qat_info(c).is_some()).collect(),
                _ => {}
            }
        }
        s
    }

    pub fn save(&self) {
        let text = format!(
            "# Tabula settings\ntheme={}\nfont={}\naccent={}\ntitle={}\ngridlines={}\nsheet_in_dark={}\nqat={}\nstartup={}\nformat_above={}\nformula_bar_rows={}\nnew_align={}\nautosave={}\nautosave_last={}\nautosave_minutes={}\nautosave_own_minutes={}\nmore_colours={}\nformula_help={}\nflash_fill={}\nerror_help={}\ntrack_follow={}\n{}",
            match self.theme {
                ThemeMode::System => "system",
                ThemeMode::Light => "light",
                ThemeMode::Dark => "dark",
            },
            self.font_family(),
            self.accent.map(|c| format!("#{:06x}", c)).unwrap_or_else(|| "desktop".into()),
            if self.accent_title { "accent" } else { "neutral" },
            self.gridlines.map(|c| format!("#{:06x}", c)).unwrap_or_else(|| "default".into()),
            if self.light_sheet_in_dark { "light" } else { "dark" },
            self.qat.join(","),
            if self.start_maximised { "maximised" } else { "last" },
            ["off", "all", "font", "borders", "font-borders", "number"][self.format_above.min(5) as usize],
            self.fbar_rows.clamp(1, 10),
            if self.new_top { "top" } else { "bottom" },
            ["off", "set", "own"][self.autosave.min(2) as usize],
            if self.autosave_last == 2 { "own" } else { "set" },
            self.autosave_every,
            self.autosave_own,
            if self.more_colours { "always" } else { "ask" },
            if self.formula_help { "on" } else { "off" },
            if self.flash_fill { "on" } else { "off" },
            if self.error_help { "on" } else { "off" },
            if self.track_follow { "on" } else { "off" },
            self.window.map(|g| format!("window={},{},{},{},{}\n", g.x, g.y, g.w, g.h, if g.maximised { "max" } else { "normal" })).unwrap_or_default()
        );
        let on = |b: bool| if b { "on" } else { "off" };
        let stopped: Vec<&str> = tabula::convert::KINDS.iter().enumerate().filter(|(i, _)| self.stopped >> i & 1 == 1).map(|(_, k)| k.key).collect();
        let text = format!("{}focus_cell={}\nfocus_find={}\nfocus_colour={}\nstop_converting={}\nmenu_tools={}\n", text, on(self.focus_cell), on(self.focus_find), super::datatools::FOCUS[self.focus_colour.min(super::datatools::FOCUS.len() - 1)].0, stopped.join(","), super::menu_tools::text(&self.menu_tools));
        let _ = std::fs::create_dir_all(super::config_dir());
        let _ = std::fs::write(path(), text);
    }
}

// ---------------------------------------------------------------------------
// The desktop's preferences
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Desktop {
    pub dark: Option<bool>,
    pub accent: Option<u32>,
}

fn luminance(c: u32) -> f32 {
    let (r, g, b) = (((c >> 16) & 255) as f32, ((c >> 8) & 255) as f32, (c & 255) as f32);
    0.2126 * r + 0.7152 * g + 0.0722 * b
}

fn parse_rgb(v: &str) -> Option<u32> {
    let p: Vec<u32> = v.split(',').filter_map(|x| x.trim().parse().ok()).collect();
    (p.len() >= 3).then(|| (p[0].min(255) << 16) | (p[1].min(255) << 8) | p[2].min(255))
}

/// KDE Plasma: ~/.config/kdeglobals
fn kde() -> Desktop {
    let home = std::env::var("HOME").unwrap_or_default();
    let base = std::env::var("XDG_CONFIG_HOME").unwrap_or_else(|_| format!("{}/.config", home));
    let Ok(text) = std::fs::read_to_string(format!("{}/kdeglobals", base)) else { return Desktop::default() };
    let mut section = String::new();
    let mut d = Desktop::default();
    let mut sel = None;
    for line in text.lines() {
        let l = line.trim();
        if l.starts_with('[') {
            section = l.to_string();
            continue;
        }
        let Some((k, v)) = l.split_once('=') else { continue };
        match (section.as_str(), k.trim()) {
            ("[Colors:Window]", "BackgroundNormal") => d.dark = parse_rgb(v).map(|c| luminance(c) < 128.0),
            ("[General]", "AccentColor") => d.accent = parse_rgb(v),
            ("[Colors:Selection]", "BackgroundNormal") => sel = parse_rgb(v),
            ("[General]", "ColorScheme") if d.dark.is_none() => d.dark = Some(v.to_lowercase().contains("dark")),
            _ => {}
        }
    }
    d.accent = d.accent.or(sel);
    d
}

/// The XDG desktop portal's colour-scheme (1 = dark, 2 = light) and accent colour.
fn portal() -> Desktop {
    let read = |ns: &str, key: &str| -> Option<String> {
        let o = Command::new("dbus-send")
            .args(["--session", "--print-reply=literal", "--reply-timeout=500", "--dest=org.freedesktop.portal.Desktop", "/org/freedesktop/portal/desktop", "org.freedesktop.portal.Settings.ReadOne", &format!("string:{}", ns), &format!("string:{}", key)])
            .output()
            .ok()?;
        o.status.success().then(|| String::from_utf8_lossy(&o.stdout).to_string())
    };
    let mut d = Desktop::default();
    if let Some(out) = read("org.freedesktop.appearance", "color-scheme") {
        if let Some(n) = out.split_whitespace().last().and_then(|x| x.parse::<u32>().ok()) {
            d.dark = match n {
                1 => Some(true),
                2 => Some(false),
                _ => None,
            };
        }
    }
    if let Some(out) = read("org.freedesktop.appearance", "accent-color") {
        // "variant struct { double 0.2 double 0.4 double 0.8 }"
        let v: Vec<f64> = out.split_whitespace().filter_map(|x| x.parse::<f64>().ok()).collect();
        if v.len() >= 3 && v.iter().take(3).all(|x| (0.0..=1.0).contains(x)) {
            let c = |x: f64| ((x * 255.0).round() as u32).min(255);
            d.accent = Some((c(v[0]) << 16) | (c(v[1]) << 8) | c(v[2]));
        }
    }
    d
}

/// GNOME's own setting (older versions without the portal key).
fn gnome() -> Desktop {
    let o = Command::new("gsettings").args(["get", "org.gnome.desktop.interface", "color-scheme"]).output();
    let dark = o.ok().filter(|o| o.status.success()).map(|o| String::from_utf8_lossy(&o.stdout).contains("dark"));
    Desktop { dark, accent: None }
}

/// What the desktop asks for: KDE first (its file is quick to read), then the portal, GNOME
/// and the GTK_THEME variable.
pub fn desktop() -> Desktop {
    let session = std::env::var("XDG_CURRENT_DESKTOP").unwrap_or_default().to_lowercase();
    let mut d = if session.contains("kde") { kde() } else { Desktop::default() };
    if d.dark.is_none() || d.accent.is_none() {
        let p = portal();
        d.dark = d.dark.or(p.dark);
        d.accent = d.accent.or(p.accent);
    }
    if d.dark.is_none() && session.contains("gnome") {
        d.dark = gnome().dark;
    }
    if d.dark.is_none() {
        if let Ok(t) = std::env::var("GTK_THEME") {
            d.dark = Some(t.to_lowercase().contains("dark"));
        }
    }
    if d.dark.is_none() && !session.contains("kde") {
        let k = kde();
        d.dark = k.dark;
        d.accent = d.accent.or(k.accent);
    }
    d
}

// ---------------------------------------------------------------------------
// Colours
// ---------------------------------------------------------------------------

pub fn mix(a: u32, b: u32, t: f32) -> u32 {
    let ch = |s: u32| -> (f32, f32) { (((a >> s) & 255) as f32, ((b >> s) & 255) as f32) };
    let m = |s: u32| -> u32 {
        let (x, y) = ch(s);
        ((x + (y - x) * t).round().clamp(0.0, 255.0) as u32) << s
    };
    m(16) | m(8) | m(0)
}

fn col(c: u32) -> slint::Color {
    slint::Color::from_rgb_u8((c >> 16) as u8, (c >> 8) as u8, c as u8)
}

fn cola(c: u32, a: u8) -> slint::Color {
    slint::Color::from_argb_u8(a, (c >> 16) as u8, (c >> 8) as u8, c as u8)
}

/// Black or white, whichever reads better on `bg`.
pub fn contrast_text(bg: u32) -> u32 {
    if luminance(bg) > 150.0 { 0x1A1A1A } else { 0xFFFFFF }
}

/// A lighter shade of a colour too dark to read on a dark sheet; others as they are.
pub fn lift(c: u32) -> u32 {
    if luminance(c) < 38.0 { tabula::io::xlsx_styles::apply_tint(c, 0.5) } else { c }
}

/// The colours for the cells, which Rust draws itself.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct SheetColours {
    pub dark: bool,
    pub text: u32,
    pub bg: u32,
}

impl Default for SheetColours {
    fn default() -> Self {
        SheetColours { dark: false, text: 0x000000, bg: 0xFFFFFF }
    }
}

impl App {
    /// A new, empty workbook, set up as the settings say.
    pub fn new_workbook(&self) -> tabula::workbook::Workbook {
        let mut wb = tabula::workbook::Workbook::new();
        if self.settings.new_top {
            wb.set_default_style(tabula::workbook::Style { v_align: tabula::workbook::VAlign::Top, ..wb.style(0).clone() });
        }
        wb
    }

    /// Whether the interface is dark, given the setting and the desktop.
    pub fn effective_dark(&self) -> bool {
        match self.settings.theme {
            ThemeMode::Light => false,
            ThemeMode::Dark => true,
            ThemeMode::System => self.desktop.dark.unwrap_or(false),
        }
    }

    /// Work out every theme colour and hand them to the interface.
    pub fn apply_theme(&mut self) {
        tabula::convert::set_stopped(self.settings.stopped);
        let dark = self.effective_dark();
        let accent = self.settings.accent.or(self.desktop.accent).unwrap_or(ACCENTS[0].1);
        // keep the accent readable on the background
        let accent = if dark && luminance(accent) < 70.0 { mix(accent, 0xFFFFFF, 0.35) } else { accent };
        let ui = self.ui();
        let t = ui.global::<Theme>();
        t.set_dark(dark);
        t.set_font(self.settings.font_family().into());
        t.set_brand(col(accent));
        if dark {
            let bg = 0x1F1F23;
            let panel = 0x2B2B30;
            t.set_brand_dark(col(mix(accent, 0xFFFFFF, 0.45)));
            t.set_brand_light(col(mix(accent, panel, 0.75)));
            t.set_title_bg(col(if self.settings.accent_title { mix(accent, 0x000000, 0.35) } else { 0x18181B }));
            t.set_title_text(col(0xF2F2F2));
            t.set_ribbon_bg(col(0x252529));
            t.set_tabs_bg(col(0x252529));
            t.set_border(col(0x45454D));
            t.set_header_bg(col(0x2A2A2F));
            t.set_header_sel(col(mix(accent, 0x2A2A2F, 0.55)));
            t.set_header_text(col(0xC8C8D0));
            t.set_text(col(0xE8E8EC));
            t.set_muted(col(0xA0A0AA));
            t.set_hover(col(mix(accent, panel, 0.78)));
            t.set_pressed(col(mix(accent, panel, 0.6)));
            t.set_sel_fill(cola(accent, 0x40));
            t.set_panel(col(panel));
            t.set_panel_alt(col(0x323238));
            t.set_dialog_title(col(mix(accent, panel, 0.68)));
            t.set_freeze_line(col(0x7A7A84));
            t.set_scroll_bg(col(0x26262B));
            let light_sheet = self.settings.light_sheet_in_dark;
            t.set_cell_bg(col(if light_sheet { 0xFFFFFF } else { bg }));
            t.set_grid_line(col(self.settings.gridlines.unwrap_or(if light_sheet { 0xD9D9DE } else { 0x3A3A41 })));
            self.sheet_colours = if light_sheet { SheetColours::default() } else { SheetColours { dark: true, text: 0xE6E6EA, bg } };
        } else {
            t.set_brand_dark(col(mix(accent, 0x000000, 0.3)));
            t.set_brand_light(col(mix(accent, 0xFFFFFF, 0.87)));
            t.set_title_bg(col(if self.settings.accent_title { mix(accent, 0x000000, 0.25) } else { 0xECECF0 }));
            t.set_title_text(col(if self.settings.accent_title { 0xFFFFFF } else { 0x242424 }));
            t.set_ribbon_bg(col(0xF7F7F9));
            t.set_tabs_bg(col(0xF7F7F9));
            t.set_border(col(0xD6D6DC));
            t.set_header_bg(col(0xF3F3F6));
            t.set_header_sel(col(mix(accent, 0xFFFFFF, 0.78)));
            t.set_header_text(col(0x44444C));
            t.set_text(col(0x242424));
            t.set_muted(col(0x6B6B73));
            t.set_hover(col(mix(accent, 0xFFFFFF, 0.88)));
            t.set_pressed(col(mix(accent, 0xFFFFFF, 0.76)));
            t.set_sel_fill(cola(accent, 0x1F));
            t.set_panel(col(0xFFFFFF));
            t.set_panel_alt(col(0xFAFAFC));
            t.set_dialog_title(col(mix(accent, 0xFFFFFF, 0.82)));
            t.set_freeze_line(col(0x9B9BA3));
            t.set_scroll_bg(col(0xF1F1F4));
            t.set_cell_bg(col(0xFFFFFF));
            t.set_grid_line(col(self.settings.gridlines.unwrap_or(0xE1E1E6)));
            self.sheet_colours = SheetColours::default();
        }
    }

    /// Focus Cell's colour, let through to what's under it (more strongly on a dark sheet, where
    /// the same tint is hardly seen).
    pub fn focus_tint(&self) -> slint::Color {
        let c = super::datatools::FOCUS[self.settings.focus_colour.min(super::datatools::FOCUS.len() - 1)].1;
        cola(c, if self.sheet_colours.dark { 0x48 } else { 0x40 })
    }

    /// Re-read the desktop's preferences (called on a timer while following the desktop).
    pub fn poll_desktop(&mut self) -> bool {
        let follows = self.settings.theme == ThemeMode::System || self.settings.accent.is_none();
        if !follows {
            return false;
        }
        let d = desktop();
        if d != self.desktop {
            self.desktop = d;
            self.apply_theme();
            return true;
        }
        false
    }

    // -----------------------------------------------------------------------
    // The Options dialog
    // -----------------------------------------------------------------------

    pub fn open_settings(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let s = &self.settings;
        d.set_set_theme(match s.theme {
            ThemeMode::System => 0,
            ThemeMode::Light => 1,
            ThemeMode::Dark => 2,
        });
        d.set_set_font_names(ModelRc::new(VecModel::from(FONTS.iter().map(|f| SharedString::from(f.0)).collect::<Vec<_>>())));
        d.set_set_font(s.font as i32);
        let mut names: Vec<SharedString> = vec!["Desktop accent colour".into()];
        names.extend(ACCENTS.iter().map(|a| SharedString::from(a.0)));
        names.push("Custom…".into());
        d.set_set_accent_names(ModelRc::new(VecModel::from(names)));
        let swatches: Vec<slint::Color> = std::iter::once(col(self.desktop.accent.unwrap_or(ACCENTS[0].1))).chain(ACCENTS.iter().map(|a| col(a.1))).collect();
        d.set_set_accent_swatches(ModelRc::new(VecModel::from(swatches)));
        let idx = match s.accent {
            None => 0,
            Some(c) => ACCENTS.iter().position(|a| a.1 == c).map(|i| i + 1).unwrap_or(ACCENTS.len() + 1),
        };
        d.set_set_accent(idx as i32);
        d.set_set_custom(format!("#{:06X}", s.accent.unwrap_or(ACCENTS[0].1)).into());
        d.set_set_title_accent(s.accent_title);
        d.set_set_grid(match s.gridlines {
            None => 0,
            Some(0xEDEDF0) => 1,
            Some(0xB8B8C0) => 2,
            Some(_) => 3,
        });
        d.set_set_grid_custom(format!("#{:06X}", s.gridlines.unwrap_or(0xE1E1E6)).into());
        d.set_set_light_sheet(s.light_sheet_in_dark);
        d.set_set_desktop(
            format!(
                "Desktop: {}{}",
                match self.desktop.dark {
                    Some(true) => "dark",
                    Some(false) => "light",
                    None => "not detected (using light)",
                },
                if self.desktop.accent.is_some() { ", accent colour found" } else { "" }
            )
            .into(),
        );
        d.set_set_start_max(self.settings.start_maximised);
        d.set_set_new_top(self.settings.new_top);
        d.set_set_more_colours(self.settings.more_colours);
        d.set_set_formula_help(self.settings.formula_help);
        d.set_set_flash_fill(self.settings.flash_fill);
        d.set_set_error_help(self.settings.error_help);
        d.set_set_track_follow(self.settings.track_follow);
        d.set_set_focus(self.settings.focus_cell);
        d.set_set_focus_find(self.settings.focus_find);
        d.set_set_focus_colour(self.settings.focus_colour as i32);
        d.set_set_focus_swatches(ModelRc::new(VecModel::from(super::datatools::FOCUS.iter().map(|f| col(f.1)).collect::<Vec<_>>())));
        d.set_set_focus_names(ModelRc::new(VecModel::from(super::datatools::FOCUS.iter().map(|f| SharedString::from(f.0)).collect::<Vec<_>>())));
        self.show_conversions();
        d.set_as_mode(self.settings.autosave as i32);
        d.set_as_set(super::protect_ui::INTERVALS.iter().position(|m| *m == self.settings.autosave_every).unwrap_or(2) as i32);
        d.set_as_own(self.settings.autosave_own as i32);
        d.set_set_fmt_above(self.settings.format_above > 0);
        d.set_set_fmt_above_kind(self.settings.format_above.max(1) as i32 - 1);
        self.settings_before = Some(self.settings.clone());
        self.set_dialog("settings");
    }

    /// Read the dialog into the settings and show the result straight away.
    pub fn settings_from_dialog(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let mut s = self.settings.clone();
        s.theme = match d.get_set_theme() {
            1 => ThemeMode::Light,
            2 => ThemeMode::Dark,
            _ => ThemeMode::System,
        };
        s.font = (d.get_set_font().max(0) as usize).min(FONTS.len() - 1);
        let i = d.get_set_accent().max(0) as usize;
        s.accent = if i == 0 {
            None
        } else if i <= ACCENTS.len() {
            Some(ACCENTS[i - 1].1)
        } else {
            hex(&d.get_set_custom()).or(s.accent)
        };
        s.accent_title = d.get_set_title_accent();
        s.gridlines = match d.get_set_grid() {
            0 => None,
            1 => Some(0xEDEDF0),
            2 => Some(0xB8B8C0),
            _ => hex(&d.get_set_grid_custom()),
        };
        s.light_sheet_in_dark = d.get_set_light_sheet();
        s.start_maximised = d.get_set_start_max();
        s.new_top = d.get_set_new_top();
        s.more_colours = d.get_set_more_colours();
        s.formula_help = d.get_set_formula_help();
        s.flash_fill = d.get_set_flash_fill();
        s.error_help = d.get_set_error_help();
        s.track_follow = d.get_set_track_follow();
        s.focus_cell = d.get_set_focus();
        s.focus_find = d.get_set_focus_find();
        s.focus_colour = (d.get_set_focus_colour().max(0) as usize).min(super::datatools::FOCUS.len() - 1);
        s.set_autosave(d.get_as_mode().clamp(0, 2) as u8);
        s.autosave_every = super::protect_ui::INTERVALS[(d.get_as_set().max(0) as usize).min(super::protect_ui::INTERVALS.len() - 1)];
        s.autosave_own = d.get_as_own().clamp(1, 1440) as u32;
        s.format_above = if d.get_set_fmt_above() { (d.get_set_fmt_above_kind().clamp(0, 4) + 1) as u8 } else { 0 };
        if s.theme == ThemeMode::System || s.accent.is_none() {
            self.desktop = desktop();
        }
        self.settings = s;
        self.apply_theme();
    }

    /// The list of automatic conversions, ticked where they aren't stopped.
    fn show_conversions(&self) {
        let ui = self.ui();
        let v: Vec<crate::CheckItemVM> = tabula::convert::KINDS.iter().enumerate().map(|(i, k)| crate::CheckItemVM { label: k.label.into(), key: k.example.into(), checked: self.settings.stopped >> i & 1 == 0 }).collect();
        ui.global::<Dlg>().set_set_conv(ModelRc::new(VecModel::from(v)));
    }

    pub fn settings_command(&mut self, cmd: &str) -> bool {
        match cmd {
            "set-conv-all" | "set-conv-none" => {
                self.settings.stopped = if cmd == "set-conv-all" { 0 } else { (1 << tabula::convert::KINDS.len()) - 1 };
                self.apply_theme();
                self.show_conversions();
            }
            c if c.starts_with("set-conv:") => {
                if let Ok(i) = c[9..].parse::<u32>() {
                    self.settings.stopped ^= 1 << i;
                    self.apply_theme();
                    self.show_conversions();
                }
            }
            "options" | "settings" => self.open_settings(),
            "set-changed" => {
                self.settings_from_dialog();
                self.refresh();
            }
            "set-ok" => {
                self.settings_from_dialog();
                self.settings.save();
                self.settings_before = None;
                let ui = self.ui();
                ui.global::<crate::State>().set_dialog("".into());
                self.focus_grid();
                self.refresh();
            }
            "set-cancel" => {
                if let Some(prev) = self.settings_before.take() {
                    self.settings = prev;
                    self.push_qat();
                    self.apply_theme();
                }
                let ui = self.ui();
                ui.global::<crate::State>().set_dialog("".into());
                self.focus_grid();
                self.refresh();
            }
            "set-reset" => {
                self.settings = Settings::default();
                self.desktop = desktop();
                self.push_qat();
                self.apply_theme();
                self.open_settings_keep();
                self.refresh();
            }
            _ => return false,
        }
        true
    }

    fn open_settings_keep(&mut self) {
        let before = self.settings_before.clone();
        self.open_settings();
        self.settings_before = before;
    }
}

impl App {
    /// Puts the main window where the settings say, before it's shown: maximised, or at the
    /// size and position it had when Tabula was last closed.
    pub fn place_window(&self) {
        let ui = self.ui();
        let w = ui.window();
        if self.settings.start_maximised {
            w.set_maximized(true);
            return;
        }
        if let Some(g) = self.settings.window {
            if g.w >= 400 && g.h >= 300 {
                w.set_size(slint::PhysicalSize::new(g.w, g.h));
                // a window wholly off screen (a monitor since unplugged) is left to the desktop
                if g.x > -10_000 && g.y > -10_000 && g.x < 20_000 && g.y < 20_000 {
                    w.set_position(slint::PhysicalPosition::new(g.x, g.y));
                }
            }
            if g.maximised {
                w.set_maximized(true);
                // setting the size first can undo a maximise asked for before the window
                // exists, so ask again once it's on screen
                let weak = ui.as_weak();
                let tries = std::rc::Rc::new(std::cell::Cell::new(0));
                let timer = std::rc::Rc::new(slint::Timer::default());
                let t2 = timer.clone();
                timer.start(slint::TimerMode::Repeated, std::time::Duration::from_millis(200), move || {
                    tries.set(tries.get() + 1);
                    let Some(ui) = weak.upgrade() else { return };
                    if ui.window().is_maximized() || tries.get() > 10 {
                        t2.stop();
                        return;
                    }
                    use slint::winit_030::WinitWindowAccessor;
                    let _ = ui.window().with_winit_window(|w| w.set_maximized(true));
                });
                // the timer keeps itself alive until it has stopped
                std::mem::forget(timer);
            }
        }
    }

    /// Notes the window's size and position as Tabula closes.
    pub fn remember_window(&mut self) {
        let geom = {
            let ui = self.ui();
            let w = ui.window();
            let maximised = w.is_maximized();
            let (size, pos) = (w.size(), w.position());
            match (maximised, self.settings.window) {
                // maximised: keep the size it had before, to come back to when un-maximised
                (true, Some(prev)) => WindowGeom { maximised: true, ..prev },
                _ => WindowGeom { x: pos.x, y: pos.y, w: size.width, h: size.height, maximised },
            }
        };
        if geom.w >= 200 && geom.h >= 150 {
            self.settings.window = Some(geom);
            self.settings.save();
        }
    }
}
