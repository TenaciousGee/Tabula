// Copyright (C) 2026-2027 Gary Belcher
// SPDX-License-Identifier: GPL-3.0-only

pub mod cell_styles;
pub mod cf_icons;
pub mod progress;
pub mod protect;
pub mod sheetcopy;
pub mod slicer;
pub mod calcprogress;
pub mod htmlclip;
pub mod address;
pub mod cellstore;
pub mod errhelp;
pub mod flash;
pub mod formula;
pub mod fuzzy;
pub mod convert;
pub mod import;
pub mod bloat;
pub mod numfmt;
pub mod carry;
pub mod crypt;
pub mod names;
pub mod weblinks;
pub mod tables;
pub mod trace;
pub mod value;
pub mod workbook;
pub mod io;
pub mod ops;
pub mod condfmt;
pub mod fill;
pub mod chart;
pub mod pivot;
pub mod pivot_calc;
pub mod links;
pub mod validation;
pub mod fonts;
pub mod pdf;
pub mod pdfread;
pub mod print;

/// Timing output on stderr when TABULA_PROFILE is set.
pub fn profiling() -> bool {
    static ON: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *ON.get_or_init(|| std::env::var("TABULA_PROFILE").is_ok())
}
