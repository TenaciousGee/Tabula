pub mod progress;
pub mod htmlclip;
pub mod address;
pub mod cellstore;
pub mod formula;
pub mod numfmt;
pub mod value;
pub mod workbook;
pub mod io;
pub mod ops;
pub mod condfmt;
pub mod fill;
pub mod chart;
pub mod pivot;
pub mod links;
pub mod validation;
pub mod fonts;
pub mod pdf;
pub mod print;

/// Timing output on stderr when TABULA_PROFILE is set.
pub fn profiling() -> bool {
    static ON: std::sync::OnceLock<bool> = std::sync::OnceLock::new();
    *ON.get_or_init(|| std::env::var("TABULA_PROFILE").is_ok())
}
