//! Files protected with a password: read however they were encrypted, and written so that others can.
use std::path::{Path, PathBuf};
use tabula::crypt::{NEEDED, WRONG, unlock};
use tabula::io::{open, open_with, save};
use tabula::value::Value;
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-pw-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

#[test]
fn files_from_excel() {
    for (f, p) in [("example_password.xlsx", "Password1234_"), ("ecma376agile_sha1_password.xlsx", "Password1234_"), ("rc4cryptoapi_password.xls", "Password1234_"), ("xor_password_123456789012345.xls", "123456789012345")] {
        let f = data(f);
        assert_eq!(open(&f).err().as_deref(), Some(NEEDED), "{}", f.display());
        assert_eq!(open_with(&f, Some("password1234_")).err().as_deref(), Some(WRONG), "{}", f.display());
        let wb = open_with(&f, Some(p)).unwrap_or_else(|e| panic!("{}: {}", f.display(), e));
        assert_eq!(wb.password.as_deref(), Some(p));
        assert_eq!(wb.path.as_deref(), Some(&*f));
        if f.ends_with("xor_password_123456789012345.xls") {
            assert_eq!((wb.sheets[0].name.as_str(), wb.sheets[0].value(419, 0), wb.sheets[0].cells.len()), ("420", Value::Number(420.0), 420 * 26));
            continue;
        }
        let text: usize = wb.sheets.iter().flat_map(|s| s.cells.values()).filter(|c| matches!(&c.value, Value::Text(t) if t.chars().all(|c| !c.is_control()))).count();
        assert!(text > 0, "{}: {} cells of text", f.display(), text);
        assert!(wb.lost.iter().all(|l| !l.contains("formatting")), "{:?}", wb.lost);
    }
    // Excel 2007's kind (this one's a document, but it's wrapped up the same way)
    let (b, _) = unlock(&data_as_xlsx("ecma376standard_password.docx"), "xlsx", Some("Password1234_")).unwrap().unwrap();
    assert!(b == std::fs::read(data("ecma376standard_password_plain.docx")).unwrap());
}

fn data_as_xlsx(n: &str) -> PathBuf {
    let p = temp("standard.xlsx");
    std::fs::copy(data(n), &p).unwrap();
    p
}

#[test]
fn files_from_libreoffice() {
    for f in ["password_lo.xlsx", "password_lo.xls", "password_lo_11.ods", "password_lo_latest.ods", "password_lo_gcm.ods"] {
        assert_eq!(open(&data(f)).err().as_deref(), Some(NEEDED), "{}", f);
        assert_eq!(open_with(&data(f), Some("Password1")).err().as_deref(), Some(WRONG), "{}", f);
        let wb = open_with(&data(f), Some("Pässword1")).unwrap_or_else(|e| panic!("{}: {}", f, e));
        let s = &wb.sheets[0];
        assert_eq!((s.value(0, 0), s.value(2, 1)), (Value::Text("Secret figures".into()), Value::Number(85.0)), "{}", f);
        assert_eq!(s.value(299, 3), Value::Text("Row number 299 with some words".into()), "{}", f);
    }
}

fn sample() -> Workbook {
    let mut wb = Workbook::new();
    for r in 0..3000 {
        wb.set_input(0, r, 0, &format!("Private text {}", r));
        wb.set_input(0, r, 1, &format!("=ROW()*{}", r));
    }
    wb.sheets.push(Sheet::new("Second"));
    wb.set_input(1, 4, 4, "£ 日本");
    wb.recalc();
    wb.password = Some("Tés† 12".into());
    wb
}

#[test]
fn saved_opened_and_taken_off() {
    let mut a = sample();
    for ext in ["xlsx", "xls", "ods"] {
        a.password = Some("Tés† 12".into());
        let p = temp(&format!("locked.{}", ext));
        save(&a, &p).unwrap();
        let raw = std::fs::read(&p).unwrap();
        for w in [&b"Private"[..], b"P\0r\0i\0v\0", b"Second"] {
            assert!(!raw.windows(w.len()).any(|x| x == w), "{}: {:?} can be read", ext, w);
        }
        assert_eq!(open(&p).err().as_deref(), Some(NEEDED), "{}", ext);
        assert_eq!(open_with(&p, Some("Tes† 12")).err().as_deref(), Some(WRONG), "{}", ext);
        let mut b = open_with(&p, Some("Tés† 12")).unwrap();
        assert_eq!(b.sheets[0].cells.len(), 6000, "{}", ext);
        assert_eq!(b.sheets[0].value(2999, 1), Value::Number(3000.0 * 2999.0), "{}", ext);
        assert_eq!(b.sheets[1].value(4, 4), Value::Text("£ 日本".into()), "{}", ext);
        b.password = None;
        save(&b, &p).unwrap();
        assert_eq!(open(&p).unwrap().sheets[1].value(4, 4), Value::Text("£ 日本".into()), "{}", ext);
    }
    // a change to the encrypted part is noticed
    a.password = Some("x".into());
    let p = temp("changed.xlsx");
    save(&a, &p).unwrap();
    let mut b = std::fs::read(&p).unwrap();
    let n = b.len() / 2;
    b[n] ^= 1;
    std::fs::write(&p, b).unwrap();
    assert!(open_with(&p, Some("x")).err().unwrap().contains("damaged"));
}

#[test]
fn too_long_for_xls() {
    let mut a = sample();
    a.password = Some("1234567890123456".into());
    assert!(save(&a, &temp("long.xls")).unwrap_err().contains("15"));
    assert!(!temp("long.xls").exists());
    save(&a, &temp("long.xlsx")).unwrap();
}

#[test]
fn a_save_that_fails_leaves_the_file_there() {
    use std::os::unix::fs::{MetadataExt, PermissionsExt, symlink};
    let a = Workbook::new();
    let (p, l) = (temp("real.xlsx"), temp("link.xlsx"));
    save(&a, &p).unwrap();
    std::fs::set_permissions(&p, std::fs::Permissions::from_mode(0o640)).unwrap();
    let _ = std::fs::remove_file(&l);
    symlink(&p, &l).unwrap();
    save(&a, &l).unwrap();
    assert!(std::fs::symlink_metadata(&l).unwrap().is_symlink());
    assert_eq!(std::fs::metadata(&p).unwrap().mode() & 0o777, 0o640);
    let before = std::fs::read(&p).unwrap();
    let q = p.with_extension("xyz");
    std::fs::copy(&p, &q).unwrap();
    assert!(save(&a, &q).is_err());
    assert!(std::fs::read(&q).unwrap() == before);
    let left: Vec<String> = std::fs::read_dir(p.parent().unwrap()).unwrap().map(|e| e.unwrap().file_name().to_string_lossy().to_string()).filter(|n| n.starts_with(".tabula") || n.ends_with("tmp")).collect();
    assert!(left.iter().all(|n| !n.contains("xyz")), "{:?}", left);
}
