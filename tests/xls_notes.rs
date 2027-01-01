//! Notes in .xls files.
use tabula::io::{losses, open, save};
use tabula::workbook::*;

fn again(wb: &Workbook, n: &str) -> Workbook {
    let d = std::env::temp_dir().join(format!("tabula-xls-notes-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    save(wb, &d.join(n)).unwrap();
    let b = open(&d.join(n)).unwrap();
    assert!(b.lost.is_empty(), "{:?}", b.lost);
    b
}

fn note(author: &str, text: &str, visible: bool) -> Comment {
    Comment { author: author.into(), text: text.into(), visible }
}

#[test]
fn kept() {
    let mut a = Workbook::new();
    a.set_input(0, 1, 1, "x");
    for n in ["None", "Many", "Last"] {
        a.sheets.push(Sheet::new(n));
    }
    let c = &mut a.sheets[0].comments;
    c.insert((1, 1), note("Zoë Smith", "Two lines\nand £, 日本, 🙂", false));
    c.insert((0, 0), note("", "Always shown", true));
    c.insert((65535, 255), note("A", "", false));
    // longer than fits in one record
    c.insert((3, 3), note("A", &"Długi tekst ".repeat(2500), false));
    // more than one block of shapes
    a.sheets[2].comments.extend((0..2500).map(|i| ((i, i % 7), note("Bot", &format!("Note {}", i), i % 2 == 0))));
    a.sheets[3].comments.insert((5, 5), note("Z", "The end", false));
    assert!(losses(&a, "xls").is_empty(), "{:?}", losses(&a, "xls"));
    let b = again(&a, "notes.xls");
    for (x, y) in a.sheets.iter().zip(&b.sheets) {
        assert!(x.comments == y.comments, "{}: {} and {} notes", x.name, x.comments.len(), y.comments.len());
    }
    a.sheets[0].comments.insert((70_000, 0), note("A", "too far down", false));
    assert!(losses(&a, "xls").iter().any(|l| l.contains("notes")));
}
