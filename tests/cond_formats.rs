//! Conditional formatting: every kind of rule, from files Excel made, and through saving.
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::condfmt::{self, CfItem};
use tabula::io::{open, save};
use tabula::value::Value;
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn again(wb: &Workbook, n: &str) -> Workbook {
    let d = std::env::temp_dir().join(format!("tabula-cond-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    let p = d.join(n);
    save(wb, &p).unwrap();
    if let Ok(k) = std::env::var("TABULA_KEEP") {
        let _ = std::fs::copy(&p, format!("{}-{}", k, n));
    }
    open(&p).unwrap()
}

fn stop(kind: CfKind, value: &str) -> CfStop {
    CfStop { kind, value: value.into(), color: 0, at_least: true }
}

fn every_rule() -> Workbook {
    let mut wb = Workbook::new();
    for r in 0..12u32 {
        wb.sheets[0].cell_mut(r, 0).value = Value::Number(r as f64 * 3.0 - 9.0);
        wb.sheets[0].cell_mut(r, 2).value = Value::Text(format!("item {}", r));
    }
    let look = CfFormat { fill: Some(0xFFC7CE), font_color: Some(0x9C0006), bold: true, num_fmt: Some("0.00".into()), ..Default::default() };
    let t = |k: CfKind, v: &str, color| CfStop { color, ..stop(k, v) };
    let three = |a: &str, b: &str| vec![stop(CfKind::Percent, "0"), stop(CfKind::Percent, a), CfStop { at_least: false, ..stop(CfKind::Number, b) }];
    let mut rules = vec![
        CfRule::CellIs { op: "between".into(), v1: "1".into(), v2: "=$B$1".into() },
        CfRule::CellIs { op: "=".into(), v1: "a \"b\" & <c>".into(), v2: String::new() },
        CfRule::TextContains("te".into()),
        CfRule::TextNotContains("9".into()),
        CfRule::BeginsWith("it & \"x\"".into()),
        CfRule::EndsWith("=$C$2".into()),
        CfRule::Duplicate,
        CfRule::Unique,
        CfRule::Top { n: 3, percent: true, bottom: true },
        CfRule::Top { n: 3, percent: false, bottom: false },
        CfRule::Average { above: true, equal: false, std: 0 },
        CfRule::Average { above: false, equal: true, std: 0 },
        CfRule::Average { above: false, equal: false, std: 2 },
        CfRule::Blanks,
        CfRule::NoBlanks,
        CfRule::Errors,
        CfRule::NoErrors,
        CfRule::Formula("=MOD(ROW($A1),2)=1".into()),
        CfRule::ColorScale2 { min: 0xFFFFFF, max: 0x63BE7B },
        CfRule::ColorScale3 { min: 0xF8696B, mid: 0xFFEB84, max: 0x63BE7B },
        CfRule::ColorScale { stops: vec![t(CfKind::Number, "1", 0xFF0000), t(CfKind::Percentile, "40", 0x00FF00), t(CfKind::Formula, "$B$1", 0x0000FF)] },
        CfRule::DataBar(Box::new(DataBar::new(0x638EC6))),
        CfRule::DataBar(Box::new(DataBar::solid(0x63C384))),
        CfRule::DataBar(Box::new(DataBar { show_value: false, min: stop(CfKind::Number, "-5"), max: stop(CfKind::Percentile, "90"), direction: 2, axis: 1, axis_color: 0x123456, neg_color: None, neg_border: None, ..DataBar::new(0xFFB628) })),
        CfRule::DataBar(Box::new(DataBar { axis: 2, min: stop(CfKind::Min, ""), max: stop(CfKind::Formula, "$B$1"), ..DataBar::solid(0xFF555A) })),
        CfRule::IconSet { set: "3TrafficLights1".into(), stops: three("33", "7"), reverse: true, show_value: false, icons: None },
        CfRule::IconSet { set: "3Stars".into(), stops: three("33", "7"), reverse: false, show_value: true, icons: None },
        CfRule::IconSet { set: "3Flags".into(), stops: three("33", "7"), reverse: false, show_value: true, icons: Some(vec![Some(("3Signs".into(), 0)), None, Some(("5Boxes".into(), 4))]) },
    ];
    rules.extend(condfmt::PERIODS.iter().map(|p| CfRule::Date(p.0.into())));
    let plain = |r: &CfRule| matches!(r, CfRule::ColorScale { .. } | CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } | CfRule::DataBar(_) | CfRule::IconSet { .. });
    let items: Vec<CfItem> = rules
        .into_iter()
        .enumerate()
        .map(|(i, rule)| CfItem {
            // areas that interleave, so the order can't come from them
            ranges: if i % 3 == 0 { vec![Range::new(0, 0, 11, 0), Range::new(0, 2, 11, 2)] } else { vec![Range::new(0, i as u32 % 2, 11, 2)] },
            format: if plain(&rule) { CfFormat::default() } else { look.clone() },
            stop_if_true: i % 4 == 1 && !plain(&rule),
            rule,
        })
        .collect();
    wb.sheets[0].cond_formats = condfmt::from_items(&items);
    wb
}

#[test]
fn every_rule_is_kept() {
    let wb = every_rule();
    let want = condfmt::items(&wb.sheets[0].cond_formats);
    for n in ["every.xlsx", "every.ods"] {
        let mut b = again(&wb, n);
        for _ in 0..2 {
            let got = condfmt::items(&b.sheets[0].cond_formats);
            assert_eq!(got.len(), want.len(), "{}", n);
            for (g, w) in got.iter().zip(&want) {
                assert_eq!(g, w, "{}", n);
            }
            b = again(&b, n);
        }
    }
}

/// Excel's own files: nothing becomes something else, and saving them changes nothing.
#[test]
fn from_excel() {
    for f in ["cond_new_styles.xlsx", "cond_samples.xlsx"] {
        let wb = open(&data(f)).unwrap();
        let all: Vec<CfItem> = wb.sheets.iter().flat_map(|s| condfmt::items(&s.cond_formats)).collect();
        assert!(all.len() > 15, "{}: {}", f, all.len());
        if f.contains("new") {
            let bar = all.iter().find_map(|i| if let CfRule::DataBar(b) = &i.rule { Some(b.clone()) } else { None }).unwrap();
            assert_eq!((bar.color, bar.gradient, bar.border, bar.neg_color, bar.min.kind), (0x63C384, true, Some(0x63C384), Some(0xFF0000), CfKind::Auto));
            assert_eq!(all.iter().filter(|i| matches!(i.rule, CfRule::DataBar(_))).count(), 1);
            assert!(all.iter().any(|i| matches!(&i.rule, CfRule::IconSet { icons: Some(v), .. } if v[1] == Some(("3Flags".into(), 1)))));
            assert!(matches!(&all[0].rule, CfRule::IconSet { icons: Some(_), .. }), "the most important one comes first");
        } else {
            assert!(all.iter().any(|i| matches!(i.rule, CfRule::Date(_))));
        }
        for n in ["x.xlsx", "x.ods"] {
            let b = again(&wb, n);
            let got: Vec<CfItem> = b.sheets.iter().flat_map(|s| condfmt::items(&s.cond_formats)).collect();
            assert_eq!(got.len(), all.len(), "{} {}", f, n);
            for (g, w) in got.iter().zip(&all) {
                // (custom icons say it all, so which set they started from doesn't matter)
                assert_eq!(g, w, "{} {}", f, n);
            }
        }
        for si in 0..wb.sheets.len() {
            condfmt::evaluate(&wb, si, Range::new(0, 0, 99, 30));
        }
    }
}

/// Rules old files don't have are saved as formulas that say the same.
#[test]
fn in_xls() {
    let mut wb = Workbook::new();
    let today = condfmt::today() as f64;
    // (the fifth and sixth are in last month and next month whatever today is)
    use chrono::Datelike;
    let first = today - f64::from(chrono::Local::now().day() - 1);
    for (r, v) in [today, today - 1.0, today - 8.0, today + 40.0, first - 1.0, first + 31.0].iter().enumerate() {
        wb.sheets[0].cell_mut(r as u32, 0).value = Value::Number(*v);
    }
    let f = CfFormat { bold: true, ..Default::default() };
    let on = |wb: &Workbook| {
        let mut v: Vec<u32> = condfmt::evaluate(wb, 0, Range::new(0, 0, 9, 3)).keys().map(|k| k.0).collect();
        v.sort();
        v
    };
    for rule in condfmt::PERIODS.iter().map(|p| CfRule::Date(p.0.into())).chain([CfRule::Average { above: true, equal: false, std: 1 }, CfRule::Top { n: 25, percent: true, bottom: false }]) {
        wb.sheets[0].cond_formats = vec![CondFormat { range: Range::new(0, 0, 5, 0), rule: rule.clone(), format: f.clone(), ..Default::default() }];
        let b = again(&wb, "d.xls");
        assert_eq!(b.sheets[0].cond_formats.len(), 1, "{:?} was lost", rule);
        assert_eq!(on(&b), on(&wb), "{:?} {:?}", rule, b.sheets[0].cond_formats);
        // and the formula Excel would use agrees with the rule itself
        let x = condfmt::as_formula(&rule, "A1", "$A$1:$A$6").unwrap();
        let was = on(&wb);
        wb.sheets[0].cond_formats[0].rule = CfRule::Formula(format!("={}", x));
        assert_eq!(on(&wb), was, "{:?}", rule);
    }
}
