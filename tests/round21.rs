//! GROUPBY, LAMBDA, LET and the FUZZY functions.
use tabula::value::Value;
use tabula::workbook::Workbook;

fn book(rows: &[&[&str]]) -> Workbook {
    let mut wb = Workbook::new();
    for (r, row) in rows.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_input(0, r as u32, c as u32, v);
        }
    }
    wb
}

/// What a formula in H1 fills, as text: cells split by commas, rows by bars.
fn spill(wb: &mut Workbook, f: &str) -> String {
    wb.set_input(0, 0, 7, f);
    wb.recalc_full();
    let sh = &wb.sheets[0];
    let (rows, cols) = sh.spill_src.get(&(0, 7)).copied().unwrap_or((1, 1));
    let t = |v: Option<&Value>| v.map(|v| v.display_raw()).unwrap_or_default();
    let s = (0..rows).map(|r| (0..cols).map(|c| t(sh.value_ref(r, 7 + c))).collect::<Vec<_>>().join(",")).collect::<Vec<_>>().join("|");
    s
}

const SALES: &[&[&str]] = &[
    &["Region", "Item", "Sales", "Qty"],
    &["North", "Tea", "10", "1"],
    &["South", "Tea", "20", "2"],
    &["North", "Milk", "30", "3"],
    &["south", "Milk", "40", "4"],
    &["North", "Tea", "50", "5"],
];

#[test]
fn groupby_basics() {
    let mut wb = book(SALES);
    for (f, want) in [
        ("=GROUPBY(A2:A6,C2:C6,SUM)", "North,90|South,60|Total,150"),
        // the heading is noticed and left out
        ("=GROUPBY(A1:A6,C1:C6,SUM)", "North,90|South,60|Total,150"),
        ("=GROUPBY(A1:A6,C1:C6,SUM,3)", "Region,Sales|North,90|South,60|Total,150"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,2)", "Row Field 1,Value 1|North,90|South,60|Total,150"),
        ("=GROUPBY(A1:A6,C1:C6,SUM,1,0)", "North,90|South,60"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,-1)", "Total,150|North,90|South,60"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,,-1)", "South,60|North,90|Total,150"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,,2)", "South,60|North,90|Total,150"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,,,B2:B6=\"Tea\")", "North,60|South,20|Total,80"),
        ("=GROUPBY(A1:A6,C1:C6,SUM,3,,,B1:B6=\"Tea\")", "Region,Sales|North,60|South,20|Total,80"),
        ("=GROUPBY(A2:A6,C2:D6,SUM)", "North,90,9|South,60,6|Total,150,15"),
        ("=GROUPBY(A2:A6,C2:C6,PERCENTOF)", "North,0.6|South,0.4|Total,1"),
        ("=GROUPBY(A2:A6,B2:B6,ARRAYTOTEXT)", "North,Tea, Milk, Tea|South,Tea, Milk|Total,Tea, Tea, Milk, Milk, Tea"),
        ("=GROUPBY(A2:A6,C2:C6,LAMBDA(x,MAX(x)-MIN(x)))", "North,40|South,20|Total,40"),
        ("=GROUPBY(A2:A6,C2:C6,LAMBDA(x,y,ROUND(SUM(x)/SUM(y),1)))", "North,0.6|South,0.4|Total,1"),
        ("=GROUPBY(A2:A6,C2:C6,HSTACK(SUM,AVERAGE))", ",SUM,AVERAGE|North,90,30|South,60,30|Total,150,30"),
        ("=GROUPBY(A2:A6,C2:C6,VSTACK(SUM,COUNT))", "North,SUM,90|North,COUNT,3|South,SUM,60|South,COUNT,2|Total,SUM,150|Total,COUNT,5"),
        ("=GROUPBY(A2:A6,C2:C6,VSTACK(HSTACK(SUM,COUNT),{\"Sales\",\"Orders\"}))", ",Sales,Orders|North,90,3|South,60,2|Total,150,5"),
        ("=GROUPBY(A2:A6,C2:C6,HSTACK(SUM,LAMBDA(x,1)),,0,-2)", ",SUM,CUSTOM|North,90,1|South,60,1"),
        ("=LET(f,SUM,GROUPBY(A2:A6,C2:C6,f,,0))", "North,90|South,60"),
        // mistakes
        ("=GROUPBY(A2:A6,C2:C5,SUM)", "#VALUE!"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,2)", "#VALUE!"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,,5)", "#VALUE!"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,,,C2:C6>999)", "#CALC!"),
        ("=GROUPBY(A2:A6,C2:C6,SUM,,,,{TRUE;FALSE})", "#VALUE!"),
    ] {
        assert_eq!(spill(&mut wb, f), want, "{f}");
    }
}

#[test]
fn groupby_levels() {
    let mut wb = book(SALES);
    for (f, want) in [
        ("=GROUPBY(A2:B6,C2:C6,SUM,,1)", "North,Milk,30|North,Tea,60|South,Milk,40|South,Tea,20|Total,,150"),
        ("=GROUPBY(A2:B6,C2:C6,SUM)", "North,Milk,30|North,Tea,60|North,,90|South,Milk,40|South,Tea,20|South,,60|Grand Total,,150"),
        ("=GROUPBY(A2:B6,C2:C6,SUM,,-2)", "Grand Total,,150|North,,90|North,Milk,30|North,Tea,60|South,,60|South,Milk,40|South,Tea,20"),
        // the largest groups first, and the largest first in each
        ("=GROUPBY(A2:B6,C2:C6,SUM,,0,-3)", "North,Tea,60|North,Milk,30|South,Milk,40|South,Tea,20"),
        ("=GROUPBY(A2:B6,C2:C6,SUM,,0,{-1,-2})", "South,Tea,20|South,Milk,40|North,Tea,60|North,Milk,30"),
        // as a table: each line on its own
        ("=GROUPBY(A2:B6,C2:C6,SUM,,0,-3,,1)", "North,Tea,60|south,Milk,40|North,Milk,30|South,Tea,20"),
        ("=GROUPBY(A2:B6,C2:C6,SUM,,,2,,1)", "North,Milk,30|south,Milk,40|North,Tea,60|South,Tea,20|Total,,150"),
        ("=GROUPBY(A2:B6,C2:C6,SUM,,2,,,1)", "#VALUE!"),
        ("=GROUPBY(A1:B6,C1:C6,SUM,,1)", "Region,Item,Sales|North,Milk,30|North,Tea,60|South,Milk,40|South,Tea,20|Total,,150"),
    ] {
        assert_eq!(spill(&mut wb, f), want, "{f}");
    }
    // it keeps up with its data
    spill(&mut wb, "=GROUPBY(A2:A6,C2:C6,SUM)");
    wb.set_input(0, 1, 2, "1000");
    wb.recalc();
    assert_eq!(wb.sheets[0].value(0, 8), Value::Number(1080.0));
}

#[test]
fn lambdas() {
    let mut wb = book(SALES);
    tabula::names::set(&mut wb, None, None, "Twice", "LAMBDA(x,x*2)", "").unwrap();
    tabula::names::set(&mut wb, None, None, "Fact", "LAMBDA(n,IF(n<2,1,n*Fact(n-1)))", "").unwrap();
    tabula::names::set(&mut wb, None, None, "Quad", "LAMBDA(x,Twice(Twice(x)))", "").unwrap();
    for (f, want) in [
        ("=LAMBDA(x,y,x*y)(6,7)", "42"),
        ("=Twice(21)", "42"),
        ("=Fact(5)", "120"),
        ("=Quad(3)", "12"),
        ("=Twice(C2:C4)", "20|40|60"),
        ("=LET(a,5,b,a*2,a+b)", "15"),
        ("=LET(f,LAMBDA(v,v+1),f(f(1)))", "3"),
        ("=LET(x,1,g,LAMBDA(y,x+y),LET(x,100,g(1)))", "2"),
        ("=LET(r,C2:C6,SUM(r)/COUNT(r))", "30"),
        ("=LAMBDA(x,x)", "#CALC!"),
        ("=LAMBDA(x,x)(1,2)", "#VALUE!"),
        ("=Nothing(1)", "#NAME?"),
        ("=HSTACK({1;2},3)", "1,3|2,#N/A"),
        ("=VSTACK({1,2},{3,4})", "1,2|3,4"),
        ("=PERCENTOF(C2:C3,C2:C6)", "0.2"),
    ] {
        assert_eq!(spill(&mut wb, f), want, "{f}");
    }
}

#[test]
fn fuzzy() {
    let mut wb = book(&[&["Rfance", "FR", "33"], &["franec", "FX", "34"], &["Germany", "DE", "49"], &["", "", ""], &["France", "F1", "35"], &["Spain", "ES", "36"]]);
    for (f, want) in [
        ("=FUZZYCOMPARE(A1:A6,\"France\")", "Close match|Close match|No match|No match|Match|No match"),
        ("=FUZZYCOMPARE(A1,\"France\",90%)", "No match"),
        ("=FUZZYCOMPARE(A1,\"France\",80)", "Close match"),
        ("=FUZZYDISTANCE(A2,\"France\")", "1"),
        ("=ROUND(FUZZYSCORE(A1,\"France\"),2)", "0.83"),
        ("=FUZZYSEARCH(\"Frence\",A1:A6,B1:B6)", "F1"),
        ("=FUZZYSEARCH(\"Germny\",A:A,B:C)", "DE,49"),
        ("=FUZZYSEARCH(\"France\",A1:A6,,,,0)", "France|Rfance|franec"),
        ("=FUZZYSEARCH(\"France\",A1:A6,B1:B6,,,2)", "FR"),
        ("=FUZZYSEARCH(\"Portugal\",A1:A6,B1:B6)", "#N/A"),
        ("=FUZZYSEARCH(\"Portugal\",A1:A6,B1:B6,\"None\")", "None"),
        ("=FUZZYSEARCH({\"Spian\";\"xx\"},A1:A6,B1:B6,\"-\")", "ES|-"),
        ("=FUZZYMATCH(\"Spian\",A1:A6)", "6"),
    ] {
        assert_eq!(spill(&mut wb, f), want, "{f}");
    }
}

fn files(name: &str) -> Vec<std::path::PathBuf> {
    let d = std::env::temp_dir().join(format!("tabula21-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    ["xlsx", "ods", "xls"].iter().map(|e| d.join(format!("{name}.{e}"))).collect()
}

#[test]
fn opens_on_the_sheet_it_was_left_on() {
    for p in files("left") {
        let mut wb = book(SALES);
        for n in ["Two", "Three", "Four"] {
            wb.sheets.push(tabula::workbook::Sheet::new(n));
        }
        wb.active = 2;
        tabula::io::save(&wb, &p).unwrap();
        assert_eq!(tabula::io::open(&p).unwrap().active, 2, "{p:?}");
        wb.sheets[0].hidden = true;
        wb.active = 1;
        tabula::io::save(&wb, &p).unwrap();
        assert_eq!(tabula::io::open(&p).unwrap().active, 1, "{p:?}");
    }
}

#[test]
fn spilling_formulas_in_files() {
    for p in files("spill") {
        let xls = p.extension().unwrap() == "xls";
        let mut wb = book(SALES);
        let want = spill(&mut wb, "=GROUPBY(A2:A6,C2:C6,HSTACK(SUM,LAMBDA(x,MAX(x))))");
        assert_eq!(want, ",SUM,CUSTOM|North,90,50|South,60,40|Total,150,50");
        wb.set_input(0, 0, 12, "=LET(rate,0.5,f,LAMBDA(v,v*rate),f(C2:C4))");
        wb.recalc();
        tabula::io::save(&wb, &p).unwrap();
        let mut b = tabula::io::open(&p).unwrap();
        assert_eq!(b.sheets[0].value(1, 8), Value::Number(90.0), "{p:?}");
        assert_eq!(b.sheets[0].value(1, 12), Value::Number(10.0), "{p:?}");
        if xls {
            continue;
        }
        assert_eq!(b.sheets[0].get(0, 7).unwrap().formula, wb.sheets[0].get(0, 7).unwrap().formula);
        assert_eq!(b.sheets[0].get(0, 12).unwrap().formula, wb.sheets[0].get(0, 12).unwrap().formula);
        assert_eq!(b.sheets[0].spill_src.get(&(0, 7)), Some(&(4, 3)));
        assert!(b.sheets[0].get(1, 8).is_none(), "{p:?}");
        // it still fills them after a change
        b.set_input(0, 1, 2, "100");
        b.recalc();
        assert_eq!(b.sheets[0].value(1, 8), Value::Number(180.0), "{p:?}");
        assert_eq!(b.sheets[0].value(0, 12), Value::Number(50.0), "{p:?}");
    }
    let p = &files("spill")[0];
    let mut x = String::new();
    std::io::Read::read_to_string(&mut zip::ZipArchive::new(std::fs::File::open(p).unwrap()).unwrap().by_name("xl/worksheets/sheet1.xml").unwrap(), &mut x).unwrap();
    assert!(x.contains(r#"<f t="array" ref="H1:J4">_xlfn.GROUPBY(A2:A6,C2:C6,_xlfn.HSTACK(_xleta.SUM,_xlfn.LAMBDA(_xlpm.x,MAX(_xlpm.x))))</f>"#), "{}", &x[x.find("<f").unwrap()..][..200]);
    assert!(x.contains("_xlfn.LET(_xlpm.rate,0.5,_xlpm.f,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*_xlpm.rate),_xlpm.f(C2:C4))"));
}

#[test]
fn conversions_can_be_stopped() {
    use tabula::convert::{KINDS, set_stopped};
    let bit = |k: &str| 1 << KINDS.iter().position(|x| x.key == k).unwrap();
    // (one test for all of it: the setting is for the whole program)
    let one = |stop: u32, typed: &str| {
        set_stopped(stop);
        let mut wb = Workbook::new();
        wb.set_input(0, 0, 0, typed);
        let v = wb.sheets[0].value(0, 0);
        // editing a cell and leaving it as it was changes nothing
        let t = wb.input_text(0, 0, 0);
        wb.set_input(0, 0, 0, &t);
        assert_eq!(wb.sheets[0].value(0, 0), v, "{typed}");
        set_stopped(0);
        v
    };
    for (kind, typed, number) in [
        ("zeros", "00540", 540.0),
        ("long", "1234567890123450", 1234567890123450.0),
        ("exponent", "12E5", 1200000.0),
        ("dates", "31/12/2024", 45657.0),
        ("times", "12:00", 0.5),
        ("plus", "+441234", 441234.0),
        ("percent", "5%", 0.05),
        ("currency", "£5", 5.0),
        ("commas", "1,234", 1234.0),
        ("brackets", "(12)", -12.0),
    ] {
        assert_eq!(one(0, typed), Value::Number(number), "{typed}");
        assert_eq!(one(bit(kind), typed), Value::Text(typed.into()), "{typed}");
        // only that one is stopped
        assert_eq!(one(!bit(kind), typed), Value::Number(number), "{typed}");
    }
    assert_eq!(one(bit("logical"), "true"), Value::Text("true".into()));
    for typed in ["540", "0", "0.5", "-0.25"] {
        assert!(matches!(one(!0, typed), Value::Number(_)), "{typed}");
    }
    // a cell that's formatted as a date still takes one
    set_stopped(!0);
    let mut wb = Workbook::new();
    let s = wb.intern_style(tabula::workbook::Style { num_fmt: "dd/mm/yyyy".into(), ..Default::default() });
    wb.sheets[0].cell_mut(0, 0).style = s;
    wb.set_input(0, 0, 0, "31/12/2024");
    set_stopped(0);
    assert_eq!(wb.sheets[0].value(0, 0), Value::Number(45657.0));
}
