//! PivotTables in .xlsx files as Excel's own, written and read.

use std::collections::HashSet;
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::chart::DataRef;
use tabula::pivot::*;
use tabula::pivot_calc::{Op, PERIODS, TopUnit, ValueTest};
use tabula::value::Value;
use tabula::workbook::Workbook;

fn dir() -> PathBuf {
    let d = std::env::var("TABULA_KEEP").map(PathBuf::from).unwrap_or_else(|_| std::env::temp_dir().join("tabula_xlsx_pivots"));
    std::fs::create_dir_all(&d).unwrap();
    d
}

/// Three years of made-up sales on a sheet called "Sales & more".
fn sales() -> Workbook {
    let mut wb = Workbook::new();
    wb.sheets[0].name = "Sales & more".into();
    for (c, h) in ["Date", "Region", "Product", "Units", "Net <£>", "Paid", "Month"].iter().enumerate() {
        wb.set_input(0, 0, c as u32, h);
    }
    let (regions, products) = (["North", "South", "East", "West"], ["Apples", "Pears", "Plums"]);
    for i in 0..60u32 {
        let r = i + 1;
        let day = 44_927 + i * 17; // from 1 January 2023
        wb.set_input(0, r, 0, &tabula::numfmt::format_number(day as f64, "dd/mm/yyyy").text);
        wb.set_input(0, r, 1, regions[(i * 7 % 4) as usize]);
        wb.set_input(0, r, 2, products[(i * 5 % 11 % 3) as usize]);
        wb.set_input(0, r, 3, &(i % 9 + 1).to_string());
        wb.set_input(0, r, 4, &format!("£{}.50", 10 + i * 3 % 47));
        wb.set_input(0, r, 5, if i % 4 == 0 { "TRUE" } else { "FALSE" });
        wb.set_input(0, r, 6, ["Mar", "Jan", "Feb"][(i % 3) as usize]);
    }
    wb.sheets.push(tabula::workbook::Sheet::new("Report"));
    wb
}

fn source() -> DataRef {
    DataRef::new("Sales & more", Range::new(0, 0, 60, 6))
}

/// Puts a PivotTable on the report sheet with its cells filled in.
fn place(wb: &mut Workbook, mut p: Pivot) {
    let src = read_source(wb, &p.source).unwrap();
    let res = compute(&p, &src);
    for c in &res.cells {
        let mut st = wb.style(0).clone();
        st.num_fmt = c.fmt.clone();
        let id = wb.intern_style(st);
        let x = wb.sheets[1].cell_mut(p.anchor.0 + c.r, p.anchor.1 + c.c);
        x.value = c.v.clone();
        x.style = id;
    }
    p.out = Some(Range::new(p.anchor.0, p.anchor.1, p.anchor.0 + res.height - 1, p.anchor.1 + res.width - 1));
    wb.sheets[1].pivots.push(p);
}

fn made(rows: &[u32], cols: &[u32], values: &[u32], filters: &[u32]) -> Pivot {
    let wb = sales();
    let src = read_source(&wb, &source()).unwrap();
    let mut p = Pivot::new("PivotTable1", source(), (2, 1));
    for (list, area) in [(rows, Area::Rows), (cols, Area::Columns), (values, Area::Values), (filters, Area::Filters)] {
        for c in list {
            p.add(&src, *c, area, None);
        }
    }
    p
}

fn hide(f: &mut PField, items: &[&str]) {
    f.hidden = items.iter().map(|s| s.to_string()).collect();
}

/// The parts whose names start with this, without what Tabula notes for itself.
fn parts(path: &Path, start: &str) -> Vec<String> {
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let names: Vec<String> = z.file_names().filter(|n| n.starts_with(start)).map(|n| n.to_string()).collect();
    names.iter().map(|n| std::io::read_to_string(z.by_name(n).unwrap()).unwrap()).collect()
}

/// The file as it would be once Excel had saved it: Tabula's own note no longer counts.
fn as_if_from_excel(path: &Path) -> PathBuf {
    let to = path.with_file_name(format!("excel_{}", path.file_name().unwrap().to_string_lossy()));
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut w = zip::ZipWriter::new(std::fs::File::create(&to).unwrap());
    for i in 0..z.len() {
        let mut f = z.by_index(i).unwrap();
        let name = f.name().to_string();
        let mut b = vec![];
        std::io::copy(&mut f, &mut b).unwrap();
        if name.contains("pivotCacheDefinition") && !name.contains("rels") {
            b = String::from_utf8(b).unwrap().replace("refreshedBy=\"Tabula\"", "refreshedBy=\"Someone\"").into_bytes();
        }
        w.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        std::io::Write::write_all(&mut w, &b).unwrap();
    }
    w.finish().unwrap();
    to
}

fn cases() -> Vec<(&'static str, Pivot)> {
    let mut v = vec![];
    let mut add = |n, p: Pivot| v.push((n, p));
    add("rows", made(&[1], &[], &[3], &[]));
    add("two_rows", made(&[1, 2], &[], &[3], &[]));
    add("crosstab", made(&[1], &[2], &[4], &[]));
    add("two_columns", made(&[1], &[2, 5], &[3], &[]));
    add("two_values", made(&[1], &[], &[3, 4], &[]));
    add("two_values_across", made(&[1], &[2], &[3, 4], &[]));
    add("only_columns", made(&[], &[2], &[3], &[]));
    add("only_values", made(&[], &[], &[3, 4], &[]));
    add("no_values", made(&[1, 2], &[], &[], &[]));
    add("empty", made(&[], &[], &[], &[]));
    for (n, l) in [("tabular", PLayout::Tabular), ("outline", PLayout::Outline)] {
        let mut p = made(&[1, 2, 5], &[6], &[3, 4], &[]);
        p.layout = l;
        add(n, p);
    }
    let mut p = made(&[1, 2], &[], &[3], &[]);
    p.layout = PLayout::Tabular;
    p.subtotals = false;
    p.grand_rows = false;
    add("plain", p);
    let mut p = made(&[1], &[2], &[3], &[]);
    p.grand_cols = false;
    add("no_row_totals", p);
    let mut p = made(&[1], &[], &[3], &[2, 5]);
    hide(&mut p.filters[0], &["Pears", "Plums"]);
    add("one_page", p);
    let mut p = made(&[1], &[], &[3], &[2]);
    hide(&mut p.filters[0], &["Pears"]);
    hide(&mut p.rows[0], &["East"]);
    p.rows[0].sort = ItemSort::Desc;
    add("filters", p);
    let mut p = made(&[1], &[], &[3, 4], &[]);
    p.rows[0].sort = ItemSort::ValueDesc;
    p.values[0].agg = Agg::Average;
    p.values[0].name = "Average units".into();
    p.values[0].num_fmt = "0.000 \"each\"".into();
    p.values[1].show_as = ShowAs::PctGrand;
    p.values[1].name = "Net <£>".into();
    add("settings", p);
    let mut p = made(&[6], &[], &[3], &[]);
    p.rows[0].sort = ItemSort::Manual;
    p.rows[0].order = vec!["Feb".into(), "Mar".into(), "Jan".into()];
    add("by_hand", p);
    let mut p = made(&[6], &[], &[3], &[]);
    p.rows[0].name = "When".into();
    add("month_names", p);
    // several values down the rows, in each place they can be
    for (n, at, layout) in [("values_last", None, PLayout::Compact), ("values_first", Some(0), PLayout::Compact), ("values_between", Some(1), PLayout::Compact), ("values_last_tabular", None, PLayout::Tabular), ("values_first_tabular", Some(0), PLayout::Tabular), ("values_between_outline", Some(1), PLayout::Outline)] {
        let mut p = made(&[1, 2], &[5], &[3, 4], &[]);
        (p.data_rows, p.data_at, p.layout) = (true, at, layout);
        add(n, p);
    }
    let mut p = made(&[1], &[], &[3, 4], &[5]);
    p.data_rows = true;
    add("values_down_only", p);
    let mut p = made(&[], &[1], &[3, 4], &[]);
    p.data_rows = true;
    add("values_alone_down", p);
    let mut p = made(&[1], &[2, 5], &[3, 4], &[]);
    p.data_at = Some(0);
    add("values_first_across", p);
    let mut p = made(&[1], &[2, 5], &[3, 4], &[]);
    p.data_at = Some(1);
    add("values_between_across", p);
    // collapsed groups
    for (n, layout) in [("collapsed", PLayout::Compact), ("collapsed_tabular", PLayout::Tabular), ("collapsed_outline", PLayout::Outline)] {
        let mut p = made(&[1, 2, 5], &[], &[3, 4], &[]);
        p.layout = layout;
        p.rows[0].collapsed = ["North".to_string(), "West".into()].into();
        p.rows[1].collapsed = ["Pears".to_string()].into();
        add(n, p);
    }
    let mut p = made(&[1], &[2, 5], &[3], &[]);
    p.cols[0].collapsed = ["Pears".to_string()].into();
    p.buttons = false;
    add("collapsed_columns", p);
    let mut p = made(&[1, 2], &[], &[3, 4], &[]);
    p.rows[0].collapsed = ["East".to_string()].into();
    p.data_rows = true;
    add("collapsed_with_values", p);
    let mut p = made(&[1], &[], &[3, 4], &[]);
    p.values_row = true;
    add("values_row", p);
    // calculated fields, one using another
    let mut p = made(&[1, 2], &[5], &[3], &[]);
    p.calcs = vec![CalcField { name: "Net each".into(), formula: "'Net <£>'/Units".into() }, CalcField { name: "With VAT".into(), formula: "IF('Net each'>5,'Net <£>'*1.2,0)".into() }];
    p.values.push(PValue { col: CALC, name: "Sum of Net each".into(), num_fmt: "0.00".into(), ..Default::default() });
    p.values.push(PValue { col: CALC + 1, name: "Sum of With VAT".into(), ..Default::default() });
    add("calculated", p.clone());
    p.rows[0].sort = ItemSort::ValueDesc;
    p.values.remove(0);
    p.cols.clear();
    add("calculated_only", p);
    // filters by label
    for (n, op, a, b) in [
        ("label_equal", Op::Equal, "North", ""),
        ("label_not", Op::NotEqual, "North", ""),
        ("label_begins", Op::Begins, "s", ""),
        ("label_not_begins", Op::NotBegins, "s", ""),
        ("label_ends", Op::Ends, "st", ""),
        ("label_contains", Op::Contains, "o", ""),
        ("label_not_contains", Op::NotContains, "o", ""),
        ("label_after", Op::GreaterEq, "North", ""),
        ("label_between", Op::Between, "F", "South"),
        ("label_not_between", Op::NotBetween, "F", "South"),
    ] {
        let mut p = made(&[1, 2], &[], &[3], &[]);
        p.rows[0].label = Some(LabelFilter::Text { op, a: a.into(), b: b.into() });
        add(n, p);
    }
    for (n, f) in [
        ("date_before", LabelFilter::Date { op: Op::Less, a: 45200.0, b: 0.0 }),
        ("date_between", LabelFilter::Date { op: Op::Between, a: 45000.0, b: 45300.0 }),
        ("date_not_between", LabelFilter::Date { op: Op::NotBetween, a: 45000.0, b: 45300.0 }),
        ("date_june", LabelFilter::Period("M6".into())),
    ] {
        let mut p = made(&[0], &[], &[3], &[]);
        p.rows[0].label = Some(f);
        add(n, p);
    }
    // and by figures
    let compare = |op, a, b| ValueTest::Compare { op, a, b };
    let top = |bottom, n, unit| ValueTest::Top { bottom, n, unit };
    for (n, field, test) in [
        ("value_greater", 0, compare(Op::Greater, 72.0, 0.0)),
        ("value_between_inner", 1, compare(Op::Between, 20.0, 25.0)),
        ("value_not_equal", 0, compare(Op::NotEqual, 75.0, 0.0)),
        ("top_two", 1, top(false, 2.0, TopUnit::Items)),
        ("bottom_one", 0, top(true, 1.0, TopUnit::Items)),
        ("top_half", 0, top(false, 50.0, TopUnit::Percent)),
        ("top_sum", 1, top(false, 30.0, TopUnit::Sum)),
    ] {
        let mut p = made(&[1, 2], &[], &[4, 3], &[]);
        p.rows[field].value = Some(ValueFilter { by: "Sum of Units".into(), test });
        add(n, p);
    }
    let mut p = made(&[1], &[2], &[3], &[]);
    p.rows[0].hidden = ["East".to_string()].into();
    p.rows[0].label = Some(LabelFilter::Text { op: Op::Contains, a: "t".into(), b: String::new() });
    p.cols[0].value = Some(ValueFilter { by: "Sum of Units".into(), test: top(false, 2.0, TopUnit::Items) });
    add("filters_together", p);
    let mut p = made(&[1, 2], &[], &[3], &[]);
    p.below = true;
    p.rows[0].collapsed = ["East".to_string()].into();
    add("totals_below", p);
    let mut p = made(&[0], &[], &[3], &[]);
    p.rows[0].group = DateGroup::Months;
    hide(&mut p.rows[0], &["Feb"]);
    add("months", p);
    let mut p = made(&[0], &[], &[3], &[]);
    let years = PField { col: 0, name: "Years".into(), group: DateGroup::Years, sort: ItemSort::Desc, ..Default::default() };
    p.rows[0].group = DateGroup::Quarters;
    p.rows.insert(0, years);
    add("years_and_quarters", p);
    let mut p = made(&[0], &[], &[3], &[]);
    hide(&mut p.rows[0], &["01/01/2023"]);
    add("dates", p);
    // numbers in ranges
    let bands = |start, end, by| Some(Bands { start, end, by });
    for (n, col, b) in [("ranges", 3, bands(None, None, 2.0)), ("ranges_from", 3, bands(Some(3.0), Some(8.0), 2.0)), ("ranges_exact", 3, bands(Some(1.0), Some(9.0), 4.0)), ("ranges_decimal", 4, bands(None, None, 12.5))] {
        let mut p = made(&[col, 2], &[1], &[3], &[]);
        p.rows[0].bands = b;
        add(n, p);
    }
    let mut p = made(&[1], &[], &[3], &[3]);
    p.filters[0].bands = bands(None, None, 3.0);
    hide(&mut p.filters[0], &["1-3", "7-9"]);
    add("ranges_page", p);
    let mut p = made(&[3], &[], &[4], &[]);
    p.rows[0].bands = bands(Some(2.0), None, 3.0);
    p.rows[0].sort = ItemSort::Desc;
    hide(&mut p.rows[0], &["<2"]);
    add("ranges_hidden", p);
    // groups made by hand
    let group = |p: &mut Pivot, col: u32, items: &[&str]| {
        let src = read_source(&sales(), &source()).unwrap();
        let all = field_items(p, &src, &PField { col, ..Default::default() });
        p.group_items(&src.headers, col, &items.iter().map(|i| i.to_string()).collect::<Vec<_>>(), &all).unwrap()
    };
    let mut p = made(&[1, 2], &[], &[3], &[]);
    group(&mut p, 1, &["North", "South"]);
    add("grouped", p.clone());
    p.rename_group(HAND, "Group1", "Up & <down>");
    group(&mut p, 1, &["West"]);
    p.rows[0].collapsed = ["Up & <down>".to_string()].into();
    p.rows[0].sort = ItemSort::Desc;
    add("grouped_named", p.clone());
    p.rows.remove(1);
    add("grouped_alone", p.clone());
    p.rows.remove(0);
    add("grouped_unused", p);
    let mut p = made(&[2], &[3], &[4], &[0]);
    group(&mut p, 3, &["1", "2", "9"]);
    group(&mut p, 3, &["5", "6"]);
    group(&mut p, 0, &["01/01/2023", "18/01/2023"]);
    p.cols[0].hidden = ["Group2".to_string()].into();
    add("grouped_numbers", p);
    // groups of groups
    let mut p = made(&[6, 1], &[], &[3], &[]);
    group(&mut p, 1, &["North", "South"]);
    group(&mut p, 1, &["West"]);
    group(&mut p, HAND, &["Group2", "East"]);
    p.rename_group(HAND + 1, "Group3", "Sides");
    add("groups_of_groups", p.clone());
    p.rows.retain(|f| f.col != HAND);
    add("groups_of_groups_outer", p);
    // dates in all the ways there are
    use DateGroup::{Hours, Minutes, Months, Quarters, Runs, Seconds, YearDays, Years};
    let limits = |a: Option<&str>, b: Option<&str>, by| Some(Bands { start: a.map(day), end: b.map(day), by });
    for (n, gs, b) in [
        ("dates_days", vec![YearDays], None),
        ("dates_months_days", vec![Months, YearDays], None),
        ("dates_from", vec![Years, Months], limits(Some("01/03/2023"), None, 1.0)),
        ("dates_between", vec![Months], limits(Some("15/02/2023"), Some("30/06/2024"), 1.0)),
        ("dates_weeks", vec![Runs], limits(None, None, 7.0)),
        ("dates_weeks_from", vec![Runs], limits(Some("02/01/2023"), Some("31/12/2024"), 28.0)),
        ("dates_hours", vec![YearDays, Hours, Minutes, Seconds], None),
    ] {
        let mut p = made(&[2], &[], &[3], &[]);
        for (k, g) in gs.iter().enumerate() {
            let name = if k + 1 == gs.len() { "Date".into() } else { g.name().to_string() };
            p.rows.push(PField { col: 0, name, group: *g, bands: b, ..Default::default() });
        }
        if gs.len() == 1 {
            p.rows.remove(0);
        }
        add(n, p);
    }
    // each field its own subtotals and form
    let mut p = made(&[1, 2, 5], &[6], &[3], &[]);
    p.rows[0].subs = Subtotals::By(vec![Agg::Sum, Agg::Average, Agg::Max, Agg::CountNums]);
    p.rows[1].subs = Subtotals::None;
    add("subtotals_chosen", p.clone());
    p.rows[0].subs = Subtotals::By(vec![Agg::Count]);
    p.rows[1].subs = Subtotals::Report;
    p.rows[1].top = Some(false);
    add("subtotals_one", p.clone());
    p.data_rows = true;
    p.values.push(PValue { col: 4, name: "Sum of Net".into(), ..Default::default() });
    add("subtotals_values_down", p);
    let mut p = made(&[1], &[2, 5], &[3], &[]);
    p.cols[0].subs = Subtotals::By(vec![Agg::Min, Agg::VarP]);
    add("subtotals_columns", p);
    let mut p = made(&[1, 2, 5], &[], &[3], &[]);
    p.subtotals = false;
    p.rows[1].subs = Subtotals::Automatic;
    add("subtotals_inner_only", p);
    for (n, all, one, two) in [("forms_a", PLayout::Compact, PLayout::Compact, PLayout::Tabular), ("forms_b", PLayout::Tabular, PLayout::Outline, PLayout::Compact), ("forms_c", PLayout::Compact, PLayout::Outline, PLayout::Compact)] {
        let mut p = made(&[1, 2, 5, 6], &[], &[3], &[]);
        p.layout = all;
        p.rows[0].form = Some(one).filter(|x| *x != all);
        p.rows[1].form = Some(two).filter(|x| *x != all);
        add(n, p);
    }
    for (n, layout) in [("gaps", PLayout::Compact), ("gaps_tabular", PLayout::Tabular)] {
        let mut p = made(&[1, 2, 5], &[], &[3, 4], &[]);
        p.layout = layout;
        p.rows[0].gap = true;
        p.rows[1].gap = n == "gaps";
        add(n, p);
    }
    // items with nothing in the source
    let mut p = made(&[1, 0], &[], &[3], &[]);
    p.rows[1].group = Quarters;
    p.rows[1].all = true;
    add("all_quarters", p);
    let mut p = made(&[0, 1], &[], &[3], &[]);
    p.rows[0].bands = limits(Some("01/01/2022"), Some("31/12/2023"), 1.0);
    p.rows[0].group = Years;
    p.rows[0].all = true;
    add("all_years_outside", p);
    let mut p = made(&[3], &[2], &[4], &[]);
    p.rows[0].bands = bands(Some(-5.0), Some(15.0), 5.0);
    p.rows[0].all = true;
    add("all_ranges", p);
    // other names
    let mut p = made(&[1, 5], &[2], &[3], &[6]);
    p.rows[0].names = [("West".to_string(), "Atlantic <side>".to_string())].into();
    p.cols[0].names = [("Apples".to_string(), "Zesty".to_string())].into();
    p.filters[0].names = [("Jan".to_string(), "First".to_string())].into();
    hide(&mut p.filters[0], &["Feb", "Mar"]);
    add("renamed", p);
    // sorted by the second value
    let mut p = made(&[1], &[], &[3, 4], &[]);
    p.rows[0].sort = ItemSort::ValueDesc;
    p.rows[0].sort_by = "Sum of Net <£>".into();
    add("sorted_by_second", p);
    for (n, wrap, over) in [("pages_wrapped", 2, false), ("pages_over", 2, true), ("pages_across", 0, true)] {
        let mut p = made(&[1], &[], &[3], &[2, 5, 6]);
        (p.page_wrap, p.page_over) = (wrap, over);
        add(n, p);
    }
    // calculated items
    let item = |p: &mut Pivot, col: u32, name: &str, formula: &str| p.set_item(&read_source(&sales(), &source()).unwrap(), CalcItem { col, name: name.into(), formula: formula.into() });
    let mut p = made(&[1, 2], &[], &[3], &[]);
    item(&mut p, 1, "Up & down", "North+South");
    add("items", p.clone());
    item(&mut p, 2, "Best", "MAX(Apples,Pears,Product[Plums])*2");
    item(&mut p, 1, "Gap", "Region[1]-Region[-1]");
    p.cols.push(PField { col: 5, name: "Paid".into(), ..Default::default() });
    add("items_both", p);
    let mut p = made(&[2], &[1], &[3], &[]);
    group(&mut p, 1, &["North", "South"]);
    item(&mut p, 1, "Rest", "East+West");
    add("items_with_groups", p.clone());
    p.cols.clear();
    add("items_unused", p);
    // and everything values can be shown as
    let from = |s: &str| BaseItem::Item(s.into());
    let regions = ["Region", "Product"];
    for (k, how) in ShowAs::ALL.into_iter().enumerate() {
        for (j, base) in regions.iter().enumerate() {
            if !how.by_field() && j > 0 {
                continue;
            }
            for (i, item) in [BaseItem::Previous, BaseItem::Next, from(["North", "Pears"][j])].into_iter().enumerate() {
                if !how.by_item() && i > 0 {
                    continue;
                }
                let mut p = if k % 2 == 0 { made(&[6, 1], &[2], &[3], &[]) } else { made(&[1, 2], &[], &[3, 4], &[]) };
                let v = &mut p.values[0];
                v.show_as = how;
                if how.by_field() {
                    v.base = base.to_string();
                    v.base_item = item;
                }
                add(Box::leak(format!("shown_{}_{}_{}", k, j, i).into_boxed_str()), p);
            }
        }
    }
    let mut p = made(&[1], &[], &[3], &[]);
    group(&mut p, 1, &["North", "South"]);
    p.values[0].show_as = ShowAs::PctOf;
    p.values[0].base = "Region2".into();
    p.values[0].base_item = from("Group1");
    p.rows.remove(1);
    add("shown_of_group", p.clone());
    // by a field that isn't in the report, it's all #N/A
    p.rows.remove(0);
    p.values[0].base = "Product".into();
    p.values[0].base_item = BaseItem::Previous;
    add("shown_by_none", p);
    v
}

#[test]
fn excel_gets_the_same_table_back() {
    for (n, p) in cases() {
        let mut wb = sales();
        place(&mut wb, p);
        let path = dir().join(format!("{}.xlsx", n));
        let said = tabula::io::save(&wb, &path).unwrap();
        assert!(!said.iter().any(|w| w.contains("PivotTable")), "{}: {:?}", n, said);
        assert_eq!(parts(&path, "xl/pivotTables/pivotTable").len(), 1, "{}", n);
        // Tabula's own settings come back exactly
        let back = tabula::io::open(&path).unwrap();
        assert_eq!(back.sheets[1].pivots, wb.sheets[1].pivots, "{}", n);
        // and so does all that Excel's own form says
        let theirs = tabula::io::open(&as_if_from_excel(&path)).unwrap();
        assert!(theirs.lost.is_empty() && theirs.sheets[1].kept_pivots.is_empty(), "{}: {:?}", n, theirs.sheets[1].kept_pivots.iter().map(|k| &k.why).collect::<Vec<_>>());
        assert_eq!(theirs.sheets[1].pivots.len(), 1, "{}", n);
        let (a, b) = (&wb.sheets[1].pivots[0], &theirs.sheets[1].pivots[0]);
        let (ra, rb) = (compute(a, &read_source(&wb, &a.source).unwrap()), compute(b, &read_source(&theirs, &b.source).unwrap()));
        let cells = |r: &PivotResult| r.cells.iter().map(|c| (c.r, c.c, match &c.v { Value::Text(t) => Value::Text(t.trim().into()), v => v.clone() }, c.fmt.clone())).filter(|c| !c.2.is_empty()).collect::<Vec<_>>();
        assert_eq!(cells(&ra), cells(&rb), "{}", n);
        if n != "empty" {
            assert_eq!(a.out, b.out, "{}", n);
        }
        assert_eq!((a.anchor, a.values_row, a.buttons), (b.anchor, b.values_row, b.buttons), "{}", n);
        let filters = |p: &Pivot| p.rows.iter().chain(&p.cols).map(|f| (f.label.clone(), f.value.clone())).collect::<Vec<_>>();
        assert_eq!((&a.calcs, filters(a)), (&b.calcs, filters(b)), "{}", n);
        // (subtotals can be said of the report or of each field, which comes to the same)
        let forms = |p: &Pivot| [&p.rows, &p.cols].into_iter().flat_map(|l| l.iter().enumerate().map(|(i, f)| {
            let subs = if i + 1 == l.len() { Subtotals::Report } else if f.subs == Subtotals::Report { if p.subtotals { Subtotals::Automatic } else { Subtotals::None } } else { f.subs.clone() };
            let below = subs != Subtotals::Report && subs != Subtotals::None && f.form.unwrap_or(p.layout) != PLayout::Tabular && !f.top.unwrap_or(!p.below);
            let form = (l.len() == 1 || i + 1 < l.len()).then(|| f.form.unwrap_or(p.layout));
            (subs, below, form, f.gap, f.all, f.names.clone(), f.sort_by.clone())
        }).collect::<Vec<_>>()).collect::<Vec<_>>();
        assert_eq!((forms(a), a.page_wrap, a.page_over), (forms(b), b.page_wrap, b.page_over), "{}", n);
        assert_eq!(a.items.iter().map(|i| (i.col, i.name.as_str())).collect::<Vec<_>>(), b.items.iter().map(|i| (i.col, i.name.as_str())).collect::<Vec<_>>(), "{}", n);
        let groups = |p: &Pivot| p.hands.iter().map(|h| {
            let mut g: Vec<_> = h.groups.iter().map(|(n, i)| (n.clone(), i.iter().cloned().collect::<std::collections::BTreeSet<_>>())).collect();
            g.sort();
            (h.name.clone(), h.base, g)
        }).collect::<Vec<_>>();
        assert_eq!(groups(a), groups(b), "{}", n);
        let how = |p: &Pivot| (p.values.iter().map(|v| (v.show_as, v.base.clone(), v.base_item.clone())).collect::<Vec<_>>(), p.rows.iter().chain(&p.cols).chain(&p.filters).map(|f| (f.col, f.bands)).collect::<Vec<_>>());
        assert_eq!(how(a), how(b), "{}", n);
        assert_eq!((a.values_at(true), a.values_at(false)), (b.values_at(true), b.values_at(false)), "{}", n);
        // the buttons are found on opening, and their cells are where the labels are
        assert_eq!((&theirs.sheets[1].pivots[0].toggles.0, &theirs.sheets[1].pivots[0].toggles.1), (&ra.toggles, &ra.drops), "{}", n);
        for t in &ra.toggles {
            let f = &if t.rows { &a.rows } else { &a.cols }[t.field];
            assert_eq!(wb.display(1, a.anchor.0 + t.r, a.anchor.1 + t.c).text, f.caption(&t.label), "{}", n);
        }
    }
}

#[test]
fn filters_and_calculated_fields_are_as_excel_writes_them() {
    let named: std::collections::HashMap<_, _> = cases().into_iter().collect();
    let table = |n: &str| {
        let mut wb = sales();
        place(&mut wb, named[n].clone());
        let path = dir().join(format!("as_{}.xlsx", n));
        tabula::io::save(&wb, &path).unwrap();
        (parts(&path, "xl/pivotTables/pivotTable").remove(0), parts(&path, "xl/pivotCache/pivotCacheDefinition").remove(0))
    };
    // (these two are as in files Excel made: see tests/data/README.md)
    assert!(table("label_begins").0.contains(r#"<filters count="1"><filter fld="1" type="captionBeginsWith" evalOrder="-1" id="1" stringValue1="s"><autoFilter ref="A1"><filterColumn colId="0"><customFilters><customFilter val="s*"/></customFilters></filterColumn></autoFilter></filter></filters>"#));
    let t = table("top_two").0;
    assert!(t.contains(r#"<filters count="1"><filter fld="2" type="count" evalOrder="-1" id="1" iMeasureFld="1"><autoFilter ref="A1"><filterColumn colId="0"><top10 val="2" filterVal="2"/></filterColumn></autoFilter></filter></filters>"#), "{}", t);
    assert!(t.contains("measureFilter=\"1\""));
    let (t, c) = table("calculated");
    assert!(c.contains(r#"<cacheField name="Net each" numFmtId="0" formula="'Net &lt;£&gt;'/Units" databaseField="0"/>"#), "{}", c);
    assert!(t.contains(r#"<pivotField dataField="1" dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" defaultSubtotal="0"/>"#), "{}", t);
    assert!(table("filters_together").0.contains("multipleFieldFilters=\"1\""));
    assert_eq!(PERIODS.len(), 32);
}

#[test]
fn filters_leave_totals_of_what_they_let_through() {
    let wb = sales();
    let src = read_source(&wb, &source()).unwrap();
    let total = |p: &Pivot| -> f64 {
        let r = compute(p, &src);
        let last = r.height - 1;
        r.cells.iter().find(|c| c.r == last && c.c == 1).and_then(|c| c.v.as_number_opt()).unwrap()
    };
    let mut p = made(&[1, 2], &[], &[3], &[]);
    let all = total(&p);
    // each region's own best product
    p.rows[1].value = Some(ValueFilter { by: "Sum of Units".into(), test: ValueTest::Top { bottom: false, n: 1.0, unit: TopUnit::Items } });
    let r = compute(&p, &src);
    let shown: Vec<String> = r.row_items.iter().filter(|l| l.leaf).map(|l| l.path.join(" ")).collect();
    assert_eq!(shown.len(), 4, "{:?}", shown);
    assert!(total(&p) < all);
    let behind = detail_rows(&p, &src, &["East".into()], &[]);
    let sum: f64 = behind.iter().map(|i| src.records[*i][3].0.as_number_opt().unwrap()).sum();
    let east = r.cells.iter().find(|c| (c.r, c.c) == (1, 1)).unwrap().v.clone();
    assert_eq!(Value::Number(sum), east);
    // a calculated field works from totals, not from the lines above it
    let mut p = made(&[1], &[], &[3, 4], &[]);
    p.calcs = vec![CalcField { name: "Each".into(), formula: "'Net <£>'/Units".into() }];
    p.values.push(PValue { col: CALC, name: "Sum of Each".into(), ..Default::default() });
    let r = compute(&p, &src);
    let at = |row: u32, c: u32| r.cells.iter().find(|x| (x.r, x.c) == (row, c)).unwrap().v.as_number_opt().unwrap();
    for row in 1..r.height {
        assert!((at(row, 3) - at(row, 2) / at(row, 1)).abs() < 1e-12);
    }
}

#[test]
fn the_report_is_described_line_by_line() {
    let mut wb = sales();
    place(&mut wb, made(&[1, 2], &[], &[3], &[5]));
    let path = dir().join("lines.xlsx");
    tabula::io::save(&wb, &path).unwrap();
    let t = parts(&path, "xl/pivotTables/pivotTable").remove(0);
    assert!(t.contains("<location ref=\"B5:C22\" firstHeaderRow=\"1\" firstDataRow=\"1\" firstDataCol=\"1\" rowPageCount=\"1\" colPageCount=\"1\"/>"), "{}", t);
    assert!(t.contains("<rowFields count=\"2\"><field x=\"1\"/><field x=\"2\"/></rowFields><rowItems count=\"17\"><i><x/></i><i r=\"1\"><x/></i><i r=\"1\"><x v=\"1\"/></i><i r=\"1\"><x v=\"2\"/></i><i><x v=\"1\"/></i>"), "{}", t);
    assert!(t.contains("<i t=\"grand\"><x/></i></rowItems><colItems count=\"1\"><i/></colItems>"), "{}", t);
    let c = parts(&path, "xl/pivotCache/pivotCacheDefinition").remove(0);
    assert!(c.contains("refreshOnLoad=\"1\"") && c.contains("<worksheetSource ref=\"A1:G61\" sheet=\"Sales &amp; more\"/>"), "{}", c);
    assert!(c.contains("<cacheField name=\"Net &lt;£&gt;\"") && c.contains("<sharedItems count=\"4\"><s v=\"North\"/>"), "{}", c);
    let b = parts(&path, "xl/workbook.xml").remove(0);
    assert!(b.contains("<pivotCaches><pivotCache cacheId=\"1\" r:id=\"rIdPivotCache1\"/></pivotCaches>"), "{}", b);
}

#[test]
fn years_and_months_become_two_fields() {
    let mut wb = sales();
    let mut p = made(&[0], &[], &[3], &[]);
    p.rows[0].group = DateGroup::YearMonths;
    place(&mut wb, p);
    let path = dir().join("year_months.xlsx");
    assert!(tabula::io::save(&wb, &path).unwrap().is_empty());
    assert_eq!(tabula::io::open(&path).unwrap().sheets[1].pivots, wb.sheets[1].pivots);
    let b = tabula::io::open(&as_if_from_excel(&path)).unwrap();
    assert_eq!(b.sheets[1].pivots[0].rows.iter().map(|f| (f.name.as_str(), f.group)).collect::<Vec<_>>(), [("Years", DateGroup::Years), ("Date", DateGroup::Months)]);
    // something in the way of the longer table: it stays as cells, and says so
    wb.set_input(1, 38, 1, "Notes");
    let said = tabula::io::save(&wb, &path).unwrap();
    assert!(said.iter().any(|w| w.contains("ordinary cells") && w.contains("take more rows")), "{:?}", said);
    assert!(parts(&path, "xl/pivotTables/").is_empty());
    assert_eq!(tabula::io::open(&path).unwrap().sheets[1].pivots, wb.sheets[1].pivots);
}

#[test]
fn tables_give_their_name_and_deleted_tables_stay_deleted() {
    let mut wb = sales();
    tabula::tables::create(&mut wb, 0, Range::new(0, 0, 60, 6), true, None).unwrap();
    let name = wb.sheets[0].tables[0].name.clone();
    let mut p = made(&[1], &[], &[3], &[]);
    p.named = name.clone();
    place(&mut wb, p.clone());
    p.name = "PivotTable2".into();
    p.anchor = (2, 6);
    place(&mut wb, p);
    let path = dir().join("named.xlsx");
    tabula::io::save(&wb, &path).unwrap();
    let c = parts(&path, "xl/pivotCache/pivotCacheDefinition");
    assert_eq!(c.len(), 1, "one cache does for both");
    assert!(c[0].contains(&format!("<worksheetSource name=\"{}\"/>", name)), "{}", c[0]);
    let mut b = tabula::io::open(&as_if_from_excel(&path)).unwrap();
    assert_eq!(b.sheets[1].pivots.iter().map(|p| p.named.as_str()).collect::<Vec<_>>(), [&name, &name]);
    // it follows its table
    b.sheets[0].tables[0].range.r2 = 50;
    follow(&mut b);
    assert_eq!(b.sheets[1].pivots[0].source.range.r2, 50);
    // one deleted in Excel, where Tabula's note still has both
    let gone = dir().join("one_gone.xlsx");
    let mut z = zip::ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
    let mut w = zip::ZipWriter::new(std::fs::File::create(&gone).unwrap());
    for i in 0..z.len() {
        let mut f = z.by_index(i).unwrap();
        let name = f.name().to_string();
        let mut s = vec![];
        std::io::copy(&mut f, &mut s).unwrap();
        if name.contains("worksheets/_rels/sheet2") {
            s = regex::Regex::new(r#"<Relationship Id="rIdPivot2"[^>]*>"#).unwrap().replace(&String::from_utf8(s).unwrap(), "").to_string().into_bytes();
        }
        w.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        std::io::Write::write_all(&mut w, &s).unwrap();
    }
    w.finish().unwrap();
    let b = tabula::io::open(&gone).unwrap();
    assert_eq!(b.sheets[1].pivots.iter().map(|p| p.name.as_str()).collect::<Vec<_>>(), ["PivotTable1"]);
}

fn data(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(name)
}

/// Excel's figures, against what Tabula makes of the same source.
fn check(name: &str) -> Workbook {
    let wb = tabula::io::open(&data(name)).unwrap();
    let mut n = 0;
    for (si, sh) in wb.sheets.iter().enumerate() {
        for p in &sh.pivots {
            let res = compute(p, &read_source(&wb, &p.source).unwrap());
            for (r, c) in res.keys.keys() {
                let want = res.cells.iter().find(|x| (x.r, x.c) == (*r, *c)).map(|x| x.v.clone()).unwrap_or(Value::Empty);
                let have = wb.sheets[si].value(p.anchor.0 + r, p.anchor.1 + c);
                match (&have, &want) {
                    (Value::Number(a), Value::Number(b)) => assert!((a - b).abs() < 1e-9 * a.abs().max(1.0), "{} {} {:?}", name, p.name, (r, c)),
                    _ => assert_eq!(have, want, "{} {} {:?}", name, p.name, (r, c)),
                }
                n += 1;
            }
        }
    }
    assert!(n > 0, "{}", name);
    wb
}

#[test]
fn excels_own_tables_are_live() {
    let wb = check("pivots_sample.xlsx");
    let all: Vec<&Pivot> = wb.sheets.iter().flat_map(|s| &s.pivots).collect();
    assert_eq!(all.len(), 2);
    // (one of them with a filter that lets several items through)
    assert!(all.iter().any(|p| p.filters.len() == 1 && !p.filters[0].hidden.is_empty()));
    let wb = check("pivots_nested_dates.xlsx");
    let p = wb.sheets.iter().flat_map(|s| &s.pivots).next().unwrap();
    assert_eq!(p.rows.iter().map(|f| f.group).collect::<Vec<_>>(), [DateGroup::Years, DateGroup::Quarters, DateGroup::Months]);
    assert_eq!(p.values.len(), 2);
    check("pivots_compact.xlsx");
    let wb = check("pivots_values_down.xlsx");
    let down: Vec<&Pivot> = wb.sheets.iter().flat_map(|s| &s.pivots).filter(|p| p.values_at(true).is_some()).collect();
    assert_eq!(down.len(), 2);
    assert!(down.iter().all(|p| p.values_at(true) == Some(1) && p.rows.len() == 1));
    let wb = check("pivots_collapsed.xlsx");
    // one of them shows its top ten products
    let top = wb.sheets.iter().flat_map(|s| &s.pivots).find(|p| p.rows[0].value.is_some()).unwrap();
    assert_eq!(top.rows[0].value, Some(ValueFilter { by: "Sum of Qtr 1".into(), test: ValueTest::Top { bottom: false, n: 10.0, unit: TopUnit::Items } }));
    let wb2 = check("pivots_calculated_lo.xlsx");
    let calcs = &wb2.sheets.iter().flat_map(|s| &s.pivots).next().unwrap().calcs;
    assert_eq!(calcs.iter().map(|c| c.formula.as_str()).collect::<Vec<_>>(), ["A*B", "Field1 * 2"]);
    // every product but the first is collapsed
    let p = wb.sheets.iter().flat_map(|s| &s.pivots).find(|p| p.rows.len() == 2 && p.rows[0].value.is_none()).unwrap();
    let (open, shut): (Vec<&Toggle>, Vec<&Toggle>) = p.toggles.0.iter().partition(|t| !t.collapsed);
    assert_eq!(open.iter().map(|t| t.label.as_str()).collect::<Vec<_>>(), ["Alice Mutton"]);
    assert!(shut.len() > 20 && p.values_row);
    // numbers in ranges, items grouped by hand, and percentages of an item
    let wb = check("pivots_number_groups.xlsx");
    let p = wb.sheets.iter().flat_map(|s| &s.pivots).next().unwrap();
    assert_eq!(p.rows[0].bands, Some(Bands { start: None, end: None, by: 15000.0 }));
    let wb = check("pivots_hand_groups.xlsx");
    let p = wb.sheets.iter().flat_map(|s| &s.pivots).next().unwrap();
    assert_eq!((p.rows[0].col, p.hands[0].base, p.hands[0].groups.len()), (HAND, 0, 3));
    let wb = check("pivots_percent_of.xlsx");
    let all: Vec<&Pivot> = wb.sheets.iter().flat_map(|s| &s.pivots).collect();
    assert_eq!(all.len(), 5);
    assert!(all.iter().all(|p| p.values[0].show_as == ShowAs::PctOf && p.values[0].base == "Name" && p.values[0].base_item == BaseItem::Item("Bearclaw".into())));
    let wb = check("pivots_date_ranges.xlsx");
    let p = wb.sheets.iter().flat_map(|s| &s.pivots).next().unwrap();
    // 16 May 1958 to 11 June 2009
    assert_eq!((p.rows[0].group, p.rows[0].bands), (DateGroup::Years, Some(Bands { start: Some(21321.0), end: Some(39975.0), by: 1.0 })));
    let wb = check("pivots_chosen_subtotals.xlsx");
    let p = wb.sheets.iter().flat_map(|s| &s.pivots).find(|p| p.name == "PivotTableSubtotals").unwrap();
    assert_eq!(p.rows[0].subs, Subtotals::By(vec![Agg::Sum, Agg::Count, Agg::Average]));
    let wb = check("pivots_two_by_two.xlsx");
    assert_eq!(wb.sheets[0].pivots[0].layout, PLayout::Outline);
}

#[test]
fn numbers_group_into_ranges() {
    let wb = sales();
    let src = read_source(&wb, &source()).unwrap();
    let labels = |col: u32, start, end, by| {
        let mut p = made(&[col], &[], &[3], &[]);
        p.rows[0].bands = Some(Bands { start, end, by });
        field_items(&p, &src, &p.rows[0])
    };
    // units run from 1 to 9
    assert_eq!(labels(3, None, None, 3.0), ["1-3", "4-6", "7-9"]);
    assert_eq!(labels(3, None, None, 5.0), ["1-5", "6-10"]);
    // the highest number doesn't start a range of its own
    assert_eq!(labels(3, None, None, 4.0), ["1-4", "5-9"]);
    assert_eq!(labels(3, Some(0.0), Some(9.0), 3.0), ["0-2", "3-5", "6-9"]);
    assert_eq!(labels(3, Some(4.0), Some(6.0), 2.0), ["<4", "4-6", ">6"]);
    assert_eq!(labels(3, None, None, 1.0)[..3], ["1", "2", "3"]);
    // prices have pence, so each range stops where the next starts
    assert_eq!(labels(4, Some(10.0), None, 20.0), ["10-30", "30-50", "50-70"]);
    // text can't be in ranges
    assert_eq!(labels(1, None, None, 5.0), ["East", "North", "South", "West"]);
}

#[test]
fn groups_are_made_changed_and_broken_up() {
    let wb = sales();
    let src = read_source(&wb, &source()).unwrap();
    let mut p = made(&[1, 2], &[], &[3], &[]);
    let all = field_items(&p, &src, &p.rows[0]);
    let s = |l: &[&str]| l.iter().map(|x| x.to_string()).collect::<Vec<_>>();
    let total = |p: &Pivot, path: &[&str]| {
        let r = compute(p, &src);
        let at = r.keys.iter().find(|k| k.1.0 == s(path)).unwrap().0;
        r.cells.iter().find(|c| (c.r, c.c) == *at).unwrap().v.as_number_opt().unwrap()
    };
    let north_south = total(&p, &["North"]) + total(&p, &["South"]);
    assert_eq!(p.group_items(&src.headers, 1, &s(&["North", "South"]), &all).as_deref(), Some("Group1"));
    assert_eq!(p.rows.iter().map(|f| f.name.as_str()).collect::<Vec<_>>(), ["Region2", "Region", "Product"]);
    assert_eq!(total(&p, &["Group1"]), north_south);
    assert_eq!(field_items(&p, &src, &p.rows[0]), ["East", "Group1", "West"]);
    // taking one of them for another group leaves the other where it was
    assert_eq!(p.group_items(&src.headers, 1, &s(&["South", "West"]), &all).as_deref(), Some("Group2"));
    assert_eq!(p.hands[0].groups, [("Group1".to_string(), s(&["North"])), ("Group2".to_string(), s(&["South", "West"]))]);
    p.rename_group(HAND, "Group2", "Warm");
    assert_eq!(field_items(&p, &src, &p.rows[0]), ["East", "Group1", "Warm"]);
    p.ungroup_items(HAND, &s(&["Warm"]));
    assert_eq!(field_items(&p, &src, &p.rows[0]), ["East", "Group1", "South", "West"]);
    // the last one takes the field with it
    p.ungroup_items(HAND, &s(&["Group1"]));
    assert!(p.hands.is_empty());
    assert_eq!(p.rows.iter().map(|f| f.name.as_str()).collect::<Vec<_>>(), ["Region", "Product"]);
}

/// Sales by quarter and shop, small enough to work out by eye.
fn shops() -> (Workbook, SourceData, Pivot) {
    let mut wb = Workbook::new();
    let rows = [("Shop", "Quarter", "Sold"), ("A", "Q1", "10"), ("A", "Q2", "30"), ("A", "Q4", "20"), ("B", "Q1", "40"), ("B", "Q2", "40"), ("B", "Q3", "60")];
    for (r, (a, b, c)) in rows.iter().enumerate() {
        for (k, t) in [a, b, c].iter().enumerate() {
            wb.set_input(0, r as u32, k as u32, t);
        }
    }
    let at = DataRef::new(&wb.sheets[0].name.clone(), Range::new(0, 0, 6, 2));
    let src = read_source(&wb, &at).unwrap();
    let mut p = Pivot::new("P", at, (0, 5));
    p.add(&src, 1, Area::Rows, None);
    p.add(&src, 0, Area::Columns, None);
    p.add(&src, 2, Area::Values, None);
    (wb, src, p)
}

#[test]
fn values_are_shown_as_excel_works_them_out() {
    let (_wb, src, mut p) = shops();
    // each row of figures: shop A, shop B and the total
    let grid = |p: &Pivot| -> Vec<String> {
        let r = compute(p, &src);
        let mut rows: Vec<u32> = r.keys.keys().map(|k| k.0).collect();
        rows.sort();
        rows.dedup();
        let show = |v: &Value| match v {
            Value::Number(n) => format!("{}", (n * 1000.0).round() / 1000.0),
            Value::Error(e) => e.as_str().to_string(),
            _ => "-".into(),
        };
        rows.iter().map(|r0| {
            let mut c: Vec<_> = r.cells.iter().filter(|c| c.r == *r0 && r.keys.contains_key(&(c.r, c.c))).collect();
            c.sort_by_key(|c| c.c);
            c.iter().map(|c| show(&c.v)).collect::<Vec<_>>().join(" ")
        }).collect()
    };
    let mut set = |how, base: &str, item| {
        p.values[0].show_as = how;
        p.values[0].base = base.into();
        p.values[0].base_item = item;
        grid(&p)
    };
    use BaseItem::*;
    assert_eq!(set(ShowAs::Normal, "", Previous), ["10 40 50", "30 40 70", "- 60 60", "20 - 20", "60 140 200"]);
    assert_eq!(set(ShowAs::PctRow, "", Previous), ["0.2 0.8 1", "0.429 0.571 1", "0 1 1", "1 0 1", "0.3 0.7 1"]);
    assert_eq!(set(ShowAs::Diff, "Quarter", Previous), ["- - -", "20 0 20", "-30 20 -10", "20 -60 -40", "- - -"]);
    assert_eq!(set(ShowAs::PctDiff, "Quarter", Previous), ["- - -", "2 0 0.4", "#NULL! 0.5 -0.143", "- #NULL! -0.667", "- - -"]);
    assert_eq!(set(ShowAs::PctOf, "Quarter", Item("Q1".into())), ["1 1 1", "3 1 1.4", "#NULL! 1.5 1.2", "2 #NULL! 0.4", "- - -"]);
    assert_eq!(set(ShowAs::Diff, "Shop", Next), ["-30 - -", "-10 - -", "-60 - -", "20 - -", "-80 - -"]);
    assert_eq!(set(ShowAs::Diff, "Quarter", Item("Q9".into()))[0], "#N/A #N/A #N/A");
    assert_eq!(set(ShowAs::Running, "Quarter", Previous), ["10 40 50", "40 80 120", "40 140 180", "60 140 200", "- - -"]);
    assert_eq!(set(ShowAs::Running, "Shop", Previous), ["10 50 -", "30 70 -", "- 60 -", "20 20 -", "60 200 -"]);
    assert_eq!(set(ShowAs::PctRunning, "Quarter", Previous), ["0.167 0.286 0.25", "0.667 0.571 0.6", "0.667 1 0.9", "1 1 1", "- - -"]);
    // B's first two quarters share a rank, and the next follows straight on
    assert_eq!(set(ShowAs::RankAsc, "Quarter", Previous), ["1 1 2", "3 1 4", "- 2 3", "2 - 1", "- - -"]);
    assert_eq!(set(ShowAs::RankDesc, "Quarter", Previous), ["3 2 3", "1 2 1", "- 1 2", "2 - 4", "- - -"]);
    assert_eq!(set(ShowAs::PctParentRow, "", Previous), ["0.167 0.286 0.25", "0.5 0.286 0.35", "0 0.429 0.3", "0.333 0 0.1", "1 1 1"]);
    assert_eq!(set(ShowAs::Index, "", Previous)[0], "0.667 1.143 1");
    assert_eq!(set(ShowAs::Running, "Nothing", Previous)[4], "#N/A #N/A #N/A");
    // one field inside another
    let mut p = p.clone();
    p.cols.clear();
    p.add(&src, 0, Area::Rows, Some(0));
    let mut set = |how, base: &str, item| {
        p.values[0].show_as = how;
        p.values[0].base = base.into();
        p.values[0].base_item = item;
        grid(&p)
    };
    assert_eq!(set(ShowAs::Normal, "", Previous), ["60", "10", "30", "20", "140", "40", "40", "60", "200"]);
    assert_eq!(set(ShowAs::PctParentRow, "", Previous), ["0.3", "0.167", "0.5", "0.333", "0.7", "0.286", "0.286", "0.429", "1"]);
    assert_eq!(set(ShowAs::PctParent, "Shop", Previous), ["1", "0.167", "0.5", "0.333", "1", "0.286", "0.286", "0.429", "-"]);
    assert_eq!(set(ShowAs::Running, "Quarter", Previous), ["-", "10", "40", "60", "-", "40", "80", "140", "-"]);
    assert_eq!(set(ShowAs::Running, "Shop", Previous), ["60", "10", "30", "20", "200", "50", "70", "60", "-"]);
    assert_eq!(set(ShowAs::Diff, "Shop", Item("A".into())), ["-", "-", "-", "-", "80", "30", "10", "#N/A", "-"]);
}

fn day(t: &str) -> f64 {
    tabula::value::parse_number_text(t).unwrap().0
}

/// What's in a report's cells, line by line.
fn text(p: &Pivot, src: &SourceData) -> Vec<String> {
    let r = compute(p, src);
    (0..r.height)
        .map(|row| {
            let mut c: Vec<_> = r.cells.iter().filter(|c| c.r == row).collect();
            c.sort_by_key(|c| c.c);
            c.iter().map(|c| match &c.v { Value::Number(n) => format!("{}", (n * 100.0).round() / 100.0), Value::Text(t) => t.clone(), Value::Error(e) => e.as_str().into(), _ => "-".into() }).collect::<Vec<_>>().join("|")
        })
        .collect()
}

#[test]
fn calculated_items_count_in_the_totals() {
    let (_wb, src, mut p) = shops();
    // Q1 10 40, Q2 30 40, Q3 - 60, Q4 20 -
    p.set_item(&src, CalcItem { col: 1, name: "Half".into(), formula: "Q1+Quarter['Q2']".into() });
    assert_eq!(text(&p, &src)[2..], ["Q1|10|40|50", "Q2|30|40|70", "Q3|-|60|60", "Q4|20|-|20", "Half|40|80|120", "Grand Total|100|220|320"]);
    // the later one has the last word where two cross
    p.set_item(&src, CalcItem { col: 0, name: "Gap".into(), formula: "A-B".into() });
    assert_eq!(text(&p, &src)[2..], ["Q1|10|40|-30|20", "Q2|30|40|-10|60", "Q3|-|60|-60|0", "Q4|20|-|20|40", "Half|40|80|-40|80", "Grand Total|100|220|-120|200"]);
    // by place, from the first or from its own, and past the end
    p.items.truncate(1);
    p.cols.clear();
    for (f, want) in [("Quarter[1]*2", "Half|100"), ("Quarter[-1]", "Half|20"), ("Quarter[-9]", "Half|#REF!"), ("Q1/(Q2-Q2)", "Half|#DIV/0!"), ("IF(Q1>Q2,1,2)", "Half|2")] {
        p.items[0].formula = f.into();
        assert_eq!(text(&p, &src)[5], want, "{}", f);
    }
    assert!(p.items_clash().is_none());
    p.values[0].agg = Agg::Average;
    assert!(p.items_clash().unwrap().contains("averages"));
    p.remove_item(0);
    assert_eq!(text(&p, &src).len(), 6);
    let order: Vec<String> = ["Q1", "Q 2", "Q3"].map(String::from).into();
    let read = |f: &str| tabula::pivot_calc::read_item(f, &["Quarter"], &order, "Q3").map(|x| x.text("Quarter"));
    assert_eq!(read("'Q 2' - q1*2"), Ok("Quarter['Q 2'] - Quarter[Q1]*2".into()));
    for wrong in ["Q3+1", "Q7", "Shop[A]", "Quarter[", "A1+", ""] {
        assert!(read(wrong).is_err(), "{}", wrong);
    }
}

#[test]
fn lines_take_each_fields_own_form() {
    let (_wb, src, mut p) = shops();
    p.cols.clear();
    p.add(&src, 0, Area::Rows, Some(0));
    p.rows[0].subs = Subtotals::By(vec![Agg::Average, Agg::Max]);
    p.rows[0].gap = true;
    p.rows[0].names = [("A".to_string(), "Main".to_string())].into();
    assert_eq!(text(&p, &src)[1..], ["B", "Q1|40", "Q2|40", "Q3|60", "B Average|46.67", "B Max|60", "", "Main", "Q1|10", "Q2|30", "Q4|20", "Main Average|20", "Main Max|30", "", "Grand Total|200"], "a renamed item goes by its new name");
    p.rows[0].subs = Subtotals::By(vec![Agg::Count]);
    p.rows[0].gap = false;
    p.rows[1].all = true;
    p.layout = PLayout::Outline;
    assert_eq!(text(&p, &src), ["Shop|Quarter|Sum of Sold", "B|3", "Q1|40", "Q2|40", "Q3|60", "Q4|-", "Main|3", "Q1|10", "Q2|30", "Q3|-", "Q4|20", "Grand Total|-|200"]);
    // ticks for items are by what's in the source
    p.rows[0].hidden = ["B".to_string()].into();
    assert_eq!(text(&p, &src)[1], "Main|3");
}

#[test]
fn dates_go_in_the_groups_excel_has() {
    let wb = sales();
    let src = read_source(&wb, &source()).unwrap();
    // from 1 January 2023, every 17 days, to 30 September 2025
    let labels = |g, start: Option<&str>, end: Option<&str>, by, all| {
        let mut p = made(&[0], &[], &[3], &[]);
        p.rows[0].group = g;
        p.rows[0].all = all;
        p.rows[0].bands = Some(Bands { start: start.map(day), end: end.map(day), by });
        field_items(&p, &src, &p.rows[0])
    };
    let l = labels(DateGroup::YearDays, None, None, 1.0, false);
    assert_eq!(l[..2], ["1-Jan", "10-Jan"]);
    assert_eq!(labels(DateGroup::YearDays, None, None, 1.0, true).len(), 368);
    let l = labels(DateGroup::Runs, Some("02/01/2023"), None, 7.0, false);
    assert_eq!(l[..2], ["<02/01/2023", "16/01/2023 - 22/01/2023"]);
    // the last day chosen is in
    let l = labels(DateGroup::Years, Some("18/01/2023"), Some("30/09/2024"), 1.0, false);
    assert_eq!(l, ["<18/01/2023", "2023", "2024", ">30/09/2024"]);
    assert_eq!(labels(DateGroup::Hours, None, None, 1.0, true)[1..4], ["12 AM", "1 AM", "2 AM"]);
}

#[test]
fn groups_go_into_groups() {
    let wb = sales();
    let src = read_source(&wb, &source()).unwrap();
    let mut p = made(&[1], &[], &[3], &[]);
    let s = |l: &[&str]| l.iter().map(|x| x.to_string()).collect::<Vec<_>>();
    let all = field_items(&p, &src, &p.rows[0]);
    p.group_items(&src.headers, 1, &s(&["North", "South"]), &all);
    let all = field_items(&p, &src, &p.rows[0]);
    p.group_items(&src.headers, HAND, &s(&["Group1", "East"]), &all);
    assert_eq!(p.rows.iter().map(|f| f.name.as_str()).collect::<Vec<_>>(), ["Region3", "Region2", "Region"]);
    assert_eq!(field_items(&p, &src, &p.rows[0]), ["Group2", "West"]);
    p.rename_group(HAND, "Group1", "Poles");
    assert_eq!(p.hands[1].groups[0].1, s(&["Poles", "East"]));
    // without the inner groups there's nothing for the outer ones to hold
    p.ungroup_items(HAND, &s(&["Poles"]));
    assert!(p.hands.is_empty(), "{:?}", p.hands);
    assert_eq!(p.rows.len(), 1);
}

#[test]
fn what_tabula_has_not_got_is_kept() {
    let mut wb = tabula::io::open(&data("pivots_wrong_formula.xlsx")).unwrap();
    let (si, k) = wb.sheets.iter().enumerate().find_map(|(i, s)| s.kept_pivots.first().map(|k| (i, k.clone()))).unwrap();
    assert!(k.why.contains("calculated field"), "{}", k.why);
    assert!(wb.sheets.iter().all(|s| s.pivots.is_empty()));
    // a row above it moves it down
    tabula::ops::insert_delete(&mut wb, si, tabula::formula::refs::Axis::Rows, 0, 1);
    let path = dir().join("kept.xlsx");
    tabula::io::save(&wb, &path).unwrap();
    let t = parts(&path, "xl/pivotTables/pivotTable").remove(0);
    let want = Range::new(k.at.r1 + 1, k.at.c1, k.at.r2 + 1, k.at.c2).to_a1();
    assert!(t.contains(&format!("ref=\"{}\"", want)), "{}", t);
    assert!(!t.contains("<formats"));
    assert_eq!(parts(&path, "xl/pivotCache/pivotCacheRecords").len(), 1);
    let b = tabula::io::open(&path).unwrap();
    assert_eq!(b.sheets[si].kept_pivots.len(), 1);
    let rest = |c: &str| regex::Regex::new("<worksheetSource[^>]*>").unwrap().replace(c, "").to_string();
    assert_eq!(rest(&b.sheets[si].kept_pivots[0].cache), rest(&wb.sheets[si].kept_pivots[0].cache));
    // other formats can't have it, and say so
    assert!(tabula::io::losses(&wb, "ods").iter().any(|l| l.contains("PivotTables")));
    // with its cells cleared, it's gone
    let mut b = b;
    for at in b.sheets[si].kept_pivots.iter().map(|k| k.at).collect::<Vec<_>>() {
        for r in at.r1..=at.r2 {
            for c in at.c1..=at.c2 {
                b.sheets[si].cells.remove(&(r, c));
            }
        }
    }
    tabula::io::save(&b, &path).unwrap();
    assert!(parts(&path, "xl/pivotTables/").is_empty());
}

#[test]
fn items_ignore_case_and_blank_rows_count() {
    let mut wb = Workbook::new();
    for (r, row) in [["What", "Net"], ["Rent", "1"], ["RENT", "2"], ["", ""], ["Fuel", "4"]].iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_input(0, r as u32, c as u32, v);
        }
    }
    let dr = DataRef::new("Sheet1", Range::new(0, 0, 999, 1));
    let src = read_source(&wb, &dr).unwrap();
    let mut p = Pivot::new("P", dr, (0, 5));
    p.add(&src, 0, Area::Rows, None);
    p.values.push(PValue { col: 1, name: "Net ".into(), ..Default::default() });
    let res = compute(&p, &src);
    let labels: Vec<Value> = res.cells.iter().filter(|c| c.c == 0).map(|c| c.v.clone()).collect();
    assert_eq!(labels, ["Row Labels", "Fuel", "Rent", "(blank)", "Grand Total"].map(|s| Value::Text(s.into())));
    let sums: Vec<Value> = res.cells.iter().filter(|c| c.c == 1).map(|c| c.v.clone()).skip(1).collect();
    assert_eq!(sums, [Value::Number(4.0), Value::Number(3.0), Value::Empty, Value::Number(7.0)]);
    let _: HashSet<String> = p.rows[0].hidden.clone();
}
