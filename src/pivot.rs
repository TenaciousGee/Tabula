//! PivotTables: definition, source reading, aggregation and the cell layout Excel produces
//! (Compact or Tabular form, subtotals, grand totals, report filters, "Show Values As").

use std::collections::{HashMap, HashSet};

use crate::address::Range;
use crate::chart::DataRef;
use crate::numfmt;
pub use crate::pivot_calc::{CALC, CalcField, LabelFilter, ValueFilter};
use crate::pivot_calc::{Calcs, label_from, label_parts, value_from, value_parts};
use crate::value::{Value, XlError};
use crate::workbook::Workbook;

#[derive(Clone, Copy, Debug, PartialEq, Hash, Eq, Default)]
pub enum Agg {
    #[default]
    Sum,
    Count,
    Average,
    Max,
    Min,
    Product,
    CountNums,
    StdDev,
    StdDevP,
    Var,
    VarP,
}

impl Agg {
    pub const ALL: [Agg; 11] = [Agg::Sum, Agg::Count, Agg::Average, Agg::Max, Agg::Min, Agg::Product, Agg::CountNums, Agg::StdDev, Agg::StdDevP, Agg::Var, Agg::VarP];
    pub fn name(&self) -> &'static str {
        match self {
            Agg::Sum => "Sum",
            Agg::Count => "Count",
            Agg::Average => "Average",
            Agg::Max => "Max",
            Agg::Min => "Min",
            Agg::Product => "Product",
            Agg::CountNums => "Count Numbers",
            Agg::StdDev => "StdDev",
            Agg::StdDevP => "StdDevp",
            Agg::Var => "Var",
            Agg::VarP => "Varp",
        }
    }
    pub fn from_name(s: &str) -> Agg {
        Agg::ALL.iter().copied().find(|a| a.name().eq_ignore_ascii_case(s)).unwrap_or_default()
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum ShowAs {
    #[default]
    Normal,
    PctGrand,
    PctCol,
    PctRow,
    PctOf,
    PctParentRow,
    PctParentCol,
    PctParent,
    Diff,
    PctDiff,
    Running,
    PctRunning,
    RankAsc,
    RankDesc,
    Index,
}

impl ShowAs {
    /// In the order Excel lists them.
    pub const ALL: [ShowAs; 15] = [ShowAs::Normal, ShowAs::PctGrand, ShowAs::PctCol, ShowAs::PctRow, ShowAs::PctOf, ShowAs::PctParentRow, ShowAs::PctParentCol, ShowAs::PctParent, ShowAs::Diff, ShowAs::PctDiff, ShowAs::Running, ShowAs::PctRunning, ShowAs::RankAsc, ShowAs::RankDesc, ShowAs::Index];
    /// Whether it goes by the items of a base field.
    pub fn by_field(&self) -> bool {
        self.by_item() || matches!(self, ShowAs::PctParent | ShowAs::Running | ShowAs::PctRunning | ShowAs::RankAsc | ShowAs::RankDesc)
    }
    /// Whether it compares with one item of the base field.
    pub fn by_item(&self) -> bool {
        matches!(self, ShowAs::PctOf | ShowAs::Diff | ShowAs::PctDiff)
    }
    /// Whether it comes out as a percentage.
    pub fn is_share(&self) -> bool {
        !matches!(self, ShowAs::Normal | ShowAs::Diff | ShowAs::Running | ShowAs::RankAsc | ShowAs::RankDesc | ShowAs::Index)
    }
    pub fn name(&self) -> &'static str {
        match self {
            ShowAs::Normal => "No Calculation",
            ShowAs::PctGrand => "% of Grand Total",
            ShowAs::PctCol => "% of Column Total",
            ShowAs::PctRow => "% of Row Total",
            ShowAs::PctOf => "% Of",
            ShowAs::PctParentRow => "% of Parent Row Total",
            ShowAs::PctParentCol => "% of Parent Column Total",
            ShowAs::PctParent => "% of Parent Total",
            ShowAs::Diff => "Difference From",
            ShowAs::PctDiff => "% Difference From",
            ShowAs::Running => "Running Total In",
            ShowAs::PctRunning => "% Running Total In",
            ShowAs::RankAsc => "Rank Smallest to Largest",
            ShowAs::RankDesc => "Rank Largest to Smallest",
            ShowAs::Index => "Index",
        }
    }
}

/// What a difference is from.
#[derive(Clone, Debug, PartialEq, Default)]
pub enum BaseItem {
    #[default]
    Previous,
    Next,
    Item(String),
}

/// Numbers grouped into ranges: from, up to and how wide each is. The lowest and highest of the
/// numbers do where no ends are given. For dates, how they're grouped is said elsewhere, and
/// these are the first and last of them to group.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Bands {
    pub start: Option<f64>,
    pub end: Option<f64>,
    pub by: f64,
}

/// Fields that stand for a column's items grouped by hand are numbered from here.
pub const HAND: u32 = 1 << 19;

/// Items of a column put together by hand, which make a field of their own. Those in no group
/// stand for themselves.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct HandGroups {
    pub name: String,
    /// The source's column, or the field of groups that these put together again.
    pub base: u32,
    /// Each group's name, and the items in it.
    pub groups: Vec<(String, Vec<String>)>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum DateGroup {
    #[default]
    None,
    Years,
    Quarters,
    Months,
    YearMonths,
    /// Whole days, each by its own date.
    Days,
    /// The days of any year, as in "1-Jan".
    YearDays,
    Hours,
    Minutes,
    Seconds,
    /// Runs of so many days, which the field's `bands` give.
    Runs,
}

impl DateGroup {
    pub const ALL: [DateGroup; 11] = [DateGroup::None, DateGroup::Years, DateGroup::Quarters, DateGroup::Months, DateGroup::YearMonths, DateGroup::Days, DateGroup::YearDays, DateGroup::Hours, DateGroup::Minutes, DateGroup::Seconds, DateGroup::Runs];
    pub fn name(&self) -> &'static str {
        match self {
            DateGroup::None => "None",
            DateGroup::Years => "Years",
            DateGroup::Quarters => "Quarters",
            DateGroup::Months => "Months",
            DateGroup::YearMonths => "Years and Months",
            DateGroup::Days => "Dates, without times",
            DateGroup::YearDays => "Days",
            DateGroup::Hours => "Hours",
            DateGroup::Minutes => "Minutes",
            DateGroup::Seconds => "Seconds",
            DateGroup::Runs => "Number of days",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum ItemSort {
    #[default]
    Asc,
    Desc,
    ValueDesc,
    ValueAsc,
    /// The order in `PField::order`, as when items have been dragged about in Excel.
    Manual,
}

impl ItemSort {
    pub const ALL: [ItemSort; 5] = [ItemSort::Asc, ItemSort::Desc, ItemSort::ValueDesc, ItemSort::ValueAsc, ItemSort::Manual];
    pub fn name(&self) -> &'static str {
        match self {
            ItemSort::Asc => "Ascending (A to Z)",
            ItemSort::Desc => "Descending (Z to A)",
            ItemSort::ValueDesc => "By value, largest first",
            ItemSort::ValueAsc => "By value, smallest first",
            ItemSort::Manual => "Manual (as arranged in Excel)",
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum PLayout {
    #[default]
    Compact,
    Tabular,
    /// Each field in its own column, as Tabular, with totals beside the group's name.
    Outline,
}

impl PLayout {
    pub const ALL: [PLayout; 3] = [PLayout::Compact, PLayout::Tabular, PLayout::Outline];
}

/// The totals below or beside each item of an outer field.
#[derive(Clone, Debug, PartialEq, Default)]
pub enum Subtotals {
    /// As the report has them.
    #[default]
    Report,
    None,
    /// By the function each value has.
    Automatic,
    /// A line for each of these.
    By(Vec<Agg>),
}

/// An item worked out from others of its field.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct CalcItem {
    /// The source's column.
    pub col: u32,
    pub name: String,
    pub formula: String,
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct PField {
    /// Column offset within the source range.
    pub col: u32,
    pub name: String,
    pub sort: ItemSort,
    /// Item labels that are filtered out.
    pub hidden: HashSet<String>,
    pub group: DateGroup,
    /// Ranges, for a field of numbers.
    pub bands: Option<Bands>,
    /// The items in the order they were arranged by hand (for `ItemSort::Manual`).
    pub order: Vec<String>,
    /// Items whose detail is hidden (only an outer field has any to hide).
    pub collapsed: HashSet<String>,
    /// Filters by label or date, and by figures, for a row or column field.
    pub label: Option<LabelFilter>,
    pub value: Option<ValueFilter>,
    pub subs: Subtotals,
    /// Whether subtotals go above, and the form it's laid out in, where not as the report has it.
    pub top: Option<bool>,
    pub form: Option<PLayout>,
    /// A blank line after each item.
    pub gap: bool,
    /// Shows items with no data.
    pub all: bool,
    /// What items are called instead of their own names.
    pub names: HashMap<String, String>,
    /// The value it's sorted by; the first when empty.
    pub sort_by: String,
}

impl PField {
    /// What an item is called in the report.
    pub fn caption<'a>(&'a self, item: &'a str) -> &'a str {
        self.names.get(item).map_or(item, |n| n.as_str())
    }
    /// Forgets all that was said of its items, when they're to be different ones.
    pub fn forget_items(&mut self) {
        self.hidden.clear();
        self.collapsed.clear();
        self.order.clear();
        self.names.clear();
        self.label = None;
        self.value = None;
        if self.sort == ItemSort::Manual {
            self.sort = ItemSort::Asc;
        }
    }
    pub fn filtered(&self) -> bool {
        !self.hidden.is_empty() || self.label.is_some() || self.value.is_some()
    }
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct PValue {
    pub col: u32,
    /// Display name such as "Sum of Net".
    pub name: String,
    pub agg: Agg,
    pub show_as: ShowAs,
    /// Number format; empty means automatic (source format for sums, General for counts).
    pub num_fmt: String,
    /// The name of the field that `show_as` goes by, and which of its items.
    pub base: String,
    pub base_item: BaseItem,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum Area {
    Filters,
    Columns,
    #[default]
    Rows,
    Values,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Pivot {
    pub name: String,
    pub source: DataRef,
    /// Top-left cell of the report.
    pub anchor: (u32, u32),
    pub rows: Vec<PField>,
    pub cols: Vec<PField>,
    pub values: Vec<PValue>,
    pub filters: Vec<PField>,
    pub layout: PLayout,
    pub grand_rows: bool,
    pub grand_cols: bool,
    pub subtotals: bool,
    /// Cells written by the last refresh.
    pub out: Option<Range>,
    /// The table or name the source was given by, which it follows; empty for plain cells.
    pub named: String,
    /// Several values run down the rows instead of across the columns.
    pub data_rows: bool,
    /// Where the values stand among the fields of their axis; after them all when absent.
    pub data_at: Option<usize>,
    /// Subtotals go below their groups even in the forms that can have them above.
    pub below: bool,
    /// A line saying "Values" above the names of several values, as older files have.
    pub values_row: bool,
    /// Show the buttons that expand and collapse groups.
    pub buttons: bool,
    pub toggles: Toggles,
    /// Fields worked out from the others.
    pub calcs: Vec<CalcField>,
    /// Columns whose items have been grouped by hand, one for each column at most.
    pub hands: Vec<HandGroups>,
    /// Items worked out from others, in the order they're to be.
    pub items: Vec<CalcItem>,
    /// How many filters go in each column before the next begins (or in each row, when they go
    /// across first); 0 for all.
    pub page_wrap: u32,
    pub page_over: bool,
    /// The slicers and timelines that filter it.
    pub slices: Vec<Slice>,
}

/// What a slicer or timeline does to a report.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Slice {
    /// The name that the slicers (one, or several alike) go by.
    pub cache: String,
    /// The field, with what's hidden of it, or for a timeline the dates between which it counts
    /// as its label filter.
    pub field: PField,
    pub dates: bool,
    /// Whether the field was in the report when last looked at, where what's hidden is its own.
    pub on: bool,
}

/// The labels with something to expand or collapse, found when the report was last worked out.
#[derive(Clone, Debug, Default)]
pub struct Toggles(pub Vec<Toggle>, pub Vec<Drop>);

/// A cell with an arrow for sorting and filtering, and the field it's for (or all of an area's).
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Drop {
    pub r: u32,
    pub c: u32,
    pub area: Area,
    pub field: Option<usize>,
}

impl PartialEq for Toggles {
    fn eq(&self, _: &Toggles) -> bool {
        true
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Toggle {
    /// The label's cell, from the PivotTable's top left.
    pub r: u32,
    pub c: u32,
    /// A row field (or a column field), and which.
    pub rows: bool,
    pub field: usize,
    pub label: String,
    pub collapsed: bool,
}

/// A field, or the values (None), in its place in the Rows or Columns.
pub type Chip = Option<PField>;

/// One of Excel's PivotTables that uses something Tabula hasn't got. Its cells show as they
/// were saved, and the definition goes back into the file untouched.
#[derive(Clone, Debug, PartialEq)]
pub struct KeptPivot {
    pub name: String,
    /// Where the report is, below any filters.
    pub at: Range,
    /// The cells it summarises, when given as cells.
    pub source: Option<DataRef>,
    /// What Tabula hasn't got.
    pub why: String,
    pub table: std::sync::Arc<str>,
    pub cache: std::sync::Arc<str>,
    /// The names of the slicers and timelines that filter it.
    pub slicers: Vec<String>,
    pub records: Option<std::sync::Arc<[u8]>>,
    /// The number formats it refers to by number.
    pub formats: Vec<(u32, String)>,
    /// Its cells were blank to begin with, as they are until Excel first opens some files.
    pub blank: bool,
}

/// PivotTables made from a table or a name use whatever cells that stands for now.
pub fn follow(wb: &mut Workbook) {
    for si in 0..wb.sheets.len() {
        for pi in 0..wb.sheets[si].pivots.len() {
            let p = &wb.sheets[si].pivots[pi];
            if p.named.is_empty() {
                continue;
            }
            let Some(now) = named_cells(wb, si, &p.named).filter(|r| *r != p.source) else { continue };
            wb.sheets[si].pivots[pi].source = now;
        }
    }
}

/// The cells a table (its headings and records) or a name stands for.
pub fn named_cells(wb: &Workbook, si: usize, name: &str) -> Option<DataRef> {
    let table = wb.sheets.iter().find_map(|s| s.tables.iter().find(|t| t.name.eq_ignore_ascii_case(name)).map(|t| DataRef::new(&s.name, t.without_totals())));
    table.or_else(|| crate::names::cells_now(wb, si, name))
}

impl Pivot {
    pub fn new(name: &str, source: DataRef, anchor: (u32, u32)) -> Self {
        Pivot { name: name.into(), source, anchor, rows: vec![], cols: vec![], values: vec![], filters: vec![], layout: PLayout::Compact, grand_rows: true, grand_cols: true, subtotals: true, out: None, named: String::new(), data_rows: false, data_at: None, below: false, values_row: false, buttons: true, toggles: Toggles::default(), calcs: vec![], hands: vec![], items: vec![], page_wrap: 0, page_over: false, slices: vec![] }
    }
    /// The field of the report that's the same as a slicer's.
    pub fn reported(&self, f: &PField) -> Option<&PField> {
        self.rows.iter().chain(&self.cols).chain(&self.filters).find(|x| x.col == f.col && x.group == f.group)
    }
    /// Keeps what its slicers hide in step with its fields: a field that joins the report
    /// brings what a slicer hides, and one that leaves it leaves that to the slicer.
    pub fn settle_slices(&mut self) {
        for i in 0..self.slices.len() {
            let s = self.slices[i].clone();
            if s.dates {
                continue;
            }
            let on = self.reported(&s.field).is_some();
            if on && !s.on && !s.field.hidden.is_empty() {
                for f in self.labelled().filter(|f| f.col == s.field.col && f.group == s.field.group) {
                    f.hidden = s.field.hidden.clone();
                }
            }
            if let Some(f) = self.reported(&s.field).cloned() {
                self.slices[i].field.hidden = f.hidden;
                self.slices[i].field.names = f.names;
                self.slices[i].field.bands = f.bands;
            }
            self.slices[i].on = on;
        }
    }
    /// What slicers hide of fields that aren't in the report, and the dates of timelines.
    fn sliced(&self) -> impl Iterator<Item = &Slice> {
        self.slices.iter().filter(|s| if s.dates { s.field.label.is_some() } else { !s.field.hidden.is_empty() && self.reported(&s.field).is_none() })
    }
    /// The items of a slicer's field that there's something under, whatever it hides itself.
    pub fn slice_has(&self, src: &SourceData, cache: &str) -> HashSet<String> {
        let Some(s) = self.slices.iter().find(|s| s.cache == cache) else { return HashSet::new() };
        let mut p = self.clone();
        p.slices.retain(|x| x.cache != cache);
        for f in p.labelled().filter(|f| f.col == s.field.col && f.group == s.field.group) {
            f.hidden.clear();
        }
        let labels = Labels::new(self, src, &s.field);
        kept(&p, src).iter().map(|k| labels.of(&src.records[k.at]).0).collect()
    }
    pub fn area_fields(&self, a: Area) -> Vec<String> {
        match a {
            Area::Filters | Area::Columns | Area::Rows => self.chips(a).into_iter().map(|c| c.map_or("Σ Values".to_string(), |f| f.name)).collect(),
            Area::Values => self.values.iter().map(|f| f.name.clone()).collect(),
        }
    }
    pub fn uses(&self, col: u32) -> bool {
        self.rows.iter().chain(self.cols.iter()).chain(self.filters.iter()).any(|f| f.col == col) || self.values.iter().any(|v| v.col == col)
    }
    /// The name of a column of the source, or of a calculated field.
    pub fn field_name(&self, headers: &[String], col: u32) -> String {
        if col >= CALC { self.calcs.get((col - CALC) as usize).map(|c| c.name.clone()) } else if let Some(h) = self.hand(col) { Some(h.name.clone()) } else { headers.get(col as usize).cloned() }.unwrap_or_default()
    }
    /// The source's column that a field's items come from, through any groups.
    pub fn root(&self, mut col: u32) -> u32 {
        for _ in 0..=self.hands.len() {
            match self.hand(col) {
                Some(h) => col = h.base,
                None => break,
            }
        }
        col
    }
    /// Adds a calculated item, or changes the formula of the one of that name. It goes after the
    /// field's other items, as in Excel.
    pub fn set_item(&mut self, src: &SourceData, item: CalcItem) {
        if let Some(i) = self.items.iter_mut().find(|i| i.col == item.col && i.name.eq_ignore_ascii_case(&item.name)) {
            i.formula = item.formula;
            return;
        }
        let places: Vec<(bool, usize)> = self.rows.iter().enumerate().map(|(i, f)| (true, i, f)).chain(self.cols.iter().enumerate().map(|(i, f)| (false, i, f))).filter(|x| x.2.col == item.col && matches!(x.2.sort, ItemSort::Asc | ItemSort::Desc | ItemSort::Manual)).map(|x| (x.0, x.1)).collect();
        for (rows, i) in places {
            let f = if rows { &self.rows[i] } else { &self.cols[i] };
            let mut order = field_items(self, src, f);
            order.push(item.name.clone());
            let f = if rows { &mut self.rows[i] } else { &mut self.cols[i] };
            f.sort = ItemSort::Manual;
            f.order = order;
        }
        self.items.push(item);
    }
    pub fn remove_item(&mut self, k: usize) {
        let i = self.items.remove(k);
        for f in self.labelled().filter(|f| f.col == i.col) {
            f.order.retain(|o| *o != i.name);
            f.hidden.remove(&i.name);
            f.names.remove(&i.name);
        }
    }
    /// Why calculated items can't be used as the report is, as in Excel.
    pub fn items_clash(&self) -> Option<&'static str> {
        if self.items.is_empty() {
            return None;
        }
        if self.filters.iter().any(|f| self.items.iter().any(|i| i.col == self.root(f.col))) {
            return Some("a field with calculated items can't be a report filter");
        }
        if self.rows.iter().chain(&self.cols).any(|f| self.items.iter().any(|i| i.col == f.col) && (f.group != DateGroup::None || f.bands.is_some())) {
            return Some("a field with calculated items can't be grouped into ranges or dates");
        }
        if self.values.iter().any(|v| !matches!(v.agg, Agg::Sum | Agg::Count | Agg::CountNums | Agg::Max | Agg::Min)) {
            return Some("averages, products, standard deviations and variances can't be used with calculated items");
        }
        if self.values.iter().enumerate().any(|(i, v)| self.values[..i].iter().any(|w| w.col == v.col)) {
            return Some("a field can't be a value more than once with calculated items");
        }
        if self.rows.iter().chain(&self.cols).any(|f| matches!(f.subs, Subtotals::By(_))) {
            return Some("chosen subtotals can't be used with calculated items");
        }
        None
    }
    /// The groups made by hand that a field stands for.
    pub fn hand(&self, col: u32) -> Option<&HandGroups> {
        if (HAND..CALC).contains(&col) { self.hands.get((col - HAND) as usize) } else { None }
    }
    /// The fields in the rows, columns and filters.
    fn labelled(&mut self) -> impl Iterator<Item = &mut PField> {
        self.rows.iter_mut().chain(self.cols.iter_mut()).chain(self.filters.iter_mut()).chain(self.slices.iter_mut().map(|s| &mut s.field))
    }
    /// Puts items of a column's field together as a new group, and gives its name. The groups'
    /// own field goes outside the column's if it isn't in the report yet.
    pub fn group_items(&mut self, headers: &[String], col: u32, items: &[String], all: &[String]) -> Option<String> {
        if col >= CALC || items.is_empty() {
            return None;
        }
        let k = self.hands.iter().position(|h| h.base == col).unwrap_or_else(|| {
            let root = headers.get(self.root(col) as usize).cloned().unwrap_or_default();
            let base = root;
            let taken = |n: &str| headers.iter().chain(self.calcs.iter().map(|c| &c.name)).chain(self.hands.iter().map(|h| &h.name)).chain(self.values.iter().map(|v| &v.name)).any(|h| h.eq_ignore_ascii_case(n));
            let name = (2..).map(|i| format!("{}{}", base, i)).find(|n| !taken(n)).unwrap_or_default();
            self.hands.push(HandGroups { name, base: col, groups: vec![] });
            self.hands.len() - 1
        });
        let h = &mut self.hands[k];
        for g in &mut h.groups {
            g.1.retain(|i| !items.contains(i));
        }
        h.groups.retain(|g| !g.1.is_empty());
        let name = (1..).map(|i| format!("Group{}", i)).find(|n| !h.groups.iter().any(|g| g.0.eq_ignore_ascii_case(n)) && !all.iter().any(|a| a.eq_ignore_ascii_case(n)))?;
        h.groups.push((name.clone(), items.to_vec()));
        let (own, field) = (HAND + k as u32, h.name.clone());
        if !self.uses(own) {
            for (rows, list) in [(true, &mut self.rows), (false, &mut self.cols), (false, &mut self.filters)] {
                if let Some(i) = list.iter().position(|f| f.col == col) {
                    list.insert(i, PField { col: own, name: field, ..Default::default() });
                    // the values keep their place among the fields
                    if rows == self.data_rows {
                        self.data_at = self.data_at.map(|a| if a > i { a + 1 } else { a });
                    }
                    break;
                }
            }
        }
        Some(name)
    }
    /// Breaks up a group, and takes the field away with the last of them.
    pub fn ungroup_items(&mut self, col: u32, names: &[String]) {
        let Some(k) = col.checked_sub(HAND).map(|k| k as usize).filter(|k| *k < self.hands.len()) else { return };
        self.hands[k].groups.retain(|g| !names.contains(&g.0));
        // they leave any groups they were in themselves
        if let Some(up) = self.hands.iter().position(|h| h.base == col) {
            for g in &mut self.hands[up].groups {
                g.1.retain(|i| !names.contains(i));
            }
            self.hands[up].groups.retain(|g| !g.1.is_empty());
        }
        if self.hands[k].groups.is_empty() {
            self.remove_hand(k);
            return;
        }
        self.labelled().filter(|f| f.col == col).for_each(|f| {
            f.hidden.retain(|h| !names.contains(h));
            f.collapsed.retain(|h| !names.contains(h));
            f.order.retain(|h| !names.contains(h));
        });
    }
    /// Takes away a column's groups altogether.
    pub fn remove_hand(&mut self, k: usize) {
        let col = HAND + k as u32;
        // groups made from these groups go with them
        while let Some(j) = self.hands.iter().position(|h| h.base == col) {
            self.remove_hand(j);
            if j < k {
                return self.remove_hand(k - 1);
            }
        }
        for (rows, n) in [(true, self.rows.iter().position(|f| f.col == col)), (false, self.cols.iter().position(|f| f.col == col))] {
            if let Some(i) = n.filter(|_| rows == self.data_rows) {
                self.data_at = self.data_at.map(|a| if a > i { a - 1 } else { a });
            }
        }
        self.remove_col(col);
        self.slices.retain(|s| s.field.col != col);
        self.hands.remove(k);
        self.labelled().filter(|f| f.col > col).for_each(|f| f.col -= 1);
        self.hands.iter_mut().filter(|h| h.base > col).for_each(|h| h.base -= 1);
    }
    /// Gives a group another name.
    pub fn rename_group(&mut self, col: u32, old: &str, new: &str) {
        let Some(h) = col.checked_sub(HAND).and_then(|k| self.hands.get_mut(k as usize)) else { return };
        for g in h.groups.iter_mut().filter(|g| g.0 == old) {
            g.0 = new.to_string();
        }
        let field = h.name.clone();
        for i in self.hands.iter_mut().filter(|h| h.base == col).flat_map(|h| &mut h.groups).flat_map(|g| &mut g.1).filter(|i| *i == old) {
            *i = new.to_string();
        }
        for f in self.labelled().filter(|f| f.col == col) {
            for set in [&mut f.hidden, &mut f.collapsed] {
                if set.remove(old) {
                    set.insert(new.to_string());
                }
            }
            f.order.iter_mut().filter(|o| *o == old).for_each(|o| *o = new.to_string());
        }
        for v in self.values.iter_mut().filter(|v| v.base == field && v.base_item == BaseItem::Item(old.to_string())) {
            v.base_item = BaseItem::Item(new.to_string());
        }
    }
    /// Takes away a calculated field and the values that show it.
    pub fn remove_calc(&mut self, k: usize) {
        self.calcs.remove(k);
        let col = CALC + k as u32;
        self.values.retain(|v| v.col != col);
        for v in &mut self.values {
            if v.col > col {
                v.col -= 1;
            }
        }
    }
    /// Remove every use of a source column.
    pub fn remove_col(&mut self, col: u32) {
        self.rows.retain(|f| f.col != col);
        self.cols.retain(|f| f.col != col);
        self.filters.retain(|f| f.col != col);
        self.values.retain(|f| f.col != col);
    }
    /// Where a filter's name goes, from the report's corner; what it lets through is beside it.
    pub fn filter_cell(&self, i: usize) -> (u32, u32) {
        let (i, n) = (i as u32, (self.filters.len() as u32).max(1));
        let wrap = if self.page_wrap == 0 { n } else { self.page_wrap.min(n) };
        if self.page_over { (i / wrap, i % wrap * 3) } else { (i % wrap, i / wrap * 3) }
    }
    /// How many rows the filters take, with the empty one below them.
    pub fn filter_rows(&self) -> u32 {
        (0..self.filters.len()).map(|i| self.filter_cell(i).0 + 2).max().unwrap_or(0)
    }
    /// Where the values stand among the fields of an axis, if there are several and it's theirs.
    pub fn values_at(&self, rows: bool) -> Option<usize> {
        let n = if rows { self.rows.len() } else { self.cols.len() };
        (self.values.len() > 1 && self.data_rows == rows).then(|| self.data_at.unwrap_or(n).min(n))
    }
    /// What's in an area, in order, with the values where they stand.
    pub fn chips(&self, a: Area) -> Vec<Chip> {
        let (list, at) = match a {
            Area::Filters => (&self.filters, None),
            Area::Columns => (&self.cols, self.values_at(false)),
            Area::Rows => (&self.rows, self.values_at(true)),
            Area::Values => return vec![],
        };
        let mut v: Vec<Chip> = list.iter().cloned().map(Some).collect();
        if let Some(at) = at {
            v.insert(at, None);
        }
        v
    }
    pub fn set_chips(&mut self, a: Area, chips: Vec<Chip>) {
        if let Some(at) = chips.iter().position(|c| c.is_none()) {
            self.data_rows = a == Area::Rows;
            self.data_at = Some(at).filter(|at| at + 1 < chips.len());
        }
        let list = chips.into_iter().flatten().collect();
        match a {
            Area::Filters => self.filters = list,
            Area::Columns => self.cols = list,
            Area::Rows => self.rows = list,
            Area::Values => {}
        }
    }
    /// Moves what's at a place in the filters, columns or rows. The values can only be in the
    /// last two.
    pub fn move_chip(&mut self, from: Area, i: usize, to: Area, at: usize) {
        let mut a = self.chips(from);
        if i >= a.len() || a[i].is_none() && to == Area::Filters {
            return;
        }
        let c = a.remove(i);
        if from == to {
            a.insert(at.min(a.len()), c);
            self.set_chips(from, a);
            return;
        }
        self.set_chips(from, a);
        if c.is_none() {
            // (the other axis has no place for them until they're its own)
            self.data_rows = to == Area::Rows;
            self.data_at = None;
            let mut b: Vec<Chip> = self.chips(to).into_iter().filter(|c| c.is_some()).collect();
            b.insert(at.min(b.len()), None);
            self.set_chips(to, b);
        } else {
            let mut b = self.chips(to);
            b.insert(at.min(b.len()), c);
            self.set_chips(to, b);
        }
    }
    /// Expands or collapses an item of a row or column field.
    pub fn toggle(&mut self, t: &Toggle) {
        let list = if t.rows { &mut self.rows } else { &mut self.cols };
        if let Some(f) = list.get_mut(t.field) {
            if t.collapsed { f.collapsed.remove(&t.label) } else { f.collapsed.insert(t.label.clone()) };
        }
    }
    /// The field at a place in one of the label areas, among the values if they're there.
    pub fn field_at(&self, a: Area, i: usize) -> Option<usize> {
        let c = self.chips(a);
        c.get(i)?.as_ref()?;
        Some(c[..i].iter().flatten().count())
    }
    /// Add a field to an area (Excel's rules: a field may appear once in Rows/Columns/Filters,
    /// but several times in Values).
    pub fn add(&mut self, src: &SourceData, col: u32, area: Area, at: Option<usize>) {
        let name = self.field_name(&src.headers, col);
        if col >= CALC && area != Area::Values {
            // a calculated field has no items to be a label
            return;
        }
        if (HAND..CALC).contains(&col) && (area == Area::Values || self.hand(col).is_none()) {
            return;
        }
        if area == Area::Values {
            let numeric = col >= CALC || src.is_numeric(col);
            let agg = if numeric { Agg::Sum } else { Agg::Count };
            let mut vname = format!("{} of {}", agg.name(), name);
            let mut k = 2;
            while self.values.iter().any(|v| v.name == vname) {
                vname = format!("{} of {}{}", agg.name(), name, k);
                k += 1;
            }
            let v = PValue { col, name: vname, agg, ..Default::default() };
            let at = at.unwrap_or(self.values.len()).min(self.values.len());
            self.values.insert(at, v);
            return;
        }
        // moving between label areas keeps the field's settings
        let existing = self.rows.iter().chain(self.cols.iter()).chain(self.filters.iter()).find(|f| f.col == col).cloned();
        self.rows.retain(|f| f.col != col);
        self.cols.retain(|f| f.col != col);
        self.filters.retain(|f| f.col != col);
        let f = existing.unwrap_or(PField { col, name, ..Default::default() });
        let list = match area {
            Area::Rows => &mut self.rows,
            Area::Columns => &mut self.cols,
            _ => &mut self.filters,
        };
        let at = at.unwrap_or(list.len()).min(list.len());
        list.insert(at, f);
    }
}

// ---------------------------------------------------------------------------
// Source data
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, Default)]
pub struct SourceData {
    pub headers: Vec<String>,
    /// Per record: per column (value, display text).
    pub records: Vec<Vec<(Value, String)>>,
    pub fmts: Vec<String>,
    /// Sheet row of each record (for Show Details).
    pub rows: Vec<u32>,
    /// Columns with names of days or months some short and some in full, such as Apr and June,
    /// which go in order of the alphabet as in Excel.
    pub mixed: Vec<bool>,
}

impl SourceData {
    pub fn is_numeric(&self, col: u32) -> bool {
        let mut nums = 0;
        let mut texts = 0;
        for r in &self.records {
            match r.get(col as usize).map(|x| &x.0) {
                Some(Value::Number(_)) => nums += 1,
                Some(Value::Text(t)) if !t.is_empty() => texts += 1,
                _ => {}
            }
        }
        nums > 0 && texts == 0
    }
    pub fn is_date(&self, col: u32) -> bool {
        self.is_numeric(col) && self.fmts.get(col as usize).map(|f| numfmt::is_date_format(f)).unwrap_or(false)
    }
}

/// Field names from the source's header row (duplicates get a number, as in Excel).
pub fn read_headers(wb: &Workbook, src: &DataRef) -> Result<Vec<String>, String> {
    let si = wb.sheet_index(&src.sheet).ok_or_else(|| format!("The source sheet '{}' no longer exists.", src.sheet))?;
    let r = src.range;
    let mut headers: Vec<String> = vec![];
    for c in r.c1..=r.c2 {
        let t = wb.display(si, r.r1, c).text.trim().to_string();
        if t.is_empty() {
            return Err(format!("The PivotTable field name is not valid. Column {} of the source range has no heading; every column needs one.", crate::address::col_to_letters(c)));
        }
        let mut name = t.clone();
        let mut k = 2;
        while headers.iter().any(|h| h.eq_ignore_ascii_case(&name)) {
            name = format!("{}{}", t, k);
            k += 1;
        }
        headers.push(name);
    }
    Ok(headers)
}

pub fn read_source(wb: &Workbook, src: &DataRef) -> Result<SourceData, String> {
    let si = wb.sheet_index(&src.sheet).ok_or_else(|| format!("The source sheet '{}' no longer exists.", src.sheet))?;
    let sh = &wb.sheets[si];
    let r = src.range;
    if r.rows() < 2 {
        return Err("A PivotTable needs a header row and at least one row of data.".into());
    }
    let headers = read_headers(wb, src)?;
    let mut records = vec![];
    let mut rows = vec![];
    let mut fmts = vec![String::new(); headers.len()];
    // capitals make no difference to which item a record is under, as in Excel
    let mut spelt: Vec<HashMap<String, String>> = vec![HashMap::new(); headers.len()];
    // blank rows count, as they do in Excel, but all those after the sheet's last as one
    let last = r.r2.min(sh.data_extent().0.max(r.r1 + 1));
    for rr in r.r1 + 1..=last {
        let mut rec: Vec<(Value, String)> = (r.c1..=r.c2).map(|c| (sh.value(rr, c), wb.display(si, rr, c).text)).collect();
        for (i, (v, _)) in rec.iter_mut().enumerate() {
            if let Value::Text(t) = v {
                let first = spelt[i].entry(t.to_lowercase()).or_insert_with(|| t.clone());
                if first != t {
                    *t = first.clone();
                }
            }
        }
        for (i, c) in (r.c1..=r.c2).enumerate() {
            if fmts[i].is_empty() && matches!(rec[i].0, Value::Number(_)) {
                fmts[i] = wb.style(sh.style_id(rr, c)).num_fmt.clone();
                if fmts[i].is_empty() {
                    fmts[i] = "General".into();
                }
            }
        }
        records.push(rec);
        rows.push(rr);
    }
    let mixed = spelt
        .iter()
        .map(|s| {
            let named = |len: fn(usize) -> bool| s.keys().any(|k| k != "may" && len(k.trim().chars().count()) && matches!(text_key(k), SortKey::Listed(..)));
            named(|n| n == 3) && named(|n| n > 3)
        })
        .collect();
    Ok(SourceData { headers, records, fmts, rows, mixed })
}

// ---------------------------------------------------------------------------
// Items
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, PartialEq)]
pub(crate) enum SortKey {
    Num(f64),
    /// A day or month by name: which list, and the place in it.
    Listed(u8, u8),
    Text(String),
    Blank,
}

pub(crate) fn cmp_key(a: &SortKey, b: &SortKey) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    match (a, b) {
        (SortKey::Num(x), SortKey::Num(y)) => x.partial_cmp(y).unwrap_or(Equal),
        (SortKey::Num(_), _) => Less,
        (_, SortKey::Num(_)) => Greater,
        (SortKey::Listed(x, m), SortKey::Listed(y, n)) => (x, m).cmp(&(y, n)),
        (SortKey::Listed(..), _) => Less,
        (_, SortKey::Listed(..)) => Greater,
        (SortKey::Text(x), SortKey::Text(y)) => x.cmp(y),
        (SortKey::Text(_), SortKey::Blank) => Less,
        (SortKey::Blank, SortKey::Text(_)) => Greater,
        (SortKey::Blank, SortKey::Blank) => Equal,
    }
}

const MONTHS: [&str; 12] = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/// Names of days and months sort in their own order, as in Excel.
fn text_key(t: &str) -> SortKey {
    let l = t.trim().to_lowercase();
    let at = |list: &[&str]| list.iter().position(|x| l == *x || (l.len() == 3 && x.starts_with(&l)));
    if let Some(i) = at(&["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"]) {
        return SortKey::Listed(0, i as u8);
    }
    if let Some(i) = at(&["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"]) {
        return SortKey::Listed(1, i as u8);
    }
    SortKey::Text(t.to_lowercase())
}

/// What makes two values the same item in a file: numbers to 15 figures, times to the second,
/// text whatever its case.
pub(crate) fn value_key(v: &Value, is_date: bool) -> String {
    match v {
        Value::Number(n) if is_date => format!("d{}", (n * 86400.0).round()),
        Value::Number(n) => format!("n{:.14e}", n),
        Value::Text(t) if t.is_empty() => "m".into(),
        Value::Text(t) => format!("s{}", t.to_lowercase()),
        Value::Bool(b) => format!("b{}", b),
        Value::Error(e) => format!("e{}", e.as_str()),
        Value::Empty => "m".into(),
    }
}

/// The label each value of a field's column comes under, by `value_key`.
pub(crate) fn labels_by_value(p: &Pivot, src: &SourceData, f: &PField) -> HashMap<String, String> {
    let l = Labels::new(p, src, f);
    src.records.iter().map(|r| (value_key(&r[l.col].0, l.is_date), l.of(r).0)).collect()
}

/// A field's ranges of numbers, worked out for the source as it is.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct Span {
    pub start: f64,
    pub end: f64,
    pub by: f64,
    pub n: usize,
    /// All whole numbers, which can say where each range stops.
    pub whole: bool,
}

impl Span {
    pub fn new(src: &SourceData, col: u32, b: &Bands) -> Option<Span> {
        if b.by <= 0.0 || !b.by.is_finite() || !src.is_numeric(col) || src.is_date(col) {
            return None;
        }
        let nums = || src.records.iter().filter_map(|r| r[col as usize].0.as_number_opt());
        let (min, max) = nums().fold((f64::INFINITY, f64::NEG_INFINITY), |(a, b), n| (a.min(n), b.max(n)));
        let (start, end) = (b.start.unwrap_or(min), b.end.unwrap_or(max));
        let whole = nums().all(|n| n.fract() == 0.0) && start.fract() == 0.0 && b.by.fract() == 0.0;
        // a last number that would only just start another range goes in the one before
        let n = ((end - start) / b.by - 1e-9).ceil().max(1.0).min(1e9) as usize;
        Some(Span { start, end, by: b.by, n, whole })
    }
    fn edge(&self, i: usize) -> f64 {
        let x = self.start + i as f64 * self.by;
        let d = 10f64.powi(12 - x.abs().max(1.0).log10().ceil() as i32);
        (x * d).round() / d
    }
    fn closed(&self) -> bool {
        (self.end - self.edge(self.n)).abs() <= 1e-9 * self.by
    }
    /// The range a number's in: 0 is below them all, and n + 1 above.
    fn place(&self, x: f64) -> usize {
        if x < self.edge(0) {
            return 0;
        }
        let mut i = ((x - self.start) / self.by) as usize;
        if self.edge(i + 1) <= x {
            i += 1;
        } else if i > 0 && x < self.edge(i) {
            i -= 1;
        }
        if i == self.n && self.closed() && x <= self.edge(i) { i } else { i.min(self.n) + 1 }
    }
    pub fn label(&self, place: usize) -> String {
        let t = |n: f64| crate::value::number_to_string(n);
        if place == 0 {
            return format!("<{}", t(self.edge(0)));
        }
        if place > self.n {
            return format!(">{}", t(self.edge(self.n)));
        }
        let (a, b) = (self.edge(place - 1), self.edge(place));
        let b = if self.whole && !(place == self.n && self.closed()) { b - 1.0 } else { b };
        if a == b { t(a) } else { format!("{}-{}", t(a), t(b)) }
    }
}

/// The first and last dates that a field groups, and the first it leaves above them.
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) struct Dates {
    pub start: f64,
    pub end: f64,
    pub stop: f64,
    /// How many days in a run.
    pub by: f64,
}

impl Dates {
    pub fn new(src: &SourceData, col: u32, b: Option<&Bands>) -> Option<Dates> {
        let nums = src.records.iter().filter_map(|r| r.get(col as usize)?.0.as_number_opt());
        let (min, max) = nums.fold((f64::INFINITY, f64::NEG_INFINITY), |(a, b), n| (a.min(n), b.max(n)));
        if min > max {
            return None;
        }
        // the last day chosen is one of those grouped; left alone, it's the day after them all
        let last = max.floor() + 1.0;
        let end = b.and_then(|b| b.end);
        Some(Dates { start: b.and_then(|b| b.start).unwrap_or(min.floor()), end: end.unwrap_or(last), stop: end.map_or(last, |e| e.floor() + 1.0), by: b.map_or(1.0, |b| b.by.max(1.0).floor()) })
    }
    pub fn runs(&self) -> usize {
        ((self.stop - self.start) / self.by).ceil().max(1.0) as usize
    }
    pub fn below(&self) -> String {
        format!("<{}", date_text(self.start))
    }
    pub fn above(&self) -> String {
        format!(">{}", date_text(self.end))
    }
    pub fn run(&self, i: usize) -> String {
        let a = self.start + i as f64 * self.by;
        format!("{} - {}", date_text(a), date_text(a + self.by - 1.0))
    }
}

fn date_text(n: f64) -> String {
    numfmt::format_number(n, "dd/mm/yyyy").text
}

/// Every item a grouping of dates can have, between those before the first and after the last.
pub(crate) fn date_items(g: DateGroup, d: &Dates) -> Vec<String> {
    let year = |n: f64| numfmt::serial_to_ymd(n).map_or(1900, |d| d.0);
    match g {
        DateGroup::Years => (year(d.start)..=year((d.stop - 1.0).max(d.start))).map(|y| y.to_string()).collect(),
        DateGroup::Quarters => (1..=4).map(|q| format!("Qtr{}", q)).collect(),
        DateGroup::Months => MONTHS.iter().map(|m| m.to_string()).collect(),
        // (a leap year has them all)
        DateGroup::YearDays => (0..366).map(|i| year_day(36526.0 + i as f64).0).collect(),
        DateGroup::Hours => (0..24).map(hour_text).collect(),
        DateGroup::Minutes | DateGroup::Seconds => (0..60).map(|m| format!(":{:02}", m)).collect(),
        DateGroup::Runs => (0..d.runs()).map(|i| d.run(i)).collect(),
        DateGroup::None | DateGroup::YearMonths | DateGroup::Days => vec![],
    }
}

fn hour_text(h: u32) -> String {
    format!("{} {}", if h % 12 == 0 { 12 } else { h % 12 }, if h < 12 { "AM" } else { "PM" })
}

fn year_day(n: f64) -> (String, f64) {
    let (_, m, d) = numfmt::serial_to_ymd(n).unwrap_or((1900, 1, 1));
    (format!("{}-{}", d, MONTHS[(m - 1) as usize]), m as f64 * 32.0 + d as f64)
}

/// Finds the item of a field that a record comes under.
pub(crate) struct Labels<'a> {
    /// The source's column.
    pub col: usize,
    pub is_date: bool,
    group: DateGroup,
    span: Option<Span>,
    dates: Option<Dates>,
    /// The groups each item is in, from the innermost.
    hands: Vec<HashMap<&'a str, &'a str>>,
    names: HashMap<String, String>,
    mixed: bool,
}

impl<'a> Labels<'a> {
    pub fn new(p: &'a Pivot, src: &SourceData, f: &PField) -> Labels<'a> {
        let mut hands = vec![];
        let mut col = f.col;
        while let Some(h) = p.hand(col).filter(|_| hands.len() <= p.hands.len()) {
            hands.push(h.groups.iter().flat_map(|(g, items)| items.iter().map(move |i| (i.as_str(), g.as_str()))).collect());
            col = h.base;
        }
        hands.reverse();
        let is_date = src.is_date(col);
        let group = if hands.is_empty() && is_date { f.group } else { DateGroup::None };
        let dated = !matches!(group, DateGroup::None | DateGroup::Days | DateGroup::YearMonths) && (f.bands.is_some() || group == DateGroup::Runs);
        Labels {
            col: col as usize,
            is_date,
            group,
            span: f.bands.filter(|_| hands.is_empty()).and_then(|b| Span::new(src, col, &b)),
            dates: Some(()).filter(|_| dated).and_then(|_| Dates::new(src, col, f.bands.as_ref())),
            hands,
            names: f.names.clone(),
            mixed: src.mixed.get(col as usize) == Some(&true),
        }
    }
    pub(crate) fn label(&self, rec: &[(Value, String)]) -> String {
        self.of(rec).0
    }
    /// The group an item of the column is in, and its place in order.
    pub(crate) fn group_of(&self, item: &str) -> String {
        self.grouped(item.to_string(), SortKey::Blank).0
    }
    fn grouped(&self, l: String, k: SortKey) -> (String, SortKey) {
        let mut out = (l, k);
        for h in &self.hands {
            if let Some(g) = h.get(out.0.as_str()) {
                out = (g.to_string(), text_key(g));
            }
        }
        // an item goes by what it's called now
        if let (Some(n), SortKey::Text(_) | SortKey::Listed(..)) = (self.names.get(&out.0), &out.1) {
            out.1 = text_key(n);
        }
        out
    }
    fn of(&self, rec: &[(Value, String)]) -> (String, SortKey) {
        let Some((v, t)) = rec.get(self.col) else { return ("(blank)".into(), SortKey::Blank) };
        if let (Some(s), Value::Number(n)) = (&self.span, v) {
            let i = s.place(*n);
            return (s.label(i), SortKey::Num(i as f64));
        }
        if let (Some(d), Value::Number(n)) = (&self.dates, v) {
            if *n < d.start {
                return (d.below(), SortKey::Num(f64::NEG_INFINITY));
            }
            if *n >= d.stop {
                return (d.above(), SortKey::Num(f64::MAX));
            }
            if self.group == DateGroup::Runs {
                let i = ((n - d.start) / d.by).floor();
                return (d.run(i as usize), SortKey::Num(i));
            }
        }
        let (l, k) = item_of(v, t, self.group, self.is_date);
        let k = if self.mixed && matches!(k, SortKey::Listed(..)) { SortKey::Text(l.to_lowercase()) } else { k };
        self.grouped(l, k)
    }
}

/// All the items a field can have, whether or not there's anything under them.
fn every_item(p: &Pivot, src: &SourceData, f: &PField) -> Vec<(String, SortKey)> {
    let labels = Labels::new(p, src, f);
    let mut seen: HashMap<String, SortKey> = HashMap::new();
    for r in &src.records {
        let (l, k) = labels.of(r);
        seen.entry(l).or_insert(k);
    }
    for i in p.items.iter().filter(|i| i.col as usize == labels.col && labels.group == DateGroup::None && labels.span.is_none()) {
        let (l, k) = labels.grouped(i.name.clone(), text_key(&i.name));
        seen.entry(l).or_insert(k);
    }
    if f.all {
        let mut add = |l: String, n: f64| {
            seen.entry(l).or_insert(SortKey::Num(n));
        };
        if let Some(s) = labels.span.filter(|s| s.n <= 30_000) {
            (0..=s.n + 1).for_each(|i| add(s.label(i), i as f64));
        } else if let Some(d) = Dates::new(src, labels.col as u32, f.bands.as_ref()).filter(|_| !matches!(labels.group, DateGroup::None | DateGroup::Days | DateGroup::YearMonths)) {
            add(d.below(), f64::NEG_INFINITY);
            for (i, l) in date_items(labels.group, &d).into_iter().enumerate() {
                let n = match labels.group {
                    DateGroup::Years => l.parse().unwrap_or(0.0),
                    DateGroup::Months => i as f64 + 1.0,
                    DateGroup::YearDays => year_day(36526.0 + i as f64).1,
                    _ => i as f64,
                };
                add(l, n);
            }
            add(d.above(), f64::MAX);
        }
    }
    seen.into_iter().collect()
}

pub(crate) fn item_of(v: &Value, disp: &str, group: DateGroup, is_date: bool) -> (String, SortKey) {
    match v {
        Value::Empty => ("(blank)".into(), SortKey::Blank),
        Value::Text(t) if t.is_empty() => ("(blank)".into(), SortKey::Blank),
        Value::Number(n) if is_date && group != DateGroup::None => {
            let Some((y, m, _)) = numfmt::serial_to_ymd(*n) else { return (disp.to_string(), SortKey::Num(*n)) };
            match group {
                DateGroup::Years => (y.to_string(), SortKey::Num(y as f64)),
                DateGroup::Quarters => (format!("Qtr{}", (m - 1) / 3 + 1), SortKey::Num(((m - 1) / 3) as f64)),
                DateGroup::Months => (MONTHS[(m - 1) as usize].to_string(), SortKey::Num(m as f64)),
                DateGroup::YearMonths => (format!("{} {}", MONTHS[(m - 1) as usize], y), SortKey::Num(y as f64 * 12.0 + m as f64)),
                DateGroup::YearDays => {
                    let (l, k) = year_day(*n);
                    (l, SortKey::Num(k))
                }
                DateGroup::Hours | DateGroup::Minutes | DateGroup::Seconds => {
                    let secs = ((n - n.floor()) * 86400.0).round() as u32 % 86400;
                    let i = match group {
                        DateGroup::Hours => secs / 3600,
                        DateGroup::Minutes => secs / 60 % 60,
                        _ => secs % 60,
                    };
                    (if group == DateGroup::Hours { hour_text(i) } else { format!(":{:02}", i) }, SortKey::Num(i as f64))
                }
                DateGroup::Days | DateGroup::Runs | DateGroup::None => (numfmt::format_number(n.floor(), "dd/mm/yyyy").text, SortKey::Num(n.floor())),
            }
        }
        Value::Number(n) => (if disp.is_empty() { crate::value::number_to_string(*n) } else { disp.trim().to_string() }, SortKey::Num(*n)),
        Value::Bool(b) => ((if *b { "TRUE" } else { "FALSE" }).into(), SortKey::Text(if *b { "true" } else { "false" }.into())),
        Value::Error(e) => (e.as_str().into(), SortKey::Text(e.as_str().to_lowercase())),
        Value::Text(t) => (t.replace('\n', " ").trim().to_string(), text_key(t)),
    }
}

fn manual_place(f: &PField, label: &str) -> usize {
    f.order.iter().position(|x| x == label).unwrap_or(usize::MAX)
}

/// Distinct items of a source column in display order (for filter lists).
pub fn field_items(p: &Pivot, src: &SourceData, f: &PField) -> Vec<String> {
    let mut v = every_item(p, src, f);
    v.sort_by(|a, b| cmp_key(&a.1, &b.1).then(a.0.cmp(&b.0)));
    match f.sort {
        ItemSort::Desc => v.reverse(),
        ItemSort::Manual => v.sort_by_key(|x| manual_place(f, &x.0)),
        _ => {}
    }
    v.into_iter().map(|x| x.0).collect()
}

// ---------------------------------------------------------------------------
// Aggregation
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
struct Acc {
    n: f64,
    nums: f64,
    sum: f64,
    sumsq: f64,
    min: f64,
    max: f64,
    prod: f64,
    /// Has a figure whatever it has records of, and one that couldn't be worked out.
    made: bool,
    err: Option<XlError>,
}

impl Default for Acc {
    fn default() -> Self {
        Acc { n: 0.0, nums: 0.0, sum: 0.0, sumsq: 0.0, min: f64::INFINITY, max: f64::NEG_INFINITY, prod: 1.0, made: false, err: None }
    }
}

impl Acc {
    fn add(&mut self, v: &Value) {
        if v.is_empty() {
            return;
        }
        self.n += 1.0;
        if let Value::Number(x) = v {
            self.nums += 1.0;
            self.sum += x;
            self.sumsq += x * x;
            self.min = self.min.min(*x);
            self.max = self.max.max(*x);
            self.prod *= x;
        }
    }
    fn merge(&mut self, o: &Acc) {
        self.n += o.n;
        self.nums += o.nums;
        self.sum += o.sum;
        self.sumsq += o.sumsq;
        self.min = self.min.min(o.min);
        self.max = self.max.max(o.max);
        self.prod *= o.prod;
        self.made |= o.made;
        self.err = self.err.or(o.err);
    }
    fn get(&self, a: Agg) -> Value {
        let n = self.nums;
        if let Some(e) = self.err {
            return Value::Error(e);
        }
        let var_s = if self.nums > 1.0 { Some(((self.sumsq - self.sum * self.sum / n) / (n - 1.0)).max(0.0)) } else { None };
        let var_p = if self.nums > 0.0 { Some(((self.sumsq - self.sum * self.sum / n) / n).max(0.0)) } else { None };
        match a {
            Agg::Sum => Value::Number(self.sum),
            Agg::Count => Value::Number(self.n),
            Agg::CountNums => Value::Number(n),
            Agg::Average => if self.nums == 0.0 { Value::Error(XlError::Div0) } else { Value::Number(self.sum / n) },
            Agg::Max => Value::Number(if self.nums == 0.0 && !self.made { 0.0 } else { self.max }),
            Agg::Min => Value::Number(if self.nums == 0.0 && !self.made { 0.0 } else { self.min }),
            Agg::Product => Value::Number(if self.nums == 0.0 { 0.0 } else { self.prod }),
            Agg::StdDev => var_s.map(|v| Value::Number(v.sqrt())).unwrap_or(Value::Error(XlError::Div0)),
            Agg::StdDevP => var_p.map(|v| Value::Number(v.sqrt())).unwrap_or(Value::Error(XlError::Div0)),
            Agg::Var => var_s.map(Value::Number).unwrap_or(Value::Error(XlError::Div0)),
            Agg::VarP => var_p.map(Value::Number).unwrap_or(Value::Error(XlError::Div0)),
        }
    }
}

// ---------------------------------------------------------------------------
// Layout
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Role {
    Header,
    ColItem,
    RowItem { level: u8, parent: bool },
    Value,
    SubtotalLabel,
    Subtotal,
    GrandLabel,
    Grand,
    FilterName,
    FilterValue,
    Placeholder,
}

#[derive(Clone, Debug)]
pub struct OutCell {
    pub r: u32,
    pub c: u32,
    pub v: Value,
    pub role: Role,
    pub fmt: String,
}

#[derive(Clone, Debug, Default)]
pub struct PivotResult {
    pub cells: Vec<OutCell>,
    pub height: u32,
    pub width: u32,
    /// First row of the table proper (below any report filters).
    pub table_r: u32,
    pub header_rows: u32,
    pub label_cols: u32,
    /// The column each level of the row labels is in.
    pub columns: Vec<usize>,
    /// Value cell -> (row item path, column item path) for Show Details.
    pub keys: HashMap<(u32, u32), (Vec<String>, Vec<String>)>,
    /// Value cell -> which of the values it shows.
    pub shows: HashMap<(u32, u32), usize>,
    /// The lines of the body, and its columns.
    pub row_items: Vec<AxisLine>,
    pub col_items: Vec<AxisLine>,
    pub toggles: Vec<Toggle>,
    pub drops: Vec<Drop>,
}

/// A line of the report down the rows or across the columns.
#[derive(Clone, Debug, PartialEq)]
pub struct AxisLine {
    /// Its item of each field so far.
    pub path: Vec<String>,
    /// The value it shows, when the values are on this axis.
    pub vi: Option<usize>,
    pub kind: Line,
    /// The function a chosen subtotal goes by, rather than each value's own.
    pub agg: Option<Agg>,
    /// Has figures beside it.
    pub shows: bool,
    /// Has nothing further in.
    pub leaf: bool,
    /// Which level its own label is at.
    pub level: usize,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Line {
    Item,
    Subtotal,
    Grand,
    /// Left empty after an item.
    Blank,
}

#[derive(Clone, Debug)]
struct Node {
    label: String,
    key: SortKey,
    children: Vec<Node>,
}

type Key = (Vec<String>, Vec<String>);

fn build_tree(paths: &[(Vec<String>, Vec<SortKey>)], level: usize, fields: &[PField], prefix: &[String], whole: &[Option<Vec<(String, SortKey)>>], total: &dyn Fn(&[String], &PField) -> f64) -> Vec<Node> {
    if level >= fields.len() {
        return vec![];
    }
    let mut order: Vec<(String, SortKey)> = vec![];
    let mut groups: HashMap<String, Vec<(Vec<String>, Vec<SortKey>)>> = HashMap::new();
    for (p, k) in paths {
        let l = &p[level];
        if !groups.contains_key(l) {
            order.push((l.clone(), k[level].clone()));
        }
        groups.entry(l.clone()).or_default().push((p.clone(), k.clone()));
    }
    let f = &fields[level];
    for (l, k) in whole.get(level).and_then(|w| w.as_ref()).into_iter().flatten() {
        if !groups.contains_key(l) {
            groups.insert(l.clone(), vec![]);
            order.push((l.clone(), k.clone()));
        }
    }
    match f.sort {
        ItemSort::Asc => order.sort_by(|a, b| cmp_key(&a.1, &b.1).then(a.0.cmp(&b.0))),
        ItemSort::Desc => order.sort_by(|a, b| cmp_key(&b.1, &a.1).then(b.0.cmp(&a.0))),
        ItemSort::Manual => order.sort_by(|a, b| manual_place(f, &a.0).cmp(&manual_place(f, &b.0)).then_with(|| cmp_key(&a.1, &b.1)).then_with(|| a.0.cmp(&b.0))),
        ItemSort::ValueAsc | ItemSort::ValueDesc => {
            let mut t: Vec<(String, SortKey, f64)> = order
                .into_iter()
                .map(|(l, k)| {
                    let mut p = prefix.to_vec();
                    p.push(l.clone());
                    let v = total(&p, f);
                    (l, k, v)
                })
                .collect();
            let desc = f.sort == ItemSort::ValueDesc;
            t.sort_by(|a, b| {
                let o = a.2.partial_cmp(&b.2).unwrap_or(std::cmp::Ordering::Equal);
                let o = o.then(cmp_key(&a.1, &b.1));
                if desc { o.reverse() } else { o }
            });
            order = t.into_iter().map(|(l, k, _)| (l, k)).collect();
        }
    }
    order
        .into_iter()
        .map(|(l, k)| {
            let mut p = prefix.to_vec();
            p.push(l.clone());
            let children = build_tree(&groups[&l], level + 1, fields, &p, whole, total);
            Node { label: l, key: k, children }
        })
        .collect()
}

/// How the lines of one axis are made up.
struct Axis<'a> {
    p: &'a Pivot,
    rows: bool,
    fields: &'a [PField],
    /// The level the values are at, when they're on this axis.
    values_at: Option<usize>,
    nv: usize,
}

impl Axis<'_> {
    fn new(p: &Pivot, rows: bool) -> Axis<'_> {
        Axis { p, rows, fields: if rows { &p.rows } else { &p.cols }, values_at: p.values_at(rows), nv: p.values.len() }
    }
    fn levels(&self) -> usize {
        self.fields.len() + usize::from(self.values_at.is_some())
    }
    /// The field at a level, unless the values are there.
    fn field(&self, level: usize) -> Option<&PField> {
        match self.values_at {
            Some(v) if v == level => None,
            Some(v) if v < level => self.fields.get(level - 1),
            _ => self.fields.get(level),
        }
    }
    /// The form a level is laid out in: columns are all as in tabular form.
    fn form(&self, level: usize) -> PLayout {
        if self.rows { self.field(level).and_then(|f| f.form).unwrap_or(self.p.layout) } else { PLayout::Tabular }
    }
    /// The column that a level's labels are in: those after a compact one share its column.
    fn column(&self, level: usize) -> usize {
        (0..level).filter(|l| self.form(*l) != PLayout::Compact).count()
    }
    /// The subtotals of a field, and whether they'd rather be beside the item's name.
    fn subtotals(&self, f: &PField) -> (Vec<Option<Agg>>, bool) {
        let list = match &f.subs {
            Subtotals::Report if !self.p.subtotals => vec![],
            Subtotals::None => vec![],
            Subtotals::Report | Subtotals::Automatic => vec![None],
            Subtotals::By(l) => l.iter().map(|a| Some(*a)).collect(),
        };
        (list, f.top.unwrap_or(!self.p.below))
    }
    fn lines(&self, tree: &[Node], grand: bool) -> Vec<AxisLine> {
        let mut out = vec![];
        if self.levels() == 0 {
            return vec![AxisLine { path: vec![], vi: None, kind: Line::Item, agg: None, shows: true, leaf: true, level: 0 }];
        }
        self.walk(tree, 0, &mut vec![], None, false, &mut out);
        if grand && !self.fields.is_empty() {
            for vi in self.each_value() {
                out.push(AxisLine { path: vec![], vi, kind: Line::Grand, agg: None, shows: true, leaf: false, level: 0 });
            }
        }
        out
    }
    fn each_value(&self) -> Vec<Option<usize>> {
        if self.values_at.is_some() { (0..self.nv).map(Some).collect() } else { vec![None] }
    }
    /// `shut` is inside a collapsed item, where only the values are left to show.
    fn walk(&self, nodes: &[Node], level: usize, path: &mut Vec<String>, vi: Option<usize>, shut: bool, out: &mut Vec<AxisLine>) {
        let line = |path: &Vec<String>, vi, kind, agg, shows, leaf, level| AxisLine { path: path.clone(), vi, kind, agg, shows, leaf, level };
        if self.values_at == Some(level) || shut {
            let leaf = shut || level + 1 >= self.levels();
            let level = self.values_at.unwrap_or(level);
            for v in self.each_value() {
                if leaf {
                    out.push(line(path, v, Line::Item, None, true, true, level));
                    continue;
                }
                if self.form(level) != PLayout::Tabular {
                    out.push(line(path, v, Line::Item, None, false, false, level));
                }
                self.walk(nodes, level + 1, path, v, false, out);
            }
            return;
        }
        let f = &self.fields[path.len()];
        let last = path.len() + 1 == self.fields.len();
        let values_inside = self.values_at.is_some_and(|v| v > level);
        let own_line = self.form(level) != PLayout::Tabular;
        for n in nodes {
            path.push(n.label.clone());
            // (an item with no data may have nothing in it to show)
            let closed = !last && (f.collapsed.contains(&n.label) || n.children.is_empty());
            if (last || closed) && !values_inside {
                out.push(line(path, vi, Line::Item, None, true, true, level));
            } else {
                let (subs, above) = if last || closed { (vec![], false) } else { self.subtotals(f) };
                // several can't all go beside the item's name
                let top = subs.len() == 1 && own_line && above && !values_inside;
                if own_line {
                    out.push(line(path, vi, Line::Item, subs.first().copied().flatten().filter(|_| top), top, false, level));
                }
                self.walk(&n.children, level + 1, path, vi, closed, out);
                if !top {
                    for agg in subs {
                        for v in if values_inside { self.each_value() } else { vec![vi] } {
                            out.push(line(path, v, Line::Subtotal, agg, true, false, level));
                        }
                    }
                }
            }
            if self.rows && f.gap && !last {
                out.push(line(path, None, Line::Blank, None, false, false, level));
            }
            path.pop();
        }
    }
    /// What a line has at a level: the field it's of and its item, or a value.
    fn at<'l>(&self, l: &'l AxisLine, level: usize) -> Option<Part<'l>> {
        if self.values_at == Some(level) {
            return l.vi.map(Part::Value);
        }
        let k = level - usize::from(self.values_at.is_some_and(|v| v < level));
        l.path.get(k).map(|p| Part::Item(k, p))
    }
    /// The caption of a subtotal or grand total.
    fn total(&self, l: &AxisLine, values: &[PValue]) -> String {
        let level = l.path.len().saturating_sub(1);
        let item = || l.path.last().map(|s| self.fields[level].caption(s)).unwrap_or("");
        if let Some(a) = l.agg {
            let several = l.vi.filter(|_| self.values_at.is_some_and(|v| v > l.level)).map(|v| format!(" of {}", values[v].name.split_once(" of ").map_or(values[v].name.as_str(), |x| x.1)));
            return format!("{} {}{}", item(), if a == Agg::CountNums { "Count" } else { a.name() }, several.unwrap_or_default());
        }
        let value = l.vi.filter(|_| l.kind == Line::Grand || self.values_at.is_some_and(|v| v > l.level)).map(|v| values[v].name.as_str());
        match (l.kind, value) {
            (Line::Grand, Some(v)) => format!("Total {}", v),
            (Line::Grand, None) => "Grand Total".into(),
            (_, v) => format!("{} {}", item(), v.unwrap_or("Total")),
        }
    }
    /// The items of a line that differ from the line before, by level.
    fn fresh<'l>(&self, l: &'l AxisLine, before: Option<&AxisLine>) -> Vec<(usize, Part<'l>)> {
        let mut same = before.is_some();
        (0..self.levels())
            .filter_map(|k| {
                let p = self.at(l, k);
                same = same && before.is_some_and(|b| self.at(b, k) == p);
                p.filter(|_| !same).map(|p| (k, p))
            })
            .collect()
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Part<'a> {
    Item(usize, &'a str),
    Value(usize),
}

pub(crate) fn value_fmt(p: &Pivot, src: &SourceData, vi: usize) -> String {
    let v = &p.values[vi];
    if !v.num_fmt.is_empty() {
        return v.num_fmt.clone();
    }
    if v.show_as.is_share() {
        return "0.00%".into();
    }
    if !matches!(v.show_as, ShowAs::Normal | ShowAs::Diff | ShowAs::Running) {
        return "General".into();
    }
    match v.agg {
        Agg::Count | Agg::CountNums => "General".into(),
        _ if v.col >= CALC => "General".into(),
        _ => {
            let f = src.fmts.get(v.col as usize).cloned().unwrap_or_default();
            if f.is_empty() || numfmt::is_date_format(&f) && !matches!(v.agg, Agg::Max | Agg::Min) { "General".into() } else { f }
        }
    }
}

/// A record that the filters let through, and the items it comes under.
struct KeptRecord {
    at: usize,
    rows: Vec<String>,
    row_keys: Vec<SortKey>,
    cols: Vec<String>,
    col_keys: Vec<SortKey>,
}

/// The records that count: first those the ticks and label filters let through, then what the
/// filters by figures leave of them, from the outermost field in.
fn kept(p: &Pivot, src: &SourceData) -> Vec<KeptRecord> {
    let labels = [&p.rows, &p.cols, &p.filters].map(|l| l.iter().map(|f| Labels::new(p, src, f)).collect::<Vec<_>>());
    let sliced: Vec<(&Slice, Labels)> = p.sliced().map(|s| (s, Labels::new(p, src, &s.field))).collect();
    let mut out: Vec<KeptRecord> = vec![];
    'rec: for (at, rec) in src.records.iter().enumerate() {
        for (s, labels) in &sliced {
            let shut = match &s.field.label {
                Some(x) if s.dates => rec.get(labels.col).is_none_or(|v| !x.passes("", &v.0)),
                _ => s.field.hidden.contains(&labels.of(rec).0),
            };
            if shut {
                continue 'rec;
            }
        }
        let mut parts: [(Vec<String>, Vec<SortKey>); 2] = Default::default();
        for (k, list) in [&p.rows, &p.cols, &p.filters].into_iter().enumerate() {
            for (f, labels) in list.iter().zip(&labels[k]) {
                let v = &rec[labels.col].0;
                let (l, key) = labels.of(rec);
                if f.hidden.contains(&l) || k < 2 && f.label.as_ref().is_some_and(|x| !x.passes(f.caption(&l), v)) {
                    continue 'rec;
                }
                if k < 2 {
                    parts[k].0.push(l);
                    parts[k].1.push(key);
                }
            }
        }
        let [(rows, row_keys), (cols, col_keys)] = parts;
        out.push(KeptRecord { at, rows, row_keys, cols, col_keys });
    }
    let calcs = Calcs::new(&src.headers, &p.calcs);
    let sums = Sums::new(p, &calcs);
    for (down, list) in [(true, &p.rows), (false, &p.cols)] {
        for (level, f) in list.iter().enumerate() {
            let Some(vf) = &f.value else { continue };
            let Some(vi) = p.values.iter().position(|v| v.name == vf.by) else { continue };
            let path = |k: &KeptRecord| if down { k.rows[..=level].to_vec() } else { k.cols[..=level].to_vec() };
            let mut totals: HashMap<Vec<String>, Vec<Acc>> = HashMap::new();
            for k in &out {
                sums.add(totals.entry(path(k)).or_insert_with(|| sums.empty()), &src.records[k.at]);
            }
            let mut groups: HashMap<Vec<String>, Vec<(String, Value)>> = HashMap::new();
            for (path, a) in &totals {
                groups.entry(path[..level].to_vec()).or_default().push((path[level].clone(), sums.get(Some(a), vi, None)));
            }
            let keep: HashMap<Vec<String>, HashSet<String>> = groups.into_iter().map(|(g, items)| (g, vf.keep(&items))).collect();
            out.retain(|k| {
                let path = path(k);
                keep[&path[..level]].contains(&path[level])
            });
        }
    }
    out
}

/// What's added up for each group: a value's own column, or the columns a calculated field uses.
struct Sums<'a> {
    p: &'a Pivot,
    calcs: &'a Calcs,
    cols: Vec<u32>,
}

impl<'a> Sums<'a> {
    fn new(p: &'a Pivot, calcs: &'a Calcs) -> Sums<'a> {
        let mut cols = vec![];
        for v in &p.values {
            calcs.columns(v.col, &mut cols);
        }
        Sums { p, calcs, cols }
    }
    fn empty(&self) -> Vec<Acc> {
        vec![Acc::default(); self.cols.len()]
    }
    fn add(&self, a: &mut [Acc], rec: &[(Value, String)]) {
        for (k, c) in self.cols.iter().enumerate() {
            if let Some(v) = rec.get(*c as usize) {
                a[k].add(&v.0);
            }
        }
    }
    fn get(&self, a: Option<&Vec<Acc>>, vi: usize, agg: Option<Agg>) -> Value {
        let v = &self.p.values[vi];
        let of = |c: u32| a.and_then(|a| self.cols.iter().position(|x| *x == c).map(|k| &a[k]));
        if v.col >= CALC {
            // worked out even where there are no records, as Excel does
            return self.calcs.value(v.col, &|c| of(c).map_or(0.0, |a| a.sum));
        }
        // nothing to summarise shows as nothing
        of(v.col).filter(|a| a.n > 0.0 || a.made).map_or(Value::Empty, |a| a.get(agg.unwrap_or(v.agg)))
    }
}

type Path = (Vec<String>, Vec<SortKey>);

/// The calculated items of the fields in the report, ready to work out.
struct MadeItems<'a> {
    p: &'a Pivot,
    /// Each with its axis and level, and its formula.
    items: Vec<(&'a CalcItem, bool, usize, String)>,
}

impl<'a> MadeItems<'a> {
    fn new(p: &'a Pivot) -> Option<MadeItems<'a>> {
        if p.items.is_empty() || p.items_clash().is_some() {
            return None;
        }
        let place = |c: u32| p.rows.iter().position(|f| f.col == c).map(|l| (true, l)).or_else(|| p.cols.iter().position(|f| f.col == c).map(|l| (false, l)));
        let items: Vec<_> = p.items.iter().filter_map(|i| place(i.col).map(|(rows, l)| (i, rows, l, i.formula.clone()))).collect();
        (!items.is_empty()).then_some(MadeItems { p, items })
    }

    fn work_out(&self, src: &SourceData, sums: &Sums, accs: &mut HashMap<Key, Vec<Acc>>, rows: &mut Vec<Path>, cols: &mut Vec<Path>) {
        let blank = Workbook::new();
        for (item, down, level, formula) in &self.items {
            let fields = if *down { &self.p.rows } else { &self.p.cols };
            let order = field_items(self.p, src, &fields[*level]);
            let work = crate::pivot_calc::item_formula(formula, &fields[*level].name, &src.headers[item.col as usize], &order, &item.name);
            // the group it's in, for each field of groups of the same column
            let labels: Vec<Option<Path>> = fields
                .iter()
                .map(|f| {
                    (self.p.root(f.col) == item.col).then(|| {
                        let (l, k) = Labels::new(self.p, src, f).grouped(item.name.clone(), text_key(&item.name));
                        (vec![l], vec![k])
                    })
                })
                .collect();
            let own = if *down { &mut *rows } else { &mut *cols };
            // under each of the items outside it, with every one of those inside
            let mut new: Vec<Path> = vec![];
            let mut seen: HashSet<Vec<String>> = HashSet::new();
            let mut take = |p: Path, new: &mut Vec<Path>| {
                if seen.insert(p.0.clone()) {
                    new.push(p);
                }
            };
            for (l, k) in own.iter() {
                let mut at: Path = (l[..=*level].to_vec(), k[..=*level].to_vec());
                for (j, g) in labels.iter().enumerate().take(level + 1) {
                    if let Some(g) = g {
                        (at.0[j], at.1[j]) = (g.0[0].clone(), g.1[0].clone());
                    }
                }
                take(at, &mut new);
            }
            for j in level + 1..fields.len() {
                let mut inner: Vec<(String, SortKey)> = vec![];
                for (l, k) in own.iter() {
                    if !inner.iter().any(|i| i.0 == l[j]) {
                        inner.push((l[j].clone(), k[j].clone()));
                    }
                }
                if let Some(g) = &labels[j] {
                    inner = vec![(g.0[0].clone(), g.1[0].clone())];
                }
                if new.len() * inner.len() > 200_000 {
                    return;
                }
                new = new.into_iter().flat_map(|(l, k)| inner.iter().map(move |i| ([&l[..], &[i.0.clone()]].concat(), [&k[..], &[i.1.clone()]].concat())).collect::<Vec<_>>()).collect();
            }
            if fields[*level].hidden.contains(&item.name) {
                continue;
            }
            let groups: Vec<Option<Labels>> = fields.iter().enumerate().map(|(j, f)| (j != *level && labels[j].is_some()).then(|| Labels::new(self.p, src, f))).collect();
            let across: Vec<Vec<String>> = if *down { cols.iter() } else { rows.iter() }.map(|p| p.0.clone()).collect();
            for (path, _) in &new {
                for o in &across {
                    let of = |i: &str| -> Option<&Vec<Acc>> {
                        let mut q = path.clone();
                        q[*level] = i.to_string();
                        // (the item it's worked out from may be in another group)
                        for (j, g) in groups.iter().enumerate() {
                            if let Some(g) = g {
                                q[j] = g.grouped(i.to_string(), text_key(i)).0;
                            }
                        }
                        accs.get(&if *down { (q, o.clone()) } else { (o.clone(), q) })
                    };
                    let mut out = sums.empty();
                    for (c, a) in out.iter_mut().enumerate() {
                        let each = |pick: fn(&Acc) -> f64| -> Value {
                            match &work {
                                Ok(w) => w.value(&blank, &|i| of(i).map_or(Value::Number(0.0), |a| a[c].err.map_or(Value::Number(pick(&a[c])), Value::Error))),
                                Err(e) => Value::Error(*e),
                            }
                        };
                        let some = |x: f64| if x.is_finite() { x } else { 0.0 };
                        a.made = true;
                        let (sum, n, nums) = (each(|a| a.sum), each(|a| a.n), each(|a| a.nums));
                        let low = each(|a| if a.nums > 0.0 { a.min } else { 0.0 });
                        let high = each(|a| if a.nums > 0.0 { a.max } else { 0.0 });
                        let wants = |f: fn(Agg) -> bool| self.p.values.iter().any(|v| (v.col >= CALC || v.col == sums.cols[c]) && f(v.agg));
                        for (v, used) in [(&sum, wants(|a| a == Agg::Sum)), (&n, wants(|a| a == Agg::Count)), (&nums, wants(|a| a == Agg::CountNums)), (&low, wants(|a| a == Agg::Min)), (&high, wants(|a| a == Agg::Max))] {
                            if let (Value::Error(e), true) = (v, used) {
                                a.err = a.err.or(Some(*e));
                            }
                        }
                        let num = |v: Value| some(v.as_number_opt().unwrap_or(0.0));
                        (a.sum, a.n, a.nums, a.min, a.max) = (num(sum), num(n), num(nums), num(low), num(high));
                    }
                    accs.insert(if *down { (path.clone(), o.clone()) } else { (o.clone(), path.clone()) }, out);
                }
            }
            let own = if *down { &mut *rows } else { &mut *cols };
            let have: HashSet<Vec<String>> = own.iter().map(|p| p.0.clone()).collect();
            own.extend(new.into_iter().filter(|p| !have.contains(&p.0)));
        }
    }
}

/// The field a value's calculation goes by, and the order its items come in.
struct Base {
    rows: bool,
    level: usize,
    order: Vec<String>,
    at: HashMap<String, usize>,
}

type Figure<'a> = &'a dyn Fn(&[String], &[String], usize, Option<Agg>) -> Value;
/// The running totals or ranks along a line of items: which value, the items outside and inside
/// the base field, and those on the other axis.
type RunKey = (usize, Option<Agg>, Vec<String>, Vec<String>, Vec<String>);

/// "Show Values As": turns the figures into what the report has.
struct Shown<'a> {
    p: &'a Pivot,
    figure: Figure<'a>,
    bases: Vec<Option<Base>>,
    /// What each group of an axis has in it, in order.
    kids: [HashMap<Vec<String>, Vec<String>>; 2],
    runs: std::cell::RefCell<HashMap<RunKey, HashMap<String, Value>>>,
}

fn all_kids(nodes: &[Node], path: &mut Vec<String>, out: &mut HashMap<Vec<String>, Vec<String>>) {
    out.insert(path.clone(), nodes.iter().map(|n| n.label.clone()).collect());
    for n in nodes.iter().filter(|n| !n.children.is_empty()) {
        path.push(n.label.clone());
        all_kids(&n.children, path, out);
        path.pop();
    }
}

fn items_at(nodes: &[Node], level: usize, out: &mut Vec<(String, SortKey)>, seen: &mut HashSet<String>) {
    for n in nodes {
        if level > 0 {
            items_at(&n.children, level - 1, out, seen);
        } else if seen.insert(n.label.clone()) {
            out.push((n.label.clone(), n.key.clone()));
        }
    }
}

impl<'a> Shown<'a> {
    fn new(p: &'a Pivot, figure: Figure<'a>, rtree: &[Node], ctree: &[Node]) -> Shown<'a> {
        let find = |name: &str| [&p.rows, &p.cols].into_iter().enumerate().find_map(|(k, l)| l.iter().position(|f| f.name == name).map(|i| (k == 0, i)));
        let mut kids: [HashMap<Vec<String>, Vec<String>>; 2] = Default::default();
        let bases: Vec<Option<Base>> = p
            .values
            .iter()
            .map(|v| {
                let (rows, level) = find(&v.base).filter(|_| v.show_as.by_field())?;
                let (tree, k) = if rows { (rtree, 0) } else { (ctree, 1) };
                if kids[k].is_empty() {
                    all_kids(tree, &mut vec![], &mut kids[k]);
                }
                let f = if rows { &p.rows[level] } else { &p.cols[level] };
                let mut items = vec![];
                items_at(tree, level, &mut items, &mut HashSet::new());
                match f.sort {
                    ItemSort::Asc => items.sort_by(|a, b| cmp_key(&a.1, &b.1).then(a.0.cmp(&b.0))),
                    ItemSort::Desc => items.sort_by(|a, b| cmp_key(&b.1, &a.1).then(b.0.cmp(&a.0))),
                    ItemSort::Manual => items.sort_by(|a, b| manual_place(f, &a.0).cmp(&manual_place(f, &b.0)).then_with(|| cmp_key(&a.1, &b.1))),
                    // each group has its own order
                    ItemSort::ValueAsc | ItemSort::ValueDesc => {}
                }
                let order: Vec<String> = items.into_iter().map(|i| i.0).collect();
                let at = order.iter().cloned().enumerate().map(|(i, l)| (l, i)).collect();
                Some(Base { rows, level, order, at })
            })
            .collect();
        Shown { p, figure, bases, kids, runs: Default::default() }
    }

    fn get(&self, rp: &[String], cp: &[String], vi: usize, agg: Option<Agg>) -> Value {
        let v = (self.figure)(rp, cp, vi, agg);
        let pv = &self.p.values[vi];
        if pv.show_as == ShowAs::Normal || matches!(v, Value::Error(_)) {
            return v;
        }
        let num = |rp: &[String], cp: &[String]| (self.figure)(rp, cp, vi, agg).as_number_opt();
        let up = |p: &[String]| p[..p.len().saturating_sub(1)].to_vec();
        let x = v.as_number_opt();
        // (a cell with no records has 0% of a total)
        let share = |of: Option<f64>| match of {
            Some(d) if d != 0.0 => Value::Number(x.unwrap_or(0.0) / d),
            _ => Value::Error(XlError::Div0),
        };
        match pv.show_as {
            ShowAs::PctGrand => return share(num(&[], &[])),
            ShowAs::PctCol => return share(num(&[], cp)),
            ShowAs::PctRow => return share(num(rp, &[])),
            ShowAs::PctParentRow => return share(num(&up(rp), cp)),
            ShowAs::PctParentCol => return share(num(rp, &up(cp))),
            ShowAs::Index => {
                return match (num(&[], &[]), num(rp, &[]), num(&[], cp)) {
                    (Some(g), Some(r), Some(c)) if r * c != 0.0 => Value::Number(x.unwrap_or(0.0) * g / (r * c)),
                    _ => Value::Error(XlError::Div0),
                };
            }
            _ => {}
        }
        // the rest go by a field, which has to be in the report
        let Some(b) = &self.bases[vi] else { return Value::Error(XlError::NA) };
        let (own, other) = if b.rows { (rp, cp) } else { (cp, rp) };
        // where that field is itself added up there's nothing to compare
        let Some(item) = own.get(b.level) else { return Value::Empty };
        let at = |path: &[String]| if b.rows { num(path, other) } else { num(other, path) };
        let with = |item: &str| {
            let mut q = own.to_vec();
            q[b.level] = item.to_string();
            q
        };
        match pv.show_as {
            ShowAs::PctParent => share(at(&own[..=b.level])),
            ShowAs::Running | ShowAs::PctRunning | ShowAs::RankAsc | ShowAs::RankDesc => {
                let key = (vi, agg, own[..b.level].to_vec(), own[b.level + 1..].to_vec(), other.to_vec());
                let mut runs = self.runs.borrow_mut();
                let run = runs.entry(key).or_insert_with(|| {
                    let none = vec![];
                    let items = self.kids[usize::from(!b.rows)].get(&own[..b.level]).unwrap_or(&none);
                    along(pv.show_as, items.iter().map(|i| (i.clone(), at(&with(i)))).collect())
                });
                run.get(item).cloned().unwrap_or(Value::Empty)
            }
            _ => {
                let step = |by: isize| -> Option<&String> {
                    let sort = if b.rows { self.p.rows[b.level].sort } else { self.p.cols[b.level].sort };
                    if matches!(sort, ItemSort::ValueAsc | ItemSort::ValueDesc) {
                        let l = self.kids[usize::from(!b.rows)].get(&own[..b.level])?;
                        return l.get(l.iter().position(|i| i == item)?.checked_add_signed(by)?);
                    }
                    b.order.get(b.at.get(item)?.checked_add_signed(by)?)
                };
                let from = match &pv.base_item {
                    BaseItem::Previous => step(-1),
                    BaseItem::Next => step(1),
                    BaseItem::Item(i) if b.at.contains_key(i) => Some(i),
                    BaseItem::Item(_) => return Value::Error(XlError::NA),
                };
                // the item it goes from, and the first or last, have nothing to differ from
                let Some(from) = from.filter(|f| *f != item) else {
                    return if pv.show_as == ShowAs::PctOf && x.is_some() { Value::Number(1.0) } else { Value::Empty };
                };
                let y = at(&with(from));
                match (pv.show_as, x, y) {
                    // what's inside another item may not be inside this one
                    (_, Some(_), None) if own.len() > b.level + 1 && matches!(pv.base_item, BaseItem::Item(_)) => Value::Error(XlError::NA),
                    (ShowAs::Diff, ..) => Value::Number(x.unwrap_or(0.0) - y.unwrap_or(0.0)),
                    (_, None, _) => Value::Error(XlError::Null),
                    (_, _, None) => Value::Empty,
                    (_, _, Some(0.0)) => Value::Error(XlError::Div0),
                    (ShowAs::PctOf, Some(x), Some(y)) => Value::Number(x / y),
                    (_, Some(x), Some(y)) => Value::Number((x - y) / y),
                }
            }
        }
    }
}

/// Running totals or ranks along some items.
fn along(how: ShowAs, items: Vec<(String, Option<f64>)>) -> HashMap<String, Value> {
    if matches!(how, ShowAs::RankAsc | ShowAs::RankDesc) {
        // equal figures share a rank, and the next follows straight on
        let mut all: Vec<f64> = items.iter().filter_map(|i| i.1).collect();
        all.sort_by(|a, b| if how == ShowAs::RankAsc { a.total_cmp(b) } else { b.total_cmp(a) });
        all.dedup();
        let ranks: HashMap<u64, usize> = all.iter().enumerate().map(|(i, x)| ((x + 0.0).to_bits(), i + 1)).collect();
        return items.into_iter().map(|(l, x)| (l, x.and_then(|x| ranks.get(&(x + 0.0).to_bits()).copied()).map_or(Value::Empty, |r| Value::Number(r as f64)))).collect();
    }
    let total: f64 = items.iter().filter_map(|i| i.1).sum();
    let mut sum = None;
    items
        .into_iter()
        .map(|(l, x)| {
            if let Some(x) = x {
                sum = Some(sum.unwrap_or(0.0) + x);
            }
            let v = match sum {
                None => Value::Empty,
                Some(s) if how == ShowAs::Running => Value::Number(s),
                Some(_) if total == 0.0 => Value::Error(XlError::Div0),
                Some(s) => Value::Number(s / total),
            };
            (l, v)
        })
        .collect()
}

/// Compute the report. Cell coordinates are relative to the pivot's anchor.
pub fn compute(p: &Pivot, src: &SourceData) -> PivotResult {
    let mut res = PivotResult::default();
    let put = |res: &mut PivotResult, r: u32, c: u32, v: Value, role: Role, fmt: &str| {
        res.height = res.height.max(r + 1);
        res.width = res.width.max(c + 1);
        res.cells.push(OutCell { r, c, v, role, fmt: fmt.to_string() });
    };
    // report filters
    for (i, f) in p.filters.iter().enumerate() {
        let items = field_items(p, src, f);
        let visible: Vec<&String> = items.iter().filter(|i| !f.hidden.contains(*i)).collect();
        let label = if f.hidden.is_empty() { "(All)".to_string() } else if visible.len() == 1 { visible[0].clone() } else { "(Multiple Items)".to_string() };
        let label = if f.names.contains_key(&label) { f.caption(&label).to_string() } else { label };
        let (r, c) = p.filter_cell(i);
        put(&mut res, r, c, Value::Text(f.name.clone()), Role::FilterName, "");
        put(&mut res, r, c + 1, Value::Text(label), Role::FilterValue, "");
        res.drops.push(Drop { r, c: c + 1, area: Area::Filters, field: Some(i) });
    }
    let r0 = p.filter_rows();
    res.table_r = r0;
    let (nr, nc, nv) = (p.rows.len(), p.cols.len(), p.values.len());
    if nr == 0 && nc == 0 && nv == 0 {
        put(&mut res, r0, 0, Value::Text(p.name.clone()), Role::Placeholder, "");
        put(&mut res, r0 + 1, 0, Value::Text("To build a report, choose fields from the PivotTable Field List".into()), Role::Placeholder, "");
        return res;
    }
    let calcs = Calcs::new(&src.headers, &p.calcs);
    let sums = Sums::new(p, &calcs);
    let mut accs: HashMap<Key, Vec<Acc>> = HashMap::new();
    let mut row_paths: Vec<Path> = vec![];
    let mut col_paths: Vec<Path> = vec![];
    let mut seen_r: HashSet<Vec<String>> = HashSet::new();
    let mut seen_c: HashSet<Vec<String>> = HashSet::new();
    let made = MadeItems::new(p);
    for k in kept(p, src) {
        let rec = &src.records[k.at];
        if made.is_some() {
            sums.add(accs.entry((k.rows.clone(), k.cols.clone())).or_insert_with(|| sums.empty()), rec);
        } else {
            for i in 0..=nr {
                for j in 0..=nc {
                    sums.add(accs.entry((k.rows[..i].to_vec(), k.cols[..j].to_vec())).or_insert_with(|| sums.empty()), rec);
                }
            }
        }
        if seen_r.insert(k.rows.clone()) {
            row_paths.push((k.rows, k.row_keys));
        }
        if seen_c.insert(k.cols.clone()) {
            col_paths.push((k.cols, k.col_keys));
        }
    }
    if let Some(m) = &made {
        m.work_out(src, &sums, &mut accs, &mut row_paths, &mut col_paths);
        // the totals take in the items just worked out
        let mut all: HashMap<Key, Vec<Acc>> = HashMap::new();
        for ((rp, cp), a) in &accs {
            for i in 0..=nr {
                for j in 0..=nc {
                    let to = all.entry((rp[..i].to_vec(), cp[..j].to_vec())).or_insert_with(|| sums.empty());
                    to.iter_mut().zip(a).for_each(|(t, a)| t.merge(a));
                }
            }
        }
        accs = all;
    }
    let figure = |rp: &[String], cp: &[String], vi: usize, agg: Option<Agg>| -> Value { sums.get(accs.get(&(rp.to_vec(), cp.to_vec())), vi, agg) };
    let total = |rp: &[String], cp: &[String], f: &PField| if nv == 0 { 0.0 } else { figure(rp, cp, p.values.iter().position(|v| v.name == f.sort_by).unwrap_or(0), None).as_number_opt().unwrap_or(0.0) };
    let total_r = |pfx: &[String], f: &PField| total(pfx, &[], f);
    let total_c = |pfx: &[String], f: &PField| total(&[], pfx, f);
    // fields that show their items with no data
    let whole = |l: &[PField]| -> Vec<Option<Vec<(String, SortKey)>>> {
        l.iter().map(|f| f.all.then(|| every_item(p, src, f).into_iter().filter(|(l, k)| !f.hidden.contains(l) && f.label.as_ref().is_none_or(|x| matches!(x, LabelFilter::Text { .. }) && x.passes(f.caption(l), &Value::Text(l.clone())) && *k != SortKey::Blank)).collect())).collect()
    };
    let rtree = build_tree(&row_paths, 0, &p.rows, &[], &whole(&p.rows), &total_r);
    let ctree = build_tree(&col_paths, 0, &p.cols, &[], &whole(&p.cols), &total_c);
    let shown = Shown::new(p, &figure, &rtree, &ctree);
    let across = Axis::new(p, false);
    let down = Axis::new(p, true);
    let cols = if nc == 0 && nv == 0 { vec![] } else { across.lines(&ctree, p.grand_cols) };
    let rows = down.lines(&rtree, p.grand_rows);
    let compact = p.layout == PLayout::Compact;
    let depth = down.levels();
    let columns: Vec<usize> = (0..depth).map(|k| down.column(k)).collect();
    // with only values there's nothing to label
    let label_cols: u32 = if depth == 0 && nc == 0 { 0 } else if depth == 0 { 1 } else { columns[depth - 1] as u32 + 1 };
    res.label_cols = label_cols;
    let fmts: Vec<String> = (0..nv).map(|vi| value_fmt(p, src, vi)).collect();
    let text = |t: &str| if t.is_empty() { Value::Empty } else { Value::Text(t.to_string()) };
    let name = |x: &Part| match x {
        Part::Item(f, t) => p.cols[*f].caption(t).to_string(),
        Part::Value(v) => p.values[*v].name.clone(),
    };
    let row_name = |x: &Part| match x {
        Part::Item(f, t) => p.rows[*f].caption(t).to_string(),
        x => name(x),
    };
    // items that are numbers or dates are those in the cells, in the source's own format
    let numbers = |l: &[PField]| -> Vec<(HashMap<String, f64>, String)> {
        l.iter()
            .map(|f| {
                let plain = f.group == DateGroup::None && (f.bands.is_none() || Labels::new(p, src, f).span.is_none());
                let items = if plain { every_item(p, src, f) } else { vec![] };
                let fmt = src.fmts.get(p.root(f.col) as usize).filter(|x| *x != "General").cloned().unwrap_or_default();
                (items.into_iter().filter_map(|(l, k)| if let SortKey::Num(n) = k { Some((l, n)) } else { None }).filter(|x| !f.names.contains_key(&x.0)).collect(), fmt)
            })
            .collect()
    };
    let (row_numbers, col_numbers) = (numbers(&p.rows), numbers(&p.cols));
    let label = |x: &Part, rows: bool| -> (Value, String) {
        if let Part::Item(f, t) = x {
            let (list, fmt) = &if rows { &row_numbers } else { &col_numbers }[*f];
            if let Some(n) = list.get(*t) {
                return (Value::Number(*n), fmt.clone());
            }
        }
        (text(&if rows { row_name(x) } else { name(x) }), String::new())
    };
    // the captions above the row labels
    let mut captions: Vec<String> = (0..label_cols as usize)
        .map(|c| {
            let Some(k) = columns.iter().position(|x| *x == c) else { return String::new() };
            match down.field(k) {
                Some(_) if c == 0 && down.form(k) == PLayout::Compact => "Row Labels".into(),
                Some(f) => f.name.clone(),
                None if compact && nr > 0 => "Row Labels".into(),
                None => "Values".into(),
            }
        })
        .collect();
    captions.resize(label_cols as usize, String::new());
    if depth == 0 {
        captions.fill(String::new());
    }
    let toggle = |res: &mut PivotResult, r: u32, c: u32, rows: bool, field: usize, label: &str| {
        let list = if rows { &p.rows } else { &p.cols };
        if field + 1 < list.len() {
            res.toggles.push(Toggle { r, c, rows, field, label: label.to_string(), collapsed: list[field].collapsed.contains(label) });
        }
    };
    // header rows
    let mut r = r0;
    if nc > 0 {
        for c in 0..label_cols {
            put(&mut res, r, c, text(if c == 0 && nv == 1 && nr > 0 { &p.values[0].name } else { "" }), Role::Header, "");
        }
        // the names of the column fields, one to a cell
        let mut names: Vec<String> = if compact { vec!["Column Labels".into()] } else { p.cols.iter().map(|f| f.name.clone()).collect() };
        if let (false, Some(at)) = (compact, across.values_at) {
            names.insert(at, "Values".into());
        }
        for k in 0..cols.len().max(1) {
            put(&mut res, r, label_cols + k as u32, text(names.get(k).map(|n| n.as_str()).unwrap_or("")), Role::Header, "");
            if compact && k == 0 || !compact && k < across.levels() && across.values_at != Some(k) {
                let field = if compact { (nc == 1).then_some(0) } else { Some(k - usize::from(across.values_at.is_some_and(|v| v < k))) };
                res.drops.push(Drop { r, c: label_cols + k as u32, area: Area::Columns, field });
            }
        }
        r += 1;
        let levels = across.levels();
        for lv in 0..levels {
            for c in 0..label_cols {
                put(&mut res, r, c, text(if lv + 1 == levels { &captions[c as usize] } else { "" }), Role::Header, "");
            }
            let mut before: Option<&AxisLine> = None;
            for (k, l) in cols.iter().enumerate() {
                let c = label_cols + k as u32;
                let (v, fmt) = if l.kind == Line::Item {
                    let part = across.fresh(l, before).into_iter().find(|f| f.0 == lv).map(|f| f.1);
                    before = Some(l);
                    if let Some(Part::Item(f, t)) = part {
                        toggle(&mut res, r, c, false, f, t);
                    }
                    part.map_or((Value::Empty, String::new()), |x| label(&x, false))
                } else if l.level == lv {
                    (text(&across.total(l, &p.values)), String::new())
                } else {
                    (Value::Empty, String::new())
                };
                put(&mut res, r, c, v, Role::ColItem, &fmt);
            }
            r += 1;
        }
    } else {
        if p.values_row && across.values_at.is_some() {
            for c in 0..label_cols + cols.len() as u32 {
                put(&mut res, r, c, text(if c == label_cols { "Values" } else { "" }), Role::Header, "");
            }
            r += 1;
        }
        for c in 0..label_cols {
            put(&mut res, r, c, text(&captions[c as usize]), Role::Header, "");
        }
        for (k, l) in cols.iter().enumerate() {
            let t = match l.vi {
                Some(v) => p.values[v].name.as_str(),
                None if nv == 1 => p.values[0].name.as_str(),
                // several values, all down the rows
                None if compact => "",
                None => "Total",
            };
            put(&mut res, r, label_cols + k as u32, text(t), Role::Header, "");
        }
        r += 1;
    }
    res.header_rows = r - r0;
    if nr > 0 {
        for k in 0..label_cols as usize {
            // the fields whose labels are in the column
            let here: Vec<usize> = (0..depth).filter(|l| columns[*l] == k && down.values_at != Some(*l)).map(|l| l - usize::from(down.values_at.is_some_and(|v| v < l))).collect();
            if here.is_empty() {
                continue;
            }
            let field = (here.len() == 1).then(|| here[0]);
            res.drops.push(Drop { r: r - 1, c: k as u32, area: Area::Rows, field });
        }
    }
    res.drops.sort_by_key(|d| (d.r, d.c));
    // body
    let mut before: Option<&AxisLine> = None;
    for l in &rows {
        let mut closed = false;
        let role = match l.kind {
            Line::Item if depth == 0 => {
                if label_cols > 0 {
                    put(&mut res, r, 0, Value::Text(if nv == 1 { p.values[0].name.clone() } else { "Total".into() }), Role::GrandLabel, "");
                }
                Role::Grand
            }
            Line::Item => {
                let parts = down.fresh(l, before);
                before = Some(l);
                for (k, x) in parts {
                    let c = columns[k] as u32;
                    let mut parent = k < l.level || !l.leaf;
                    if let Part::Item(f, t) = x {
                        toggle(&mut res, r, c, true, f, t);
                        let shut = f + 1 < nr && p.rows[f].collapsed.contains(t);
                        closed |= shut && k == l.level;
                        parent |= shut;
                    }
                    let (v, fmt) = label(&x, true);
                    put(&mut res, r, c, v, Role::RowItem { level: (k - columns.iter().position(|x| *x == columns[k]).unwrap_or(k)) as u8, parent }, &fmt);
                }
                if l.leaf && !closed { Role::Value } else { Role::Subtotal }
            }
            Line::Subtotal => {
                put(&mut res, r, columns[l.level] as u32, Value::Text(down.total(l, &p.values)), Role::SubtotalLabel, "");
                Role::Subtotal
            }
            Line::Grand => {
                put(&mut res, r, 0, Value::Text(down.total(l, &p.values)), Role::GrandLabel, "");
                for c in 1..label_cols {
                    put(&mut res, r, c, Value::Empty, Role::GrandLabel, "");
                }
                Role::Grand
            }
            Line::Blank => {
                res.height = res.height.max(r + 1);
                r += 1;
                continue;
            }
        };
        if l.shows && nv > 0 {
            for (k, cl) in cols.iter().enumerate() {
                let c = label_cols + k as u32;
                let vi = l.vi.or(cl.vi).unwrap_or(0);
                put(&mut res, r, c, shown.get(&l.path, &cl.path, vi, l.agg.or(cl.agg)), role, &fmts[vi]);
                res.keys.insert((r, c), (l.path.clone(), cl.path.clone()));
                res.shows.insert((r, c), vi);
            }
        }
        r += 1;
    }
    res.columns = columns;
    res.row_items = rows;
    res.col_items = cols;
    res.height = res.height.max(r);
    let _ = ctree.iter().map(|n| &n.key).count();
    res
}

/// Finds what can be expanded and collapsed in PivotTables just read from a file.
pub fn find_toggles(wb: &mut Workbook) {
    for si in 0..wb.sheets.len() {
        for pi in 0..wb.sheets[si].pivots.len() {
            let p = &wb.sheets[si].pivots[pi];
            // (a very long source waits for the first refresh)
            if p.source.range.rows() > 200_000 && wb.sheet_index(&p.source.sheet).is_none_or(|i| wb.sheets[i].data_extent().0 > 200_000) {
                continue;
            }
            if let Ok(src) = read_source(wb, &p.source) {
                let t = compute(p, &src);
                wb.sheets[si].pivots[pi].toggles = Toggles(t.toggles, t.drops);
            }
        }
    }
}

/// What a PivotChart plots: one category per innermost row item, one series per innermost
/// column item (or per value field), leaving out subtotals and grand totals.
pub fn chart_series(p: &Pivot, res: &PivotResult) -> crate::chart::PivotSeries {
    let nv = p.values.len();
    let mut out = crate::chart::PivotSeries::default();
    if nv == 0 {
        return out;
    }
    let vals: HashMap<(u32, u32), &Value> = res.cells.iter().map(|c| ((c.r, c.c), &c.v)).collect();
    let top = res.table_r + res.header_rows;
    // a line's items, and its value when several share the axis
    let label = |l: &AxisLine, rows: bool| -> String { l.path.iter().zip(if rows { &p.rows } else { &p.cols }).map(|(s, f)| f.caption(s)).chain(l.vi.map(|v| p.values[v].name.as_str())).collect::<Vec<_>>().join(" - ") };
    let rows: Vec<(u32, &AxisLine)> = res.row_items.iter().enumerate().filter(|(_, l)| l.leaf).map(|(i, l)| (top + i as u32, l)).collect();
    for (_, l) in &rows {
        let t = label(l, true);
        out.cats.push(if t.is_empty() { "Total".into() } else { t });
    }
    for (k, l) in res.col_items.iter().enumerate().filter(|(_, l)| l.leaf) {
        let c = res.label_cols + k as u32;
        let t = label(l, false);
        let t = if !t.is_empty() { t } else if nv == 1 { p.values[0].name.clone() } else { "Total".into() };
        out.series.push((t, rows.iter().map(|(r, _)| vals.get(&(*r, c)).and_then(|v| v.as_number_opt())).collect()));
    }
    out.fmt = res.cells.iter().find(|c| c.role == Role::Value && !c.fmt.is_empty()).map(|c| c.fmt.clone()).unwrap_or_default();
    out
}

/// Records behind a value cell (Show Details / double-click).
pub fn detail_rows(p: &Pivot, src: &SourceData, rp: &[String], cp: &[String]) -> Vec<usize> {
    kept(p, src).into_iter().filter(|k| k.rows.starts_with(rp) && k.cols.starts_with(cp)).map(|k| k.at).collect()
}

// ---------------------------------------------------------------------------
// Persistence (a compact text form, stored in the workbook's custom properties)
// ---------------------------------------------------------------------------

fn esc(s: &str) -> String {
    let mut o = String::new();
    for ch in s.chars() {
        match ch {
            '%' | ';' | '|' | ',' | '=' | '\n' | '~' => o.push_str(&format!("%{:02X}", ch as u32)),
            _ => o.push(ch),
        }
    }
    o
}

fn unesc(s: &str) -> String {
    let mut o = String::new();
    let b: Vec<char> = s.chars().collect();
    let mut i = 0;
    while i < b.len() {
        if b[i] == '%' && i + 2 < b.len() {
            let h: String = b[i + 1..i + 3].iter().collect();
            if let Ok(n) = u32::from_str_radix(&h, 16) {
                if let Some(c) = char::from_u32(n) {
                    o.push(c);
                    i += 3;
                    continue;
                }
            }
        }
        o.push(b[i]);
        i += 1;
    }
    o
}

fn enum_idx<T: PartialEq + Copy>(all: &[T], v: T) -> usize {
    all.iter().position(|x| *x == v).unwrap_or(0)
}

fn field_str(f: &PField) -> String {
    let mut hidden: Vec<&String> = f.hidden.iter().collect();
    hidden.sort();
    let list = |v: Vec<String>| v.iter().map(|h| esc(h)).collect::<Vec<_>>().join("~");
    let mut collapsed: Vec<String> = f.collapsed.iter().cloned().collect();
    collapsed.sort();
    let mut parts = vec![
        f.col.to_string(),
        esc(&f.name),
        enum_idx(&ItemSort::ALL, f.sort).to_string(),
        enum_idx(&DateGroup::ALL, f.group).to_string(),
        list(hidden.into_iter().cloned().collect()),
        list(f.order.clone()),
        list(collapsed),
        f.label.as_ref().map(|x| list(label_parts(x))).unwrap_or_default(),
        f.value.as_ref().map(|x| list(value_parts(x))).unwrap_or_default(),
        f.bands.map(|b| format!("{}~{}~{}", b.start.map(|x| x.to_string()).unwrap_or_default(), b.end.map(|x| x.to_string()).unwrap_or_default(), b.by)).unwrap_or_default(),
    ];
    let two = |x: Option<bool>| x.map(|b| (b as u8).to_string()).unwrap_or_default();
    parts.push(match &f.subs {
        Subtotals::Report => String::new(),
        Subtotals::None => "n".into(),
        Subtotals::Automatic => "a".into(),
        Subtotals::By(l) => format!("b{}", l.iter().map(|a| enum_idx(&Agg::ALL, *a).to_string()).collect::<Vec<_>>().join("~")),
    });
    parts.push(two(f.top));
    parts.push(f.form.map(|x| enum_idx(&PLayout::ALL, x).to_string()).unwrap_or_default());
    parts.push(if f.gap || f.all { (f.gap as u8 + 2 * f.all as u8).to_string() } else { String::new() });
    let mut names: Vec<(&String, &String)> = f.names.iter().collect();
    names.sort();
    parts.push(list(names.into_iter().flat_map(|(a, b)| [a.clone(), b.clone()]).collect()));
    parts.push(esc(&f.sort_by));
    while parts.len() > 5 && parts.last().is_some_and(|p| p.is_empty()) {
        parts.pop();
    }
    parts.join(",")
}

fn field_parse(s: &str) -> Option<PField> {
    let p: Vec<&str> = s.split(',').collect();
    if p.len() < 5 {
        return None;
    }
    let bands = p.get(9).and_then(|b| {
        let mut n = b.split('~').map(|x| x.parse::<f64>().ok());
        Some(Bands { start: n.next()?, end: n.next()?, by: n.next()?? })
    });
    let at = |i: usize| p.get(i).copied().filter(|x| !x.is_empty());
    let subs = match at(10) {
        Some("n") => Subtotals::None,
        Some("a") => Subtotals::Automatic,
        Some(b) if b.starts_with('b') => Subtotals::By(b[1..].split('~').filter_map(|i| Agg::ALL.get(i.parse::<usize>().ok()?).copied()).collect()),
        _ => Subtotals::Report,
    };
    let more = at(13).and_then(|x| x.parse::<u8>().ok()).unwrap_or(0);
    let names: Vec<String> = at(14).map(|n| n.split('~').map(unesc).collect()).unwrap_or_default();
    Some(PField {
        subs,
        top: at(11).map(|x| x == "1"),
        form: at(12).and_then(|x| PLayout::ALL.get(x.parse::<usize>().ok()?).copied()),
        gap: more & 1 != 0,
        all: more & 2 != 0,
        names: names.chunks(2).filter(|c| c.len() == 2).map(|c| (c[0].clone(), c[1].clone())).collect(),
        sort_by: at(15).map(unesc).unwrap_or_default(),
        bands,
        col: p[0].parse().ok()?,
        name: unesc(p[1]),
        sort: *ItemSort::ALL.get(p[2].parse::<usize>().ok()?)?,
        group: *DateGroup::ALL.get(p[3].parse::<usize>().ok()?)?,
        hidden: if p[4].is_empty() { HashSet::new() } else { p[4].split('~').map(unesc).collect() },
        label: p.get(7).and_then(|o| label_from(&o.split('~').map(unesc).collect::<Vec<_>>())),
        value: p.get(8).and_then(|o| value_from(&o.split('~').map(unesc).collect::<Vec<_>>())),
        collapsed: p.get(6).filter(|o| !o.is_empty()).map(|o| o.split('~').map(unesc).collect()).unwrap_or_default(),
        order: p.get(5).filter(|o| !o.is_empty()).map(|o| o.split('~').map(unesc).collect()).unwrap_or_default(),
    })
}

/// Serialise a pivot (with the sheet it lives on) to one line.
pub fn to_string(sheet: &str, p: &Pivot) -> String {
    let list = |v: &[PField]| v.iter().map(field_str).collect::<Vec<_>>().join("|");
    let vals = p.values.iter().map(|v| {
        let from = match &v.base_item {
            _ if v.base.is_empty() => String::new(),
            BaseItem::Previous => format!(",{},p", esc(&v.base)),
            BaseItem::Next => format!(",{},n", esc(&v.base)),
            BaseItem::Item(i) => format!(",{},i{}", esc(&v.base), esc(i)),
        };
        format!("{},{},{},{},{}{}", v.col, esc(&v.name), enum_idx(&Agg::ALL, v.agg), enum_idx(&ShowAs::ALL, v.show_as), esc(&v.num_fmt), from)
    }).collect::<Vec<_>>().join("|");
    let out = p.out.map(|r| r.to_a1()).unwrap_or_default();
    format!(
        "v=1;sheet={};name={};src={};at={},{};rows={};cols={};vals={};filt={};lay={};gr={};gc={};sub={};out={}{}{}{}{}{}{}",
        esc(sheet),
        esc(&p.name),
        esc(&p.source.to_formula()),
        p.anchor.0,
        p.anchor.1,
        list(&p.rows),
        list(&p.cols),
        vals,
        list(&p.filters),
        enum_idx(&PLayout::ALL, p.layout),
        p.grand_rows as u8,
        p.grand_cols as u8,
        if p.subtotals && p.below { 2 } else { p.subtotals as u8 },
        out,
        if p.named.is_empty() { String::new() } else { format!(";named={}", esc(&p.named)) },
        if p.data_rows || p.data_at.is_some() { format!(";dr={};da={}", p.data_rows as u8, p.data_at.map(|a| a.to_string()).unwrap_or_default()) } else { String::new() },
        format!("{}{}", if p.values_row { ";vr=1" } else { "" }, if p.buttons { "" } else { ";btn=0" }),
        if p.calcs.is_empty() { String::new() } else { format!(";calc={}", p.calcs.iter().map(|c| format!("{},{}", esc(&c.name), esc(&c.formula))).collect::<Vec<_>>().join("|")) },
        format!(
            "{}{}{}",
            if p.slices.is_empty() { String::new() } else { format!(";slice={}", p.slices.iter().map(|s| format!("{}:{}{}:{}", esc(&s.cache), s.dates as u8, s.on as u8, field_str(&s.field))).collect::<Vec<_>>().join("|")) },
            if p.page_wrap > 0 || p.page_over { format!(";pages={},{}", p.page_wrap, p.page_over as u8) } else { String::new() },
            if p.items.is_empty() { String::new() } else { format!(";items={}", p.items.iter().map(|i| format!("{},{},{}", i.col, esc(&i.name), esc(&i.formula))).collect::<Vec<_>>().join("|")) }
        ),
        if p.hands.is_empty() {
            String::new()
        } else {
            let group = |g: &(String, Vec<String>)| std::iter::once(&g.0).chain(&g.1).map(|i| esc(i)).collect::<Vec<_>>().join("~");
            format!(";hand={}", p.hands.iter().map(|h| format!("{},{},{}", h.base, esc(&h.name), h.groups.iter().map(group).collect::<Vec<_>>().join(","))).collect::<Vec<_>>().join("|"))
        }
    )
}

pub fn from_string(s: &str) -> Option<(String, Pivot)> {
    let mut kv: HashMap<&str, &str> = HashMap::new();
    for part in s.split(';') {
        if let Some((k, v)) = part.split_once('=') {
            kv.insert(k, v);
        }
    }
    let list = |k: &str| -> Vec<PField> { kv.get(k).filter(|s| !s.is_empty()).map(|s| s.split('|').filter_map(field_parse).collect()).unwrap_or_default() };
    let (a, b) = kv.get("at")?.split_once(',')?;
    let source = DataRef::parse(&unesc(kv.get("src")?))?;
    let mut p = Pivot::new(&unesc(kv.get("name")?), source, (a.parse().ok()?, b.parse().ok()?));
    p.rows = list("rows");
    p.cols = list("cols");
    p.filters = list("filt");
    p.values = kv
        .get("vals")
        .filter(|s| !s.is_empty())
        .map(|s| {
            s.split('|')
                .filter_map(|v| {
                    let q: Vec<&str> = v.split(',').collect();
                    if q.len() < 5 {
                        return None;
                    }
                    let base_item = match q.get(6).map(|i| i.split_at(i.len().min(1))) {
                        Some(("n", _)) => BaseItem::Next,
                        Some(("i", i)) => BaseItem::Item(unesc(i)),
                        _ => BaseItem::Previous,
                    };
                    Some(PValue { base: q.get(5).map(|b| unesc(b)).unwrap_or_default(), base_item, col: q[0].parse().ok()?, name: unesc(q[1]), agg: *Agg::ALL.get(q[2].parse::<usize>().ok()?)?, show_as: *ShowAs::ALL.get(q[3].parse::<usize>().ok()?)?, num_fmt: unesc(q[4]) })
                })
                .collect()
        })
        .unwrap_or_default();
    p.layout = kv.get("lay").and_then(|v| v.parse::<usize>().ok()).and_then(|i| PLayout::ALL.get(i).copied()).unwrap_or_default();
    p.grand_rows = kv.get("gr") != Some(&"0");
    p.grand_cols = kv.get("gc") != Some(&"0");
    p.subtotals = kv.get("sub") != Some(&"0");
    p.below = kv.get("sub") == Some(&"2");
    p.data_rows = kv.get("dr") == Some(&"1");
    p.data_at = kv.get("da").and_then(|a| a.parse().ok());
    p.calcs = kv.get("calc").map(|s| s.split('|').filter_map(|c| c.split_once(',')).map(|(n, f)| CalcField { name: unesc(n), formula: unesc(f) }).collect()).unwrap_or_default();
    p.hands = kv.get("hand").map(|s| s.split('|').filter_map(|h| {
        let mut it = h.split(',');
        let (base, name) = (it.next()?.parse().ok()?, unesc(it.next()?));
        let groups = it.filter_map(|g| {
            let mut i = g.split('~').map(unesc);
            Some((i.next()?, i.collect()))
        });
        Some(HandGroups { base, name, groups: groups.collect() })
    }).collect()).unwrap_or_default();
    if let Some((a, b)) = kv.get("pages").and_then(|s| s.split_once(',')) {
        (p.page_wrap, p.page_over) = (a.parse().unwrap_or(0), b == "1");
    }
    p.items = kv.get("items").map(|s| s.split('|').filter_map(|i| {
        let mut it = i.split(',');
        Some(CalcItem { col: it.next()?.parse().ok()?, name: unesc(it.next()?), formula: unesc(it.next()?) })
    }).collect()).unwrap_or_default();
    p.slices = kv.get("slice").map(|s| s.split('|').filter_map(|x| {
        let mut it = x.splitn(3, ':');
        let (cache, flags) = (unesc(it.next()?), it.next()?);
        Some(Slice { cache, dates: flags.starts_with('1'), on: flags.ends_with('1'), field: field_parse(it.next()?)? })
    }).collect()).unwrap_or_default();
    p.values_row = kv.get("vr") == Some(&"1");
    p.buttons = kv.get("btn") != Some(&"0");
    p.out = kv.get("out").and_then(|s| crate::address::parse_range(s));
    p.named = kv.get("named").map(|s| unesc(s)).unwrap_or_default();
    Some((unesc(kv.get("sheet")?), p))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn wb() -> Workbook {
        let mut wb = Workbook::new();
        let rows = [
            ["Date", "Account", "Dept", "Net"],
            ["01/01/2024", "Rent", "Finance", "100"],
            ["15/01/2024", "Travel", "Sales", "50"],
            ["02/02/2024", "Rent", "Finance", "100"],
            ["03/02/2024", "Travel", "Ops", "30"],
            ["04/04/2024", "Software", "Sales", "80"],
        ];
        for (r, row) in rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                wb.set_input(0, r as u32, c as u32, v);
            }
        }
        wb
    }

    fn cell(res: &PivotResult, r: u32, c: u32) -> Value {
        res.cells.iter().rev().find(|x| x.r == r && x.c == c).map(|x| x.v.clone()).unwrap_or(Value::Empty)
    }

    fn setup() -> (SourceData, Pivot) {
        let wb = wb();
        let dr = DataRef::new("Sheet1", Range::new(0, 0, 5, 3));
        let src = read_source(&wb, &dr).unwrap();
        (src, Pivot::new("PivotTable1", dr, (0, 0)))
    }

    #[test]
    fn simple_sum_by_account() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        assert_eq!(p.values[0].name, "Sum of Net");
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 0, 0), Value::Text("Row Labels".into()));
        assert_eq!(cell(&res, 0, 1), Value::Text("Sum of Net".into()));
        assert_eq!(cell(&res, 1, 0), Value::Text("Rent".into()));
        assert_eq!(cell(&res, 1, 1), Value::Number(200.0));
        assert_eq!(cell(&res, 2, 0), Value::Text("Software".into()));
        assert_eq!(cell(&res, 3, 1), Value::Number(80.0));
        assert_eq!(cell(&res, 4, 0), Value::Text("Grand Total".into()));
        assert_eq!(cell(&res, 4, 1), Value::Number(360.0));
    }

    #[test]
    fn columns_and_grand_totals() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 2, Area::Columns, None);
        p.add(&src, 3, Area::Values, None);
        let res = compute(&p, &src);
        // header: Sum of Net | Column Labels ; Row Labels | Finance | Ops | Sales | Grand Total
        assert_eq!(cell(&res, 0, 1), Value::Text("Column Labels".into()));
        assert_eq!(cell(&res, 1, 1), Value::Text("Finance".into()));
        assert_eq!(cell(&res, 1, 4), Value::Text("Grand Total".into()));
        // Travel row: Ops 30, Sales 50, total 80
        assert_eq!(cell(&res, 4, 0), Value::Text("Travel".into()));
        assert_eq!(cell(&res, 4, 2), Value::Number(30.0));
        assert_eq!(cell(&res, 4, 3), Value::Number(50.0));
        assert_eq!(cell(&res, 4, 4), Value::Number(80.0));
        assert_eq!(cell(&res, 4, 1), Value::Empty);
        assert_eq!(cell(&res, 5, 4), Value::Number(360.0));
    }

    #[test]
    fn date_grouping_and_filters() {
        let (src, mut p) = setup();
        p.add(&src, 0, Area::Rows, None);
        p.rows[0].group = DateGroup::Months;
        p.add(&src, 3, Area::Values, None);
        p.add(&src, 2, Area::Filters, None);
        p.filters[0].hidden.insert("Sales".into());
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 0, 1), Value::Text("(Multiple Items)".into()));
        assert_eq!(res.table_r, 2);
        assert_eq!(cell(&res, 3, 0), Value::Text("Jan".into()));
        assert_eq!(cell(&res, 3, 1), Value::Number(100.0));
        assert_eq!(cell(&res, 4, 0), Value::Text("Feb".into()));
        assert_eq!(cell(&res, 4, 1), Value::Number(130.0));
        assert_eq!(cell(&res, 5, 0), Value::Text("Grand Total".into()));
    }

    #[test]
    fn tabular_subtotals_and_show_as() {
        let (src, mut p) = setup();
        p.layout = PLayout::Tabular;
        p.add(&src, 2, Area::Rows, None);
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        p.values[0].show_as = ShowAs::PctGrand;
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 0, 0), Value::Text("Dept".into()));
        assert_eq!(cell(&res, 0, 1), Value::Text("Account".into()));
        assert_eq!(cell(&res, 1, 0), Value::Text("Finance".into()));
        assert_eq!(cell(&res, 1, 1), Value::Text("Rent".into()));
        assert_eq!(cell(&res, 2, 0), Value::Text("Finance Total".into()));
        if let Value::Number(n) = cell(&res, 2, 2) {
            assert!((n - 200.0 / 360.0).abs() < 1e-9);
        } else {
            panic!()
        }
        let keys = res.keys.get(&(1, 2)).unwrap();
        assert_eq!(detail_rows(&p, &src, &keys.0, &keys.1).len(), 2);
    }

    #[test]
    fn sort_by_value_and_counts() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        p.add(&src, 1, Area::Values, None);
        assert_eq!(p.values[1].agg, Agg::Count);
        p.rows[0].sort = ItemSort::ValueDesc;
        let res = compute(&p, &src);
        assert_eq!(cell(&res, 1, 0), Value::Text("Rent".into()));
        // Travel and Software both come to 80: largest first turns the usual order round, as in Excel
        assert_eq!(cell(&res, 2, 0), Value::Text("Travel".into()));
        assert_eq!(cell(&res, 2, 2), Value::Number(2.0));
    }

    #[test]
    fn pivot_chart_uses_leaf_rows() {
        let (src, mut p) = setup();
        p.add(&src, 2, Area::Rows, None);
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 3, Area::Values, None);
        let res = compute(&p, &src);
        let cs = chart_series(&p, &res);
        assert_eq!(cs.cats, vec!["Finance - Rent", "Ops - Travel", "Sales - Software", "Sales - Travel"]);
        assert_eq!(cs.series.len(), 1);
        assert_eq!(cs.series[0].1, vec![Some(200.0), Some(30.0), Some(80.0), Some(50.0)]);
        p.add(&src, 2, Area::Columns, None);
        let res = compute(&p, &src);
        let cs = chart_series(&p, &res);
        assert_eq!(cs.series.iter().map(|s| s.0.clone()).collect::<Vec<_>>(), vec!["Finance", "Ops", "Sales"]);
    }

    #[test]
    fn values_move_among_the_fields() {
        let (src, mut p) = setup();
        for c in [1, 2] {
            p.add(&src, c, Area::Rows, None);
        }
        p.add(&src, 3, Area::Values, None);
        assert_eq!(p.area_fields(Area::Columns), Vec::<String>::new(), "one value needs no place");
        p.add(&src, 3, Area::Values, None);
        assert_eq!(p.area_fields(Area::Columns), ["Σ Values"]);
        p.move_chip(Area::Columns, 0, Area::Rows, 1);
        assert_eq!((p.area_fields(Area::Rows), p.area_fields(Area::Columns).len()), (vec!["Account".into(), "Σ Values".into(), "Dept".into()], 0));
        assert_eq!((p.data_rows, p.data_at), (true, Some(1)));
        assert_eq!((p.field_at(Area::Rows, 0), p.field_at(Area::Rows, 1), p.field_at(Area::Rows, 2)), (Some(0), None, Some(1)));
        p.move_chip(Area::Rows, 0, Area::Rows, 2);
        assert_eq!(p.area_fields(Area::Rows), ["Σ Values", "Dept", "Account"]);
        p.move_chip(Area::Rows, 1, Area::Columns, 0);
        assert_eq!((p.area_fields(Area::Rows), p.area_fields(Area::Columns)), (vec!["Σ Values".into(), "Account".into()], vec!["Dept".to_string()]));
        p.move_chip(Area::Rows, 0, Area::Filters, 0);
        assert!(p.data_rows, "values can't be a filter");
        p.move_chip(Area::Rows, 0, Area::Columns, 0);
        assert_eq!((p.area_fields(Area::Columns), p.data_rows, p.data_at), (vec!["Σ Values".into(), "Dept".into()], false, Some(0)));
    }

    #[test]
    fn persistence_round_trip() {
        let (src, mut p) = setup();
        p.add(&src, 1, Area::Rows, None);
        p.add(&src, 2, Area::Filters, None);
        p.filters[0].hidden.insert("Sales; ops|x".into());
        p.add(&src, 3, Area::Values, None);
        p.values[0].num_fmt = "#,##0.00;[Red]-#,##0.00".into();
        p.layout = PLayout::Outline;
        p.named = "Table 1;a".into();
        p.values[0].show_as = ShowAs::PctDiff;
        p.values[0].base = "Acc,ount".into();
        p.values[0].base_item = BaseItem::Item("p|x".into());
        p.rows[0].subs = Subtotals::By(vec![Agg::Count, Agg::Max]);
        p.rows[0].top = Some(false);
        p.rows[0].form = Some(PLayout::Tabular);
        (p.rows[0].gap, p.rows[0].all) = (true, true);
        p.rows[0].names = [("a~b".to_string(), "c,d".to_string())].into();
        p.rows[0].sort_by = "Sum, of".into();
        (p.page_wrap, p.page_over) = (2, true);
        p.items = vec![CalcItem { col: 1, name: "x|y".into(), formula: "Rent*2".into() }];
        p.rows[0].bands = Some(Bands { start: None, end: Some(100.5), by: 0.25 });
        p.hands = vec![HandGroups { name: "Dept;2".into(), base: 2, groups: vec![("A~b".into(), vec!["x,y".into(), "z".into()]), ("C".into(), vec!["q".into()])] }];
        p.rows[0].sort = ItemSort::Manual;
        p.rows[0].order = vec!["Travel".into(), "a~b, c".into()];
        p.rows[0].collapsed = ["Travel".to_string(), "x|y".into()].into();
        p.rows[0].label = Some(LabelFilter::Text { op: crate::pivot_calc::Op::Between, a: "a,b".into(), b: "~".into() });
        p.rows[0].value = Some(ValueFilter { by: "Sum; of".into(), test: crate::pivot_calc::ValueTest::Top { bottom: true, n: 2.5, unit: crate::pivot_calc::TopUnit::Percent } });
        p.calcs = vec![CalcField { name: "Rate, %".into(), formula: "'Net|x'/VAT".into() }];
        p.data_rows = true;
        p.data_at = Some(0);
        p.below = true;
        p.buttons = false;
        p.values_row = true;
        p.out = Some(Range::new(0, 0, 5, 2));
        let s = to_string("Pivot Sheet", &p);
        let (sh, q) = from_string(&s).unwrap();
        assert_eq!(sh, "Pivot Sheet");
        assert_eq!(q, p);
    }
}
