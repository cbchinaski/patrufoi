//! Rânduri și coloane ascunse: intervale în model, `hidden` / `zeroHeight` în XML.

use serde::{Deserialize, Serialize};

use crate::xlsx_patch_xml::{attr_spans, open_tag, set_attr, tag_attr, Doc, Edit, Node};

pub const LAST_ROW: u32 = 1_048_575;
pub const LAST_COL: u32 = 16_383;
/// Câte `<row>` scriem cel mult doar ca să ținem minte ce e ascuns.
const MAX_NEW_ROWS: usize = 100_000;

/// Intervale închise, numărate de la 0, în ordine și fără atingeri între ele.
pub type Spans = Vec<(u32, u32)>;

/// Ce e ascuns pe o foaie. La citire, lipsă = nimic ascuns. La scriere, lipsă = ca în original
/// (copiile de recuperare vechi nu știu de ascunse), iar o listă goală = totul e vizibil.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Hidden {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden_rows: Option<Spans>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub hidden_cols: Option<Spans>,
    /// Rândurile de date ale filtrelor cu criterii din fișier: ce e ascuns aici a ascuns filtrul.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub filter_rows: Option<Spans>,
}

impl Hidden {
    pub fn has_row(&self, row: u32) -> bool {
        self.hidden_rows.as_ref().is_some_and(|s| contains(s, row))
    }

    pub fn has_col(&self, col: u16) -> bool {
        self.hidden_cols.as_ref().is_some_and(|s| contains(s, u32::from(col)))
    }

    pub fn hides_something(&self) -> bool {
        self.hidden_rows.iter().chain(&self.hidden_cols).any(|s| !s.is_empty())
    }
}

pub fn normalize(spans: &[(u32, u32)], last: u32) -> Spans {
    let mut all: Spans = spans.iter().filter(|s| s.0 <= s.1 && s.0 <= last).map(|s| (s.0, s.1.min(last))).collect();
    all.sort_unstable();
    let mut out: Spans = Vec::with_capacity(all.len());
    for (from, to) in all {
        match out.last_mut() {
            Some(prev) if from <= prev.1.saturating_add(1) => prev.1 = prev.1.max(to),
            _ => out.push((from, to)),
        }
    }
    out
}

pub fn contains(spans: &[(u32, u32)], at: u32) -> bool {
    let i = spans.partition_point(|s| s.1 < at);
    spans.get(i).is_some_and(|s| s.0 <= at)
}

/// Ce lipsește din `spans` între 0 și `last`.
fn complement(spans: &[(u32, u32)], last: u32) -> Spans {
    let mut out = Vec::new();
    let mut from = 0;
    for &(a, b) in spans {
        if a > from {
            out.push((from, a - 1));
        }
        from = b + 1;
    }
    if from <= last {
        out.push((from, last));
    }
    out
}

/// Intervalele în care două liste nu spun același lucru, cu starea din `new`.
fn changes(old: &[(u32, u32)], new: &[(u32, u32)]) -> Vec<(u32, u32, bool)> {
    let mut cuts: Vec<u32> = old.iter().chain(new).flat_map(|s| [s.0, s.1 + 1]).collect();
    cuts.sort_unstable();
    cuts.dedup();
    cuts.windows(2)
        .filter(|w| contains(old, w[0]) != contains(new, w[0]))
        .map(|w| (w[0], w[1] - 1, contains(new, w[0])))
        .collect()
}

pub fn is_on(value: Option<&str>) -> bool {
    matches!(value, Some("1" | "true"))
}

/// Un rând cu înălțimea fixată la 0 e ascuns și fără `hidden`.
pub fn row_is_hidden(hidden: bool, height: Option<f64>, custom_height: bool) -> bool {
    hidden || (custom_height && height == Some(0.0))
}

/// Excel tratează ca ascunsă și o coloană cu lățimea 0 sau fără lățime.
pub fn col_is_hidden(hidden: bool, width: Option<f64>) -> bool {
    hidden || width.is_none_or(|w| w <= 0.0)
}

/// Adună ce spune XML-ul unei foi, pe măsură ce e citit.
#[derive(Default)]
pub struct Reader {
    rows: Spans,
    listed: Spans,
    cols: Spans,
    zero_height: bool,
    filters: Spans,
}

impl Reader {
    fn push(spans: &mut Spans, from: u32, to: u32) {
        match spans.last_mut() {
            Some(prev) if prev.1 + 1 == from => prev.1 = to,
            _ => spans.push((from, to)),
        }
    }

    pub fn zero_height(&mut self) {
        self.zero_height = true;
    }

    /// `row` de la 0.
    pub fn row(&mut self, row: u32, hidden: bool) {
        if hidden {
            Self::push(&mut self.rows, row, row);
        }
        if self.zero_height {
            Self::push(&mut self.listed, row, row);
        }
    }

    /// Intervalul de la 0.
    pub fn cols(&mut self, from: u32, to: u32) {
        Self::push(&mut self.cols, from, to);
    }

    /// Zona unui filtru cu criterii, cu tot cu rândul de antet.
    pub fn filter(&mut self, first: u32, last: u32) {
        if last > first {
            self.filters.push((first + 1, last));
        }
    }

    pub fn finish(mut self) -> Hidden {
        if self.zero_height {
            self.rows.extend(complement(&normalize(&self.listed, LAST_ROW), LAST_ROW));
        }
        let some = |spans: &Spans, last: u32| Some(normalize(spans, last)).filter(|s| !s.is_empty());
        Hidden {
            hidden_rows: some(&self.rows, LAST_ROW),
            hidden_cols: some(&self.cols, LAST_COL),
            filter_rows: some(&self.filters, LAST_ROW),
        }
    }
}

/// Zona filtrului unui tabel, dacă are criterii: (primul rând, ultimul rând), de la 0.
pub fn table_filter(xml: &str) -> Option<(u32, u32)> {
    let doc = Doc::parse(xml.as_bytes()).ok()?;
    let local = |n: &Node| n.name.rsplit(':').next().unwrap_or("").to_string();
    let filter = doc.root.children.iter().find(|c| local(c) == "autoFilter")?;
    filter.children.iter().find(|c| local(c) == "filterColumn" && !c.children.is_empty())?;
    let area = crate::xlsx_patch::parse_rect(&doc.attr(filter, "ref")?).ok()?;
    Some((area.0, area.2))
}

/// Ce se schimbă la rândurile unei foi. Gol când modelul spune același lucru ca fișierul.
#[derive(Default)]
pub struct RowPlan {
    /// Rândurile existente care își schimbă starea și cele care trebuie create.
    pub rows: std::collections::BTreeMap<u32, bool>,
    /// Starea cerută; `None` = neatinsă, deci rămâne cea citită.
    pub wanted: Option<Spans>,
    /// `zeroHeight` pus sau scos.
    pub zero_height: Option<bool>,
}

pub fn wanted(model: &Option<Spans>, base: &Option<Spans>, last: u32) -> Spans {
    normalize(model.as_ref().or(base.as_ref()).map_or(&[][..], |s| s), last)
}

pub fn differs(model: &Option<Spans>, base: &Option<Spans>, last: u32) -> bool {
    wanted(model, base, last) != wanted(base, base, last)
}

fn row_state(doc: &Doc, row: &Node) -> bool {
    row_is_hidden(
        is_on(doc.attr(row, "hidden").as_deref()),
        doc.attr(row, "ht").and_then(|v| v.parse().ok()),
        is_on(doc.attr(row, "customHeight").as_deref()),
    )
}

/// `rows`: elementele `<row>` din fișier, în ordine, cu numărul lor de la 0.
pub fn plan_rows<'a>(
    doc: &Doc,
    format: Option<&Node>,
    rows: impl Iterator<Item = (u32, &'a Node)>,
    new: Spans,
) -> Result<RowPlan, String> {
    let had_zero = format.is_some_and(|f| is_on(doc.attr(f, "zeroHeight").as_deref()));
    let zero = new.last().is_some_and(|s| s.1 == LAST_ROW);
    let mut plan = RowPlan { zero_height: (zero != had_zero).then_some(zero), ..RowPlan::default() };
    let mut listed: Spans = Vec::new();
    for (at, node) in rows {
        Reader::push(&mut listed, at, at);
        let hide = contains(&new, at);
        if hide != row_state(doc, node) {
            plan.rows.insert(at, hide);
        }
    }
    // Fără `<row>`, un rând urmează foaia: vizibil de obicei, ascuns cu `zeroHeight`.
    let missing = complement(&listed, LAST_ROW);
    let odd = if zero { complement(&new, LAST_ROW) } else { new.clone() };
    let mut created = 0usize;
    for &(from, to) in &missing {
        let first = odd.partition_point(|s| s.1 < from);
        for &(a, b) in odd[first..].iter().take_while(|s| s.0 <= to) {
            let (a, b) = (a.max(from), b.min(to));
            created += (b - a) as usize + 1;
            if created > MAX_NEW_ROWS {
                return Err("prea multe rânduri goale de ascuns".into());
            }
            plan.rows.extend((a..=b).map(|r| (r, !zero)));
        }
    }
    plan.wanted = Some(new);
    Ok(plan)
}

/// Eticheta unui rând ascuns sau afișat; restul atributelor rămân.
pub fn row_tag(tag: &str, hide: bool) -> String {
    if hide {
        return set_attr(tag, "hidden", Some("1"));
    }
    let tag = set_attr(tag, "hidden", None);
    // Un rând afișat cu înălțimea 0 tot nu s-ar vedea.
    if tag_attr(&tag, "ht").and_then(|v| v.parse::<f64>().ok()) == Some(0.0) {
        return set_attr(&set_attr(&tag, "ht", None), "customHeight", None);
    }
    tag
}

/// `zeroHeight` pe `<sheetFormatPr>`, creat dacă lipsește.
pub fn zero_height_edit(doc: &Doc, prefix: &str, format: Option<&Node>, before: usize, on: bool) -> Option<Edit> {
    match format {
        Some(node) => {
            let tag = set_attr(doc.start_tag(node), "zeroHeight", on.then_some("1"));
            Some(Edit::start_tag(node, tag))
        }
        None if on => {
            Some(Edit::insert(before, format!("<{prefix}sheetFormatPr defaultRowHeight=\"15\" zeroHeight=\"1\"/>")))
        }
        None => None,
    }
}

pub fn ranged(tag: &str, min: u32, max: u32) -> String {
    set_attr(&set_attr(tag, "min", Some(&min.to_string())), "max", Some(&max.to_string()))
}

/// Taie lista `(min, max, etichetă)` (de la 1) la marginile intervalului și umple golurile cu
/// `<col>` fără proprietăți. Întoarce pozițiile din interval.
pub fn carve(list: &mut Vec<(u32, u32, String)>, name: &str, from: u32, to: u32) -> std::ops::Range<usize> {
    let (mut before, mut inside, mut after) = (Vec::new(), Vec::new(), Vec::new());
    for (min, max, tag) in list.drain(..) {
        let piece = |a: u32, b: u32| (a, b, if (a, b) == (min, max) { tag.clone() } else { ranged(&tag, a, b) });
        if min < from {
            before.push(piece(min, max.min(from - 1)));
        }
        if max >= from && min <= to {
            inside.push(piece(min.max(from), max.min(to)));
        }
        if max > to {
            after.push(piece(min.max(to + 1), max));
        }
    }
    let start = before.len();
    *list = before;
    let mut next = from;
    for (a, b, tag) in inside.into_iter().chain([(to + 1, to + 1, String::new())]) {
        if a > next {
            let last = a - 1;
            list.push((next, last, format!("<{name} min=\"{next}\" max=\"{last}\"/>")));
        }
        if a <= to {
            list.push((a, b, tag));
        }
        next = b + 1;
    }
    let end = list.len();
    list.extend(after);
    start..end
}

/// Ascunde și afișează coloanele schimbate în lista `(min, max, etichetă)`.
pub fn patch_col_list(list: &mut Vec<(u32, u32, String)>, name: &str, old: &[(u32, u32)], new: &[(u32, u32)]) {
    for (from, to, hide) in changes(old, new) {
        let range = carve(list, name, from + 1, to + 1);
        let pieces: Vec<(u32, u32, String)> = list.drain(range.clone()).collect();
        let done = pieces.into_iter().filter_map(|(a, b, tag)| {
            if hide {
                return Some((a, b, set_attr(&tag, "hidden", Some("1"))));
            }
            let mut tag = set_attr(&tag, "hidden", None);
            let width = tag_attr(&tag, "width").and_then(|v| v.parse::<f64>().ok());
            if col_is_hidden(false, width) {
                tag = set_attr(&set_attr(&tag, "width", None), "customWidth", None);
                // Fără element, coloana are lățimea foii; cu element fără lățime ar rămâne ascunsă.
                if attr_spans(&tag).iter().all(|a| matches!(a.name, "min" | "max" | "bestFit")) {
                    return None;
                }
                tag = set_attr(&tag, "width", Some("8.43"));
            }
            Some((a, b, tag))
        });
        let done: Vec<_> = done.collect();
        list.splice(range.start..range.start, done);
    }
}

/// Cât trebuie să fie de lung ceva care pornește la `from` ca, fără ce e ascuns, să aibă `length`.
pub fn stretch(from: u32, length: u32, hidden: &[(u32, u32)], size: impl Fn(u32) -> u32) -> u32 {
    let (mut at, mut left, mut total) = (from, length, length);
    while left > 0 && at - from < 10_000 {
        let step = size(at);
        if contains(hidden, at) {
            total = total.saturating_add(step);
        } else {
            left = left.saturating_sub(step);
        }
        at += 1;
    }
    total
}

/// Pune rândurile și coloanele ascunse într-o foaie abia scrisă de noi, fără nimic ascuns în ea.
pub fn hide_in_new_sheet(xml: &[u8], hidden: &Hidden) -> Result<Vec<u8>, String> {
    let doc = Doc::parse(xml)?;
    let root = &doc.root;
    let data = root.child("sheetData").ok_or("foaie fără sheetData")?;
    let mut edits = Vec::new();
    let new_cols = wanted(&hidden.hidden_cols, &None, LAST_COL);
    let cols = root.child("cols");
    let format = root.child("sheetFormatPr");
    let new_rows = wanted(&hidden.hidden_rows, &None, LAST_ROW);
    let number = |n: &Node, a: &str| doc.attr(n, a).and_then(|v| v.parse::<u32>().ok());
    if !new_rows.is_empty() {
        let rows: Vec<(u32, &Node)> =
            data.children.iter().filter_map(|r| Some((number(r, "r")?.checked_sub(1)?, r))).collect();
        let plan = plan_rows(&doc, format, rows.iter().copied(), new_rows)?;
        let mut inserted = String::new();
        let mut at = 0;
        for (&row, &hide) in &plan.rows {
            while at < rows.len() && rows[at].0 < row {
                if !inserted.is_empty() {
                    edits.push(Edit::insert(rows[at].1.start, std::mem::take(&mut inserted)));
                }
                at += 1;
            }
            match rows.get(at).filter(|r| r.0 == row) {
                Some((_, node)) => {
                    let text = std::mem::take(&mut inserted) + &row_tag(doc.start_tag(node), hide);
                    edits.push(Edit::start_tag(node, text));
                    at += 1;
                }
                None => inserted.push_str(&row_tag(&format!("<row r=\"{}\"/>", row + 1), hide)),
            }
        }
        if !inserted.is_empty() {
            match rows.get(at) {
                Some((_, node)) => edits.push(Edit::insert(node.start, inserted)),
                None if data.is_empty_tag() => {
                    edits.push(Edit::replace(data, format!("{}{inserted}</sheetData>", open_tag(doc.start_tag(data)))))
                }
                None => edits.push(Edit::insert(data.inner_end, inserted)),
            }
        }
        if let Some(on) = plan.zero_height {
            edits.extend(zero_height_edit(&doc, "", format, cols.map_or(data.start, |c| c.start), on));
        }
    }
    if !new_cols.is_empty() {
        let mut list: Vec<(u32, u32, String)> = cols
            .into_iter()
            .flat_map(|c| &c.children)
            .filter_map(|c| Some((number(c, "min")?, number(c, "max")?, doc.raw(c).to_string())))
            .collect();
        patch_col_list(&mut list, "col", &[], &new_cols);
        let inner: String = list.into_iter().map(|c| c.2).collect();
        let text = format!("<cols>{inner}</cols>");
        edits.push(match cols {
            Some(node) => Edit::replace(node, text),
            None => Edit::insert(data.start, text),
        });
    }
    doc.apply(edits)
}
