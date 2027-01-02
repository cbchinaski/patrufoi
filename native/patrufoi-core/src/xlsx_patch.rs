//! `xlsx patch`: scrie în pachetul original doar diferența față de model.
//! Când nu e sigur, nu scrie nimic și întoarce `needs-rewrite` cu motivele.

use crate::fs_retry::{rename_with_retry, temp_sibling};
use crate::xlsx_patch_charts as charts;
use crate::xlsx_hidden;
use crate::xlsx_ops::{
    BrokenFormulas,
    self, CellKind, SheetCellData, SheetCellStyle, SheetDataValidation, SheetDataValidationSource,
    SheetMergeRange, SheetTabData, SheetWorkbook,
};
use crate::xlsx_patch_formula::{self as formula, column_letters, Names};
use crate::xlsx_patch_styles::{self as styles, Stylesheet};
use crate::xlsx_patch_xml::{attr_spans, escape_text, open_tag, set_attr, unescape, Doc, Edit, Node};
use crate::xlsx_restruct as restruct;
use crate::xlsx_restruct_xml::{refit_drawing, Geometry};
use serde::Serialize;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::fs;
use std::mem::ManuallyDrop;
use std::io::{Cursor, Read as _, Write as _};
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::{Path, PathBuf};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const MAX_TEXT_CHARS: usize = 32_767;

#[derive(Debug, Serialize)]
#[serde(tag = "status", rename_all = "kebab-case")]
pub enum PatchOutcome {
    Patched {
        output_path: String,
        sheet_count: usize,
        cell_count: usize,
        #[serde(flatten)]
        broken: BrokenFormulas,
    },
    NeedsRewrite { reasons: Vec<String> },
}

fn needs(reason: &str) -> PatchOutcome {
    PatchOutcome::NeedsRewrite { reasons: vec![reason.to_string()] }
}

type Key = (u32, u16);

#[derive(Debug, Clone, PartialEq)]
enum Content {
    Clear,
    Text(String),
    Bool(bool),
    Number(f64),
    /// `text` fără `=`, forma din model; `cached` = valoarea calculată, când e bună.
    Formula { text: String, cached: Option<(&'static str, String)> },
}

#[derive(Default)]
struct CellChange {
    content: Option<Content>,
    /// Formula e aceeași, se schimbă doar valoarea memorată.
    value: Option<Option<(&'static str, String)>>,
    /// Stilul de la deschidere și cel cerut, normalizate.
    style: Option<(SheetCellStyle, SheetCellStyle)>,
}

#[derive(Default)]
struct SheetDiff {
    cells: BTreeMap<Key, CellChange>,
    widths: BTreeMap<u16, Option<u32>>,
    heights: BTreeMap<u32, Option<u32>>,
    merges: bool,
    validations: bool,
    hidden_rows: bool,
    hidden_cols: bool,
}

impl SheetDiff {
    fn is_empty(&self) -> bool {
        self.cells.is_empty() && self.widths.is_empty() && self.heights.is_empty() && !self.merges
            && !self.validations && !self.hides()
    }

    fn hides(&self) -> bool {
        self.hidden_rows || self.hidden_cols
    }

    fn changes_values(&self) -> bool {
        self.cells.values().any(|c| c.content.is_some() || c.value.is_some())
    }
}

// ---------------------------------------------------------------- diferența

pub(crate) fn parse_key(key: &str) -> Result<Key, String> {
    let (r, c) = key.split_once(',').ok_or("cheie de celulă invalidă")?;
    let r: u32 = r.trim().parse().map_err(|_| "cheie de celulă invalidă")?;
    let c: u16 = c.trim().parse().map_err(|_| "cheie de celulă invalidă")?;
    if r >= 1_048_576 || c >= 16_384 {
        return Err("celulă în afara foii".into());
    }
    Ok((r, c))
}

fn cached_value(cell: &SheetCellData) -> Option<(&'static str, String)> {
    if !xlsx_ops::has_good_value(cell) {
        return None;
    }
    let value = cell.value.as_ref()?;
    let text = xlsx_ops::cached_result(value)?;
    Some(match value {
        serde_json::Value::Bool(b) => ("b", if *b { "1" } else { "0" }.to_string()),
        serde_json::Value::String(_) => ("str", text),
        _ => ("", text),
    })
}

fn content_of(cell: Option<&SheetCellData>) -> Content {
    let Some(cell) = cell.filter(|c| !c.raw.is_empty()) else { return Content::Clear };
    match xlsx_ops::cell_kind(cell) {
        CellKind::Text => Content::Text(cell.raw.clone()),
        CellKind::Bool(b) => Content::Bool(b),
        CellKind::Number(n) => Content::Number(n),
        CellKind::Formula => {
            let text = cell.save_raw.as_deref().unwrap_or(&cell.raw);
            Content::Formula { text: text.strip_prefix('=').unwrap_or(text).to_string(), cached: cached_value(cell) }
        }
    }
}

fn read_content(cell: Option<&SheetCellData>) -> (&str, bool) {
    cell.filter(|c| !c.raw.is_empty()).map_or(("", false), |c| (c.raw.as_str(), c.is_text))
}

fn same_content(base: Option<&SheetCellData>, model: Option<&SheetCellData>) -> bool {
    let (base_raw, base_text) = read_content(base);
    let (raw, is_text) = read_content(model);
    is_text == base_text
        && (raw == base_raw || model.and_then(|m| m.save_raw.as_ref()).is_some_and(|s| *s == base_raw))
}

fn positive(map: &Option<HashMap<u16, u32>>) -> BTreeMap<u16, u32> {
    map.iter().flatten().filter(|(_, &px)| px > 0).map(|(&k, &v)| (k, v)).collect()
}

fn heights(map: &Option<HashMap<u32, u32>>) -> BTreeMap<u32, u32> {
    map.iter()
        .flatten()
        .filter(|(_, &px)| px > 0)
        .map(|(&k, &v)| (k, v.min(xlsx_ops::MAX_ROW_HEIGHT_PX)))
        .collect()
}

fn changed_keys<K: Ord + Copy>(base: &BTreeMap<K, u32>, model: &BTreeMap<K, u32>) -> BTreeMap<K, Option<u32>> {
    base.keys()
        .chain(model.keys())
        .filter(|k| base.get(k) != model.get(k))
        .map(|&k| (k, model.get(&k).copied()))
        .collect()
}

pub(crate) type Rect = (u32, u16, u32, u16);

fn merge_list(merges: &Option<Vec<SheetMergeRange>>) -> Vec<Rect> {
    merges
        .iter()
        .flatten()
        .filter(|m| m.end_row > m.start_row || m.end_col > m.start_col)
        .map(|m| (m.start_row, m.start_col, m.end_row, m.end_col))
        .collect()
}

fn diff_sheet(base: &SheetTabData, model: &SheetTabData) -> Result<SheetDiff, String> {
    let mut diff = SheetDiff::default();
    let pairs = base
        .cells
        .iter()
        .map(|(key, b)| (key, Some(b), model.cells.get(key)))
        .chain(model.cells.iter().filter(|(key, _)| !base.cells.contains_key(*key)).map(|(key, m)| (key, None, Some(m))));
    for (key, b, m) in pairs {
        let mut change = CellChange::default();
        if !same_content(b, m) {
            change.content = Some(content_of(m));
        } else if let Some(m) = m.filter(|m| m.value_changed && !m.is_text && m.raw.starts_with('=')) {
            change.value = Some(cached_value(m));
        }
        let (old, new) = (b.and_then(|c| c.style.as_ref()), m.and_then(|c| c.style.as_ref()));
        if old != new {
            let (from, to) = (styles::normalize(old), styles::normalize(new));
            if from != to {
                change.style = Some((from, to));
            }
        }
        if change.content.is_some() || change.value.is_some() || change.style.is_some() {
            diff.cells.insert(parse_key(key)?, change);
        }
    }
    diff.widths = changed_keys(&positive(&base.col_widths), &positive(&model.col_widths));
    diff.heights = changed_keys(&heights(&base.row_heights), &heights(&model.row_heights));
    if diff.widths.keys().any(|&c| c >= 16_384) || diff.heights.keys().any(|&r| r >= 1_048_576) {
        return Err("rând sau coloană în afara foii".into());
    }
    let set = |s: &SheetTabData| merge_list(&s.merges).into_iter().collect::<BTreeSet<_>>();
    diff.merges = set(base) != set(model);
    diff.validations = base.validations.as_deref().unwrap_or(&[]) != model.validations.as_deref().unwrap_or(&[]);
    let (was, now) = (&base.hidden, &model.hidden);
    diff.hidden_rows = xlsx_hidden::differs(&now.hidden_rows, &was.hidden_rows, xlsx_hidden::LAST_ROW);
    diff.hidden_cols = xlsx_hidden::differs(&now.hidden_cols, &was.hidden_cols, xlsx_hidden::LAST_COL);
    Ok(diff)
}

/// Motivele care se văd din model, fără să deschidem XML-ul.
fn model_reasons(base: &SheetWorkbook, model: &SheetWorkbook) -> Vec<String> {
    let mut reasons = Vec::new();
    let mut add = |yes: bool, reason: &str| {
        if yes && !reasons.iter().any(|r| r == reason) {
            reasons.push(reason.to_string());
        }
    };
    add(model.sheets.iter().any(|s| s.structure_edited), "structure");
    let base_ids: Vec<&str> = base.sheets.iter().map(|s| s.id.as_str()).collect();
    let ids: Vec<&str> = model.sheets.iter().map(|s| s.id.as_str()).collect();
    let unique: HashSet<&str> = ids.iter().copied().collect();
    add(unique.len() != ids.len() || ids.iter().any(|id| !base_ids.contains(id)), "sheet-added");
    add(base_ids.iter().any(|id| !ids.contains(id)), "sheet-removed");
    let kept: Vec<&str> = ids.iter().copied().filter(|id| base_ids.contains(id)).collect();
    let expected: Vec<&str> = base_ids.iter().copied().filter(|id| ids.contains(id)).collect();
    add(kept != expected, "sheet-order");
    for sheet in &model.sheets {
        if let Some(old) = base.sheets.iter().find(|s| s.id == sheet.id) {
            add(old.name != sheet.name, "sheet-renamed");
        }
    }
    reasons
}

// ---------------------------------------------------------------- pachetul

pub(crate) struct Package {
    pub(crate) archive: ZipArchive<Cursor<Vec<u8>>>,
    pub(crate) names: Vec<String>,
}

impl Package {
    pub(crate) fn open(bytes: Vec<u8>) -> Result<Package, String> {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("arhivă invalidă: {e}"))?;
        let mut names = Vec::with_capacity(archive.len());
        for i in 0..archive.len() {
            let entry = archive.by_index_raw(i).map_err(|e| format!("intrare invalidă: {e}"))?;
            names.push(entry.name().map_err(|e| format!("nume de intrare invalid: {e}"))?.into_owned());
        }
        if names.iter().collect::<HashSet<_>>().len() != names.len() {
            return Err("intrări duble în arhivă".into());
        }
        Ok(Package { archive, names })
    }

    pub(crate) fn has(&self, name: &str) -> bool {
        self.names.iter().any(|n| n == name)
    }

    pub(crate) fn read(&mut self, name: &str) -> Result<Vec<u8>, String> {
        let mut entry = self.archive.by_name(name).map_err(|e| format!("lipsește {name}: {e}"))?;
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("{name}: {e}"))?;
        Ok(data)
    }

    fn doc(&mut self, name: &str) -> Result<Doc, String> {
        Doc::parse(&self.read(name)?).map_err(|e| format!("{name}: {e}"))
    }

    /// (id, tip, cale în pachet) pentru relațiile unei părți.
    fn rels(&mut self, part: &str) -> Result<Vec<(String, String, String)>, String> {
        let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
        let path = format!("{dir}/_rels/{file}.rels");
        if !self.has(&path) {
            return Ok(Vec::new());
        }
        let xml = String::from_utf8(self.read(&path)?).map_err(|_| "relații care nu sunt UTF-8")?;
        Ok(xlsx_ops::parse_rels_xml(&xml)
            .into_iter()
            .map(|(id, kind, target)| (id, kind, xlsx_ops::resolve_zip_rel_path(dir, &target)))
            .collect())
    }
}

pub fn main_prefix(doc: &Doc, root: &str) -> Result<String, String> {
    let (prefix, local) = match doc.root.name.split_once(':') {
        Some((p, l)) => (format!("{p}:"), l),
        None => (String::new(), doc.root.name.as_str()),
    };
    let declaration = match prefix.strip_suffix(':') {
        Some(p) => format!("xmlns:{p}"),
        None => "xmlns".to_string(),
    };
    if local != root || doc.attr(&doc.root, &declaration).as_deref() != Some(MAIN_NS) {
        return Err(format!("rădăcină neașteptată în locul {root}"));
    }
    Ok(prefix)
}

pub(crate) fn cell_name((r, c): Key) -> String {
    format!("{}{}", column_letters(u32::from(c)), r + 1)
}

fn parse_cell_name(name: &str) -> Option<Key> {
    let name = name.replace('$', "");
    let split = name.find(|c: char| !c.is_ascii_alphabetic())?;
    let (letters, digits) = name.split_at(split);
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    let col = letters.bytes().fold(0u32, |n, b| n * 26 + u32::from(b.to_ascii_uppercase() - b'A') + 1);
    let row: u32 = digits.parse().ok()?;
    (row >= 1 && col <= 16_384).then(|| (row - 1, (col - 1) as u16))
}

pub(crate) fn parse_rect(text: &str) -> Result<Rect, String> {
    let (a, b) = text.split_once(':').unwrap_or((text, text));
    let a = parse_cell_name(a).ok_or("interval neînțeles")?;
    let b = parse_cell_name(b).ok_or("interval neînțeles")?;
    Ok((a.0.min(b.0), a.1.min(b.1), a.0.max(b.0), a.1.max(b.1)))
}

fn inside((r, c): Key, (r1, c1, r2, c2): Rect) -> bool {
    r >= r1 && r <= r2 && c >= c1 && c <= c2
}

fn overlaps(a: Rect, b: Rect) -> bool {
    a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3
}

struct Table {
    sheet: usize,
    path: String,
    doc: Doc,
    rect: Rect,
    header_rows: u32,
    totals_rows: u32,
    columns: Vec<String>,
}

struct Workbook {
    sheet_paths: Vec<String>,
    names: Names,
    tables: Vec<Table>,
    pivots: Vec<(usize, Rect)>,
    styles_part: Option<String>,
    strings_part: Option<String>,
    calc_chain: Option<String>,
    theme: String,
}

fn load_workbook(pkg: &mut Package, original: &str, base: &SheetWorkbook) -> Result<Workbook, String> {
    let doc = pkg.doc("xl/workbook.xml")?;
    let p = main_prefix(&doc, "workbook")?;
    let sheets = doc.root.child(&format!("{p}sheets")).ok_or("registru fără foi")?;
    let names: Vec<String> = sheets.children.iter().filter_map(|s| doc.attr(s, "name")).collect();
    if names.len() != base.sheets.len() || names.iter().zip(&base.sheets).any(|(n, s)| *n != s.name) {
        return Err("foile din registru nu se potrivesc cu cele citite".into());
    }
    let file = fs::File::open(original).map_err(|e| e.to_string())?;
    let mut file_archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    let sheet_paths: Vec<String> = xlsx_ops::sheet_part_paths(&mut file_archive)
        .into_iter()
        .collect::<Option<_>>()
        .ok_or("foaie fără fișier")?;
    if sheet_paths.len() != names.len() || sheet_paths.iter().collect::<HashSet<_>>().len() != names.len() {
        return Err("foile nu au fișiere distincte".into());
    }
    let external_links = doc
        .root
        .child(&format!("{p}externalReferences"))
        .map_or(0, |n| n.children.len());

    let mut styles_part = None;
    let mut strings_part = None;
    let mut calc_chain = None;
    let mut theme = String::new();
    for (_, kind, path) in pkg.rels("xl/workbook.xml")? {
        if kind.ends_with("/styles") {
            styles_part = Some(path);
        } else if kind.ends_with("/sharedStrings") {
            strings_part = Some(path);
        } else if kind.ends_with("/calcChain") {
            calc_chain = Some(path);
        }
    }
    // Citirea ia stilurile și tema din aceste căi fixe.
    if styles_part.as_deref().is_some_and(|p| p != "xl/styles.xml") {
        return Err("stiluri într-un loc neașteptat".into());
    }
    if pkg.has("xl/theme/theme1.xml") {
        theme = String::from_utf8(pkg.read("xl/theme/theme1.xml")?).unwrap_or_default();
    }

    let mut tables = Vec::new();
    let mut pivots = Vec::new();
    let mut table_names = HashMap::new();
    for (sheet, path) in sheet_paths.iter().enumerate() {
        for (_, kind, target) in pkg.rels(path)? {
            if kind.ends_with("/table") {
                let doc = pkg.doc(&target)?;
                let p = main_prefix(&doc, "table")?;
                let rect = parse_rect(&doc.attr(&doc.root, "ref").ok_or("tabel fără interval")?)?;
                let number = |name: &str, default: u32| {
                    doc.attr(&doc.root, name).and_then(|v| v.parse().ok()).unwrap_or(default)
                };
                let columns: Vec<String> = doc
                    .root
                    .child(&format!("{p}tableColumns"))
                    .ok_or("tabel fără coloane")?
                    .children
                    .iter()
                    .filter_map(|c| doc.attr(c, "name"))
                    .collect();
                let name = doc
                    .attr(&doc.root, "displayName")
                    .or_else(|| doc.attr(&doc.root, "name"))
                    .ok_or("tabel fără nume")?;
                table_names.insert(name.to_lowercase(), columns.iter().map(|c| c.to_lowercase()).collect());
                let (header_rows, totals_rows) = (number("headerRowCount", 1), number("totalsRowCount", 0));
                tables.push(Table { sheet, path: target, rect, header_rows, totals_rows, columns, doc });
            } else if kind.ends_with("/pivotTable") {
                let doc = pkg.doc(&target)?;
                let location = doc
                    .root
                    .children
                    .iter()
                    .find(|c| c.name.ends_with("location"))
                    .and_then(|c| doc.attr(c, "ref"))
                    .ok_or("tabel pivot fără loc")?;
                pivots.push((sheet, parse_rect(&location)?));
            }
        }
    }
    let names = Names { sheets: names.iter().map(|n| n.to_lowercase()).collect(), tables: table_names, external_links };
    Ok(Workbook { sheet_paths, names, tables, pivots, styles_part, strings_part, calc_chain, theme })
}

// ---------------------------------------------------------------- texte

/// Textele noi: la coada `sharedStrings`, sau direct în celulă când partea lipsește.
struct Strings {
    doc: Option<Doc>,
    prefix: String,
    count: usize,
    added: Vec<String>,
    index: HashMap<String, usize>,
    uses: usize,
}

/// `<t>` cu spațiile păstrate; refuză ce XML sau Excel ar citi altfel.
fn text_element(prefix: &str, text: &str) -> Result<String, String> {
    if text.chars().count() > MAX_TEXT_CHARS {
        return Err("text prea lung pentru o celulă".into());
    }
    if text.chars().any(|c| (c < ' ' && !matches!(c, '\t' | '\n' | '\r')) || matches!(c, '\u{fffe}' | '\u{ffff}')) {
        return Err("text cu caractere de control".into());
    }
    let looks_encoded = text.as_bytes().windows(7).any(|w| {
        w[0] == b'_' && w[1] == b'x' && w[6] == b'_' && w[2..6].iter().all(u8::is_ascii_hexdigit)
    });
    if looks_encoded {
        return Err("text care seamănă cu un cod _xHHHH_".into());
    }
    let space = if text.trim() != text || text.contains(['\n', '\r', '\t']) || text.contains("  ") {
        " xml:space=\"preserve\""
    } else {
        ""
    };
    Ok(format!("<{prefix}t{space}>{}</{prefix}t>", escape_text(text)))
}

impl Strings {
    fn load(pkg: &mut Package, part: Option<&str>) -> Result<Strings, String> {
        let (doc, prefix, count) = match part {
            Some(part) => {
                let doc = pkg.doc(part)?;
                let prefix = main_prefix(&doc, "sst")?;
                let name = format!("{prefix}si");
                let count = doc.root.all(&name).count();
                (Some(doc), prefix, count)
            }
            None => (None, String::new(), 0),
        };
        Ok(Strings { doc, prefix, count, added: Vec::new(), index: HashMap::new(), uses: 0 })
    }

    fn is_empty_item(&self, index: usize) -> bool {
        let Some(doc) = &self.doc else { return false };
        let name = format!("{}si", self.prefix);
        let item = doc.root.children.iter().filter(|c| c.name == name).nth(index);
        item.is_some_and(|si| si.children.iter().all(|t| doc.inner(t).is_empty()))
    }

    /// Atributul `t` și conținutul celulei.
    fn cell(&mut self, sheet_prefix: &str, text: &str) -> Result<(&'static str, String), String> {
        if self.doc.is_none() {
            let inner = text_element(sheet_prefix, text)?;
            return Ok(("inlineStr", format!("<{sheet_prefix}is>{inner}</{sheet_prefix}is>")));
        }
        let index = match self.index.get(text) {
            Some(&i) => i,
            None => {
                let p = &self.prefix;
                let item = format!("<{p}si>{}</{p}si>", text_element(p, text)?);
                let i = self.count + self.added.len();
                self.added.push(item);
                self.index.insert(text.to_string(), i);
                i
            }
        };
        self.uses += 1;
        Ok(("s", format!("<{sheet_prefix}v>{index}</{sheet_prefix}v>")))
    }

    fn finish(&self) -> Result<Option<Vec<u8>>, String> {
        let Some(doc) = &self.doc else { return Ok(None) };
        if self.uses == 0 {
            return Ok(None);
        }
        let mut tag = doc.start_tag(&doc.root).to_string();
        if let Some(count) = doc.attr(&doc.root, "count").and_then(|v| v.parse::<usize>().ok()) {
            tag = set_attr(&tag, "count", Some(&(count + self.uses).to_string()));
        }
        if doc.attr(&doc.root, "uniqueCount").is_some() {
            tag = set_attr(&tag, "uniqueCount", Some(&(self.count + self.added.len()).to_string()));
        }
        let added = self.added.concat();
        let edits = if doc.root.is_empty_tag() {
            vec![Edit::replace(&doc.root, format!("{}{added}</{}>", open_tag(&tag), doc.root.name))]
        } else {
            vec![Edit::start_tag(&doc.root, tag), Edit::insert(doc.root.inner_end, added)]
        };
        doc.apply(edits).map(Some)
    }
}

// ---------------------------------------------------------------- foaia

struct SheetCell<'a> {
    col: u16,
    node: &'a Node,
}

struct SheetRow<'a> {
    row: u32,
    node: &'a Node,
    cells: Vec<SheetCell<'a>>,
}

struct FormulaNode<'a> {
    node: &'a Node,
    kind: String,
    area: Option<Rect>,
    group: Option<String>,
}

struct SheetIndex<'a> {
    rows: Vec<SheetRow<'a>>,
    formulas: BTreeMap<Key, FormulaNode<'a>>,
}

fn index_sheet<'a>(doc: &'a Doc, prefix: &str, data: &'a Node) -> Result<SheetIndex<'a>, String> {
    let (row_name, c_name, f_name) = (format!("{prefix}row"), format!("{prefix}c"), format!("{prefix}f"));
    let ext = format!("{prefix}extLst");
    let mut rows: Vec<SheetRow> = Vec::with_capacity(data.children.len());
    let mut formulas = BTreeMap::new();
    for row in &data.children {
        if row.name != row_name || doc.start_tag(row).contains("xmlns") {
            return Err("element neașteptat în sheetData".into());
        }
        let number: u32 = doc.attr(row, "r").and_then(|v| v.parse().ok()).ok_or("rând fără număr")?;
        if number == 0 || number > 1_048_576 || rows.last().is_some_and(|r| r.row >= number - 1) {
            return Err("rânduri în dezordine".into());
        }
        let number = number - 1;
        let mut cells: Vec<SheetCell> = Vec::with_capacity(row.children.len());
        for cell in &row.children {
            if cell.name == ext {
                continue;
            }
            if cell.name != c_name || doc.start_tag(cell).contains("xmlns") {
                return Err("element neașteptat într-un rând".into());
            }
            let (r, col) = doc.attr(cell, "r").and_then(|v| parse_cell_name(&v)).ok_or("celulă fără adresă")?;
            if r != number || cells.last().is_some_and(|c| c.col >= col) {
                return Err("celule în dezordine".into());
            }
            if let Some(f) = cell.child(&f_name) {
                let area = match doc.attr(f, "ref") {
                    Some(text) => Some(parse_rect(&text)?),
                    None => None,
                };
                let kind = doc.attr(f, "t").unwrap_or_default();
                formulas.insert((number, col), FormulaNode { node: f, kind, area, group: doc.attr(f, "si") });
            }
            cells.push(SheetCell { col, node: cell });
        }
        rows.push(SheetRow { row: number, node: row, cells });
    }
    Ok(SheetIndex { rows, formulas })
}

/// Ce se scrie într-o celulă.
struct NewCell {
    /// `s` nou; `None` lasă atributul cum e.
    style: Option<usize>,
    /// (`t`, conținutul) pentru o celulă al cărei conținut se înlocuiește.
    body: Option<(&'static str, String)>,
    /// Doar formula se înlocuiește (desfacerea unui grup partajat).
    formula: Option<String>,
    /// Doar valoarea memorată se înlocuiește.
    value: Option<Option<(&'static str, String)>>,
}

fn value_element(prefix: &str, value: &Option<(&'static str, String)>) -> (&'static str, String) {
    match value {
        Some((t, v)) => (t, format!("<{prefix}v>{}</{prefix}v>", escape_text(v))),
        None => ("", String::new()),
    }
}

fn build_cell(doc: &Doc, prefix: &str, key: Key, old: Option<&Node>, new: &NewCell) -> Result<String, String> {
    let name = format!("{prefix}c");
    let mut tag = match old {
        Some(node) => doc.start_tag(node).to_string(),
        None => format!("<{name} r=\"{}\"/>", cell_name(key)),
    };
    if let Some(s) = new.style {
        let value = (s != 0).then(|| s.to_string());
        tag = set_attr(&tag, "s", value.as_deref());
    }
    let mut children = String::new();
    let part = |wanted: &str| old.and_then(|n| n.child(&format!("{prefix}{wanted}"))).map(|c| doc.raw(c).to_string());
    if let Some(node) = old {
        let known = ["f", "v", "is", "extLst"].map(|n| format!("{prefix}{n}"));
        if !doc.only_elements(node) || node.children.iter().any(|c| !known.contains(&c.name)) {
            return Err("celulă cu conținut necunoscut".into());
        }
    }
    if let Some((t, body)) = &new.body {
        tag = set_attr(&tag, "t", (!t.is_empty()).then_some(*t));
        tag = set_attr(&tag, "ph", None);
        children.push_str(body);
    } else {
        match &new.formula {
            Some(f) => children.push_str(f),
            None => children.push_str(&part("f").unwrap_or_default()),
        }
        match &new.value {
            Some(value) => {
                let (t, v) = value_element(prefix, value);
                tag = set_attr(&tag, "t", (!t.is_empty()).then_some(t));
                children.push_str(&v);
            }
            None => {
                children.push_str(&part("v").unwrap_or_default());
                children.push_str(&part("is").unwrap_or_default());
            }
        }
    }
    children.push_str(&part("extLst").unwrap_or_default());
    Ok(if children.is_empty() {
        if tag.ends_with("/>") {
            tag
        } else {
            format!("{}/>", tag.trim_end_matches('>'))
        }
    } else {
        format!("{}{children}</{name}>", open_tag(&tag))
    })
}

/// Stilul fiecărei coloane din `<cols>`, pentru celulele noi.
fn column_styles(doc: &Doc, cols: Option<&Node>) -> Vec<(u32, u32, usize)> {
    cols.iter()
        .flat_map(|c| &c.children)
        .filter_map(|col| {
            let n = |name: &str| doc.attr(col, name).and_then(|v| v.parse::<u32>().ok());
            Some((n("min")?, n("max")?, n("style")? as usize))
        })
        .collect()
}

fn width_text(px: u32) -> String {
    // Ca scriitorul; sub 7 px, citirea folosește scara de 12 px pe caracter.
    let width = if px >= 7 {
        f64::from(px * 256 / 7) / 256.0
    } else {
        (f64::from(px) * 256.0 / 12.0).ceil() / 256.0
    };
    width.to_string()
}

const AFTER_MERGES: [&str; 20] = [
    "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
    "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
    "drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls",
];

const AFTER_VALIDATIONS: [&str; 17] = [
    "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
    "picture", "oleObjects", "controls",
];

fn patch_cols(
    doc: &Doc,
    prefix: &str,
    cols: Option<&Node>,
    data: &Node,
    changes: &BTreeMap<u16, Option<u32>>,
    hidden: Option<(&[(u32, u32)], &[(u32, u32)])>,
) -> Result<Option<Edit>, String> {
    if changes.is_empty() && hidden.is_none() {
        return Ok(None);
    }
    let name = format!("{prefix}col");
    let mut list: Vec<(u32, u32, String)> = Vec::new();
    if let Some(cols) = cols {
        if !doc.only_elements(cols) || cols.children.iter().any(|c| c.name != name || !c.is_empty_tag()) {
            return Err("<cols> neașteptat".into());
        }
        for col in &cols.children {
            let n = |a: &str| doc.attr(col, a).and_then(|v| v.parse::<u32>().ok());
            let (min, max) = (n("min").ok_or("col fără min")?, n("max").ok_or("col fără max")?);
            if min == 0 || max < min || list.last().is_some_and(|l| l.1 >= min) {
                return Err("intervale de coloane în dezordine".into());
            }
            list.push((min, max, doc.raw(col).to_string()));
        }
    }
    if let Some((old, new)) = hidden {
        xlsx_hidden::patch_col_list(&mut list, &name, old, new);
    }
    for (&col, &px) in changes {
        let at = u32::from(col) + 1;
        let index = xlsx_hidden::carve(&mut list, &name, at, at).start;
        let tag = list[index].2.clone();
        match px {
            Some(px) => {
                let tag = set_attr(&tag, "width", Some(&width_text(px)));
                let tag = set_attr(&tag, "customWidth", Some("1"));
                list[index].2 = set_attr(&tag, "bestFit", None);
            }
            None => {
                let known = |a: &str| matches!(a, "min" | "max" | "width" | "customWidth" | "bestFit");
                let plain = attr_spans(&tag).iter().all(|a| known(a.name));
                // O coloană ascunsă nu are nevoie de lățime.
                if attr_spans(&tag).iter().all(|a| known(a.name) || a.name == "hidden") && !plain {
                    let tag = set_attr(&set_attr(&tag, "width", None), "customWidth", None);
                    list[index].2 = set_attr(&tag, "bestFit", None);
                    continue;
                }
                if !plain {
                    return Err("lățime scoasă de pe o coloană cu alte proprietăți".into());
                }
                list.remove(index);
            }
        }
    }
    let inner: String = list.into_iter().map(|(_, _, tag)| tag).collect();
    let xml = if inner.is_empty() { String::new() } else { format!("<{prefix}cols>{inner}</{prefix}cols>") };
    Ok(Some(match cols {
        Some(node) => Edit::replace(node, xml),
        None => Edit::insert(data.start, xml),
    }))
}

fn patch_merges(
    doc: &Doc,
    prefix: &str,
    base: &SheetTabData,
    model: &SheetTabData,
    blocked: &[Rect],
) -> Result<Edit, String> {
    let name = format!("{prefix}mergeCells");
    let child = format!("{prefix}mergeCell");
    let node = doc.root.child(&name);
    let wanted = merge_list(&model.merges);
    let wanted_set: BTreeSet<Rect> = wanted.iter().copied().collect();
    let old: BTreeSet<Rect> = merge_list(&base.merges).into_iter().collect();
    let added: Vec<Rect> = wanted_set.difference(&old).copied().collect();
    for &rect in &added {
        if wanted_set.iter().any(|&o| o != rect && overlaps(o, rect)) || blocked.iter().any(|&o| overlaps(o, rect)) {
            return Err("unire suprapusă".into());
        }
    }
    let mut items = String::new();
    let mut count = 0usize;
    let mut kept = BTreeSet::new();
    if let Some(node) = node {
        if !doc.only_elements(node) || node.children.iter().any(|c| c.name != child) {
            return Err("<mergeCells> neașteptat".into());
        }
        for merge in &node.children {
            let rect = parse_rect(&doc.attr(merge, "ref").ok_or("unire fără interval")?)?;
            if wanted_set.contains(&rect) && kept.insert(rect) {
                items.push_str(doc.raw(merge));
                count += 1;
            }
        }
    }
    for rect in wanted {
        if kept.insert(rect) {
            let (a, b) = (cell_name((rect.0, rect.1)), cell_name((rect.2, rect.3)));
            items.push_str(&format!("<{child} ref=\"{a}:{b}\"/>"));
            count += 1;
        }
    }
    let xml = if count == 0 { String::new() } else { format!("<{name} count=\"{count}\">{items}</{name}>") };
    Ok(match node {
        Some(node) => Edit::replace(node, xml),
        None => {
            let at = doc
                .root
                .children
                .iter()
                .find(|c| {
                    let local = c.name.strip_prefix(prefix).unwrap_or(&c.name);
                    AFTER_MERGES.contains(&local) || matches!(local, "webPublishItems" | "tableParts" | "extLst")
                })
                .map_or(doc.root.inner_end, |c| c.start);
            Edit::insert(at, xml)
        }
    })
}

fn sqref_text(ranges: &[SheetMergeRange]) -> String {
    let one = |r: &SheetMergeRange| {
        let a = cell_name((r.start_row, r.start_col));
        if r.start_row == r.end_row && r.start_col == r.end_col {
            a
        } else {
            format!("{a}:{}", cell_name((r.end_row, r.end_col)))
        }
    };
    ranges.iter().map(one).collect::<Vec<_>>().join(" ")
}

fn format_validation_xml(prefix: &str, v: &SheetDataValidation) -> Option<String> {
    if v.ranges.is_empty() {
        return None;
    }
    let formula1 = match &v.source {
        SheetDataValidationSource::List { items } => {
            if items.is_empty() {
                return None;
            }
            let joined = items.join(",");
            if joined.chars().count() > 255 {
                return None;
            }
            format!("\"{}\"", joined.replace('"', "\"\""))
        }
        SheetDataValidationSource::Range { range_ref } => {
            let trimmed = range_ref.trim().trim_start_matches('=').trim();
            if trimmed.is_empty() {
                return None;
            }
            trimmed.to_string()
        }
    };
    let sqref = sqref_text(&v.ranges);
    let allow_blank = if v.allow_blank == Some(false) { "0" } else { "1" };
    let error_style = if v.strict == Some(false) { " errorStyle=\"information\"" } else { "" };
    let child = format!("{prefix}dataValidation");
    let f1 = format!("{prefix}formula1");
    Some(format!(
        "<{child} type=\"list\" allowBlank=\"{allow_blank}\" showInputMessage=\"1\" showErrorMessage=\"1\"{error_style} sqref=\"{sqref}\"><{f1}>{}</{f1}></{child}>",
        escape_text(&formula1)
    ))
}

fn local_name(node: &Node) -> &str {
    node.name.rsplit(':').next().unwrap_or(&node.name)
}

/// O listă derulantă din fișier, recunoscută la fel ca la citire.
struct OldList<'a> {
    node: &'a Node,
    ranges: Vec<SheetMergeRange>,
    source: SheetDataValidationSource,
    strict: bool,
    allow_blank: bool,
}

fn old_list<'a>(doc: &Doc, node: &'a Node) -> Option<OldList<'a>> {
    let on = |name: &str| matches!(doc.attr(node, name).as_deref(), Some("1") | Some("true"));
    if doc.attr(node, "type").as_deref() != Some("list") || on("showDropDown") {
        return None;
    }
    let child = |name: &str| node.children.iter().find(|c| local_name(c) == name);
    let formula = child("formula1").map(|f| doc.text_of(f.children.first().unwrap_or(f)))?;
    let sqref = doc.attr(node, "sqref").or_else(|| child("sqref").map(|n| doc.text_of(n)))?;
    let ranges = xlsx_ops::parse_sqref_ranges(&sqref);
    if ranges.is_empty() {
        return None;
    }
    let style = doc.attr(node, "errorStyle");
    Some(OldList {
        node,
        ranges,
        source: xlsx_ops::parse_dv_formula1(&formula)?,
        strict: on("showErrorMessage") && !matches!(style.as_deref(), Some("information") | Some("warning")),
        allow_blank: !matches!(doc.attr(node, "allowBlank").as_deref(), Some("0") | Some("false")),
    })
}

fn same_source(a: &SheetDataValidationSource, b: &SheetDataValidationSource) -> bool {
    use SheetDataValidationSource::Range;
    match (a, b) {
        // `'2026'!$A$1` și `2026!$A$1` sunt aceeași zonă.
        (Range { range_ref: a }, Range { range_ref: b }) => {
            a.replace('\'', "").to_lowercase() == b.replace('\'', "").to_lowercase()
        }
        _ => a == b,
    }
}

/// Pentru fiecare listă din model, cea din fișier din care vine: aceeași regulă, pe aceeași zonă sau pe una atinsă.
fn match_lists(old: &[OldList], rules: &[SheetDataValidation]) -> Vec<Option<usize>> {
    let rects = |ranges: &[SheetMergeRange]| -> Vec<Rect> {
        let mut all: Vec<Rect> = ranges.iter().map(|r| (r.start_row, r.start_col, r.end_row, r.end_col)).collect();
        all.sort_unstable();
        all
    };
    let mut taken = vec![false; old.len()];
    let mut found = vec![None; rules.len()];
    for exact in [true, false] {
        for (rule, slot) in rules.iter().zip(&mut found) {
            if slot.is_some() {
                continue;
            }
            let wanted = rects(&rule.ranges);
            let hit = old.iter().enumerate().position(|(i, o)| {
                let had = rects(&o.ranges);
                !taken[i]
                    && same_source(&o.source, &rule.source)
                    && o.strict == (rule.strict != Some(false))
                    && o.allow_blank == (rule.allow_blank != Some(false))
                    && if exact { had == wanted } else { had.iter().any(|a| wanted.iter().any(|b| overlaps(*a, *b))) }
            });
            if let Some(i) = hit {
                taken[i] = true;
                *slot = Some(i);
            }
        }
    }
    found
}

/// Listele neatinse rămân elementele din fișier, cu mesajele și stilul lor; la cele tăiate se schimbă doar zona.
fn patch_validations(doc: &Doc, prefix: &str, model: &SheetTabData) -> Result<Vec<Edit>, String> {
    let name = format!("{prefix}dataValidations");
    let main = doc.root.child(&name);
    // Listele spre altă foaie, scrise de Excel: `<extLst><ext><x14:dataValidations>`.
    let ext_list = doc.root.child(&format!("{prefix}extLst"));
    let extended: Vec<(&Node, &Node)> = ext_list
        .iter()
        .flat_map(|list| &list.children)
        .filter_map(|ext| ext.children.iter().find(|c| local_name(c) == "dataValidations").map(|found| (ext, found)))
        .collect();
    for node in main.into_iter().chain(extended.iter().map(|e| e.1)) {
        if !doc.only_elements(node) || node.children.iter().any(|c| local_name(c) != "dataValidation") {
            return Err("<dataValidations> neașteptat".into());
        }
    }
    let old: Vec<OldList> = main
        .into_iter()
        .chain(extended.iter().map(|e| e.1))
        .flat_map(|n| &n.children)
        .filter_map(|n| old_list(doc, n))
        .collect();
    let rules = model.validations.as_deref().unwrap_or(&[]);
    let matched = match_lists(&old, rules);
    // `None` = regula nu e o listă și rămâne; `Some(None)` = lista a fost scoasă.
    let fate = |node: &Node| -> Option<Option<&SheetDataValidation>> {
        let i = old.iter().position(|o| o.node.start == node.start)?;
        Some(matched.iter().position(|m| *m == Some(i)).map(|at| &rules[at]))
    };
    let moved = |node: &Node, rule: &SheetDataValidation| {
        old.iter().any(|o| o.node.start == node.start && o.ranges != rule.ranges)
    };

    let mut edits = Vec::new();
    let mut items = String::new();
    let mut count = 0usize;
    for dv in main.into_iter().flat_map(|n| &n.children) {
        match fate(dv) {
            Some(None) => continue,
            Some(Some(rule)) if moved(dv, rule) => {
                items.push_str(&set_attr(doc.start_tag(dv), "sqref", Some(&sqref_text(&rule.ranges))));
                items.push_str(&doc.text[dv.inner_start..dv.end]);
            }
            _ => items.push_str(doc.raw(dv)),
        }
        count += 1;
    }
    for (rule, _) in rules.iter().zip(&matched).filter(|(_, m)| m.is_none()) {
        if let Some(xml) = format_validation_xml(prefix, rule) {
            items.push_str(&xml);
            count += 1;
        }
    }
    let count_text = count.to_string();
    match main {
        Some(node) if count == 0 => edits.push(Edit::replace(node, String::new())),
        Some(node) => {
            let tag = open_tag(&set_attr(doc.start_tag(node), "count", Some(&count_text)));
            edits.push(Edit::replace(node, format!("{tag}{items}</{name}>")));
        }
        None if count == 0 => {}
        None => {
            let at = doc
                .root
                .children
                .iter()
                .find(|c| {
                    let local = c.name.strip_prefix(prefix).unwrap_or(&c.name);
                    AFTER_VALIDATIONS.contains(&local) || matches!(local, "webPublishItems" | "tableParts" | "extLst")
                })
                .map_or(doc.root.inner_end, |c| c.start);
            edits.push(Edit::insert(at, format!("<{name} count=\"{count}\">{items}</{name}>")));
        }
    }

    for (ext, node) in extended {
        let gone: Vec<&Node> = node.children.iter().filter(|dv| matches!(fate(dv), Some(None))).collect();
        if !gone.is_empty() && gone.len() == node.children.len() {
            // Un `<ext>` sau un `<extLst>` rămas gol nu e permis.
            let whole = match ext_list {
                Some(list) if ext.children.len() == 1 && list.children.len() == 1 => list,
                _ if ext.children.len() == 1 => ext,
                _ => node,
            };
            edits.push(Edit::replace(whole, String::new()));
            continue;
        }
        if !gone.is_empty() {
            let left = (node.children.len() - gone.len()).to_string();
            edits.push(Edit::start_tag(node, set_attr(doc.start_tag(node), "count", Some(&left))));
        }
        for dv in &node.children {
            match fate(dv) {
                Some(None) => edits.push(Edit::replace(dv, String::new())),
                Some(Some(rule)) if moved(dv, rule) => {
                    let sqref = dv.children.iter().find(|c| local_name(c) == "sqref").ok_or("listă fără zonă")?;
                    edits.push(Edit { start: sqref.inner_start, end: sqref.inner_end, text: sqref_text(&rule.ranges) });
                }
                _ => {}
            }
        }
    }
    Ok(edits)
}

/// Are formulă sau valoare care nu e doar un text gol.
fn hidden_value(doc: &Doc, p: &str, cell: &Node, strings: &Strings) -> bool {
    if cell.child(&format!("{p}f")).is_some() || cell.child(&format!("{p}is")).is_some() {
        return true;
    }
    let Some(value) = cell.child(&format!("{p}v")) else { return false };
    let text = doc.text_of(value);
    match doc.attr(cell, "t").as_deref() {
        Some("s") => !text.trim().parse().is_ok_and(|i| strings.is_empty_item(i)),
        _ => !text.is_empty(),
    }
}

struct Context<'a> {
    book: &'a Workbook,
    styles: Option<Stylesheet>,
    parsed: Vec<SheetCellStyle>,
    strings: Strings,
}

/// Ce trebuie să citească autoverificarea pentru celulele atinse.
#[derive(Default)]
struct Expected {
    content: HashMap<Key, (String, bool)>,
    style: HashMap<Key, SheetCellStyle>,
}

/// Doar codul de format: categoria pusă de citire depinde și de valoarea celulei.
fn comparable(style: Option<&SheetCellStyle>) -> SheetCellStyle {
    let mut s = style.cloned().unwrap_or_default();
    s.num_fmt = None;
    styles::normalize(Some(&s))
}

fn number_text(n: f64) -> String {
    if n != 0.0 && !(1e-7..1e21).contains(&n.abs()) {
        format!("{n:E}")
    } else {
        n.to_string()
    }
}

#[allow(clippy::too_many_arguments)]
fn patch_sheet(
    ctx: &mut Context,
    sheet: usize,
    doc: &Doc,
    diff: &SheetDiff,
    base: &SheetTabData,
    model: &SheetTabData,
    written: &HashMap<(usize, Key), String>,
) -> Result<(Vec<u8>, Expected), String> {
    let p = main_prefix(doc, "worksheet")?;
    let data = doc.root.child(&format!("{p}sheetData")).ok_or("foaie fără sheetData")?;
    let index = index_sheet(doc, &p, data)?;
    let cols = doc.root.child(&format!("{p}cols"));
    let col_styles = column_styles(doc, cols);
    let mut expected = Expected::default();
    let mut edits: Vec<Edit> = Vec::new();

    // Formulele matrice, dinamice și tabelele de date nu se ating.
    let areas: Vec<Rect> = index
        .formulas
        .iter()
        .filter(|(_, f)| matches!(f.kind.as_str(), "array" | "dataTable"))
        .map(|(&key, f)| f.area.unwrap_or((key.0, key.1, key.0, key.1)))
        .collect();
    for (&key, change) in &diff.cells {
        if change.content.is_some() {
            if areas.iter().any(|&a| inside(key, a)) {
                return Err("formulă matrice sau dinamică atinsă".into());
            }
            if ctx.book.pivots.iter().any(|&(s, r)| s == sheet && inside(key, r)) {
                return Err("tabel pivot atins".into());
            }
        }
    }

    // Grupurile partajate: când șefa se schimbă, dependentele primesc formule proprii.
    let mut leaders: HashMap<&str, Key> = HashMap::new();
    for (&key, f) in &index.formulas {
        if f.kind == "shared" && f.area.is_some() {
            if let Some(group) = f.group.as_deref() {
                if leaders.insert(group, key).is_some() {
                    return Err("grup partajat cu două șefe".into());
                }
            }
        }
    }
    let mut expanded: BTreeMap<Key, String> = BTreeMap::new();
    for (&key, f) in &index.formulas {
        if f.kind != "shared" || f.area.is_some() {
            continue;
        }
        let Some(&leader) = f.group.as_deref().and_then(|g| leaders.get(g)) else {
            return Err("formulă partajată fără șefă".into());
        };
        let changed = |k: &Key| diff.cells.get(k).is_some_and(|c| c.content.is_some());
        if changed(&leader) && !changed(&key) {
            let text = doc.text_of(index.formulas[&leader].node);
            let moved = formula::shift(
                &text,
                i64::from(key.0) - i64::from(leader.0),
                i64::from(key.1) - i64::from(leader.1),
            )?;
            expanded.insert(key, format!("<{p}f>{}</{p}f>", escape_text(&moved)));
        }
    }

    let all_keys: BTreeSet<Key> = diff.cells.keys().chain(expanded.keys()).copied().collect();
    let mut by_row: BTreeMap<u32, Vec<Key>> = BTreeMap::new();
    for key in all_keys {
        by_row.entry(key.0).or_default().push(key);
    }
    for &row in diff.heights.keys() {
        by_row.entry(row).or_default();
    }
    let format = doc.root.child(&format!("{p}sheetFormatPr"));
    let wanted_rows =
        xlsx_hidden::wanted(&model.hidden.hidden_rows, &base.hidden.hidden_rows, xlsx_hidden::LAST_ROW);
    let mut hide = BTreeMap::new();
    if diff.hidden_rows {
        let rows = index.rows.iter().map(|r| (r.row, r.node));
        let plan = xlsx_hidden::plan_rows(doc, format, rows, wanted_rows.clone())?;
        if let Some(on) = plan.zero_height {
            let before = cols.map_or(data.start, |c| c.start);
            edits.extend(xlsx_hidden::zero_height_edit(doc, &p, format, before, on));
        }
        for &row in plan.rows.keys() {
            by_row.entry(row).or_default();
        }
        hide = plan.rows;
    }

    let mut grown: Option<Rect> = None;
    let mut empty_data = String::new();
    let row_name = format!("{p}row");
    for (&row, keys) in &by_row {
        let at = index.rows.binary_search_by_key(&row, |r| r.row);
        let existing = at.ok().map(|i| &index.rows[i]);
        let row_style = existing.and_then(|r| {
            let custom = matches!(doc.attr(r.node, "customFormat").as_deref(), Some("1" | "true"));
            doc.attr(r.node, "s").filter(|_| custom).and_then(|v| v.parse::<usize>().ok())
        });
        let mut inserted: Vec<(u16, String)> = Vec::new();
        let mut replaced: Vec<(&Node, String)> = Vec::new();
        for &key in keys {
            let old = existing.and_then(|r| {
                r.cells.binary_search_by_key(&key.1, |c| c.col).ok().map(|i| r.cells[i].node)
            });
            let old_style = match old {
                Some(node) => doc.attr(node, "s").and_then(|v| v.parse::<usize>().ok()).unwrap_or(0),
                None => row_style.unwrap_or_else(|| {
                    let col = u32::from(key.1) + 1;
                    col_styles.iter().find(|s| s.0 <= col && col <= s.1).map_or(0, |s| s.2)
                }),
            };
            let change = diff.cells.get(&key);
            let content = change.and_then(|c| c.content.as_ref());
            let mut new = NewCell { style: None, body: None, formula: expanded.get(&key).cloned(), value: None };

            // Stilul.
            let drop_quote = content.is_some_and(|c| !matches!(c, Content::Text(_) | Content::Clear));
            let no_style = SheetCellStyle::default();
            let (from, to) = change
                .and_then(|c| c.style.as_ref())
                .map_or((&no_style, &no_style), |(f, t)| (f, t));
            let style = match &mut ctx.styles {
                Some(sheet_styles) => {
                    if old_style >= sheet_styles.xf_count() {
                        return Err("indice de stil inexistent".into());
                    }
                    if from != to || drop_quote {
                        sheet_styles.derive(old_style, from, to, drop_quote)?
                    } else {
                        old_style
                    }
                }
                None if from != to => return Err("fișier fără styles.xml".into()),
                None => old_style,
            };
            if style != old_style || old.is_none() {
                new.style = Some(style);
            }
            if from != to || old.is_none() {
                let parsed = comparable(ctx.parsed.get(old_style));
                expected.style.insert(key, styles::overlay(&parsed, from, to));
            }

            // Conținutul.
            if let Some(content) = content {
                if old.is_some_and(|n| doc.attr(n, "vm").is_some() || doc.attr(n, "cm").is_some()) {
                    return Err("celulă cu date speciale".into());
                }
                if let Some(node) = old {
                    // Dacă XML-ul are ceva ce citirea n-a văzut, omul nu știe ce ar înlocui.
                    let empty = base.cells.get(&format!("{},{}", key.0, key.1)).is_none_or(|c| c.raw.is_empty());
                    if empty && hidden_value(doc, &p, node, &ctx.strings) {
                        return Err("celulă pe care citirea nu o vede".into());
                    }
                }
                let (body, read): ((&'static str, String), (String, bool)) = match content {
                    Content::Clear => (("", String::new()), (String::new(), false)),
                    Content::Text(text) => {
                        // Citirea nu dă înapoi texte goale.
                        let read = (text.clone(), xlsx_ops::reads_as_non_text(text));
                        (ctx.strings.cell(&p, text)?, read)
                    }
                    Content::Bool(b) => (
                        ("b", format!("<{p}v>{}</{p}v>", u8::from(*b))),
                        (if *b { "TRUE" } else { "FALSE" }.to_string(), false),
                    ),
                    Content::Number(n) => (("", format!("<{p}v>{}</{p}v>", number_text(*n))), (number_text(*n), false)),
                    Content::Formula { cached, .. } => {
                        let text = written.get(&(sheet, key)).ok_or("formulă nepregătită")?;
                        let (t, v) = value_element(&p, cached);
                        ((t, format!("<{p}f>{text}</{p}f>{v}")), (format!("={}", unescape(text)), false))
                    }
                };
                new.body = Some(body);
                expected.content.insert(key, read);
            } else if let Some(value) = change.and_then(|c| c.value.as_ref()) {
                if old.is_none_or(|n| n.child(&format!("{p}f")).is_none()) {
                    return Err("valoare nouă pentru o celulă fără formulă".into());
                }
                new.value = Some(value.clone());
            }

            match old {
                Some(node) => replaced.push((node, build_cell(doc, &p, key, Some(node), &new)?)),
                None => {
                    if new.body.as_ref().is_none_or(|(_, b)| b.is_empty()) && style == 0 {
                        expected.style.remove(&key);
                        continue;
                    }
                    let xml = build_cell(doc, &p, key, None, &new)?;
                    let g = grown.get_or_insert((key.0, key.1, key.0, key.1));
                    *g = (g.0.min(key.0), g.1.min(key.1), g.2.max(key.0), g.3.max(key.1));
                    inserted.push((key.1, xml));
                }
            }
        }

        let height = diff.heights.get(&row);
        // Un rând nou în partea ascunsă (`zeroHeight`) ar apărea pe ecran.
        let hidden = hide.get(&row).copied().or_else(|| {
            (existing.is_none() && xlsx_hidden::contains(&wanted_rows, row)).then_some(true)
        });
        let with_hidden = |tag: &str| hidden.map_or_else(|| tag.to_string(), |h| xlsx_hidden::row_tag(tag, h));
        let with_height = |tag: &str| match height {
            Some(Some(px)) => {
                let tag = set_attr(tag, "ht", Some(&(f64::from(*px) * 0.75).to_string()));
                set_attr(&tag, "customHeight", Some("1"))
            }
            Some(None) => set_attr(&set_attr(tag, "ht", None), "customHeight", None),
            None => tag.to_string(),
        };
        match existing {
            Some(found) => {
                let mut tag = with_height(&with_hidden(doc.start_tag(found.node)));
                if let (Some(spans), false) = (doc.attr(found.node, "spans"), inserted.is_empty()) {
                    let numbers: Vec<u32> = spans.split([':', ' ']).filter_map(|v| v.parse().ok()).collect();
                    let cols = found.cells.iter().map(|c| c.col).chain(inserted.iter().map(|c| c.0));
                    let min = cols.clone().min().map_or(1, |c| u32::from(c) + 1);
                    let max = cols.max().map_or(1, |c| u32::from(c) + 1);
                    let low = numbers.iter().copied().min().unwrap_or(min).min(min);
                    let high = numbers.iter().copied().max().unwrap_or(max).max(max);
                    let outside = inserted.iter().any(|c| {
                        let col = u32::from(c.0) + 1;
                        !numbers.chunks(2).any(|s| s.len() == 2 && s[0] <= col && col <= s[1])
                    });
                    if outside {
                        tag = set_attr(&tag, "spans", Some(&format!("{low}:{high}")));
                    }
                }
                if found.node.is_empty_tag() {
                    if !inserted.is_empty() {
                        let cells: String = inserted.into_iter().map(|c| c.1).collect();
                        edits.push(Edit::replace(found.node, format!("{}{cells}</{row_name}>", open_tag(&tag))));
                    } else if tag != doc.start_tag(found.node) {
                        edits.push(Edit::replace(found.node, tag));
                    }
                    continue;
                }
                if tag != doc.start_tag(found.node) {
                    edits.push(Edit::start_tag(found.node, tag));
                }
                for (col, xml) in inserted {
                    let position = found
                        .cells
                        .iter()
                        .find(|c| c.col > col)
                        .map(|c| c.node.start)
                        .or_else(|| found.node.child(&format!("{p}extLst")).map(|e| e.start))
                        .unwrap_or(found.node.inner_end);
                    edits.push(Edit::insert(position, xml));
                }
                for (node, xml) in replaced {
                    if doc.raw(node) != xml {
                        edits.push(Edit::replace(node, xml));
                    }
                }
            }
            None => {
                if inserted.is_empty() && !matches!(height, Some(Some(_))) && !hide.contains_key(&row) {
                    continue;
                }
                let tag = with_height(&with_hidden(&format!("<{row_name} r=\"{}\"/>", row + 1)));
                let cells: String = inserted.into_iter().map(|c| c.1).collect();
                let xml = if cells.is_empty() { tag } else { format!("{}{cells}</{row_name}>", open_tag(&tag)) };
                if data.is_empty_tag() {
                    empty_data.push_str(&xml);
                } else {
                    let position = at.err().and_then(|i| index.rows.get(i)).map_or(data.inner_end, |r| r.node.start);
                    edits.push(Edit::insert(position, xml));
                }
            }
        }
    }
    if !empty_data.is_empty() {
        let tag = open_tag(doc.start_tag(data));
        edits.push(Edit::replace(data, format!("{tag}{empty_data}</{}>", data.name)));
    }

    // `<dimension>` cuprinde și celulele noi.
    if let (Some(new), Some(node)) = (grown, doc.root.child(&format!("{p}dimension"))) {
        let old = parse_rect(&doc.attr(node, "ref").ok_or("dimension fără ref")?)?;
        let all = (old.0.min(new.0), old.1.min(new.1), old.2.max(new.2), old.3.max(new.3));
        if all != old {
            let mut reference = cell_name((all.0, all.1));
            if (all.0, all.1) != (all.2, all.3) {
                reference = format!("{reference}:{}", cell_name((all.2, all.3)));
            }
            edits.push(Edit::start_tag(node, set_attr(doc.start_tag(node), "ref", Some(&reference))));
        }
    }
    let was_cols = xlsx_hidden::wanted(&base.hidden.hidden_cols, &None, xlsx_hidden::LAST_COL);
    let wanted_cols =
        xlsx_hidden::wanted(&model.hidden.hidden_cols, &base.hidden.hidden_cols, xlsx_hidden::LAST_COL);
    let hidden_cols = diff.hidden_cols.then_some((&was_cols[..], &wanted_cols[..]));
    edits.extend(patch_cols(doc, &p, cols, data, &diff.widths, hidden_cols)?);
    if diff.merges {
        let mut blocked = areas.clone();
        blocked.extend(ctx.book.tables.iter().filter(|t| t.sheet == sheet).map(|t| t.rect));
        blocked.extend(ctx.book.pivots.iter().filter(|p| p.0 == sheet).map(|p| p.1));
        edits.push(patch_merges(doc, &p, base, model, &blocked)?);
    }
    if diff.validations {
        edits.extend(patch_validations(doc, &p, model)?);
    }
    Ok((doc.apply(edits)?, expected))
}

// ---------------------------------------------------------------- tabele

/// Formulele din registru, ca să nu redenumim o coloană pe care o folosește cineva.
fn all_formulas(pkg: &mut Package, model: &SheetWorkbook) -> Result<Vec<String>, String> {
    let mut out: Vec<String> = model
        .sheets
        .iter()
        .flat_map(|s| s.cells.values())
        .filter(|c| !c.is_text && c.raw.starts_with('='))
        .flat_map(|c| [Some(c.raw.clone()), c.save_raw.clone()])
        .flatten()
        .collect();
    let parts: Vec<String> = pkg.names.iter().filter(|n| n.starts_with("xl/") && n.ends_with(".xml")).cloned().collect();
    for part in parts {
        let doc = pkg.doc(&part)?;
        let mut stack = vec![&doc.root];
        while let Some(node) = stack.pop() {
            let local = node.name.rsplit(':').next().unwrap_or(&node.name);
            if matches!(local, "f" | "formula" | "formula1" | "formula2" | "definedName")
                || local.ends_with("Formula")
            {
                out.push(doc.text_of(node));
            }
            stack.extend(&node.children);
        }
    }
    Ok(out)
}

/// Antetele de tabel schimbate duc la `tableColumn name` nou.
fn patch_tables(
    pkg: &mut Package,
    book: &Workbook,
    diffs: &[SheetDiff],
    model: &SheetWorkbook,
) -> Result<Vec<(String, Vec<u8>)>, String> {
    let mut out = Vec::new();
    let mut formulas: Option<Vec<String>> = None;
    for table in &book.tables {
        let (top, left, bottom, right) = table.rect;
        let doc = &table.doc;
        let p = main_prefix(doc, "table")?;
        let columns = doc.root.child(&format!("{p}tableColumns")).ok_or("tabel fără coloane")?;
        if columns.children.len() != table.columns.len() || table.columns.len() != usize::from(right - left) + 1 {
            return Err("tabel cu coloane neclare".into());
        }
        let mut renamed: Vec<(usize, String)> = Vec::new();
        for (&(row, col), change) in &diffs[table.sheet].cells {
            let Some(content) = &change.content else { continue };
            if !inside((row, col), table.rect) {
                continue;
            }
            let index = usize::from(col - left);
            if row + table.totals_rows > bottom {
                let node = &columns.children[index];
                if doc.attr(node, "totalsRowLabel").is_some() || doc.attr(node, "totalsRowFunction").is_some() {
                    return Err("rândul de totaluri al unui tabel atins".into());
                }
            }
            if row < top + table.header_rows {
                let Content::Text(text) = content else { return Err("antet de tabel care nu e text".into()) };
                if table.header_rows != 1 || text.trim().is_empty() || text.contains(['\n', '\r', '\t']) {
                    return Err("antet de tabel nepotrivit".into());
                }
                renamed.push((index, text.clone()));
            }
        }
        if renamed.is_empty() {
            continue;
        }
        let query = doc.attr(&doc.root, "tableType").is_some()
            || columns.children.iter().any(|c| doc.attr(c, "queryTableFieldId").is_some());
        if query || pkg.names.iter().any(|n| n.starts_with("xl/pivotCache/")) {
            return Err("antet de tabel legat de o sursă de date sau de un pivot".into());
        }
        let mut names = table.columns.clone();
        for (index, text) in &renamed {
            names[*index] = text.clone();
        }
        if names.iter().map(|n| n.to_lowercase()).collect::<HashSet<_>>().len() != names.len() {
            return Err("antet de tabel dublu".into());
        }
        if formulas.is_none() {
            formulas = Some(all_formulas(pkg, model)?);
        }
        let mut edits = Vec::new();
        for (index, text) in renamed {
            let old = table.columns[index].to_lowercase();
            let escaped: String = old
                .chars()
                .flat_map(|c| [matches!(c, '[' | ']' | '#' | '\'').then_some('\''), Some(c)])
                .flatten()
                .collect();
            let uses = [format!("[{escaped}]"), format!("[@{escaped}]")];
            if formulas.iter().flatten().any(|f| {
                let low = f.to_lowercase();
                uses.iter().any(|u| low.contains(u))
            }) {
                return Err("coloană de tabel folosită în formule".into());
            }
            let node = &columns.children[index];
            edits.push(Edit::start_tag(node, set_attr(doc.start_tag(node), "name", Some(&text))));
        }
        out.push((table.path.clone(), doc.apply(edits)?));
    }
    Ok(out)
}

// ---------------------------------------------------------------- registrul

const BEFORE_CALC: [&str; 7] =
    ["workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames"];

fn patch_calc_pr(pkg: &mut Package) -> Result<Vec<u8>, String> {
    let doc = pkg.doc("xl/workbook.xml")?;
    let p = main_prefix(&doc, "workbook")?;
    let edit = match doc.root.child(&format!("{p}calcPr")) {
        Some(node) => Edit::start_tag(node, set_attr(doc.start_tag(node), "fullCalcOnLoad", Some("1"))),
        None => {
            let after = doc
                .root
                .children
                .iter()
                .rev()
                .find(|c| c.name.strip_prefix(&p).is_some_and(|local| BEFORE_CALC.contains(&local)))
                .ok_or("registru fără <sheets>")?;
            Edit::insert(after.end, format!("<{p}calcPr fullCalcOnLoad=\"1\"/>"))
        }
    };
    doc.apply(vec![edit])
}

/// Scoate elementele rădăcinii pentru care `gone` e adevărat.
fn without_children(pkg: &mut Package, part: &str, gone: impl Fn(&Doc, &Node) -> bool) -> Result<Vec<u8>, String> {
    let doc = pkg.doc(part)?;
    let edits = doc
        .root
        .children
        .iter()
        .filter(|c| gone(&doc, c))
        .map(|c| Edit::replace(c, String::new()))
        .collect();
    doc.apply(edits)
}

struct Plan {
    replaced: HashMap<String, Vec<u8>>,
    added: Vec<String>,
    removed: HashSet<String>,
    expected: Vec<Expected>,
    /// Desenele în care s-au refăcut ancorele obiectelor cu mărime fixă.
    refitted: HashSet<String>,
    cell_count: usize,
}

fn plan_patch(
    pkg: &mut Package,
    original: &str,
    base: &SheetWorkbook,
    model: &SheetWorkbook,
    diffs: &[SheetDiff],
) -> Result<Plan, String> {
    let book = load_workbook(pkg, original, base)?;

    // Formulele noi: transformate ca la scriitor, apoi verificate.
    let mut pending: Vec<((usize, Key), &str)> = Vec::new();
    for (sheet, diff) in diffs.iter().enumerate() {
        for (&key, change) in &diff.cells {
            if let Some(Content::Formula { text, .. }) = &change.content {
                if xlsx_ops::has_unescaped_semicolon(text) && !text.contains('{') {
                    return Err("formulă cu ;".into());
                }
                pending.push(((sheet, key), text));
            }
        }
    }
    let with_equals: Vec<String> = pending.iter().map(|(_, t)| format!("={t}")).collect();
    let with_equals: Vec<&str> = with_equals.iter().map(String::as_str).collect();
    let mut written = HashMap::new();
    for ((at, _), text) in pending.iter().zip(formula::as_written(&with_equals)?) {
        formula::validate(&unescape(&text), &book.names)?;
        written.insert(*at, text);
    }

    let styles_xml = match &book.styles_part {
        Some(part) => Some(pkg.read(part)?),
        None => None,
    };
    let mut ctx = Context {
        book: &book,
        parsed: styles_xml
            .as_deref()
            .map(|s| styles::parsed_styles(&String::from_utf8_lossy(s), &book.theme))
            .unwrap_or_default(),
        styles: match &styles_xml {
            Some(xml) => Some(Stylesheet::parse(xml)?),
            None => None,
        },
        strings: Strings::load(pkg, book.strings_part.as_deref())?,
    };

    let mut replaced = HashMap::new();
    let mut removed = HashSet::new();
    let mut expected = Vec::new();
    let mut refitted = HashSet::new();
    let mut cell_count = 0;
    for (i, diff) in diffs.iter().enumerate() {
        if diff.is_empty() {
            expected.push(Expected::default());
            continue;
        }
        let path = &book.sheet_paths[i];
        let doc = ManuallyDrop::new(pkg.doc(path)?);
        let target = model.sheets.iter().find(|s| s.id == base.sheets[i].id).ok_or("foaie lipsă")?;
        let (xml, sheet_expected) = patch_sheet(&mut ctx, i, &doc, diff, &base.sheets[i], target, &written)?;
        if diff.hides() {
            let after = Doc::parse(&xml)?;
            for (_, kind, drawing) in pkg.rels(path)? {
                if !kind.ends_with("/drawing") {
                    continue;
                }
                let (old, new) = (Geometry::of(&doc), Geometry::of(&after));
                let drawn = pkg.doc(&drawing)?;
                if let Some(root) = refit_drawing(&drawn, &old, &new)? {
                    replaced.insert(drawing.clone(), drawn.apply(vec![Edit::replace(&drawn.root, root)])?);
                    refitted.insert(drawing);
                }
            }
        }
        replaced.insert(path.clone(), xml);
        expected.push(sheet_expected);
        cell_count += diff.cells.len();
    }
    for (path, xml) in patch_tables(pkg, &book, diffs, model)? {
        replaced.insert(path, xml);
    }
    if let Some(xml) = ctx.styles.as_ref().map(Stylesheet::finish).transpose()?.flatten() {
        replaced.insert("xl/styles.xml".to_string(), xml);
    }
    if let (Some(part), Some(xml)) = (&book.strings_part, ctx.strings.finish()?) {
        replaced.insert(part.clone(), xml);
    }

    if diffs.iter().any(SheetDiff::changes_values) {
        replaced.insert("xl/workbook.xml".to_string(), patch_calc_pr(pkg)?);
        if let Some(chain) = &book.calc_chain {
            removed.insert(chain.clone());
            let rels = "xl/_rels/workbook.xml.rels";
            let xml = without_children(pkg, rels, |doc, c| {
                doc.attr(c, "Type").is_some_and(|t| t.ends_with("/calcChain"))
            })?;
            replaced.insert(rels.to_string(), xml);
            let types = "[Content_Types].xml";
            let part_name = format!("/{chain}");
            let xml = without_children(pkg, types, |doc, c| {
                doc.attr(c, "PartName").is_some_and(|n| n == part_name)
            })?;
            replaced.insert(types.to_string(), xml);
        }
    }
    Ok(Plan { replaced, added: Vec::new(), removed, expected, refitted, cell_count })
}

fn write_package(pkg: &mut Package, plan: &Plan, path: &Path) -> Result<(), String> {
    let file = fs::File::create(path).map_err(|e| format!("Nu am putut crea fișierul temporar Excel: {e}"))?;
    let mut writer = ZipWriter::new(file);
    let fail = |e: &dyn std::fmt::Display| format!("Nu am putut scrie fișierul Excel: {e}");
    for i in 0..pkg.names.len() {
        let name = &pkg.names[i];
        if plan.removed.contains(name) {
            continue;
        }
        match plan.replaced.get(name) {
            Some(data) => {
                let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
                writer.start_file(name, options).map_err(|e| fail(&e))?;
                writer.write_all(data).map_err(|e| fail(&e))?;
            }
            None => {
                let entry = pkg.archive.by_index_raw(i).map_err(|e| fail(&e))?;
                writer.raw_copy_file(entry).map_err(|e| fail(&e))?;
            }
        }
    }
    for name in &plan.added {
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        writer.start_file(name, options).map_err(|e| fail(&e))?;
        writer.write_all(&plan.replaced[name]).map_err(|e| fail(&e))?;
    }
    let file = writer.finish().map_err(|e| fail(&e))?;
    file.sync_all().map_err(|e| fail(&e))
}

// ---------------------------------------------------------------- autoverificarea

/// Două citiri independente, deodată; o panică dintr-una se vede ca până acum.
pub(crate) fn both<A: Send, B>(first: impl FnOnce() -> A + Send, second: impl FnOnce() -> B) -> (A, B) {
    std::thread::scope(|scope| {
        let first = scope.spawn(first);
        let second = second();
        match first.join() {
            Ok(first) => (first, second),
            Err(panic) => std::panic::resume_unwind(panic),
        }
    })
}

pub(crate) fn read_all(path: &str) -> Result<SheetWorkbook, String> {
    xlsx_ops::xlsx_read_limited(path, u32::MAX, u16::MAX, usize::MAX)
}

fn same_read(a: (&str, bool), b: (&str, bool)) -> bool {
    if a == b {
        return true;
    }
    let number = |s: &str| s.parse::<f64>().ok().filter(|f| f.is_finite());
    !a.1 && !b.1 && number(a.0).is_some() && number(a.0) == number(b.0)
}

/// Recitește rezultatul: celulele atinse au conținutul și stilul cerute, restul sunt ca în original.
#[cfg(test)]
fn verify(
    original: &str,
    candidate: &str,
    base: &SheetWorkbook,
    model: &SheetWorkbook,
    expected: &[Expected],
) -> Result<(), String> {
    verify_with(original, candidate, base, model, expected, None)
}

/// `before` = originalul citit întreg, dacă s-a citit deja.
fn verify_with(
    original: &str,
    candidate: &str,
    base: &SheetWorkbook,
    model: &SheetWorkbook,
    expected: &[Expected],
    before: Option<Result<SheetWorkbook, String>>,
) -> Result<(), String> {
    let (before, after) = match before {
        Some(before) => (before, read_all(candidate)),
        None => both(|| read_all(original), || read_all(candidate)),
    };
    let (before, after) = (ManuallyDrop::new(before?), ManuallyDrop::new(after?));
    if after.sheets.len() != before.sheets.len() {
        return Err("alt număr de foi".into());
    }
    for (i, (old, new)) in before.sheets.iter().zip(&after.sheets).enumerate() {
        if old.name != new.name {
            return Err(format!("foaia {}: alt nume", i + 1));
        }
        let fail = |what: &str, at: &str| Err(format!("foaia {}: {what} {at}", i + 1));
        let wanted = expected.get(i).ok_or("foaie neașteptată")?;
        let extra: Vec<String> =
            wanted.content.keys().chain(wanted.style.keys()).map(|(r, c)| format!("{r},{c}")).collect();
        let keys = old
            .cells
            .keys()
            .chain(new.cells.keys().filter(|k| !old.cells.contains_key(*k)))
            .chain(extra.iter().filter(|k| !old.cells.contains_key(*k) && !new.cells.contains_key(*k)));
        for key in keys {
            let at = parse_key(key)?;
            let (was, is) = (old.cells.get(key), new.cells.get(key));
            let content = wanted.content.get(&at).map_or_else(|| read_content(was), |(raw, text)| (raw.as_str(), *text));
            if !same_read(content, read_content(is)) {
                return fail("conținut diferit în", &cell_name(at));
            }
            let style = wanted.style.get(&at).or_else(|| was.and_then(|c| c.style.as_ref()));
            let read = is.and_then(|c| c.style.as_ref());
            if style != read && comparable(style) != comparable(read) {
                return fail("stil diferit în", &cell_name(at));
            }
        }
        let target = model.sheets.iter().find(|s| s.id == base.sheets[i].id).ok_or("foaie lipsă")?;
        if positive(&new.col_widths) != positive(&target.col_widths) {
            return fail("lățimi diferite", "");
        }
        if heights(&new.row_heights) != heights(&target.row_heights) {
            return fail("înălțimi diferite", "");
        }
        let (read, asked, had) = (&new.hidden, &target.hidden, &base.sheets[i].hidden);
        let same = |r: &Option<_>, a: &Option<_>, b: &Option<_>, last| {
            xlsx_hidden::wanted(r, &None, last) == xlsx_hidden::wanted(a, b, last)
        };
        if !same(&read.hidden_rows, &asked.hidden_rows, &had.hidden_rows, xlsx_hidden::LAST_ROW)
            || !same(&read.hidden_cols, &asked.hidden_cols, &had.hidden_cols, xlsx_hidden::LAST_COL)
        {
            return fail("alte rânduri sau coloane ascunse", "");
        }
        let set = |m: &Option<Vec<SheetMergeRange>>| merge_list(m).into_iter().collect::<BTreeSet<_>>();
        if set(&new.merges) != set(&target.merges) {
            return fail("uniri diferite", "");
        }
    }
    Ok(())
}

// ---------------------------------------------------------------- comanda

/// Șterge temporarul dacă nu a ajuns să fie redenumit.
struct Temp(PathBuf);

impl Drop for Temp {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.0);
    }
}

fn finish(temp: &Temp, out: &Path) -> Result<(), String> {
    rename_with_retry(&temp.0, out).map_err(|e| format!("Nu am putut finaliza salvarea fișierului Excel: {e}"))
}

pub fn xlsx_patch(original: &str, json_path: &str, output_path: &str) -> Result<PatchOutcome, String> {
    let out = PathBuf::from(output_path);
    let same_file = fs::canonicalize(&out).ok().is_some_and(|o| fs::canonicalize(original).ok() == Some(o));
    if same_file {
        return Err("Fișierul de ieșire nu poate fi copia originalului.".into());
    }
    let json = fs::read_to_string(json_path).map_err(|e| format!("Nu am putut citi datele tabelului: {e}"))?;
    // Citirile nu depind una de alta; `before` = originalul întreg, pentru verificarea de la sfârșit.
    let (((model, ops), base), before) = both(
        || {
            both(
                || both(|| serde_json::from_str::<SheetWorkbook>(&json), || restruct::read_ops(&json)),
                || xlsx_ops::xlsx_read(original),
            )
        },
        || read_all(original),
    );
    let model = model.map_err(|e| format!("Date invalide pentru salvarea Excel: {e}"))?;
    let ops = ops?;
    let bytes = fs::read(original).map_err(|e| format!("Nu am putut citi fișierul original: {e}"))?;
    let base = base?;
    let unique: HashSet<&str> = model.sheets.iter().map(|s| s.id.as_str()).collect();
    if unique.len() != model.sheets.len() {
        return Ok(needs("sheet-added"));
    }
    if !charts::ids_known(&base, &model) {
        return Ok(needs("charts"));
    }
    if !restruct::needed(&base, &model, &ops) {
        // Procesul se închide imediat după salvare: sutele de mii de celule nu se mai eliberează una câte una.
        let base = ManuallyDrop::new(base);
        return patch_model(original, bytes, &base, model, &out, output_path, Some(before));
    }

    // Pasul 1: rândurile, coloanele și foile, pe o copie; pasul 2: peticul peste ea.
    let mut pkg = match Package::open(bytes) {
        Ok(p) => p,
        Err(detail) => return Ok(unsupported(&detail)),
    };
    if let Some(refusal) = package_refusal(&pkg, &out) {
        return Ok(refusal);
    }
    // De ce e nevoie de pasul 1: motivele pe care le însoțește un refuz.
    let mut why = model_reasons(&base, &model);
    why.retain(|r| r.starts_with("sheet-"));
    if !ops.is_empty() {
        why = vec!["structure".to_string()];
    }
    why.push("unsupported".to_string());
    let middle = Temp(out.with_extension(format!("{}.pas1.patrufoi.tmp", std::process::id())));
    let step = catch_unwind(AssertUnwindSafe(|| {
        restruct::restructure(&mut pkg, original, &base, model, &ops, &middle.0)
    }));
    let refused = |detail: &str| {
        eprintln!("patch: unsupported: {detail}");
        Ok(PatchOutcome::NeedsRewrite { reasons: why.clone() })
    };
    let moved = match step {
        Ok(Ok(restruct::Step::Done(moved))) => *moved,
        Ok(Ok(restruct::Step::Unsupported(detail))) => return refused(&detail),
        Ok(Ok(restruct::Step::Refused { reason, detail })) => {
            eprintln!("patch: {reason}: {detail}");
            return Ok(needs(reason));
        }
        Ok(Err(e)) => return Err(e),
        Err(_) => return refused("eroare internă la mutare"),
    };
    let middle_path = middle.0.to_string_lossy().into_owned();
    let base = xlsx_ops::xlsx_read(&middle_path)?;
    // Dacă omul nu a modificat listele derulante, păstrăm validările deja mutate de restructurare.
    let dv_edited: HashSet<String> = serde_json::from_str::<serde_json::Value>(&json)
        .ok()
        .and_then(|v| v.get("sheets")?.as_array().cloned())
        .into_iter()
        .flatten()
        .filter(|s| s.get("validationsEdited").and_then(serde_json::Value::as_bool) == Some(true))
        .filter_map(|s| s.get("id").and_then(serde_json::Value::as_str).map(str::to_string))
        .collect();
    let mut moved_model = moved.model;
    for sheet in &mut moved_model.sheets {
        if !dv_edited.contains(&sheet.id) {
            if let Some(restructured) = base.sheets.iter().find(|b| b.id == sheet.id) {
                sheet.validations = restructured.validations.clone();
            }
        }
    }
    patch_model(&middle_path, moved.bytes, &base, moved_model, &out, output_path, None)
}

/// Pachete pe care nu le modificăm deloc.
fn package_refusal(pkg: &Package, out: &Path) -> Option<PatchOutcome> {
    if pkg.names.iter().any(|n| n.to_ascii_lowercase().starts_with("_xmlsignatures/")) {
        return Some(needs("signed"));
    }
    // Un registru cu macrocomenzi sub altă extensie nu se mai deschide în Excel.
    let extension = out.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
    let macros = pkg.names.iter().any(|n| n.ends_with("vbaProject.bin"));
    ((macros && extension == "xlsx") || (!macros && extension == "xlsm"))
        .then(|| unsupported("extensia nu se potrivește cu conținutul"))
}

/// Peticul: diferența dintre `model` și `base` (= citirea lui `original`), scrisă peste `bytes`.
fn patch_model(
    original: &str,
    bytes: Vec<u8>,
    base: &SheetWorkbook,
    mut model: SheetWorkbook,
    out: &Path,
    output_path: &str,
    before: Option<Result<SheetWorkbook, String>>,
) -> Result<PatchOutcome, String> {
    let reasons = model_reasons(base, &model);
    if !reasons.is_empty() {
        return Ok(PatchOutcome::NeedsRewrite { reasons });
    }
    let broken = xlsx_ops::texts_from_broken_formulas(&mut model.sheets, |id, key, cell| {
        let old = base.sheets.iter().find(|s| s.id == id).and_then(|s| s.cells.get(key));
        same_content(old, Some(cell))
    });
    let diffs: Result<Vec<SheetDiff>, String> = base
        .sheets
        .iter()
        .map(|old| {
            let new = model.sheets.iter().find(|s| s.id == old.id).ok_or("foaie lipsă")?;
            diff_sheet(old, new)
        })
        .collect();
    let diffs = match diffs {
        Ok(d) => d,
        Err(detail) => return Ok(unsupported(&detail)),
    };
    let sheet_count = base.sheets.len();
    // Ce e într-o foaie necitită nu se vede, deci nu se poate modifica fără să se piardă.
    if base.sheets.iter().zip(&diffs).any(|(sheet, diff)| sheet.unreadable && !diff.is_empty()) {
        return Ok(unsupported("foaie necitită"));
    }
    let patched = |cell_count| PatchOutcome::Patched {
        output_path: output_path.to_string(),
        sheet_count,
        cell_count,
        broken: broken.clone(),
    };
    let temp = Temp(temp_sibling(out));

    let chart_changes = charts::diff(base, &model);
    if base.sheets.iter().zip(&chart_changes).any(|(sheet, c)| sheet.unreadable && !c.is_empty()) {
        return Ok(unsupported("foaie necitită"));
    }

    // Nicio diferență: copia originalului, octet cu octet.
    if diffs.iter().all(SheetDiff::is_empty) && chart_changes.iter().all(charts::SheetCharts::is_empty) {
        fs::write(&temp.0, &bytes).map_err(|e| format!("Nu am putut scrie fișierul Excel: {e}"))?;
        finish(&temp, out)?;
        return Ok(patched(0));
    }

    let model = ManuallyDrop::new(model);
    let mut pkg = match Package::open(bytes) {
        Ok(p) => p,
        Err(detail) => return Ok(unsupported(&detail)),
    };
    if let Some(refusal) = package_refusal(&pkg, out) {
        return Ok(refusal);
    }

    let plan = catch_unwind(AssertUnwindSafe(|| plan_patch(&mut pkg, original, base, &model, &diffs)));
    let mut plan = match plan {
        Ok(Ok(plan)) => plan,
        Ok(Err(detail)) => return Ok(unsupported(&detail)),
        Err(_) => return Ok(unsupported("eroare internă la pregătire")),
    };
    let refuse_charts = |detail: &str| {
        eprintln!("patch: charts: {detail}");
        Ok(needs("charts"))
    };
    if chart_changes.iter().any(|c| !c.is_empty()) {
        let done = catch_unwind(AssertUnwindSafe(|| {
            let mut work = restruct::Work { pkg: &mut pkg, replaced: std::mem::take(&mut plan.replaced), added: Vec::new() };
            charts::apply(&mut work, original, base, &model, &chart_changes, &mut plan.removed, &plan.refitted, out)?;
            crate::xlsx_patch_xml::check_prefixes(&work.replaced)?;
            plan.replaced = work.replaced;
            plan.added = work.added;
            Ok::<(), String>(())
        }));
        match done {
            Ok(Ok(())) => {}
            Ok(Err(detail)) => return refuse_charts(&detail),
            Err(_) => return refuse_charts("eroare internă la grafice"),
        }
    }
    let check = || catch_unwind(AssertUnwindSafe(|| crate::xlsx_patch_xml::check_prefixes(&plan.replaced)));
    let write_and_verify = || -> Result<_, String> {
        write_package(&mut pkg, &plan, &temp.0)?;
        let candidate = temp.0.to_string_lossy().into_owned();
        // Fără nicio parte de grafic și fără grafice schimbate nu e nimic de comparat.
        let no_charts = chart_changes.iter().all(charts::SheetCharts::is_empty)
            && !pkg.names.iter().any(|n| n.to_ascii_lowercase().contains("chart"));
        let checked = catch_unwind(AssertUnwindSafe(|| {
            verify_with(original, &candidate, base, &model, &plan.expected, before)?;
            if no_charts {
                return Ok(());
            }
            charts::verify(original, &candidate, base, &model, &chart_changes, &plan.refitted)
        }));
        Ok(checked)
    };
    // Prefixele se verifică în timp ce fișierul se scrie și se recitește.
    let (prefixes, checked) = both(check, write_and_verify);
    match prefixes {
        Ok(Ok(())) => {}
        Ok(Err(detail)) => return Ok(unsupported(&detail)),
        Err(_) => return Ok(unsupported("eroare internă la pregătire")),
    }
    match checked? {
        Ok(Ok(())) => {}
        Ok(Err(detail)) => {
            eprintln!("patch: verify-failed: {detail}");
            return Ok(needs("verify-failed"));
        }
        Err(_) => return Ok(needs("verify-failed")),
    }
    finish(&temp, out)?;
    Ok(patched(plan.cell_count))
}

fn unsupported(detail: &str) -> PatchOutcome {
    eprintln!("patch: unsupported: {detail}");
    needs("unsupported")
}

#[cfg(test)]
#[path = "xlsx_patch_tests.rs"]
mod tests;
