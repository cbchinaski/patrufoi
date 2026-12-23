//! Pasul 1 al salvării cu schimbări de structură: pe o copie a originalului se mută rândurile,
//! coloanele și foile, cu tot ce ține de ele. Peste rezultat se aplică apoi peticul obișnuit.
//! Ce nu se poate muta sigur e refuzat; nimic nu se pierde fără să știm.

use crate::xlsx_ops::{self, SheetCellData, SheetChart, SheetTabData, SheetWorkbook};
use crate::xlsx_patch::{cell_name, main_prefix, parse_key, parse_rect, read_all, Package, Rect};
use crate::xlsx_patch_xml::{escape_attr, open_tag, set_attr, Doc, Node};
use crate::xlsx_restruct_ref::{map_point, source_point, Axis, Changes, Op, SheetChange, MAX_COLS, MAX_ROWS};
use crate::xlsx_restruct_xml as part;
use crate::xlsx_restruct_xml::{descendants, list, local, map_rect, rect_text, splice, with_text, Home, SheetOutcome};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::io::{Cursor, Write as _};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

/// Grila aplicației: ce e în afara ei nu se vede și nu poate fi șters de om.
const GRID_ROWS: u32 = 2000;
const GRID_COLS: u16 = 52;

type Key = (u32, u16);

const REL_TYPES: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET_CONTENT: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/// Operațiile din model, pe id de foaie (`structureOps`; nu fac parte din modelul citit).
pub fn read_ops(json: &str) -> Result<HashMap<String, Vec<Op>>, String> {
    let value: Value = serde_json::from_str(json).map_err(|e| format!("Date invalide pentru salvarea Excel: {e}"))?;
    let mut out = HashMap::new();
    for sheet in value["sheets"].as_array().into_iter().flatten() {
        let Some(list) = sheet["structureOps"].as_array().filter(|l| !l.is_empty()) else { continue };
        let bad = || "Date invalide pentru salvarea Excel: structureOps".to_string();
        let mut ops = Vec::with_capacity(list.len());
        for op in list {
            let axis = match op["axis"].as_str() {
                Some("row") => Axis::Row,
                Some("col") => Axis::Col,
                _ => return Err(bad()),
            };
            let insert = match op["kind"].as_str() {
                Some("insert") => true,
                Some("delete") => false,
                _ => return Err(bad()),
            };
            let number = |name: &str| op[name].as_u64().filter(|&v| v <= u64::from(axis.max())).map(|v| v as u32);
            let (index, count) = (number("index").ok_or_else(bad)?, number("count").ok_or_else(bad)?);
            if index >= axis.max() || index + count > axis.max() {
                return Err(bad());
            }
            if count > 0 {
                ops.push(Op { axis, insert, index, count });
            }
        }
        if !ops.is_empty() {
            out.insert(sheet["id"].as_str().ok_or_else(bad)?.to_string(), ops);
        }
    }
    Ok(out)
}

/// Sunt de refăcut rândurile, coloanele sau foile?
pub fn needed(base: &SheetWorkbook, model: &SheetWorkbook, ops: &HashMap<String, Vec<Op>>) -> bool {
    model.sheets.iter().any(|s| ops.contains_key(&s.id) && base.sheets.iter().any(|b| b.id == s.id))
        || base.sheets.len() != model.sheets.len()
        || base.sheets.iter().zip(&model.sheets).any(|(b, m)| b.id != m.id || b.name != m.name)
}

fn changes_of(
    base: &SheetWorkbook,
    model: &SheetWorkbook,
    ops: &HashMap<String, Vec<Op>>,
) -> Result<Changes, String> {
    let mut names = HashSet::new();
    for sheet in &model.sheets {
        let bad = sheet.name.trim().is_empty()
            || sheet.name.chars().count() > 31
            || sheet.name.chars().any(|c| matches!(c, '\\' | '/' | '?' | '*' | '[' | ']' | ':') || c < ' ')
            || sheet.name.starts_with('\'')
            || sheet.name.ends_with('\'');
        let renamed = base.sheets.iter().find(|b| b.id == sheet.id).is_none_or(|b| b.name != sheet.name);
        if (bad && renamed) || !names.insert(sheet.name.to_lowercase()) {
            return Err("nume de foaie nepotrivit".into());
        }
    }
    let ids: Vec<&str> = base.sheets.iter().map(|s| s.id.as_str()).collect();
    let kept: Vec<&str> = model.sheets.iter().map(|s| s.id.as_str()).filter(|id| ids.contains(id)).collect();
    let expected: Vec<&str> = ids.iter().copied().filter(|id| kept.contains(id)).collect();
    let sheets = base
        .sheets
        .iter()
        .map(|old| {
            let new = model.sheets.iter().find(|s| s.id == old.id);
            SheetChange {
                name: old.name.clone(),
                new_name: new.filter(|n| n.name != old.name).map(|n| n.name.clone()),
                ops: new.and_then(|_| ops.get(&old.id).cloned()).unwrap_or_default(),
                removed: new.is_none(),
            }
        })
        .collect();
    let added = model.sheets.iter().any(|s| !ids.contains(&s.id.as_str()));
    Ok(Changes { sheets, reordered: added || kept != expected })
}

/// Pachetul original plus ce am schimbat în el.
pub(crate) struct Work<'a> {
    pub(crate) pkg: &'a mut Package,
    pub(crate) replaced: HashMap<String, Vec<u8>>,
    pub(crate) added: Vec<String>,
}

pub(crate) fn rels_path(part: &str) -> String {
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    if dir.is_empty() {
        format!("_rels/{file}.rels")
    } else {
        format!("{dir}/_rels/{file}.rels")
    }
}

impl Work<'_> {
    pub(crate) fn has(&self, name: &str) -> bool {
        self.pkg.has(name) || self.added.iter().any(|a| a == name)
    }

    pub(crate) fn read(&mut self, name: &str) -> Result<Vec<u8>, String> {
        match self.replaced.get(name) {
            Some(data) => Ok(data.clone()),
            None => self.pkg.read(name),
        }
    }

    pub(crate) fn doc(&mut self, name: &str) -> Result<Doc, String> {
        Doc::parse(&self.read(name)?).map_err(|e| format!("{name}: {e}"))
    }

    pub(crate) fn put(&mut self, name: &str, data: Vec<u8>) {
        self.replaced.insert(name.to_string(), data);
    }

    /// Scrie înlocuitorul rădăcinii, dacă s-a schimbat ceva.
    fn put_root(&mut self, name: &str, doc: &Doc, root: Option<String>) -> Result<(), String> {
        if let Some(xml) = root {
            let edit = crate::xlsx_patch_xml::Edit::replace(&doc.root, xml);
            self.put(name, doc.apply(vec![edit])?);
        }
        Ok(())
    }

    /// (id, tip, cale) pentru relațiile interne ale unei părți.
    pub(crate) fn rels(&mut self, part: &str) -> Result<Vec<(String, String, String)>, String> {
        let path = if part.is_empty() { "_rels/.rels".to_string() } else { rels_path(part) };
        if !self.has(&path) {
            return Ok(Vec::new());
        }
        let doc = self.doc(&path)?;
        let dir = part.rsplit_once('/').map_or("", |p| p.0);
        Ok(doc
            .root
            .children
            .iter()
            .filter(|r| doc.attr(r, "TargetMode").as_deref() != Some("External"))
            .filter_map(|r| {
                let target = xlsx_ops::resolve_zip_rel_path(dir, &doc.attr(r, "Target")?);
                Some((doc.attr(r, "Id")?, doc.attr(r, "Type")?, target))
            })
            .collect())
    }

    pub(crate) fn drop_rels(&mut self, part: &str, ids: &[String]) -> Result<(), String> {
        if ids.is_empty() {
            return Ok(());
        }
        let path = rels_path(part);
        let doc = self.doc(&path)?;
        let edits = doc
            .root
            .children
            .iter()
            .filter(|r| doc.attr(r, "Id").is_some_and(|id| ids.contains(&id)))
            .map(|r| crate::xlsx_patch_xml::Edit::replace(r, String::new()))
            .collect();
        let data = doc.apply(edits)?;
        self.put(&path, data);
        Ok(())
    }

    /// Părțile la care se ajunge din rădăcina pachetului.
    pub(crate) fn reachable(&mut self) -> Result<BTreeSet<String>, String> {
        let mut seen = BTreeSet::new();
        let mut queue = vec![String::new()];
        while let Some(part) = queue.pop() {
            for (_, _, target) in self.rels(&part)? {
                if self.has(&target) && seen.insert(target.clone()) {
                    queue.push(target);
                }
            }
        }
        Ok(seen)
    }
}

/// Un tabel Excel după mutare.
struct TableResult {
    sheet: usize,
    path: String,
    rel: String,
    deleted: bool,
}

#[derive(Default)]
struct Tables {
    all: Vec<TableResult>,
    /// Antetele coloanelor noi, pe foaie.
    headers: HashMap<usize, BTreeMap<Key, String>>,
    /// Nume de tabele șterse și de coloane șterse: nimeni nu are voie să le mai pomenească.
    lost: Vec<String>,
}

fn attr_number(doc: &Doc, node: &Node, name: &str, default: u32) -> u32 {
    doc.attr(node, name).and_then(|v| v.parse().ok()).unwrap_or(default)
}

/// `tableColumn` pentru o coloană nouă: id și nume nefolosite.
fn new_column(prefix: &str, id: u32, names: &mut HashSet<String>) -> (String, String) {
    let mut n = 1;
    let name = loop {
        let name = format!("Coloană{n}");
        if names.insert(name.to_lowercase()) {
            break name;
        }
        n += 1;
    };
    (format!("<{prefix}tableColumn id=\"{id}\" name=\"{}\"/>", escape_attr(&name)), name)
}

fn move_table(work: &mut Work, changes: &Changes, sheet: usize, rel: &str, path: &str, out: &mut Tables) -> Result<(), String> {
    let doc = work.doc(path)?;
    let prefix = main_prefix(&doc, "table")?;
    let home = Home { changes, sheet, rules_gone: Default::default() };
    let root = &doc.root;
    let old = parse_rect(&doc.attr(root, "ref").ok_or("tabel fără interval")?)?;
    let header = attr_number(&doc, root, "headerRowCount", 1);
    let totals = attr_number(&doc, root, "totalsRowCount", 0);
    let name = doc.attr(root, "displayName").or_else(|| doc.attr(root, "name")).ok_or("tabel fără nume")?;
    let columns = root.children.iter().find(|c| local(c) == "tableColumns").ok_or("tabel fără coloane")?;
    if columns.children.len() != usize::from(old.3 - old.1) + 1 {
        return Err("tabel cu coloane neclare".into());
    }
    let mut result = TableResult { sheet, path: path.to_string(), rel: rel.to_string(), deleted: false };

    // Coloanele, ca listă care se taie și se întinde odată cu tabelul.
    let mut list_columns: Vec<Option<&Node>> = columns.children.iter().map(Some).collect();
    let mut removed_names = Vec::new();
    let mut rect = old;
    for op in home.ops() {
        let last = op.index + op.count - 1;
        match op.axis {
            Axis::Row => {
                if !op.insert {
                    if op.index <= rect.0 && last >= rect.2 {
                        result.deleted = true;
                        break;
                    }
                    let header_end = rect.0 + header;
                    let totals_start = rect.2 + 1 - totals;
                    let hits = |a: u32, b: u32| a < b && op.index < b && last >= a;
                    if hits(rect.0, header_end) || hits(totals_start, rect.2 + 1) {
                        return Err("rândul de antet sau de totaluri al unui tabel e șters".into());
                    }
                    if op.index <= header_end && last + 1 >= totals_start {
                        return Err("un tabel ar rămâne fără rânduri de date".into());
                    }
                }
            }
            Axis::Col => {
                let (left, right) = (u32::from(rect.1), u32::from(rect.3));
                if op.insert {
                    if op.index > left && op.index <= right {
                        let at = (op.index - left) as usize;
                        list_columns.splice(at..at, std::iter::repeat_n(None, op.count as usize));
                    }
                } else if op.index <= left && last >= right {
                    result.deleted = true;
                    break;
                } else if op.index <= right && last >= left {
                    let a = (op.index.max(left) - left) as usize;
                    let b = (last.min(right) - left) as usize;
                    for column in list_columns.drain(a..=b).flatten() {
                        removed_names.extend(doc.attr(column, "name"));
                    }
                }
            }
        }
        match map_rect(std::slice::from_ref(op), rect) {
            Some(new) => rect = new,
            None => {
                result.deleted = true;
                break;
            }
        }
    }
    if result.deleted {
        out.lost.push(name.to_lowercase());
        out.all.push(result);
        return Ok(());
    }
    for column in &removed_names {
        let escaped: String = column
            .to_lowercase()
            .chars()
            .flat_map(|c| [matches!(c, '[' | ']' | '#' | '\'').then_some('\''), Some(c)])
            .flatten()
            .collect();
        out.lost.push(format!("[{escaped}]"));
        out.lost.push(format!("[@{escaped}]"));
    }

    let resized = list_columns.len() != columns.children.len() || list_columns.iter().any(Option::is_none);
    let query = doc.attr(root, "tableType").is_some()
        || columns.children.iter().any(|c| doc.attr(c, "queryTableFieldId").is_some());
    if resized && query {
        return Err("coloane schimbate într-un tabel legat de o sursă de date".into());
    }
    if list_columns.len() != usize::from(rect.3 - rect.1) + 1 {
        return Err("tabel cu coloane neclare după mutare".into());
    }

    let mut next_id =
        columns.children.iter().map(|c| attr_number(&doc, c, "id", 0)).max().unwrap_or(0);
    let mut names: HashSet<String> =
        columns.children.iter().filter_map(|c| doc.attr(c, "name")).map(|n| n.to_lowercase()).collect();
    let mut items = String::new();
    let mut columns_changed = resized;
    for (offset, column) in list_columns.iter().enumerate() {
        match column {
            Some(node) => {
                let mut edits = Vec::new();
                for child in &node.children {
                    if matches!(local(child), "calculatedColumnFormula" | "totalsRowFormula") {
                        if let Some(xml) = home.formula(&doc, child)? {
                            edits.push((child, xml));
                        }
                    }
                }
                columns_changed |= !edits.is_empty();
                items.push_str(&splice(&doc, node, None, edits));
            }
            None => {
                next_id += 1;
                let (xml, text) = new_column(&prefix, next_id, &mut names);
                items.push_str(&xml);
                if header > 0 {
                    out.headers.entry(sheet).or_default().insert((rect.0, rect.1 + offset as u16), text);
                }
            }
        }
    }

    let mut edits = Vec::new();
    if columns_changed {
        let tag = set_attr(doc.start_tag(columns), "count", Some(&list_columns.len().to_string()));
        edits.push((columns, format!("{}{items}</{}>", open_tag(&tag), columns.name)));
    }
    for child in &root.children {
        let change = match local(child) {
            "autoFilter" => {
                let mut change = home.auto_filter(&doc, child)?;
                // Zona filtrului urmează tabelul (fără rândul de totaluri), chiar și când crește la capăt.
                let wanted = rect_text((rect.0, rect.1, rect.2 - totals, rect.3));
                let current = change.clone().unwrap_or_else(|| doc.raw(child).to_string());
                if !current.is_empty() {
                    let end = current.find('>').ok_or("filtru neînțeles")? + 1;
                    let (tag, rest) = current.split_at(end);
                    if crate::xlsx_patch_xml::tag_attr(tag, "ref").is_some_and(|r| r != wanted) && !home.ops().is_empty() {
                        change = Some(format!("{}{rest}", set_attr(tag, "ref", Some(&wanted))));
                    }
                }
                change
            }
            "sortState" => home.sort_state(&doc, child)?,
            _ => None,
        };
        if let Some(xml) = change {
            edits.push((child, xml));
        }
    }
    if rect != old || !edits.is_empty() {
        let tag = set_attr(doc.start_tag(root), "ref", Some(&rect_text(rect)));
        let xml = splice(&doc, root, Some(tag), edits);
        work.put_root(path, &doc, Some(xml))?;
    }
    out.all.push(result);
    Ok(())
}

fn move_pivot(work: &mut Work, changes: &Changes, sheet: usize, path: &str) -> Result<(), String> {
    let ops = &changes.sheets[sheet].ops;
    if ops.is_empty() {
        return Ok(());
    }
    let doc = work.doc(path)?;
    let Some(location) = doc.root.children.iter().find(|c| local(c) == "location") else {
        return Err("tabel pivot fără loc".into());
    };
    let old = parse_rect(&doc.attr(location, "ref").ok_or("tabel pivot fără loc")?)?;
    let new = map_rect(ops, old).ok_or("tabel pivot șters parțial")?;
    if (new.2 - new.0, new.3 - new.1) != (old.2 - old.0, old.3 - old.1) {
        return Err("tabel pivot tăiat de operație".into());
    }
    if new != old {
        let xml = splice(&doc, location, Some(set_attr(doc.start_tag(location), "ref", Some(&rect_text(new)))), Vec::new());
        let root = splice(&doc, &doc.root, None, vec![(location, xml)]);
        work.put_root(path, &doc, Some(root))?;
    }
    Ok(())
}

fn move_pivot_source(work: &mut Work, changes: &Changes, path: &str) -> Result<(), String> {
    let doc = work.doc(path)?;
    let mut all = Vec::new();
    descendants(&doc.root, &mut all);
    let mut edits = Vec::new();
    for node in all {
        let kind = local(node);
        if !matches!(kind, "worksheetSource" | "rangeSet") {
            continue;
        }
        let Some(sheet) = doc.attr(node, "sheet").and_then(|s| changes.find(&s)) else { continue };
        let change = &changes.sheets[sheet];
        if change.removed {
            return Err("foaia-sursă a unui pivot e ștearsă".into());
        }
        if kind == "rangeSet" {
            if !change.ops.is_empty() || change.new_name.is_some() {
                return Err("pivot din zone consolidate".into());
            }
            continue;
        }
        let mut tag = doc.start_tag(node).to_string();
        if let Some(name) = &change.new_name {
            tag = set_attr(&tag, "sheet", Some(name));
        }
        if let Some(area) = doc.attr(node, "ref") {
            let old = parse_rect(&area)?;
            let new = map_rect(&change.ops, old).ok_or("sursa unui pivot e ștearsă")?;
            if new.3 - new.1 != old.3 - old.1 {
                return Err("coloanele sursei unui pivot se schimbă".into());
            }
            if new != old {
                tag = set_attr(&tag, "ref", Some(&rect_text(new)));
            }
        }
        if tag != doc.start_tag(node) {
            edits.push((node, splice(&doc, node, Some(tag), Vec::new())));
        }
    }
    if !edits.is_empty() {
        let root = splice(&doc, &doc.root, None, edits);
        work.put_root(path, &doc, Some(root))?;
    }
    Ok(())
}

fn move_chart(work: &mut Work, changes: &Changes, path: &str) -> Result<(), String> {
    let doc = work.doc(path)?;
    let mut all = Vec::new();
    descendants(&doc.root, &mut all);
    let renamed = changes.sheets.iter().any(|s| s.new_name.is_some());
    let mut edits = Vec::new();
    for node in all {
        match local(node) {
            "pivotSource" if renamed => return Err("grafic pivot la o redenumire".into()),
            "f" if node.children.is_empty() => {
                if let Some(new) = changes.rewrite(&doc.text_of(node), None, true)? {
                    edits.push((node, with_text(&doc, node, &new)));
                }
            }
            _ => {}
        }
    }
    if !edits.is_empty() {
        let root = splice(&doc, &doc.root, None, edits);
        work.put_root(path, &doc, Some(root))?;
    }
    Ok(())
}

struct NewSheet {
    path: String,
    rel: String,
}

/// Foile noi: fișier gol, relație și tip de conținut; conținutul îl pune peticul.
fn add_sheets(work: &mut Work, count: usize) -> Result<Vec<NewSheet>, String> {
    let mut out = Vec::new();
    if count == 0 {
        return Ok(out);
    }
    let used: HashSet<String> = work.rels("xl/workbook.xml")?.into_iter().map(|r| r.0).collect();
    let (mut number, mut rel) = (1, 1);
    for _ in 0..count {
        let path = loop {
            let path = format!("xl/worksheets/sheet{number}.xml");
            number += 1;
            if !work.has(&path) && !work.has(&rels_path(&path)) {
                break path;
            }
        };
        let id = loop {
            let id = format!("rIdPf{rel}");
            rel += 1;
            if !used.contains(&id) {
                break id;
            }
        };
        let xml = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet \
             xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"{REL_TYPES}\">\
             <dimension ref=\"A1\"/><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>\
             <sheetFormatPr defaultRowHeight=\"15\"/><sheetData/><pageMargins left=\"0.7\" right=\"0.7\" \
             top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>"
        );
        work.added.push(path.clone());
        work.put(&path, xml.into_bytes());
        out.push(NewSheet { path, rel: id });
    }
    let rels = "xl/_rels/workbook.xml.rels";
    let doc = work.doc(rels)?;
    let items: String = out
        .iter()
        .map(|s| {
            let target = s.path.trim_start_matches("xl/");
            format!("<Relationship Id=\"{}\" Type=\"{REL_TYPES}/worksheet\" Target=\"{target}\"/>", s.rel)
        })
        .collect();
    let data = doc.apply(vec![crate::xlsx_patch_xml::Edit::insert(doc.root.inner_end, items)])?;
    work.put(rels, data);
    Ok(out)
}

/// `workbook.xml`: foile în ordinea din model, numele definite, vederea și recalcularea.
fn move_workbook(
    work: &mut Work,
    changes: &Changes,
    order: &[Result<usize, usize>],
    model: &SheetWorkbook,
    new_sheets: &[NewSheet],
) -> Result<(), String> {
    let doc = work.doc("xl/workbook.xml")?;
    let p = main_prefix(&doc, "workbook")?;
    let sheets = doc.root.child(&format!("{p}sheets")).ok_or("registru fără foi")?;
    if sheets.children.len() != changes.sheets.len() {
        return Err("foile din registru nu se potrivesc cu cele citite".into());
    }
    let first_tag = sheets.children.first().map(|c| doc.start_tag(c)).ok_or("registru fără foi")?;
    let id_attr = crate::xlsx_patch_xml::attr_spans(first_tag)
        .into_iter()
        .find(|a| a.name.ends_with(":id"))
        .map(|a| a.name.to_string())
        .ok_or("foaie fără relație")?;
    // Unele programe declară prefixul relației pe fiecare `<sheet>`, nu pe rădăcină.
    let id_namespace = {
        let name = format!("xmlns:{}", id_attr.trim_end_matches(":id"));
        match doc.attr(&doc.root, &name).or_else(|| doc.attr(sheets, &name)) {
            Some(_) => String::new(),
            None => {
                let uri = crate::xlsx_patch_xml::tag_attr(first_tag, &name).ok_or("prefix de relație nedeclarat")?;
                format!(" {name}=\"{}\"", escape_attr(&uri))
            }
        }
    };
    let mut sheet_id = sheets.children.iter().map(|c| attr_number(&doc, c, "sheetId", 0)).max().unwrap_or(0);

    let mut items = String::new();
    let mut visible = Vec::new();
    for (at, entry) in order.iter().enumerate() {
        let name = &model.sheets[at].name;
        match *entry {
            Ok(old) => {
                let node = &sheets.children[old];
                let mut tag = doc.start_tag(node).to_string();
                if changes.sheets[old].new_name.is_some() {
                    tag = set_attr(&tag, "name", Some(name));
                }
                if !matches!(doc.attr(node, "state").as_deref(), Some("hidden" | "veryHidden")) {
                    visible.push(at);
                }
                items.push_str(&splice(&doc, node, Some(tag), Vec::new()));
            }
            Err(new) => {
                sheet_id += 1;
                visible.push(at);
                items.push_str(&format!(
                    "<{p}sheet{id_namespace} name=\"{}\" sheetId=\"{sheet_id}\" {id_attr}=\"{}\"/>",
                    escape_attr(name),
                    new_sheets[new].rel
                ));
            }
        }
    }
    let Some(&first_visible) = visible.first() else { return Err("nu rămâne nicio foaie vizibilă".into()) };
    let position = |old: usize| order.iter().position(|e| *e == Ok(old));

    let mut edits: Vec<(&Node, String)> = Vec::new();
    edits.push((sheets, format!("{}{items}</{}>", doc.start_tag(sheets), sheets.name)));

    if let Some(views) = doc.root.child(&format!("{p}bookViews")) {
        let change = list(&doc, views, |view| {
            let mut tag = doc.start_tag(view).to_string();
            for (attr, fallback) in [("activeTab", first_visible), ("firstSheet", 0)] {
                let old = attr_number(&doc, view, attr, 0) as usize;
                let new = position(old).filter(|i| attr != "activeTab" || visible.contains(i)).unwrap_or(fallback);
                if new != old {
                    tag = set_attr(&tag, attr, Some(&new.to_string()));
                }
            }
            Ok((tag != doc.start_tag(view)).then(|| splice(&doc, view, Some(tag), Vec::new())))
        })?;
        edits.extend(change.map(|xml| (views, xml)));
    }

    if let Some(defined) = doc.root.child(&format!("{p}definedNames")) {
        let change = list(&doc, defined, |name| {
            let local_id = doc.attr(name, "localSheetId").and_then(|v| v.parse::<usize>().ok());
            let mut tag = doc.start_tag(name).to_string();
            if let Some(old) = local_id {
                if old >= changes.sheets.len() {
                    return Err("nume local pe o foaie inexistentă".into());
                }
                let Some(new) = position(old) else { return Ok(Some(String::new())) };
                if new != old {
                    tag = set_attr(&tag, "localSheetId", Some(&new.to_string()));
                }
            }
            let text = doc.text_of(name);
            let moved = changes.rewrite(&text, local_id, true)?;
            let builtin = doc.attr(name, "name").unwrap_or_default();
            if builtin == "_xlnm._FilterDatabase" && moved.as_deref().is_some_and(|m| m.contains("#REF!")) {
                return Ok(Some(String::new()));
            }
            Ok(match moved {
                Some(text) => Some(format!("{}{}</{}>", open_tag(&tag), crate::xlsx_patch_xml::escape_text(&text), name.name)),
                None => (tag != doc.start_tag(name)).then(|| splice(&doc, name, Some(tag), Vec::new())),
            })
        })?;
        edits.extend(change.map(|xml| (defined, xml)));
    }

    // Recalculare la deschidere: valorile memorate nu mai sunt sigure.
    match doc.root.child(&format!("{p}calcPr")) {
        Some(node) => {
            let tag = set_attr(doc.start_tag(node), "fullCalcOnLoad", Some("1"));
            edits.push((node, splice(&doc, node, Some(tag), Vec::new())));
        }
        None => {
            let after = ["sheets", "functionGroups", "externalReferences", "definedNames"];
            let last = doc
                .root
                .children
                .iter()
                .rev()
                .find(|c| after.contains(&local(c)))
                .ok_or("registru fără <sheets>")?;
            let current = edits.iter().position(|e| std::ptr::eq(e.0, last));
            let xml = format!("<{p}calcPr fullCalcOnLoad=\"1\"/>");
            match current {
                Some(i) => edits[i].1.push_str(&xml),
                None => edits.push((last, format!("{}{xml}", doc.raw(last)))),
            }
        }
    }
    let root = splice(&doc, &doc.root, None, edits);
    work.put_root("xl/workbook.xml", &doc, Some(root))
}

fn content_types(work: &mut Work, removed: &BTreeSet<String>, new_sheets: &[NewSheet]) -> Result<(), String> {
    let types = "[Content_Types].xml";
    let doc = work.doc(types)?;
    let mut edits: Vec<crate::xlsx_patch_xml::Edit> = doc
        .root
        .children
        .iter()
        .filter(|c| doc.attr(c, "PartName").is_some_and(|n| removed.contains(n.trim_start_matches('/'))))
        .map(|c| crate::xlsx_patch_xml::Edit::replace(c, String::new()))
        .collect();
    let prefix = part::prefix(&doc.root);
    let added: String = new_sheets
        .iter()
        .map(|s| format!("<{prefix}Override PartName=\"/{}\" ContentType=\"{SHEET_CONTENT}\"/>", s.path))
        .collect();
    if !added.is_empty() {
        edits.push(crate::xlsx_patch_xml::Edit::insert(doc.root.inner_end, added));
    }
    if !edits.is_empty() {
        let data = doc.apply(edits)?;
        work.put(types, data);
    }
    Ok(())
}

/// Formulele rămase nu au voie să pomenească tabele sau coloane care nu mai există.
fn check_lost(work: &mut Work, parts: &BTreeSet<String>, lost: &[String]) -> Result<(), String> {
    if lost.is_empty() {
        return Ok(());
    }
    for path in parts.iter().filter(|p| p.ends_with(".xml")) {
        let doc = work.doc(path)?;
        let mut all = Vec::new();
        descendants(&doc.root, &mut all);
        for node in all {
            let name = local(node);
            if !(matches!(name, "f" | "formula" | "formula1" | "formula2" | "definedName") || name.ends_with("Formula")) {
                continue;
            }
            let text = doc.text_of(node).to_lowercase();
            let word = |c: char| c.is_alphanumeric() || c == '_' || c == '.';
            let used = lost.iter().any(|item| {
                if item.starts_with('[') {
                    text.contains(item.as_str())
                } else {
                    text.match_indices(item.as_str()).any(|(at, _)| {
                        !text[..at].chars().next_back().is_some_and(word)
                            && !text[at + item.len()..].chars().next().is_some_and(word)
                    })
                }
            });
            if used {
                return Err("o formulă folosește un tabel sau o coloană ștearsă".into());
            }
        }
    }
    Ok(())
}

/// Câte obiecte de fiecare fel sunt în părțile date.
fn census(work: &mut Work, parts: &BTreeSet<String>) -> Result<BTreeMap<&'static str, usize>, String> {
    const KINDS: [&str; 9] = [
        "twoCellAnchor", "oneCellAnchor", "absoluteAnchor", "cfRule", "dataValidation", "comment", "mergeCell",
        "hyperlink", "tablePart",
    ];
    let mut out = BTreeMap::new();
    for path in parts {
        let family = ["xl/media/", "xl/charts/chart", "xl/drawings/drawing", "xl/tables/", "xl/comments"]
            .into_iter()
            .find(|f| path.starts_with(f));
        if let Some(family) = family {
            *out.entry(family).or_default() += 1;
        }
        if !(path.ends_with(".xml") && (path.starts_with("xl/worksheets/") || path.starts_with("xl/drawings/") || path.contains("comment"))) {
            continue;
        }
        let doc = work.doc(path)?;
        let mut all = Vec::new();
        descendants(&doc.root, &mut all);
        for node in all {
            if let Some(kind) = KINDS.iter().find(|k| **k == local(node)) {
                *out.entry(kind).or_default() += 1;
            }
        }
    }
    Ok(out)
}

pub struct Restructured {
    /// Pachetul intermediar.
    pub bytes: Vec<u8>,
    /// Modelul pentru petic: aceleași id-uri ca la recitirea intermediarului, completat cu ce e
    /// în afara grilei.
    pub model: SheetWorkbook,
}

pub enum Step {
    Done(Box<Restructured>),
    /// Un element pe care nu îl putem muta sigur.
    Unsupported(String),
    Refused { reason: &'static str, detail: String },
}

fn write_bytes(work: &mut Work, removed: &BTreeSet<String>) -> Result<Vec<u8>, String> {
    crate::xlsx_patch_xml::check_prefixes(&work.replaced)?;
    let fail = |e: &dyn std::fmt::Display| format!("pachet intermediar: {e}");
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for i in 0..work.pkg.names.len() {
        let name = work.pkg.names[i].clone();
        if removed.contains(&name) {
            continue;
        }
        match work.replaced.get(&name) {
            Some(data) => {
                writer.start_file(&name, options).map_err(|e| fail(&e))?;
                writer.write_all(data).map_err(|e| fail(&e))?;
            }
            None => {
                let entry = work.pkg.archive.by_index_raw(i).map_err(|e| fail(&e))?;
                writer.raw_copy_file(entry).map_err(|e| fail(&e))?;
            }
        }
    }
    for name in &work.added {
        writer.start_file(name, options).map_err(|e| fail(&e))?;
        writer.write_all(&work.replaced[name]).map_err(|e| fail(&e))?;
    }
    Ok(writer.finish().map_err(|e| fail(&e))?.into_inner())
}

/// `order[i]` = foaia i din model: `Ok(poziția veche)` sau `Err(a câta foaie nouă)`.
fn rewrite_package(
    pkg: &mut Package,
    original: &str,
    changes: &Changes,
    order: &[Result<usize, usize>],
    model: &SheetWorkbook,
) -> Result<Vec<u8>, String> {
    let mut work = Work { pkg, replaced: HashMap::new(), added: Vec::new() };
    let before = work.reachable()?;
    let file = std::fs::File::open(original).map_err(|e| e.to_string())?;
    let mut archive = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
    let paths: Vec<String> = xlsx_ops::sheet_part_paths(&mut archive)
        .into_iter()
        .collect::<Option<_>>()
        .ok_or("foaie fără fișier")?;
    if paths.len() != changes.sheets.len() || paths.iter().collect::<HashSet<_>>().len() != paths.len() {
        return Err("foile nu au fișiere distincte".into());
    }

    // Ce pleacă odată cu foile șterse.
    let mut leaving = BTreeSet::new();
    let mut workbook_rels = Vec::new();
    let mut lost = Vec::new();
    for (i, change) in changes.sheets.iter().enumerate().filter(|(_, c)| c.removed) {
        workbook_rels.extend(work.rels("xl/workbook.xml")?.into_iter().filter(|r| r.2 == paths[i]).map(|r| r.0));
        let mut queue = vec![paths[i].clone()];
        while let Some(path) = queue.pop() {
            if !leaving.insert(path.clone()) {
                continue;
            }
            for (_, kind, target) in work.rels(&path)? {
                if ["/pivotTable", "/slicer", "/timeline"].iter().any(|k| kind.ends_with(k)) {
                    return Err(format!("foaia {} are un pivot sau un filtru vizual", change.name));
                }
                if kind.ends_with("/table") {
                    let doc = work.doc(&target)?;
                    lost.extend(doc.attr(&doc.root, "displayName").map(|n| n.to_lowercase()));
                }
                if work.has(&target) {
                    queue.push(target);
                }
            }
        }
    }

    // Tabelele înaintea foilor: ele spun ce antete noi trebuie puse în celule.
    let mut tables = Tables { lost, ..Tables::default() };
    let mut sheet_parts = Vec::new();
    for (i, change) in changes.sheets.iter().enumerate() {
        if change.removed {
            continue;
        }
        let rels = work.rels(&paths[i])?;
        for (id, kind, target) in &rels {
            if kind.ends_with("/table") {
                move_table(&mut work, changes, i, id, target, &mut tables)?;
            } else if kind.ends_with("/pivotTable") {
                move_pivot(&mut work, changes, i, target)?;
            } else if !change.ops.is_empty() {
                let known = [
                    "/drawing", "/vmlDrawing", "/comments", "/threadedComment", "/hyperlink", "/printerSettings",
                    "/image", "/queryTable", "/customProperty",
                ];
                if !known.iter().any(|k| kind.ends_with(k)) {
                    return Err(format!("foaia are o parte pe care nu știm să o mutăm: {kind}"));
                }
            }
        }
        sheet_parts.push((i, rels));
    }

    let mut removed_objects: BTreeMap<&'static str, usize> = BTreeMap::new();
    let no_headers = BTreeMap::new();
    for (i, rels) in &sheet_parts {
        let i = *i;
        let home = Home { changes, sheet: i, rules_gone: Default::default() };
        let path = &paths[i];
        let doc = work.doc(path)?;
        if local(&doc.root) != "worksheet" {
            if !home.ops().is_empty() {
                return Err("rânduri mutate pe o foaie care nu are celule".into());
            }
            continue;
        }
        let dropped: HashSet<String> =
            tables.all.iter().filter(|t| t.sheet == i && t.deleted).map(|t| t.rel.clone()).collect();
        let mut outcome = SheetOutcome::default();
        let headers = tables.headers.get(&i).unwrap_or(&no_headers);
        let xml = part::worksheet(&home, &doc, headers, &dropped, &mut outcome)?;
        work.put_root(path, &doc, xml)?;
        let (old, new) = (part::Geometry::of(&doc), part::Geometry::of(&work.doc(path)?));
        work.drop_rels(path, &outcome.drop_rels)?;
        for (kind, n) in outcome.removed {
            *removed_objects.entry(kind).or_default() += n;
        }
        removed_objects.insert("tablePart", removed_objects.get("tablePart").copied().unwrap_or(0) + dropped.len());

        for (_, kind, target) in rels {
            if kind.ends_with("/drawing") {
                let doc = work.doc(target)?;
                let xml = part::drawing(&home, &doc, &old, &new)?;
                work.put_root(target, &doc, xml)?;
            } else if home.ops().is_empty() {
                continue;
            } else if kind.ends_with("/comments") || kind.ends_with("/threadedComment") {
                let doc = work.doc(target)?;
                let mut gone = 0;
                let xml = part::comments(&home, &doc, &mut gone)?;
                work.put_root(target, &doc, xml)?;
                // Notele în fir se numără separat: aceeași celulă are și nota clasică.
                if kind.ends_with("/comments") {
                    *removed_objects.entry("comment").or_default() += gone;
                }
            } else if kind.ends_with("/vmlDrawing") {
                let data = work.read(target)?;
                let text = std::str::from_utf8(&data).map_err(|_| "VML care nu e UTF-8")?;
                if let Some(new) = part::vml(&home, text)? {
                    work.put(target, new.into_bytes());
                }
            }
        }
    }

    let charts: Vec<String> = before
        .iter()
        .filter(|p| p.starts_with("xl/charts/") && p.ends_with(".xml") && !leaving.contains(*p))
        .cloned()
        .collect();
    for path in &charts {
        move_chart(&mut work, changes, path)?;
    }
    for path in before.iter().filter(|p| p.starts_with("xl/pivotCache/pivotCacheDefinition")) {
        move_pivot_source(&mut work, changes, path)?;
    }

    let new_count = order.iter().filter(|e| e.is_err()).count();
    let new_sheets = add_sheets(&mut work, new_count)?;
    move_workbook(&mut work, changes, order, model, &new_sheets)?;

    for (id, kind, _) in work.rels("xl/workbook.xml")? {
        if kind.ends_with("/calcChain") {
            workbook_rels.push(id);
        }
    }
    work.drop_rels("xl/workbook.xml", &workbook_rels)?;
    for table in tables.all.iter().filter(|t| t.deleted) {
        leaving.insert(table.path.clone());
    }

    let after = work.reachable()?;
    let removed: BTreeSet<String> = before.difference(&after).cloned().collect();
    // Numai ce am scos cu intenție are voie să dispară din pachet.
    if let Some(lost_part) = removed.iter().find(|p| !leaving.contains(*p) && !p.ends_with("calcChain.xml")) {
        return Err(format!("o parte ar rămâne nelegată: {lost_part}"));
    }
    check_lost(&mut work, &after, &tables.lost)?;

    let mut gone = removed.clone();
    gone.extend(removed.iter().map(|p| rels_path(p)).filter(|p| work.has(p)));
    content_types(&mut work, &gone, &new_sheets)?;

    // Numărătoarea: nimic în minus în afară de ce s-a șters explicit.
    let kept: BTreeSet<String> = before.difference(&removed).cloned().collect();
    let was = {
        let replaced = std::mem::take(&mut work.replaced);
        let was = census(&mut work, &kept);
        work.replaced = replaced;
        was?
    };
    let now = census(&mut work, &after)?;
    for (kind, count) in was {
        let allowed = removed_objects.get(kind).copied().unwrap_or(0);
        if now.get(kind).copied().unwrap_or(0) + allowed < count {
            return Err(format!("s-ar pierde obiecte ({kind})"));
        }
    }
    write_bytes(&mut work, &gone)
}

fn same_value(a: &Option<Value>, b: &Option<Value>) -> bool {
    match (a, b) {
        (Some(Value::Number(a)), Some(Value::Number(b))) => a.as_f64() == b.as_f64(),
        _ => a == b,
    }
}

/// Celulele citite din original, mutate aici independent de XML, sunt cele citite din intermediar.
fn check_cells(
    original: &str,
    candidate: &str,
    changes: &Changes,
    order: &[Result<usize, usize>],
    headers: &[BTreeSet<String>],
) -> Result<(), String> {
    let before = read_all(original)?;
    let after = read_all(candidate)?;
    if after.sheets.len() != order.len() || before.sheets.len() != changes.sheets.len() {
        return Err("alt număr de foi".into());
    }
    for (at, entry) in order.iter().enumerate() {
        let sheet = &after.sheets[at];
        let Ok(old) = *entry else {
            if !sheet.cells.is_empty() {
                return Err("foaia nouă nu e goală".into());
            }
            continue;
        };
        let ops = &changes.sheets[old].ops;
        let fail = |what: &str, at_cell: Key| Err(format!("foaia {}: {what} în {}", at + 1, cell_name(at_cell)));
        let mut seen = HashSet::new();
        for (key, cell) in &before.sheets[old].cells {
            let (r, c) = parse_key(key)?;
            let (Some(r), Some(c)) = (map_point(ops, Axis::Row, r), map_point(ops, Axis::Col, u32::from(c))) else {
                continue;
            };
            let new_key = format!("{r},{c}");
            let empty = SheetCellData {
                raw: String::new(),
                value: None,
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            };
            let got = sheet.cells.get(&new_key).unwrap_or(&empty);
            seen.insert(new_key);
            let mut raw = cell.raw.clone();
            let formula = !cell.is_text && cell.raw.starts_with('=');
            if formula {
                if let Some(moved) = changes.rewrite(&cell.raw[1..], Some(old), false)? {
                    raw = format!("={moved}");
                }
            }
            if got.raw != raw || got.is_text != cell.is_text {
                return fail("alt conținut", (r, c as u16));
            }
            if !formula && !same_value(&got.value, &cell.value) {
                return fail("altă valoare", (r, c as u16));
            }
            let plain = |s: &Option<crate::xlsx_ops::SheetCellStyle>| {
                let mut s = s.clone().unwrap_or_default();
                s.num_fmt = None;
                s
            };
            if plain(&got.style) != plain(&cell.style) {
                return fail("alt stil", (r, c as u16));
            }
        }
        if let Some((key, _)) = sheet
            .cells
            .iter()
            .find(|(k, c)| !seen.contains(*k) && !headers[at].contains(*k) && !c.raw.is_empty())
        {
            return Err(format!("foaia {}: celulă apărută în {key}", at + 1));
        }
    }
    Ok(())
}

fn chart_refs_after(chart: &SheetChart, changes: &Changes, own: usize) -> Option<SheetChart> {
    let range = |r: &crate::xlsx_ops::SheetCellRangeRef| {
        let Some(i) = changes.find(&r.sheet) else { return Some(r.clone()) };
        let sheet = &changes.sheets[i];
        if sheet.removed {
            return None;
        }
        let rect = map_rect(&sheet.ops, (r.min_row, r.min_col, r.max_row, r.max_col))?;
        let mut out = r.clone();
        (out.min_row, out.min_col, out.max_row, out.max_col) = rect;
        if let Some(name) = &sheet.new_name {
            out.sheet = name.clone();
        }
        Some(out)
    };
    let mut out = chart.clone();
    out.series = chart
        .series
        .iter()
        .filter_map(|s| {
            let values_ref = range(&s.values_ref)?;
            Some(crate::xlsx_ops::SheetChartSeries { name_ref: s.name_ref.as_ref().and_then(range), values_ref })
        })
        .collect();
    if out.series.is_empty() {
        return None;
    }
    out.categories_ref = chart.categories_ref.as_ref().and_then(range);
    // Ancora, ca în aplicație.
    for op in &changes.sheets[own].ops {
        let (at, max) = match op.axis {
            Axis::Row => (out.anchor.row, MAX_ROWS),
            Axis::Col => (u32::from(out.anchor.col), MAX_COLS),
        };
        let new = op.point(at).unwrap_or(if op.insert { max - 1 } else { op.index });
        match op.axis {
            Axis::Row => out.anchor.row = new,
            Axis::Col => out.anchor.col = new as u16,
        }
    }
    Some(out)
}

fn chart_value(chart: &SheetChart) -> Value {
    let mut value = serde_json::to_value(chart).unwrap_or_default();
    if let Some(map) = value.as_object_mut() {
        map.remove("id");
    }
    value
}

/// Graficele din model, aduse în coordonatele și `id`-urile intermediarului. Ce n-a atins omul
/// (câmp cu câmp) ia forma din intermediar, deci peticul vede doar schimbările lui.
/// `ids`: `id`-ul de la deschidere -> cel din intermediar (aceeași parte din pachet).
fn move_charts(
    model: &[SheetChart],
    base: &[SheetChart],
    now: &[SheetChart],
    ids: &HashMap<String, String>,
    changes: &Changes,
    own: usize,
) -> Result<Vec<SheetChart>, String> {
    let read_now = |id: &str| ids.get(id).and_then(|new| now.iter().find(|c| &c.id == new));
    let mut out = Vec::new();
    for mine in model {
        let Some(was) = base.iter().find(|b| b.id == mine.id) else {
            out.push(mine.clone());
            continue;
        };
        let moved = chart_refs_after(was, changes, own).map(|c| chart_value(&c));
        let (mine_value, was_value) = (chart_value(mine), chart_value(was));
        let untouched = |key: &str| {
            mine_value[key] == was_value[key] || moved.as_ref().is_some_and(|m| mine_value[key] == m[key])
        };
        let keys: BTreeSet<String> = [&mine_value, &was_value]
            .iter()
            .filter_map(|v| v.as_object())
            .flat_map(|o| o.keys().cloned())
            .collect();
        let Some(read) = read_now(&mine.id) else {
            // Mutarea l-a lăsat fără date (#REF!): rămâne în fișier cum e, dacă omul nu l-a schimbat.
            if keys.iter().all(|k| untouched(k)) {
                continue;
            }
            return Err("grafic schimbat pe care mutarea l-a lăsat fără date".into());
        };
        let read_value = chart_value(read);
        let mut merged = serde_json::Map::new();
        for key in &keys {
            let value = if untouched(key) { &read_value[key] } else { &mine_value[key] };
            if !value.is_null() {
                merged.insert(key.clone(), value.clone());
            }
        }
        merged.insert("id".into(), Value::String(read.id.clone()));
        out.push(serde_json::from_value(Value::Object(merged)).map_err(|e| format!("grafic: {e}"))?);
    }
    for was in base.iter().filter(|b| !model.iter().any(|m| m.id == b.id)) {
        match (read_now(&was.id), chart_refs_after(was, changes, own)) {
            // Aplicația l-a scos pentru că i-au dispărut datele: nu e o ștergere cerută de om.
            (Some(read), None) => out.push(read.clone()),
            (None, Some(_)) => return Err("grafic șters pe care mutarea l-a lăsat fără date".into()),
            _ => {}
        }
    }
    Ok(out)
}

/// Modelul completat pentru petic, față de recitirea intermediarului.
fn adapt_model(
    model: &mut SheetWorkbook,
    base: &SheetWorkbook,
    moved: &SheetWorkbook,
    changes: &Changes,
    order: &[Result<usize, usize>],
    ids: &HashMap<String, String>,
) -> Result<(), String> {
    for (at, sheet) in model.sheets.iter_mut().enumerate() {
        let now: &SheetTabData = &moved.sheets[at];
        sheet.id = now.id.clone();
        sheet.structure_edited = false;
        let Ok(old) = order[at] else { continue };
        let was = &base.sheets[old];
        sheet.unreadable = now.unreadable;
        let ops = &changes.sheets[old].ops;
        let charts = move_charts(
            sheet.charts.as_deref().unwrap_or_default(),
            was.charts.as_deref().unwrap_or_default(),
            now.charts.as_deref().unwrap_or_default(),
            ids,
            changes,
            old,
        )?;
        sheet.charts = (!charts.is_empty()).then_some(charts);
        if ops.is_empty() {
            continue;
        }
        let source_row = |r: u32| source_point(ops, Axis::Row, r);
        let source_col = |c: u16| source_point(ops, Axis::Col, u32::from(c)).map(|c| c as u16);

        // O celulă lipsă din model e ștearsă de om doar dacă o vedea și la deschidere, și acum.
        for (key, cell) in &now.cells {
            if sheet.cells.contains_key(key) {
                continue;
            }
            let Ok((r, c)) = parse_key(key) else { continue };
            let seen = r < GRID_ROWS
                && c < GRID_COLS
                && source_row(r).zip(source_col(c)).is_some_and(|(r0, c0)| {
                    r0 < GRID_ROWS && c0 < GRID_COLS && was.cells.contains_key(&format!("{r0},{c0}"))
                });
            if !seen {
                sheet.cells.insert(key.clone(), cell.clone());
            }
        }
        for (&col, &px) in now.col_widths.iter().flatten() {
            let widths = sheet.col_widths.get_or_insert_with(HashMap::new);
            let seen = col < GRID_COLS
                && source_col(col).is_some_and(|c| c < GRID_COLS && was.col_widths.as_ref().is_some_and(|w| w.contains_key(&c)));
            if !seen {
                widths.entry(col).or_insert(px);
            }
        }
        for (&row, &px) in now.row_heights.iter().flatten() {
            let heights = sheet.row_heights.get_or_insert_with(HashMap::new);
            let seen = row < GRID_ROWS
                && source_row(row).is_some_and(|r| r < GRID_ROWS && was.row_heights.as_ref().is_some_and(|h| h.contains_key(&r)));
            if !seen {
                heights.entry(row).or_insert(px);
            }
        }
        // Unirile care încep în afara grilei (acum sau la deschidere) rămân; cele tăiate de grilă, întregi.
        let merges = sheet.merges.get_or_insert_with(Vec::new);
        let have: HashSet<Rect> =
            merges.iter().map(|m| (m.start_row, m.start_col, m.end_row, m.end_col)).collect();
        let mut starts: HashMap<Key, usize> =
            merges.iter().enumerate().map(|(i, m)| ((m.start_row, m.start_col), i)).collect();
        for m in now.merges.iter().flatten() {
            if have.contains(&(m.start_row, m.start_col, m.end_row, m.end_col)) {
                continue;
            }
            let hidden = m.start_row >= GRID_ROWS
                || m.start_col >= GRID_COLS
                || source_row(m.start_row).is_some_and(|r| r >= GRID_ROWS)
                || source_col(m.start_col).is_some_and(|c| c >= GRID_COLS);
            match starts.get(&(m.start_row, m.start_col)) {
                Some(&i) => {
                    let mine = &mut merges[i];
                    let clamped = mine.end_row == m.end_row.min(GRID_ROWS - 1) && mine.end_col == m.end_col.min(GRID_COLS - 1);
                    if clamped {
                        *mine = m.clone();
                    }
                }
                None if hidden => {
                    starts.insert((m.start_row, m.start_col), merges.len());
                    merges.push(m.clone());
                }
                None => {}
            }
        }
    }
    Ok(())
}

pub fn restructure(
    pkg: &mut Package,
    original: &str,
    base: &SheetWorkbook,
    mut model: SheetWorkbook,
    ops: &HashMap<String, Vec<Op>>,
    temp: &std::path::Path,
) -> Result<Step, String> {
    let refused = |detail: String| Ok(Step::Unsupported(detail));
    if model.sheets.iter().any(|s| s.structure_edited && !ops.contains_key(&s.id)) {
        return Ok(Step::Refused { reason: "structure", detail: "structură fără lista operațiilor".into() });
    }
    let changes = match changes_of(base, &model, ops) {
        Ok(c) => c,
        Err(detail) => return refused(detail),
    };
    if base.sheets.iter().zip(&changes.sheets).any(|(s, c)| s.unreadable && !c.ops.is_empty()) {
        return refused("foaie necitită".into());
    }
    let mut new_count = 0;
    let order: Vec<Result<usize, usize>> = model
        .sheets
        .iter()
        .map(|s| {
            base.sheets.iter().position(|b| b.id == s.id).ok_or_else(|| {
                new_count += 1;
                new_count - 1
            })
        })
        .collect();
    let bytes = match rewrite_package(pkg, original, &changes, &order, &model) {
        Ok(b) => b,
        Err(detail) => return refused(detail),
    };
    std::fs::write(temp, &bytes).map_err(|e| format!("Nu am putut scrie fișierul Excel: {e}"))?;
    let candidate = temp.to_string_lossy().into_owned();

    // Celulele de antet puse de noi pentru coloanele noi de tabel.
    let moved = xlsx_ops::xlsx_read(&candidate)?;
    if moved.sheets.len() != order.len() {
        return refused("alt număr de foi după mutare".into());
    }
    let headers: Vec<BTreeSet<String>> = order
        .iter()
        .enumerate()
        .map(|(at, entry)| {
            let Ok(old) = *entry else { return BTreeSet::new() };
            let ops = &changes.sheets[old].ops;
            moved.sheets[at]
                .cells
                .keys()
                .filter(|k| {
                    parse_key(k).is_ok_and(|(r, c)| {
                        source_point(ops, Axis::Row, r).is_none() || source_point(ops, Axis::Col, u32::from(c)).is_none()
                    })
                })
                .cloned()
                .collect()
        })
        .collect();
    if let Err(detail) = check_cells(original, &candidate, &changes, &order, &headers) {
        return Ok(Step::Refused { reason: "verify-failed", detail });
    }
    let places = xlsx_ops::chart_places(original)?;
    let after = xlsx_ops::chart_places(&candidate)?;
    let ids: HashMap<String, String> = places
        .iter()
        .filter_map(|p| Some((p.id.clone(), after.iter().find(|a| a.chart == p.chart)?.id.clone())))
        .collect();
    if let Err(detail) = adapt_model(&mut model, base, &moved, &changes, &order, &ids) {
        return Ok(Step::Refused { reason: "charts", detail });
    }
    Ok(Step::Done(Box::new(Restructured { bytes, model })))
}
