//! `xlsx pivot`: scrie tabelele pivot adevărate (cache, înregistrări, tabel, relații) într-un .xlsx care
//! are deja celulele, și le scoate pe cele înlocuite. Calculul e făcut în aplicație; aici doar XML-ul.

use crate::fs_retry::{rename_with_retry, temp_sibling};
use crate::xlsx_ops::{parse_rels_xml, resolve_zip_rel_path};
use crate::xlsx_patch::{main_prefix, Package};
use crate::xlsx_patch_xml::{escape_attr, open_tag, set_attr, Doc, Edit};
use crate::xlsx_restruct::rels_path;
use serde::{Deserialize, Serialize};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;
use std::fs;
use std::io::Write as _;
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
const DECL: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

#[derive(Debug, Default, Deserialize)]
pub struct Job {
    #[serde(default)]
    add: Vec<Spec>,
    #[serde(default)]
    remove: Vec<String>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct Spec {
    sheet: String,
    name: String,
    location: Location,
    source: Source,
    cache_fields: Vec<CacheField>,
    records: Vec<Vec<Record>>,
    pivot_fields: Vec<PivotField>,
    row_fields: Vec<i64>,
    col_fields: Vec<i64>,
    page_fields: Vec<PageField>,
    data_fields: Vec<DataField>,
    row_items: Vec<AxisItem>,
    col_items: Vec<AxisItem>,
    row_grand: bool,
    col_grand: bool,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct Location {
    #[serde(rename = "ref")]
    area: String,
    first_header_row: u32,
    first_data_row: u32,
    first_data_col: u32,
    page_count: u32,
}

#[derive(Debug, Deserialize)]
struct Source {
    sheet: String,
    #[serde(rename = "ref")]
    area: String,
}

/// (element XML, valoare)
type Value = (String, String);

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct CacheField {
    name: String,
    num_fmt_id: u32,
    shared: Option<BTreeMap<String, String>>,
    items: Option<Vec<Value>>,
    par: Option<u32>,
    group: Option<Group>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct Group {
    base: u32,
    by: String,
    start_date: String,
    end_date: String,
    items: Vec<String>,
}

#[derive(Debug, Deserialize)]
#[serde(untagged)]
enum Record {
    Index(u32),
    Inline(Value),
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct PivotField {
    axis: Option<String>,
    #[serde(default)]
    data: bool,
    items: Option<Vec<Item>>,
    #[serde(default)]
    no_subtotal: bool,
    #[serde(default)]
    multi: bool,
    sort_type: Option<String>,
    sort_ref: Option<u32>,
}

#[derive(Debug, Deserialize)]
struct Item {
    x: u32,
    #[serde(default)]
    h: bool,
    n: Option<String>,
}

#[derive(Debug, Deserialize)]
struct PageField {
    fld: u32,
    item: Option<u32>,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct DataField {
    name: String,
    fld: u32,
    subtotal: Option<String>,
    show_data_as: Option<String>,
    num_fmt_id: Option<u32>,
}

#[derive(Debug, Deserialize)]
struct AxisItem {
    t: Option<String>,
    #[serde(default)]
    r: u32,
    i: Option<u32>,
    x: Vec<u32>,
}

#[derive(Debug, Serialize)]
pub struct PivotOutcome {
    added: usize,
    removed: usize,
}

// ---------------------------------------------------------------- XML-ul părților

fn attr(out: &mut String, name: &str, value: &str) {
    let _ = write!(out, " {name}=\"{}\"", escape_attr(value));
}

fn value_element(out: &mut String, (tag, value): &Value) -> Result<(), String> {
    match tag.as_str() {
        "m" => out.push_str("<m/>"),
        "s" | "n" | "d" | "b" | "e" => {
            let _ = write!(out, "<{tag} v=\"{}\"/>", escape_attr(value));
        }
        _ => return Err("valoare necunoscută în cache".into()),
    }
    Ok(())
}

fn cache_definition(spec: &Spec) -> Result<String, String> {
    let mut x = format!("{DECL}<pivotCacheDefinition xmlns=\"{MAIN}\" xmlns:r=\"{RELS}\" r:id=\"rId1\" refreshedBy=\"PatruFoi\" refreshedDate=\"45000\" createdVersion=\"6\" refreshedVersion=\"6\" minRefreshableVersion=\"3\" recordCount=\"{}\">", spec.records.len());
    x.push_str("<cacheSource type=\"worksheet\"><worksheetSource");
    attr(&mut x, "ref", &spec.source.area);
    attr(&mut x, "sheet", &spec.source.sheet);
    let _ = write!(x, "/></cacheSource><cacheFields count=\"{}\">", spec.cache_fields.len());
    for field in &spec.cache_fields {
        x.push_str("<cacheField");
        attr(&mut x, "name", &field.name);
        let _ = write!(x, " numFmtId=\"{}\"", field.num_fmt_id);
        if let Some(group) = &field.group {
            let _ = write!(x, " databaseField=\"0\"><fieldGroup base=\"{}\"><rangePr", group.base);
            attr(&mut x, "groupBy", &group.by);
            attr(&mut x, "startDate", &group.start_date);
            attr(&mut x, "endDate", &group.end_date);
            let _ = write!(x, "/><groupItems count=\"{}\">", group.items.len());
            for item in &group.items {
                x.push_str("<s");
                attr(&mut x, "v", item);
                x.push_str("/>");
            }
            x.push_str("</groupItems></fieldGroup></cacheField>");
            continue;
        }
        x.push_str("><sharedItems");
        for (name, value) in field.shared.iter().flatten() {
            if !name.chars().all(|c| c.is_ascii_alphabetic()) {
                return Err("atribut necunoscut în cache".into());
            }
            attr(&mut x, name, value);
        }
        match &field.items {
            Some(items) => {
                let _ = write!(x, " count=\"{}\">", items.len());
                for item in items {
                    value_element(&mut x, item)?;
                }
                x.push_str("</sharedItems>");
            }
            None => x.push_str("/>"),
        }
        if let Some(par) = field.par {
            let _ = write!(x, "<fieldGroup par=\"{par}\"/>");
        }
        x.push_str("</cacheField>");
    }
    x.push_str("</cacheFields></pivotCacheDefinition>");
    Ok(x)
}

fn cache_records(spec: &Spec) -> Result<String, String> {
    let mut x = format!("{DECL}<pivotCacheRecords xmlns=\"{MAIN}\" xmlns:r=\"{RELS}\" count=\"{}\">", spec.records.len());
    for record in &spec.records {
        x.push_str("<r>");
        for value in record {
            match value {
                Record::Index(i) => {
                    let _ = write!(x, "<x v=\"{i}\"/>");
                }
                Record::Inline(v) => value_element(&mut x, v)?,
            }
        }
        x.push_str("</r>");
    }
    x.push_str("</pivotCacheRecords>");
    Ok(x)
}

fn axis_items(out: &mut String, tag: &str, items: &[AxisItem]) {
    if items.is_empty() {
        return;
    }
    let _ = write!(out, "<{tag} count=\"{}\">", items.len());
    for item in items {
        out.push_str("<i");
        if let Some(t) = &item.t {
            attr(out, "t", t);
        }
        if item.r > 0 {
            let _ = write!(out, " r=\"{}\"", item.r);
        }
        if let Some(i) = item.i {
            let _ = write!(out, " i=\"{i}\"");
        }
        if item.x.is_empty() {
            out.push_str("/>");
            continue;
        }
        out.push('>');
        for &v in &item.x {
            if v == 0 {
                out.push_str("<x/>");
            } else {
                let _ = write!(out, "<x v=\"{v}\"/>");
            }
        }
        out.push_str("</i>");
    }
    let _ = write!(out, "</{tag}>");
}

fn field_list(out: &mut String, tag: &str, fields: &[i64]) {
    if fields.is_empty() {
        return;
    }
    let _ = write!(out, "<{tag} count=\"{}\">", fields.len());
    for f in fields {
        let _ = write!(out, "<field x=\"{f}\"/>");
    }
    let _ = write!(out, "</{tag}>");
}

fn pivot_table(spec: &Spec, cache_id: u32) -> String {
    let mut x = format!("{DECL}<pivotTableDefinition xmlns=\"{MAIN}\"");
    attr(&mut x, "name", &spec.name);
    let _ = write!(x, " cacheId=\"{cache_id}\" applyNumberFormats=\"0\" applyBorderFormats=\"0\" applyFontFormats=\"0\" applyPatternFormats=\"0\" applyAlignmentFormats=\"0\" applyWidthHeightFormats=\"0\" dataCaption=\"Valori\" grandTotalCaption=\"Total general\" updatedVersion=\"6\" minRefreshableVersion=\"3\" useAutoFormatting=\"0\"");
    // În OOXML „rowGrandTotals” e rândul de total de jos, „colGrandTotals” coloana din dreapta.
    if !spec.row_grand {
        x.push_str(" rowGrandTotals=\"0\"");
    }
    if !spec.col_grand {
        x.push_str(" colGrandTotals=\"0\"");
    }
    x.push_str(" itemPrintTitles=\"1\" createdVersion=\"6\" indent=\"0\" compact=\"0\" outline=\"1\" outlineData=\"1\" compactData=\"0\" multipleFieldFilters=\"0\">");
    let location = &spec.location;
    x.push_str("<location");
    attr(&mut x, "ref", &location.area);
    let _ = write!(
        x,
        " firstHeaderRow=\"{}\" firstDataRow=\"{}\" firstDataCol=\"{}\"",
        location.first_header_row, location.first_data_row, location.first_data_col
    );
    if location.page_count > 0 {
        let _ = write!(x, " rowPageCount=\"{}\" colPageCount=\"1\"", location.page_count);
    }
    let _ = write!(x, "/><pivotFields count=\"{}\">", spec.pivot_fields.len());
    for (index, field) in spec.pivot_fields.iter().enumerate() {
        x.push_str("<pivotField");
        if let Some(axis) = &field.axis {
            let name = match axis.as_str() {
                "row" => "axisRow",
                "col" => "axisCol",
                _ => "axisPage",
            };
            attr(&mut x, "axis", name);
        }
        if field.data {
            x.push_str(" dataField=\"1\"");
        }
        x.push_str(" compact=\"0\"");
        let num_fmt = spec.cache_fields.get(index).map_or(0, |f| f.num_fmt_id);
        if num_fmt > 0 {
            let _ = write!(x, " numFmtId=\"{num_fmt}\"");
        }
        if field.multi {
            x.push_str(" multipleItemSelectionAllowed=\"1\"");
        }
        x.push_str(" showAll=\"0\"");
        if let Some(sort) = &field.sort_type {
            attr(&mut x, "sortType", sort);
        }
        if field.no_subtotal {
            x.push_str(" defaultSubtotal=\"0\"");
        }
        let Some(items) = &field.items else {
            x.push_str("/>");
            continue;
        };
        let default = !field.no_subtotal;
        let _ = write!(x, "><items count=\"{}\">", items.len() + usize::from(default));
        for item in items {
            x.push_str("<item");
            if let Some(n) = &item.n {
                attr(&mut x, "n", n);
            }
            if item.h {
                x.push_str(" h=\"1\"");
            }
            let _ = write!(x, " x=\"{}\"/>", item.x);
        }
        if default {
            x.push_str("<item t=\"default\"/>");
        }
        x.push_str("</items>");
        if let Some(value) = field.sort_ref {
            let _ = write!(x, "<autoSortScope><pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><references count=\"1\"><reference field=\"4294967294\" count=\"1\" selected=\"0\"><x v=\"{value}\"/></reference></references></pivotArea></autoSortScope>");
        }
        x.push_str("</pivotField>");
    }
    x.push_str("</pivotFields>");
    field_list(&mut x, "rowFields", &spec.row_fields);
    axis_items(&mut x, "rowItems", &spec.row_items);
    field_list(&mut x, "colFields", &spec.col_fields);
    axis_items(&mut x, "colItems", &spec.col_items);
    if !spec.page_fields.is_empty() {
        let _ = write!(x, "<pageFields count=\"{}\">", spec.page_fields.len());
        for page in &spec.page_fields {
            let _ = write!(x, "<pageField fld=\"{}\"", page.fld);
            if let Some(item) = page.item {
                let _ = write!(x, " item=\"{item}\"");
            }
            x.push_str(" hier=\"-1\"/>");
        }
        x.push_str("</pageFields>");
    }
    if !spec.data_fields.is_empty() {
        let _ = write!(x, "<dataFields count=\"{}\">", spec.data_fields.len());
        for data in &spec.data_fields {
            x.push_str("<dataField");
            attr(&mut x, "name", &data.name);
            let _ = write!(x, " fld=\"{}\"", data.fld);
            if let Some(subtotal) = &data.subtotal {
                attr(&mut x, "subtotal", subtotal);
            }
            if let Some(show) = &data.show_data_as {
                attr(&mut x, "showDataAs", show);
            }
            x.push_str(" baseField=\"0\" baseItem=\"0\"");
            if let Some(id) = data.num_fmt_id {
                let _ = write!(x, " numFmtId=\"{id}\"");
            }
            x.push_str("/>");
        }
        x.push_str("</dataFields>");
    }
    x.push_str("<pivotTableStyleInfo name=\"PivotStyleLight16\" showRowHeaders=\"1\" showColHeaders=\"1\" showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/>");
    // Fără rândul suplimentar „Valori” de deasupra antetelor.
    x.push_str("<extLst><ext uri=\"{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:pivotTableDefinition hideValuesRow=\"1\"/></ext></extLst></pivotTableDefinition>");
    x
}

// ---------------------------------------------------------------- pachetul

/// Părțile schimbate, peste arhiva de intrare.
struct Parts {
    pkg: Package,
    changed: HashMap<String, Vec<u8>>,
    added: Vec<String>,
    removed: HashSet<String>,
}

impl Parts {
    fn has(&self, name: &str) -> bool {
        !self.removed.contains(name) && (self.changed.contains_key(name) || self.pkg.has(name))
    }

    fn text(&mut self, name: &str) -> Result<Vec<u8>, String> {
        match self.changed.get(name) {
            Some(data) => Ok(data.clone()),
            None => self.pkg.read(name),
        }
    }

    fn doc(&mut self, name: &str) -> Result<Doc, String> {
        Doc::parse(&self.text(name)?).map_err(|e| format!("{name}: {e}"))
    }

    fn set(&mut self, name: &str, data: Vec<u8>) {
        if !self.pkg.has(name) && !self.changed.contains_key(name) {
            self.added.push(name.to_string());
        }
        self.removed.remove(name);
        self.changed.insert(name.to_string(), data);
    }

    fn remove(&mut self, name: &str) {
        self.changed.remove(name);
        self.added.retain(|n| n != name);
        self.removed.insert(name.to_string());
    }

    /// Un nume de parte liber de forma `prefixN.xml`.
    fn free(&self, prefix: &str) -> (String, u32) {
        (1..)
            .map(|n| (format!("{prefix}{n}.xml"), n))
            .find(|(name, _)| !self.pkg.has(name) && !self.changed.contains_key(name))
            .expect("există mereu un nume liber")
    }

    /// (id, tip, cale) ale relațiilor unei părți.
    fn rels(&mut self, part: &str) -> Result<Vec<(String, String, String)>, String> {
        let path = rels_path(part);
        if !self.has(&path) {
            return Ok(Vec::new());
        }
        let xml = String::from_utf8(self.text(&path)?).map_err(|_| "relații care nu sunt UTF-8")?;
        let dir = part.rsplit_once('/').map_or("", |(d, _)| d);
        Ok(parse_rels_xml(&xml)
            .into_iter()
            .map(|(id, kind, target)| (id, kind, resolve_zip_rel_path(dir, &target)))
            .collect())
    }

    /// Adaugă o relație (ținta, cale absolută în pachet) și îi întoarce id-ul.
    fn add_rel(&mut self, part: &str, kind: &str, target: &str) -> Result<String, String> {
        let path = rels_path(part);
        let taken: HashSet<String> = self.rels(part)?.into_iter().map(|r| r.0).collect();
        let id = (1..).map(|n| format!("rId{n}")).find(|id| !taken.contains(id)).expect("id liber");
        let data = if self.has(&path) {
            self.text(&path)?
        } else {
            format!("{DECL}<Relationships xmlns=\"{PACKAGE_RELS}\"></Relationships>").into_bytes()
        };
        let doc = Doc::parse(&data)?;
        let prefix = doc.root.name.rsplit_once(':').map_or(String::new(), |(p, _)| format!("{p}:"));
        let element = format!(
            "<{prefix}Relationship Id=\"{id}\" Type=\"{RELS}/{kind}\" Target=\"/{}\"/>",
            escape_attr(target)
        );
        let xml = doc.apply(vec![append_child(&doc, &element)])?;
        self.set(&path, xml);
        Ok(id)
    }

    /// Scoate relațiile spre `target`; întoarce id-urile scoase.
    fn drop_rel(&mut self, part: &str, target: &str) -> Result<Vec<String>, String> {
        let ids: Vec<String> = self.rels(part)?.into_iter().filter(|r| r.2 == target).map(|r| r.0).collect();
        if ids.is_empty() {
            return Ok(ids);
        }
        let path = rels_path(part);
        let doc = self.doc(&path)?;
        let edits = doc
            .root
            .children
            .iter()
            .filter(|c| doc.attr(c, "Id").is_some_and(|id| ids.contains(&id)))
            .map(|c| Edit::replace(c, String::new()))
            .collect();
        let xml = doc.apply(edits)?;
        self.set(&path, xml);
        Ok(ids)
    }

    fn content_types(&mut self, add: &[(String, &str)], remove: &HashSet<String>) -> Result<(), String> {
        const PART: &str = "[Content_Types].xml";
        let doc = self.doc(PART)?;
        let prefix = doc.root.name.rsplit_once(':').map_or(String::new(), |(p, _)| format!("{p}:"));
        let mut edits: Vec<Edit> = doc
            .root
            .children
            .iter()
            .filter(|c| {
                doc.attr(c, "PartName").is_some_and(|n| remove.contains(n.trim_start_matches('/')))
            })
            .map(|c| Edit::replace(c, String::new()))
            .collect();
        for (part, kind) in add {
            let element = format!("<{prefix}Override PartName=\"/{part}\" ContentType=\"{TYPE}{kind}+xml\"/>");
            edits.push(Edit::insert(doc.root.inner_end, element));
        }
        let xml = doc.apply(edits)?;
        self.set(PART, xml);
        Ok(())
    }
}

/// Inserarea unui copil la finalul rădăcinii, și când rădăcina e scrisă `<a/>`.
fn append_child(doc: &Doc, element: &str) -> Edit {
    if doc.root.is_empty_tag() {
        let tag = open_tag(doc.start_tag(&doc.root));
        return Edit::replace(&doc.root, format!("{tag}{element}</{}>", doc.root.name));
    }
    Edit::insert(doc.root.inner_end, element.to_string())
}

const WORKBOOK: &str = "xl/workbook.xml";

/// `<pivotCaches>` din registru: adaugă (cacheId, rId) și scoate intrările cu rId-urile din `gone`.
fn edit_caches(parts: &mut Parts, add: &[(u32, String)], gone: &HashSet<String>) -> Result<(), String> {
    let doc = parts.doc(WORKBOOK)?;
    let p = main_prefix(&doc, "workbook")?;
    let entry = |(id, rid): &(u32, String)| {
        format!("<{p}pivotCache cacheId=\"{id}\" xmlns:r=\"{RELS}\" r:id=\"{rid}\"/>")
    };
    let name = format!("{p}pivotCaches");
    let edit = match doc.root.child(&name) {
        Some(node) => {
            let mut inner = String::new();
            let mut left = 0;
            for child in &node.children {
                let tag = doc.start_tag(child);
                if gone.iter().any(|rid| tag.contains(&format!("id=\"{rid}\""))) {
                    continue;
                }
                inner.push_str(doc.raw(child));
                left += 1;
            }
            for new in add {
                inner.push_str(&entry(new));
                left += 1;
            }
            let start = open_tag(doc.start_tag(node));
            let start = if node.children.is_empty() { start } else { set_attr(&start, "count", None) };
            Edit::replace(node, if left == 0 { String::new() } else { format!("{start}{inner}</{name}>") })
        }
        None if add.is_empty() => return Ok(()),
        None => {
            let after = ["smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
            let at = doc
                .root
                .children
                .iter()
                .find(|c| c.name.strip_prefix(&p).is_some_and(|local| after.contains(&local)))
                .map_or(doc.root.inner_end, |c| c.start);
            let inner: String = add.iter().map(entry).collect();
            Edit::insert(at, format!("<{name}>{inner}</{name}>"))
        }
    };
    let xml = doc.apply(vec![edit])?;
    parts.set(WORKBOOK, xml);
    Ok(())
}

/// Foile registrului: nume → parte.
fn sheet_parts(parts: &mut Parts) -> Result<HashMap<String, String>, String> {
    let doc = parts.doc(WORKBOOK)?;
    let p = main_prefix(&doc, "workbook")?;
    let targets: HashMap<String, String> =
        parts.rels(WORKBOOK)?.into_iter().map(|(id, _, target)| (id, target)).collect();
    let sheets = doc.root.child(&format!("{p}sheets")).ok_or("registru fără foi")?;
    let mut out = HashMap::new();
    for sheet in &sheets.children {
        let tag = doc.start_tag(sheet);
        let name = doc.attr(sheet, "name").ok_or("foaie fără nume")?;
        let rid = crate::xlsx_patch_xml::attr_spans(tag)
            .into_iter()
            .find(|a| a.name.ends_with(":id"))
            .map(|a| tag[a.value.0..a.value.1].to_string())
            .ok_or("foaie fără relație")?;
        out.insert(name, targets.get(&rid).ok_or("foaie fără fișier")?.clone());
    }
    Ok(out)
}

fn remove_tables(parts: &mut Parts, tables: &[String]) -> Result<usize, String> {
    let sheets = sheet_parts(parts)?;
    let mut caches: Vec<String> = Vec::new();
    let mut gone_types: HashSet<String> = HashSet::new();
    let mut removed = 0;
    for table in tables {
        if !parts.has(table) {
            return Err(format!("tabelul pivot de scos lipsește: {table}"));
        }
        for (_, kind, target) in parts.rels(table)? {
            if kind.ends_with("/pivotCacheDefinition") {
                caches.push(target);
            }
        }
        for sheet in sheets.values() {
            parts.drop_rel(sheet, table)?;
        }
        parts.remove(&rels_path(table));
        parts.remove(table);
        gone_types.insert(table.clone());
        removed += 1;
    }
    // Cache-ul pleacă doar când nu-l mai folosește niciun alt tabel.
    let mut used: HashSet<String> = HashSet::new();
    let others: Vec<String> = parts
        .pkg
        .names
        .iter()
        .filter(|n| n.starts_with("xl/pivotTables/") && n.ends_with(".xml") && !n.contains("/_rels/"))
        .cloned()
        .collect();
    for other in others {
        if parts.has(&other) {
            used.extend(parts.rels(&other)?.into_iter().map(|r| r.2));
        }
    }
    let mut gone_ids = HashSet::new();
    for cache in caches.into_iter().collect::<HashSet<_>>() {
        if used.contains(&cache) {
            continue;
        }
        for (_, kind, target) in parts.rels(&cache)? {
            if kind.ends_with("/pivotCacheRecords") {
                parts.remove(&target);
                gone_types.insert(target);
            }
        }
        gone_ids.extend(parts.drop_rel(WORKBOOK, &cache)?);
        parts.remove(&rels_path(&cache));
        parts.remove(&cache);
        gone_types.insert(cache);
    }
    if !gone_ids.is_empty() {
        edit_caches(parts, &[], &gone_ids)?;
    }
    parts.content_types(&[], &gone_types)?;
    Ok(removed)
}

fn next_cache_id(parts: &mut Parts) -> Result<u32, String> {
    let doc = parts.doc(WORKBOOK)?;
    let p = main_prefix(&doc, "workbook")?;
    Ok(doc
        .root
        .child(&format!("{p}pivotCaches"))
        .into_iter()
        .flat_map(|n| &n.children)
        .filter_map(|c| doc.attr(c, "cacheId")?.parse::<u32>().ok())
        .max()
        .unwrap_or(0)
        + 1)
}

fn add_tables(parts: &mut Parts, specs: &[Spec]) -> Result<(), String> {
    if specs.is_empty() {
        return Ok(());
    }
    let sheets = sheet_parts(parts)?;
    let mut cache_id = next_cache_id(parts)?;
    let mut entries = Vec::new();
    let mut types: Vec<(String, &str)> = Vec::new();
    for spec in specs {
        let sheet = sheets.get(&spec.sheet).ok_or_else(|| format!("foaia „{}” lipsește", spec.sheet))?;
        if !sheets.contains_key(&spec.source.sheet) {
            return Err(format!("foaia-sursă „{}” lipsește", spec.source.sheet));
        }
        let (definition, _) = parts.free("xl/pivotCache/pivotCacheDefinition");
        parts.set(&definition, cache_definition(spec)?.into_bytes());
        let (records, _) = parts.free("xl/pivotCache/pivotCacheRecords");
        parts.set(&records, cache_records(spec)?.into_bytes());
        parts.add_rel(&definition, "pivotCacheRecords", &records)?;
        let (table, _) = parts.free("xl/pivotTables/pivotTable");
        parts.set(&table, pivot_table(spec, cache_id).into_bytes());
        parts.add_rel(&table, "pivotCacheDefinition", &definition)?;
        parts.add_rel(sheet, "pivotTable", &table)?;
        entries.push((cache_id, parts.add_rel(WORKBOOK, "pivotCacheDefinition", &definition)?));
        types.push((definition, "pivotCacheDefinition"));
        types.push((records, "pivotCacheRecords"));
        types.push((table, "pivotTable"));
        cache_id += 1;
    }
    edit_caches(parts, &entries, &HashSet::new())?;
    parts.content_types(&types, &HashSet::new())
}

fn write_parts(parts: &mut Parts, path: &Path) -> Result<(), String> {
    let fail = |e: &dyn std::fmt::Display| format!("Nu am putut scrie fișierul Excel: {e}");
    let file = fs::File::create(path).map_err(|e| fail(&e))?;
    let mut writer = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    for i in 0..parts.pkg.names.len() {
        let name = &parts.pkg.names[i];
        if parts.removed.contains(name) {
            continue;
        }
        match parts.changed.get(name) {
            Some(data) => {
                writer.start_file(name, options).map_err(|e| fail(&e))?;
                writer.write_all(data).map_err(|e| fail(&e))?;
            }
            None => {
                let entry = parts.pkg.archive.by_index_raw(i).map_err(|e| fail(&e))?;
                writer.raw_copy_file(entry).map_err(|e| fail(&e))?;
            }
        }
    }
    for name in &parts.added {
        writer.start_file(name, options).map_err(|e| fail(&e))?;
        writer.write_all(&parts.changed[name]).map_err(|e| fail(&e))?;
    }
    let file = writer.finish().map_err(|e| fail(&e))?;
    file.sync_all().map_err(|e| fail(&e))
}

fn apply(bytes: Vec<u8>, job: &Job, out: &Path) -> Result<PivotOutcome, String> {
    let mut parts = Parts {
        pkg: Package::open(bytes)?,
        changed: HashMap::new(),
        added: Vec::new(),
        removed: HashSet::new(),
    };
    let removed = if job.remove.is_empty() { 0 } else { remove_tables(&mut parts, &job.remove)? };
    add_tables(&mut parts, &job.add)?;
    crate::xlsx_patch_xml::check_prefixes(&parts.changed)?;
    let temp = temp_sibling(out);
    let done = write_parts(&mut parts, &temp).and_then(|()| {
        rename_with_retry(&temp, out).map_err(|e| format!("Nu am putut finaliza salvarea fișierului Excel: {e}"))
    });
    if done.is_err() {
        let _ = fs::remove_file(&temp);
    }
    done.map(|()| PivotOutcome { added: job.add.len(), removed })
}

pub fn xlsx_pivot(input: &str, job_path: &str, output: &str) -> Result<PivotOutcome, String> {
    let json = fs::read_to_string(job_path).map_err(|e| format!("Nu am putut citi tabelele pivot: {e}"))?;
    let job: Job = serde_json::from_str(&json).map_err(|e| format!("Date invalide pentru tabelele pivot: {e}"))?;
    let bytes = fs::read(input).map_err(|e| format!("Nu am putut citi fișierul Excel: {e}"))?;
    apply(bytes, &job, Path::new(output))
}

#[cfg(test)]
#[path = "xlsx_pivot_tests.rs"]
mod tests;
