//! Părțile din pachet rescrise la o schimbare de structură. Fiecare funcție întoarce `None` când
//! elementul rămâne cum e, `Some("")` când dispare și `Some(xml)` când se înlocuiește.

use crate::xlsx_patch::{cell_name, parse_rect, Rect};
use crate::xlsx_patch_formula as formula;
use crate::xlsx_patch_xml::{escape_text, open_tag, set_attr, Doc, Node};
use crate::xlsx_restruct_ref::{map_point, map_span, source_point, Axis, Changes, Op, MAX_COLS, MAX_ROWS};
use std::cell::RefCell;
use std::collections::{BTreeMap, HashMap, HashSet};

pub type Change = Option<String>;
type Key = (u32, u16);

fn gone() -> Change {
    Some(String::new())
}

pub fn local(node: &Node) -> &str {
    node.name.rsplit(':').next().unwrap_or(&node.name)
}

pub fn prefix(node: &Node) -> String {
    node.name.rsplit_once(':').map_or(String::new(), |(p, _)| format!("{p}:"))
}

pub fn descendants<'a>(node: &'a Node, out: &mut Vec<&'a Node>) {
    for child in &node.children {
        out.push(child);
        descendants(child, out);
    }
}

pub fn map_rect(ops: &[Op], (r1, c1, r2, c2): Rect) -> Option<Rect> {
    let (r1, r2) = map_span(ops, Axis::Row, r1, r2)?;
    let (c1, c2) = map_span(ops, Axis::Col, u32::from(c1), u32::from(c2))?;
    Some((r1, c1 as u16, r2, c2 as u16))
}

pub fn rect_text(r: Rect) -> String {
    let first = cell_name((r.0, r.1));
    if (r.0, r.1) == (r.2, r.3) {
        first
    } else {
        format!("{first}:{}", cell_name((r.2, r.3)))
    }
}

/// Zona unei reguli sau validări: ca în Excel, rândurile (coloanele) inserate imediat după ea
/// o preiau, odată cu aspectul vecinului.
pub fn map_ruled(ops: &[Op], rect: Rect) -> Option<Rect> {
    ops.iter().try_fold(rect, |mut r, op| {
        if op.insert {
            match op.axis {
                Axis::Row if r.2 + 1 == op.index => r.2 = (r.2 + op.count).min(MAX_ROWS - 1),
                Axis::Col if u32::from(r.3) + 1 == op.index => {
                    r.3 = (u32::from(r.3) + op.count).min(MAX_COLS - 1) as u16;
                }
                _ => return map_rect(std::slice::from_ref(op), r),
            }
            // Capătul tocmai întins nu se mai mută; restul zonei e deasupra inserării.
            return Some(r);
        }
        map_rect(std::slice::from_ref(op), r)
    })
}

/// Zonele dintr-un `sqref`; `None` dacă rămân aceleași, textul nou (poate gol) altfel.
fn map_areas(ops: &[Op], text: &str) -> Result<Option<String>, String> {
    map_areas_with(ops, text, map_rect)
}

fn map_areas_with(
    ops: &[Op],
    text: &str,
    map: fn(&[Op], Rect) -> Option<Rect>,
) -> Result<Option<String>, String> {
    let mut out = Vec::new();
    let mut changed = false;
    for area in text.split_whitespace() {
        let rect = parse_rect(area)?;
        match map(ops, rect) {
            Some(new) if new == rect => out.push(area.to_string()),
            Some(new) => {
                changed = true;
                out.push(rect_text(new));
            }
            None => changed = true,
        }
    }
    Ok(changed.then(|| out.join(" ")))
}

/// Elementul cu tag-ul de început dat și cu o parte din descendenți înlocuiți.
pub fn splice(doc: &Doc, node: &Node, start: Option<String>, mut edits: Vec<(&Node, String)>) -> String {
    edits.sort_by_key(|e| e.0.start);
    let mut out = start.unwrap_or_else(|| doc.start_tag(node).to_string());
    let mut at = node.inner_start;
    for (child, xml) in edits {
        out.push_str(&doc.text[at..child.start]);
        out.push_str(&xml);
        at = child.end;
    }
    out.push_str(&doc.text[at..node.end]);
    out
}

/// O listă (`mergeCells`, `hyperlinks`…): copiii trec prin `each`, `count` se reface, lista golită dispare.
pub fn list<'a>(
    doc: &Doc,
    node: &'a Node,
    mut each: impl FnMut(&'a Node) -> Result<Change, String>,
) -> Result<Change, String> {
    let mut edits = Vec::new();
    let mut removed = 0;
    for child in &node.children {
        if let Some(xml) = each(child)? {
            removed += usize::from(xml.is_empty());
            edits.push((child, xml));
        }
    }
    if edits.is_empty() {
        return Ok(None);
    }
    let left = node.children.len() - removed;
    if left == 0 {
        return Ok(gone());
    }
    let mut tag = doc.start_tag(node).to_string();
    if removed > 0 && doc.attr(node, "count").is_some() {
        tag = set_attr(&tag, "count", Some(&left.to_string()));
    }
    Ok(Some(splice(doc, node, Some(tag), edits)))
}

/// Text nou într-un element fără copii.
pub fn with_text(doc: &Doc, node: &Node, text: &str) -> String {
    format!("{}{}</{}>", open_tag(doc.start_tag(node)), escape_text(text), node.name)
}

pub struct Home<'a> {
    pub changes: &'a Changes,
    pub sheet: usize,
    /// Regulile și validările scoase (`cfRule`, `dataValidation`), pentru numărătoare.
    pub rules_gone: RefCell<BTreeMap<&'static str, usize>>,
}

impl Home<'_> {
    pub fn ops(&self) -> &[Op] {
        &self.changes.sheets[self.sheet].ops
    }

    fn rewrite(&self, text: &str, keep_prefix: bool) -> Result<Option<String>, String> {
        self.changes.rewrite(text, Some(self.sheet), keep_prefix)
    }

    /// Element care conține doar o formulă.
    pub fn formula(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        Ok(self.rewrite(&doc.text_of(node), true)?.map(|t| with_text(doc, node, &t)))
    }

    /// Element cu `ref` sau `sqref` care dispare odată cu zona lui.
    pub fn area(&self, doc: &Doc, node: &Node, attr: &str) -> Result<Change, String> {
        let text = doc.attr(node, attr).ok_or("element fără zonă")?;
        Ok(match map_areas(self.ops(), &text)? {
            None => None,
            Some(new) if new.is_empty() => gone(),
            Some(new) => Some(splice(doc, node, Some(set_attr(doc.start_tag(node), attr, Some(&new))), Vec::new())),
        })
    }

    /// Formatare condiționată sau validare (clasice sau `x14`): zona și formulele relative la colțul ei.
    pub fn ruled(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        let attr = doc.attr(node, "sqref");
        let child = node.children.iter().find(|c| local(c) == "sqref");
        let text = match (&attr, child) {
            (Some(a), _) => a.clone(),
            (None, Some(c)) => doc.text_of(c),
            (None, None) => return Err("regulă fără zonă".into()),
        };
        let areas: Vec<Rect> = text.split_whitespace().map(parse_rect).collect::<Result<_, _>>()?;
        let kept: Vec<Rect> = areas.iter().filter_map(|&r| map_ruled(self.ops(), r)).collect();
        if kept.is_empty() {
            let mut inside = Vec::new();
            descendants(node, &mut inside);
            let mut tally = self.rules_gone.borrow_mut();
            if local(node) == "dataValidation" {
                *tally.entry("dataValidation").or_default() += 1;
            } else {
                *tally.entry("cfRule").or_default() += inside.iter().filter(|n| local(n) == "cfRule").count();
            }
            return Ok(gone());
        }
        // Formulele sunt scrise față de colțul zonei: dacă rândul colțului dispare, se socotesc
        // de la celula care îi ia locul.
        let corner = |list: &[Rect]| {
            (list.iter().map(|r| r.0).min().unwrap_or(0), list.iter().map(|r| r.1).min().unwrap_or(0))
        };
        let (old, new) = (corner(&areas), corner(&kept));
        let from = |axis: Axis, v: u32, was: u32| source_point(self.ops(), axis, v).unwrap_or(was);
        let dr = i64::from(from(Axis::Row, new.0, old.0)) - i64::from(old.0);
        let dc = i64::from(from(Axis::Col, u32::from(new.1), u32::from(old.1))) - i64::from(old.1);
        let relative = |text: String| -> Result<Option<String>, String> {
            let shifted = if (dr, dc) == (0, 0) { text.clone() } else { formula::shift(&text, dr, dc)? };
            let moved = self.rewrite(&shifted, true)?.unwrap_or(shifted);
            Ok((moved != text).then_some(moved))
        };

        let mut all = Vec::new();
        descendants(node, &mut all);
        let mut edits = Vec::new();
        let mut tags: Vec<(&Node, String)> = Vec::new();
        for n in all {
            if n.children.is_empty() && matches!(local(n), "formula" | "formula1" | "formula2" | "f") {
                if let Some(new) = relative(doc.text_of(n))? {
                    edits.push((n, with_text(doc, n, &new)));
                }
            } else if local(n) == "cfvo" {
                if let Some(value) = doc.attr(n, "val") {
                    if let Some(new) = relative(value)? {
                        if !n.is_empty_tag() {
                            return Err("cfvo cu formulă și conținut".into());
                        }
                        tags.push((n, set_attr(doc.start_tag(n), "val", Some(&new))));
                    }
                }
            }
        }
        edits.extend(tags);
        let new_text = map_areas_with(self.ops(), &text, map_ruled)?;
        let mut tag = None;
        if let Some(new_text) = new_text {
            match child {
                Some(c) if attr.is_none() => edits.push((c, with_text(doc, c, &new_text))),
                _ => tag = Some(set_attr(doc.start_tag(node), "sqref", Some(&new_text))),
            }
        }
        Ok((tag.is_some() || !edits.is_empty()).then(|| splice(doc, node, tag, edits)))
    }

    /// `autoFilter`: zona și coloanele filtrate, numerotate de la stânga ei.
    pub fn auto_filter(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        let old = parse_rect(&doc.attr(node, "ref").ok_or("filtru fără zonă")?)?;
        let Some(new) = map_rect(self.ops(), old) else { return Ok(gone()) };
        // Fără rândul de antet, filtrul nu mai are ce filtra.
        if map_point(self.ops(), Axis::Row, old.0).is_none() {
            return Ok(gone());
        }
        let mut edits = Vec::new();
        for child in &node.children {
            let change = match local(child) {
                "filterColumn" => {
                    let id: u32 = doc.attr(child, "colId").and_then(|v| v.parse().ok()).ok_or("filtru fără coloană")?;
                    match map_point(self.ops(), Axis::Col, u32::from(old.1) + id) {
                        None => gone(),
                        Some(col) => {
                            let at = col - u32::from(new.1);
                            (at != id).then(|| {
                                splice(doc, child, Some(set_attr(doc.start_tag(child), "colId", Some(&at.to_string()))), Vec::new())
                            })
                        }
                    }
                }
                "sortState" => self.sort_state(doc, child)?,
                _ => None,
            };
            if let Some(xml) = change {
                edits.push((child, xml));
            }
        }
        if new == old && edits.is_empty() {
            return Ok(None);
        }
        let tag = set_attr(doc.start_tag(node), "ref", Some(&rect_text(new)));
        Ok(Some(splice(doc, node, Some(tag), edits)))
    }

    pub fn sort_state(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        let old = parse_rect(&doc.attr(node, "ref").ok_or("sortare fără zonă")?)?;
        let Some(new) = map_rect(self.ops(), old) else { return Ok(gone()) };
        let mut edits = Vec::new();
        let mut conditions = 0;
        for child in &node.children {
            if local(child) != "sortCondition" {
                continue;
            }
            let change = self.area(doc, child, "ref")?;
            conditions += usize::from(change.as_deref() != Some(""));
            if let Some(xml) = change {
                edits.push((child, xml));
            }
        }
        if conditions == 0 && !edits.is_empty() {
            return Ok(gone());
        }
        if new == old && edits.is_empty() {
            return Ok(None);
        }
        let tag = set_attr(doc.start_tag(node), "ref", Some(&rect_text(new)));
        Ok(Some(splice(doc, node, Some(tag), edits)))
    }

    /// Celula de referință a vederii: când dispare, rămâne pe locul ei.
    fn clamp(&self, (r, c): Key) -> Key {
        let one = |axis: Axis, mut v: u32| {
            for op in self.ops().iter().filter(|o| o.axis == axis) {
                v = op.point(v).unwrap_or(op.index).min(axis.max() - 1);
            }
            v
        };
        (one(Axis::Row, r), one(Axis::Col, u32::from(c)) as u16)
    }

    pub fn sheet_view(&self, doc: &Doc, view: &Node) -> Result<Change, String> {
        let cell = |node: &Node, attr: &str| doc.attr(node, attr).and_then(|v| parse_rect(&v).ok()).map(|r| (r.0, r.1));
        let moved = |tag: String, attr: &str, at: Option<Key>| match at {
            Some(at) if self.clamp(at) != at => set_attr(&tag, attr, Some(&cell_name(self.clamp(at)))),
            _ => tag,
        };
        let top = cell(view, "topLeftCell").unwrap_or((0, 0));
        let view_tag = moved(doc.start_tag(view).to_string(), "topLeftCell", cell(view, "topLeftCell"));
        let mut edits = Vec::new();
        let mut unfrozen = false;
        for child in &view.children {
            match local(child) {
                "pane" => {
                    let mut tag = moved(doc.start_tag(child).to_string(), "topLeftCell", cell(child, "topLeftCell"));
                    if matches!(doc.attr(child, "state").as_deref(), Some("frozen" | "frozenSplit")) {
                        let mut left = 0;
                        for (attr, axis, first) in
                            [("ySplit", Axis::Row, top.0), ("xSplit", Axis::Col, u32::from(top.1))]
                        {
                            let Some(mut count) = doc.attr(child, attr).and_then(|v| v.parse::<f64>().ok()) else {
                                continue;
                            };
                            let before = count;
                            let (mut lo, mut n) = (first, count as u32);
                            for op in self.ops().iter().filter(|o| o.axis == axis) {
                                if op.insert {
                                    if op.index >= lo && op.index < lo + n {
                                        n += op.count;
                                    } else if op.index < lo {
                                        lo += op.count;
                                    }
                                } else {
                                    let end = op.index + op.count;
                                    n -= end.min(lo + n).saturating_sub(op.index.max(lo));
                                    lo -= lo.min(end).saturating_sub(op.index);
                                }
                            }
                            count = f64::from(n);
                            if count != before {
                                tag = set_attr(&tag, attr, (n > 0).then(|| n.to_string()).as_deref());
                            }
                            left += n;
                        }
                        unfrozen = left == 0;
                    }
                    if unfrozen {
                        return Err("înghețarea panourilor dispare cu totul".into());
                    }
                    if tag != doc.start_tag(child) {
                        edits.push((child, splice(doc, child, Some(tag), Vec::new())));
                    }
                }
                "selection" => {
                    let mut tag = moved(doc.start_tag(child).to_string(), "activeCell", cell(child, "activeCell"));
                    if let Some(text) = doc.attr(child, "sqref") {
                        if let Some(mut new) = map_areas(self.ops(), &text)? {
                            if new.is_empty() {
                                new = cell_name(self.clamp(cell(child, "activeCell").unwrap_or((0, 0))));
                                tag = set_attr(&tag, "activeCellId", None);
                            }
                            tag = set_attr(&tag, "sqref", Some(&new));
                        }
                    }
                    if tag != doc.start_tag(child) {
                        edits.push((child, splice(doc, child, Some(tag), Vec::new())));
                    }
                }
                "pivotSelection" => return Err("selecție de pivot în vedere".into()),
                _ => {}
            }
        }
        Ok((view_tag != doc.start_tag(view) || !edits.is_empty()).then(|| splice(doc, view, Some(view_tag), edits)))
    }

    /// `rowBreaks` / `colBreaks`: `id` = câte rânduri (coloane) sunt înaintea întreruperii.
    pub fn breaks(&self, doc: &Doc, node: &Node, axis: Axis) -> Result<Change, String> {
        let mut seen = HashSet::new();
        let mut manual = 0usize;
        let change = list(doc, node, |brk| {
            let id: u32 = doc.attr(brk, "id").and_then(|v| v.parse().ok()).unwrap_or(0);
            let mut at = id;
            for op in self.ops().iter().filter(|o| o.axis == axis) {
                if op.insert {
                    if op.index < at {
                        at += op.count;
                    }
                } else if at >= op.index + op.count {
                    at -= op.count;
                } else if at > op.index {
                    at = op.index;
                }
            }
            if at == 0 || at >= axis.max() || !seen.insert(at) {
                return Ok(gone());
            }
            manual += usize::from(matches!(doc.attr(brk, "man").as_deref(), Some("1" | "true")));
            Ok((at != id).then(|| splice(doc, brk, Some(set_attr(doc.start_tag(brk), "id", Some(&at.to_string()))), Vec::new())))
        })?;
        Ok(change.map(|xml| {
            let end = xml.find('>').map_or(0, |i| i + 1);
            let (tag, rest) = xml.split_at(end);
            if tag.contains("manualBreakCount") {
                format!("{}{rest}", set_attr(tag, "manualBreakCount", Some(&manual.to_string())))
            } else {
                xml.clone()
            }
        }))
    }

    /// `<cols>`: intervalele se mută; o coloană inserată rămâne fără proprietăți.
    pub fn cols(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        let mut list: Vec<(u32, u32, &Node)> = Vec::new();
        for col in &node.children {
            let n = |a: &str| doc.attr(col, a).and_then(|v| v.parse::<u32>().ok());
            let (min, max) = (n("min").ok_or("col fără min")?, n("max").ok_or("col fără max")?);
            if local(col) != "col" || min == 0 || max < min {
                return Err("<cols> neașteptat".into());
            }
            list.push((min - 1, max - 1, col));
        }
        let mut changed = false;
        let mut out: Vec<(u32, u32, &Node)> = Vec::new();
        for &(min, max, col) in &list {
            let mut pieces = vec![(min, max)];
            for op in self.ops().iter().filter(|o| o.axis == Axis::Col) {
                let mut next = Vec::new();
                for (lo, hi) in pieces {
                    // Intervalul care merge până la ultima coloană e aspectul implicit al foii.
                    if op.insert && op.index > lo && op.index <= hi && hi < MAX_COLS - 1 {
                        next.push((lo, op.index - 1));
                        next.extend(op.span(op.index, hi));
                    } else if !op.insert && hi == MAX_COLS - 1 && lo < op.index + op.count {
                        next.push((lo.min(op.index), hi));
                    } else {
                        next.extend(op.span(lo, hi));
                    }
                }
                pieces = next;
            }
            changed |= pieces != [(min, max)];
            out.extend(pieces.into_iter().map(|(lo, hi)| (lo, hi, col)));
        }
        if !changed {
            return Ok(None);
        }
        if out.is_empty() {
            return Ok(gone());
        }
        let inner: String = out
            .iter()
            .map(|&(lo, hi, col)| {
                let tag = set_attr(doc.raw(col), "min", Some(&(lo + 1).to_string()));
                set_attr(&tag, "max", Some(&(hi + 1).to_string()))
            })
            .collect();
        Ok(Some(format!("{}{inner}</{}>", doc.start_tag(node), node.name)))
    }

    /// `extLst` al foii: reguli, validări și minigrafice `x14`.
    pub fn extension(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        match local(node) {
            "conditionalFormatting" | "dataValidation" => self.ruled(doc, node),
            "ignoredError" | "protectedRange" => match node.children.iter().find(|c| local(c) == "sqref") {
                Some(c) => Ok(match map_areas(self.ops(), &doc.text_of(c))? {
                    None => None,
                    Some(new) if new.is_empty() => gone(),
                    Some(new) => Some(splice(doc, node, None, vec![(c, with_text(doc, c, &new))])),
                }),
                None => self.area(doc, node, "sqref"),
            },
            "sparkline" => {
                let mut edits = Vec::new();
                for child in &node.children {
                    match local(child) {
                        "f" => {
                            if let Some(xml) = self.formula(doc, child)? {
                                edits.push((child, xml));
                            }
                        }
                        "sqref" => match map_areas(self.ops(), &doc.text_of(child))? {
                            None => {}
                            Some(new) if new.is_empty() => return Ok(gone()),
                            Some(new) => edits.push((child, with_text(doc, child, &new))),
                        },
                        _ => {}
                    }
                }
                Ok((!edits.is_empty()).then(|| splice(doc, node, None, edits)))
            }
            "sparklineGroup" => {
                let mut edits = Vec::new();
                for child in &node.children {
                    let change = match local(child) {
                        "f" => self.formula(doc, child)?,
                        "sparklines" => {
                            let change = self.extension_list(doc, child)?;
                            if change.as_deref() == Some("") {
                                return Ok(gone());
                            }
                            change
                        }
                        _ => None,
                    };
                    if let Some(xml) = change {
                        edits.push((child, xml));
                    }
                }
                Ok((!edits.is_empty()).then(|| splice(doc, node, None, edits)))
            }
            "f" | "sqref" => Err("referință într-o extensie necunoscută".into()),
            _ => self.extension_list(doc, node),
        }
    }

    fn extension_list(&self, doc: &Doc, node: &Node) -> Result<Change, String> {
        if node.children.is_empty() {
            return Ok(None);
        }
        list(doc, node, |child| self.extension(doc, child))
    }
}

/// Ce s-a scos dintr-o foaie și trebuie curățat în altă parte.
#[derive(Default)]
pub struct SheetOutcome {
    /// Id-uri de relații de scos (hyperlinkuri, tabele șterse).
    pub drop_rels: Vec<String>,
    pub removed: BTreeMap<&'static str, usize>,
}

const PLAIN: [&str; 17] = [
    "sheetPr", "sheetFormatPr", "sheetCalcPr", "sheetProtection", "phoneticPr", "printOptions", "pageMargins",
    "pageSetup", "headerFooter", "customProperties", "drawing", "legacyDrawing", "legacyDrawingHF", "picture",
    "drawingHF", "smartTagPr", "sheetPrEx",
];

/// Foaia întreagă. `headers` = celule de antet pentru coloanele noi de tabel;
/// `dropped_tables` = relații ale tabelelor șterse.
pub fn worksheet(
    home: &Home,
    doc: &Doc,
    headers: &BTreeMap<Key, String>,
    dropped_tables: &HashSet<String>,
    outcome: &mut SheetOutcome,
) -> Result<Option<String>, String> {
    let moving = !home.ops().is_empty();
    let mut edits: Vec<(&Node, String)> = Vec::new();
    // Legăturile rămase, ca o relație folosită de două să nu dispară.
    let mut used_rels = HashSet::new();
    for node in &doc.root.children {
        let name = local(node);
        let change = match name {
            "dimension" if moving => {
                let old = parse_rect(&doc.attr(node, "ref").ok_or("dimension fără ref")?)?;
                let new = map_rect(home.ops(), old).unwrap_or((0, 0, 0, 0));
                (new != old).then(|| set_attr(doc.raw(node), "ref", Some(&rect_text(new))))
            }
            "sheetViews" if moving => list(doc, node, |v| home.sheet_view(doc, v))?,
            "cols" if moving => home.cols(doc, node)?,
            "sheetData" => sheet_data(home, doc, node, headers)?,
            "protectedRanges" => list(doc, node, |c| home.area(doc, c, "sqref"))?,
            "autoFilter" => home.auto_filter(doc, node)?,
            "sortState" => home.sort_state(doc, node)?,
            "mergeCells" if moving => list(doc, node, |merge| {
                let old = parse_rect(&doc.attr(merge, "ref").ok_or("unire fără interval")?)?;
                let change = match map_rect(home.ops(), old) {
                    Some(new) if new == old => None,
                    Some(new) if (new.0, new.1) != (new.2, new.3) => {
                        Some(set_attr(doc.raw(merge), "ref", Some(&rect_text(new))))
                    }
                    _ => gone(),
                };
                if change.as_deref() == Some("") {
                    *outcome.removed.entry("mergeCell").or_default() += 1;
                }
                Ok(change)
            })?,
            "conditionalFormatting" => home.ruled(doc, node)?,
            "dataValidations" => list(doc, node, |c| home.ruled(doc, c))?,
            "hyperlinks" => list(doc, node, |link| {
                let id = link_id(doc, link);
                let area = home.area(doc, link, "ref")?;
                if area.as_deref() == Some("") {
                    outcome.drop_rels.extend(id);
                    *outcome.removed.entry("hyperlink").or_default() += 1;
                    return Ok(area);
                }
                used_rels.extend(id);
                let mut tag = area.clone().unwrap_or_else(|| doc.raw(link).to_string());
                let mut changed = area.is_some();
                if let Some(location) = doc.attr(link, "location") {
                    let hash = location.starts_with('#');
                    if let Some(new) = home.changes.rewrite(location.trim_start_matches('#'), Some(home.sheet), true)? {
                        if !new.contains("#REF!") {
                            let new = if hash { format!("#{new}") } else { new };
                            tag = set_attr(&tag, "location", Some(&new));
                            changed = true;
                        }
                    }
                }
                Ok(changed.then_some(tag))
            })?,
            "rowBreaks" if moving => home.breaks(doc, node, Axis::Row)?,
            "colBreaks" if moving => home.breaks(doc, node, Axis::Col)?,
            "ignoredErrors" => list(doc, node, |c| match local(c) {
                "ignoredError" => home.area(doc, c, "sqref"),
                _ => home.extension(doc, c),
            })?,
            "tableParts" => list(doc, node, |part| {
                Ok(link_id(doc, part).filter(|id| dropped_tables.contains(id)).map(|_| String::new()))
            })?,
            "extLst" => home.extension(doc, node)?,
            "dimension" | "sheetViews" | "cols" | "mergeCells" | "rowBreaks" | "colBreaks" => None,
            other if PLAIN.contains(&other) => None,
            other if moving => return Err(format!("element de foaie pe care nu știm să-l mutăm: {other}")),
            _ => None,
        };
        if let Some(xml) = change {
            edits.push((node, xml));
        }
    }
    outcome.drop_rels.retain(|id| !used_rels.contains(id));
    outcome.drop_rels.extend(dropped_tables.iter().cloned());
    for (kind, n) in home.rules_gone.borrow().iter() {
        *outcome.removed.entry(kind).or_default() += n;
    }
    Ok((!edits.is_empty()).then(|| splice(doc, &doc.root, None, edits)))
}

/// Id-ul de relație al unui element (`r:id`, cu orice prefix).
pub fn link_id(doc: &Doc, node: &Node) -> Option<String> {
    let tag = doc.start_tag(node);
    crate::xlsx_patch_xml::attr_spans(tag)
        .into_iter()
        .find(|a| a.name.ends_with(":id"))
        .and_then(|a| doc.attr(node, a.name))
}

struct Shared {
    at: Key,
    text: String,
}

/// Celulele: rândurile și coloanele se mută, formulele se rescriu, grupurile partajate atinse
/// devin formule pe fiecare celulă.
fn sheet_data(
    home: &Home,
    doc: &Doc,
    data: &Node,
    headers: &BTreeMap<Key, String>,
) -> Result<Change, String> {
    let moving = !home.ops().is_empty();
    if !moving && !home.changes.touches_formulas() {
        return Ok(None);
    }
    let p = prefix(data);
    let mut cells: Vec<(Key, &Node, Option<&Node>)> = Vec::new();
    let mut leaders: HashMap<String, Shared> = HashMap::new();
    for row in &data.children {
        let number: u32 = doc.attr(row, "r").and_then(|v| v.parse().ok()).ok_or("rând fără număr")?;
        for cell in row.children.iter().filter(|c| local(c) == "c") {
            let at = doc.attr(cell, "r").and_then(|v| parse_rect(&v).ok()).ok_or("celulă fără adresă")?;
            if number == 0 || at.0 != number - 1 {
                return Err("celulă în alt rând".into());
            }
            let f = cell.children.iter().find(|c| local(c) == "f");
            if let Some(f) = f {
                if doc.attr(f, "t").as_deref() == Some("shared") && doc.attr(f, "ref").is_some() {
                    let group = doc.attr(f, "si").ok_or("formulă partajată fără grup")?;
                    let shared = Shared { at: (at.0, at.1), text: doc.text_of(f) };
                    if leaders.insert(group, shared).is_some() {
                        return Err("grup partajat cu două șefe".into());
                    }
                }
            }
            cells.push(((at.0, at.1), cell, f));
        }
    }

    // Textul fiecărei formule din grupuri, și care grupuri se desfac.
    let mut shared_text: HashMap<Key, String> = HashMap::new();
    let mut open: HashSet<String> = HashSet::new();
    let mut members: Vec<(Key, String)> = Vec::new();
    for &(at, _, f) in &cells {
        let Some(f) = f else { continue };
        if doc.attr(f, "t").as_deref() != Some("shared") {
            continue;
        }
        let group = doc.attr(f, "si").ok_or("formulă partajată fără grup")?;
        let leader = leaders.get(&group).ok_or("formulă partajată fără șefă")?;
        let text = formula::shift(
            &leader.text,
            i64::from(at.0) - i64::from(leader.at.0),
            i64::from(at.1) - i64::from(leader.at.1),
        )?;
        let moved = home.changes.rewrite(&text, Some(home.sheet), false)?;
        if moved.is_some() || moving {
            open.insert(group.clone());
        }
        shared_text.insert(at, moved.unwrap_or(text));
        members.push((at, group));
    }
    let opened: HashSet<Key> = members.into_iter().filter(|m| open.contains(&m.1)).map(|m| m.0).collect();

    // Formula nouă a unei celule (elementul `<f>` întreg), dacă se schimbă.
    let new_formula = |at: Key, f: &Node| -> Result<Option<String>, String> {
        let kind = doc.attr(f, "t").unwrap_or_default();
        if kind == "shared" {
            return Ok(opened.contains(&at).then(|| {
                let tag = set_attr(&set_attr(&set_attr(doc.start_tag(f), "t", None), "ref", None), "si", None);
                format!("{}{}</{}>", open_tag(&tag), escape_text(&shared_text[&at]), f.name)
            }));
        }
        if kind == "dataTable" && moving {
            return Err("tabel de date pe o foaie mutată".into());
        }
        let moved = home.changes.rewrite(&doc.text_of(f), Some(home.sheet), false)?;
        let mut tag = doc.start_tag(f).to_string();
        if let (true, Some(area)) = (moving, doc.attr(f, "ref")) {
            let old = parse_rect(&area)?;
            let new = map_rect(home.ops(), old).ok_or("formulă matrice ștearsă parțial")?;
            if (new.2 - new.0, new.3 - new.1) != (old.2 - old.0, old.3 - old.1) {
                return Err("formulă matrice tăiată de operație".into());
            }
            if new != old {
                tag = set_attr(&tag, "ref", Some(&rect_text(new)));
            }
        }
        Ok(match moved {
            Some(text) => Some(format!("{}{}</{}>", open_tag(&tag), escape_text(&text), f.name)),
            None => (tag != doc.start_tag(f)).then(|| splice(doc, f, Some(tag), Vec::new())),
        })
    };

    if !moving {
        let mut edits = Vec::new();
        for &(at, _, f) in &cells {
            if let Some(f) = f {
                if let Some(xml) = new_formula(at, f)? {
                    edits.push((f, xml));
                }
            }
        }
        return Ok((!edits.is_empty()).then(|| splice(doc, data, None, edits)));
    }

    // Tabele de date și matrice tăiate: o zonă de matrice nu poate primi rânduri străine.
    for &(_, _, f) in &cells {
        let Some(area) = f.filter(|f| doc.attr(f, "t").as_deref() == Some("array")).and_then(|f| doc.attr(f, "ref"))
        else {
            continue;
        };
        let old = parse_rect(&area)?;
        if let Some(new) = map_rect(home.ops(), old) {
            if (new.2 - new.0, new.3 - new.1) != (old.2 - old.0, old.3 - old.1) {
                return Err("formulă matrice tăiată de operație".into());
            }
        }
    }

    let mut rows: BTreeMap<u32, (Option<&Node>, BTreeMap<u16, String>)> = BTreeMap::new();
    for row in &data.children {
        if local(row) != "row" {
            return Err("element neașteptat în sheetData".into());
        }
        let number: u32 = doc.attr(row, "r").and_then(|v| v.parse().ok()).ok_or("rând fără număr")?;
        let holds = row.children.iter().any(|c| c.children.iter().any(|v| matches!(local(v), "v" | "f" | "is")));
        match map_point(home.ops(), Axis::Row, number - 1) {
            Some(new) => {
                if rows.insert(new, (Some(row), BTreeMap::new())).is_some() {
                    return Err("rânduri în dezordine".into());
                }
            }
            // Rând șters; unul cu conținut împins în afara foii nu se poate pierde.
            None if holds && home.ops().iter().any(|o| o.axis == Axis::Row && o.insert) && number > MAX_ROWS / 2 => {
                return Err("conținut împins în afara foii".into());
            }
            None => {}
        }
    }
    for &(at, cell, f) in &cells {
        let Some(row) = map_point(home.ops(), Axis::Row, at.0) else { continue };
        let Some(col) = map_point(home.ops(), Axis::Col, u32::from(at.1)) else {
            let holds = cell.children.iter().any(|v| matches!(local(v), "v" | "f" | "is"));
            if holds && u32::from(at.1) > MAX_COLS / 2 {
                return Err("conținut împins în afara foii".into());
            }
            continue;
        };
        let tag = set_attr(doc.start_tag(cell), "r", Some(&cell_name((row, col as u16))));
        let formula_edit = match f {
            Some(f) => new_formula(at, f)?.map(|xml| (f, xml)),
            None => None,
        };
        let xml = splice(doc, cell, Some(tag), formula_edit.into_iter().collect());
        rows.get_mut(&row).ok_or("celulă fără rând")?.1.insert(col as u16, xml);
    }
    for (&(row, col), text) in headers {
        let space = if text.trim() != text { " xml:space=\"preserve\"" } else { "" };
        let xml = format!(
            "<{p}c r=\"{}\" t=\"inlineStr\"><{p}is><{p}t{space}>{}</{p}t></{p}is></{p}c>",
            cell_name((row, col)),
            escape_text(text)
        );
        if rows.entry(row).or_default().1.insert(col, xml).is_some() {
            return Err("antet nou peste o celulă".into());
        }
    }

    let mut out = String::with_capacity(data.end - data.start);
    for (number, (node, cells)) in rows {
        let number = (number + 1).to_string();
        let tag = match node {
            Some(node) => set_attr(&set_attr(doc.start_tag(node), "r", Some(&number)), "spans", None),
            None => format!("<{p}row r=\"{number}\"/>"),
        };
        let mut inner: String = cells.into_values().collect();
        if let Some(node) = node {
            for extra in node.children.iter().filter(|c| local(c) != "c") {
                inner.push_str(doc.raw(extra));
            }
        }
        if inner.is_empty() {
            out.push_str(&if tag.ends_with("/>") { tag } else { format!("{}/>", tag.trim_end_matches('>')) });
        } else {
            out.push_str(&format!("{}{inner}</{p}row>", open_tag(&tag)));
        }
    }
    let tag = doc.start_tag(data);
    Ok(Some(if out.is_empty() && data.is_empty_tag() {
        return Ok(None);
    } else {
        format!("{}{out}</{}>", open_tag(tag), data.name)
    }))
}

// ---------------------------------------------------------------- desene și note

pub fn marker(doc: &Doc, anchor: &Node, which: &str, axis: Axis) -> Option<(u32, i64)> {
    let node = anchor.children.iter().find(|c| local(c) == which)?;
    let (at, off) = match axis {
        Axis::Row => ("row", "rowOff"),
        Axis::Col => ("col", "colOff"),
    };
    let value = |name: &str| node.children.iter().find(|c| local(c) == name).map(|c| doc.text_of(c));
    Some((value(at)?.trim().parse().ok()?, value(off).and_then(|v| v.trim().parse().ok()).unwrap_or(0)))
}

fn move_marker(ops: &[Op], axis: Axis, (mut at, mut off): (u32, i64)) -> (u32, i64) {
    for op in ops.iter().filter(|o| o.axis == axis) {
        match op.point(at) {
            Some(v) => at = v,
            None if op.insert => at = axis.max() - 1,
            None => (at, off) = (op.index, 0),
        }
    }
    (at, off)
}

pub fn set_marker<'a>(
    doc: &Doc,
    anchor: &'a Node,
    which: &str,
    axis: Axis,
    value: (u32, i64),
    edits: &mut Vec<(&'a Node, String)>,
) {
    let Some(node) = anchor.children.iter().find(|c| local(c) == which) else { return };
    let (at, off) = match axis {
        Axis::Row => ("row", "rowOff"),
        Axis::Col => ("col", "colOff"),
    };
    for child in &node.children {
        let new = match local(child) {
            n if n == at => value.0.to_string(),
            n if n == off => value.1.to_string(),
            _ => continue,
        };
        if doc.text_of(child).trim() != new {
            edits.push((child, with_text(doc, child, &new)));
        }
    }
}

/// Mărimile rândurilor și coloanelor unei foi, în EMU.
pub struct Geometry {
    row: i64,
    rows: BTreeMap<u32, i64>,
    col: i64,
    cols: Vec<(u32, u32, i64)>,
}

impl Geometry {
    pub fn of(sheet: &Doc) -> Geometry {
        Self::measured(sheet, false)
    }

    /// Mărimile ca și cum nimic n-ar fi ascuns: pentru obiectele care se strâng odată cu celulele.
    pub fn unhidden(sheet: &Doc) -> Geometry {
        Self::measured(sheet, true)
    }

    fn measured(sheet: &Doc, unhidden: bool) -> Geometry {
        let named = |name: &str| sheet.root.children.iter().find(|c| local(c) == name);
        let number = |node: &Node, name: &str| sheet.attr(node, name).and_then(|v| v.parse::<f64>().ok());
        let hidden = |node: &Node| !unhidden && matches!(sheet.attr(node, "hidden").as_deref(), Some("1" | "true"));
        // Excel: puncte × 12700; caractere → pixeli (cifră de 7 px) × 9525.
        let points = |pt: f64| (pt * 12_700.0) as i64;
        let chars = |w: f64| ((256.0 * w + 18.0) / 256.0 * 7.0).floor() as i64 * 9525;
        let format = named("sheetFormatPr");
        let row = if format.is_some_and(|f| matches!(sheet.attr(f, "zeroHeight").as_deref(), Some("1" | "true"))) && !unhidden {
            0
        } else {
            points(format.and_then(|f| number(f, "defaultRowHeight")).unwrap_or(15.0))
        };
        let col = format.and_then(|f| number(f, "defaultColWidth")).map_or(64 * 9525, chars);
        let rows = named("sheetData")
            .into_iter()
            .flat_map(|d| &d.children)
            .filter_map(|r| {
                let at = number(r, "r")? as u32;
                let size = if hidden(r) {
                    0
                } else {
                    match number(r, "ht") {
                        Some(pt) => points(pt),
                        // Cu `zeroHeight`, un rând scris în fișier e vizibil.
                        None if row == 0 => points(format.and_then(|f| number(f, "defaultRowHeight")).unwrap_or(15.0)),
                        None => return None,
                    }
                };
                Some((at.checked_sub(1)?, size))
            })
            .collect();
        let cols = named("cols")
            .into_iter()
            .flat_map(|c| &c.children)
            .filter_map(|c| {
                let size = if hidden(c) { 0 } else { chars(number(c, "width")?) };
                Some(((number(c, "min")? as u32).checked_sub(1)?, (number(c, "max")? as u32).checked_sub(1)?, size))
            })
            .collect();
        Geometry { row, rows, col, cols }
    }

    pub fn size(&self, axis: Axis, at: u32) -> i64 {
        match axis {
            Axis::Row => self.rows.get(&at).copied().unwrap_or(self.row),
            Axis::Col => self.cols.iter().find(|c| c.0 <= at && at <= c.1).map_or(self.col, |c| c.2),
        }
    }

    /// Distanța dintre două ancore de pe aceeași axă.
    pub fn distance(&self, axis: Axis, from: (u32, i64), to: (u32, i64)) -> i64 {
        (from.0..to.0).map(|i| self.size(axis, i)).sum::<i64>() + to.1 - from.1
    }

    /// Ancora aflată la `length` de `from`.
    pub fn after(&self, axis: Axis, from: (u32, i64), length: i64) -> (u32, i64) {
        let (mut at, mut left) = (from.0, from.1 + length);
        while at + 1 < axis.max() && at - from.0 < 100_000 && left >= self.size(axis, at) {
            left -= self.size(axis, at);
            at += 1;
        }
        (at, left.max(0))
    }
}

/// Ancorele unui desen, ca în Excel: `absolute` stă, `oneCell` se mută și își păstrează mărimea.
pub fn drawing(home: &Home, doc: &Doc, old: &Geometry, new: &Geometry) -> Result<Change, String> {
    let mut all = Vec::new();
    descendants(&doc.root, &mut all);
    let mut edits: Vec<(&Node, String)> = Vec::new();
    for node in all {
        let kind = local(node);
        if let Some(link) = doc.attr(node, "textlink").filter(|l| !l.is_empty()) {
            let body = link.strip_prefix('=').unwrap_or(&link);
            if let Some(new) = home.changes.rewrite(body, Some(home.sheet), true)? {
                let new = if link.starts_with('=') { format!("={new}") } else { new };
                if node.children.iter().any(|c| !c.children.is_empty() && local(c) == "from") {
                    return Err("legătură de text neașteptată".into());
                }
                let tag = set_attr(doc.start_tag(node), "textlink", Some(&new));
                edits.push((node, splice(doc, node, Some(tag), Vec::new())));
            }
        }
        if !matches!(kind, "twoCellAnchor" | "oneCellAnchor") {
            continue;
        }
        let mode = doc.attr(node, "editAs").unwrap_or_else(|| "twoCell".into());
        if kind == "twoCellAnchor" && mode == "absolute" {
            continue;
        }
        for axis in [Axis::Row, Axis::Col] {
            let from = marker(doc, node, "from", axis).ok_or("ancoră fără început")?;
            let new_from = move_marker(home.ops(), axis, from);
            set_marker(doc, node, "from", axis, new_from, &mut edits);
            if kind == "twoCellAnchor" {
                let to = marker(doc, node, "to", axis).ok_or("ancoră fără sfârșit")?;
                let new_to = if home.ops().is_empty() {
                    to
                } else if mode == "oneCell" {
                    let same = ((i64::from(to.0) + i64::from(new_from.0) - i64::from(from.0)).max(0) as u32, to.1);
                    let length = old.distance(axis, from, to);
                    if new.distance(axis, new_from, same) == length {
                        same
                    } else {
                        new.after(axis, new_from, length)
                    }
                } else {
                    move_marker(home.ops(), axis, to)
                };
                set_marker(doc, node, "to", axis, new_to, &mut edits);
            }
        }
    }
    Ok((!edits.is_empty()).then(|| splice(doc, &doc.root, None, edits)))
}

/// După ascunderi sau afișări: obiectele care nu se strâng cu celulele își păstrează mărimea
/// (`oneCell`) sau și locul (`absolute`), deci ancora lor se calculează din nou.
pub fn refit_drawing(doc: &Doc, old: &Geometry, new: &Geometry) -> Result<Change, String> {
    let mut edits: Vec<(&Node, String)> = Vec::new();
    for node in doc.root.children.iter().filter(|n| local(n) == "twoCellAnchor") {
        let mode = doc.attr(node, "editAs").unwrap_or_default();
        if !matches!(mode.as_str(), "oneCell" | "absolute") {
            continue;
        }
        for axis in [Axis::Row, Axis::Col] {
            let from = marker(doc, node, "from", axis).ok_or("ancoră fără început")?;
            let to = marker(doc, node, "to", axis).ok_or("ancoră fără sfârșit")?;
            let length = old.distance(axis, from, to);
            let mut start = from;
            if mode == "absolute" {
                let place = old.distance(axis, (0, 0), from);
                if new.distance(axis, (0, 0), from) != place {
                    start = new.after(axis, (0, 0), place);
                    set_marker(doc, node, "from", axis, start, &mut edits);
                }
            }
            if start != from || new.distance(axis, from, to) != length {
                set_marker(doc, node, "to", axis, new.after(axis, start, length), &mut edits);
            }
        }
    }
    Ok((!edits.is_empty()).then(|| splice(doc, &doc.root, None, edits)))
}

/// `comments` și `threadedComments`: nota de pe o celulă ștearsă dispare.
pub fn comments(home: &Home, doc: &Doc, removed: &mut usize) -> Result<Change, String> {
    let mut each = |node: &Node| -> Result<Change, String> {
        if !matches!(local(node), "comment" | "threadedComment") {
            return Ok(None);
        }
        let change = home.area(doc, node, "ref")?;
        *removed += usize::from(change.as_deref() == Some(""));
        Ok(change)
    };
    let holder = doc.root.children.iter().find(|c| local(c) == "commentList").unwrap_or(&doc.root);
    let mut edits = Vec::new();
    for child in &holder.children {
        if let Some(xml) = each(child)? {
            edits.push((child, xml));
        }
    }
    Ok((!edits.is_empty()).then(|| splice(doc, &doc.root, None, edits)))
}

fn between<'a>(text: &'a str, open: &str, close: &str) -> Option<(usize, usize, &'a str)> {
    let start = text.find(open)? + open.len();
    let end = start + text[start..].find(close)?;
    Some((start, end, &text[start..end]))
}

/// VML-ul notelor (XML lejer, deci lucrat ca text).
pub fn vml(home: &Home, text: &str) -> Result<Option<String>, String> {
    let mut out = String::with_capacity(text.len());
    let mut at = 0;
    let mut changed = false;
    while let Some(found) = text[at..].find("<v:shape ") {
        let start = at + found;
        let end = start + text[start..].find("</v:shape>").ok_or("VML neînchis")? + "</v:shape>".len();
        out.push_str(&text[at..start]);
        at = end;
        let mut shape = text[start..end].to_string();
        if !shape.contains("<x:ClientData") {
            out.push_str(&shape);
            continue;
        }
        if !shape.contains("ObjectType=\"Note\"") {
            return Err("control de formular pe o foaie mutată".into());
        }
        let number = |tag: &str| {
            between(&shape, &format!("<x:{tag}>"), &format!("</x:{tag}>"))
                .and_then(|(_, _, v)| v.trim().parse::<u32>().ok())
                .ok_or("notă fără celulă")
        };
        let (row, col) = (number("Row")?, number("Column")?);
        let (Some(new_row), Some(new_col)) =
            (map_point(home.ops(), Axis::Row, row), map_point(home.ops(), Axis::Col, col))
        else {
            changed = true;
            continue;
        };
        if (new_row, new_col) != (row, col) {
            changed = true;
            for (tag, value) in [("Row", new_row), ("Column", new_col)] {
                let (a, b, _) = between(&shape, &format!("<x:{tag}>"), &format!("</x:{tag}>")).ok_or("notă fără celulă")?;
                shape.replace_range(a..b, &value.to_string());
            }
            if let Some((a, b, anchor)) = between(&shape, "<x:Anchor>", "</x:Anchor>") {
                let mut values: Vec<i64> = anchor
                    .split(',')
                    .map(|v| v.trim().parse::<i64>())
                    .collect::<Result<_, _>>()
                    .map_err(|_| "ancoră de notă neînțeleasă")?;
                if values.len() != 8 {
                    return Err("ancoră de notă neînțeleasă".into());
                }
                for (index, delta) in [
                    (0, i64::from(new_col) - i64::from(col)),
                    (4, i64::from(new_col) - i64::from(col)),
                    (2, i64::from(new_row) - i64::from(row)),
                    (6, i64::from(new_row) - i64::from(row)),
                ] {
                    values[index] = (values[index] + delta).max(0);
                }
                let joined = values.iter().map(i64::to_string).collect::<Vec<_>>().join(", ");
                shape.replace_range(a..b, &joined);
            }
        }
        out.push_str(&shape);
    }
    out.push_str(&text[at..]);
    Ok(changed.then_some(out))
}
