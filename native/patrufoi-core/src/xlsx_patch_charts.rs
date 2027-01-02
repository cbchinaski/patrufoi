//! Graficele în `xlsx patch`: pe fiecare grafic se scrie doar ce s-a schimbat. Ancora se mută în
//! desenul existent, ce se poate se modifică în XML-ul graficului, iar la schimbare de tip doar partea
//! acelui grafic se ia de la scriitor. Ce nu e sigur e refuzat (`charts`).

use crate::xlsx_charts::ChartOptions;
use crate::xlsx_ops::{
    self, CellKind, ChartPlace, SheetCellData, SheetCellRangeRef, SheetChart, SheetTabData, SheetWorkbook,
};
use crate::xlsx_patch::{main_prefix, Package};
use crate::xlsx_patch_formula::column_letters;
use crate::xlsx_patch_xml::{attr_spans, escape_attr, escape_text, open_tag, set_attr, Doc, Edit, Node};
use crate::xlsx_restruct::{rels_path, Work};
use crate::xlsx_restruct_ref::Axis;
use crate::xlsx_restruct_xml::{descendants, local, marker, prefix, set_marker, splice, with_text, Geometry};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::fs;
use std::io::Read as _;
use std::path::Path;
use zip::ZipArchive;

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CHART_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAW_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const SHEET_DRAW_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const CHART_CONTENT: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const DRAWING_CONTENT: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const EMU: i64 = 9525;
const MAX_POINTS: usize = 100_000;

/// Elementele foii care vin după `<drawing>`.
const AFTER_DRAWING: [&str; 10] = [
    "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
    "tableParts", "extLst", "AlternateContent",
];

/// Ce s-a schimbat la graficele unei foi, față de citirea de la deschidere.
#[derive(Default)]
pub struct SheetCharts {
    changed: Vec<(SheetChart, SheetChart)>,
    added: Vec<SheetChart>,
    removed: Vec<SheetChart>,
}

impl SheetCharts {
    pub fn is_empty(&self) -> bool {
        self.changed.is_empty() && self.added.is_empty() && self.removed.is_empty()
    }
}

fn charts_of(sheet: &SheetTabData) -> &[SheetChart] {
    sheet.charts.as_deref().unwrap_or_default()
}

/// Un `id` dat la citire trebuie să fie al unui grafic de pe aceeași foaie și folosit o singură dată.
pub fn ids_known(base: &SheetWorkbook, model: &SheetWorkbook) -> bool {
    let mut seen = HashSet::new();
    model.sheets.iter().all(|sheet| {
        let was = base.sheets.iter().find(|b| b.id == sheet.id).map_or(&[][..], charts_of);
        charts_of(sheet)
            .iter()
            .all(|c| seen.insert(c.id.as_str()) && (!c.id.starts_with("chart-xlsx-") || was.iter().any(|b| b.id == c.id)))
    })
}

fn points(chart: &SheetChart) -> usize {
    chart
        .series
        .iter()
        .map(|s| {
            let r = &s.values_ref;
            (r.max_row.saturating_sub(r.min_row) as usize + 1) * (usize::from(r.max_col.saturating_sub(r.min_col)) + 1)
        })
        .max()
        .unwrap_or(0)
}

/// Aceleași valori implicite ca în aplicație și la scriitor.
fn legend(chart: &SheetChart) -> &str {
    chart.options.legend.as_deref().unwrap_or(if matches!(chart.kind.as_str(), "pie" | "doughnut") {
        "right"
    } else if chart.series.len() >= 2 {
        "top"
    } else {
        "none"
    })
}

fn shows_values(chart: &SheetChart) -> bool {
    chart.options.show_values.unwrap_or_else(|| {
        matches!(chart.kind.as_str(), "bar" | "line") && points(chart) * chart.series.len() <= 14
    })
}

fn title(chart: &SheetChart) -> &str {
    chart.title.trim()
}

fn auto_title(chart: &SheetChart) -> bool {
    title(chart).is_empty() && chart.options.auto_title == Some(true)
}

fn grouping(o: &ChartOptions) -> &str {
    o.grouping.as_deref().unwrap_or("clustered")
}

/// Schimbări care cer altă parte de grafic, nu un petic.
fn other_shape(a: &SheetChart, b: &SheetChart) -> bool {
    let (x, y) = (&a.options, &b.options);
    a.kind != b.kind
        || x.bar_dir != y.bar_dir
        || grouping(x) != grouping(y)
        || x.blanks_as != y.blanks_as
        || a.series.len() != b.series.len()
        || a.categories_ref.is_some() != b.categories_ref.is_some()
}

fn same_content(a: &SheetChart, b: &SheetChart) -> bool {
    !other_shape(a, b)
        && title(a) == title(b)
        && auto_title(a) == auto_title(b)
        && legend(a) == legend(b)
        && shows_values(a) == shows_values(b)
        && a.categories_ref == b.categories_ref
        && a.series == b.series
}

fn same_frame(a: &SheetChart, b: &SheetChart) -> bool {
    a.anchor == b.anchor && a.width_px == b.width_px && a.height_px == b.height_px
}

/// Pe foile din `base`, în ordinea lor. Foile au deja aceleași `id`-uri în ambele.
pub fn diff(base: &SheetWorkbook, model: &SheetWorkbook) -> Vec<SheetCharts> {
    base.sheets
        .iter()
        .map(|old| {
            let now = model.sheets.iter().find(|s| s.id == old.id).map_or(&[][..], charts_of);
            let mut out = SheetCharts::default();
            for was in charts_of(old) {
                match now.iter().find(|c| c.id == was.id) {
                    Some(c) if same_content(was, c) && same_frame(was, c) => {}
                    Some(c) => out.changed.push((was.clone(), c.clone())),
                    None => out.removed.push(was.clone()),
                }
            }
            out.added = now.iter().filter(|c| !charts_of(old).iter().any(|w| w.id == c.id)).cloned().collect();
            out
        })
        .collect()
}

// ---------------------------------------------------------------- pachetul

/// (id, tip, țintă internă) pentru toate relațiile unei părți, inclusiv cele externe.
fn all_rels(work: &mut Work, part: &str) -> Result<Vec<(String, String, Option<String>)>, String> {
    let path = rels_path(part);
    if !work.pkg.has(&path) && !work.added.contains(&path) {
        return Ok(Vec::new());
    }
    let doc = work.doc(&path)?;
    let dir = part.rsplit_once('/').map_or("", |p| p.0);
    Ok(doc
        .root
        .children
        .iter()
        .filter_map(|r| {
            let external = doc.attr(r, "TargetMode").as_deref() == Some("External");
            let target = xlsx_ops::resolve_zip_rel_path(dir, &doc.attr(r, "Target")?);
            Some((doc.attr(r, "Id")?, doc.attr(r, "Type")?, (!external).then_some(target)))
        })
        .collect())
}

fn add_part(work: &mut Work, name: &str, data: Vec<u8>) {
    work.added.push(name.to_string());
    work.put(name, data);
}

fn append_to_root(work: &mut Work, part: &str, xml: &str) -> Result<(), String> {
    let doc = work.doc(part)?;
    let edit = if doc.root.is_empty_tag() {
        Edit::replace(&doc.root, format!("{}{xml}</{}>", open_tag(doc.start_tag(&doc.root)), doc.root.name))
    } else {
        Edit::insert(doc.root.inner_end, xml.to_string())
    };
    let data = doc.apply(vec![edit])?;
    work.put(part, data);
    Ok(())
}

/// Relație nouă de la `part` la `target` (cale în pachet); întoarce id-ul.
fn add_rel(work: &mut Work, part: &str, kind: &str, target: &str) -> Result<String, String> {
    let taken: HashSet<String> = all_rels(work, part)?.into_iter().map(|r| r.0).collect();
    let id = (1..).map(|n| format!("rId{n}")).find(|id| !taken.contains(id)).ok_or("fără id liber")?;
    let path = rels_path(part);
    if !work.pkg.has(&path) && !work.added.contains(&path) {
        let empty = format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PKG_REL_NS}"></Relationships>"#);
        add_part(work, &path, empty.into_bytes());
    }
    let doc = work.doc(&path)?;
    let p = prefix(&doc.root);
    let xml = format!(
        r#"<{p}Relationship Id="{id}" Type="{REL_NS}/{kind}" Target="/{}"/>"#,
        escape_attr(target)
    );
    append_to_root(work, &path, &xml)?;
    Ok(id)
}

fn add_content_type(work: &mut Work, part: &str, content: &str) -> Result<(), String> {
    let types = "[Content_Types].xml";
    let p = prefix(&work.doc(types)?.root);
    append_to_root(work, types, &format!(r#"<{p}Override PartName="/{part}" ContentType="{content}"/>"#))
}

fn free_name(work: &Work, stem: &str) -> String {
    let taken: HashSet<String> =
        work.pkg.names.iter().chain(&work.added).map(|n| n.to_ascii_lowercase()).collect();
    (1..)
        .map(|n| format!("{stem}{n}.xml"))
        .find(|n| !taken.contains(&n.to_ascii_lowercase()))
        .unwrap_or_default()
}

/// Scoate din pachet părțile din `candidates` la care nu mai duce nicio relație.
fn drop_unused(work: &mut Work, candidates: &BTreeSet<String>, removed: &mut HashSet<String>) -> Result<(), String> {
    let used = work.reachable()?;
    let gone: Vec<String> = candidates.iter().filter(|c| !used.contains(*c)).cloned().collect();
    if gone.is_empty() {
        return Ok(());
    }
    let types = "[Content_Types].xml";
    let doc = work.doc(types)?;
    let edits = doc
        .root
        .children
        .iter()
        .filter(|c| doc.attr(c, "PartName").is_some_and(|n| gone.iter().any(|g| g == n.trim_start_matches('/'))))
        .map(|c| Edit::replace(c, String::new()))
        .collect();
    let data = doc.apply(edits)?;
    work.put(types, data);
    for part in gone {
        let rels = rels_path(&part);
        if work.pkg.has(&rels) {
            removed.insert(rels);
        }
        removed.insert(part);
    }
    Ok(())
}

/// Partea și tot ce pornește din ea.
fn closure(work: &mut Work, part: &str) -> Result<BTreeSet<String>, String> {
    let mut seen = BTreeSet::new();
    let mut queue = vec![part.to_string()];
    while let Some(p) = queue.pop() {
        if seen.insert(p.clone()) {
            queue.extend(all_rels(work, &p)?.into_iter().filter_map(|r| r.2));
        }
    }
    Ok(seen)
}

// ---------------------------------------------------------------- desenul

fn chart_ids(doc: &Doc, node: &Node) -> Vec<String> {
    let mut all = Vec::new();
    descendants(node, &mut all);
    all.into_iter()
        .filter(|n| local(n) == "chart")
        .filter_map(|n| {
            let tag = doc.start_tag(n);
            attr_spans(tag).into_iter().find(|a| a.name.ends_with(":id")).and_then(|a| doc.attr(n, a.name))
        })
        .collect()
}

/// Ancora care ține doar graficul `rid`.
fn anchor_of<'a>(doc: &'a Doc, rid: &str) -> Result<&'a Node, String> {
    let holds: Vec<&Node> = doc.root.children.iter().filter(|a| chart_ids(doc, a).iter().any(|i| i == rid)).collect();
    let [anchor] = holds[..] else { return Err("graficul nu are o singură ancoră".into()) };
    let mut all = Vec::new();
    descendants(anchor, &mut all);
    if !matches!(local(anchor), "twoCellAnchor" | "oneCellAnchor")
        || chart_ids(doc, anchor).len() != 1
        || all.iter().any(|n| matches!(local(n), "grpSp" | "AlternateContent" | "pic" | "sp" | "cxnSp"))
    {
        return Err("graficul e grupat cu alte obiecte".into());
    }
    Ok(anchor)
}

/// Mută și/sau redimensionează ancora; tipul ei și `editAs` rămân.
fn move_anchor(
    doc: &Doc,
    anchor: &Node,
    was: &SheetChart,
    now: &SheetChart,
    old: &Geometry,
    new: &Geometry,
) -> Result<String, String> {
    let two = local(anchor) == "twoCellAnchor";
    let mut edits: Vec<(&Node, String)> = Vec::new();
    for axis in [Axis::Row, Axis::Col] {
        let (cell, was_cell, size, was_size) = match axis {
            Axis::Row => (now.anchor.row, was.anchor.row, now.height_px, was.height_px),
            Axis::Col => (u32::from(now.anchor.col), u32::from(was.anchor.col), now.width_px, was.width_px),
        };
        let (moved, resized) = (cell != was_cell, size != was_size);
        if !moved && !resized {
            continue;
        }
        let from = marker(doc, anchor, "from", axis).ok_or("ancoră fără început")?;
        let start = if moved { (cell, 0) } else { from };
        set_marker(doc, anchor, "from", axis, start, &mut edits);
        if two {
            let to = marker(doc, anchor, "to", axis).ok_or("ancoră fără sfârșit")?;
            let length = if resized { i64::from(size) * EMU } else { old.distance(axis, from, to) };
            set_marker(doc, anchor, "to", axis, new.after(axis, start, length), &mut edits);
        } else if resized {
            let ext = anchor.children.iter().find(|c| local(c) == "ext").ok_or("ancoră fără dimensiune")?;
            let name = if matches!(axis, Axis::Row) { "cy" } else { "cx" };
            let tag = set_attr(doc.start_tag(ext), name, Some(&(i64::from(size) * EMU).to_string()));
            match edits.iter_mut().find(|e| std::ptr::eq(e.0, ext)) {
                Some(edit) => edit.1 = set_attr(&edit.1, name, Some(&(i64::from(size) * EMU).to_string())),
                None => edits.push((ext, tag)),
            }
        }
    }
    Ok(splice(doc, anchor, None, edits))
}

fn new_anchor(chart: &SheetChart, rid: &str, id: u32, geometry: &Geometry) -> String {
    let col = geometry.after(Axis::Col, (u32::from(chart.anchor.col), 0), i64::from(chart.width_px) * EMU);
    let row = geometry.after(Axis::Row, (chart.anchor.row, 0), i64::from(chart.height_px) * EMU);
    let edit_as = if chart.fixed_size { r#" editAs="oneCell""# } else { "" };
    let mark = |tag: &str, c: (u32, i64), r: (u32, i64)| {
        format!(
            "<xdr:{tag}><xdr:col>{}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{tag}>",
            c.0, c.1, r.0, r.1
        )
    };
    format!(
        r#"<xdr:twoCellAnchor xmlns:xdr="{SHEET_DRAW_NS}" xmlns:a="{DRAW_NS}"{edit_as}>{}{}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{id}" name="Grafic {id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CHART_NS}"><c:chart xmlns:c="{CHART_NS}" xmlns:r="{REL_NS}" r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#,
        mark("from", (u32::from(chart.anchor.col), 0), (chart.anchor.row, 0)),
        mark("to", col, row),
    )
}

// ---------------------------------------------------------------- XML-ul graficului

fn parse(xml: Vec<u8>) -> Result<Doc, String> {
    Doc::parse(&xml).map_err(|e| format!("grafic: {e}"))
}

fn kid<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children.iter().find(|c| local(c) == name)
}

/// Prefixul declarat pentru un spațiu de nume, pe rădăcină.
fn prefix_for(doc: &Doc, namespace: &str) -> Option<String> {
    let tag = doc.start_tag(&doc.root);
    attr_spans(tag).into_iter().find(|a| &tag[a.value.0..a.value.1] == namespace).map(|a| {
        a.name.strip_prefix("xmlns:").map_or(String::new(), |p| format!("{p}:"))
    })
}

fn edit_doc(xml: Vec<u8>, build: impl FnOnce(&Doc) -> Result<Vec<Edit>, String>) -> Result<Vec<u8>, String> {
    let doc = parse(xml)?;
    let edits = build(&doc)?;
    doc.apply(edits)
}

fn chart_node(doc: &Doc) -> Result<&Node, String> {
    kid(&doc.root, "chart").ok_or_else(|| "grafic fără <chart>".into())
}

/// Inserează `xml` înaintea primului copil cu unul dintre numele date.
fn insert_before(doc: &Doc, parent: &Node, names: &[&str], xml: String) -> Edit {
    if parent.is_empty_tag() {
        return Edit::replace(parent, format!("{}{xml}</{}>", open_tag(doc.start_tag(parent)), parent.name));
    }
    let at = parent.children.iter().find(|c| names.contains(&local(c))).map_or(parent.inner_end, |c| c.start);
    Edit::insert(at, xml)
}

/// `<c:x val="v"/>`: schimbă valoarea, sau adaugă elementul înaintea celor date.
fn set_flag(doc: &Doc, parent: &Node, name: &str, value: &str, before: &[&str]) -> Vec<Edit> {
    match kid(parent, name) {
        Some(node) => vec![Edit::start_tag(node, set_attr(doc.start_tag(node), "val", Some(value)))],
        None => {
            let p = prefix(parent);
            vec![insert_before(doc, parent, before, format!(r#"<{p}{name} val="{value}"/>"#))]
        }
    }
}

fn patch_title(xml: Vec<u8>, chart: &SheetChart) -> Result<Vec<u8>, String> {
    let text = title(chart);
    let xml = edit_doc(xml, |doc| {
        let node = chart_node(doc)?;
        let c = prefix(node);
        let old = kid(node, "title");
        if text.is_empty() {
            return Ok(old.map(|t| Edit::replace(t, String::new())).into_iter().collect());
        }
        let (a, declare) = match prefix_for(doc, DRAW_NS) {
            Some(a) => (a, String::new()),
            None => ("a:".to_string(), format!(r#" xmlns:a="{DRAW_NS}""#)),
        };
        // Formatarea rămâne: din textul bogat existent, altfel din `txPr`.
        let tx = old.and_then(|t| kid(t, "tx"));
        let rich = tx.and_then(|t| kid(t, "rich"));
        let style = rich.or_else(|| old.and_then(|t| kid(t, "txPr")));
        let inside = |node: Option<&Node>, name: &str| {
            node.and_then(|n| kid(n, name)).map(|n| doc.raw(n).to_string())
        };
        let paragraph = style.and_then(|s| kid(s, "p"));
        let run = rich.and_then(|r| {
            r.children.iter().filter(|p| local(p) == "p").find_map(|p| kid(p, "r"))
        });
        let body = inside(style, "bodyPr").unwrap_or_else(|| format!("<{a}bodyPr/>"));
        let lst = inside(style, "lstStyle").unwrap_or_default();
        let ppr = inside(paragraph, "pPr").unwrap_or_else(|| format!("<{a}pPr><{a}defRPr/></{a}pPr>"));
        let rpr = inside(run, "rPr").unwrap_or_default();
        let new_tx = format!(
            "<{c}tx{declare}><{c}rich>{body}{lst}<{a}p>{ppr}<{a}r>{rpr}<{a}t>{}</{a}t></{a}r></{a}p></{c}rich></{c}tx>",
            escape_text(text)
        );
        Ok(match old {
            None => vec![insert_before(
                doc,
                node,
                &[node.children.first().map_or("plotArea", local)],
                format!(r#"<{c}title>{new_tx}<{c}overlay val="0"/></{c}title>"#),
            )],
            Some(t) => {
                let mut edits = vec![match tx {
                    Some(tx) => Edit::replace(tx, new_tx),
                    None => insert_before(doc, t, &["layout", "overlay", "spPr", "txPr", "extLst"], new_tx),
                }];
                edits.extend(kid(t, "txPr").map(|p| Edit::replace(p, String::new())));
                edits
            }
        })
    })?;
    // Fără titlu și fără titlu automat: Excel nu pune singur numele seriei.
    let deleted = if text.is_empty() && !auto_title(chart) { "1" } else { "0" };
    edit_doc(xml, |doc| {
        let node = chart_node(doc)?;
        Ok(set_flag(doc, node, "autoTitleDeleted", deleted, &["pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea"]))
    })
}

fn patch_legend(xml: Vec<u8>, position: &str) -> Result<Vec<u8>, String> {
    let code = match position {
        "none" => None,
        "bottom" => Some("b"),
        "top" => Some("t"),
        "left" => Some("l"),
        _ => Some("r"),
    };
    edit_doc(xml, |doc| {
        let node = chart_node(doc)?;
        let c = prefix(node);
        Ok(match (kid(node, "legend"), code) {
            (Some(legend), None) => vec![Edit::replace(legend, String::new())],
            (None, None) => Vec::new(),
            (None, Some(code)) => vec![insert_before(
                doc,
                node,
                &["plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"],
                format!(r#"<{c}legend><{c}legendPos val="{code}"/><{c}overlay val="0"/></{c}legend>"#),
            )],
            (Some(legend), Some(code)) => {
                let mut edits = set_flag(doc, legend, "legendPos", code, &[legend.children.first().map_or("overlay", local)]);
                // O așezare de mână ar ține legenda pe loc.
                edits.extend(kid(legend, "layout").map(|l| Edit::replace(l, String::new())));
                edits
            }
        })
    })
}

fn series_nodes(doc: &Doc) -> Result<Vec<&Node>, String> {
    let plot = kid(chart_node(doc)?, "plotArea").ok_or("grafic fără plotArea")?;
    let kinds: Vec<&Node> = plot.children.iter().filter(|n| local(n).ends_with("Chart")).collect();
    let [kind] = kinds[..] else { return Err("grafic cu mai multe tipuri".into()) };
    Ok(kind.children.iter().filter(|n| local(n) == "ser").collect())
}

fn patch_values(xml: Vec<u8>, show: bool) -> Result<Vec<u8>, String> {
    if !show {
        return edit_doc(xml, |doc| {
            let mut all = Vec::new();
            descendants(&doc.root, &mut all);
            Ok(all
                .into_iter()
                .filter(|n| local(n) == "showVal")
                .map(|n| Edit::start_tag(n, set_attr(doc.start_tag(n), "val", Some("0"))))
                .collect())
        });
    }
    edit_doc(xml, |doc| {
        let mut edits = Vec::new();
        for series in series_nodes(doc)? {
            let c = prefix(series);
            let fresh = format!(
                r#"<{c}dLbls><{c}showLegendKey val="0"/><{c}showVal val="1"/><{c}showCatName val="0"/><{c}showSerName val="0"/><{c}showPercent val="0"/><{c}showBubbleSize val="0"/></{c}dLbls>"#
            );
            match kid(series, "dLbls") {
                None => edits.push(insert_before(
                    doc,
                    series,
                    &["trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "bubbleSize", "smooth", "extLst"],
                    fresh,
                )),
                Some(labels) if kid(labels, "delete").is_some() => edits.push(Edit::replace(labels, fresh)),
                Some(labels) => edits.extend(set_flag(
                    doc,
                    labels,
                    "showVal",
                    "1",
                    &["showCatName", "showSerName", "showPercent", "showBubbleSize", "separator", "showLeaderLines", "leaderLines", "extLst"],
                )),
            }
        }
        Ok(edits)
    })
}

// ---------------------------------------------------------------- referințe și valori memorate

/// Celulele unui interval, din model; cele din afara grilei, lipsă din model, din citirea de bază.
struct Cells<'a> {
    base: &'a SheetWorkbook,
    model: &'a SheetWorkbook,
}

impl Cells<'_> {
    fn get(&self, range: &SheetCellRangeRef) -> Result<Vec<Option<(String, bool)>>, String> {
        let rows = range.max_row.saturating_sub(range.min_row) as usize + 1;
        let cols = usize::from(range.max_col.saturating_sub(range.min_col)) + 1;
        if rows.saturating_mul(cols) > MAX_POINTS {
            return Err("serie prea lungă".into());
        }
        let find = |book: &'_ SheetWorkbook| {
            book.sheets.iter().position(|s| s.name.eq_ignore_ascii_case(&range.sheet))
        };
        let sheet = find(self.model).map(|i| &self.model.sheets[i]).ok_or("seria cere o foaie care nu există")?;
        let old = self.base.sheets.iter().find(|s| s.id == sheet.id);
        let mut out = Vec::with_capacity(rows * cols);
        for r in range.min_row..=range.max_row {
            for c in range.min_col..=range.max_col {
                let key = format!("{r},{c}");
                let cell = sheet
                    .cells
                    .get(&key)
                    .or_else(|| old.filter(|_| r >= 2000 || c >= 52).and_then(|s| s.cells.get(&key)));
                out.push(cell.and_then(shown));
            }
        }
        Ok(out)
    }
}

/// (textul memorat, e text). Formula: rezultatul calculat.
fn shown(cell: &SheetCellData) -> Option<(String, bool)> {
    if cell.raw.is_empty() {
        return None;
    }
    Some(match xlsx_ops::cell_kind(cell) {
        CellKind::Text => (cell.raw.clone(), true),
        CellKind::Bool(b) => (u8::from(b).to_string(), false),
        CellKind::Number(n) => (n.to_string(), false),
        CellKind::Formula => match cell.value.as_ref()? {
            serde_json::Value::Number(n) => (n.to_string(), false),
            serde_json::Value::Bool(b) => (u8::from(*b).to_string(), false),
            serde_json::Value::String(s) => (s.clone(), true),
            _ => return None,
        },
    })
}

/// Foaia din fața lui `!`, fără apostrofi.
fn sheet_of(formula: &str) -> Option<(String, &str)> {
    let at = formula.rfind('!')?;
    let text = &formula[..at];
    let name = match text.strip_prefix('\'').and_then(|t| t.strip_suffix('\'')) {
        Some(inner) => inner.replace("''", "'"),
        None => text.to_string(),
    };
    Some((name, text))
}

fn ref_text(range: &SheetCellRangeRef, old: &str) -> String {
    let sheet = match sheet_of(old) {
        Some((name, text)) if name.eq_ignore_ascii_case(&range.sheet) => text.to_string(),
        _ => {
            let plain = range.sheet.chars().all(|c| c.is_ascii_alphabetic() || c == '_');
            if plain && !range.sheet.is_empty() {
                range.sheet.clone()
            } else {
                format!("'{}'", range.sheet.replace('\'', "''"))
            }
        }
    };
    let cell = |r: u32, c: u16| format!("${}${}", column_letters(u32::from(c)), r + 1);
    let from = cell(range.min_row, range.min_col);
    let to = cell(range.max_row, range.max_col);
    if from == to {
        format!("{sheet}!{from}")
    } else {
        format!("{sheet}!{from}:{to}")
    }
}

/// Textul nou al unui `strRef`/`numRef` și memoria lui.
fn rewrite_ref(doc: &Doc, holder: &Node, range: Option<&SheetCellRangeRef>, cells: &Cells) -> Result<Vec<Edit>, String> {
    let Some(reference) = holder.children.iter().find(|n| matches!(local(n), "numRef" | "strRef" | "multiLvlStrRef"))
    else {
        return Err("serie fără referință".into());
    };
    let formula = kid(reference, "f").ok_or("referință fără formulă")?;
    let old = doc.text_of(formula);
    let parsed = range.ok_or("referință pe care modelul nu o are")?;
    let text = ref_text(parsed, &old);
    let same = text.replace('$', "").eq_ignore_ascii_case(&old.replace('$', ""));
    let mut edits = Vec::new();
    if !same {
        edits.push(Edit::replace(formula, with_text(doc, formula, &text)));
    }
    if local(reference) == "multiLvlStrRef" {
        return if same { Ok(edits) } else { Err("categorii pe mai multe niveluri".into()) };
    }
    let c = prefix(reference);
    let numbers = local(reference) == "numRef";
    let name = if numbers { "numCache" } else { "strCache" };
    let cache = kid(reference, name);
    let values = cells.get(parsed)?;
    let mut inner = String::new();
    if numbers {
        match cache.and_then(|n| kid(n, "formatCode")) {
            Some(code) => inner.push_str(doc.raw(code)),
            None => inner.push_str(&format!("<{c}formatCode>General</{c}formatCode>")),
        }
    }
    inner.push_str(&format!(r#"<{c}ptCount val="{}"/>"#, values.len()));
    for (i, value) in values.iter().enumerate() {
        let Some((value, is_text)) = value else { continue };
        if numbers && *is_text {
            continue;
        }
        inner.push_str(&format!(r#"<{c}pt idx="{i}"><{c}v>{}</{c}v></{c}pt>"#, escape_text(value)));
    }
    if let Some(ext) = cache.and_then(|n| kid(n, "extLst")) {
        inner.push_str(doc.raw(ext));
    }
    let xml = format!("<{c}{name}>{inner}</{c}{name}>");
    edits.push(match cache {
        Some(node) => Edit::replace(node, xml),
        None => Edit::insert(formula.end, xml),
    });
    Ok(edits)
}

/// Referințele seriilor și valorile lor memorate.
fn patch_series(xml: Vec<u8>, was: &SheetChart, now: &SheetChart, cells: &Cells) -> Result<Vec<u8>, String> {
    edit_doc(xml, |doc| {
        let series = series_nodes(doc)?;
        if series.len() != now.series.len() {
            return Err("numărul de serii nu se potrivește".into());
        }
        let mut edits = Vec::new();
        let categories_changed = was.categories_ref != now.categories_ref;
        let mut first_categories: Option<String> = None;
        for (node, wanted) in series.iter().zip(&now.series) {
            let c = prefix(node);
            let tx = kid(node, "tx");
            match (tx, &wanted.name_ref) {
                (Some(tx), Some(range)) => edits.extend(rewrite_ref(doc, tx, Some(range), cells)?),
                (Some(tx), None) if tx.children.iter().any(|n| local(n) == "strRef") => {
                    // Numele legat de o celulă, scos.
                    if was.series.iter().all(|s| s.name_ref.is_none()) {
                        return Err("nume de serie pe care citirea nu-l vede".into());
                    }
                    edits.push(Edit::replace(tx, String::new()));
                }
                (None, Some(range)) => {
                    let formula = ref_text(range, "");
                    let value = cells.get(range)?.into_iter().next().flatten().map(|v| v.0).unwrap_or_default();
                    edits.push(insert_before(
                        doc,
                        node,
                        &[node.children.iter().map(local).find(|n| !matches!(*n, "idx" | "order")).unwrap_or("extLst")],
                        format!(
                            r#"<{c}tx><{c}strRef><{c}f>{}</{c}f><{c}strCache><{c}ptCount val="1"/><{c}pt idx="0"><{c}v>{}</{c}v></{c}pt></{c}strCache></{c}strRef></{c}tx>"#,
                            escape_text(&formula),
                            escape_text(&value)
                        ),
                    ));
                }
                _ => {}
            }
            let values = kid(node, "val").or_else(|| kid(node, "yVal")).ok_or("serie fără valori")?;
            edits.extend(rewrite_ref(doc, values, Some(&wanted.values_ref), cells)?);
            if let Some(categories) = kid(node, "cat").or_else(|| kid(node, "xVal")) {
                let formula = categories
                    .children
                    .iter()
                    .find_map(|r| kid(r, "f"))
                    .map(|f| doc.text_of(f).replace('$', ""));
                if categories_changed {
                    // Modelul are un singur interval: serii cu categorii diferite s-ar uniformiza.
                    if first_categories.is_some() && first_categories != formula {
                        return Err("serii cu categorii diferite".into());
                    }
                    first_categories = formula.clone();
                    edits.extend(rewrite_ref(doc, categories, now.categories_ref.as_ref(), cells)?);
                } else if formula.is_some() {
                    // Referința rămâne; doar memoria.
                    let own = formula.as_deref().and_then(|f| own_range(f, now.categories_ref.as_ref()));
                    if let Some(range) = own {
                        edits.extend(rewrite_ref(doc, categories, Some(range), cells)?);
                    }
                }
            } else if categories_changed {
                return Err("serie fără categorii".into());
            }
        }
        Ok(edits)
    })
}

/// Intervalul din model, doar dacă e chiar cel scris în serie.
fn own_range<'a>(formula: &str, range: Option<&'a SheetCellRangeRef>) -> Option<&'a SheetCellRangeRef> {
    let range = range?;
    let (name, _) = sheet_of(formula)?;
    let area = |text: &str| text.rsplit('!').next().unwrap_or("").replace('$', "");
    (name.eq_ignore_ascii_case(&range.sheet) && area(formula).eq_ignore_ascii_case(&area(&ref_text(range, formula))))
        .then_some(range)
}

/// Lucruri din grafic pe care nici peticul, nici scriitorul nu le pot duce mai departe.
fn has_any(doc: &Doc, names: &[&str]) -> bool {
    let mut all = Vec::new();
    descendants(&doc.root, &mut all);
    all.iter().any(|n| names.contains(&local(n)))
}

fn patch_chart(xml: Vec<u8>, was: &SheetChart, now: &SheetChart, cells: &Cells) -> Result<Vec<u8>, String> {
    if has_any(&parse(xml.clone())?, &["pivotSource", "filteredBarSeries", "filteredLineSeries", "filteredPieSeries", "filteredAreaSeries", "filteredScatterSeries", "filteredSeriesTitle", "filteredCategoryTitle"]) {
        return Err("grafic pivot sau cu serii filtrate".into());
    }
    let mut xml = patch_series(xml, was, now, cells)?;
    if title(was) != title(now) || auto_title(was) != auto_title(now) {
        xml = patch_title(xml, now)?;
    }
    if legend(was) != legend(now) {
        xml = patch_legend(xml, legend(now))?;
    }
    if shows_values(was) != shows_values(now) {
        xml = patch_values(xml, shows_values(now))?;
    }
    parse(xml.clone())?;
    Ok(xml)
}

// ---------------------------------------------------------------- scriitorul

/// Șterge fișierele temporare ale graficului generat.
struct Scratch(Vec<std::path::PathBuf>);

impl Drop for Scratch {
    fn drop(&mut self) {
        for path in &self.0 {
            let _ = fs::remove_file(path);
        }
    }
}

/// `chartN.xml` de la scriitorul obișnuit, dintr-un registru temporar cu aceleași foi și doar cu
/// celulele pe care le folosește graficul (de acolo își ia valorile memorate).
fn written_chart(chart: &SheetChart, cells: &Cells, out: &Path) -> Result<Vec<u8>, String> {
    if chart.series.is_empty() {
        return Err("grafic fără serii".into());
    }
    let mut book = SheetWorkbook {
        title: "grafic".into(),
        unsupported_chart_count: None,
        sheets: cells
            .model
            .sheets
            .iter()
            .map(|s| SheetTabData {
                id: s.id.clone(),
                name: s.name.clone(),
                cells: HashMap::new(),
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: None,
                charts: None,
                structure_edited: false,
                unreadable: false,
                hidden: Default::default(),
            })
            .collect(),
    };
    let ranges: Vec<&SheetCellRangeRef> = chart
        .categories_ref
        .iter()
        .chain(chart.series.iter().flat_map(|s| s.name_ref.iter().chain([&s.values_ref])))
        .collect();
    for range in ranges {
        let values = cells.get(range)?;
        let sheet = book
            .sheets
            .iter_mut()
            .find(|s| s.name.eq_ignore_ascii_case(&range.sheet))
            .ok_or("seria cere o foaie care nu există")?;
        let keys = (range.min_row..=range.max_row).flat_map(|r| (range.min_col..=range.max_col).map(move |c| (r, c)));
        for ((r, c), value) in keys.zip(values) {
            if let Some((raw, is_text)) = value {
                sheet.cells.insert(
                    format!("{r},{c}"),
                    SheetCellData { raw, value: None, style: None, is_text, save_raw: None, value_changed: false },
                );
            }
        }
    }
    book.sheets[0].charts = Some(vec![chart.clone()]);
    let base = out.with_extension(format!("{}.grafic.patrufoi.tmp", std::process::id()));
    let (json, xlsx) = (base.with_extension("json.tmp"), base.with_extension("xlsx.tmp"));
    let _scratch = Scratch(vec![json.clone(), xlsx.clone()]);
    fs::write(&json, serde_json::to_vec(&book).map_err(|e| e.to_string())?).map_err(|e| e.to_string())?;
    xlsx_ops::xlsx_write(&json.to_string_lossy(), &xlsx.to_string_lossy())?;
    let file = fs::File::open(&xlsx).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    let mut data = Vec::new();
    archive
        .by_name("xl/charts/chart1.xml")
        .map_err(|e| format!("scriitorul n-a dat graficul: {e}"))?
        .read_to_end(&mut data)
        .map_err(|e| e.to_string())?;
    make_explicit(data)
}

/// Scriitorul lasă nescrise valorile implicite din Excel 2007. Într-un pachet salvat de un Excel mai
/// nou, ce lipsește se citește invers (axe șterse, legendă peste grafic, linii netezite), deci le scriem.
fn make_explicit(xml: Vec<u8>) -> Result<Vec<u8>, String> {
    const LABELS: [&str; 6] =
        ["showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"];
    edit_doc(xml, |doc| {
        let mut edits = Vec::new();
        let mut ensure = |parent: &Node, name: &str, value: &str, before: &[&str]| {
            if kid(parent, name).is_none() {
                edits.extend(set_flag(doc, parent, name, value, before));
            }
        };
        ensure(&doc.root, "roundedCorners", "0", &["AlternateContent", "style", "clrMapOvr", "protection", "chart"]);
        let chart = chart_node(doc)?;
        ensure(chart, "autoTitleDeleted", "0", &["pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea"]);
        // Scriitorul îl lasă pe dinafară doar când se desenează și ce e ascuns.
        ensure(chart, "plotVisOnly", "0", &["dispBlanksAs", "showDLblsOverMax", "extLst"]);
        ensure(chart, "dispBlanksAs", "gap", &["showDLblsOverMax", "extLst"]);
        let mut all = Vec::new();
        descendants(&doc.root, &mut all);
        for node in all {
            match local(node) {
                "title" | "legend" => ensure(node, "overlay", "0", &["spPr", "txPr", "extLst"]),
                "catAx" | "valAx" => {
                    ensure(node, "delete", "0", &["axPos"]);
                    ensure(node, "majorTickMark", "out", &["minorTickMark", "tickLblPos"]);
                    ensure(node, "minorTickMark", "none", &["tickLblPos"]);
                }
                kind @ ("barChart" | "lineChart" | "areaChart" | "scatterChart") => {
                    ensure(node, "varyColors", "0", &["ser", "dLbls", "dropLines", "gapWidth", "marker", "axId"]);
                    for series in node.children.iter().filter(|n| local(n) == "ser") {
                        match kind {
                            "barChart" => ensure(
                                series,
                                "invertIfNegative",
                                "0",
                                &["pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"],
                            ),
                            "lineChart" | "scatterChart" => ensure(series, "smooth", "0", &["extLst"]),
                            _ => {}
                        }
                    }
                }
                "dLbls" => {
                    for (i, name) in LABELS.iter().enumerate() {
                        let mut before = LABELS[i + 1..].to_vec();
                        before.extend(["separator", "showLeaderLines", "leaderLines", "extLst"]);
                        ensure(node, name, "0", &before);
                    }
                }
                _ => {}
            }
        }
        Ok(edits)
    })
}

// ---------------------------------------------------------------- aplicarea

/// Înlocuiește partea unui grafic cu cea de la scriitor; stilul și culorile vechi pleacă.
fn replace_chart(
    work: &mut Work,
    place: &ChartPlace,
    chart: &SheetChart,
    cells: &Cells,
    out: &Path,
    removed: &mut HashSet<String>,
) -> Result<(), String> {
    let doc = work.doc(&place.chart)?;
    if has_any(&doc, &["pivotSource", "trendline", "errBars", "dTable", "userShapes", "externalData", "blipFill", "filteredBarSeries", "filteredLineSeries", "filteredPieSeries", "filteredAreaSeries", "filteredScatterSeries", "datalabelsRange"]) {
        return Err("graficul are elemente care s-ar pierde la schimbarea tipului".into());
    }
    let rels = all_rels(work, &place.chart)?;
    if rels.iter().any(|r| !(r.1.ends_with("/chartStyle") || r.1.ends_with("/chartColorStyle")) || r.2.is_none()) {
        return Err("graficul are părți care s-ar pierde la schimbarea tipului".into());
    }
    let data = written_chart(chart, cells, out)?;
    work.put(&place.chart, data);
    if !rels.is_empty() {
        removed.insert(rels_path(&place.chart));
        let ids: Vec<String> = rels.iter().map(|r| r.0.clone()).collect();
        work.drop_rels(&place.chart, &ids)?;
    }
    drop_unused(work, &rels.into_iter().filter_map(|r| r.2).collect(), removed)
}

fn drawing_of<'a>(
    places: &'a [ChartPlace],
    id: &str,
) -> Result<&'a ChartPlace, String> {
    let place = places.iter().find(|p| p.id == id).ok_or("grafic fără loc în pachet")?;
    if places.iter().filter(|p| p.chart == place.chart).count() != 1 {
        return Err("o parte de grafic folosită de două ancore".into());
    }
    Ok(place)
}

fn sheet_drawing(work: &mut Work, sheet: &str) -> Result<Option<(String, String)>, String> {
    let doc = work.doc(sheet)?;
    let p = main_prefix(&doc, "worksheet")?;
    let Some(node) = doc.root.child(&format!("{p}drawing")) else { return Ok(None) };
    let tag = doc.start_tag(node);
    let id = attr_spans(tag).into_iter().find(|a| a.name.ends_with(":id")).and_then(|a| doc.attr(node, a.name));
    let id = id.ok_or("desen fără relație")?;
    let part = all_rels(work, sheet)?
        .into_iter()
        .find(|r| r.0 == id)
        .and_then(|r| r.2)
        .ok_or("desen fără parte")?;
    Ok(Some((id, part)))
}

#[allow(clippy::too_many_arguments)]
fn apply_sheet(
    work: &mut Work,
    sheet_path: &str,
    changes: &SheetCharts,
    places: &[ChartPlace],
    // (vechi, nou) pentru graficele cu mărime fixă, apoi pentru cele care se strâng cu celulele.
    geometry: [(&Geometry, &Geometry); 2],
    cells: &Cells,
    removed: &mut HashSet<String>,
    out: &Path,
) -> Result<(), String> {
    let geometry = |chart: &SheetChart| geometry[usize::from(!chart.fixed_size)];
    for (was, now) in &changes.changed {
        let place = drawing_of(places, &was.id)?;
        if other_shape(was, now) {
            replace_chart(work, place, now, cells, out, removed)?;
        } else if !same_content(was, now) {
            let data = work.read(&place.chart)?;
            let data = patch_chart(data, was, now, cells)?;
            work.put(&place.chart, data);
        }
        if !same_frame(was, now) {
            let doc = work.doc(&place.drawing)?;
            let anchor = anchor_of(&doc, &place.rid)?;
            let (old, new) = geometry(was);
            let xml = move_anchor(&doc, anchor, was, now, old, new)?;
            let data = doc.apply(vec![Edit::replace(anchor, xml)])?;
            work.put(&place.drawing, data);
        }
    }

    for chart in &changes.removed {
        let place = drawing_of(places, &chart.id)?;
        let doc = work.doc(&place.drawing)?;
        let anchor = anchor_of(&doc, &place.rid)?;
        let data = doc.apply(vec![Edit::replace(anchor, String::new())])?;
        work.put(&place.drawing, data);
        let parts = closure(work, &place.chart)?;
        work.drop_rels(&place.drawing, std::slice::from_ref(&place.rid))?;
        drop_unused(work, &parts, removed)?;
    }

    if !changes.added.is_empty() {
        let drawing = match sheet_drawing(work, sheet_path)? {
            Some((_, part)) => part,
            None => {
                let part = free_name(work, "xl/drawings/drawing");
                let empty = format!(
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="{SHEET_DRAW_NS}" xmlns:a="{DRAW_NS}"></xdr:wsDr>"#
                );
                add_part(work, &part, empty.into_bytes());
                add_content_type(work, &part, DRAWING_CONTENT)?;
                let rid = add_rel(work, sheet_path, "drawing", &part)?;
                let doc = work.doc(sheet_path)?;
                let p = main_prefix(&doc, "worksheet")?;
                let link = if prefix_for(&doc, REL_NS).as_deref() == Some("r:") {
                    format!(r#"<{p}drawing r:id="{rid}"/>"#)
                } else {
                    format!(r#"<{p}drawing xmlns:r="{REL_NS}" r:id="{rid}"/>"#)
                };
                let edit = insert_before(&doc, &doc.root, &AFTER_DRAWING, link);
                let data = doc.apply(vec![edit])?;
                work.put(sheet_path, data);
                part
            }
        };
        for chart in &changes.added {
            let data = written_chart(chart, cells, out)?;
            let part = free_name(work, "xl/charts/chart");
            add_part(work, &part, data);
            add_content_type(work, &part, CHART_CONTENT)?;
            let rid = add_rel(work, &drawing, "chart", &part)?;
            let doc = work.doc(&drawing)?;
            let mut all = Vec::new();
            descendants(&doc.root, &mut all);
            let id = all
                .iter()
                .filter(|n| local(n) == "cNvPr")
                .filter_map(|n| doc.attr(n, "id").and_then(|v| v.parse::<u32>().ok()))
                .max()
                .unwrap_or(1)
                .saturating_add(1);
            append_to_root(work, &drawing, &new_anchor(chart, &rid, id, geometry(chart).1))?;
        }
    }

    // Desenul rămas gol pleacă și el, cu legătura din foaie.
    if !changes.removed.is_empty() {
        if let Some((rid, part)) = sheet_drawing(work, sheet_path)? {
            let doc = work.doc(&part)?;
            if doc.root.children.is_empty() && doc.only_elements(&doc.root) && all_rels(work, &part)?.is_empty() {
                let sheet = work.doc(sheet_path)?;
                let p = main_prefix(&sheet, "worksheet")?;
                let node = sheet.root.child(&format!("{p}drawing")).ok_or("desen lipsă")?;
                let data = sheet.apply(vec![Edit::replace(node, String::new())])?;
                work.put(sheet_path, data);
                work.drop_rels(sheet_path, &[rid])?;
                drop_unused(work, &BTreeSet::from([part]), removed)?;
            }
        }
    }
    Ok(())
}

fn sheet_paths(original: &str) -> Result<Vec<String>, String> {
    let file = fs::File::open(original).map_err(|e| e.to_string())?;
    let mut archive = ZipArchive::new(file).map_err(|e| e.to_string())?;
    xlsx_ops::sheet_part_paths(&mut archive)
        .into_iter()
        .collect::<Option<_>>()
        .ok_or_else(|| "foaie fără fișier".into())
}

/// Scrie schimbările de grafice în pachet, peste ce a pregătit peticul celulelor.
#[allow(clippy::too_many_arguments)]
pub fn apply(
    work: &mut Work,
    original: &str,
    base: &SheetWorkbook,
    model: &SheetWorkbook,
    changes: &[SheetCharts],
    removed: &mut HashSet<String>,
    refitted: &HashSet<String>,
    out: &Path,
) -> Result<(), String> {
    let paths = sheet_paths(original)?;
    let places = xlsx_ops::chart_places(original)?;
    let cells = Cells { base, model };
    for (i, sheet) in changes.iter().enumerate().filter(|(_, c)| !c.is_empty()) {
        let path = paths.get(i).ok_or("foaie lipsă")?;
        let (before, after) = (Doc::parse(&work.pkg.read(path)?)?, work.doc(path)?);
        let (old, new) = (Geometry::of(&before), Geometry::of(&after));
        let (old_full, new_full) = (Geometry::unhidden(&before), Geometry::unhidden(&after));
        // Ancorele deja refăcute după ascunderi sunt în mărimile noi.
        let done = sheet_drawing(work, path)?.is_some_and(|(_, part)| refitted.contains(&part));
        let geometry = [(if done { &new } else { &old }, &new), (&old_full, &new_full)];
        apply_sheet(work, path, sheet, &places, geometry, &cells, removed, out)?;
        debug_assert_eq!(places.iter().filter(|p| p.sheet == i).count(), charts_of(&base.sheets[i]).len());
    }
    Ok(())
}

// ---------------------------------------------------------------- autoverificarea

/// Ancorele desenelor, fără cele ale graficelor din `touched`; și relațiile fără țintă.
fn survey(
    path: &str,
    touched: &HashSet<(String, String)>,
    refitted: &HashSet<String>,
) -> Result<(BTreeMap<String, usize>, BTreeSet<String>), String> {
    let mut pkg = Package::open(fs::read(path).map_err(|e| e.to_string())?)?;
    let names = pkg.names.clone();
    let mut anchors: BTreeMap<String, usize> = BTreeMap::new();
    let mut broken = BTreeSet::new();
    for name in &names {
        if name.starts_with("xl/drawings/") && name.ends_with(".xml") {
            let doc = Doc::parse(&pkg.read(name)?)?;
            for node in &doc.root.children {
                if !chart_ids(&doc, node).iter().any(|rid| touched.contains(&(name.clone(), rid.clone()))) {
                    let mut text = doc.raw(node).to_string();
                    if refitted.contains(name) {
                        for place in node.children.iter().filter(|c| matches!(local(c), "from" | "to")) {
                            text = text.replacen(doc.raw(place), "", 1);
                        }
                    }
                    *anchors.entry(format!("{name}\n{text}")).or_default() += 1;
                }
            }
        }
        if let Some(rels) = name.strip_suffix(".rels") {
            let (dir, file) = rels.rsplit_once('/').unwrap_or(("", rels));
            let dir = dir.strip_suffix("_rels").ok_or("relații într-un loc neașteptat")?.trim_end_matches('/');
            let doc = Doc::parse(&pkg.read(name)?)?;
            for rel in &doc.root.children {
                if doc.attr(rel, "TargetMode").as_deref() == Some("External") {
                    continue;
                }
                let target = xlsx_ops::resolve_zip_rel_path(dir, &doc.attr(rel, "Target").unwrap_or_default());
                if !target.starts_with('#') && !names.contains(&target) {
                    broken.insert(format!("{file}: {target}"));
                }
            }
        }
    }
    Ok((anchors, broken))
}

/// Cum ar trebui citite graficele rezultatului: în ordinea ancorelor, cele noi la coadă.
fn matches(read: &SheetChart, wanted: &SheetChart) -> bool {
    read.anchor == wanted.anchor
        && read.kind == wanted.kind
        && (title(read) == title(wanted))
        && auto_title(read) == auto_title(wanted)
        && legend(read) == legend(wanted)
        && shows_values(read) == shows_values(wanted)
        && read.options.bar_dir == wanted.options.bar_dir
        && grouping(&read.options) == grouping(&wanted.options)
        && read.series == wanted.series
        && read.categories_ref.as_ref().map(lower) == wanted.categories_ref.as_ref().map(lower)
}

fn lower(r: &SheetCellRangeRef) -> SheetCellRangeRef {
    SheetCellRangeRef { sheet: r.sheet.to_lowercase(), ..r.clone() }
}

/// Graficele recitite sunt cele din model, iar restul obiectelor din desene sunt neatinse.
pub fn verify(
    original: &str,
    candidate: &str,
    base: &SheetWorkbook,
    model: &SheetWorkbook,
    changes: &[SheetCharts],
    refitted: &HashSet<String>,
) -> Result<(), String> {
    let (before, after) =
        crate::xlsx_patch::both(|| xlsx_ops::xlsx_read(original), || xlsx_ops::xlsx_read(candidate));
    let (before, after) = (before?, after?);
    if before.unsupported_chart_count != after.unsupported_chart_count {
        return Err("alt număr de grafice necunoscute".into());
    }
    let places = xlsx_ops::chart_places(original)?;
    for (i, sheet) in base.sheets.iter().enumerate() {
        let target = model.sheets.iter().find(|s| s.id == sheet.id).ok_or("foaie lipsă")?;
        let mine = charts_of(target);
        // Un grafic care nu se mută cu celulele (`absolute`) ajunge, după ascunderi, pe altă celulă.
        let resettled = |w: &SheetChart| {
            w.fixed_size
                && changes[i].changed.iter().all(|(was, _)| was.id != w.id)
                && places.iter().any(|p| p.id == w.id && refitted.contains(&p.drawing))
        };
        let mut wanted: Vec<&SheetChart> =
            charts_of(sheet).iter().filter_map(|w| mine.iter().find(|c| c.id == w.id)).collect();
        wanted.extend(changes[i].added.iter());
        let read = after.sheets.get(i).map_or(&[][..], charts_of);
        if read.len() != wanted.len() {
            return Err(format!("foaia {}: {} grafice în loc de {}", i + 1, read.len(), wanted.len()));
        }
        for (r, w) in read.iter().zip(wanted) {
            let same = if resettled(w) {
                matches(&SheetChart { anchor: w.anchor.clone(), ..r.clone() }, w)
            } else {
                matches(r, w)
            };
            if !same {
                return Err(format!("foaia {}: grafic diferit: {r:?} / {w:?}", i + 1));
            }
        }
    }
    if changes.iter().all(SheetCharts::is_empty) {
        return Ok(());
    }
    let touched: HashSet<(String, String)> = changes
        .iter()
        .flat_map(|c| c.changed.iter().map(|x| &x.0).chain(&c.removed))
        .filter_map(|c| places.iter().find(|p| p.id == c.id))
        .map(|p| (p.drawing.clone(), p.rid.clone()))
        .collect();
    let (old_anchors, old_broken) = survey(original, &touched, refitted)?;
    let (new_anchors, new_broken) = survey(candidate, &touched, refitted)?;
    if old_anchors.iter().any(|(k, n)| new_anchors.get(k).copied().unwrap_or(0) < *n) {
        return Err("un obiect din desene s-a pierdut sau s-a schimbat".into());
    }
    if let Some(lost) = new_broken.difference(&old_broken).next() {
        return Err(format!("relație fără țintă: {lost}"));
    }
    Ok(())
}
