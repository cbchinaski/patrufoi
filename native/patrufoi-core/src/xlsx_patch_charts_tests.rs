//! Grafice salvate fără refacerea fișierului.

use super::*;
use crate::xlsx_patch_xml::Doc;
use std::collections::BTreeMap;

const KINDS: [(&str, &str, Option<&str>); 7] = [
    ("bar", "col", None),
    ("bar", "bar", Some("stacked")),
    ("line", "", None),
    ("area", "", None),
    ("pie", "", None),
    ("doughnut", "", None),
    ("scatter", "", None),
];

fn range(sheet: &str, col: u16, from: u32, to: u32) -> Value {
    json!({"sheet": sheet, "minRow": from, "maxRow": to, "minCol": col, "maxCol": col})
}

fn chart(kind: &str, i: usize) -> Value {
    let pie = matches!(kind, "pie" | "doughnut");
    let mut series = vec![json!({"nameRef": range("Date", 1, 0, 0), "valuesRef": range("Date", 1, 1, 4)})];
    if !pie {
        series.push(json!({"nameRef": range("Date", 2, 0, 0), "valuesRef": range("Date", 2, 1, 4)}));
    }
    json!({
        "id": format!("chart-nou-{i}"), "kind": kind, "title": format!("Grafic {i}"),
        "anchor": {"row": i * 16, "col": 5}, "widthPx": 448, "heightPx": 280,
        "categoriesRef": range("Date", 0, 1, 4), "series": series,
        "legend": "right", "showValues": false,
    })
}

/// Registru scris de scriitor, cu un grafic de fiecare fel; în desen se adaugă o imagine și o formă.
fn book(name: &str) -> Case {
    let dir = std::env::temp_dir().join(format!("pf-patch-src-{name}-{}", std::process::id()));
    fs::create_dir_all(&dir).unwrap();
    let mut cells = serde_json::Map::new();
    let rows = [["Luna", "Plan", "Real"], ["Ian", "10", "12"], ["Feb", "20", "18"], ["Mar", "30", "33"], ["Apr", "40", "41"]];
    for (r, row) in rows.iter().enumerate() {
        for (c, raw) in row.iter().enumerate() {
            cells.insert(format!("{r},{c}"), json!({"raw": raw}));
        }
    }
    let charts: Vec<Value> = KINDS
        .iter()
        .enumerate()
        .map(|(i, (kind, dir, grouping))| {
            let mut c = chart(kind, i);
            if *dir == "bar" {
                c["barDir"] = json!("bar");
            }
            if let Some(g) = grouping {
                c["grouping"] = json!(g);
            }
            c
        })
        .collect();
    let model = json!({"title": "g", "sheets": [
        {"id": "a", "name": "Date", "cells": cells, "charts": charts},
        {"id": "b", "name": "Alta foaie", "cells": {"0,0": {"raw": "1"}}},
    ]});
    let (json_path, xlsx) = (dir.join("m.json"), dir.join("s.xlsx"));
    fs::write(&json_path, model.to_string()).unwrap();
    xlsx_ops::xlsx_write(json_path.to_str().unwrap(), xlsx.to_str().unwrap()).unwrap();

    let mut archive = ZipArchive::new(fs::File::open(&xlsx).unwrap()).unwrap();
    let mut parts = Vec::new();
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut text = String::new();
        entry.read_to_string(&mut text).unwrap();
        if name == "xl/drawings/drawing1.xml" {
            text = text.replace("</xdr:wsDr>", &format!("{PICTURE}</xdr:wsDr>"));
        }
        if name == "xl/drawings/_rels/drawing1.xml.rels" {
            text = text.replace("</Relationships>", &format!(r#"<Relationship Id="rId99" Type="{REL}/image" Target="../media/image1.png"/></Relationships>"#));
        }
        parts.push((name, text));
    }
    parts.push(("xl/media/image1.png".into(), "nu chiar o imagine".into()));
    let _ = fs::remove_dir_all(&dir);
    Case::new(name, &parts)
}

const PICTURE: &str = r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>20</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>22</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="90" name="Poza"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId99"/></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>"#;

fn original(case: &Case, name: &str) -> String {
    Parts(case.original.clone()).get(name)
}

fn charts(case: &mut Case) -> &mut Vec<Value> {
    case.model["sheets"][0]["charts"].as_array_mut().unwrap()
}

/// `xl/charts/chartN.xml` al graficului i (ordinea de scriere).
fn part(i: usize) -> String {
    format!("xl/charts/chart{}.xml", i + 1)
}

fn untouched_except(case: &Case, out: &Parts, changed: &[usize]) {
    for i in 0..KINDS.len() {
        if !changed.contains(&i) {
            assert_eq!(out.get(&part(i)), original(case, &part(i)), "graficul {i}");
        }
    }
    assert!(out.get("xl/drawings/drawing1.xml").contains(PICTURE));
}

fn read_charts(out: &Parts) -> Vec<crate::xlsx_ops::SheetChart> {
    out.read().sheets[0].charts.clone().unwrap_or_default()
}

#[test]
fn moved_and_resized_charts_change_only_their_anchor() {
    let mut case = book("g-mutat");
    assert_eq!(charts(&mut case).len(), 7);
    for (i, c) in charts(&mut case).iter_mut().enumerate() {
        c["anchor"] = json!({"row": i * 16 + 2, "col": 9});
    }
    charts(&mut case)[2]["widthPx"] = json!(640);
    let out = case.patched();
    untouched_except(&case, &out, &[]);
    let read = read_charts(&out);
    for (i, c) in read.iter().enumerate() {
        assert_eq!((c.anchor.row, c.anchor.col), (i as u32 * 16 + 2, 9));
        assert_eq!((c.width_px, c.height_px), (if i == 2 { 640 } else { 448 }, 280), "{i}");
    }
}

#[test]
fn title_legend_and_values_are_patched_in_place_for_every_kind() {
    let mut case = book("g-petic");
    for c in charts(&mut case) {
        c["title"] = json!("Vânzări <noi> & „vechi”");
        c["legend"] = json!("bottom");
        c["showValues"] = json!(true);
    }
    let out = case.patched();
    for (i, (kind, ..)) in KINDS.iter().enumerate() {
        let (was, now) = (original(&case, &part(i)), out.get(&part(i)));
        assert!(now.contains("Vânzări &lt;noi&gt; &amp; „vechi”"), "{kind}: {now}");
        assert!(now.contains("<c:legendPos val=\"b\"/>") && now.contains("<c:showVal val=\"1\"/>"), "{kind}");
        // Ce nu s-a schimbat rămâne: axele și tipul sunt octet cu octet.
        if let (Some(a), Some(b)) = (was.find("</c:ser><c:"), was.find("</c:plotArea>")) {
            let tail = &was[was[..b].rfind("</c:ser>").unwrap().max(a)..b];
            assert!(now.contains(tail), "{kind}: axele");
        }
        Doc::parse(now.as_bytes()).unwrap();
    }
    for c in read_charts(&out) {
        assert_eq!(c.options.legend.as_deref(), Some("bottom"));
        assert_eq!(c.options.show_values, Some(true));
        assert_eq!(c.title, "Vânzări <noi> & „vechi”");
    }
    assert!(out.get("xl/drawings/drawing1.xml") == original(&case, "xl/drawings/drawing1.xml"));

    // Invers: fără legendă, fără valori, fără titlu.
    let mut case = book("g-fara");
    for c in charts(&mut case) {
        c["legend"] = json!("none");
        c["title"] = json!("");
    }
    let out = case.patched();
    for c in read_charts(&out) {
        assert_eq!((c.title.as_str(), c.options.legend.as_deref()), ("", Some("none")));
    }
}

#[test]
fn a_new_title_keeps_the_formatting_of_the_old_one() {
    let mut case = book("g-titlu");
    let styled = original(&case, &part(0)).replacen("<a:defRPr/>", r#"<a:defRPr sz="2200" i="1"/>"#, 1);
    assert_ne!(styled, original(&case, &part(0)));
    rewrite_part(&mut case, &part(0), &styled);
    charts(&mut case)[0]["title"] = json!("Altul");
    let out = case.patched();
    assert!(out.get(&part(0)).contains(r#"<a:defRPr sz="2200" i="1"/>"#));
    assert_eq!(read_charts(&out)[0].title, "Altul");
}

/// Schimbă o parte din original și recitește modelul.
fn rewrite_part(case: &mut Case, name: &str, text: &str) {
    let mut archive = ZipArchive::new(fs::File::open(&case.original).unwrap()).unwrap();
    let mut parts = BTreeMap::new();
    let mut order = Vec::new();
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).unwrap();
        let n = entry.name().unwrap().into_owned();
        let mut s = String::new();
        entry.read_to_string(&mut s).unwrap();
        order.push(n.clone());
        parts.insert(n, s);
    }
    parts.insert(name.to_string(), text.to_string());
    let mut writer = ZipWriter::new(fs::File::create(&case.original).unwrap());
    for n in order {
        writer.start_file(n.as_str(), SimpleFileOptions::default()).unwrap();
        writer.write_all(parts[&n].as_bytes()).unwrap();
    }
    writer.finish().unwrap();
    let base = xlsx_ops::xlsx_read(case.original.to_str().unwrap()).unwrap();
    case.model = serde_json::to_value(base).unwrap();
}

#[test]
fn changed_series_references_and_their_caches_follow_the_model() {
    let mut case = book("g-serii");
    for i in 0..KINDS.len() {
        let c = &mut charts(&mut case)[i];
        c["categoriesRef"] = range("Date", 0, 1, 3);
        for s in c["series"].as_array_mut().unwrap() {
            let col = s["valuesRef"]["minCol"].as_u64().unwrap() as u16;
            s["valuesRef"] = range("Date", col, 1, 3);
        }
    }
    charts(&mut case)[0]["series"][1]["nameRef"] = range("Alta foaie", 0, 0, 0);
    case.set("1,1", "111");
    let out = case.patched();
    let first = out.get(&part(0));
    assert!(first.contains("<c:f>Date!$B$2:$B$4</c:f>") && first.contains("<c:v>111</c:v>"), "{first}");
    assert!(first.contains("<c:f>'Alta foaie'!$A$1</c:f>") && first.contains(r#"<c:ptCount val="3"/>"#), "{first}");
    for c in read_charts(&out) {
        assert_eq!(c.categories_ref.unwrap().max_row, 3);
        assert!(c.series.iter().all(|s| s.values_ref.max_row == 3));
    }
}

#[test]
fn a_type_change_replaces_only_that_chart() {
    for (from, kind) in [(0, "pie"), (2, "scatter"), (4, "bar"), (6, "area"), (3, "doughnut"), (1, "line"), (5, "bar")] {
        let mut case = book(&format!("g-tip{from}"));
        let c = &mut charts(&mut case)[from];
        c["kind"] = json!(kind);
        c.as_object_mut().unwrap().remove("barDir");
        c.as_object_mut().unwrap().remove("grouping");
        let out = case.patched();
        untouched_except(&case, &out, &[from]);
        assert_eq!(out.get("xl/drawings/drawing1.xml"), original(&case, "xl/drawings/drawing1.xml"));
        let read = read_charts(&out);
        assert_eq!(read.len(), 7);
        assert_eq!(read[from].kind, kind);
        let xml = out.get(&part(from));
        assert!(xml.contains("<c:v>"), "memoria valorilor");
        // Valorile implicite sunt scrise: altfel Excel ascunde axele și netezește liniile.
        assert!(xml.contains("<c:roundedCorners val=\"0\"/>") && xml.contains("<c:overlay val=\"0\"/>"), "{xml}");
        assert_eq!(count(&xml, "Ax>"), 2 * count(&xml, "<c:delete val=\"0\"/>"), "{kind}: {xml}");
    }
}

#[test]
fn a_type_change_that_would_drop_a_trendline_is_refused() {
    let mut case = book("g-trend");
    let trended = original(&case, &part(0)).replacen("<c:cat>", r#"<c:trendline><c:trendlineType val="linear"/></c:trendline><c:cat>"#, 1);
    rewrite_part(&mut case, &part(0), &trended);
    charts(&mut case)[0]["kind"] = json!("line");
    case.refused("charts");
    // Titlul se poate petici: linia de tendință rămâne.
    charts(&mut case)[0]["kind"] = json!("bar");
    charts(&mut case)[0]["title"] = json!("Cu tendință");
    assert!(case.patched().get(&part(0)).contains("<c:trendline>"));
}

#[test]
fn new_charts_go_into_the_existing_drawing_or_a_new_one() {
    let mut case = book("g-nou");
    let added = chart("line", 7);
    charts(&mut case).push(added);
    let mut other = chart("bar", 1);
    other["id"] = json!("chart-alt");
    case.model["sheets"][1]["charts"] = json!([other]);
    let out = case.patched();
    untouched_except(&case, &out, &[]);
    assert!(out.has("xl/charts/chart8.xml") && out.has("xl/charts/chart9.xml") && out.has("xl/drawings/drawing2.xml"));
    assert!(out.get("xl/worksheets/sheet2.xml").contains("<drawing "));
    let book = out.read();
    assert_eq!(book.sheets[0].charts.as_ref().unwrap().len(), 8);
    let second = &book.sheets[1].charts.as_ref().unwrap()[0];
    assert_eq!((second.anchor.row, second.anchor.col, second.width_px, second.height_px), (16, 5, 448, 280));
    assert!(out.get("[Content_Types].xml").contains("/xl/charts/chart9.xml"));
}

#[test]
fn a_new_chart_on_a_new_sheet_and_with_inserted_rows() {
    let mut case = book("g-foaie");
    let mut added = chart("bar", 0);
    added["id"] = json!("chart-alt");
    let mut tab = json!({"id": "sheet-99", "name": "Rezumat", "cells": {}, "charts": [added]});
    case.model["sheets"].as_array_mut().unwrap().push(tab.take());
    let out = case.patched();
    let read = out.read();
    assert_eq!(read.sheets[2].charts.as_ref().unwrap().len(), 1);
    assert_eq!(read.sheets[0].charts.as_ref().unwrap().len(), 7);
}

#[test]
fn deleted_charts_leave_with_their_parts_and_an_empty_drawing_goes_too() {
    let mut case = book("g-sterge");
    charts(&mut case).remove(3);
    let out = case.patched();
    assert!(!out.has(&part(3)) && out.has("xl/media/image1.png"));
    assert!(!out.get("[Content_Types].xml").contains("chart4.xml"));
    assert_eq!(read_charts(&out).len(), 6);
    assert!(out.get("xl/drawings/drawing1.xml").contains(PICTURE));

    // Toate șterse: imaginea ține desenul.
    charts(&mut case).clear();
    let out = case.patched();
    assert!(out.get("xl/drawings/drawing1.xml").contains(PICTURE) && !out.has(&part(0)));

    // Fără imagine, desenul gol pleacă.
    let mut case = book("g-gol");
    let drawing = original(&case, "xl/drawings/drawing1.xml").replace(PICTURE, "");
    rewrite_part(&mut case, "xl/drawings/drawing1.xml", &drawing);
    let rels = original(&case, "xl/drawings/_rels/drawing1.xml.rels");
    let unused = format!(r#"<Relationship Id="rId99" Type="{REL}/image" Target="../media/image1.png"/>"#);
    rewrite_part(&mut case, "xl/drawings/_rels/drawing1.xml.rels", &rels.replace(&unused, ""));
    charts(&mut case).clear();
    let out = case.patched();
    assert!(!out.has("xl/drawings/drawing1.xml") && !out.has("xl/drawings/_rels/drawing1.xml.rels"));
    assert!(!out.get("xl/worksheets/sheet1.xml").contains("<drawing "));
    assert!(out.read().sheets[0].charts.is_none());
}

#[test]
fn a_chart_moved_by_structure_and_then_edited() {
    let mut case = book("g-structura");
    let first = json!({"axis": "row", "kind": "insert", "index": 0, "count": 2});
    case.model["sheets"][0]["structureOps"] = json!([first]);
    let cells = case.model["sheets"][0]["cells"].as_object().unwrap().clone();
    let moved: serde_json::Map<String, Value> = cells
        .into_iter()
        .map(|(k, v)| {
            let (r, c) = k.split_once(',').unwrap();
            (format!("{},{c}", r.parse::<u32>().unwrap() + 2), v)
        })
        .collect();
    case.model["sheets"][0]["cells"] = Value::Object(moved);
    let shift = |v: &mut Value| {
        v["minRow"] = json!(v["minRow"].as_u64().unwrap() + 2);
        v["maxRow"] = json!(v["maxRow"].as_u64().unwrap() + 2);
    };
    for c in charts(&mut case) {
        c["anchor"]["row"] = json!(c["anchor"]["row"].as_u64().unwrap() + 2);
        shift(&mut c["categoriesRef"]);
        for s in c["series"].as_array_mut().unwrap() {
            shift(&mut s["nameRef"]);
            shift(&mut s["valuesRef"]);
        }
    }
    charts(&mut case)[0]["title"] = json!("După inserare");
    charts(&mut case).remove(1);
    let out = case.patched();
    let read = read_charts(&out);
    assert_eq!(read.len(), 6);
    assert_eq!(read[0].title, "După inserare");
    assert!(out.get(&part(0)).contains("<c:f>Date!$B$4:$B$7</c:f>"));
    assert!(!out.has(&part(1)));
}

#[test]
fn unknown_or_doubled_ids_are_refused() {
    let mut case = book("g-id");
    charts(&mut case)[0]["id"] = json!("chart-xlsx-77");
    case.refused("charts");
    let mut case = book("g-dublu");
    let copy = charts(&mut case)[0].clone();
    charts(&mut case).push(copy);
    case.refused("charts");
}

#[test]
fn charts_the_reader_does_not_know_stay_byte_for_byte() {
    let mut case = book("g-necunoscut");
    let radar = original(&case, &part(2)).replace("c:lineChart>", "c:radarChart>");
    rewrite_part(&mut case, &part(2), &radar);
    assert_eq!(charts(&mut case).len(), 6);
    charts(&mut case).clear();
    let out = case.patched();
    assert_eq!(out.get(&part(2)), radar);
    assert!(out.get("xl/drawings/drawing1.xml").contains(PICTURE));
    assert_eq!(out.read().unsupported_chart_count, Some(1));
}

/// Rândurile cu date sunt șterse: aplicația scoate graficul din model, fișierul îl păstrează (#REF!).
#[test]
fn a_chart_that_lost_its_data_to_deleted_rows_is_kept() {
    let mut case = book("g-fara-date");
    case.model["sheets"][0]["structureOps"] = json!([{"axis": "row", "kind": "delete", "index": 1, "count": 4}]);
    case.model["sheets"][0]["cells"].as_object_mut().unwrap().retain(|key, _| key.starts_with("0,"));
    case.model["sheets"][0]["charts"] = json!([]);
    let out = case.patched();
    for i in 0..KINDS.len() {
        assert!(out.get(&part(i)).contains("#REF!"), "{i}");
    }
}

/// Un grafic `absolute` rămâne pe loc când rândurile de deasupra lui se ascund, deci ancora trece mai jos.
#[test]
fn an_absolute_chart_is_reanchored_when_rows_are_hidden() {
    let mut case = book("g-absolut");
    let name = "xl/drawings/drawing1.xml";
    let text = original(&case, name);
    let at = text[..text.rfind("<c:chart").unwrap()].rfind("<xdr:twoCellAnchor").unwrap();
    let end = at + text[at..].find('>').unwrap();
    let absolute = format!("{}<xdr:twoCellAnchor editAs=\"absolute\"{}", &text[..at], &text[end..]);
    rewrite_part(&mut case, name, &absolute);
    let last = charts(&mut case).last().unwrap().clone();
    let row = last["anchor"]["row"].as_u64().unwrap() as u32;
    assert!(row > 10);
    case.model["sheets"][0]["hiddenRows"] = json!([[2, 4]]);
    let read = read_charts(&case.patched());
    let chart = read.last().unwrap();
    assert_eq!(chart.anchor.row, row + 3);
    assert_eq!(json!(chart.height_px), last["heightPx"]);
}
