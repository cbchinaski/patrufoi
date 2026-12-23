//! Salvarea cu rânduri, coloane și foi modificate. Modelul e mutat aici ca în aplicație.

use super::*;
use crate::xlsx_restruct_ref::{map_point, Axis, Changes, Op, SheetChange};

const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";

fn relations(list: &[(&str, &str, &str)]) -> String {
    let items: String = list
        .iter()
        .map(|(id, kind, target)| {
            let mode = if target.starts_with("http") { " TargetMode=\"External\"" } else { "" };
            format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"{mode}/>"#)
        })
        .collect();
    format!(r#"<?xml version="1.0"?><Relationships xmlns="{PKG}/relationships">{items}</Relationships>"#)
}

fn anchor(edit_as: &str, from: (u32, u32), to: (u32, u32), name: &str) -> String {
    let mark = |tag: &str, (col, row): (u32, u32)| {
        format!("<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:{tag}>")
    };
    format!(
        r#"<xdr:twoCellAnchor editAs="{edit_as}">{}{}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>"#,
        mark("from", from),
        mark("to", to)
    )
}

/// „Date”: tabel cu totaluri pe A1:C5, formule, formatări, validări, note, desen, nume; „Note”; „Extra”.
fn book() -> Vec<(String, String)> {
    let part = |n: &str, x: String| (n.to_string(), x);
    let cells = |rows: &[(u32, &str)]| -> String {
        rows.iter().map(|(r, xml)| format!(r#"<row r="{r}" spans="1:6">{xml}</row>"#)).collect()
    };
    let text = |at: &str, t: &str| format!(r#"<c r="{at}" t="inlineStr"><is><t>{t}</t></is></c>"#);
    let data = cells(&[
        (1, &(text("A1", "Nume") + &text("B1", "Cant") + &text("C1", "Preț"))),
        (2, &(text("A2", "a") + r#"<c r="B2"><v>1</v></c><c r="C2"><v>10</v></c><c r="E2"><f t="shared" ref="E2:E4" si="0">B2*C2</f><v>10</v></c>"#)),
        (3, &(text("A3", "b") + r#"<c r="B3"><v>2</v></c><c r="C3"><v>20</v></c><c r="E3"><f t="shared" si="0"/><v>40</v></c>"#)),
        (4, &(text("A4", "c") + r#"<c r="B4"><v>3</v></c><c r="C4"><v>30</v></c><c r="E4"><f t="shared" si="0"/><v>90</v></c>"#)),
        (5, &(text("A5", "Total") + r#"<c r="C5"><f>SUBTOTAL(109,Tabel1[Preț])</f><v>60</v></c>"#)),
        (8, r#"<c r="A8"><f>SUM(B2:B4)+Note!A1</f><v>6</v></c><c r="G8"><f t="array" ref="G8:H8">B2:C2*2</f><v>2</v></c><c r="H8"><v>20</v></c>"#),
    ]);
    let sheet1 = format!(
        r#"<?xml version="1.0"?><worksheet xmlns="{MAIN_NS}" xmlns:r="{REL}"><dimension ref="A1:F12"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B4" sqref="B4:C4"/></sheetView></sheetViews><cols><col min="2" max="3" width="14" customWidth="1"/><col min="5" max="5" width="20" customWidth="1"/></cols><sheetData>{data}</sheetData><protectedRanges><protectedRange sqref="B2:C4" name="zona"/></protectedRanges><mergeCells count="2"><mergeCell ref="A10:C11"/><mergeCell ref="E10:F10"/></mergeCells><conditionalFormatting sqref="B2:B4 E2:E4"><cfRule type="expression" priority="1" dxfId="0"><formula>AND(B2&gt;$C$2,Note!$A$1&gt;0)</formula></cfRule></conditionalFormatting><dataValidations count="2"><dataValidation type="list" sqref="A2:A4"><formula1>$F$2:$F$4</formula1></dataValidation><dataValidation type="whole" sqref="F12"><formula1>B8</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A3" r:id="rId4"/><hyperlink ref="A4" location="Note!A1"/></hyperlinks><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><rowBreaks count="1" manualBreakCount="1"><brk id="6" max="16383" man="1"/></rowBreaks><ignoredErrors><ignoredError sqref="B2:B4" numberStoredAsText="1"/></ignoredErrors><drawing r:id="rId1"/><legacyDrawing r:id="rId3"/><tableParts count="1"><tablePart r:id="rId5"/></tableParts><extLst><ext uri="{{78C0}}" xmlns:x14="{X14}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="{XM}"><x14:cfRule type="expression" priority="2"><xm:f>$B2&gt;1</xm:f></x14:cfRule><xm:sqref>C2:C4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>"#
    );
    let chart = format!(
        r#"<?xml version="1.0"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Date!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Date!$B$2:$B$4</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
    );
    let frame = r#"<xdr:twoCellAnchor><xdr:from><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="9" name="Grafic"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#;
    let drawing = format!(
        r#"<?xml version="1.0"?><xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}">{}{}{}{frame}</xdr:wsDr>"#,
        anchor("twoCell", (1, 2), (3, 6), "doua"),
        anchor("oneCell", (1, 2), (3, 6), "una"),
        anchor("absolute", (1, 2), (3, 6), "fix"),
    );
    let note = |row: u32| {
        format!(r##"<v:shape id="s{row}" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Anchor>2, 15, {row}, 10, 4, 15, {}, 4</x:Anchor><x:Row>{row}</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>"##, row + 3)
    };
    let vml = format!(
        r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202"></v:shapetype>{}{}</xml>"#,
        note(1),
        note(3)
    );
    let sheet_rels = relations(&[
        ("rId1", "drawing", "../drawings/drawing1.xml"),
        ("rId2", "comments", "../comments1.xml"),
        ("rId3", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
        ("rId4", "hyperlink", "http://exemplu.invalid/"),
        ("rId5", "table", "../tables/table1.xml"),
    ]);
    let workbook = format!(
        r#"<?xml version="1.0"?><workbook xmlns="{MAIN_NS}" xmlns:r="{REL}"><bookViews><workbookView activeTab="1"/></bookViews><sheets><sheet name="Date" sheetId="1" r:id="rId1"/><sheet name="Note" sheetId="2" r:id="rId2"/><sheet name="Extra" sheetId="3" r:id="rId3"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Date!$A$1:$F$12</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">Date!$1:$1</definedName><definedName name="local" localSheetId="2">Extra!$A$1</definedName><definedName name="cant">Date!$B$2:$B$4</definedName><definedName name="altul">Extra!$A$1</definedName><definedName name="peNote" localSheetId="1">Note!$A$1</definedName></definedNames></workbook>"#
    );
    let sheet = |body: &str| format!(r#"<?xml version="1.0"?><worksheet xmlns="{MAIN_NS}" xmlns:r="{REL}"><sheetData>{body}</sheetData></worksheet>"#);
    vec![
        part("[Content_Types].xml", format!(
            r#"<?xml version="1.0"?><Types xmlns="{PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/workbook.xml" ContentType="{KIND}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="{KIND}.worksheet+xml"/><Override PartName="/xl/calcChain.xml" ContentType="{KIND}.calcChain+xml"/></Types>"#)),
        part("_rels/.rels", relations(&[("rId1", "officeDocument", "xl/workbook.xml")])),
        part("xl/workbook.xml", workbook),
        part("xl/_rels/workbook.xml.rels", relations(&[
            ("rId1", "worksheet", "worksheets/sheet1.xml"),
            ("rId2", "worksheet", "worksheets/sheet2.xml"),
            ("rId3", "worksheet", "worksheets/sheet3.xml"),
            ("rId4", "styles", "styles.xml"),
            ("rId5", "calcChain", "calcChain.xml"),
        ])),
        part("xl/styles.xml", part_of(&fixture(), "xl/styles.xml")),
        part("xl/calcChain.xml", format!(r#"<calcChain xmlns="{MAIN_NS}"><c r="A8" i="1"/></calcChain>"#)),
        part("xl/worksheets/sheet1.xml", sheet1),
        part("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels),
        part("xl/worksheets/sheet2.xml", sheet(r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUM(Date!B2:B4)+cant</f><v>6</v></c><c r="C1"><f>Extra!A1+Date!C4</f><v>30</v></c></row>"#)),
        part("xl/worksheets/sheet3.xml", sheet(r#"<row r="1"><c r="A1"><v>5</v></c></row>"#)),
        part("xl/drawings/drawing1.xml", drawing),
        part("xl/drawings/_rels/drawing1.xml.rels", relations(&[("rId1", "chart", "../charts/chart1.xml")])),
        part("xl/charts/chart1.xml", chart),
        part("xl/comments1.xml", format!(
            r#"<comments xmlns="{MAIN_NS}"><authors><author>x</author></authors><commentList><comment ref="B2" authorId="0"><text><t>unu</t></text></comment><comment ref="B4" authorId="0"><text><t>doi</t></text></comment></commentList></comments>"#)),
        part("xl/drawings/vmlDrawing1.vml", vml),
        part("xl/tables/table1.xml", format!(
            r#"<table xmlns="{MAIN_NS}" id="1" name="Tabel1" displayName="Tabel1" ref="A1:C5" totalsRowCount="1"><autoFilter ref="A1:C4"><filterColumn colId="2"/></autoFilter><tableColumns count="3"><tableColumn id="1" name="Nume" totalsRowLabel="Total"/><tableColumn id="2" name="Cant"/><tableColumn id="3" name="Preț" totalsRowFunction="sum"/></tableColumns></table>"#)),
    ]
}

fn op(axis: &str, kind: &str, index: u32, count: u32) -> Value {
    json!({ "axis": axis, "kind": kind, "index": index, "count": count })
}

fn native(value: &Value) -> Op {
    Op {
        axis: if value["axis"] == "row" { Axis::Row } else { Axis::Col },
        insert: value["kind"] == "insert",
        index: value["index"].as_u64().unwrap() as u32,
        count: value["count"].as_u64().unwrap() as u32,
    }
}

/// Toate formulele modelului, prin aceleași reguli ca în aplicație.
fn rewrite_formulas(model: &mut Value, changes: &Changes) {
    for sheet in model["sheets"].as_array_mut().unwrap() {
        let home = changes.find(sheet["name"].as_str().unwrap());
        for cell in sheet["cells"].as_object_mut().unwrap().values_mut() {
            let raw = cell["raw"].as_str().unwrap().to_string();
            if cell["isText"] != json!(true) && raw.starts_with('=') {
                if let Ok(Some(new)) = changes.rewrite(&raw[1..], home, false) {
                    cell["raw"] = json!(format!("={new}"));
                }
            }
        }
    }
}

fn names(model: &Value) -> Changes {
    let sheets = model["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .map(|s| SheetChange { name: s["name"].as_str().unwrap().into(), ..SheetChange::default() })
        .collect();
    Changes { sheets, reordered: false }
}

/// Inserare sau ștergere, ca în aplicație.
fn apply(case: &mut Case, sheet: usize, value: Value) {
    let one = native(&value);
    let mut changes = names(&case.model);
    changes.sheets[sheet].ops = vec![one];
    rewrite_formulas(&mut case.model, &changes);
    let target = &mut case.model["sheets"][sheet];
    let moved = |r: u32, c: u32| Some((map_point(&[one], Axis::Row, r)?, map_point(&[one], Axis::Col, c)?));
    let mut cells = serde_json::Map::new();
    for (key, cell) in target["cells"].as_object().unwrap() {
        let (r, c) = key.split_once(',').unwrap();
        if let Some((r, c)) = moved(r.parse().unwrap(), c.parse().unwrap()) {
            cells.insert(format!("{r},{c}"), cell.clone());
        }
    }
    target["cells"] = Value::Object(cells);
    for (field, axis) in [("colWidths", Axis::Col), ("rowHeights", Axis::Row)] {
        if let Some(map) = target[field].as_object() {
            let out: serde_json::Map<String, Value> = map
                .iter()
                .filter_map(|(k, v)| Some((map_point(&[one], axis, k.parse().unwrap())?.to_string(), v.clone())))
                .collect();
            target[field] = Value::Object(out);
        }
    }
    if let Some(list) = target["merges"].as_array() {
        let out: Vec<Value> = list
            .iter()
            .filter_map(|m| {
                let n = |k: &str| m[k].as_u64().unwrap() as u32;
                let rows = crate::xlsx_restruct_ref::map_span(&[one], Axis::Row, n("startRow"), n("endRow"))?;
                let cols = crate::xlsx_restruct_ref::map_span(&[one], Axis::Col, n("startCol"), n("endCol"))?;
                Some(json!({"startRow": rows.0, "endRow": rows.1, "startCol": cols.0, "endCol": cols.1}))
            })
            .collect();
        target["merges"] = json!(out);
    }
    match target["structureOps"].as_array_mut() {
        Some(list) => list.push(value),
        None => target["structureOps"] = json!([value]),
    }
}

fn rename(case: &mut Case, sheet: usize, name: &str) {
    let mut changes = names(&case.model);
    changes.sheets[sheet].new_name = Some(name.into());
    rewrite_formulas(&mut case.model, &changes);
    case.model["sheets"][sheet]["name"] = json!(name);
}

fn remove(case: &mut Case, sheet: usize) {
    let mut changes = names(&case.model);
    changes.sheets[sheet].removed = true;
    rewrite_formulas(&mut case.model, &changes);
    case.model["sheets"].as_array_mut().unwrap().remove(sheet);
}

fn refused(case: &Case, reasons: &[&str]) {
    let (result, out) = case.run();
    match result {
        PatchOutcome::NeedsRewrite { reasons: got } => assert_eq!(got, reasons),
        other => panic!("{other:?}"),
    }
    assert!(!out.exists());
}

fn has(xml: &str, needle: &str) {
    assert!(xml.contains(needle), "lipsește {needle}\n{xml}");
}

fn raw<'a>(book: &'a SheetWorkbook, sheet: usize, key: &str) -> &'a str {
    book.sheets[sheet].cells.get(key).map_or("", |c| c.raw.as_str())
}

#[test]
fn inserted_rows_move_everything_on_the_sheet() {
    let mut case = Case::new("rand-nou", &book());
    apply(&mut case, 0, op("row", "insert", 2, 2));
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    for needle in [
        r#"<dimension ref="A1:F14"/>"#,
        r#"<protectedRange sqref="B2:C6""#,
        r#"<mergeCell ref="A12:C13"/>"#,
        r#"<conditionalFormatting sqref="B2:B6 E2:E6">"#,
        r#"<formula>AND(B2&gt;$C$2,Note!$A$1&gt;0)</formula>"#,
        r#"sqref="A2:A6"><formula1>$F$2:$F$6</formula1>"#,
        r#"sqref="F14"><formula1>B10</formula1>"#,
        r#"<hyperlink ref="A5" r:id="rId4"/>"#,
        r#"<hyperlink ref="A6" location="Note!A1"/>"#,
        r#"<brk id="8""#,
        r#"<ignoredError sqref="B2:B6""#,
        r#"<xm:sqref>C2:C6</xm:sqref>"#,
        r#"<xm:f>$B2&gt;1</xm:f>"#,
        r#"<selection pane="bottomLeft" activeCell="B6" sqref="B6:C6"/>"#,
        r#"ySplit="1""#,
        r#"<c r="E5"><f>B5*C5</f>"#,
        r#"<f t="array" ref="G10:H10">B2:C2*2</f>"#,
        r#"<f>SUM(B2:B6)+Note!A1</f>"#,
        r#"<f>SUBTOTAL(109,Tabel1[Preț])</f>"#,
    ] {
        has(&sheet, needle);
    }
    assert!(!sheet.contains("spans="));
    let drawing = out.get("xl/drawings/drawing1.xml");
    let rows: Vec<&str> = drawing.split("<xdr:row>").skip(1).map(|s| s.split('<').next().unwrap()).collect();
    // doua: se întinde; una: se mută fără să crească; fix: stă; graficul: se întinde.
    assert_eq!(rows, ["4", "8", "4", "8", "2", "6", "4", "16"]);
    let comments = out.get("xl/comments1.xml");
    has(&comments, r#"<comment ref="B2""#);
    has(&comments, r#"<comment ref="B6""#);
    let vml = out.get("xl/drawings/vmlDrawing1.vml");
    has(&vml, "<x:Row>5</x:Row>");
    has(&vml, "2, 15, 5, 10, 4, 15, 8, 4");
    let table = out.get("xl/tables/table1.xml");
    has(&table, r#"ref="A1:C7""#);
    has(&table, r#"<autoFilter ref="A1:C6">"#);
    let workbook = out.get("xl/workbook.xml");
    for needle in ["Date!$A$1:$F$14", "Date!$1:$1", ">Date!$B$2:$B$6<", r#"fullCalcOnLoad="1""#] {
        has(&workbook, needle);
    }
    has(&out.get("xl/charts/chart1.xml"), "<c:f>Date!$B$2:$B$6</c:f>");
    has(&out.get("xl/worksheets/sheet2.xml"), "<f>SUM(Date!B2:B6)+cant</f>");
    has(&out.get("xl/worksheets/sheet2.xml"), "<f>Extra!A1+Date!C6</f>");
    assert!(!out.has("xl/calcChain.xml"));
    let read = out.read();
    assert_eq!(raw(&read, 0, "4,4"), "=B5*C5");
    assert_eq!(raw(&read, 0, "4,0"), "b");
    assert_eq!(raw(&read, 0, "2,0"), "");
}

#[test]
fn deleted_rows_and_columns_shrink_areas_and_drop_notes() {
    let mut case = Case::new("sterge", &book());
    apply(&mut case, 0, op("row", "delete", 1, 1));
    apply(&mut case, 0, op("col", "delete", 3, 1));
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    for needle in [
        r#"<conditionalFormatting sqref="B2:B3 D2:D3">"#,
        // Rândul colțului dispare: formula relativă trece la noul colț, referința absolută se rupe.
        "<formula>AND(B2&gt;#REF!,Note!$A$1&gt;0)</formula>",
        r#"<mergeCell ref="D9:E9"/>"#,
        r#"<f>B2*C2</f>"#,
        r#"<xm:f>$B2&gt;1</xm:f>"#,
        r#"<col min="4" max="4" width="20""#,
    ] {
        has(&sheet, needle);
    }
    let comments = out.get("xl/comments1.xml");
    assert_eq!(count(&comments, "<comment "), 1);
    has(&comments, r#"ref="B3""#);
    let vml = out.get("xl/drawings/vmlDrawing1.vml");
    assert_eq!(count(&vml, "<v:shape "), 1);
    has(&vml, "<x:Row>2</x:Row>");
    has(&out.get("xl/tables/table1.xml"), r#"ref="A1:C4""#);
}

#[test]
fn table_columns_follow_inserted_and_deleted_columns() {
    let mut case = Case::new("coloane-tabel", &book());
    apply(&mut case, 0, op("col", "insert", 1, 1));
    let out = case.patched();
    let table = out.get("xl/tables/table1.xml");
    has(&table, r#"ref="A1:D5""#);
    has(&table, r#"<tableColumns count="4">"#);
    has(&table, r#"<tableColumn id="4" name="Coloană1"/>"#);
    has(&table, r#"<filterColumn colId="3"/>"#);
    assert_eq!(raw(&out.read(), 0, "0,1"), "Coloană1");

    let mut case = Case::new("coloana-scoasa", &book());
    apply(&mut case, 0, op("col", "delete", 1, 1));
    let out = case.patched();
    let table = out.get("xl/tables/table1.xml");
    has(&table, r#"<tableColumns count="2">"#);
    has(&table, r#"<filterColumn colId="1"/>"#);

    // Coloana folosită în formule nu se poate scoate.
    let mut parts = book();
    with(&mut parts, "xl/worksheets/sheet2.xml", "SUM(Date!B2:B4)+cant", "SUM(Tabel1[Preț])");
    let mut case = Case::new("coloana-folosita", &parts);
    apply(&mut case, 0, op("col", "delete", 2, 1));
    refused(&case, &["structure", "unsupported"]);
}

#[test]
fn a_renamed_sheet_is_renamed_everywhere() {
    let mut case = Case::new("redenumire", &book());
    rename(&mut case, 0, "Alte date");
    let out = case.patched();
    has(&out.get("xl/workbook.xml"), r#"<sheet name="Alte date""#);
    has(&out.get("xl/workbook.xml"), ">'Alte date'!$B$2:$B$4<");
    has(&out.get("xl/charts/chart1.xml"), "<c:f>'Alte date'!$B$2:$B$4</c:f>");
    has(&out.get("xl/worksheets/sheet2.xml"), "<f>SUM('Alte date'!B2:B4)+cant</f>");
    // Grupul partajat de pe foaie nu s-a schimbat, deci rămâne cum era.
    has(&out.get("xl/worksheets/sheet1.xml"), r#"<f t="shared" ref="E2:E4" si="0">B2*C2</f>"#);
}

#[test]
fn a_removed_sheet_takes_its_parts_and_leaves_ref_errors() {
    let mut case = Case::new("stergere-foaie", &book());
    remove(&mut case, 2);
    let out = case.patched();
    assert!(!out.has("xl/worksheets/sheet3.xml"));
    let types = out.get("[Content_Types].xml");
    assert!(!types.contains("sheet3"), "{types}");
    let workbook = out.get("xl/workbook.xml");
    assert!(!workbook.contains(r#"name="Extra""#) && !workbook.contains(r#"name="local""#), "{workbook}");
    has(&workbook, ">#REF!<");
    has(&out.get("xl/worksheets/sheet2.xml"), "<f>#REF!+Date!C4</f>");

    let mut case = Case::new("stergere-prima", &book());
    remove(&mut case, 0);
    let out = case.patched();
    for part in ["xl/drawings/drawing1.xml", "xl/charts/chart1.xml", "xl/comments1.xml", "xl/tables/table1.xml"] {
        assert!(!out.has(part), "{part}");
    }
    let workbook = out.get("xl/workbook.xml");
    has(&workbook, r#"<definedName name="local" localSheetId="1">"#);
    has(&workbook, r#"<definedName name="peNote" localSheetId="0">"#);
    has(&workbook, r#"activeTab="0""#);
}

#[test]
fn added_and_moved_sheets() {
    let mut case = Case::new("foaie-noua", &book());
    let sheets = case.model["sheets"].as_array_mut().unwrap();
    sheets.reverse();
    sheets.insert(1, json!({"id": "sheet-99", "name": "Nouă", "cells": {"0,0": {"raw": "salut"}, "1,0": {"raw": "=Date!B2"}},
        "colWidths": {"0": 90}}));
    let out = case.patched();
    let workbook = out.get("xl/workbook.xml");
    let order: Vec<&str> = workbook.split("<sheet name=\"").skip(1).map(|s| s.split('"').next().unwrap()).collect();
    assert_eq!(order, ["Extra", "Nouă", "Note", "Date"]);
    has(&workbook, r#"<definedName name="local" localSheetId="0">"#);
    has(&workbook, r#"<definedName name="_xlnm.Print_Area" localSheetId="3">"#);
    has(&workbook, r#"activeTab="2""#);
    has(&out.get("[Content_Types].xml"), "/xl/worksheets/sheet4.xml");
    let read = out.read();
    assert_eq!(raw(&read, 1, "0,0"), "salut");
    assert_eq!(raw(&read, 1, "1,0"), "=Date!B2");
}

/// Unele programe declară prefixul relației pe fiecare `<sheet>`; foaia nouă trebuie să-l declare și ea.
#[test]
fn an_added_sheet_declares_its_relation_prefix() {
    let mut parts = book();
    let workbook = parts.iter_mut().find(|p| p.0 == "xl/workbook.xml").unwrap();
    let on_root = format!(r#" xmlns:r="{REL}""#);
    workbook.1 = workbook.1.replace(&on_root, "").replace("<sheet name", &format!("<sheet{on_root} name"));
    let mut case = Case::new("prefix-pe-foaie", &parts);
    case.model["sheets"].as_array_mut().unwrap().push(json!({"id": "sheet-99", "name": "Nouă", "cells": {}}));
    let xml = case.patched().get("xl/workbook.xml");
    assert_eq!(crate::xlsx_patch_xml::undeclared_prefix(xml.as_bytes()), Ok(None), "{xml}");
    let broken = xml.replacen(&on_root, "", 1);
    assert_eq!(crate::xlsx_patch_xml::undeclared_prefix(broken.as_bytes()), Ok(Some("r".to_string())));
}

#[test]
fn rows_outside_the_grid_survive() {
    let rows: String = (1..=2500)
        .map(|r| {
            let height = if r % 500 == 0 { r#" ht="30" customHeight="1""# } else { "" };
            format!(r#"<row r="{r}"{height}><c r="A{r}"><v>{r}</v></c><c r="B{r}"><f>A{r}*2</f><v>{}</v></c></row>"#, r * 2)
        })
        .collect();
    let mut parts = fixture();
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN_NS}"><sheetData>{rows}</sheetData><mergeCells count="2"><mergeCell ref="D2400:E2401"/><mergeCell ref="D1998:D2003"/></mergeCells></worksheet>"#
    );
    parts.iter_mut().find(|p| p.0 == "xl/worksheets/sheet2.xml").unwrap().1 = sheet;
    for drop_hidden in [false, true] {
        let mut case = Case::new("2500", &parts);
        apply(&mut case, 1, op("row", "delete", 1000, 3));
        apply(&mut case, 1, op("row", "insert", 1500, 5));
        if drop_hidden {
            // Ce e dincolo de grilă poate lipsi din model: nu înseamnă că omul a șters.
            let cells = case.model["sheets"][1]["cells"].as_object_mut().unwrap();
            cells.retain(|k, _| k.split(',').next().unwrap().parse::<u32>().unwrap() < 2000);
            let merges = case.model["sheets"][1]["merges"].as_array_mut().unwrap();
            merges.retain(|m| m["startRow"].as_u64().unwrap() < 2000);
            case.model["sheets"][1]["rowHeights"] = json!({});
        }
        let out = case.patched();
        let read = out.read();
        let sheet = &read.sheets[1];
        let expected: Vec<u32> = (1..=2500).filter(|r| !(1001..=1003).contains(r)).collect();
        for (i, &old) in expected.iter().enumerate() {
            let at = if i < 1500 { i } else { i + 5 } as u32;
            assert_eq!(raw(&read, 1, &format!("{at},0")), old.to_string(), "rândul {at}");
            assert_eq!(raw(&read, 1, &format!("{at},1")), format!("=A{0}*2", at + 1), "rândul {at}");
        }
        assert_eq!(sheet.cells.values().filter(|c| !c.raw.is_empty()).count(), 2 * expected.len());
        assert_eq!(sheet.merges.as_ref().unwrap().len(), 2, "{drop_hidden}");
        let xml = out.get("xl/worksheets/sheet2.xml");
        has(&xml, r#"<mergeCell ref="D2402:E2403"/>"#);
        // Rândurile cu înălțime care ies din grilă o păstrează; cel șters de om în grilă nu.
        assert!(sheet.row_heights.as_ref().unwrap().contains_key(&2001));
    }
}

#[test]
fn what_cannot_be_moved_safely_is_refused() {
    let unsupported: &[&str] = &["structure", "unsupported"];
    // Rândul de antet al tabelului; o matrice tăiată; toate datele tabelului.
    for one in [op("row", "delete", 0, 1), op("col", "insert", 7, 1), op("row", "delete", 1, 3)] {
        let mut case = Case::new("refuz-op", &book());
        apply(&mut case, 0, one);
        refused(&case, unsupported);
    }
    for (name, from, to) in [
        ("scenarii", "<protectedRanges>", "<scenarios/><protectedRanges>"),
        ("control", "<drawing r:id", "<controls/><drawing r:id"),
        ("tabel-date", r#"<f>SUBTOTAL(109,Tabel1[Preț])</f>"#, r#"<f t="dataTable" ref="C5" r1="A1"/>"#),
        ("formula-3d", "SUM(B2:B4)+Note!A1", "SUM(Date:Note!B2)"),
    ] {
        let mut parts = book();
        with(&mut parts, "xl/worksheets/sheet1.xml", from, to);
        let mut case = Case::new(name, &parts);
        apply(&mut case, 0, op("row", "insert", 6, 1));
        refused(&case, unsupported);
    }
    let mut case = Case::new("nume-dublu", &book());
    case.model["sheets"][1]["name"] = json!("date");
    refused(&case, &["sheet-renamed", "unsupported"]);

    let mut parts = book();
    for name in ["Date", "Note"] {
        with(&mut parts, "xl/workbook.xml", &format!(r#"name="{name}" "#), &format!(r#"name="{name}" state="hidden" "#));
    }
    let mut case = Case::new("fara-foaie", &parts);
    remove(&mut case, 2);
    refused(&case, &["sheet-removed", "unsupported"]);

    let mut case = Case::new("fara-lista", &book());
    case.model["sheets"][0]["structureEdited"] = json!(true);
    refused(&case, &["structure"]);
    case.model["sheets"][1]["name"] = json!("Altfel");
    refused(&case, &["structure"]);
}

#[test]
fn a_chart_moved_only_by_the_operation_is_not_a_change() {
    let mut case = Case::new("grafic", &book());
    assert!(case.model["sheets"][0]["charts"].is_array(), "graficul trebuie citit");
    apply(&mut case, 0, op("row", "insert", 0, 3));
    let chart = &mut case.model["sheets"][0]["charts"][0];
    // Ca în aplicație: ancora și zonele se mută, dimensiunea nu.
    chart["anchor"]["row"] = json!(chart["anchor"]["row"].as_u64().unwrap() + 3);
    for series in chart["series"].as_array_mut().unwrap() {
        for field in ["minRow", "maxRow"] {
            series["valuesRef"][field] = json!(series["valuesRef"][field].as_u64().unwrap() + 3);
        }
    }
    for field in ["minRow", "maxRow"] {
        chart["categoriesRef"][field] = json!(chart["categoriesRef"][field].as_u64().unwrap() + 3);
    }
    let out = case.patched();
    has(&out.get("xl/charts/chart1.xml"), "<c:f>Date!$A$5:$A$7</c:f>");

    // Mutat de om, pe deasupra: doar ancora lui se schimbă.
    case.model["sheets"][0]["charts"][0]["anchor"]["col"] = json!(1);
    let out = case.patched();
    has(&out.get("xl/drawings/drawing1.xml"), "<xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row>");
    has(&out.get("xl/charts/chart1.xml"), "<c:f>Date!$A$5:$A$7</c:f>");
}

#[test]
fn a_drawing_that_is_inside_the_deleted_rows_stays() {
    let mut case = Case::new("desen-turtit", &book());
    apply(&mut case, 0, op("row", "delete", 6, 1));
    apply(&mut case, 0, op("col", "delete", 6, 7));
    let out = case.patched();
    let drawing = out.get("xl/drawings/drawing1.xml");
    assert_eq!(count(&drawing, "<xdr:twoCellAnchor"), 4);
}

#[test]
fn a_rule_is_extended_by_rows_inserted_right_after_it() {
    let mut case = Case::new("regula-intinsa", &book());
    apply(&mut case, 0, op("row", "insert", 4, 2));
    apply(&mut case, 0, op("col", "insert", 1, 1));
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    // B2:B4 devine C2:C4 și ia rândurile de sub ea; zona protejată nu e o regulă.
    has(&sheet, r#"<conditionalFormatting sqref="C2:C6 F2:F6">"#);
    // Coloana inserată imediat după validarea din A o preia; zona protejată nu e o regulă.
    has(&sheet, r#"sqref="A2:B6"><formula1>"#);
    has(&sheet, r#"<protectedRange sqref="C2:D4""#);
}

#[test]
fn a_picture_that_keeps_its_size_keeps_it_over_uneven_rows() {
    let mut parts = book();
    // Rândul 8 e de trei ori mai înalt decât cele obișnuite.
    with(&mut parts, "xl/worksheets/sheet1.xml", r#"<row r="8" spans="1:6">"#, r#"<row r="8" ht="45" customHeight="1">"#);
    let mut case = Case::new("marime", &parts);
    apply(&mut case, 0, op("row", "delete", 1, 1));
    let out = case.patched();
    let drawing = out.get("xl/drawings/drawing1.xml");
    let rows: Vec<&str> = drawing.split("<xdr:row>").skip(1).map(|s| s.split('<').next().unwrap()).collect();
    // „una” (rândurile 2–6, patru rânduri de 15 pt) rămâne la fel de înaltă: 1–5.
    assert_eq!(rows[2..4], ["1", "5"]);
}
