use super::*;
use crate::xlsx_hidden::LAST_ROW;

const SHEET: &str = "xl/worksheets/sheet2.xml";

/// „Note” (a doua foaie) cu alt conținut.
fn case(name: &str, inner: &str) -> Case {
    let mut parts = fixture();
    with(&mut parts, SHEET, "<sheetData/>", inner);
    Case::new(name, &parts)
}

fn rows(attrs: &[(u32, &str)]) -> String {
    let row = |r: u32| {
        let own = attrs.iter().find(|a| a.0 == r).map_or(String::new(), |a| format!(" {}", a.1));
        format!(r#"<row r="{r}"{own}><c r="A{r}"><v>{r}</v></c></row>"#)
    };
    format!("<sheetData>{}</sheetData>", (1..=6).map(row).collect::<String>())
}

fn field(case: &Case, name: &str) -> Value {
    case.model["sheets"][1][name].clone()
}

fn read_back(parts: &Parts, name: &str) -> Value {
    serde_json::to_value(parts.read()).unwrap()["sheets"][1][name].clone()
}

fn has(xml: &str, needle: &str) {
    assert!(xml.contains(needle), "lipsește {needle}\n{xml}");
}

#[test]
fn hidden_rows_and_columns_are_read_like_excel() {
    let sheet = |inner: &str| case("ascunse-citire", inner);
    let all = sheet(&format!(
        r#"<cols><col min="2" max="3" width="9" hidden="1"/><col min="5" max="5"/><col min="6" max="6" width="0" customWidth="1"/><col min="7" max="7" width="12"/><col min="9" max="16384" width="9" hidden="1"/></cols>{}"#,
        rows(&[(2, r#"hidden="1""#), (3, r#"hidden="true" outlineLevel="1""#), (4, r#"ht="0""#), (5, r#"ht="0" customHeight="1""#), (6, r#"collapsed="1""#)])
    ));
    // `ht="0"` fără `customHeight` nu ascunde; `<col>` fără lățime sau cu 0, da.
    assert_eq!(field(&all, "hiddenRows"), json!([[1, 2], [4, 4]]));
    assert_eq!(field(&all, "hiddenCols"), json!([[1, 2], [4, 5], [8, 16383]]));
    let zero = sheet(&format!(
        r#"<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>{}"#,
        rows(&[(3, r#"hidden="1""#)]).replace("</sheetData>", r#"<row r="9"/></sheetData>"#)
    ));
    assert_eq!(field(&zero, "hiddenRows"), json!([[2, 2], [6, 7], [9, LAST_ROW]]));
    let none = sheet(&rows(&[]));
    assert!(field(&none, "hiddenRows").is_null() && field(&none, "hiddenCols").is_null());
}

#[test]
fn only_filters_with_criteria_mark_their_rows() {
    let filter = |inner: &str| format!(r#"{}<autoFilter ref="A1:A5">{inner}</autoFilter>"#, rows(&[(3, r#"hidden="1""#)]));
    let on = case("filtru", &filter(r#"<filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn>"#));
    assert_eq!(field(&on, "filterRows"), json!([[1, 4]]));
    let off = case("filtru-gol", &filter(r#"<filterColumn colId="0" hiddenButton="1"/>"#));
    assert!(field(&off, "filterRows").is_null());
    // Filtrul unei vizualizări salvate nu e al foii.
    let view = case("filtru-vedere", &format!(
        r#"{}<customSheetViews><customSheetView guid="x"><autoFilter ref="A1:A5"><filterColumn colId="0"><filters blank="1"/></filterColumn></autoFilter></customSheetView></customSheetViews>"#, rows(&[])));
    assert!(field(&view, "filterRows").is_null());

    let mut parts = fixture();
    with(&mut parts, "xl/tables/table1.xml", r#"<autoFilter ref="A1:C4"/>"#,
        r#"<autoFilter ref="A1:C4"><filterColumn colId="1"><customFilters><customFilter val="2"/></customFilters></filterColumn></autoFilter>"#);
    let table = Case::new("filtru-tabel", &parts);
    assert_eq!(table.model["sheets"][0]["filterRows"], json!([[1, 3]]));
}

#[test]
fn hiding_changes_only_the_hidden_attribute() {
    let inner = format!(
        r#"<cols><col min="1" max="4" width="12" style="2" customWidth="1"/></cols>{}"#,
        rows(&[(2, r#"ht="30" customHeight="1" outlineLevel="1""#), (4, r#"spans="1:1" hidden="1" s="1" customFormat="1""#)])
    );
    let mut case = case("ascunde", &inner);
    case.model["sheets"][1]["hiddenRows"] = json!([[1, 1], [7, 8]]);
    case.model["sheets"][1]["hiddenCols"] = json!([[1, 1], [6, 7]]);
    let parts = case.patched();
    let xml = parts.get(SHEET);
    has(&xml, r#"<cols><col min="1" max="1" width="12" style="2" customWidth="1"/><col min="2" max="2" width="12" style="2" customWidth="1" hidden="1"/><col min="3" max="4" width="12" style="2" customWidth="1"/><col min="7" max="8" hidden="1"/></cols>"#);
    has(&xml, r#"<row r="2" ht="30" customHeight="1" outlineLevel="1" hidden="1"><c r="A2">"#);
    has(&xml, r#"<row r="4" spans="1:1" s="1" customFormat="1"><c r="A4">"#);
    has(&xml, r#"<row r="8" hidden="1"/><row r="9" hidden="1"/></sheetData>"#);
    assert_eq!(count(&xml, "hidden="), 5);
    // Restul pachetului nu se atinge.
    let original = Parts(case.original.clone());
    for part in ["xl/workbook.xml", "xl/styles.xml", "xl/worksheets/sheet1.xml", "xl/calcChain.xml"] {
        assert_eq!(parts.get(part), original.get(part), "{part}");
    }
}

#[test]
fn an_empty_list_shows_everything_and_a_missing_one_changes_nothing() {
    let inner = format!(
        r#"<cols><col min="2" max="2" width="0" customWidth="1"/><col min="3" max="3" hidden="1"/><col min="4" max="4" width="0" style="1" hidden="1"/><col min="5" max="5" width="20" hidden="1" customWidth="1"/></cols>{}"#,
        rows(&[(2, r#"ht="0" customHeight="1""#), (3, r#"ht="30" hidden="1" customHeight="1""#)])
    );
    let mut case = case("arata", &inner);
    // O copie de recuperare veche nu spune nimic despre ascunse.
    let sheet = case.model["sheets"][1].as_object_mut().unwrap();
    assert_eq!(sheet.remove("hiddenRows"), Some(json!([[1, 2]])));
    assert_eq!(sheet.remove("hiddenCols"), Some(json!([[1, 4]])));
    let (result, out) = case.run();
    assert!(matches!(result, PatchOutcome::Patched { cell_count: 0, .. }));
    assert_eq!(fs::read(out).unwrap(), fs::read(&case.original).unwrap());

    case.model["sheets"][1]["hiddenRows"] = json!([]);
    case.model["sheets"][1]["hiddenCols"] = json!([]);
    let xml = case.patched().get(SHEET);
    has(&xml, r#"<cols><col min="4" max="4" style="1" width="8.43"/><col min="5" max="5" width="20" customWidth="1"/></cols>"#);
    has(&xml, r#"<row r="2"><c r="A2">"#);
    has(&xml, r#"<row r="3" ht="30" customHeight="1">"#);
}

#[test]
fn zero_height_stays_while_the_end_is_hidden() {
    let inner = format!(r#"<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>{}"#, rows(&[(3, r#"hidden="1""#)]));
    let mut case = case("zero", &inner);
    assert_eq!(field(&case, "hiddenRows"), json!([[2, 2], [6, LAST_ROW]]));
    // Rândul 8 apare, rândul 2 dispare, sfârșitul rămâne ascuns.
    case.model["sheets"][1]["hiddenRows"] = json!([[1, 2], [6, 6], [8, LAST_ROW]]);
    case.model["sheets"][1]["cells"]["20,0"] = json!({"raw": "5"});
    let parts = case.patched();
    let xml = parts.get(SHEET);
    has(&xml, r#"zeroHeight="1""#);
    has(&xml, r#"<row r="2" hidden="1">"#);
    has(&xml, r#"<row r="8"/>"#);
    has(&xml, r#"<row r="21" hidden="1"><c r="A21">"#);
    assert_eq!(read_back(&parts, "hiddenRows"), json!([[1, 2], [6, 6], [8, LAST_ROW]]));

    // Toate afișate în afară de două: `zeroHeight` pleacă, iar cele două îl primesc explicit.
    case.model["sheets"][1]["hiddenRows"] = json!([[2, 2], [30, 31]]);
    let xml = case.patched().get(SHEET);
    has(&xml, r#"<sheetFormatPr defaultRowHeight="15"/>"#);
    has(&xml, r#"<row r="31" hidden="1"/><row r="32" hidden="1"/>"#);
    assert_eq!(count(&xml, "hidden="), 3);
}

#[test]
fn hiding_to_the_last_row_uses_zero_height() {
    let mut case = case("pana-la-capat", "<sheetData/>");
    case.model["sheets"][1]["hiddenRows"] = json!([[1, 1], [4, LAST_ROW]]);
    let parts = case.patched();
    has(&parts.get(SHEET), r#"<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/><sheetData><row r="1"/><row r="3"/><row r="4"/></sheetData>"#);
    assert_eq!(read_back(&parts, "hiddenRows"), json!([[1, 1], [4, LAST_ROW]]));
}

#[test]
fn hidden_state_survives_inserted_rows_and_a_new_file() {
    let inner = format!(
        r#"<cols><col min="2" max="4" width="12" hidden="1" customWidth="1"/></cols>{}"#,
        rows(&[(2, r#"hidden="1""#), (3, r#"hidden="1""#), (4, r#"hidden="1""#)])
    );
    let mut case = case("muta-ascunse", &inner);
    // Un rând inserat între cele ascunse e vizibil, ca în Excel.
    let sheet = &mut case.model["sheets"][1];
    sheet["structureOps"] = json!([{"axis": "row", "kind": "insert", "index": 2, "count": 1}, {"axis": "col", "kind": "insert", "index": 2, "count": 1}]);
    sheet["cells"] = json!({"0,0": {"raw": "1"}, "1,0": {"raw": "2"}, "3,0": {"raw": "3"}, "4,0": {"raw": "4"}, "5,0": {"raw": "5"}, "6,0": {"raw": "6"}});
    sheet["colWidths"] = json!({"1": 84, "3": 84, "4": 84});
    sheet["hiddenRows"] = json!([[1, 1], [3, 4]]);
    sheet["hiddenCols"] = json!([[1, 1], [3, 4]]);
    let parts = case.patched();
    assert_eq!(read_back(&parts, "hiddenRows"), json!([[1, 1], [3, 4]]));
    assert_eq!(read_back(&parts, "hiddenCols"), json!([[1, 1], [3, 4]]));

    // Același model, scris ca fișier nou.
    let json_path = case.dir.join("nou.json");
    let mut model = case.model.clone();
    model["sheets"][0]["hiddenRows"] = json!([[2, LAST_ROW]]);
    model["sheets"][1]["rowHeights"] = json!({"1": 40, "8": 20});
    fs::write(&json_path, model.to_string()).unwrap();
    let out = case.dir.join("nou.xlsx");
    xlsx_ops::xlsx_write(json_path.to_str().unwrap(), out.to_str().unwrap()).unwrap();
    let read = Parts(out).read();
    assert_eq!(read.sheets[0].hidden.hidden_rows, Some(vec![(2, LAST_ROW)]));
    assert_eq!(read.sheets[1].hidden.hidden_rows, Some(vec![(1, 1), (3, 4)]));
    assert_eq!(read.sheets[1].hidden.hidden_cols, Some(vec![(1, 1), (3, 4)]));
    assert_eq!(read.sheets[1].row_heights.as_ref().unwrap()[&1], 40);
    assert_eq!(read.sheets[1].col_widths.as_ref().unwrap()[&1], 84);
}

#[test]
fn objects_with_a_fixed_size_keep_it_when_rows_are_hidden() {
    let anchor = |mode: &str| {
        format!(r#"<xdr:twoCellAnchor{mode}><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:to><xdr:sp/><xdr:clientData/></xdr:twoCellAnchor>"#)
    };
    let mut parts = fixture();
    with(&mut parts, SHEET, "<sheetData/>", &format!("{}<drawing xmlns:r=\"{REL}\" r:id=\"rId1\"/>", rows(&[])));
    parts.push(("xl/worksheets/_rels/sheet2.xml.rels".into(), format!(
        r#"<Relationships xmlns="{PKG}/relationships"><Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#)));
    parts.push(("xl/drawings/drawing1.xml".into(), format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">{}{}</xdr:wsDr>"#,
        anchor(""), anchor(r#" editAs="oneCell""#))));
    let mut case = Case::new("ancore-ascunse", &parts);
    case.model["sheets"][1]["hiddenRows"] = json!([[2, 3]]);
    let xml = case.patched().get("xl/drawings/drawing1.xml");
    // `twoCell` se strânge (ancora rămâne), `oneCell` coboară cu două rânduri.
    assert_eq!(count(&xml, "<xdr:row>5</xdr:row>"), 1);
    assert_eq!(count(&xml, "<xdr:row>7</xdr:row><xdr:rowOff>9525</xdr:rowOff>"), 1);
}
