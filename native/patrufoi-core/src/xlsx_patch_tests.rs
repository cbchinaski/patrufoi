use super::*;
use serde_json::{json, Value};

const PKG: &str = "http://schemas.openxmlformats.org/package/2006";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const KIND: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";

/// Un registru scris de mână: foaia „Date” (tabel, formulă partajată, matrice, stiluri) și „Note”.
fn fixture() -> Vec<(String, String)> {
    let part = |n: &str, x: String| (n.to_string(), x);
    let rels = |list: &[(&str, &str, &str)]| {
        let items: String = list
            .iter()
            .map(|(id, kind, target)| format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#))
            .collect();
        format!(r#"<?xml version="1.0"?><Relationships xmlns="{PKG}/relationships">{items}</Relationships>"#)
    };
    let sheet1 = format!(
        r##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"><dimension ref="A1:F6"/><!-- păstrat --><cols><col min="1" max="3" width="10" customWidth="1"/><col min="8" max="9" width="12" style="3" customWidth="1"/></cols><sheetData>
<row r="1" spans="1:3" x14ac:dyDescent="0.25"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c></row>
<row r="2" spans="1:4"><c r="A2"><v>10</v></c><c r="B2" s="1"><v>2</v></c><c r="C2"><f t="shared" ref="C2:C4" si="0">A2*B2+$B$2</f><v>22</v></c><c r="D2"><f>SUM(Tabel1[Cant])</f><v>60</v></c></row>
<row r="3"><c r="A3"><v>20</v></c><c r="B3" s="1"><v>3</v></c><c r="C3"><f t="shared" si="0"/><v>62</v></c></row>
<row r="4"><c r="A4"><v>30</v></c><c r="B4" s="1"><v>4</v></c><c r="C4"><f t="shared" si="0"/><v>122</v></c></row>
<row r="6" s="2" customFormat="1"><c r="E6"><f t="array" ref="E6:F6">A2:B2*2</f><v>20</v></c><c r="F6"><v>4</v></c></row>
</sheetData><mergeCells count="1"><mergeCell ref="A8:B8"/></mergeCells><conditionalFormatting sqref="A2:A4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>15</formula></cfRule></conditionalFormatting><tableParts count="1"><tablePart r:id="rId1"/></tableParts><extLst><ext uri="{{X}}"/></extLst></worksheet>"##
    );
    let styles = format!(
        r##"<?xml version="1.0"?><styleSheet xmlns="{MAIN_NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/><scheme val="minor"/></font><font><i/><sz val="11"/><color theme="4"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="2" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"><protection locked="0"/></xf><xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><dxfs count="1"><dxf><font><b/></font></dxf></dxfs></styleSheet>"##
    );
    vec![
        part("[Content_Types].xml", format!(
            r#"<?xml version="1.0"?><Types xmlns="{PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{KIND}.sheet.main+xml"/><Override PartName="/xl/calcChain.xml" ContentType="{KIND}.calcChain+xml"/></Types>"#)),
        part("_rels/.rels", rels(&[("rId1", "officeDocument", "xl/workbook.xml")])),
        part("xl/workbook.xml", format!(
            r#"<?xml version="1.0"?><workbook xmlns="{MAIN_NS}" xmlns:r="{REL}"><bookViews><workbookView/></bookViews><sheets><sheet name="Date" sheetId="1" r:id="rId1"/><sheet name="Note" sheetId="2" r:id="rId2"/></sheets><definedNames/></workbook>"#)),
        part("xl/_rels/workbook.xml.rels", rels(&[
            ("rId1", "worksheet", "worksheets/sheet1.xml"),
            ("rId2", "worksheet", "worksheets/sheet2.xml"),
            ("rId3", "styles", "styles.xml"),
            ("rId4", "sharedStrings", "sharedStrings.xml"),
            ("rId5", "calcChain", "calcChain.xml"),
        ])),
        part("xl/styles.xml", styles),
        part("xl/sharedStrings.xml", format!(
            r#"<?xml version="1.0"?><sst xmlns="{MAIN_NS}" count="3" uniqueCount="3"><si><t>Preț</t></si><si><t>Cant</t></si><si><t>Total</t></si></sst>"#)),
        part("xl/calcChain.xml", format!(r#"<calcChain xmlns="{MAIN_NS}"><c r="C2" i="1"/></calcChain>"#)),
        part("xl/worksheets/sheet1.xml", sheet1),
        part("xl/worksheets/_rels/sheet1.xml.rels", rels(&[("rId1", "table", "../tables/table1.xml")])),
        part("xl/worksheets/sheet2.xml", format!(r#"<worksheet xmlns="{MAIN_NS}"><sheetData/></worksheet>"#)),
        part("xl/tables/table1.xml", format!(
            r#"<table xmlns="{MAIN_NS}" id="1" name="Tabel1" displayName="Tabel1" ref="A1:C4"><autoFilter ref="A1:C4"/><tableColumns count="3"><tableColumn id="1" name="Preț"/><tableColumn id="2" name="Cant"/><tableColumn id="3" name="Total"/></tableColumns></table>"#)),
    ]
}

fn with(parts: &mut [(String, String)], name: &str, from: &str, to: &str) {
    let part = parts.iter_mut().find(|p| p.0 == name).unwrap();
    assert!(part.1.contains(from), "{name}: {from}");
    part.1 = part.1.replace(from, to);
}

struct Case {
    dir: PathBuf,
    original: PathBuf,
    model: Value,
}

impl Case {
    fn new(name: &str, parts: &[(String, String)]) -> Case {
        let dir = std::env::temp_dir().join(format!("pf-patch-{name}-{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let original = dir.join("original.xlsx");
        let mut writer = ZipWriter::new(fs::File::create(&original).unwrap());
        for (name, xml) in parts {
            writer.start_file(name.as_str(), SimpleFileOptions::default()).unwrap();
            writer.write_all(xml.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
        let base = xlsx_ops::xlsx_read(original.to_str().unwrap()).unwrap();
        Case { model: serde_json::to_value(base).unwrap(), dir, original }
    }

    fn set(&mut self, key: &str, raw: &str) {
        let cell = &mut self.model["sheets"][0]["cells"][key];
        if cell.is_null() {
            *cell = json!({});
        }
        cell["raw"] = json!(raw);
        cell.as_object_mut().unwrap().remove("isText");
        cell.as_object_mut().unwrap().remove("value");
    }

    fn cell(&mut self, key: &str, field: &str, value: Value) {
        let cell = &mut self.model["sheets"][0]["cells"][key];
        if cell.is_null() {
            *cell = json!({ "raw": "" });
        }
        cell[field] = value;
    }

    fn style(&mut self, key: &str, field: &str, value: Value) {
        let cell = &mut self.model["sheets"][0]["cells"][key];
        if cell.is_null() {
            *cell = json!({ "raw": "" });
        }
        if cell["style"].is_null() {
            cell["style"] = json!({});
        }
        cell["style"][field] = value;
    }

    fn run(&self) -> (PatchOutcome, PathBuf) {
        let json_path = self.dir.join("model.json");
        fs::write(&json_path, self.model.to_string()).unwrap();
        let out = self.dir.join("iesire.xlsx");
        let _ = fs::remove_file(&out);
        let before = fs::read(&self.original).unwrap();
        let result =
            xlsx_patch(self.original.to_str().unwrap(), json_path.to_str().unwrap(), out.to_str().unwrap()).unwrap();
        assert_eq!(fs::read(&self.original).unwrap(), before, "originalul nu se atinge");
        assert!(fs::read_dir(&self.dir).unwrap().all(|f| !f.unwrap().file_name().to_string_lossy().ends_with(".tmp")));
        (result, out)
    }

    fn patched(&self) -> Parts {
        let (result, out) = self.run();
        assert!(matches!(result, PatchOutcome::Patched { .. }), "{result:?}");
        Parts(out)
    }

    fn refused(&self, reason: &str) {
        let (result, out) = self.run();
        match result {
            PatchOutcome::NeedsRewrite { reasons } => assert_eq!(reasons, [reason]),
            other => panic!("{other:?}"),
        }
        assert!(!out.exists(), "nimic nu se scrie");
    }
}

impl Drop for Case {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.dir);
    }
}

struct Parts(PathBuf);

impl Parts {
    fn get(&self, name: &str) -> String {
        let mut archive = ZipArchive::new(fs::File::open(&self.0).unwrap()).unwrap();
        let mut xml = String::new();
        archive.by_name(name).unwrap_or_else(|_| panic!("lipsește {name}")).read_to_string(&mut xml).unwrap();
        xml
    }

    fn has(&self, name: &str) -> bool {
        ZipArchive::new(fs::File::open(&self.0).unwrap()).unwrap().by_name(name).is_ok()
    }

    fn read(&self) -> SheetWorkbook {
        xlsx_ops::xlsx_read(self.0.to_str().unwrap()).unwrap()
    }
}

fn part_of(parts: &[(String, String)], name: &str) -> String {
    parts.iter().find(|p| p.0 == name).unwrap().1.clone()
}

fn count(haystack: &str, needle: &str) -> usize {
    haystack.matches(needle).count()
}

#[test]
fn no_difference_copies_the_original_byte_for_byte() {
    let mut case = Case::new("copie", &fixture());
    // Transport: forma OOXML egală cu baza și valori diferite nu sunt modificări.
    case.cell("1,3", "value", json!(999));
    case.cell("1,3", "saveRaw", json!("=SUM(Tabel1[Cant])"));
    case.cell("1,3", "raw", json!("=SUM( Tabel1[Cant] )"));
    case.style("0,0", "bold", json!(false));
    case.style("0,0", "numFmt", json!("general"));
    let (result, out) = case.run();
    assert!(matches!(result, PatchOutcome::Patched { cell_count: 0, .. }), "{result:?}");
    assert_eq!(fs::read(out).unwrap(), fs::read(&case.original).unwrap());
}

#[test]
fn output_over_the_original_copy_is_an_error() {
    let case = Case::new("acelasi", &fixture());
    let json_path = case.dir.join("model.json");
    fs::write(&json_path, case.model.to_string()).unwrap();
    let path = case.original.to_str().unwrap();
    assert!(xlsx_patch(path, json_path.to_str().unwrap(), path).is_err());
}

#[cfg(windows)]
#[test]
fn a_locked_target_is_a_real_error_and_stays_as_it_was() {
    use std::os::windows::fs::OpenOptionsExt;
    let mut case = Case::new("blocat", &fixture());
    case.set("1,0", "11");
    let json_path = case.dir.join("model.json");
    fs::write(&json_path, case.model.to_string()).unwrap();
    let out = case.dir.join("tinta.xlsx");
    fs::write(&out, "vechi").unwrap();
    let held = fs::OpenOptions::new().read(true).share_mode(0).open(&out).unwrap();
    let error = xlsx_patch(case.original.to_str().unwrap(), json_path.to_str().unwrap(), out.to_str().unwrap())
        .unwrap_err();
    assert!(error.contains("(os error "), "{error}");
    drop(held);
    assert_eq!(fs::read_to_string(&out).unwrap(), "vechi");
    assert!(fs::read_dir(&case.dir).unwrap().all(|f| !f.unwrap().file_name().to_string_lossy().ends_with(".tmp")));
}

#[test]
fn operations_that_cannot_be_patched_give_their_reason() {
    let parts = fixture();
    let mut case = Case::new("motive", &parts);
    let base = case.model.clone();
    let check = |case: &mut Case, change: &dyn Fn(&mut Value), reason: &str| {
        case.model = base.clone();
        change(&mut case.model);
        case.refused(reason);
    };
    check(&mut case, &|m| m["sheets"][0]["structureEdited"] = json!(true), "structure");
    check(&mut case, &|m| m["sheets"][0]["charts"] = json!([{
        "id": "c", "kind": "bar", "title": "", "anchor": {"row": 0, "col": 0}, "widthPx": 300, "heightPx": 200,
        "series": [{"valuesRef": {"sheet": "Lipsă", "minRow": 1, "maxRow": 3, "minCol": 0, "maxCol": 0}}]
    }]), "charts");

    let mut signed = fixture();
    signed.push(("_xmlsignatures/sig1.xml".into(), "<s/>".into()));
    let mut case = Case::new("semnat", &signed);
    case.patched();
    case.set("1,0", "11");
    case.refused("signed");
}

#[test]
fn cells_of_every_kind_land_in_order() {
    let parts = fixture();
    let mut case = Case::new("celule", &parts);
    case.set("1,0", "42.5");
    case.set("2,0", "Șță <&> \"x\"");
    case.set("3,0", "true");
    case.set("1,1", "");
    case.set("2,1", "007");
    case.set("3,1", "12%");
    case.set("4,0", "1e3");
    case.set("4,2", "Total");
    case.set("8,1", " spații ");
    case.set("1,5", "nou");
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<c r="A2"><v>42.5</v></c><c r="B2" s="1"/>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="A3" t="s"><v>4</v></c><c r="B3" s="1" t="s"><v>5</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="A4" t="b"><v>1</v></c><c r="B4" s="1" t="s"><v>6</v></c>"#), "{sheet}");
    // Rândul nou 5 stă între 4 și 6, cu celulele în ordinea coloanelor.
    assert!(sheet.contains(r#"<row r="5"><c r="A5"><v>1000</v></c><c r="C5" t="s"><v>7</v></c></row>"#), "{sheet}");
    assert!(sheet.find(r#"<row r="5""#) < sheet.find(r#"<row r="6""#));
    assert!(sheet.find(r#"<row r="6""#) < sheet.find(r#"<row r="9""#));
    // Celula nouă din rândul 2 vine după D2, iar `spans` o cuprinde.
    assert!(sheet.contains(r#"<row r="2" spans="1:6">"#) && sheet.find(r#"r="D2""#) < sheet.find(r#"r="F2""#), "{sheet}");
    assert!(sheet.contains(r#"<dimension ref="A1:F9"/>"#), "{sheet}");
    let strings = out.get("xl/sharedStrings.xml");
    assert!(strings.contains("<si><t>Șță &lt;&amp;&gt; \"x\"</t></si>") && strings.contains(r#"<t xml:space="preserve"> spații </t>"#), "{strings}");
    assert_eq!(count(&strings, "<si>"), 9);
    assert!(strings.contains(r#"uniqueCount="9""#) && strings.contains(r#"count="9""#), "{strings}");
    // Ce nu s-a schimbat rămâne exact.
    for kept in ["<!-- păstrat -->", r#"mc:Ignorable="x14ac""#, r#"x14ac:dyDescent="0.25""#, "<conditionalFormatting", "<extLst><ext uri=\"{X}\"/></extLst>"] {
        assert!(sheet.contains(kept), "{kept}");
    }
    assert_eq!(out.get("xl/tables/table1.xml"), part_of(&parts, "xl/tables/table1.xml"));
    assert_eq!(out.get("xl/worksheets/sheet2.xml"), part_of(&parts, "xl/worksheets/sheet2.xml"));
    let read = out.read();
    assert_eq!(read.sheets[0].cells["2,1"].raw, "007");
    assert_eq!(read.sheets[0].cells["3,1"].raw, "12%");
}

#[test]
fn a_new_cell_on_an_empty_sheet_and_without_shared_strings() {
    let mut parts = fixture();
    parts.retain(|p| p.0 != "xl/sharedStrings.xml");
    with(&mut parts, "xl/_rels/workbook.xml.rels", r#"<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>"#, "");
    with(&mut parts, "xl/worksheets/sheet1.xml", r#" t="s"><v>0</v>"#, "><v>1</v>");
    with(&mut parts, "xl/worksheets/sheet1.xml", r#" t="s"><v>1</v>"#, "><v>2</v>");
    with(&mut parts, "xl/worksheets/sheet1.xml", r#" t="s"><v>2</v>"#, "><v>3</v>");
    with(&mut parts, "xl/worksheets/sheet1.xml", "<f>SUM(Tabel1[Cant])</f>", "<f>1</f>");
    let mut case = Case::new("fara-sst", &parts);
    case.model["sheets"][1]["cells"] = json!({ "1,1": { "raw": "salut" } });
    let out = case.patched();
    assert_eq!(
        out.get("xl/worksheets/sheet2.xml"),
        format!(r#"<worksheet xmlns="{MAIN_NS}"><sheetData><row r="2"><c r="B2" t="inlineStr"><is><t>salut</t></is></c></row></sheetData></worksheet>"#)
    );
    assert!(!out.has("xl/sharedStrings.xml"));
}

#[test]
fn formulas_use_the_writer_form_and_cache_good_values() {
    let mut case = Case::new("formule", &fixture());
    case.set("6,0", "=CONCAT(A2, \"<x>\")");
    case.cell("6,0", "value", json!("10<x>"));
    case.set("6,1", "=1/0");
    case.cell("6,1", "value", json!("#DIV/0!"));
    case.set("6,2", "=A2>1");
    case.cell("6,2", "value", json!(true));
    case.set("6,3", "=SUM(A2;A3)");
    case.cell("6,3", "saveRaw", json!("=SUM(A2,A3)"));
    case.cell("6,3", "value", json!(30));
    case.set("6,4", "=SUM(Tabel1[Preț])+Date!A2");
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    for wanted in [
        r#"<c r="A7" t="str"><f>_xlfn.CONCAT(A2, "&lt;x&gt;")</f><v>10&lt;x&gt;</v></c>"#,
        r#"<c r="B7"><f>1/0</f></c>"#,
        r#"<c r="C7" t="b"><f>A2&gt;1</f><v>1</v></c>"#,
        r#"<c r="D7"><f>SUM(A2,A3)</f><v>30</v></c>"#,
        r#"<c r="E7"><f>SUM(Tabel1[Preț])+Date!A2</f></c>"#,
    ] {
        assert!(sheet.contains(wanted), "{wanted}\n{sheet}");
    }
}

#[test]
fn formulas_that_would_break_the_file_are_refused() {
    let mut case = Case::new("formule-rele", &fixture());
    let base = case.model.clone();
    for bad in [
        "=A1;A2", "=Lipsa!A1", "=UNIQUE(A2:A4)", "=XLOOKUP(1,A2:A4,B2:B4)", "=[Buget.xlsx]Foaie!A1",
        "=[@Cant]*2", "=Tabel1[Alta]", "=LET(x,1,x)",
    ] {
        case.model = base.clone();
        case.set("9,0", bad);
        case.refused("unsupported");
    }
}

#[test]
fn a_changed_shared_leader_gives_dependents_their_own_formula() {
    let mut case = Case::new("partajat-sefa", &fixture());
    case.set("1,2", "=A2");
    let sheet = case.patched().get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<c r="C2"><f>A2</f></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C3"><f>A3*B3+$B$2</f><v>62</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C4"><f>A4*B4+$B$2</f><v>122</v></c>"#), "{sheet}");
    assert!(!sheet.contains("shared"));

    // Șefa golită, plus o dependentă schimbată în același timp.
    let mut case = Case::new("partajat-golit", &fixture());
    case.set("1,2", "");
    case.set("2,2", "7");
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<c r="C2"/>"#) && sheet.contains(r#"<c r="C3"><v>7</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C4"><f>A4*B4+$B$2</f>"#) && !sheet.contains("shared"), "{sheet}");
}

#[test]
fn a_changed_shared_dependent_leaves_the_group() {
    let mut case = Case::new("partajat-dependent", &fixture());
    case.set("2,2", "=A3");
    let sheet = case.patched().get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<f t="shared" ref="C2:C4" si="0">A2*B2+$B$2</f>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C3"><f>A3</f></c><"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C4"><f t="shared" si="0"/><v>122</v></c>"#), "{sheet}");
}

#[test]
fn array_formulas_are_not_touched() {
    for key in ["5,4", "5,5"] {
        let mut case = Case::new("matrice", &fixture());
        case.set(key, "1");
        case.refused("unsupported");
    }
    // Doar stilul, sau doar valoarea memorată, sunt permise.
    let mut case = Case::new("matrice-stil", &fixture());
    case.style("5,4", "bold", json!(true));
    case.cell("5,4", "value", json!(44));
    case.cell("5,4", "valueChanged", json!(true));
    let sheet = case.patched().get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<f t="array" ref="E6:F6">A2:B2*2</f><v>44</v>"#), "{sheet}");
}

#[test]
fn value_changed_updates_only_the_cached_value() {
    let parts = fixture();
    let mut case = Case::new("valoare", &parts);
    for (key, value) in [("1,3", json!("trei")), ("2,2", json!("#REF!")), ("3,2", json!(5))] {
        case.cell(key, "value", value);
        case.cell(key, "valueChanged", json!(true));
    }
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<c r="D2" t="str"><f>SUM(Tabel1[Cant])</f><v>trei</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C3"><f t="shared" si="0"/></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C4"><f t="shared" si="0"/><v>5</v></c>"#), "{sheet}");
    assert!(out.get("xl/workbook.xml").contains(r#"fullCalcOnLoad="1""#));
}

#[test]
fn content_changes_drop_calc_chain_and_force_recalculation() {
    let parts = fixture();
    let mut case = Case::new("calc", &parts);
    case.set("1,0", "11");
    let out = case.patched();
    assert!(!out.has("xl/calcChain.xml"));
    assert!(!out.get("xl/_rels/workbook.xml.rels").contains("calcChain"));
    assert!(!out.get("[Content_Types].xml").contains("calcChain"));
    // După `<definedNames/>`: înaintea lui Excel refuză fișierul.
    assert!(out.get("xl/workbook.xml").contains(r#"<definedNames/><calcPr fullCalcOnLoad="1"/></workbook>"#));

    // Doar stil: lanțul și registrul rămân.
    let mut case = Case::new("calc-stil", &parts);
    case.style("1,0", "bold", json!(true));
    let out = case.patched();
    assert_eq!(out.get("xl/calcChain.xml"), part_of(&parts, "xl/calcChain.xml"));
    assert_eq!(out.get("xl/workbook.xml"), part_of(&parts, "xl/workbook.xml"));

    let mut with_calc = fixture();
    with(&mut with_calc, "xl/workbook.xml", "<definedNames/>", r#"<definedNames/><calcPr calcId="191029"/><extLst/>"#);
    let mut case = Case::new("calc-existent", &with_calc);
    case.set("1,0", "11");
    assert!(case.patched().get("xl/workbook.xml").contains(r#"<calcPr calcId="191029" fullCalcOnLoad="1"/><extLst/>"#));
}

#[test]
fn styles_clone_the_cell_format_and_change_only_what_differs() {
    let parts = fixture();
    let mut case = Case::new("stiluri", &parts);
    for key in ["1,1", "2,1"] {
        case.style(key, "bold", json!(true));
        case.style(key, "bg", json!("#ffff00"));
    }
    case.style("1,0", "numFmtCode", json!("0.000 \"kg\""));
    case.style("1,0", "align", json!("center"));
    case.style("1,0", "wrap", json!(true));
    case.style("1,0", "borders", json!({ "bottom": { "style": "thin", "color": "#ff0000" } }));
    let out = case.patched();
    let styles = out.get("xl/styles.xml");
    // Fontul clonat păstrează cursivul și culoarea de temă; formatul și protecția rămân.
    assert!(styles.contains(r#"<font><b/><i/><sz val="11"/><color theme="4"/><name val="Calibri"/></font></fonts>"#), "{styles}");
    assert!(styles.contains(r#"<fonts count="3">"#) && styles.contains(r#"<fills count="3">"#) && styles.contains(r#"<borders count="2">"#), "{styles}");
    assert!(styles.contains(r#"<xf numFmtId="2" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"><protection locked="0"/></xf>"#), "{styles}");
    assert!(styles.contains(r#"<cellXfs count="6">"#), "{styles}");
    assert!(styles.contains(r#"<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000 &quot;kg&quot;"/></numFmts>"#), "{styles}");
    assert!(styles.contains(r#"<bottom style="thin"><color rgb="FFFF0000"/></bottom><diagonal/>"#), "{styles}");
    assert!(styles.contains(r#"<alignment horizontal="center" wrapText="1"/>"#), "{styles}");
    assert!(styles.contains(r#"<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>"#) && styles.contains("<cellStyleXfs count=\"1\"><xf/></cellStyleXfs>"));
    // Cele două celule cu același stil folosesc același indice.
    let sheet = out.get("xl/worksheets/sheet1.xml");
    assert_eq!(count(&sheet, r#"s="5""#) + count(&sheet, r#"s="4""#), 3, "{sheet}");
}

#[test]
fn a_new_font_name_and_fill_are_read_back_as_asked() {
    let mut parts = fixture();
    // O umplere plină pe o poziție rezervată (fișier neobișnuit) nu se refolosește.
    with(&mut parts, "xl/styles.xml", r#"<patternFill patternType="gray125"/>"#,
        r#"<patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill>"#);
    let mut case = Case::new("font-umplere", &parts);
    case.style("1,0", "fontName", json!("Arial"));
    case.style("1,0", "fontSize", json!(14));
    case.style("1,0", "bg", json!("#ffff00"));
    let styles = case.patched().get("xl/styles.xml");
    // `scheme` rămas ar face Excel să arate tot fontul temei.
    assert!(styles.contains(r#"<font><sz val="14"/><name val="Arial"/></font></fonts>"#), "{styles}");
    assert!(styles.contains(r#"fillId="2""#) && styles.contains(r#"<fills count="3">"#), "{styles}");
}

#[test]
fn styles_can_go_back_to_nothing() {
    let mut case = Case::new("revenire", &fixture());
    for key in ["1,1", "2,1", "3,1"] {
        case.model["sheets"][0]["cells"][key].as_object_mut().unwrap().remove("style");
    }
    let out = case.patched();
    let read = out.read();
    for key in ["1,1", "2,1", "3,1"] {
        assert!(read.sheets[0].cells[key].style.is_none(), "{key}");
    }
    assert!(out.get("xl/styles.xml").contains(r#"<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"><protection locked="0"/></xf>"#));
}

#[test]
fn new_cells_inherit_row_and_column_style() {
    let mut case = Case::new("mostenire", &fixture());
    // Rândul 6 are stil (2), coloana H are stil (3).
    case.set("5,0", "0.5");
    case.set("9,7", "1000");
    case.set("9,8", "1");
    case.style("9,8", "bold", json!(true));
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<c r="A6" s="2"><v>0.5</v></c>"#), "{sheet}");
    // Înaintea celulelor care erau deja în rând.
    assert!(sheet.find(r#"r="A6""#) < sheet.find(r#"r="E6""#), "{sheet}");
    assert!(sheet.contains(r#"<c r="H10" s="3"><v>1000</v></c><c r="I10" s="4"><v>1</v></c>"#), "{sheet}");
    assert!(out.get("xl/styles.xml").contains(r#"<xf numFmtId="4" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>"#));
}

#[test]
fn widths_heights_and_merges() {
    let mut case = Case::new("dimensiuni", &fixture());
    case.model["sheets"][0]["colWidths"]["1"] = json!(236);
    case.model["sheets"][0]["colWidths"]["4"] = json!(100);
    case.model["sheets"][0]["rowHeights"] = json!({ "1": 40, "11": 30 });
    case.model["sheets"][0]["merges"].as_array_mut().unwrap()
        .push(json!({ "startRow": 9, "startCol": 0, "endRow": 10, "endCol": 1 }));
    let out = case.patched();
    let sheet = out.get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(concat!(
        r#"<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="33.7109375" customWidth="1"/>"#,
        r#"<col min="3" max="3" width="10" customWidth="1"/><col min="5" max="5" width="14.28515625" customWidth="1"/>"#,
        r#"<col min="8" max="9" width="12" style="3" customWidth="1"/></cols>"#
    )), "{sheet}");
    assert!(sheet.contains(r#"<row r="2" spans="1:4" ht="30" customHeight="1">"#), "{sheet}");
    assert!(sheet.contains(r#"<row r="12" ht="22.5" customHeight="1"/></sheetData>"#), "{sheet}");
    assert!(sheet.contains(r#"<mergeCells count="2"><mergeCell ref="A8:B8"/><mergeCell ref="A10:B11"/></mergeCells>"#), "{sheet}");
    assert!(!out.get("xl/workbook.xml").contains("calcPr"));

    // Desfacerea tuturor unirilor scoate elementul; o unire peste tabel e refuzată.
    case.model["sheets"][0]["merges"] = json!([]);
    assert!(!case.patched().get("xl/worksheets/sheet1.xml").contains("mergeCell"));
    case.model["sheets"][0]["merges"] = json!([{ "startRow": 0, "startCol": 0, "endRow": 0, "endCol": 1 }]);
    case.refused("unsupported");
}

#[test]
fn a_renamed_table_header_renames_the_column() {
    let mut case = Case::new("antet", &fixture());
    case.set("0,0", "Preț unitar");
    let out = case.patched();
    assert!(out.get("xl/tables/table1.xml").contains(r#"<tableColumn id="1" name="Preț unitar"/>"#));

    for (key, text) in [("0,0", ""), ("0,0", "Cant"), ("0,0", "total"), ("0,0", "5"), ("0,0", "=A2"), ("0,1", "Bucăți")] {
        let mut case = Case::new("antet-rau", &fixture());
        case.set(key, text);
        case.refused("unsupported");
    }
}

#[test]
fn prefixed_main_namespace_is_kept() {
    let mut parts = fixture();
    let sheet2 = format!(r#"<x:worksheet xmlns:x="{MAIN_NS}"><x:sheetData><x:row r="1"><x:c r="A1" t="str"><x:v>a &amp; b</x:v></x:c></x:row></x:sheetData></x:worksheet>"#);
    parts.iter_mut().find(|p| p.0 == "xl/worksheets/sheet2.xml").unwrap().1 = sheet2;
    let mut case = Case::new("prefix", &parts);
    case.model["sheets"][1]["cells"]["0,0"]["raw"] = json!("1");
    case.model["sheets"][1]["cells"]["1,0"] = json!({ "raw": "=A1+1", "value": 2 });
    case.model["sheets"][1]["colWidths"] = json!({ "0": 70 });
    let sheet = case.patched().get("xl/worksheets/sheet2.xml");
    assert_eq!(sheet, format!(r#"<x:worksheet xmlns:x="{MAIN_NS}"><x:cols><x:col min="1" max="1" width="10" customWidth="1"/></x:cols><x:sheetData><x:row r="1"><x:c r="A1"><x:v>1</x:v></x:c></x:row><x:row r="2"><x:c r="A2"><x:f>A1+1</x:f><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>"#));
}

#[test]
fn structures_we_do_not_understand_are_refused() {
    let sheet = "xl/worksheets/sheet1.xml";
    for (name, from, to) in [
        ("ordine", r#"<c r="A2"><v>10</v></c>"#, r#"<c r="G2"><v>10</v></c>"#),
        ("fara-r", r#"<row r="3">"#, "<row>"),
        ("comentariu", "<v>10</v></c>", "<!-- x --><v>10</v></c>"),
    ] {
        let mut parts = fixture();
        with(&mut parts, sheet, from, to);
        let mut case = Case::new(name, &parts);
        case.set("1,0", "11");
        case.refused("unsupported");
    }
}

#[test]
fn a_cell_the_reader_cannot_see_is_never_overwritten() {
    // `extLst` într-o celulă face citirea să dea foaia goală: peticul nu scrie peste ce nu s-a văzut.
    let mut parts = fixture();
    parts.iter_mut().find(|p| p.0 == "xl/worksheets/sheet2.xml").unwrap().1 = format!(
        r#"<worksheet xmlns="{MAIN_NS}"><sheetData><row r="1"><c r="A1"><v>5</v><extLst/></c></row></sheetData></worksheet>"#
    );
    let mut case = Case::new("nevazut", &parts);
    assert!(case.model["sheets"][1]["cells"].as_object().unwrap().is_empty());
    case.model["sheets"][1]["cells"] = json!({ "0,0": { "raw": "9" } });
    case.refused("unsupported");
}

#[test]
fn self_check_catches_a_wrong_result() {
    let case = Case::new("autoverificare", &fixture());
    let original = case.original.to_str().unwrap();
    let base = xlsx_ops::xlsx_read(original).unwrap();
    let none = || vec![Expected::default(), Expected::default()];
    verify(original, original, &base, &base, &none()).unwrap();
    let check = |mutate: &dyn Fn(&mut Vec<(String, String)>), what: &str| {
        let mut parts = fixture();
        mutate(&mut parts);
        let other = Case::new(&format!("autoverificare-{what}"), &parts);
        let error = verify(original, other.original.to_str().unwrap(), &base, &base, &none()).unwrap_err();
        assert!(error.contains(what), "{error}");
    };
    let sheet = "xl/worksheets/sheet1.xml";
    check(&|p| with(p, sheet, "<v>30</v>", "<v>31</v>"), "conținut");
    check(&|p| with(p, sheet, r#"<c r="A2">"#, r#"<c r="A2" s="1">"#), "stil");
    check(&|p| with(p, sheet, r#"max="3" width="10""#, r#"max="3" width="11""#), "lățimi");
    check(&|p| with(p, sheet, r#"<row r="3">"#, r#"<row r="3" ht="30" customHeight="1">"#), "înălțimi");
    check(&|p| with(p, sheet, "A8:B8", "A8:C8"), "uniri");

    // Celulă atinsă care nu are ce s-a cerut.
    let mut wanted = none();
    wanted[0].content.insert((1, 0), ("11".to_string(), false));
    assert!(verify(original, original, &base, &base, &wanted).is_err());
}

// ---------------------------------------------------------------- formule greșite, foi necitite

fn broken_of(result: PatchOutcome) -> (Vec<String>, usize) {
    match result {
        PatchOutcome::Patched { broken, .. } => {
            (broken.cells.iter().map(|b| format!("{}!{}", b.sheet, b.cell)).collect(), broken.count)
        }
        other => panic!("{other:?}"),
    }
}

#[test]
fn a_broken_formula_is_patched_in_as_the_typed_text() {
    let mut case = Case::new("gresita", &fixture());
    case.set("9,1", "=SUM(A2");
    case.cell("9,2", "raw", json!("=ABS(1;2;3)"));
    case.cell("9,2", "saveRaw", json!("=ABS(1,2,3)"));
    case.cell("9,2", "value", json!("#VALUE!"));
    let (result, out) = case.run();
    assert_eq!(broken_of(result), (vec!["Date!B10".to_string(), "Date!C10".to_string()], 2));
    let out = Parts(out);
    let original = part_of(&fixture(), "xl/worksheets/sheet1.xml");
    assert_eq!(count(&out.get("xl/worksheets/sheet1.xml"), "<f"), count(&original, "<f"), "nicio formulă nouă");
    let read = out.read();
    for (key, typed) in [("9,1", "=SUM(A2"), ("9,2", "=ABS(1;2;3)")] {
        let cell = &read.sheets[0].cells[key];
        assert_eq!((cell.raw.as_str(), cell.is_text), (typed, true));
    }

    // Redeschis și salvat din nou: nimic de schimbat, nimic de anunțat.
    let mut again = Case::new("gresita-2", &fixture());
    fs::copy(&out.0, &again.original).unwrap();
    again.model = serde_json::to_value(read).unwrap();
    let (result, second) = again.run();
    assert_eq!(broken_of(result), (vec![], 0));
    assert_eq!(fs::read(second).unwrap(), fs::read(&out.0).unwrap());
}

#[test]
fn a_function_excel_does_not_know_is_patched_as_a_formula() {
    let mut case = Case::new("necunoscuta", &fixture());
    case.set("9,0", "=FUNCTIEMEA(A2)");
    let out = case.patched();
    assert!(out.get("xl/worksheets/sheet1.xml").contains("<f>FUNCTIEMEA(A2)</f>"));
    assert!(!out.read().sheets[0].cells["9,0"].is_text);
}

#[test]
fn a_rewrite_keeps_broken_formulas_as_text_and_lists_the_first_twenty() {
    let case = Case::new("rescriere-gresite", &fixture());
    let mut cells = serde_json::Map::new();
    for row in 0..23 {
        cells.insert(format!("{row},1"), json!({ "raw": "=SUM(A1" }));
    }
    cells.insert("0,2".into(), json!({ "raw": "=sum(A1;2)", "saveRaw": "=SUM(A1,2)", "value": 2 }));
    cells.insert("1,2".into(), json!({ "raw": "=A1+", "saveRaw": "=A1+", "value": "#VALUE!" }));
    cells.insert("2,2".into(), json!({ "raw": "=ABS(1;2;3)", "saveRaw": "=ABS(1,2,3)" }));
    let model = json!({ "title": "t", "sheets": [{ "id": "sheet-1", "name": "Date", "cells": cells }] });
    let json_path = case.dir.join("model.json");
    fs::write(&json_path, model.to_string()).unwrap();
    let out = case.dir.join("rescris.xlsx");
    let result = xlsx_ops::xlsx_write(json_path.to_str().unwrap(), out.to_str().unwrap()).unwrap();
    assert_eq!((result.broken.count, result.broken.cells.len()), (25, 20));
    assert_eq!(result.broken.cells[..2].iter().map(|b| b.cell.as_str()).collect::<Vec<_>>(), ["B1", "B2"]);
    let response = serde_json::to_value(&result).unwrap();
    assert_eq!(response["brokenFormulaCount"], 25);
    assert_eq!(response["brokenFormulas"][0], json!({ "sheet": "Date", "cell": "B1" }));

    let read = xlsx_ops::xlsx_read(out.to_str().unwrap()).unwrap();
    let cell = |key: &str| (read.sheets[0].cells[key].raw.clone(), read.sheets[0].cells[key].is_text);
    assert_eq!(cell("22,1"), ("=SUM(A1".to_string(), true));
    assert_eq!(cell("0,2"), ("=SUM(A1,2)".to_string(), false));
    assert_eq!(cell("1,2"), ("=A1+".to_string(), true));
    // Textul rămas e cel tastat, nu forma pregătită pentru OOXML.
    assert_eq!(cell("2,2"), ("=ABS(1;2;3)".to_string(), true));

    // A doua rescriere, din modelul citit, dă aceleași celule și nu mai anunță nimic.
    fs::write(&json_path, serde_json::to_string(&read).unwrap()).unwrap();
    let second = case.dir.join("rescris-2.xlsx");
    let result = xlsx_ops::xlsx_write(json_path.to_str().unwrap(), second.to_str().unwrap()).unwrap();
    assert_eq!(result.broken.count, 0);
    let again = xlsx_ops::xlsx_read(second.to_str().unwrap()).unwrap();
    for (key, was) in &read.sheets[0].cells {
        let is = &again.sheets[0].cells[key];
        assert_eq!((&is.raw, is.is_text), (&was.raw, was.is_text), "{key}");
    }
}

#[test]
fn a_worksheet_the_reader_fails_on_is_marked_and_a_chart_sheet_is_not() {
    let mut parts = fixture();
    with(&mut parts, "xl/worksheets/sheet2.xml", "<sheetData/>", r#"<sheetData><row r="1"><c r="A1"><v>5</v><extLst/></c></row></sheetData>"#);
    with(&mut parts, "xl/workbook.xml", "</sheets>", r#"<sheet name="Grafic" sheetId="3" r:id="rId6"/></sheets>"#);
    with(&mut parts, "xl/_rels/workbook.xml.rels", "</Relationships>", &format!(
        r#"<Relationship Id="rId6" Type="{REL}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#
    ));
    parts.push(("xl/chartsheets/sheet1.xml".into(), format!(r#"<chartsheet xmlns="{MAIN_NS}"/>"#)));
    let mut case = Case::new("necitita", &parts);
    let marked: Vec<bool> = case.model["sheets"].as_array().unwrap().iter().map(|s| s["unreadable"] == true).collect();
    assert_eq!(marked, [false, true, false]);

    // O modificare în altă foaie o lasă pe cea necitită octet cu octet.
    case.set("9,0", "7");
    let sheet = case.patched().get("xl/worksheets/sheet2.xml");
    assert_eq!(sheet, part_of(&parts, "xl/worksheets/sheet2.xml"));
}

#[test]
fn patch_adds_and_updates_list_validations_keeping_other_rules() {
    let mut parts = fixture();
    with(
        &mut parts,
        "xl/worksheets/sheet1.xml",
        "</sheetData>",
        r#"</sheetData><dataValidations count="1"><dataValidation type="whole" operator="between" sqref="D1:D5"><formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>"#,
    );
    let mut case = Case::new("validari-patch", &parts);
    case.model["sheets"][0]["validations"] = json!([
        {
            "ranges": [{ "startRow": 1, "startCol": 1, "endRow": 3, "endCol": 1 }],
            "source": { "kind": "list", "items": ["Da", "Nu"] }
        },
        {
            "ranges": [{ "startRow": 1, "startCol": 2, "endRow": 3, "endCol": 2 }],
            "source": { "kind": "range", "ref": "$E$1:$E$3" },
            "strict": false
        }
    ]);
    let patched = case.patched();
    let sheet_xml = patched.get("xl/worksheets/sheet1.xml");
    // Regula `type="whole"` originală rămâne intactă, iar listele noi sunt scrise în `<dataValidations>`.
    assert!(sheet_xml.contains(r#"type="whole""#), "{sheet_xml}");
    assert!(sheet_xml.contains(r#"count="3""#), "{sheet_xml}");
    assert!(sheet_xml.contains(r#"sqref="B2:B4""#), "{sheet_xml}");
    assert!(sheet_xml.contains(r#"errorStyle="information""#), "{sheet_xml}");
    let read = xlsx_ops::xlsx_read(patched.0.to_str().unwrap()).unwrap();
    let dvs = read.sheets[0].validations.as_ref().expect("validations after patch");
    assert_eq!(dvs.len(), 2);
}

const EXCEL_LISTS: &str = r#"</sheetData><dataValidations count="4" disablePrompts="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Greșit" error="Doar din listă" promptTitle="Ajutor" prompt="Alege" sqref="A1:A5"><formula1>"Da &amp; Nu,Poate"</formula1></dataValidation><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D1:D5"><formula1>Orase</formula1></dataValidation><dataValidation type="list" errorStyle="warning" allowBlank="1" showErrorMessage="1" sqref="E1:E5"><formula1>"Unu,Doi"</formula1></dataValidation><dataValidation type="list" allowBlank="1" showInputMessage="1" sqref="F1:F5"><formula1>"Roșu,Verde"</formula1></dataValidation></dataValidations>"#;
const X14_LIST: &str = r#"<extLst><ext uri="{X}"/><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1" showErrorMessage="1" prompt="Oraș"><x14:formula1><xm:f>Note!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>C1:C5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;

/// Listele așa cum le scrie Excel; cea de pe altă foaie stă în `<extLst>`.
fn excel_lists(name: &str) -> Case {
    let mut parts = fixture();
    with(&mut parts, "xl/worksheets/sheet1.xml", "</sheetData>", EXCEL_LISTS);
    with(&mut parts, "xl/worksheets/sheet1.xml", r#"<extLst><ext uri="{X}"/></extLst>"#, X14_LIST);
    with(
        &mut parts,
        "xl/workbook.xml",
        "<definedNames/>",
        r#"<definedNames><definedName name="Orase" localSheetId="1">Date!$Z$1</definedName><definedName name="orase">Note!$B$1:$B$3</definedName></definedNames>"#,
    );
    Case::new(name, &parts)
}

#[test]
fn excel_lists_are_read_with_other_sheets_names_and_alerts_off() {
    let case = excel_lists("liste-excel-citire");
    let lists = case.model["sheets"][0]["validations"].as_array().unwrap();
    assert_eq!(lists.len(), 5);
    assert_eq!(lists[0]["source"]["items"], json!(["Da & Nu", "Poate"]));
    assert!(lists[0].get("strict").is_none());
    assert_eq!(lists[1]["source"]["ref"], "Orase");
    assert_eq!(lists[1]["resolved"], "Note!$B$1:$B$3");
    assert_eq!(lists[2]["strict"], false);
    assert_eq!(lists[3]["strict"], false, "alerta oprită în Excel nu blochează");
    assert_eq!(lists[4]["source"]["ref"], "Note!$A$1:$A$3");
    assert_eq!(lists[4]["ranges"], json!([{ "startRow": 0, "startCol": 2, "endRow": 4, "endCol": 2 }]));
}

#[test]
fn adding_a_list_keeps_the_excel_ones_with_messages_and_style() {
    let mut case = excel_lists("liste-excel-adaugare");
    let lists = case.model["sheets"][0]["validations"].as_array_mut().unwrap();
    // A3 a fost scos din prima listă, iar C1:C2 din cea de pe altă foaie.
    lists[0]["ranges"] = json!([{ "startRow": 0, "startCol": 0, "endRow": 1, "endCol": 0 }, { "startRow": 3, "startCol": 0, "endRow": 4, "endCol": 0 }]);
    lists[4]["ranges"] = json!([{ "startRow": 2, "startCol": 2, "endRow": 4, "endCol": 2 }]);
    lists.push(json!({ "ranges": [{ "startRow": 0, "startCol": 9, "endRow": 0, "endCol": 9 }], "source": { "kind": "list", "items": ["Mic"] } }));
    let sheet = case.patched().get("xl/worksheets/sheet1.xml");
    let expected = EXCEL_LISTS
        .replace("</sheetData>", "")
        .replace(r#"count="4""#, r#"count="5""#)
        .replace("A1:A5", "A1:A2 A4:A5")
        .replace("</dataValidations>", "");
    assert!(sheet.contains(&expected), "{sheet}");
    assert!(sheet.contains(r#"sqref="J1"><formula1>"Mic"</formula1></dataValidation></dataValidations>"#), "{sheet}");
    assert!(sheet.contains(&X14_LIST.replace("C1:C5", "C3:C5")), "{sheet}");
}

#[test]
fn removing_the_list_from_another_sheet_leaves_no_empty_extension() {
    let mut case = excel_lists("liste-excel-stergere");
    case.model["sheets"][0]["validations"].as_array_mut().unwrap().pop();
    let sheet = case.patched().get("xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<extLst><ext uri="{X}"/></extLst>"#), "{sheet}");
    assert!(sheet.contains(EXCEL_LISTS), "{sheet}");
}

#[path = "xlsx_restruct_tests.rs"]
mod restruct;

#[path = "xlsx_patch_charts_tests.rs"]
mod charts;

#[path = "xlsx_hidden_tests.rs"]
mod hidden;
