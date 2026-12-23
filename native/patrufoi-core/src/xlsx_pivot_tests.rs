use super::*;
use rust_xlsxwriter::Workbook;
use std::io::{Cursor, Read};
use zip::ZipArchive;

fn workbook() -> Vec<u8> {
    let mut book = Workbook::new();
    let data = book.add_worksheet().set_name("Date").unwrap();
    data.write(0, 0, "Regiune").unwrap();
    data.write(0, 1, "Vanzari").unwrap();
    data.write(1, 0, "Nord & \"Sud\"").unwrap();
    data.write(1, 1, 5).unwrap();
    book.add_worksheet().set_name("Pivot 1").unwrap();
    book.save_to_buffer().unwrap()
}

fn job() -> Job {
    serde_json::from_str(
        r#"{"add":[{"sheet":"Pivot 1","name":"Pivot 1",
        "location":{"ref":"A1:B3","firstHeaderRow":1,"firstDataRow":1,"firstDataCol":1,"pageCount":0},
        "source":{"sheet":"Date","ref":"A1:B2"},
        "cacheFields":[{"name":"Regiune","numFmtId":0,"shared":{},"items":[["s","Nord & \"Sud\""]]},
          {"name":"Vanzari","numFmtId":0,"shared":{"containsNumber":"1"}}],
        "records":[[0,["n","5"]]],
        "pivotFields":[{"axis":"row","items":[{"x":0}]},{"data":true}],
        "rowFields":[0],"colFields":[],"pageFields":[],
        "dataFields":[{"name":"Sumă de Vanzari","fld":1}],
        "rowItems":[{"r":0,"x":[0]},{"t":"grand","x":[0]}],"colItems":[{"x":[]}],
        "rowGrand":true,"colGrand":true}]}"#,
    )
    .unwrap()
}

fn entries(bytes: &[u8]) -> HashMap<String, String> {
    let mut zip = ZipArchive::new(Cursor::new(bytes.to_vec())).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index(i).unwrap();
            let name = entry.name().unwrap().into_owned();
            let mut text = Vec::new();
            entry.read_to_end(&mut text).unwrap();
            (name, String::from_utf8_lossy(&text).into_owned())
        })
        .collect()
}

fn run(bytes: Vec<u8>, job: &Job, name: &str) -> Vec<u8> {
    let out = std::env::temp_dir().join(format!("patrufoi-pivot-{name}-{}.xlsx", std::process::id()));
    apply(bytes, job, &out).unwrap();
    let result = fs::read(&out).unwrap();
    let _ = fs::remove_file(&out);
    result
}

#[test]
fn adds_the_parts_and_removes_them_again() {
    let original = workbook();
    let with = run(original.clone(), &job(), "add");
    let parts = entries(&with);
    assert!(parts["xl/pivotTables/pivotTable1.xml"].contains("<location ref=\"A1:B3\""));
    assert!(parts["xl/pivotCache/pivotCacheDefinition1.xml"].contains("Nord &amp; &quot;Sud&quot;"));
    assert!(parts["xl/pivotCache/pivotCacheRecords1.xml"].contains("<r><x v=\"0\"/><n v=\"5\"/></r>"));
    assert!(parts["xl/workbook.xml"].contains("<pivotCache cacheId=\"1\""));
    assert!(parts["[Content_Types].xml"].contains("/xl/pivotTables/pivotTable1.xml"));
    assert!(parts["xl/worksheets/_rels/sheet2.xml.rels"].contains("pivotTable1.xml"));

    let remove = Job { add: Vec::new(), remove: vec!["xl/pivotTables/pivotTable1.xml".into()] };
    let without = entries(&run(with, &remove, "remove"));
    assert!(without.keys().all(|n| !n.contains("pivot")));
    assert!(!without["xl/workbook.xml"].contains("pivotCache"));
    assert!(!without["[Content_Types].xml"].contains("pivot"));
    assert!(!without["xl/worksheets/_rels/sheet2.xml.rels"].contains("pivot"));
    // Foile rămân octet cu octet.
    assert_eq!(without["xl/worksheets/sheet1.xml"], entries(&original)["xl/worksheets/sheet1.xml"]);
}

#[test]
fn a_second_table_gets_its_own_cache() {
    let once = run(workbook(), &job(), "first");
    let mut second = job();
    second.add[0].name = "Pivot 2".into();
    second.add[0].location.area = "E1:F3".into();
    let parts = entries(&run(once, &second, "second"));
    assert!(parts.contains_key("xl/pivotTables/pivotTable2.xml"));
    assert!(parts["xl/pivotTables/pivotTable2.xml"].contains("cacheId=\"2\""));
    assert_eq!(parts["xl/workbook.xml"].matches("<pivotCache ").count(), 2);
    assert_eq!(parts["xl/workbook.xml"].matches("<pivotCaches>").count(), 1);
}

#[test]
fn an_unknown_sheet_writes_nothing() {
    let mut bad = job();
    bad.add[0].sheet = "Alta".into();
    let out = std::env::temp_dir().join(format!("patrufoi-pivot-bad-{}.xlsx", std::process::id()));
    assert!(apply(workbook(), &bad, &out).is_err());
    assert!(!out.exists());
}
