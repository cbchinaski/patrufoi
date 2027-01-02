use crate::fs_retry::{rename_with_retry, temp_sibling};
use crate::xlsx_charts::{self, ChartOptions};
use crate::xlsx_formula_excel as formula_excel;
use crate::xlsx_hidden::{self, Hidden};
use crate::xlsx_patch_formula as formula_check;
use calamine::{open_workbook_auto, CellErrorType, Data, Reader, SheetType};
use quick_xml::events::Event;
use quick_xml::Reader as XmlReader;
use rust_xlsxwriter::{
    Color, DataValidation, DataValidationErrorStyle, Format, FormatAlign, FormatBorder, FormatUnderline, Formula,
    ObjectMovement, Workbook, Worksheet,
};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::HashMap;
use std::fs;
use std::io::{Cursor, Read as _, Write as _};
use std::path::{Path, PathBuf};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct SheetBorderEdge {
    /// Numele din Excel („thin”, „mediumDashed”…), păstrat ca atare.
    pub style: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Default)]
pub struct SheetBorders {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub top: Option<SheetBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub right: Option<SheetBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bottom: Option<SheetBorderEdge>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub left: Option<SheetBorderEdge>,
}

#[derive(Debug, Clone, Serialize, Deserialize, Default, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct SheetCellStyle {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub align: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bg: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub num_fmt: Option<String>,
    /// Codul de format exact din fișier; `num_fmt` rămâne doar categoria pentru butoane.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub num_fmt_code: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub wrap: Option<bool>,
    /// „top”, „center” sau „bottom”; lipsă când fișierul nu spune nimic.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub valign: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    /// Lipsă = Calibri.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_name: Option<String>,
    /// În puncte; lipsă = 11.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strike: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub borders: Option<SheetBorders>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetCellData {
    pub raw: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub value: Option<Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style: Option<SheetCellStyle>,
    /// Text în fișier care altfel ar fi citit ca număr sau TRUE/FALSE.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub is_text: bool,
    /// Doar la transport spre `xlsx patch`: forma OOXML a formulei, când diferă de `raw`.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub save_raw: Option<String>,
    /// Doar la transport: formula e aceeași, dar rezultatul ei s-a schimbat din cauza editărilor.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub value_changed: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct SheetMergeRange {
    pub start_row: u32,
    pub start_col: u16,
    pub end_row: u32,
    pub end_col: u16,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum SheetDataValidationSource {
    List { items: Vec<String> },
    Range {
        #[serde(rename = "ref")]
        range_ref: String,
    },
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct SheetDataValidation {
    pub ranges: Vec<SheetMergeRange>,
    pub source: SheetDataValidationSource,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strict: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub allow_blank: Option<bool>,
    /// Zona spre care duce numele definit din `source` (`Orase` → `'2026'!$A$1:$A$3`), doar pentru citit.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub resolved: Option<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct SheetCellRangeRef {
    pub sheet: String,
    pub min_row: u32,
    pub max_row: u32,
    pub min_col: u16,
    pub max_col: u16,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct SheetChartSeries {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name_ref: Option<SheetCellRangeRef>,
    pub values_ref: SheetCellRangeRef,
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub struct SheetChartAnchor {
    pub row: u32,
    pub col: u16,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetChart {
    pub id: String,
    pub kind: String,
    pub title: String,
    pub anchor: SheetChartAnchor,
    pub width_px: u32,
    pub height_px: u32,
    /// Graficul nu se strânge când i se ascund rândurile sau coloanele de dedesubt.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub fixed_size: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub categories_ref: Option<SheetCellRangeRef>,
    pub series: Vec<SheetChartSeries>,
    #[serde(flatten)]
    pub options: ChartOptions,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetTabData {
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub cells: HashMap<String, SheetCellData>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub col_widths: Option<HashMap<u16, u32>>,
    /// Doar înălțimile fixate (`customHeight`), în pixeli.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub row_heights: Option<HashMap<u32, u32>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub merges: Option<Vec<SheetMergeRange>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub validations: Option<Vec<SheetDataValidation>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub charts: Option<Vec<SheetChart>>,
    /// Rânduri sau coloane inserate ori șterse de la deschidere: peticul nu se poate face.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub structure_edited: bool,
    /// Foaie de lucru pe care calamine n-a putut-o citi: apare goală, deși în fișier are conținut.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub unreadable: bool,
    #[serde(flatten)]
    pub hidden: Hidden,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetWorkbook {
    pub title: String,
    pub sheets: Vec<SheetTabData>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub unsupported_chart_count: Option<usize>,
}

#[derive(Debug, Serialize)]
pub struct XlsxWriteResult {
    pub ok: bool,
    pub output_path: String,
    pub sheet_count: usize,
    pub cell_count: usize,
    #[serde(flatten)]
    pub broken: BrokenFormulas,
}

#[derive(Debug, Clone, Serialize, PartialEq)]
pub struct BrokenRef {
    pub sheet: String,
    pub cell: String,
}

/// Formulele greșite, scrise ca text: primele celule și numărul total.
#[derive(Debug, Clone, Default, Serialize)]
pub struct BrokenFormulas {
    #[serde(rename = "brokenFormulas")]
    pub cells: Vec<BrokenRef>,
    #[serde(rename = "brokenFormulaCount")]
    pub count: usize,
}

const MAX_BROKEN_LISTED: usize = 20;

/// O formulă sigur greșită ar face Excel să refuze tot fișierul: celula devine text, cu exact ce a tastat
/// omul (`raw`, nu forma `saveRaw`). `unchanged` = celula rămâne cum e în fișierul original.
pub(crate) fn texts_from_broken_formulas(
    sheets: &mut [SheetTabData],
    unchanged: impl Fn(&str, &str, &SheetCellData) -> bool,
) -> BrokenFormulas {
    let mut found = BrokenFormulas::default();
    for sheet in sheets {
        let mut hits: Vec<(u32, u16)> = Vec::new();
        for (key, cell) in &mut sheet.cells {
            if !matches!(cell_kind(cell), CellKind::Formula)
                || !formula_check::is_broken(cell.save_raw.as_deref().unwrap_or(&cell.raw))
                || unchanged(&sheet.id, key, cell)
            {
                continue;
            }
            (cell.is_text, cell.save_raw, cell.value, cell.value_changed) = (true, None, None, false);
            let at = key.split_once(',').and_then(|(r, c)| Some((r.trim().parse().ok()?, c.trim().parse().ok()?)));
            hits.extend(at);
        }
        hits.sort_unstable();
        found.count += hits.len();
        for (row, col) in hits.into_iter().take(MAX_BROKEN_LISTED.saturating_sub(found.cells.len())) {
            let cell = format!("{}{}", formula_check::column_letters(u32::from(col)), row + 1);
            found.cells.push(BrokenRef { sheet: sheet.name.clone(), cell });
        }
    }
    found
}

/// Adevărat dacă un text ar fi citit ca număr sau boolean (la scriere sau în motorul de calcul).
pub(crate) fn reads_as_non_text(s: &str) -> bool {
    // Text care începe cu `=` (o formulă greșită păstrată ca text).
    if s.starts_with('=') {
        return true;
    }
    let t = s.trim();
    if t.eq_ignore_ascii_case("TRUE") || t.eq_ignore_ascii_case("FALSE") {
        return true;
    }
    if is_leading_zero_string(t) {
        return false;
    }
    if t.parse::<f64>().is_ok_and(f64::is_finite) {
        return true;
    }
    // „0x1F”, „0b1”, „0o7”: numere pentru JavaScript.
    let radix = match t.get(..2) {
        Some("0x" | "0X") => 16,
        Some("0b" | "0B") => 2,
        Some("0o" | "0O") => 8,
        _ => return false,
    };
    t.len() > 2 && t[2..].chars().all(|c| c.is_digit(radix))
}

fn data_to_cell(d: &Data) -> Option<SheetCellData> {
    match d {
        Data::Empty => None,
        Data::Int(i) => Some(SheetCellData {
            raw: i.to_string(),
            value: Some(Value::from(*i)),
            style: None,
            is_text: false,
            save_raw: None,
            value_changed: false,
        }),
        Data::Float(f) => {
            let raw = if f.fract() == 0.0 && f.abs() < 1e15 {
                format!("{:.0}", f)
            } else {
                f.to_string()
            };
            Some(SheetCellData {
                raw,
                value: serde_json::Number::from_f64(*f).map(Value::Number),
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            })
        }
        Data::String(s) => {
            if s.is_empty() {
                None
            } else {
                Some(SheetCellData {
                    raw: s.clone(),
                    value: Some(Value::String(s.clone())),
                    style: None,
                    is_text: reads_as_non_text(s),
                    save_raw: None,
                    value_changed: false,
                })
            }
        }
        Data::Bool(b) => Some(SheetCellData {
            raw: if *b { "TRUE".to_string() } else { "FALSE".to_string() },
            value: Some(Value::Bool(*b)),
            style: None,
            is_text: false,
            save_raw: None,
            value_changed: false,
        }),
        Data::DateTime(dt) => {
            let serial = dt.as_f64();
            let raw = if serial.fract() == 0.0 && serial.abs() < 1e15 {
                format!("{serial:.0}")
            } else {
                serial.to_string()
            };
            Some(SheetCellData {
                raw,
                value: serde_json::Number::from_f64(serial).map(Value::Number),
                style: Some(SheetCellStyle {
                    num_fmt: Some("date".to_string()),
                    ..Default::default()
                }),
                is_text: false,
                save_raw: None,
                value_changed: false,
            })
        }
        Data::DateTimeIso(s) | Data::DurationIso(s) => Some(SheetCellData {
            raw: s.clone(),
            value: Some(Value::String(s.clone())),
            style: None,
            is_text: false,
            save_raw: None,
            value_changed: false,
        }),
        Data::Error(e) => {
            let s = match e {
                CellErrorType::Div0 => "#DIV/0!",
                CellErrorType::NA => "#N/A",
                CellErrorType::Name => "#NAME?",
                CellErrorType::Null => "#NULL!",
                CellErrorType::Num => "#NUM!",
                CellErrorType::Ref => "#REF!",
                CellErrorType::Value => "#VALUE!",
                CellErrorType::GettingData => "#GETTING_DATA",
            }
            .to_string();
            Some(SheetCellData {
                raw: s.clone(),
                value: Some(Value::String(s)),
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            })
        }
    }
}

pub(crate) fn parse_a1_ref(ref_str: &str) -> Option<(u32, u16)> {
    let bytes = ref_str.trim().as_bytes();
    let mut split = 0usize;
    while split < bytes.len() && bytes[split].is_ascii_alphabetic() {
        split += 1;
    }
    if split == 0 || split == bytes.len() {
        return None;
    }
    let mut col: u32 = 0;
    for &b in &bytes[..split] {
        let up = b.to_ascii_uppercase();
        col = col * 26 + ((up - b'A') as u32 + 1);
    }
    let row = std::str::from_utf8(&bytes[split..]).ok()?.parse::<u32>().ok()?;
    if row == 0 || col == 0 || col > u16::MAX as u32 {
        return None;
    }
    Some((row - 1, (col - 1) as u16))
}

fn parse_merge_ref(ref_str: &str) -> Option<SheetMergeRange> {
    let (a, b) = ref_str.split_once(':')?;
    let (r1, c1) = parse_a1_ref(a)?;
    let (r2, c2) = parse_a1_ref(b)?;
    Some(SheetMergeRange {
        start_row: r1.min(r2),
        start_col: c1.min(c2),
        end_row: r1.max(r2),
        end_col: c1.max(c2),
    })
}

/// Formatele predefinite din ECMA-376 (id 0 / General nu are cod).
pub(crate) fn builtin_num_fmt_code(id: u32) -> Option<&'static str> {
    Some(match id {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => r##""$"#,##0_);("$"#,##0)"##,
        6 => r##""$"#,##0_);[Red]("$"#,##0)"##,
        7 => r##""$"#,##0.00_);("$"#,##0.00)"##,
        8 => r##""$"#,##0.00_);[Red]("$"#,##0.00)"##,
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        41 => r##"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"##,
        42 => r##"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"##,
        43 => r##"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"##,
        44 => r##"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"##,
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

fn num_fmt_code(num_fmt_id: u32, custom_fmts: &HashMap<u32, String>) -> Option<String> {
    let code = match custom_fmts.get(&num_fmt_id) {
        Some(c) => c.as_str(),
        None => builtin_num_fmt_code(num_fmt_id)?,
    };
    if code.is_empty() || code.eq_ignore_ascii_case("general") {
        return None;
    }
    Some(code.to_string())
}

/// Codul fără texte între ghilimele, caractere escapate, spațieri `_x` / `*x` și secțiuni `[...]`.
fn num_fmt_skeleton(code: &str) -> String {
    let mut out = String::new();
    let mut chars = code.chars();
    while let Some(ch) = chars.next() {
        match ch {
            '"' => {
                chars.by_ref().find(|&c| c == '"');
            }
            '[' => {
                chars.by_ref().find(|&c| c == ']');
            }
            '\\' | '_' | '*' => {
                chars.next();
            }
            _ => out.push(ch.to_ascii_lowercase()),
        }
    }
    out
}

/// Categoria pentru butoane. „currency” înseamnă doar lei: alte monede sunt „number”.
fn classify_num_fmt(code: &str) -> Option<String> {
    let skeleton = num_fmt_skeleton(code);
    let low = code.to_lowercase();
    let kind = if skeleton != "general" && skeleton.contains(['y', 'm', 'd', 'h', 's']) {
        "date"
    } else if skeleton.contains('%') {
        "percent"
    } else if low.contains("lei") || low.contains("ron") {
        "currency"
    } else if low.contains("0.00")
        || low.contains("#,##0")
        || (skeleton.contains(['0', '#'])
            && !skeleton.contains(['/', 'e'])
            && !["[<", "[>", "[="].iter().any(|c| low.contains(c)))
    {
        "number"
    } else {
        return None;
    };
    Some(kind.to_string())
}

fn normalize_argb_to_hex(raw: &str) -> Option<String> {
    let s = raw.trim().trim_start_matches('#');
    let rgb = if s.len() == 8 { &s[2..] } else if s.len() == 6 { s } else { return None };
    if rgb.eq_ignore_ascii_case("000000") || rgb.eq_ignore_ascii_case("ffffff") {
        // Ignore default/transparent auto colors unless explicitly needed
    }
    if rgb.chars().all(|c| c.is_ascii_hexdigit()) {
        Some(format!("#{}", rgb.to_lowercase()))
    } else {
        None
    }
}

fn attr_str<'a>(attr: &'a quick_xml::events::attributes::Attribute<'a>) -> Option<&'a str> {
    Some(attr.value.as_ref())
}

/// Paleta implicită „indexed” din Excel (0–63).
const INDEXED_COLORS: [u32; 64] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
    0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
    0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
    0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
    0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
    0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
    0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
];

/// Culorile temei, în ordinea indicilor din styles.xml: lt1, dk1, lt2, dk2, accent1–6, linkuri.
fn parse_theme_colors(theme_xml: &str) -> [u32; 12] {
    let mut colors: [u32; 12] = [
        0xFFFFFF, 0x000000, 0xEEECE1, 0x1F497D, 0x4F81BD, 0xC0504D, 0x9BBB59, 0x8064A2, 0x4BACC6,
        0xF79646, 0x0000FF, 0x800080,
    ];
    let mut reader = XmlReader::from_str(theme_xml);
    reader.config_mut().trim_text(true);
    let mut buf = Vec::new();
    let mut in_scheme = false;
    let mut slot: Option<usize> = None;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => match e.name().local_name().as_ref() {
                "clrScheme" => in_scheme = true,
                "lt1" => slot = Some(0),
                "dk1" => slot = Some(1),
                "lt2" => slot = Some(2),
                "dk2" => slot = Some(3),
                "accent1" => slot = Some(4),
                "accent2" => slot = Some(5),
                "accent3" => slot = Some(6),
                "accent4" => slot = Some(7),
                "accent5" => slot = Some(8),
                "accent6" => slot = Some(9),
                "hlink" => slot = Some(10),
                "folHlink" => slot = Some(11),
                tag @ ("srgbClr" | "sysClr") if in_scheme => {
                    let wanted = if tag == "srgbClr" { "val" } else { "lastClr" };
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == wanted {
                            let rgb = attr_str(&attr).and_then(|v| u32::from_str_radix(v, 16).ok());
                            if let (Some(i), Some(rgb)) = (slot, rgb) {
                                colors[i] = rgb;
                            }
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::End(ref e)) if e.name().local_name().as_ref() == "clrScheme" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    colors
}

/// `<indexedColors>` înlocuiește paleta implicită; stă la sfârșitul fișierului, deci se citește întâi.
fn parse_indexed_colors(styles_xml: &str) -> Vec<u32> {
    let mut colors = INDEXED_COLORS.to_vec();
    let mut reader = XmlReader::from_str(styles_xml);
    reader.config_mut().trim_text(true);
    let mut buf = Vec::new();
    let mut in_list = false;
    let mut next = 0usize;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => match e.name().local_name().as_ref() {
                "indexedColors" => in_list = true,
                "rgbColor" if in_list => {
                    for attr in e.attributes().flatten() {
                        let hex = attr_str(&attr).and_then(normalize_argb_to_hex);
                        let rgb = hex.and_then(|h| u32::from_str_radix(&h[1..], 16).ok());
                        if let (Some(rgb), Some(slot)) = (rgb, colors.get_mut(next)) {
                            *slot = rgb;
                        }
                    }
                    next += 1;
                }
                _ => {}
            },
            Ok(Event::End(ref e)) if e.name().local_name().as_ref() == "indexedColors" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    colors
}

/// Nuanța din Excel: luminozitatea (HSL) urcă spre alb sau coboară spre negru.
fn apply_tint(rgb: u32, tint: f64) -> u32 {
    let channel = |shift: u32| f64::from((rgb >> shift) & 0xFF) / 255.0;
    let (r, g, b) = (channel(16), channel(8), channel(0));
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    let d = max - min;
    let (h, s) = if d == 0.0 {
        (0.0, 0.0)
    } else {
        let s = d / (1.0 - (2.0 * l - 1.0).abs());
        let h = if max == r {
            ((g - b) / d).rem_euclid(6.0)
        } else if max == g {
            (b - r) / d + 2.0
        } else {
            (r - g) / d + 4.0
        };
        (h, s)
    };
    let l = if tint < 0.0 { l * (1.0 + tint) } else { l * (1.0 - tint) + tint }.clamp(0.0, 1.0);
    let c = (1.0 - (2.0 * l - 1.0).abs()) * s;
    let x = c * (1.0 - (h.rem_euclid(2.0) - 1.0).abs());
    let (r, g, b) = match h as u32 {
        0 => (c, x, 0.0),
        1 => (x, c, 0.0),
        2 => (0.0, c, x),
        3 => (0.0, x, c),
        4 => (x, 0.0, c),
        _ => (c, 0.0, x),
    };
    let byte = |v: f64| ((v + l - c / 2.0) * 255.0).round().clamp(0.0, 255.0) as u32;
    (byte(r) << 16) | (byte(g) << 8) | byte(b)
}

struct Palette {
    theme: [u32; 12],
    indexed: Vec<u32>,
}

impl Palette {
    /// Culoarea unui `<color>` / `<fgColor>`; `auto` și culorile de sistem înseamnă „lipsă”.
    /// `text`: culoarea de temă 1 fără nuanță e cea obișnuită a textului, deci tot „lipsă”.
    fn resolve(&self, e: &quick_xml::events::BytesStart, text: bool) -> Option<String> {
        let mut rgb = None;
        let mut theme = None;
        let mut indexed = None;
        let mut tint = 0.0f64;
        for attr in e.attributes().flatten() {
            let Some(v) = attr_str(&attr) else { continue };
            match attr.key.local_name().as_ref() {
                "auto" if v == "1" || v == "true" => return None,
                "rgb" => rgb = normalize_argb_to_hex(v),
                "theme" => theme = v.parse::<usize>().ok(),
                "indexed" => indexed = v.parse::<usize>().ok(),
                "tint" => tint = v.parse().unwrap_or(0.0),
                _ => {}
            }
        }
        if text && theme == Some(1) && tint == 0.0 {
            return None;
        }
        let base = match (rgb, theme, indexed) {
            (Some(hex), _, _) => u32::from_str_radix(&hex[1..], 16).ok()?,
            (None, Some(i), _) => *self.theme.get(i)?,
            (None, None, Some(i)) => *self.indexed.get(i)?,
            _ => return None,
        };
        let out = if tint == 0.0 { base } else { apply_tint(base, tint) };
        Some(format!("#{out:06x}"))
    }
}

/// Valoarea unui comutator de font (`<b/>`, `<i val="0"/>`, `<u val="none"/>`).
fn flag_on(e: &quick_xml::events::BytesStart) -> bool {
    !e.attributes().flatten().any(|attr| {
        attr.key.local_name().as_ref() == "val"
            && attr_str(&attr)
                .is_some_and(|v| v == "0" || v == "none" || v.eq_ignore_ascii_case("false"))
    })
}

fn val_attr(e: &quick_xml::events::BytesStart) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|attr| attr.key.local_name().as_ref() == "val")
        .and_then(|attr| attr_str(&attr).map(str::to_string))
}

fn border_edge_mut<'a>(borders: &'a mut SheetBorders, side: &str) -> Option<&'a mut Option<SheetBorderEdge>> {
    match side {
        "top" => Some(&mut borders.top),
        "right" | "end" => Some(&mut borders.right),
        "bottom" => Some(&mut borders.bottom),
        "left" | "start" => Some(&mut borders.left),
        _ => None,
    }
}

#[cfg(test)]
fn parse_styles_xml(styles_xml: &str) -> Vec<SheetCellStyle> {
    parse_styles_with_theme(styles_xml, "")
}

pub(crate) fn parse_styles_with_theme(styles_xml: &str, theme_xml: &str) -> Vec<SheetCellStyle> {
    let palette = Palette {
        theme: parse_theme_colors(theme_xml),
        indexed: parse_indexed_colors(styles_xml),
    };
    let mut reader = XmlReader::from_str(styles_xml);
    reader.config_mut().trim_text(true);

    let mut custom_fmts: HashMap<u32, String> = HashMap::new();
    // Fonturile și chenarele sunt ținute ca stiluri parțiale, apoi adunate în fiecare <xf>.
    let mut fonts: Vec<SheetCellStyle> = Vec::new();
    let mut fills_bg: Vec<Option<String>> = Vec::new();
    let mut borders: Vec<SheetBorders> = Vec::new();
    let mut xf_styles: Vec<SheetCellStyle> = Vec::new();

    let mut in_fonts = false;
    let mut cur_font: Option<SheetCellStyle> = None;
    let mut in_fills = false;
    let mut in_fill = false;
    let mut cur_fill_bg: Option<String> = None;
    let mut fill_none = false;
    let mut in_borders = false;
    let mut cur_border: Option<SheetBorders> = None;
    let mut cur_side = String::new();
    let mut in_cell_xfs = false;
    let mut cur_xf: Option<SheetCellStyle> = None;

    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(ref ev @ (Event::Start(ref e) | Event::Empty(ref e))) => {
                let is_empty = matches!(ev, Event::Empty(_));
                let name = e.name();
                let local = name.local_name();
                match local.as_ref() {
                    "numFmt" => {
                        let mut id_opt = None;
                        let mut code_opt = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.local_name().as_ref() == "numFmtId" {
                                id_opt = attr_str(&attr).and_then(|v| v.parse::<u32>().ok());
                            } else if attr.key.local_name().as_ref() == "formatCode" {
                                code_opt = attr_str(&attr).map(|v| {
                                    quick_xml::escape::unescape(v)
                                        .map_or_else(|_| v.to_string(), |s| s.into_owned())
                                });
                            }
                        }
                        if let (Some(id), Some(code)) = (id_opt, code_opt) {
                            custom_fmts.insert(id, code);
                        }
                    }
                    "fonts" if !is_empty => in_fonts = true,
                    "font" if in_fonts => {
                        if is_empty {
                            fonts.push(SheetCellStyle::default());
                        } else {
                            cur_font = Some(SheetCellStyle::default());
                        }
                    }
                    tag @ ("b" | "i" | "u" | "strike" | "sz" | "name" | "color") if cur_font.is_some() => {
                        if let Some(font) = cur_font.as_mut() {
                            let on = flag_on(e).then_some(true);
                            match tag {
                                "b" => font.bold = on,
                                "i" => font.italic = on,
                                "u" => font.underline = on,
                                "strike" => font.strike = on,
                                // Calibri 11 e ce scriem implicit: nu se ține.
                                "sz" => {
                                    font.font_size = val_attr(e)
                                        .and_then(|v| v.parse::<f64>().ok())
                                        .filter(|&v| v > 0.0 && v != 11.0);
                                }
                                "name" => font.font_name = val_attr(e).filter(|v| v != "Calibri"),
                                _ => font.color = palette.resolve(e, true),
                            }
                        }
                    }
                    "fills" if !is_empty => in_fills = true,
                    "fill" if in_fills => {
                        if is_empty {
                            fills_bg.push(None);
                        } else {
                            in_fill = true;
                            cur_fill_bg = None;
                            fill_none = false;
                        }
                    }
                    "patternFill" if in_fill => {
                        fill_none = e.attributes().flatten().any(|attr| {
                            attr.key.local_name().as_ref() == "patternType"
                                && attr_str(&attr) == Some("none")
                        });
                    }
                    "fgColor" if in_fill && !fill_none => cur_fill_bg = palette.resolve(e, false),
                    "borders" if !is_empty => in_borders = true,
                    "border" if in_borders => {
                        if is_empty {
                            borders.push(SheetBorders::default());
                        } else {
                            cur_border = Some(SheetBorders::default());
                        }
                    }
                    side @ ("left" | "right" | "top" | "bottom" | "start" | "end" | "diagonal")
                        if cur_border.is_some() =>
                    {
                        cur_side = side.to_string();
                        let style = e
                            .attributes()
                            .flatten()
                            .find(|attr| attr.key.local_name().as_ref() == "style")
                            .and_then(|attr| attr_str(&attr).map(str::to_string))
                            .filter(|v| v != "none");
                        if let (Some(style), Some(border)) = (style, cur_border.as_mut()) {
                            if let Some(edge) = border_edge_mut(border, side) {
                                *edge = Some(SheetBorderEdge { style, color: None });
                            }
                        }
                    }
                    "color" if cur_border.is_some() => {
                        if let Some(border) = cur_border.as_mut() {
                            if let Some(Some(edge)) = border_edge_mut(border, &cur_side) {
                                edge.color = palette.resolve(e, false);
                            }
                        }
                    }
                    "cellXfs" if !is_empty => in_cell_xfs = true,
                    "xf" if in_cell_xfs => {
                        let mut num_fmt_id = 0u32;
                        let mut font_id = 0usize;
                        let mut fill_id = 0usize;
                        let mut border_id = 0usize;
                        for attr in e.attributes().flatten() {
                            let id = attr_str(&attr).and_then(|v| v.parse::<usize>().ok()).unwrap_or(0);
                            match attr.key.local_name().as_ref() {
                                "numFmtId" => num_fmt_id = id as u32,
                                "fontId" => font_id = id,
                                "fillId" => fill_id = id,
                                "borderId" => border_id = id,
                                _ => {}
                            }
                        }
                        let mut xf = fonts.get(font_id).cloned().unwrap_or_default();
                        if fill_id >= 2 {
                            xf.bg = fills_bg.get(fill_id).cloned().flatten();
                        }
                        xf.borders = borders
                            .get(border_id)
                            .filter(|&b| *b != SheetBorders::default())
                            .cloned();
                        xf.num_fmt_code = num_fmt_code(num_fmt_id, &custom_fmts);
                        xf.num_fmt = xf.num_fmt_code.as_deref().and_then(classify_num_fmt);
                        if is_empty {
                            xf_styles.push(xf);
                        } else {
                            cur_xf = Some(xf);
                        }
                    }
                    "alignment" if cur_xf.is_some() => {
                        if let Some(ref mut xf) = cur_xf {
                            for attr in e.attributes().flatten() {
                                let Some(v) = attr_str(&attr) else { continue };
                                let low = v.to_lowercase();
                                match attr.key.local_name().as_ref() {
                                    "horizontal" if matches!(low.as_str(), "left" | "center" | "right") => {
                                        xf.align = Some(low);
                                    }
                                    "vertical" if matches!(low.as_str(), "top" | "center" | "bottom") => {
                                        xf.valign = Some(low);
                                    }
                                    "wrapText" if matches!(low.as_str(), "1" | "true") => {
                                        xf.wrap = Some(true);
                                    }
                                    _ => {}
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::End(ref e)) => {
                let name = e.name();
                match name.local_name().as_ref() {
                    "fonts" => in_fonts = false,
                    "font" if in_fonts => fonts.push(cur_font.take().unwrap_or_default()),
                    "fills" => in_fills = false,
                    "fill" if in_fills => {
                        fills_bg.push(cur_fill_bg.take());
                        in_fill = false;
                    }
                    "borders" => in_borders = false,
                    "border" if in_borders => borders.push(cur_border.take().unwrap_or_default()),
                    "cellXfs" => in_cell_xfs = false,
                    "xf" if in_cell_xfs => {
                        if let Some(xf) = cur_xf.take() {
                            xf_styles.push(xf);
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    xf_styles
}

#[derive(Default)]
struct SheetXmlMeta {
    cell_styles: HashMap<(u32, u16), SheetCellStyle>,
    col_widths: HashMap<u16, u32>,
    row_heights: HashMap<u32, u32>,
    merges: Vec<SheetMergeRange>,
    validations: Vec<SheetDataValidation>,
    charts: Vec<SheetChart>,
    unsupported_charts: usize,
    chart_places: Vec<ChartPlace>,
    hidden: Hidden,
}

fn excel_col_width_to_px(width: f64) -> u32 {
    if !width.is_finite() || width <= 0.0 {
        return 0;
    }
    let px = if width < 1.0 {
        width * 12.0
    } else {
        width * 7.0
    };
    px.round().max(1.0) as u32
}

/// Grila aplicației are 52 de coloane; celulele goale stilizate se țin doar în zona ei.
const MAX_GRID_COLS: u16 = 52;
const MAX_BLANK_ROW: u32 = 10_000;
const MAX_BLANK_CELLS: usize = 20_000;

/// Limita din Excel: 409 pt.
pub(crate) const MAX_ROW_HEIGHT_PX: u32 = 545;
/// Înălțimea unui rând fără `ht`, cea cu care rust_xlsxwriter așază și graficele.
const DEFAULT_ROW_HEIGHT_PX: u32 = 20;

pub(crate) fn resolve_zip_rel_path(base_dir: &str, target: &str) -> String {
    let trimmed = target.trim();
    if let Some(stripped) = trimmed.strip_prefix('/') {
        return stripped.to_string();
    }
    let mut parts: Vec<&str> = base_dir
        .split('/')
        .filter(|s| !s.is_empty())
        .collect();
    for seg in trimmed.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            other => parts.push(other),
        }
    }
    parts.join("/")
}

pub(crate) fn parse_rels_xml(xml: &str) -> Vec<(String, String, String)> {
    let mut rels = Vec::new();
    let mut reader = XmlReader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                if e.name().local_name().as_ref() == "Relationship" {
                    let mut id = None;
                    let mut rtype = None;
                    let mut target = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.local_name().as_ref() {
                            "Id" => id = attr_str(&attr).map(str::to_string),
                            "Type" => rtype = attr_str(&attr).map(str::to_string),
                            "Target" => target = attr_str(&attr).map(str::to_string),
                            _ => {}
                        }
                    }
                    if let (Some(i), Some(ty), Some(tg)) = (id, rtype, target) {
                        rels.push((i, ty, tg));
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    rels
}

fn parse_chart_formula_ref(formula: &str, default_sheet: &str) -> Option<SheetCellRangeRef> {
    let trimmed = formula.trim().trim_start_matches('=');
    let mut split_bang = None;
    let mut in_quote = false;
    let bytes = trimmed.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'\'' {
            if in_quote && i + 1 < bytes.len() && bytes[i + 1] == b'\'' {
                i += 2;
                continue;
            }
            in_quote = !in_quote;
        } else if bytes[i] == b'!' && !in_quote {
            split_bang = Some(i);
        }
        i += 1;
    }

    let (sheet_name, cell_part) = if let Some(idx) = split_bang {
        let raw_sheet = trimmed[..idx].trim();
        let unquoted = if raw_sheet.starts_with('\'') && raw_sheet.ends_with('\'') && raw_sheet.len() >= 2 {
            raw_sheet[1..raw_sheet.len() - 1].replace("''", "'")
        } else {
            raw_sheet.to_string()
        };
        (unquoted, trimmed[idx + 1..].trim())
    } else {
        (default_sheet.to_string(), trimmed)
    };

    let clean_part = cell_part.replace('$', "");
    if let Some((a, b)) = clean_part.split_once(':') {
        let (r1, c1) = parse_a1_ref(a)?;
        let (r2, c2) = parse_a1_ref(b)?;
        Some(SheetCellRangeRef {
            sheet: sheet_name,
            min_row: r1.min(r2),
            max_row: r1.max(r2),
            min_col: c1.min(c2),
            max_col: c1.max(c2),
        })
    } else {
        let (r, c) = parse_a1_ref(&clean_part)?;
        Some(SheetCellRangeRef {
            sheet: sheet_name,
            min_row: r,
            max_row: r,
            min_col: c,
            max_col: c,
        })
    }
}

struct DrawingChartAnchor {
    r_id: String,
    row: u32,
    col: u16,
    width_px: u32,
    height_px: u32,
    fixed_size: bool,
}

fn parse_drawing_xml(
    xml: &str,
    col_widths: &HashMap<u16, u32>,
    row_heights: &HashMap<u32, u32>,
    hidden: &Hidden,
) -> Vec<DrawingChartAnchor> {
    let mut out = Vec::new();
    let mut reader = XmlReader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut buf = Vec::new();

    let mut in_anchor = false;
    let mut is_two_cell = false;
    let mut fixed_size = false;
    let mut in_from = false;
    let mut in_to = false;
    let mut cur_tag = String::new();
    let mut from_col: u16 = 0;
    let mut from_col_off: i64 = 0;
    let mut from_row: u32 = 0;
    let mut from_row_off: i64 = 0;
    let mut to_col: Option<u16> = None;
    let mut to_col_off: i64 = 0;
    let mut to_row: Option<u32> = None;
    let mut to_row_off: i64 = 0;
    let mut ext_cx: Option<u64> = None;
    let mut ext_cy: Option<u64> = None;
    let mut chart_rid: Option<String> = None;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) => {
                let lname = e.name().local_name();
                let lname = lname.as_ref();
                match lname {
                    "twoCellAnchor" | "oneCellAnchor" => {
                        in_anchor = true;
                        is_two_cell = lname == "twoCellAnchor";
                        // Mărimea e cea de pe ecran: rândurile ascunse nu intră în ea.
                        fixed_size = !is_two_cell
                            || e.attributes().flatten().any(|a| {
                                a.key.local_name().as_ref() == "editAs"
                                    && matches!(attr_str(&a), Some("oneCell" | "absolute"))
                            });
                        in_from = false;
                        in_to = false;
                        from_col = 0;
                        from_col_off = 0;
                        from_row = 0;
                        from_row_off = 0;
                        to_col = None;
                        to_col_off = 0;
                        to_row = None;
                        to_row_off = 0;
                        ext_cx = None;
                        ext_cy = None;
                        chart_rid = None;
                    }
                    "from" if in_anchor => in_from = true,
                    "to" if in_anchor => in_to = true,
                    "col" | "colOff" | "row" | "rowOff" if in_from || in_to => {
                        cur_tag = lname.to_string()
                    }
                    "ext" if in_anchor && !is_two_cell => {
                        let mut cx_val = None;
                        let mut cy_val = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.local_name().as_ref() {
                                "cx" => cx_val = attr_str(&attr).and_then(|v| v.parse::<u64>().ok()),
                                "cy" => cy_val = attr_str(&attr).and_then(|v| v.parse::<u64>().ok()),
                                _ => {}
                            }
                        }
                        if let (Some(cx), Some(cy)) = (cx_val, cy_val) {
                            if cx > 0 && cy > 0 {
                                ext_cx = Some(cx);
                                ext_cy = Some(cy);
                            }
                        }
                    }
                    "chart" if in_anchor => {
                        for attr in e.attributes().flatten() {
                            if attr.key.local_name().as_ref() == "id" {
                                chart_rid = attr_str(&attr).map(str::to_string);
                            }
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(ref e)) => {
                let lname = e.name().local_name();
                let lname = lname.as_ref();
                if in_anchor && !is_two_cell && lname == "ext" {
                    let mut cx_val = None;
                    let mut cy_val = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.local_name().as_ref() {
                            "cx" => cx_val = attr_str(&attr).and_then(|v| v.parse::<u64>().ok()),
                            "cy" => cy_val = attr_str(&attr).and_then(|v| v.parse::<u64>().ok()),
                            _ => {}
                        }
                    }
                    if let (Some(cx), Some(cy)) = (cx_val, cy_val) {
                        if cx > 0 && cy > 0 {
                            ext_cx = Some(cx);
                            ext_cy = Some(cy);
                        }
                    }
                } else if in_anchor && lname == "chart" {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == "id" {
                            chart_rid = attr_str(&attr).map(str::to_string);
                        }
                    }
                }
            }
            Ok(Event::Text(ref e)) => {
                if !cur_tag.is_empty() {
                    let raw: &str = e.as_ref();
                    let txt = quick_xml::escape::unescape(raw).unwrap_or_else(|_| raw.into());
                    let t = txt.trim();
                    if in_from {
                        match cur_tag.as_str() {
                            "col" => {
                                if let Ok(v) = t.parse::<u16>() {
                                    from_col = v;
                                }
                            }
                            "colOff" => {
                                if let Ok(v) = t.parse::<i64>() {
                                    from_col_off = v;
                                }
                            }
                            "row" => {
                                if let Ok(v) = t.parse::<u32>() {
                                    from_row = v;
                                }
                            }
                            "rowOff" => {
                                if let Ok(v) = t.parse::<i64>() {
                                    from_row_off = v;
                                }
                            }
                            _ => {}
                        }
                    } else if in_to {
                        match cur_tag.as_str() {
                            "col" => {
                                if let Ok(v) = t.parse::<u16>() {
                                    to_col = Some(v);
                                }
                            }
                            "colOff" => {
                                if let Ok(v) = t.parse::<i64>() {
                                    to_col_off = v;
                                }
                            }
                            "row" => {
                                if let Ok(v) = t.parse::<u32>() {
                                    to_row = Some(v);
                                }
                            }
                            "rowOff" => {
                                if let Ok(v) = t.parse::<i64>() {
                                    to_row_off = v;
                                }
                            }
                            _ => {}
                        }
                    }
                }
            }
            Ok(Event::End(ref e)) => {
                let lname = e.name().local_name();
                match lname.as_ref() {
                    "col" | "colOff" | "row" | "rowOff" => cur_tag.clear(),
                    "from" => in_from = false,
                    "to" => in_to = false,
                    "twoCellAnchor" | "oneCellAnchor" => {
                        if let Some(rid) = chart_rid.take() {
                            let (width_px, height_px) = if is_two_cell {
                                let w = if let Some(tc) = to_col {
                                    let mut cols_px: f64 = 0.0;
                                    if tc >= from_col {
                                        for c in from_col..tc {
                                            if fixed_size && hidden.has_col(c) {
                                                continue;
                                            }
                                            cols_px += col_widths.get(&c).copied().unwrap_or(64) as f64;
                                        }
                                    }
                                    let raw_w = cols_px + (to_col_off - from_col_off) as f64 / 9525.0;
                                    (raw_w.round().max(0.0) as u32).clamp(240, 1200)
                                } else {
                                    480
                                };
                                let h = if let Some(tr) = to_row {
                                    let rows_px: f64 = (from_row..tr)
                                        .take(2000)
                                        .filter(|&r| !(fixed_size && hidden.has_row(r)))
                                        .map(|r| {
                                            f64::from(row_heights.get(&r).copied().unwrap_or(DEFAULT_ROW_HEIGHT_PX))
                                        })
                                        .sum();
                                    let raw_h = rows_px + (to_row_off - from_row_off) as f64 / 9525.0;
                                    (raw_h.round().max(0.0) as u32).clamp(160, 800)
                                } else {
                                    288
                                };
                                (w, h)
                            } else {
                                let w = ext_cx
                                    .filter(|&cx| cx > 0)
                                    .map(|cx| ((cx as f64 / 9525.0).round() as u32).clamp(240, 1200))
                                    .unwrap_or(480);
                                let h = ext_cy
                                    .filter(|&cy| cy > 0)
                                    .map(|cy| ((cy as f64 / 9525.0).round() as u32).clamp(160, 800))
                                    .unwrap_or(288);
                                (w, h)
                            };
                            out.push(DrawingChartAnchor {
                                r_id: rid,
                                row: from_row,
                                col: from_col,
                                width_px,
                                height_px,
                                fixed_size,
                            });
                        }
                        in_anchor = false;
                        is_two_cell = false;
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    out
}

fn parse_chart_xml(
    xml: &str,
    default_sheet: &str,
    anchor: &DrawingChartAnchor,
    chart_idx: usize,
) -> Option<SheetChart> {
    let mut reader = XmlReader::from_str(xml);
    let mut buf = Vec::new();

    let mut in_plot_area = false;
    let mut in_title = false;
    let mut in_ser = false;
    let mut ser_section: Option<&'static str> = None; // "tx" | "cat" | "val"
    let mut reading_tag: Option<&'static str> = None; // "f" | "t" | "v"

    let mut chart_kinds: Vec<&'static str> = Vec::new();
    let mut has_unsupported_kind = false;
    // Paragrafele titlului; bucățile unui paragraf se lipesc fără spațiu, ca în Excel.
    let mut title_parts: Vec<String> = Vec::new();
    let mut new_paragraph = true;
    let mut text = String::new();

    let mut categories_ref: Option<SheetCellRangeRef> = None;
    let mut series: Vec<SheetChartSeries> = Vec::new();
    let mut cur_name_ref: Option<SheetCellRangeRef> = None;
    let mut cur_cat_ref: Option<SheetCellRangeRef> = None;
    let mut cur_val_ref: Option<SheetCellRangeRef> = None;

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) => {
                let lname = e.name().local_name();
                match lname.as_ref() {
                    "plotArea" => in_plot_area = true,
                    "title" if !in_plot_area => in_title = true,
                    "barChart" if in_plot_area => chart_kinds.push("bar"),
                    "lineChart" if in_plot_area => chart_kinds.push("line"),
                    "pieChart" if in_plot_area => chart_kinds.push("pie"),
                    "areaChart" if in_plot_area => chart_kinds.push("area"),
                    "doughnutChart" if in_plot_area => chart_kinds.push("doughnut"),
                    "scatterChart" if in_plot_area => chart_kinds.push("scatter"),
                    "bar3DChart"
                    | "line3DChart"
                    | "pie3DChart"
                    | "area3DChart"
                    | "radarChart"
                    | "surfaceChart"
                    | "surface3DChart"
                    | "bubbleChart"
                    | "stockChart"
                    | "ofPieChart"
                        if in_plot_area =>
                    {
                        has_unsupported_kind = true;
                    }
                    "ser" if in_plot_area => {
                        in_ser = true;
                        ser_section = None;
                        cur_name_ref = None;
                        cur_cat_ref = None;
                        cur_val_ref = None;
                    }
                    "tx" if in_ser => ser_section = Some("tx"),
                    "cat" | "xVal" if in_ser => ser_section = Some("cat"),
                    "val" | "yVal" if in_ser => ser_section = Some("val"),
                    "f" if in_ser && ser_section.is_some() => reading_tag = Some("f"),
                    "p" if in_title => new_paragraph = true,
                    "t" if in_title => reading_tag = Some("t"),
                    "v" if in_title => reading_tag = Some("v"),
                    _ => {}
                }
            }
            Ok(Event::Text(ref e)) if reading_tag.is_some() => {
                let raw: &str = e.as_ref();
                text.push_str(raw);
            }
            // `&amp;` și rudele lui vin separat de restul textului.
            Ok(Event::GeneralRef(ref e)) if reading_tag.is_some() => {
                let name: &str = e.as_ref();
                text.push('&');
                text.push_str(name);
                text.push(';');
            }
            Ok(Event::End(ref e)) => {
                let lname = e.name().local_name();
                match lname.as_ref() {
                    "f" | "t" | "v" => {
                        if let Some(tag) = reading_tag.take() {
                            let value = quick_xml::escape::unescape(&text)
                                .map_or_else(|_| text.clone(), |v| v.into_owned());
                            if tag == "f" {
                                if let Some(rref) = parse_chart_formula_ref(value.trim(), default_sheet) {
                                    match ser_section {
                                        Some("tx") => cur_name_ref = Some(rref),
                                        Some("cat") => cur_cat_ref = Some(rref),
                                        Some("val") => cur_val_ref = Some(rref),
                                        _ => {}
                                    }
                                }
                            } else if in_title && !value.is_empty() {
                                match title_parts.last_mut() {
                                    Some(last) if !new_paragraph => last.push_str(&value),
                                    _ => title_parts.push(value),
                                }
                                new_paragraph = false;
                            }
                        }
                        text.clear();
                    }
                    "tx" | "cat" | "xVal" | "val" | "yVal" if in_ser => ser_section = None,
                    "ser" if in_ser => {
                        if let Some(vref) = cur_val_ref.take() {
                            if categories_ref.is_none() {
                                categories_ref = cur_cat_ref.take();
                            }
                            series.push(SheetChartSeries {
                                name_ref: cur_name_ref.take(),
                                values_ref: vref,
                            });
                        }
                        in_ser = false;
                        ser_section = None;
                    }
                    "title" => in_title = false,
                    "plotArea" => in_plot_area = false,
                    _ => {}
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }

    if has_unsupported_kind || chart_kinds.len() != 1 || series.is_empty() {
        return None;
    }

    let kind = chart_kinds[0].to_string();
    let title = title_parts.iter().map(|p| p.trim()).collect::<Vec<_>>().join(" ").trim().to_string();
    let (options, has_title_text) = xlsx_charts::read_options(xml, &kind, series.len())?;

    Some(SheetChart {
        id: format!("chart-xlsx-{chart_idx}"),
        kind,
        // Un titlu legat de o celulă, fără text memorat, rămâne „Grafic”.
        title: if title.is_empty() && has_title_text { "Grafic".to_string() } else { title },
        anchor: SheetChartAnchor {
            row: anchor.row,
            col: anchor.col,
        },
        width_px: anchor.width_px,
        height_px: anchor.height_px,
        fixed_size: anchor.fixed_size,
        categories_ref,
        series,
        options,
    })
}

pub(crate) fn parse_sqref_ranges(sqref: &str) -> Vec<SheetMergeRange> {
    let mut ranges = Vec::new();
    for token in sqref.split_whitespace() {
        let token = token.trim();
        if token.is_empty() {
            continue;
        }
        if let Some((a, b)) = token.split_once(':') {
            if let (Some((r1, c1)), Some((r2, c2))) = (parse_a1_ref(a), parse_a1_ref(b)) {
                ranges.push(SheetMergeRange {
                    start_row: r1.min(r2),
                    start_col: c1.min(c2),
                    end_row: r1.max(r2),
                    end_col: c1.max(c2),
                });
            }
        } else if let Some((r, c)) = parse_a1_ref(token) {
            ranges.push(SheetMergeRange {
                start_row: r,
                start_col: c,
                end_row: r,
                end_col: c,
            });
        }
    }
    ranges
}

pub(crate) fn parse_dv_formula1(raw: &str) -> Option<SheetDataValidationSource> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    if trimmed.starts_with('"') && trimmed.ends_with('"') && trimmed.len() >= 2 {
        let inner = &trimmed[1..trimmed.len() - 1];
        let unescaped = inner.replace("\"\"", "\"");
        let items: Vec<String> = unescaped
            .split(',')
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .collect();
        if items.is_empty() {
            return None;
        }
        return Some(SheetDataValidationSource::List { items });
    }
    let range_ref = trimmed.strip_prefix('=').unwrap_or(trimmed).trim().to_string();
    if range_ref.is_empty() {
        return None;
    }
    Some(SheetDataValidationSource::Range { range_ref })
}

struct PendingDv {
    sqref: String,
    strict: Option<bool>,
    allow_blank: Option<bool>,
    formula1: String,
}

/// Textul elementului care tocmai s-a închis la `end`, așa cum e în fișier. Listele spre altă foaie îl țin
/// într-un copil (`<x14:formula1><xm:f>…</xm:f></x14:formula1>`).
fn element_text(xml: &str, start: usize, end: usize) -> String {
    let inner = xml.get(start..end).and_then(|s| s.rfind("</").map(|at| &s[..at])).unwrap_or("");
    let text = match (inner.find('<'), inner.find('>'), inner.rfind("</")) {
        (Some(_), Some(open), Some(close)) if open < close => &inner[open + 1..close],
        _ => inner,
    };
    crate::xlsx_patch_xml::unescape(text)
}

fn parse_sheet_xml_meta(sheet_xml: &str, xf_styles: &[SheetCellStyle]) -> SheetXmlMeta {
    let mut meta = SheetXmlMeta::default();
    let mut hidden = xlsx_hidden::Reader::default();
    let mut next_row = 0u32;
    let mut filter: Option<(u32, u32)> = None;
    let mut in_custom_view = false;
    let mut cur_dv: Option<PendingDv> = None;
    let mut dv_text_at = 0usize;
    let sheet_xml = sheet_xml.trim_start_matches('\u{feff}');
    let mut reader = XmlReader::from_str(sheet_xml);
    reader.config_mut().trim_text(true);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            // Un `<filterColumn>` cu conținut are criterii; fără ele, filtrul nu ascunde nimic.
            Ok(Event::Start(ref e)) if e.name().local_name().as_ref() == "filterColumn" => {
                if let Some((first, last)) = filter.take().filter(|_| !in_custom_view) {
                    hidden.filter(first, last);
                }
            }
            // Vizualizările salvate au filtre și coloane proprii, care nu sunt ale foii.
            Ok(Event::Start(ref e)) if e.name().local_name().as_ref() == "customSheetViews" => in_custom_view = true,
            Ok(Event::End(ref e)) if e.name().local_name().as_ref() == "customSheetViews" => in_custom_view = false,
            // `<dataValidation>` sau, pentru listele de pe altă foaie făcute în Excel, `<x14:dataValidation>`.
            Ok(Event::Start(ref e)) if e.name().local_name().as_ref() == "dataValidation" => {
                let mut is_list = false;
                let mut hide_dropdown = false;
                let mut sqref = String::new();
                // Fără `showErrorMessage`, Excel nu blochează nimic.
                let mut shows_error = false;
                let mut blocks = true;
                let mut allow_blank = None;
                for attr in e.attributes().flatten() {
                    match attr.key.local_name().as_ref() {
                        "type" => is_list = attr_str(&attr) == Some("list"),
                        "showDropDown" => {
                            hide_dropdown = matches!(attr_str(&attr), Some("1") | Some("true"));
                        }
                        "sqref" => {
                            if let Some(v) = attr_str(&attr) {
                                sqref = v.to_string();
                            }
                        }
                        "allowBlank" => {
                            if matches!(attr_str(&attr), Some("0") | Some("false")) {
                                allow_blank = Some(false);
                            }
                        }
                        "showErrorMessage" => {
                            shows_error = matches!(attr_str(&attr), Some("1") | Some("true"));
                        }
                        "errorStyle" => {
                            blocks = !matches!(attr_str(&attr), Some("information") | Some("warning"));
                        }
                        _ => {}
                    }
                }
                if is_list && !hide_dropdown {
                    cur_dv = Some(PendingDv {
                        sqref,
                        strict: if shows_error && blocks { None } else { Some(false) },
                        allow_blank,
                        formula1: String::new(),
                    });
                }
            }
            Ok(Event::Start(ref e))
                if cur_dv.is_some() && matches!(e.name().local_name().as_ref(), "formula1" | "sqref") =>
            {
                dv_text_at = reader.buffer_position() as usize;
            }
            Ok(Event::End(ref e))
                if cur_dv.is_some() && matches!(e.name().local_name().as_ref(), "formula1" | "sqref") =>
            {
                let text = element_text(sheet_xml, dv_text_at, reader.buffer_position() as usize);
                if let Some(dv) = cur_dv.as_mut() {
                    if e.name().local_name().as_ref() == "sqref" {
                        dv.sqref = text;
                    } else {
                        dv.formula1 = text;
                    }
                }
            }
            Ok(Event::End(ref e)) if e.name().local_name().as_ref() == "dataValidation" => {
                if let Some(dv) = cur_dv.take() {
                    let ranges = parse_sqref_ranges(&dv.sqref);
                    if let Some(source) = parse_dv_formula1(&dv.formula1).filter(|_| !ranges.is_empty()) {
                        meta.validations.push(SheetDataValidation {
                            ranges,
                            source,
                            strict: dv.strict,
                            allow_blank: dv.allow_blank,
                            resolved: None,
                        });
                    }
                }
            }
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => match e.name().local_name().as_ref() {
                "c" => {
                    let mut cell_ref = None;
                    let mut style_idx = None;
                    for attr in e.attributes().flatten() {
                        match attr.key.local_name().as_ref() {
                            "r" => {
                                cell_ref = attr_str(&attr).map(str::to_string);
                            }
                            "s" => {
                                style_idx = attr_str(&attr).and_then(|v| v.parse::<usize>().ok());
                            }
                            _ => {}
                        }
                    }
                    // O celulă fără `s` folosește primul stil, care poate avea alt font (Arial 10).
                    if let Some(r_str) = cell_ref {
                        let st = xf_styles.get(style_idx.unwrap_or(0));
                        if let (Some((row, col)), Some(st)) = (parse_a1_ref(&r_str), st) {
                            if *st != SheetCellStyle::default() {
                                meta.cell_styles.insert((row, col), st.clone());
                            }
                        }
                    }
                }
                "row" => {
                    let mut row_1based: Option<u32> = None;
                    let mut height_pt: Option<f64> = None;
                    let mut custom_height = false;
                    let mut is_hidden = false;
                    for attr in e.attributes().flatten() {
                        match attr.key.local_name().as_ref() {
                            "r" => row_1based = attr_str(&attr).and_then(|v| v.parse().ok()),
                            "ht" => height_pt = attr_str(&attr).and_then(|v| v.parse().ok()),
                            "customHeight" => {
                                custom_height = matches!(attr_str(&attr), Some("1") | Some("true"))
                            }
                            "hidden" => is_hidden = xlsx_hidden::is_on(attr_str(&attr)),
                            _ => {}
                        }
                    }
                    let row0 = row_1based.map_or(next_row, |r| r.saturating_sub(1));
                    next_row = row0.saturating_add(1);
                    hidden.row(row0, xlsx_hidden::row_is_hidden(is_hidden, height_pt, custom_height));
                    if let (Some(row), Some(pt), true) = (row_1based, height_pt, custom_height) {
                        if row >= 1 && pt > 0.0 && pt.is_finite() {
                            let px = ((pt * 4.0 / 3.0).round() as u32).clamp(1, MAX_ROW_HEIGHT_PX);
                            meta.row_heights.insert(row - 1, px);
                        }
                    }
                }
                "col" => {
                    let mut min_c: Option<u32> = None;
                    let mut max_c: Option<u32> = None;
                    let mut width_val: Option<f64> = None;
                    let mut custom_width = false;
                    let mut is_hidden = false;
                    for attr in e.attributes().flatten() {
                        match attr.key.local_name().as_ref() {
                            "min" => min_c = attr_str(&attr).and_then(|v| v.parse::<u32>().ok()),
                            "max" => max_c = attr_str(&attr).and_then(|v| v.parse::<u32>().ok()),
                            "width" => width_val = attr_str(&attr).and_then(|v| v.parse::<f64>().ok()),
                            "customWidth" => {
                                custom_width = matches!(attr_str(&attr), Some("1") | Some("true"))
                            }
                            "hidden" => is_hidden = xlsx_hidden::is_on(attr_str(&attr)),
                            _ => {}
                        }
                    }
                    if let (Some(c1), Some(c2)) = (min_c, max_c) {
                        if c1 >= 1 && c2 >= c1 && xlsx_hidden::col_is_hidden(is_hidden, width_val) {
                            hidden.cols(c1 - 1, c2 - 1);
                        }
                    }
                    if let (Some(c1), Some(c2), Some(w)) = (min_c, max_c, width_val) {
                        if c1 >= 1 && c2 >= c1 && (c2 - c1) <= 256 && (custom_width || (w - 8.43).abs() > 0.05) {
                            let px = excel_col_width_to_px(w);
                            if px > 0 {
                                for c_1based in c1..=c2 {
                                    if let Ok(col0) = u16::try_from(c_1based - 1) {
                                        meta.col_widths.insert(col0, px);
                                    }
                                }
                            }
                        }
                    }
                }
                "sheetFormatPr" => {
                    let zero = e.attributes().flatten().find(|a| a.key.local_name().as_ref() == "zeroHeight");
                    if zero.is_some_and(|a| xlsx_hidden::is_on(attr_str(&a))) {
                        hidden.zero_height();
                    }
                }
                "autoFilter" => {
                    let area = e.attributes().flatten().find(|a| a.key.local_name().as_ref() == "ref");
                    filter = area
                        .and_then(|a| attr_str(&a).and_then(|v| crate::xlsx_patch::parse_rect(v).ok()))
                        .map(|r| (r.0, r.2));
                }
                "mergeCell" => {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == "ref" {
                            if let Some(v) = attr_str(&attr) {
                                if let Some(m) = parse_merge_ref(v) {
                                    meta.merges.push(m);
                                }
                            }
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    meta.hidden = hidden.finish();
    meta
}

/// Fișierul fiecărei foi, în ordinea filelor. `sheet1.xml` nu e neapărat prima foaie.
pub(crate) fn sheet_part_paths(archive: &mut ZipArchive<fs::File>) -> Vec<Option<String>> {
    let mut read = |name: &str| {
        let mut xml = String::new();
        if let Ok(mut f) = archive.by_name(name) {
            let _ = f.read_to_string(&mut xml);
        }
        xml
    };
    let workbook = read("xl/workbook.xml");
    let targets: HashMap<String, String> = parse_rels_xml(&read("xl/_rels/workbook.xml.rels"))
        .into_iter()
        .map(|(id, _, target)| (id, resolve_zip_rel_path("xl", &target)))
        .collect();
    let mut paths = Vec::new();
    let mut reader = XmlReader::from_str(&workbook);
    let mut in_sheets = false;
    loop {
        match reader.read_event() {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().local_name().as_ref() {
                "sheets" => in_sheets = true,
                "sheet" if in_sheets => {
                    // `r:id`; `sheetId` are alt nume local.
                    let id = e.attributes().flatten().find(|a| a.key.local_name().as_ref() == "id");
                    paths.push(id.and_then(|a| attr_str(&a).and_then(|v| targets.get(v).cloned())));
                }
                _ => {}
            },
            Ok(Event::End(e)) if e.name().local_name().as_ref() == "sheets" => break,
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    paths
}

/// Fișier făcut de Excel 2007 (sau care se dă drept unul): acolo, un grafic fără `plotVisOnly` desenează și
/// ce e ascuns; în cele mai noi, doar ce se vede. Verificat în Excel 2016+.
fn written_by_excel_2007(archive: &mut ZipArchive<fs::File>) -> bool {
    let mut text = |part: &str| {
        let mut xml = String::new();
        if let Ok(mut f) = archive.by_name(part) {
            let _ = f.read_to_string(&mut xml);
        }
        xml
    };
    let after = |xml: &str, mark: &str, end: char| {
        xml.split_once(mark).and_then(|(_, rest)| rest.split(end).next()?.split('.').next()?.parse::<u32>().ok())
    };
    after(&text("docProps/app.xml"), "<AppVersion>", '<') == Some(12)
        || after(&text("xl/workbook.xml"), " lastEdited=\"", '"').is_some_and(|v| v <= 4)
}

/// Numele definite: (nume cu litere mici, foaia la care se limitează, formula).
fn defined_names(workbook_xml: &str) -> Vec<(String, Option<usize>, String)> {
    let Ok(doc) = crate::xlsx_patch_xml::Doc::parse(workbook_xml.as_bytes()) else {
        return Vec::new();
    };
    let local = |name: &str| name.rsplit(':').next().unwrap_or(name).to_string();
    let Some(list) = doc.root.children.iter().find(|c| local(&c.name) == "definedNames") else {
        return Vec::new();
    };
    list.children
        .iter()
        .filter_map(|n| {
            let sheet = doc.attr(n, "localSheetId").and_then(|v| v.parse().ok());
            Some((doc.attr(n, "name")?.to_lowercase(), sheet, doc.text_of(n).trim().to_string()))
        })
        .collect()
}

/// Lista dintr-un nume definit (`=Orase`) primește și zona numelui; cel al foii are întâietate.
fn resolve_named_lists(validations: &mut [SheetDataValidation], sheet: usize, names: &[(String, Option<usize>, String)]) {
    for v in validations {
        if let SheetDataValidationSource::Range { range_ref } = &v.source {
            let wanted = range_ref.to_lowercase();
            let find = |scope: Option<usize>| names.iter().find(|n| n.0 == wanted && n.1 == scope);
            v.resolved = find(Some(sheet)).or_else(|| find(None)).map(|n| n.2.clone());
        }
    }
}

fn read_xlsx_meta(input_path: &str, sheet_names: &[String]) -> Vec<SheetXmlMeta> {
    let Ok(file) = fs::File::open(input_path) else {
        return Vec::new();
    };
    let Ok(mut archive) = ZipArchive::new(file) else {
        return Vec::new();
    };
    let mut styles_xml = String::new();
    if let Ok(mut f) = archive.by_name("xl/styles.xml") {
        let _ = f.read_to_string(&mut styles_xml);
    }
    let mut theme_xml = String::new();
    if let Ok(mut f) = archive.by_name("xl/theme/theme1.xml") {
        let _ = f.read_to_string(&mut theme_xml);
    }
    let xf_styles = if styles_xml.is_empty() {
        Vec::new()
    } else {
        parse_styles_with_theme(&styles_xml, &theme_xml)
    };

    let mut out = Vec::with_capacity(sheet_names.len());
    let mut global_chart_idx = 0usize;
    let part_paths = sheet_part_paths(&mut archive);
    let excel_2007 = written_by_excel_2007(&mut archive);
    let mut workbook_xml = String::new();
    if let Ok(mut f) = archive.by_name("xl/workbook.xml") {
        let _ = f.read_to_string(&mut workbook_xml);
    }
    let names = defined_names(&workbook_xml);
    for (idx, sheet_name) in sheet_names.iter().enumerate() {
        let path = part_paths
            .get(idx)
            .cloned()
            .flatten()
            .unwrap_or_else(|| format!("xl/worksheets/sheet{}.xml", idx + 1));
        let (sheet_dir, sheet_file) = path.rsplit_once('/').unwrap_or(("xl/worksheets", &path));
        let mut sheet_xml = String::new();
        if let Ok(mut f) = archive.by_name(&path) {
            let _ = f.read_to_string(&mut sheet_xml);
        }
        let mut meta = if sheet_xml.is_empty() {
            SheetXmlMeta::default()
        } else {
            parse_sheet_xml_meta(&sheet_xml, &xf_styles)
        };

        // Read drawings & charts associated with this worksheet
        let rels_path = format!("{sheet_dir}/_rels/{sheet_file}.rels");
        let mut rels_xml = String::new();
        if let Ok(mut f) = archive.by_name(&rels_path) {
            let _ = f.read_to_string(&mut rels_xml);
        }
        if !rels_xml.is_empty() {
            for (_, rtype, target) in parse_rels_xml(&rels_xml) {
                if rtype.ends_with("/table") {
                    let mut table_xml = String::new();
                    if let Ok(mut f) = archive.by_name(&resolve_zip_rel_path(sheet_dir, &target)) {
                        let _ = f.read_to_string(&mut table_xml);
                    }
                    if let Some((first, last)) = xlsx_hidden::table_filter(&table_xml).filter(|r| r.1 > r.0) {
                        let mut all = meta.hidden.filter_rows.take().unwrap_or_default();
                        all.push((first + 1, last));
                        meta.hidden.filter_rows = Some(xlsx_hidden::normalize(&all, xlsx_hidden::LAST_ROW));
                    }
                }
                if !rtype.ends_with("/drawing") {
                    continue;
                }
                let drawing_path = resolve_zip_rel_path(sheet_dir, &target);
                let mut drawing_xml = String::new();
                if let Ok(mut f) = archive.by_name(&drawing_path) {
                    let _ = f.read_to_string(&mut drawing_xml);
                }
                if drawing_xml.is_empty() {
                    continue;
                }
                let anchors = parse_drawing_xml(&drawing_xml, &meta.col_widths, &meta.row_heights, &meta.hidden);
                if anchors.is_empty() {
                    continue;
                }
                let drawing_dir = drawing_path
                    .rsplit_once('/')
                    .map(|(d, _)| d)
                    .unwrap_or("xl/drawings");
                let drawing_file = drawing_path
                    .rsplit_once('/')
                    .map(|(_, f)| f)
                    .unwrap_or(&drawing_path);
                let d_rels_path = format!("{drawing_dir}/_rels/{drawing_file}.rels");
                let mut d_rels_xml = String::new();
                if let Ok(mut f) = archive.by_name(&d_rels_path) {
                    let _ = f.read_to_string(&mut d_rels_xml);
                }
                let mut chart_targets: HashMap<String, String> = HashMap::new();
                for (rid, ctype, ctarget) in parse_rels_xml(&d_rels_xml) {
                    if ctype.ends_with("/chart") {
                        chart_targets.insert(rid, resolve_zip_rel_path(drawing_dir, &ctarget));
                    }
                }
                for anchor in &anchors {
                    let Some(chart_path) = chart_targets.get(&anchor.r_id) else {
                        continue;
                    };
                    let mut chart_xml = String::new();
                    if let Ok(mut f) = archive.by_name(chart_path) {
                        let _ = f.read_to_string(&mut chart_xml);
                    }
                    if chart_xml.is_empty() {
                        meta.unsupported_charts += 1;
                        continue;
                    }
                    global_chart_idx += 1;
                    if let Some(mut parsed) = parse_chart_xml(&chart_xml, sheet_name, anchor, global_chart_idx) {
                        if excel_2007 && !chart_xml.contains("plotVisOnly") {
                            parsed.options.plot_hidden = Some(true);
                        }
                        meta.chart_places.push(ChartPlace {
                            id: parsed.id.clone(),
                            sheet: idx,
                            drawing: drawing_path.clone(),
                            rid: anchor.r_id.clone(),
                            chart: chart_path.clone(),
                        });
                        meta.charts.push(parsed);
                    } else {
                        meta.unsupported_charts += 1;
                    }
                }
            }
        }

        resolve_named_lists(&mut meta.validations, idx, &names);
        out.push(meta);
    }
    out
}

/// Unde stă în pachet fiecare grafic citit (`id`-ul din model).
pub(crate) struct ChartPlace {
    pub(crate) id: String,
    pub(crate) sheet: usize,
    pub(crate) drawing: String,
    pub(crate) rid: String,
    pub(crate) chart: String,
}

pub(crate) fn chart_places(input_path: &str) -> Result<Vec<ChartPlace>, String> {
    let wb = open_workbook_auto(input_path).map_err(|e| format!("Nu am putut deschide fișierul Excel: {e}"))?;
    Ok(read_xlsx_meta(input_path, &wb.sheet_names()).into_iter().flat_map(|m| m.chart_places).collect())
}

pub fn xlsx_read(input_path: &str) -> Result<SheetWorkbook, String> {
    xlsx_read_limited(input_path, MAX_BLANK_ROW, MAX_GRID_COLS, MAX_BLANK_CELLS)
}

/// Ca `xlsx_read`, cu alte limite pentru celulele goale stilizate (autoverificarea le vrea pe toate).
pub(crate) fn xlsx_read_limited(
    input_path: &str,
    max_blank_row: u32,
    max_blank_col: u16,
    max_blank_cells: usize,
) -> Result<SheetWorkbook, String> {
    let mut wb = open_workbook_auto(input_path)
        .map_err(|e| format!("Nu am putut deschide fișierul Excel: {e}"))?;

    let title = Path::new(input_path)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("Tabel")
        .to_string();

    let sheet_names = wb.sheet_names();
    // Foile-diagramă și de macrocomenzi n-au celule de citit.
    let worksheets: Vec<String> = wb
        .sheets_metadata()
        .iter()
        .filter(|s| s.typ == SheetType::WorkSheet)
        .map(|s| s.name.clone())
        .collect();
    // Valorile, formulele și stilurile sunt treceri separate prin aceleași foi: se fac deodată.
    let (mut metas, mut all_formulas, mut ranges) = std::thread::scope(|scope| {
        let metas = scope.spawn(|| read_xlsx_meta(input_path, &sheet_names));
        let formulas = scope.spawn(|| {
            let mut wb = open_workbook_auto(input_path).ok()?;
            Some(sheet_names.iter().map(|name| wb.worksheet_formula(name).ok()).collect::<Vec<_>>())
        });
        let ranges: Vec<_> = sheet_names.iter().map(|name| wb.worksheet_range(name).ok()).collect();
        let join = |e| std::panic::resume_unwind(e);
        (metas.join().unwrap_or_else(join), formulas.join().unwrap_or_else(|e| std::panic::resume_unwind(e)), ranges)
    });
    let mut sheets = Vec::with_capacity(sheet_names.len());
    let mut total_unsupported_charts = 0usize;

    for (idx, name) in sheet_names.iter().enumerate() {
        let mut cells: HashMap<String, SheetCellData> = HashMap::new();
        let meta = if idx < metas.len() {
            std::mem::take(&mut metas[idx])
        } else {
            SheetXmlMeta::default()
        };

        let range = ranges[idx].take();
        let formulas = all_formulas.as_mut().and_then(|all| all[idx].take());
        // Nimic pe jumătate: o foaie citită doar în parte ar trece drept întreagă.
        let unreadable = worksheets.contains(name) && (range.is_none() || formulas.is_none());
        let meta = if unreadable { SheetXmlMeta::default() } else { meta };

        if let Some(range) = range.filter(|_| !unreadable) {
            let (start_r, start_c) = range.start().unwrap_or((0, 0));
            for (rel_r, rel_c, val) in range.used_cells() {
                if let Some(mut cell) = data_to_cell(val) {
                    let r = start_r as usize + rel_r;
                    let c = start_c as usize + rel_c;
                    if let Some(xml_st) = meta.cell_styles.get(&(r as u32, c as u16)) {
                        let mut merged_st = xml_st.clone();
                        if cell.style.as_ref().and_then(|s| s.num_fmt.as_deref()) == Some("date") {
                            merged_st.num_fmt = Some("date".to_string());
                        }
                        cell.style = Some(merged_st);
                    }
                    cells.insert(format!("{r},{c}"), cell);
                }
            }
        }

        if let Some(formulas) = formulas.filter(|_| !unreadable) {
            let (start_r, start_c) = formulas.start().unwrap_or((0, 0));
            for (rel_r, rel_c, f) in formulas.used_cells() {
                if f.is_empty() {
                    continue;
                }
                let raw_formula = if f.starts_with('=') {
                    f.clone()
                } else {
                    format!("={f}")
                };
                let r = start_r as usize + rel_r;
                let c = start_c as usize + rel_c;
                let key = format!("{r},{c}");
                let existing_cell = cells.get(&key);
                let cached_val = existing_cell.and_then(|existing| existing.value.clone());
                let cached_style = existing_cell
                    .and_then(|existing| existing.style.clone())
                    .or_else(|| meta.cell_styles.get(&(r as u32, c as u16)).cloned());
                cells.insert(
                    key,
                    SheetCellData {
                        raw: raw_formula,
                        value: cached_val,
                        style: cached_style,
                        is_text: false,
                        save_raw: None,
                        value_changed: false,
                    },
                );
            }
        }

        // Celulele goale care au doar stil (fundal, chenar) se păstrează și ele.
        let mut blanks: Vec<(&(u32, u16), &SheetCellStyle)> = meta
            .cell_styles
            .iter()
            .filter(|((r, c), _)| *r < max_blank_row && *c < max_blank_col)
            .collect();
        blanks.sort_by_key(|(key, _)| **key);
        let mut added = 0usize;
        for (&(r, c), st) in blanks {
            if added >= max_blank_cells {
                break;
            }
            cells.entry(format!("{r},{c}")).or_insert_with(|| {
                added += 1;
                SheetCellData {
                    raw: String::new(),
                    value: None,
                    style: Some(st.clone()),
                    is_text: false,
                    save_raw: None,
                    value_changed: false,
                }
            });
        }

        typed_formulas(&mut cells);

        total_unsupported_charts += meta.unsupported_charts;
        sheets.push(SheetTabData {
            id: format!("sheet-{}", idx + 1),
            name: name.clone(),
            cells,
            col_widths: if meta.col_widths.is_empty() { None } else { Some(meta.col_widths) },
            row_heights: if meta.row_heights.is_empty() { None } else { Some(meta.row_heights) },
            merges: if meta.merges.is_empty() { None } else { Some(meta.merges) },
            validations: if meta.validations.is_empty() { None } else { Some(meta.validations) },
            charts: if meta.charts.is_empty() { None } else { Some(meta.charts) },
            structure_edited: false,
            unreadable,
            hidden: meta.hidden,
        });
    }

    if sheets.is_empty() {
        sheets.push(SheetTabData {
            id: "sheet-1".to_string(),
            name: "Foaia 1".to_string(),
            cells: HashMap::new(),
            col_widths: None,
            row_heights: None,
            merges: None,
            validations: None,
            charts: None,
            structure_edited: false, unreadable: false,
            hidden: Default::default(),
        });
    }

    Ok(SheetWorkbook {
        title,
        sheets,
        unsupported_chart_count: if total_unsupported_charts > 0 {
            Some(total_unsupported_charts)
        } else {
            None
        },
    })
}

fn sanitize_sheet_name(name: &str, fallback_index: usize) -> String {
    let cleaned: String = name
        .chars()
        .filter(|c| !matches!(c, '\\' | '/' | '?' | '*' | '[' | ']' | ':'))
        .take(31)
        .collect();
    let trimmed = cleaned.trim();
    if trimmed.is_empty() {
        format!("Foaia {fallback_index}")
    } else {
        trimmed.to_string()
    }
}

fn parse_hex_color(hex: &str) -> Option<Color> {
    let s = hex.trim().trim_start_matches('#');
    if s.len() != 6 {
        return None;
    }
    u32::from_str_radix(s, 16).ok().map(Color::RGB)
}

fn border_parts(edge: &SheetBorderEdge) -> (FormatBorder, Option<Color>) {
    let kind = match edge.style.as_str() {
        "medium" => FormatBorder::Medium,
        "thick" => FormatBorder::Thick,
        "dashed" => FormatBorder::Dashed,
        "dotted" => FormatBorder::Dotted,
        "double" => FormatBorder::Double,
        "hair" => FormatBorder::Hair,
        "mediumDashed" => FormatBorder::MediumDashed,
        "dashDot" => FormatBorder::DashDot,
        "mediumDashDot" => FormatBorder::MediumDashDot,
        "dashDotDot" => FormatBorder::DashDotDot,
        "mediumDashDotDot" => FormatBorder::MediumDashDotDot,
        "slantDashDot" => FormatBorder::SlantDashDot,
        _ => FormatBorder::Thin,
    };
    (kind, edge.color.as_deref().and_then(parse_hex_color))
}

/// Codul scris pentru un format ales doar din butoane, fără cod exact.
pub(crate) fn category_num_fmt_code(category: &str) -> Option<&'static str> {
    match category {
        "date" => Some("dd.mm.yyyy"),
        "number" => Some("0.00"),
        "percent" => Some("0.00%"),
        "currency" => Some("#,##0.00 \"lei\""),
        _ => None,
    }
}

fn build_cell_format(style: &SheetCellStyle) -> Option<Format> {
    let mut visible = style.clone();
    for flag in [
        &mut visible.bold,
        &mut visible.wrap,
        &mut visible.italic,
        &mut visible.underline,
        &mut visible.strike,
    ] {
        *flag = flag.filter(|&on| on);
    }
    if visible.num_fmt.as_deref() == Some("general") {
        visible.num_fmt = None;
    }
    if visible == SheetCellStyle::default() {
        return None;
    }

    let mut fmt = Format::new();
    if style.bold.unwrap_or(false) {
        fmt = fmt.set_bold();
    }
    if style.italic.unwrap_or(false) {
        fmt = fmt.set_italic();
    }
    if style.underline.unwrap_or(false) {
        fmt = fmt.set_underline(FormatUnderline::Single);
    }
    if style.strike.unwrap_or(false) {
        fmt = fmt.set_font_strikethrough();
    }
    if let Some(color) = style.color.as_deref().and_then(parse_hex_color) {
        fmt = fmt.set_font_color(color);
    }
    if let Some(name) = style.font_name.as_deref() {
        fmt = fmt.set_font_name(name);
    }
    if let Some(size) = style.font_size {
        fmt = fmt.set_font_size(size);
    }
    if let Some(borders) = &style.borders {
        if let Some((kind, color)) = borders.top.as_ref().map(border_parts) {
            fmt = fmt.set_border_top(kind);
            if let Some(color) = color {
                fmt = fmt.set_border_top_color(color);
            }
        }
        if let Some((kind, color)) = borders.right.as_ref().map(border_parts) {
            fmt = fmt.set_border_right(kind);
            if let Some(color) = color {
                fmt = fmt.set_border_right_color(color);
            }
        }
        if let Some((kind, color)) = borders.bottom.as_ref().map(border_parts) {
            fmt = fmt.set_border_bottom(kind);
            if let Some(color) = color {
                fmt = fmt.set_border_bottom_color(color);
            }
        }
        if let Some((kind, color)) = borders.left.as_ref().map(border_parts) {
            fmt = fmt.set_border_left(kind);
            if let Some(color) = color {
                fmt = fmt.set_border_left_color(color);
            }
        }
    }
    if let Some(align) = style.align.as_deref() {
        fmt = match align {
            "center" => fmt.set_align(FormatAlign::Center),
            "right" => fmt.set_align(FormatAlign::Right),
            "left" => fmt.set_align(FormatAlign::Left),
            _ => fmt,
        };
    }
    if style.wrap.unwrap_or(false) {
        fmt = fmt.set_text_wrap();
    }
    if let Some(valign) = style.valign.as_deref() {
        fmt = match valign {
            "top" => fmt.set_align(FormatAlign::Top),
            "center" => fmt.set_align(FormatAlign::VerticalCenter),
            // rust_xlsxwriter nu scrie „bottom”: marcaj înlocuit în styles.xml la împachetare.
            "bottom" => fmt.set_align(FormatAlign::VerticalDistributed),
            _ => fmt,
        };
    }
    if let Some(bg) = style.bg.as_deref().and_then(parse_hex_color) {
        fmt = fmt.set_background_color(bg);
    }
    if let Some(code) = style.num_fmt_code.as_deref() {
        // 14 și 22 urmează data regională în Excel, deci rămân formate predefinite.
        fmt = match code {
            "mm-dd-yy" => fmt.set_num_format_index(14),
            "m/d/yy h:mm" => fmt.set_num_format_index(22),
            _ => fmt.set_num_format(code),
        };
    } else if let Some(num_fmt) = style.num_fmt.as_deref() {
        if let Some(code) = category_num_fmt_code(num_fmt) {
            fmt = fmt.set_num_format(code);
        }
    }
    Some(fmt)
}

fn is_leading_zero_string(raw: &str) -> bool {
    let trimmed = raw.trim();
    let unsigned = trimmed
        .strip_prefix('-')
        .or_else(|| trimmed.strip_prefix('+'))
        .unwrap_or(trimmed);
    unsigned.starts_with('0') && unsigned.as_bytes().get(1).is_some_and(|b| b.is_ascii_digit())
}

pub(crate) fn has_unescaped_semicolon(raw: &str) -> bool {
    let mut in_double = false;
    let mut in_single = false;
    let mut braces = 0i32;
    let mut chars = raw.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '"' && !in_single {
            if in_double && chars.peek() == Some(&'"') {
                chars.next();
            } else {
                in_double = !in_double;
            }
        } else if ch == '\'' && !in_double {
            if in_single && chars.peek() == Some(&'\'') {
                chars.next();
            } else {
                in_single = !in_single;
            }
        } else if ch == '{' && !in_double && !in_single {
            braces += 1;
        } else if ch == '}' && !in_double && !in_single {
            braces -= 1;
        } else if ch == ';' && braces <= 0 && !in_double && !in_single {
            // Într-o matrice `;` desparte rândurile și rămâne.
            return true;
        }
    }
    false
}

/// Formulele citite revin la cum le-a tastat omul (`A1#`, nu `_xlfn.ANCHORARRAY(A1)`), dar numai dacă
/// scrise din nou dau exact textul din fișier.
fn typed_formulas(cells: &mut HashMap<String, SheetCellData>) {
    let mut found: Vec<(&mut SheetCellData, String)> = Vec::new();
    for cell in cells.values_mut().filter(|c| !c.is_text && c.raw.starts_with('=')) {
        // Spațiul pus de `new_formula` după o matrice.
        if cell.raw.ends_with("} ") {
            cell.raw.pop();
        }
        if formula_excel::needs_typed_form(&cell.raw) {
            let typed = formula_excel::typed_form(&cell.raw);
            found.push((cell, typed));
        }
    }
    if found.is_empty() {
        return;
    }
    let typed: Vec<&str> = found.iter().map(|(_, t)| t.as_str()).collect();
    let Ok(written) = formula_check::as_read(&typed) else { return };
    for ((cell, typed), written) in found.into_iter().zip(written) {
        if cell.raw.strip_prefix('=') == Some(written.as_str()) {
            cell.raw = typed;
        }
    }
}

/// O formulă care citește din alt fișier: `[1]Foaie!A1`, `'[Buget.xlsx]Foaie 1'!A1`.
/// `Tabel1[2020]` nu se încadrează: acolo paranteza nu ajunge la un `!`.
pub(crate) fn uses_other_workbook(formula: &str) -> bool {
    let chars: Vec<char> = formula.chars().collect();
    let mut in_text = false;
    let mut i = 0;
    while i < chars.len() {
        match chars[i] {
            '"' => in_text = !in_text,
            // Nume de foaie între apostrofuri; `''` este un apostrof din nume.
            '\'' if !in_text => {
                let mut has_file = false;
                i += 1;
                while i < chars.len() {
                    if chars[i] == '\'' {
                        if chars.get(i + 1) != Some(&'\'') {
                            break;
                        }
                        i += 1;
                    }
                    has_file |= chars[i] == '[';
                    i += 1;
                }
                if has_file && chars.get(i + 1) == Some(&'!') {
                    return true;
                }
            }
            '[' if !in_text => {
                let after = chars[i..].iter().position(|&c| c == ']').map(|p| i + p + 1);
                if let Some(start) = after {
                    let sheet_end = chars[start..]
                        .iter()
                        .position(|c| !(c.is_alphanumeric() || matches!(c, '_' | '.')))
                        .map(|p| start + p);
                    if sheet_end.is_some_and(|end| chars[end] == '!') {
                        return true;
                    }
                }
            }
            _ => {}
        }
        i += 1;
    }
    false
}

/// O formulă cu un tabel Excel (`Tabel1[Preț]`, `[@Preț]`) sau un nume definit (`Cota*2`).
/// Fișierul scris nu are nici tabelele, nici numele, deci Excel ar arăta `#REF!` sau `#NAME?`.
fn uses_table_or_name(formula: &str) -> bool {
    let chars: Vec<char> = formula.chars().collect();
    let is_word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\' | '?');
    let mut names = false;
    let mut i = 0;
    while i < chars.len() {
        match chars[i] {
            quote @ ('"' | '\'') => {
                i += 1;
                while i < chars.len() && chars[i] != quote {
                    i += 1;
                }
                i += 1;
            }
            '[' => return true,
            // Valori de eroare: `#REF!`, `#N/A`, `#DIV/0!`.
            '#' => {
                i += 1;
                while i < chars.len() && (is_word(chars[i]) || matches!(chars[i], '/' | '!')) {
                    i += 1;
                }
            }
            c if is_word(c) => {
                let start = i;
                while i < chars.len() && is_word(chars[i]) {
                    i += 1;
                }
                let word: String = chars[start..i].iter().filter(|&&c| c != '$').collect();
                let next = chars[i..].iter().find(|c| !c.is_whitespace());
                match next {
                    // Variabilele din LET și LAMBDA arată ca nume definite.
                    Some('(') => {
                        let name = word.to_uppercase();
                        if name.ends_with("LET") || name.ends_with("LAMBDA") {
                            return formula.contains('[');
                        }
                    }
                    Some('!') if chars.get(i) == Some(&'!') => {}
                    _ => names |= !is_cell_or_constant(&word),
                }
            }
            _ => i += 1,
        }
    }
    names
}

/// `A1`, `AB` (din `A:AB`), `12`, `1.5E3`, `TRUE`.
fn is_cell_or_constant(word: &str) -> bool {
    if word.starts_with(|c: char| c.is_ascii_digit() || c == '.') {
        return true;
    }
    if word.eq_ignore_ascii_case("TRUE") || word.eq_ignore_ascii_case("FALSE") {
        return true;
    }
    let letters = word.chars().take_while(|c| c.is_ascii_alphabetic()).count();
    let digits = &word[letters..];
    (1..=3).contains(&letters) && digits.len() <= 7 && digits.chars().all(|c| c.is_ascii_digit())
}

/// Fișierul scris nu are legăturile spre alte fișiere, iar Excel refuză să deschidă un registru
/// cu formule care le folosesc. Rămâne ultima valoare, ca la „Întrerupe legăturile” din Excel.
fn without_other_workbook(cell: &SheetCellData) -> SheetCellData {
    let (raw, is_text) = match &cell.value {
        Some(Value::Number(n)) => (n.to_string(), false),
        Some(Value::Bool(b)) => (if *b { "TRUE" } else { "FALSE" }.to_string(), false),
        Some(Value::String(s)) => (s.clone(), true),
        _ => (cell.raw.clone(), true),
    };
    SheetCellData { raw, value: None, style: cell.style.clone(), is_text, save_raw: None, value_changed: false }
}

/// Are o valoare calculată care nu e eroare (o formulă greșită scrisă de om rămâne formulă).
pub(crate) fn has_good_value(cell: &SheetCellData) -> bool {
    match &cell.value {
        Some(Value::String(s)) => !s.starts_with('#'),
        Some(Value::Number(_) | Value::Bool(_)) => true,
        _ => false,
    }
}

/// Ce tip de celulă Excel iese dintr-o celulă din model.
pub(crate) enum CellKind {
    Text,
    Formula,
    Bool(bool),
    Number(f64),
}

/// Textul care arată ca număr rămâne text când vine marcat așa sau are zero în față;
/// datele, erorile și procentele scrise ca text rămân text.
pub(crate) fn cell_kind(cell: &SheetCellData) -> CellKind {
    let raw = &cell.raw;
    if cell.is_text {
        CellKind::Text
    } else if raw.starts_with('=') {
        CellKind::Formula
    } else if raw.eq_ignore_ascii_case("TRUE") || raw.eq_ignore_ascii_case("FALSE") {
        CellKind::Bool(raw.eq_ignore_ascii_case("TRUE"))
    } else if is_leading_zero_string(raw) {
        CellKind::Text
    } else {
        match raw.trim().parse::<f64>() {
            Ok(num) if num.is_finite() => CellKind::Number(num),
            _ => CellKind::Text,
        }
    }
}

/// Valoarea calculată a unei formule, ca text pentru `<v>`.
pub(crate) fn cached_result(value: &Value) -> Option<String> {
    match value {
        Value::Number(n) => n.as_f64().filter(|f| f.is_finite()).map(|f| {
            if f.fract() == 0.0 && f.abs() < 1e15 {
                format!("{f:.0}")
            } else {
                f.to_string()
            }
        }),
        Value::Bool(b) => Some(if *b { "TRUE" } else { "FALSE" }.to_string()),
        Value::String(s) => Some(s.clone()),
        _ => None,
    }
}

/// Biblioteca taie acolada de la sfârșit, ca la formulele matrice scrise `{=…}`: `={1,2}` ar ieși stricată.
/// Un spațiu după ea o păstrează.
pub(crate) fn new_formula(raw: &str) -> Formula {
    let raw = &formula_excel::file_form(raw);
    if raw.ends_with('}') {
        Formula::new(format!("{raw} "))
    } else {
        Formula::new(raw)
    }
}

/// Writes one cell with its real type (formula with cached result, boolean, number or text).
fn write_cell(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    cell: &SheetCellData,
    fmt_opt: Option<&Format>,
) -> Result<(), String> {
    let raw = &cell.raw;
    let failed = |e| format!("Eroare la scriere ({row},{col}): {e}");
    match cell_kind(cell) {
        CellKind::Formula => {
            if uses_other_workbook(raw) || (has_good_value(cell) && uses_table_or_name(raw)) {
                return write_cell(ws, row, col, &without_other_workbook(cell), fmt_opt);
            }
            if has_unescaped_semicolon(raw) {
                return Err(format!(
                    "Formula din celula ({row},{col}) conține ';' în afara ghilimelelor (OOXML acceptă doar ',')."
                ));
            }
            let mut formula = new_formula(raw);
            if let Some(result) = cell.value.as_ref().and_then(cached_result) {
                formula = formula.set_result(result);
            }
            match fmt_opt {
                Some(fmt) => ws.write_formula_with_format(row, col, formula, fmt),
                None => ws.write_formula(row, col, formula),
            }
            .map_err(|e| format!("Eroare la scrierea formulei ({row},{col}): {e}"))?;
        }
        CellKind::Bool(b) => {
            match fmt_opt {
                Some(fmt) => ws.write_boolean_with_format(row, col, b, fmt),
                None => ws.write_boolean(row, col, b),
            }
            .map_err(failed)?;
        }
        CellKind::Number(num) => {
            match fmt_opt {
                Some(fmt) => ws.write_number_with_format(row, col, num, fmt),
                None => ws.write_number(row, col, num),
            }
            .map_err(failed)?;
        }
        CellKind::Text => {
            match fmt_opt {
                Some(fmt) => ws.write_string_with_format(row, col, raw, fmt),
                None => ws.write_string(row, col, raw),
            }
            .map_err(failed)?;
        }
    }
    Ok(())
}

pub fn xlsx_write(json_path: &str, output_path: &str) -> Result<XlsxWriteResult, String> {
    let raw_json = fs::read_to_string(json_path)
        .map_err(|e| format!("Nu am putut citi datele tabelului: {e}"))?;
    let mut data: SheetWorkbook = serde_json::from_str(&raw_json)
        .map_err(|e| format!("Date invalide pentru exportul Excel: {e}"))?;
    let broken = texts_from_broken_formulas(&mut data.sheets, |_, _, _| false);
    for cell in data.sheets.iter_mut().flat_map(|s| s.cells.values_mut()) {
        if let Some(ooxml) = cell.save_raw.take() {
            cell.raw = ooxml;
        }
    }

    let mut wb = Workbook::new();
    let mut total_cells = 0usize;
    let sheets_slice = if data.sheets.is_empty() {
        vec![SheetTabData {
            id: "sheet-1".to_string(),
            name: "Foaia 1".to_string(),
            cells: HashMap::new(),
            col_widths: None,
            row_heights: None,
            merges: None,
            validations: None,
            charts: None,
            structure_edited: false, unreadable: false,
            hidden: Default::default(),
        }]
    } else {
        data.sheets
    };

    let sheet_safe_names: HashMap<String, String> = sheets_slice
        .iter()
        .enumerate()
        .map(|(i, s)| (s.name.to_lowercase(), sanitize_sheet_name(&s.name, i + 1)))
        .collect();

    let sheet_count = sheets_slice.len();
    // Pe foaie, rândurile fixate la exact înălțimea implicită, pe care rust_xlsxwriter n-o scrie.
    let mut default_height_rows: Vec<Vec<u32>> = vec![Vec::new(); sheet_count];
    for (idx, sheet) in sheets_slice.iter().enumerate() {
        let ws = wb.add_worksheet();
        let safe_name = sanitize_sheet_name(&sheet.name, idx + 1);
        ws.set_name(&safe_name)
            .map_err(|e| format!("Nume invalid de foaie ({safe_name}): {e}"))?;

        let mut max_used_col: Option<u16> = None;
        for key in sheet.cells.keys() {
            if let Some((_, c_str)) = key.split_once(',') {
                if let Ok(col) = c_str.trim().parse::<u16>() {
                    max_used_col = Some(max_used_col.map_or(col, |m| m.max(col)));
                }
            }
        }
        if let Some(widths) = &sheet.col_widths {
            for (&col, &px) in widths {
                if px > 0 {
                    max_used_col = Some(max_used_col.map_or(col, |m| m.max(col)));
                }
            }
        }
        if let Some(merges) = &sheet.merges {
            for m in merges {
                max_used_col = Some(max_used_col.map_or(m.end_col, |v| v.max(m.end_col)));
            }
        }
        if let Some(last_col) = max_used_col {
            for col in 0..=last_col {
                let px = sheet
                    .col_widths
                    .as_ref()
                    .and_then(|w| w.get(&col).copied())
                    .filter(|&v| v > 0)
                    .unwrap_or(104);
                let _ = ws.set_column_width_pixels(col, px);
            }
        }

        if let Some(heights) = &sheet.row_heights {
            for (&row, &px) in heights {
                if px == 0 {
                    continue;
                }
                let px = px.min(MAX_ROW_HEIGHT_PX);
                if ws.set_row_height_pixels(row, px).is_ok() && px == DEFAULT_ROW_HEIGHT_PX {
                    default_height_rows[idx].push(row);
                }
            }
        }

        for (key, cell) in &sheet.cells {
            let Some((r_str, c_str)) = key.split_once(',') else {
                continue;
            };
            let Ok(row) = r_str.trim().parse::<u32>() else {
                continue;
            };
            let Ok(col) = c_str.trim().parse::<u16>() else {
                continue;
            };

            let fmt_opt = cell.style.as_ref().and_then(build_cell_format);
            let raw = &cell.raw;
            if raw.is_empty() && fmt_opt.is_none() {
                continue;
            }
            total_cells += 1;

            write_cell(ws, row, col, cell, fmt_opt.as_ref())?;
        }

        if let Some(merges) = &sheet.merges {
            for m in merges {
                if m.end_row > m.start_row || m.end_col > m.start_col {
                    let master_key = format!("{},{}", m.start_row, m.start_col);
                    let master_cell = sheet.cells.get(&master_key);
                    let fmt = master_cell
                        .and_then(|c| c.style.as_ref())
                        .and_then(build_cell_format)
                        .unwrap_or_default();
                    // merge_range only writes text, so the real value is written over it afterwards.
                    let merged = ws
                        .merge_range(m.start_row, m.start_col, m.end_row, m.end_col, "", &fmt)
                        .is_ok();
                    if let Some(cell) = master_cell.filter(|c| merged && !c.raw.is_empty()) {
                        write_cell(ws, m.start_row, m.start_col, cell, Some(&fmt))?;
                    }
                    // Celulele acoperite își păstrează stilul (chenarul de pe tot conturul).
                    for row in m.start_row..=m.end_row {
                        for col in m.start_col..=m.end_col {
                            if !merged || (row, col) == (m.start_row, m.start_col) {
                                continue;
                            }
                            let own = sheet
                                .cells
                                .get(&format!("{row},{col}"))
                                .and_then(|c| c.style.as_ref())
                                .and_then(build_cell_format);
                            if let Some(own) = own {
                                ws.write_blank(row, col, &own)
                                    .map_err(|e| format!("Eroare la celulele unite: {e}"))?;
                            }
                        }
                    }
                }
            }
        }

        if let Some(validations) = &sheet.validations {
            for v in validations {
                if v.ranges.is_empty() {
                    continue;
                }
                let mut dv = DataValidation::new();
                dv = match &v.source {
                    SheetDataValidationSource::List { items } => {
                        if items.is_empty() {
                            continue;
                        }
                        let refs: Vec<&str> = items.iter().map(String::as_str).collect();
                        match dv.allow_list_strings(&refs) {
                            Ok(built) => built,
                            Err(_) => continue,
                        }
                    }
                    SheetDataValidationSource::Range { range_ref } => {
                        let formula = if range_ref.starts_with('=') {
                            range_ref.clone()
                        } else {
                            format!("={range_ref}")
                        };
                        dv.allow_list_formula(Formula::new(formula))
                    }
                };
                dv = dv.ignore_blank(v.allow_blank.unwrap_or(true));
                if v.strict == Some(false) {
                    dv = dv.set_error_style(DataValidationErrorStyle::Information);
                }
                for r in &v.ranges {
                    let _ = ws.add_data_validation(r.start_row, r.start_col, r.end_row, r.end_col, &dv);
                }
            }
        }

        if let Some(charts) = &sheet.charts {
            for (chart_idx, ch_data) in charts.iter().enumerate() {
                if ch_data.series.is_empty() {
                    continue;
                }
                let mut chart = xlsx_charts::new_chart(ch_data);
                if ch_data.fixed_size {
                    chart.set_object_movement(ObjectMovement::MoveButDontSizeWithCells);
                    // Biblioteca nu știe de ascunse: ancora trebuie să treacă și peste ele.
                    if sheet.hidden.hides_something() {
                        let row_px = |r: u32| {
                            sheet.row_heights.as_ref().and_then(|h| h.get(&r).copied()).unwrap_or(DEFAULT_ROW_HEIGHT_PX)
                        };
                        let col_px = |c: u32| {
                            let c = c as u16;
                            let own = sheet.col_widths.as_ref().and_then(|w| w.get(&c).copied()).filter(|&w| w > 0);
                            own.unwrap_or(if max_used_col.is_some_and(|m| c <= m) { 104 } else { 64 })
                        };
                        let rows = sheet.hidden.hidden_rows.as_deref().unwrap_or_default();
                        let cols = sheet.hidden.hidden_cols.as_deref().unwrap_or_default();
                        chart.set_height(xlsx_hidden::stretch(ch_data.anchor.row, ch_data.height_px, rows, row_px));
                        chart.set_width(xlsx_hidden::stretch(ch_data.anchor.col.into(), ch_data.width_px, cols, col_px));
                    }
                }

                for ser in &ch_data.series {
                    let s = chart.add_series();
                    let val_sheet = sheet_safe_names
                        .get(&ser.values_ref.sheet.to_lowercase())
                        .cloned()
                        .unwrap_or_else(|| safe_name.clone());
                    s.set_values((
                        val_sheet.as_str(),
                        ser.values_ref.min_row,
                        ser.values_ref.min_col,
                        ser.values_ref.max_row,
                        ser.values_ref.max_col,
                    ));
                    xlsx_charts::style_series(s, ch_data);
                    if let Some(cat) = &ch_data.categories_ref {
                        let cat_sheet = sheet_safe_names
                            .get(&cat.sheet.to_lowercase())
                            .cloned()
                            .unwrap_or_else(|| safe_name.clone());
                        s.set_categories((
                            cat_sheet.as_str(),
                            cat.min_row,
                            cat.min_col,
                            cat.max_row,
                            cat.max_col,
                        ));
                    } else if ch_data.kind == "scatter" {
                        xlsx_charts::set_missing_x(s, &safe_name);
                    }
                    if let Some(nref) = &ser.name_ref {
                        let name_sheet = sheet_safe_names
                            .get(&nref.sheet.to_lowercase())
                            .cloned()
                            .unwrap_or_else(|| safe_name.clone());
                        s.set_name((name_sheet.as_str(), nref.min_row, nref.min_col));
                    }
                }

                // Biblioteca ține un singur grafic pe poziție: al doilea de pe aceeași celulă
                // primește un decalaj de un pixel, altfel îl înlocuiește pe primul.
                let same_anchor = charts[..chart_idx].iter().filter(|c| c.anchor == ch_data.anchor).count();
                let _ = ws.insert_chart_with_offset(
                    ch_data.anchor.row,
                    ch_data.anchor.col,
                    &chart,
                    same_anchor as u32,
                    0,
                );
            }
        }
    }

/// Numele aplicației, alinierea „jos” și rândurile fixate la înălțimea implicită.
fn patch_xlsx_package(
    raw_bytes: &[u8],
    app_name: &str,
    default_height_rows: &[Vec<u32>],
    hidden: &[&Hidden],
    dest_path: &Path,
) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(raw_bytes))
        .map_err(|e| format!("Arhivă Excel internă invalidă: {e}"))?;
    let out_file = fs::File::create(dest_path)
        .map_err(|e| format!("Nu am putut crea fișierul temporar Excel: {e}"))?;
    let mut writer = ZipWriter::new(out_file);

    for i in 0..archive.len() {
        let mut entry = archive
            .by_index(i)
            .map_err(|e| format!("Nu am putut citi intrarea Excel: {e}"))?;
        let name = entry
            .name()
            .map_err(|e| format!("Nume intrare Excel invalid: {e}"))?
            .into_owned();
        let options = SimpleFileOptions::default().compression_method(entry.compression());
        let mut data = Vec::new();
        entry
            .read_to_end(&mut data)
            .map_err(|e| format!("Nu am putut citi conținutul Excel: {e}"))?;

        if name.starts_with("xl/charts/chart") {
            data = xlsx_charts::strip_missing_x(data);
        }

        if name == "docProps/app.xml" {
            if let Ok(xml) = String::from_utf8(data.clone()) {
                if let (Some(start), Some(end)) = (xml.find("<Application>"), xml.find("</Application>")) {
                    let mut patched = String::with_capacity(xml.len());
                    patched.push_str(&xml[..start]);
                    patched.push_str("<Application>");
                    patched.push_str(app_name);
                    patched.push_str(&xml[end..]);
                    data = patched.into_bytes();
                }
            }
        }

        if name == "xl/styles.xml" {
            if let Ok(xml) = std::str::from_utf8(&data) {
                data = xml
                    .replace("vertical=\"distributed\"", "vertical=\"bottom\"")
                    .into_bytes();
            }
        }

        let sheet_rows = name
            .strip_prefix("xl/worksheets/sheet")
            .and_then(|n| n.strip_suffix(".xml"))
            .and_then(|n| n.parse::<usize>().ok())
            .and_then(|n| default_height_rows.get(n.wrapping_sub(1)))
            .filter(|rows| !rows.is_empty());
        if let Some(rows) = sheet_rows {
            if let Ok(xml) = std::str::from_utf8(&data) {
                let mut patched = xml.to_string();
                for row in rows {
                    let tag = format!("<row r=\"{}\"", row + 1);
                    patched = patched.replacen(&tag, &format!("{tag} ht=\"15\" customHeight=\"1\""), 1);
                }
                data = patched.into_bytes();
            }
        }

        let sheet_hidden = name
            .strip_prefix("xl/worksheets/sheet")
            .and_then(|n| n.strip_suffix(".xml"))
            .and_then(|n| n.parse::<usize>().ok())
            .and_then(|n| hidden.get(n.wrapping_sub(1)))
            .filter(|h| h.hides_something());
        if let Some(sheet_hidden) = sheet_hidden {
            data = xlsx_hidden::hide_in_new_sheet(&data, sheet_hidden)
                .map_err(|e| format!("Nu am putut ascunde rândurile: {e}"))?;
        }

        writer
            .start_file(&name, options)
            .map_err(|e| format!("Nu am putut scrie intrarea Excel: {e}"))?;
        writer
            .write_all(&data)
            .map_err(|e| format!("Nu am putut scrie datele Excel: {e}"))?;
    }

    writer
        .finish()
        .map_err(|e| format!("Nu am putut finaliza arhiva Excel: {e}"))?;
    Ok(())
}

    let out_path = PathBuf::from(output_path);
    let tmp_path = temp_sibling(&out_path);
    let hidden: Vec<&Hidden> = sheets_slice.iter().map(|s| &s.hidden).collect();
    let raw_bytes = wb
        .save_to_buffer()
        .map_err(|e| format!("Nu am putut genera fișierul Excel: {e}"))?;
    if let Err(e) = patch_xlsx_package(&raw_bytes, "PatruFoi", &default_height_rows, &hidden, &tmp_path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(e);
    }
    if let Err(e) = rename_with_retry(&tmp_path, &out_path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(format!("Nu am putut finaliza salvarea fișierului Excel: {e}"));
    }

    Ok(XlsxWriteResult {
        ok: true,
        output_path: output_path.to_string(),
        sheet_count,
        cell_count: total_cells,
        broken,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::env;

    #[test]
    fn formula_ending_in_a_brace_keeps_it() {
        let written = crate::xlsx_patch_formula::as_written(&["={1,2}", "=SUM({1,2})"]).unwrap();
        assert_eq!(written, ["{1,2}", "SUM({1,2})"]);
    }

    #[test]
    fn formulas_with_tables_or_names_are_saved_as_values() {
        for lost in [
            "=SUM(Tabel1[Preț])", "=[@Preț]*2", "=Cota*A1", "=VLOOKUP(A1,droptable,2,FALSE)", "=SUM(A1:A3)+_taxa",
            "=INDEX(Foaie2!lista,1)", "=ABCD1", "=LET(x,Tabel1[Preț],x)",
        ] {
            assert!(uses_table_or_name(lost), "{lost}");
        }
        for kept in [
            "=SUM($A$1:$XFD$1048576)", "=SUM(A:C)", "=SUM(1:3)", "=IF(TRUE,1.5E3,\"Cota\")", "='Foaie Cota'!A1+Date!B2",
            "=IFERROR(A1,#N/A)", "=A1+#REF!", "=_xlfn.CONCAT(A1,B1)", "=LOG10(A1)", "=LET(suma,A1,suma*2)", "=PI ()*2",
            "=B2%&\" \"\"x\"\" \"&'d''arte'!C3",
        ] {
            assert!(!uses_table_or_name(kept), "{kept}");
        }

        let cell = |raw: &str, value: Value| SheetCellData {
            raw: raw.to_string(),
            value: Some(value),
            style: None,
            is_text: false,
            save_raw: None,
            value_changed: false,
        };
        let mut workbook = Workbook::new();
        let ws = workbook.add_worksheet();
        write_cell(ws, 0, 0, &cell("=SUM(Tabel1[Preț])", serde_json::json!(41)), None).unwrap();
        write_cell(ws, 1, 0, &cell("=gresit+1", serde_json::json!("#NAME?")), None).unwrap();
        write_cell(ws, 2, 0, &cell("=A1+1", serde_json::json!(42)), None).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(workbook.save_to_buffer().unwrap())).unwrap();
        let mut xml = String::new();
        archive.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert!(xml.contains(r#"<c r="A1"><v>41</v>"#), "{xml}");
        assert!(xml.contains("<f>gresit+1</f>") && xml.contains("<f>A1+1</f>"), "{xml}");
    }

    #[test]
    fn styles_follow_the_sheet_even_when_parts_are_in_another_order() {
        let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let pkg = "http://schemas.openxmlformats.org/package/2006";
        let kind = "application/vnd.openxmlformats-officedocument.spreadsheetml";
        let sheet = |width: u32| format!(r#"<worksheet xmlns="{main}"><cols><col min="1" max="1" width="{width}" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>{width}</v></c></row></sheetData></worksheet>"#);
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_order_{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let path = dir.join("ordine.xlsx");
        let mut zip = ZipWriter::new(fs::File::create(&path).unwrap());
        for (name, body) in [
            ("[Content_Types].xml", format!(r#"<Types xmlns="{pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="{kind}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{kind}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="{kind}.worksheet+xml"/></Types>"#)),
            ("_rels/.rels", format!(r#"<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
            ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rel}/worksheet" Target="/xl/worksheets/sheet2.xml"/></Relationships>"#)),
            ("xl/workbook.xml", format!(r#"<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Prima" sheetId="2" r:id="rId2"/><sheet name="A doua" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
            ("xl/worksheets/sheet1.xml", sheet(10)),
            ("xl/worksheets/sheet2.xml", sheet(40)),
        ] {
            zip.start_file(name, SimpleFileOptions::default()).unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
        let wb = xlsx_read(path.to_str().unwrap()).unwrap();
        let width = |i: usize| wb.sheets[i].col_widths.as_ref().unwrap()[&0];
        assert_eq!((wb.sheets[0].cells["0,0"].raw.as_str(), wb.sheets[1].cells["0,0"].raw.as_str()), ("40", "10"));
        assert!(width(0) > width(1), "{} {}", width(0), width(1));
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn formulas_from_other_workbooks_are_saved_as_values() {
        for external in [
            "=[1]Foaie1!A1",
            "=VLOOKUP(A1,'[1]Liste mari'!$A$1:$B$9,2,FALSE)",
            "=SUM(1,'[Buget d''arte.xlsx]F'!A1)",
        ] {
            assert!(uses_other_workbook(external), "{external}");
        }
        for own in ["=Tabel1[2020]+Foaie2!A1", "=SUM(Tabel1[Preț])", "=\"[1]F!\"&A1", "='Foaie 2'!A1", "=A1"] {
            assert!(!uses_other_workbook(own), "{own}");
        }

        let cell = |raw: &str, value: Option<Value>| SheetCellData {
            raw: raw.to_string(),
            value,
            style: None,
            is_text: false,
            save_raw: None,
            value_changed: false,
        };
        let kept = without_other_workbook(&cell("=[1]F!A1", Some(serde_json::json!(12.5))));
        assert_eq!((kept.raw.as_str(), kept.is_text), ("12.5", false));
        let kept = without_other_workbook(&cell("=[1]F!A1", Some(serde_json::json!("007"))));
        assert_eq!((kept.raw.as_str(), kept.is_text), ("007", true));
        // Fără o valoare cunoscută rămâne textul formulei, nu o celulă goală.
        let kept = without_other_workbook(&cell("=[1]F!A1", None));
        assert_eq!((kept.raw.as_str(), kept.is_text), ("=[1]F!A1", true));

        let mut workbook = Workbook::new();
        let ws = workbook.add_worksheet();
        write_cell(ws, 0, 0, &cell("=[1]F!A1", Some(serde_json::json!("text"))), None).unwrap();
        let bytes = workbook.save_to_buffer().unwrap();
        let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        archive.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        assert!(!xml.contains("<f>"), "{xml}");
    }

    #[test]
    fn roundtrip_xlsx_preserves_sheets_diacritics_numbers_and_formulas() {
        let dir = env::temp_dir().join("patrufoi_xlsx_test");
        let _ = fs::create_dir_all(&dir);
        let json_path = dir.join("in.json");
        let xlsx_path = dir.join("out.xlsx");

        let mut cells1 = HashMap::new();
        cells1.insert(
            "0,0".to_string(),
            SheetCellData {
                raw: "Produs românesc: ăâîșț ĂÂÎȘȚ".to_string(),
                value: None,
                style: Some(SheetCellStyle {
                    bold: Some(true),
                    align: Some("center".to_string()),
                    bg: Some("#FEF08A".to_string()),
                    num_fmt: None,
                    num_fmt_code: None,
                    ..Default::default()
                }),
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );
        cells1.insert(
            "1,0".to_string(),
            SheetCellData {
                raw: "12.5".to_string(),
                value: None,
                style: Some(SheetCellStyle {
                    num_fmt: Some("currency".to_string()),
                    num_fmt_code: None,
                    ..Default::default()
                }),
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );
        cells1.insert(
            "2,0".to_string(),
            SheetCellData {
                raw: "7.5".to_string(),
                value: None,
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );
        cells1.insert(
            "3,0".to_string(),
            SheetCellData {
                raw: "=SUM(A2:A3)".to_string(),
                value: None,
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );

        cells1.insert(
            "4,0".to_string(),
            SheetCellData {
                raw: "0722123456".to_string(),
                value: None,
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );
        cells1.insert(
            "5,0".to_string(),
            SheetCellData {
                raw: "46354".to_string(),
                value: None,
                style: Some(SheetCellStyle {
                    num_fmt: Some("date".to_string()),
                    num_fmt_code: None,
                    ..Default::default()
                }),
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );

        let mut cells2 = HashMap::new();
        cells2.insert(
            "0,0".to_string(),
            SheetCellData {
                raw: "TRUE".to_string(),
                value: None,
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );

        let wb = SheetWorkbook {
            title: "Test".to_string(),
            sheets: vec![
                SheetTabData {
                    id: "s1".to_string(),
                    name: "Buget".to_string(),
                    cells: cells1,
                    col_widths: Some(HashMap::from([(0, 180)])),
                    row_heights: None,
                    merges: Some(vec![SheetMergeRange {
                        start_row: 9,
                        start_col: 0,
                        end_row: 9,
                        end_col: 2,
                    }]),
                    validations: None,
                    charts: None,
                    structure_edited: false, unreadable: false,
                    hidden: Default::default(),
                },
                SheetTabData {
                    id: "s2".to_string(),
                    name: "Note".to_string(),
                    cells: cells2,
                    col_widths: None,
                    row_heights: None,
                    merges: None,
                    validations: None,
                    charts: None,
                    structure_edited: false, unreadable: false,
                    hidden: Default::default(),
                },
            ],
            unsupported_chart_count: None,
        };

        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        let write_res = xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap())
            .expect("xlsx_write should succeed");
        assert_eq!(write_res.sheet_count, 2);
        assert_eq!(write_res.cell_count, 7);
        assert!(xlsx_path.exists());

        let read_wb = xlsx_read(xlsx_path.to_str().unwrap()).expect("xlsx_read should succeed");
        assert_eq!(read_wb.sheets.len(), 2);
        assert_eq!(read_wb.sheets[0].name, "Buget");
        let c0 = read_wb.sheets[0].cells.get("0,0").unwrap();
        assert_eq!(c0.raw, "Produs românesc: ăâîșț ĂÂÎȘȚ");
        let st0 = c0.style.as_ref().expect("0,0 style should be preserved");
        assert_eq!(st0.bold, Some(true));
        assert_eq!(st0.align.as_deref(), Some("center"));
        assert_eq!(st0.bg.as_deref(), Some("#fef08a"));

        let c1 = read_wb.sheets[0].cells.get("1,0").unwrap();
        assert_eq!(c1.raw, "12.5");
        assert_eq!(
            c1.style.as_ref().and_then(|s| s.num_fmt.as_deref()),
            Some("currency")
        );
        assert_eq!(
            read_wb.sheets[0].cells.get("3,0").unwrap().raw,
            "=SUM(A2:A3)"
        );
        assert_eq!(
            read_wb.sheets[0].cells.get("4,0").unwrap().raw,
            "0722123456"
        );
        let c5 = read_wb.sheets[0].cells.get("5,0").unwrap();
        assert_eq!(c5.raw, "46354");
        assert_eq!(
            c5.style.as_ref().and_then(|s| s.num_fmt.as_deref()),
            Some("date")
        );
        let merges = read_wb.sheets[0].merges.as_ref().expect("merges should survive");
        assert_eq!(merges.len(), 1);
        assert_eq!(merges[0].start_row, 9);
        assert_eq!(merges[0].start_col, 0);
        assert_eq!(merges[0].end_row, 9);
        assert_eq!(merges[0].end_col, 2);
        assert_eq!(read_wb.sheets[1].cells.get("0,0").unwrap().raw, "TRUE");

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn xlsx_read_missing_file_returns_clear_error() {
        let err = xlsx_read("C:\\nonexistent_patrufoi_12345.xlsx").unwrap_err();
        assert!(err.contains("Nu am putut deschide"));
    }

    #[test]
    fn xlsx_write_accepts_semicolon_in_quoted_sheet_name() {
        assert!(!has_unescaped_semicolon("='A;B'!A1"));
        assert!(!has_unescaped_semicolon("='A''B;C'!A1"));
        assert!(has_unescaped_semicolon("=SUM(A1;B1)"));
    }

    #[test]
    fn xlsx_write_rejects_unquoted_semicolon_in_formula() {
        assert!(has_unescaped_semicolon("=SUM(B2;B3)"));
        assert!(!has_unescaped_semicolon("=IF(A1=1,\"a;b\",\"c\")"));
        assert!(!has_unescaped_semicolon("=SUM(B2,B3)"));

        let dir = std::env::temp_dir().join(format!("patrufoi_xlsx_semi_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("wb.json");
        let xlsx_path = dir.join("out.xlsx");

        let mut cells = HashMap::new();
        cells.insert(
            "0,0".to_string(),
            SheetCellData {
                raw: "=SUM(B2;B3)".to_string(),
                value: None,
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );
        let wb = SheetWorkbook {
            title: "Test".to_string(),
            sheets: vec![SheetTabData {
                id: "s1".to_string(),
                name: "Foaie1".to_string(),
                cells,
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: None,
                charts: None,
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };
        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        let err = xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap()).unwrap_err();
        assert!(err.contains("OOXML"));
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn roundtrip_xlsx_multi_series_chart() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_chart_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("chart.json");
        let xlsx_path = dir.join("chart.xlsx");

        let mut cells = HashMap::new();
        let rows = [
            ("Categorie", "Previzionat (lei)", "Real (lei)"),
            ("Transport", "1200", "1150"),
            ("Cazare", "2400", "2600"),
            ("Masă", "1500", "1680"),
        ];
        for (r, (a, b, c)) in rows.iter().enumerate() {
            cells.insert(format!("{r},0"), SheetCellData { raw: a.to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });
            cells.insert(format!("{r},1"), SheetCellData { raw: b.to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });
            cells.insert(format!("{r},2"), SheetCellData { raw: c.to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });
        }

        let wb = SheetWorkbook {
            title: "Buget".to_string(),
            sheets: vec![SheetTabData {
                id: "s1".to_string(),
                name: "Foaia 1".to_string(),
                cells,
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: None,
                charts: Some(vec![SheetChart {
                    id: "c1".to_string(),
                    kind: "bar".to_string(),
                    title: "Previzionat vs Real".to_string(),
                    options: Default::default(),
                    anchor: SheetChartAnchor { row: 0, col: 4 },
                    width_px: 480,
                    height_px: 288,
                    fixed_size: false,
                    categories_ref: Some(SheetCellRangeRef {
                        sheet: "Foaia 1".to_string(),
                        min_row: 1,
                        max_row: 3,
                        min_col: 0,
                        max_col: 0,
                    }),
                    series: vec![
                        SheetChartSeries {
                            name_ref: Some(SheetCellRangeRef {
                                sheet: "Foaia 1".to_string(),
                                min_row: 0,
                                max_row: 0,
                                min_col: 1,
                                max_col: 1,
                            }),
                            values_ref: SheetCellRangeRef {
                                sheet: "Foaia 1".to_string(),
                                min_row: 1,
                                max_row: 3,
                                min_col: 1,
                                max_col: 1,
                            },
                        },
                        SheetChartSeries {
                            name_ref: Some(SheetCellRangeRef {
                                sheet: "Foaia 1".to_string(),
                                min_row: 0,
                                max_row: 0,
                                min_col: 2,
                                max_col: 2,
                            }),
                            values_ref: SheetCellRangeRef {
                                sheet: "Foaia 1".to_string(),
                                min_row: 1,
                                max_row: 3,
                                min_col: 2,
                                max_col: 2,
                            },
                        },
                    ],
                },
                SheetChart {
                    id: "c2".to_string(),
                    kind: "line".to_string(),
                    title: "Evoluție".to_string(),
                    options: Default::default(),
                    anchor: SheetChartAnchor { row: 16, col: 4 },
                    width_px: 600,
                    height_px: 360,
                    fixed_size: false,
                    categories_ref: Some(SheetCellRangeRef {
                        sheet: "Foaia 1".to_string(),
                        min_row: 1,
                        max_row: 3,
                        min_col: 0,
                        max_col: 0,
                    }),
                    series: vec![SheetChartSeries {
                        name_ref: Some(SheetCellRangeRef {
                            sheet: "Foaia 1".to_string(),
                            min_row: 0,
                            max_row: 0,
                            min_col: 1,
                            max_col: 1,
                        }),
                        values_ref: SheetCellRangeRef {
                            sheet: "Foaia 1".to_string(),
                            min_row: 1,
                            max_row: 3,
                            min_col: 1,
                            max_col: 1,
                        },
                    }],
                }]),
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };

        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap())
            .expect("xlsx_write with chart should succeed");

        // Verify xl/charts/chart1.xml exists with 2 <c:ser> elements
        let file = fs::File::open(&xlsx_path).unwrap();
        let mut archive = ZipArchive::new(file).unwrap();
        let mut chart_xml = String::new();
        archive
            .by_name("xl/charts/chart1.xml")
            .expect("xl/charts/chart1.xml should exist")
            .read_to_string(&mut chart_xml)
            .unwrap();
        assert_eq!(chart_xml.matches("<c:ser>").count(), 2);

        // Read back via xlsx_read
        let read_wb = xlsx_read(xlsx_path.to_str().unwrap()).expect("xlsx_read should succeed");
        assert_eq!(read_wb.unsupported_chart_count, None);
        let charts = read_wb.sheets[0].charts.as_ref().expect("charts should survive roundtrip");
        assert_eq!(charts.len(), 2);
        let ch = charts.iter().find(|c| c.kind == "bar").expect("bar chart should exist");
        assert_eq!(ch.title, "Previzionat vs Real");
        assert_eq!(ch.anchor, SheetChartAnchor { row: 0, col: 4 });
        assert_eq!(ch.width_px, 480);
        assert_eq!(ch.height_px, 288);
        assert_eq!(
            ch.categories_ref,
            Some(SheetCellRangeRef {
                sheet: "Foaia 1".to_string(),
                min_row: 1,
                max_row: 3,
                min_col: 0,
                max_col: 0,
            })
        );
        assert_eq!(ch.series.len(), 2);
        assert_eq!(ch.series[0].values_ref.min_col, 1);
        assert_eq!(ch.series[1].values_ref.min_col, 2);
        assert_eq!(ch.series[0].name_ref.as_ref().map(|r| (r.min_row, r.min_col)), Some((0, 1)));
        assert_eq!(ch.series[1].name_ref.as_ref().map(|r| (r.min_row, r.min_col)), Some((0, 2)));

        let ch2 = charts.iter().find(|c| c.kind == "line").expect("line chart should exist");
        assert_eq!(ch2.title, "Evoluție");
        assert_eq!(ch2.anchor, SheetChartAnchor { row: 16, col: 4 });
        assert_eq!(ch2.width_px, 600);
        assert_eq!(ch2.height_px, 360);

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn roundtrip_xlsx_preserves_col_widths_across_sheets() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_colw_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("colw.json");
        let xlsx_path = dir.join("colw.xlsx");

        let mut cells1 = HashMap::new();
        cells1.insert("0,0".to_string(), SheetCellData { raw: "Categorie".to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });
        cells1.insert("0,1".to_string(), SheetCellData { raw: "1200".to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });
        cells1.insert("0,2".to_string(), SheetCellData { raw: "1150".to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });

        let mut cells2 = HashMap::new();
        cells2.insert("0,0".to_string(), SheetCellData { raw: "Total".to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });
        cells2.insert("0,1".to_string(), SheetCellData { raw: "5000".to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false });

        let wb = SheetWorkbook {
            title: "ColWidths".to_string(),
            sheets: vec![
                SheetTabData {
                    id: "s1".to_string(),
                    name: "Foaia 1".to_string(),
                    cells: cells1,
                    col_widths: Some(HashMap::from([(0, 210), (2, 160)])),
                    row_heights: None,
                    merges: None,
                    validations: None,
                    charts: None,
                    structure_edited: false, unreadable: false,
                    hidden: Default::default(),
                },
                SheetTabData {
                    id: "s2".to_string(),
                    name: "Foaia 2".to_string(),
                    cells: cells2,
                    col_widths: Some(HashMap::from([(0, 140), (1, 250)])),
                    row_heights: None,
                    merges: None,
                    validations: None,
                    charts: None,
                    structure_edited: false, unreadable: false,
                    hidden: Default::default(),
                },
            ],
            unsupported_chart_count: None,
        };

        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap())
            .expect("xlsx_write should succeed");

        let read_wb = xlsx_read(xlsx_path.to_str().unwrap()).expect("xlsx_read should succeed");
        let w1 = read_wb.sheets[0].col_widths.as_ref().expect("sheet 1 col_widths");
        assert_eq!(w1.get(&0), Some(&210));
        assert_eq!(w1.get(&1), Some(&104)); // unresized used col gets default 104 px
        assert_eq!(w1.get(&2), Some(&160));

        let w2 = read_wb.sheets[1].col_widths.as_ref().expect("sheet 2 col_widths");
        assert_eq!(w2.get(&0), Some(&140));
        assert_eq!(w2.get(&1), Some(&250));

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn xlsx_write_stores_cached_formula_result() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_fcache_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("fcache.json");
        let xlsx_path = dir.join("fcache.xlsx");

        let mut cells = HashMap::new();
        cells.insert("1,1".to_string(), SheetCellData { raw: "2".to_string(), value: Some(Value::from(2)), style: None, is_text: false, save_raw: None, value_changed: false });
        cells.insert("1,2".to_string(), SheetCellData { raw: "3".to_string(), value: Some(Value::from(3)), style: None, is_text: false, save_raw: None, value_changed: false });
        cells.insert("1,3".to_string(), SheetCellData { raw: "=B2+C2".to_string(), value: Some(Value::from(5)), style: None, is_text: false, save_raw: None, value_changed: false });
        cells.insert("2,3".to_string(), SheetCellData { raw: "=1/0".to_string(), value: Some(Value::String("#DIV/0!".to_string())), style: None, is_text: false, save_raw: None, value_changed: false });

        let wb = SheetWorkbook {
            title: "FormulaCache".to_string(),
            sheets: vec![SheetTabData {
                id: "s1".to_string(),
                name: "Foaia 1".to_string(),
                cells,
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: None,
                charts: None,
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };

        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap())
            .expect("xlsx_write should succeed");

        let mut cal_wb = open_workbook_auto(&xlsx_path).expect("calamine should open");
        let range = cal_wb.worksheet_range("Foaia 1").expect("sheet range");
        let d2 = range.get_value((1, 3)).expect("D2 cached value");
        assert_eq!(d2, &Data::Float(5.0));

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn xlsx_write_keeps_real_types_in_merged_cells() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_merge_types_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("merge.json");
        let xlsx_path = dir.join("merge.xlsx");

        let bold = SheetCellStyle { bold: Some(true), ..Default::default() };
        let cell = |raw: &str, value: Value, style: Option<SheetCellStyle>| SheetCellData {
            raw: raw.to_string(),
            value: Some(value),
            style,
            is_text: false,
            save_raw: None,
            value_changed: false,
        };
        let mut cells = HashMap::new();
        cells.insert("0,0".to_string(), cell("=2+3", Value::from(5), Some(bold)));
        cells.insert("1,0".to_string(), cell("12.5", Value::from(12.5), None));
        cells.insert("2,0".to_string(), cell("TRUE", Value::from(true), None));
        cells.insert("3,0".to_string(), cell("Școală și țară", Value::from("Școală și țară"), None));
        let merges = (0..5u32)
            .map(|r| SheetMergeRange { start_row: r, start_col: 0, end_row: r, end_col: 2 })
            .collect();
        let wb = SheetWorkbook {
            title: "Unite".to_string(),
            sheets: vec![SheetTabData {
                id: "s1".to_string(),
                name: "Foaia 1".to_string(),
                cells,
                col_widths: None,
                row_heights: None,
                merges: Some(merges),
                validations: None,
                charts: None,
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };
        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        let res = xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap()).unwrap();
        assert_eq!(res.cell_count, 4);

        let mut zip = ZipArchive::new(fs::File::open(&xlsx_path).unwrap()).unwrap();
        let mut xml = String::new();
        zip.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut xml).unwrap();
        let cell_xml = |r: &str| {
            let start = xml.find(&format!("<c r=\"{r}\"")).unwrap();
            xml[start..start + xml[start..].find("</c>").unwrap()].to_string()
        };
        let a1 = cell_xml("A1");
        assert!(a1.contains("<f>2+3</f><v>5</v>") && !a1.contains("t=\"s\""), "A1: {a1}");
        assert!(a1.contains("s=\""), "A1 keeps its bold format: {a1}");
        let a2 = cell_xml("A2");
        assert!(a2.contains("<v>12.5</v>") && !a2.contains("t="), "A2: {a2}");
        assert!(cell_xml("A3").contains("t=\"b\""), "A3: {}", cell_xml("A3"));
        assert!(cell_xml("A4").contains("t=\"s\""), "A4: {}", cell_xml("A4"));
        assert_eq!(xml.matches("<mergeCell ").count(), 5);

        let back = xlsx_read(xlsx_path.to_str().unwrap()).unwrap();
        assert_eq!(back.sheets[0].cells["0,0"].raw, "=2+3");
        assert_eq!(back.sheets[0].cells["3,0"].raw, "Școală și țară");

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn roundtrip_xlsx_preserves_xlfn_xlookup_and_cached_value() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_xlfn_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json1 = dir.join("in1.json");
        let xlsx1 = dir.join("in1.xlsx");
        let json2 = dir.join("in2.json");
        let xlsx2 = dir.join("out2.xlsx");

        let mut cells = HashMap::new();
        cells.insert(
            "0,0".to_string(),
            SheetCellData { raw: "Mere".to_string(), value: Some(Value::String("Mere".to_string())), style: None, is_text: false, save_raw: None, value_changed: false },
        );
        cells.insert(
            "0,1".to_string(),
            SheetCellData { raw: "42".to_string(), value: Some(Value::from(42)), style: None, is_text: false, save_raw: None, value_changed: false },
        );
        cells.insert(
            "0,2".to_string(),
            SheetCellData {
                raw: "=_xlfn.XLOOKUP(\"Mere\",A1:A1,B1:B1)".to_string(),
                value: Some(Value::from(42)),
                style: None,
                is_text: false,
                save_raw: None,
                value_changed: false,
            },
        );

        let wb = SheetWorkbook {
            title: "XlookupTest".to_string(),
            sheets: vec![SheetTabData {
                id: "s1".to_string(),
                name: "Foaia 1".to_string(),
                cells,
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: None,
                charts: None,
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };
        fs::write(&json1, serde_json::to_string(&wb).unwrap()).unwrap();
        xlsx_write(json1.to_str().unwrap(), xlsx1.to_str().unwrap()).expect("first write");

        // Read back, then write again, and inspect raw XML
        let read1 = xlsx_read(xlsx1.to_str().unwrap()).expect("read back");
        let c1 = read1.sheets[0].cells.get("0,2").expect("C1 must exist");
        assert!(
            c1.raw.contains("_xlfn.XLOOKUP"),
            "Expected _xlfn.XLOOKUP in raw formula, got: {}",
            c1.raw
        );
        assert_eq!(c1.value, Some(Value::from(42.0)));

        fs::write(&json2, serde_json::to_string(&read1).unwrap()).unwrap();
        xlsx_write(json2.to_str().unwrap(), xlsx2.to_str().unwrap()).expect("second write");

        let f = fs::File::open(&xlsx2).unwrap();
        let mut archive = ZipArchive::new(f).unwrap();
        let mut sheet_xml = String::new();
        archive.by_name("xl/worksheets/sheet1.xml").unwrap().read_to_string(&mut sheet_xml).unwrap();
        assert!(
            sheet_xml.contains("_xlfn.XLOOKUP"),
            "Output sheet1.xml must preserve _xlfn.XLOOKUP, got: {sheet_xml}"
        );
        assert!(
            !sheet_xml.contains("_xlfn._xlfn."),
            "Must not double-prefix _xlfn., got: {sheet_xml}"
        );

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn xlsx_write_sets_patrufoi_in_app_xml() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_appxml_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("app.json");
        let xlsx_path = dir.join("app.xlsx");

        let wb = SheetWorkbook {
            title: "AppXml".to_string(),
            sheets: vec![SheetTabData {
                id: "s1".to_string(),
                name: "Foaia 1".to_string(),
                cells: HashMap::new(),
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: None,
                charts: None,
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };
        fs::write(&json_path, serde_json::to_string(&wb).unwrap()).unwrap();
        xlsx_write(json_path.to_str().unwrap(), xlsx_path.to_str().unwrap()).expect("write");

        let f = fs::File::open(&xlsx_path).unwrap();
        let mut archive = ZipArchive::new(f).unwrap();
        let mut app_xml = String::new();
        archive.by_name("docProps/app.xml").unwrap().read_to_string(&mut app_xml).unwrap();
        assert!(app_xml.contains("<Application>PatruFoi</Application>"), "got: {app_xml}");
        assert!(!app_xml.contains("Microsoft Excel"), "got: {app_xml}");

        let _ = fs::remove_dir_all(&dir);
    }

    fn zip_part(path: &Path, name: &str) -> String {
        let mut zip = ZipArchive::new(fs::File::open(path).unwrap()).unwrap();
        let mut xml = String::new();
        zip.by_name(name).unwrap().read_to_string(&mut xml).unwrap();
        xml
    }

    /// Codul de format al fiecărei celule din coloana A, așa cum e scris în fișier.
    fn column_a_codes(path: &Path, rows: usize) -> Vec<String> {
        let styles = parse_styles_xml(&zip_part(path, "xl/styles.xml"));
        let meta = parse_sheet_xml_meta(&zip_part(path, "xl/worksheets/sheet1.xml"), &styles);
        (0..rows as u32)
            .map(|r| {
                meta.cell_styles
                    .get(&(r, 0))
                    .and_then(|s| s.num_fmt_code.clone())
                    .unwrap_or_default()
            })
            .collect()
    }

    fn read_then_write(dir: &Path, source: &Path) -> (SheetWorkbook, PathBuf) {
        let book = xlsx_read(source.to_str().unwrap()).unwrap();
        let json_path = dir.join("book.json");
        let out = dir.join("out.xlsx");
        fs::write(&json_path, serde_json::to_string(&book).unwrap()).unwrap();
        xlsx_write(json_path.to_str().unwrap(), out.to_str().unwrap()).unwrap();
        (book, out)
    }

    #[test]
    fn roundtrip_xlsx_keeps_wrap_valign_and_row_heights() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_wrap_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let source = dir.join("src.xlsx");

        // Un fișier scris „ca din Excel”, nu de noi.
        let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let pkg = "http://schemas.openxmlformats.org/package/2006";
        let kind = "application/vnd.openxmlformats-officedocument.spreadsheetml";
        let parts = [
            ("[Content_Types].xml", format!(r#"<Types xmlns="{pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="{kind}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{kind}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{kind}.styles+xml"/></Types>"#)),
            ("_rels/.rels", format!(r#"<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
            ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>"#)),
            ("xl/workbook.xml", format!(r#"<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Date" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
            ("xl/styles.xml", format!(r#"<styleSheet xmlns="{main}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment wrapText="1"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment vertical="top" wrapText="true"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1"><alignment vertical="bottom"/></xf></cellXfs></styleSheet>"#)),
            ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{main}"><sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>incadrat</t></is></c></row><row r="2" ht="45" customHeight="1"><c r="A2" s="2" t="inlineStr"><is><t>sus</t></is></c></row><row r="3" ht="15" customHeight="1"><c r="A3" s="3" t="inlineStr"><is><t>jos</t></is></c></row><row r="4" ht="33.75"><c r="A4"><v>1</v></c></row><row r="7" ht="30" customHeight="1"/></sheetData></worksheet>"#)),
        ];
        let mut zip = ZipWriter::new(fs::File::create(&source).unwrap());
        for (name, xml) in &parts {
            zip.start_file(*name, SimpleFileOptions::default()).unwrap();
            zip.write_all(xml.as_bytes()).unwrap();
        }
        zip.finish().unwrap();

        let check = |book: &SheetWorkbook| {
            let sheet = &book.sheets[0];
            let style = |k: &str| sheet.cells[k].style.clone().unwrap_or_default();
            assert_eq!((style("0,0").wrap, style("0,0").valign), (Some(true), None));
            assert_eq!((style("1,0").wrap, style("1,0").valign.as_deref()), (Some(true), Some("top")));
            assert_eq!((style("2,0").wrap, style("2,0").valign.as_deref()), (None, Some("bottom")));
            // 45 pt = 60 px; rândul 4 are `ht` fără customHeight, deci rămâne automat.
            assert_eq!(sheet.row_heights, Some(HashMap::from([(1, 60), (2, 20), (6, 40)])));
        };
        let (book, out) = read_then_write(&dir, &source);
        check(&book);
        check(&xlsx_read(out.to_str().unwrap()).unwrap());

        let sheet_xml = zip_part(&out, "xl/worksheets/sheet1.xml");
        let row_tag = |r: u32| {
            let start = sheet_xml.find(&format!("<row r=\"{r}\"")).unwrap();
            sheet_xml[start..start + sheet_xml[start..].find('>').unwrap()].to_string()
        };
        for automatic in [1, 4] {
            assert!(!row_tag(automatic).contains("ht="), "{}", row_tag(automatic));
            assert!(!row_tag(automatic).contains("customHeight"), "{}", row_tag(automatic));
        }
        for (r, ht) in [(2, "45"), (3, "15"), (7, "30")] {
            let tag = row_tag(r);
            assert!(tag.contains(&format!("ht=\"{ht}\"")) && tag.contains("customHeight=\"1\""), "{tag}");
        }
        let styles = zip_part(&out, "xl/styles.xml");
        assert!(styles.contains("vertical=\"bottom\"") && !styles.contains("distributed"), "{styles}");
        assert!(styles.contains("vertical=\"top\"") && styles.contains("wrapText=\"1\""), "{styles}");

        let _ = fs::remove_dir_all(&dir);
    }

    fn write_package(path: &Path, styles: &str, theme: Option<&str>, sheet: &str) {
        let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let pkg = "http://schemas.openxmlformats.org/package/2006";
        let kind = "application/vnd.openxmlformats-officedocument.spreadsheetml";
        let mut parts = vec![
            ("[Content_Types].xml", format!(r#"<Types xmlns="{pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{kind}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{kind}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{kind}.styles+xml"/></Types>"#)),
            ("_rels/.rels", format!(r#"<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
            ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>"#)),
            ("xl/workbook.xml", format!(r#"<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Date" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
            ("xl/styles.xml", format!(r#"<styleSheet xmlns="{main}">{styles}</styleSheet>"#)),
            ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{main}">{sheet}</worksheet>"#)),
        ];
        if let Some(theme) = theme {
            parts.push(("xl/theme/theme1.xml", theme.to_string()));
        }
        let mut zip = ZipWriter::new(fs::File::create(path).unwrap());
        for (name, xml) in &parts {
            zip.start_file(*name, SimpleFileOptions::default()).unwrap();
            zip.write_all(xml.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }

    fn edge(style: &str, color: Option<&str>) -> Option<SheetBorderEdge> {
        Some(SheetBorderEdge { style: style.to_string(), color: color.map(str::to_string) })
    }

    #[test]
    fn roundtrip_xlsx_keeps_fonts_colors_and_borders() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_look_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let source = dir.join("src.xlsx");

        // Font implicit Arial 10, paletă indexată proprie (poziția 8), temă cu culori proprii.
        let styles = r##"<fonts count="4"><font><sz val="10"/><color theme="1"/><name val="Arial"/></font><font><b/><i/><u/><strike/><sz val="14"/><color rgb="FFC00000"/><name val="Verdana"/></font><font><sz val="11"/><color theme="4" tint="0.5999938962981048"/><name val="Calibri"/></font><font><u val="none"/><i val="0"/><sz val="11"/><color indexed="8"/><name val="Calibri"/></font></fonts><fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="3"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor indexed="10"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor theme="0" tint="-0.249977111117893"/></patternFill></fill></fills><borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color auto="1"/></left><right style="medium"><color rgb="FF00B050"/></right><top style="dashDot"><color indexed="10"/></top><bottom style="double"><color theme="1"/></bottom><diagonal/></border><border><left style="mediumDashed"/><right style="hair"/><top style="dotted"/><bottom style="thick"/></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="2"/><xf numFmtId="0" fontId="3" fillId="4" borderId="0"/><xf numFmtId="0" fontId="3" fillId="0" borderId="2"/><xf numFmtId="0" fontId="3" fillId="0" borderId="1"/></cellXfs><colors><indexedColors><rgbColor rgb="00000000"/><rgbColor rgb="00FFFFFF"/><rgbColor rgb="00FF0000"/><rgbColor rgb="0000FF00"/><rgbColor rgb="000000FF"/><rgbColor rgb="00FFFF00"/><rgbColor rgb="00FF00FF"/><rgbColor rgb="0000FFFF"/><rgbColor rgb="00123456"/></indexedColors><mruColors><color rgb="FFFFFFFF"/></mruColors></colors>"##;
        let theme = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:dk1><a:sysClr val="windowText" lastClr="101010"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1></a:clrScheme></a:themeElements></a:theme>"#;
        let sheet = r#"<sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>a</t></is></c><c r="B1" s="2"/><c r="C1" t="inlineStr"><is><t>fără stil</t></is></c></row><row r="2"><c r="A2" s="3"><v>5</v></c></row><row r="4"><c r="A4" s="4" t="inlineStr"><is><t>unit</t></is></c><c r="B4" s="4"/><c r="C4" s="5"/></row></sheetData><mergeCells count="1"><mergeCell ref="A4:C4"/></mergeCells>"#;
        write_package(&source, styles, Some(theme), sheet);

        let check = |book: &SheetWorkbook| {
            let cells = &book.sheets[0].cells;
            let style = |k: &str| cells[k].style.clone().unwrap_or_default();
            let a1 = style("0,0");
            assert_eq!((a1.bold, a1.italic, a1.underline, a1.strike), (Some(true), Some(true), Some(true), Some(true)));
            assert_eq!((a1.font_name.as_deref(), a1.font_size), (Some("Verdana"), Some(14.0)));
            assert_eq!(a1.color.as_deref(), Some("#c00000"));
            assert_eq!(a1.bg.as_deref(), Some("#1f497d"));
            let b = a1.borders.unwrap();
            assert_eq!(b.left, edge("thin", None));
            assert_eq!(b.right, edge("medium", Some("#00b050")));
            assert_eq!(b.top, edge("dashDot", Some("#ff0000")));
            assert_eq!(b.bottom, edge("double", Some("#101010")));
            // Celula goală cu stil: accent1 deschis 60%, roșu indexat, chenare fără culoare.
            let b1 = style("0,1");
            assert_eq!(cells["0,1"].raw, "");
            assert_eq!(b1.color.as_deref(), Some("#b9cde5"));
            assert_eq!(b1.bg.as_deref(), Some("#ff0000"));
            assert_eq!((b1.font_name, b1.font_size, b1.italic), (None, None, None));
            assert_eq!(b1.borders.unwrap().left, edge("mediumDashed", None));
            // Fără `s`: fontul implicit al fișierului.
            assert_eq!((style("0,2").font_name.as_deref(), style("0,2").font_size), (Some("Arial"), Some(10.0)));
            assert_eq!(style("0,2").color, None);
            let a2 = style("1,0");
            assert_eq!(a2.color.as_deref(), Some("#123456"));
            assert_eq!(a2.bg.as_deref(), Some("#bfbfbf"));
            assert_eq!((a2.italic, a2.underline), (None, None));
            // Celula unită păstrează chenarul fiecărei celule.
            assert_eq!(style("3,1").borders.unwrap().bottom, edge("thick", None));
            assert_eq!(style("3,2").borders.unwrap().right, edge("medium", Some("#00b050")));
        };
        let (book, out) = read_then_write(&dir, &source);
        check(&book);
        check(&xlsx_read(out.to_str().unwrap()).unwrap());
        let xml = zip_part(&out, "xl/styles.xml");
        for wanted in ["<name val=\"Arial\"/>", "<sz val=\"10\"/>", "<strike/>", "style=\"dashDot\"", "style=\"mediumDashed\"", "rgb=\"FFB9CDE5\""] {
            assert!(xml.contains(wanted), "{wanted}: {xml}");
        }

        // Fișier scris de noi, cu font implicit: JSON-ul nu primește câmpuri în plus.
        let plain = dir.join("plain.xlsx");
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string_with_format(0, 0, "x", &Format::new().set_bold()).unwrap();
        ws.write_string(1, 0, "y").unwrap();
        wb.save(&plain).unwrap();
        let read = xlsx_read(plain.to_str().unwrap()).unwrap();
        assert_eq!(read.sheets[0].cells["0,0"].style, Some(SheetCellStyle { bold: Some(true), ..Default::default() }));
        assert_eq!(read.sheets[0].cells["1,0"].style, None);

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn drawing_anchor_height_follows_custom_row_heights() {
        let xml = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><c:chart r:id="rId1"/></xdr:twoCellAnchor></xdr:wsDr>"#;
        let anchors = parse_drawing_xml(xml, &HashMap::new(), &HashMap::from([(2, 200), (9, 500)]), &Hidden::default());
        assert_eq!(anchors[0].height_px, 260);
    }

    #[test]
    fn roundtrip_xlsx_keeps_original_number_format_codes() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_numfmt_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let source = dir.join("src.xlsx");
        let custom = [
            r##""$"#,##0"##,
            r##""$"#,##0.00"##,
            "0.0%",
            "mm/dd/yyyy",
            r##"_(* #,##0_);_(* \(#,##0\);_(* "-"??_);_(@_)"##,
            r##"#,##0.00 "lei""##,
            "[$€-407] #,##0.00",
            r##"#,##0;[Red]"<&>" -#,##0"##,
        ];
        let builtin: [u8; 9] = [1, 3, 9, 14, 22, 5, 42, 44, 12];

        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        let mut row = 0u32;
        for code in custom {
            ws.write_number_with_format(row, 0, 1234.5, &Format::new().set_num_format(code)).unwrap();
            row += 1;
        }
        for id in builtin {
            ws.write_number_with_format(row, 0, 45000.0, &Format::new().set_num_format_index(id)).unwrap();
            row += 1;
        }
        wb.save(&source).unwrap();

        let mut expected: Vec<String> = custom.iter().map(|c| c.to_string()).collect();
        expected.extend(builtin.iter().map(|&id| builtin_num_fmt_code(id.into()).unwrap().to_string()));

        let (book, out) = read_then_write(&dir, &source);
        for (r, code) in expected.iter().enumerate() {
            let style = book.sheets[0].cells[&format!("{r},0")].style.clone().unwrap();
            assert_eq!(style.num_fmt_code.as_deref(), Some(code.as_str()), "read row {r}");
            if !code.contains("lei") {
                assert_ne!(style.num_fmt.as_deref(), Some("currency"), "row {r}: {code}");
            }
        }
        assert_eq!(column_a_codes(&out, expected.len()), expected);
        let styles = zip_part(&out, "xl/styles.xml");
        assert_eq!(styles.matches("lei").count(), 1, "{styles}");
        assert!(styles.contains("numFmtId=\"14\"") && styles.contains("numFmtId=\"22\""), "{styles}");

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn classify_num_fmt_ignores_literals_and_colors() {
        let kind = |c: &str| classify_num_fmt(c);
        let is = |c: &str, k: &str| assert_eq!(kind(c).as_deref(), Some(k), "{c}");
        is("#,##0;[Red]-#,##0", "number");
        is("[$-409]#,##0.00", "number");
        is(r#"0 "buc. added""#, "number");
        is(r"0\d", "number");
        is(r##""$"#,##0.00"##, "number");
        is("[$€-407] #,##0", "number");
        is(r##"#,##0.00 "lei""##, "currency");
        is("0.0%", "percent");
        for c in ["d-mmm", "m/d/yy", "h:mm", "[h]:mm:ss", "dd.mm.yyyy", "[$-409]mmmm yyyy"] {
            is(c, "date");
        }
        assert_eq!(kind("@"), None);
        assert_eq!(kind("# ?/?"), None);
    }

    #[test]
    fn roundtrip_xlsx_keeps_numeric_looking_text_as_text() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_astext_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let source = dir.join("src.xlsx");

        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        ws.write_string(0, 0, "2603").unwrap();
        ws.write_number(1, 0, 2603.0).unwrap();
        ws.write_string(2, 0, "TRUE").unwrap();
        ws.write_string(3, 0, "007").unwrap();
        ws.write_string(4, 0, "text").unwrap();
        ws.write_boolean(5, 0, true).unwrap();
        ws.merge_range(6, 0, 6, 2, "12.50", &Format::new()).unwrap();
        wb.save(&source).unwrap();

        let (book, out) = read_then_write(&dir, &source);
        let flags: Vec<bool> = (0..7).map(|r| book.sheets[0].cells[&format!("{r},0")].is_text).collect();
        assert_eq!(flags, [true, false, true, false, false, false, true]);

        let xml = zip_part(&out, "xl/worksheets/sheet1.xml");
        let cell_xml = |r: &str| {
            let start = xml.find(&format!("<c r=\"{r}\"")).unwrap();
            xml[start..start + xml[start..].find("</c>").unwrap()].to_string()
        };
        for r in ["A1", "A3", "A4", "A5", "A7"] {
            assert!(cell_xml(r).contains("t=\"s\""), "{r}: {}", cell_xml(r));
        }
        assert!(cell_xml("A2").contains("<v>2603</v>") && !cell_xml("A2").contains("t="));
        assert!(cell_xml("A6").contains("t=\"b\""));

        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn roundtrip_xlsx_preserves_list_and_range_validations() {
        let dir = env::temp_dir().join(format!("patrufoi_xlsx_dv_{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        let json_path = dir.join("model.json");
        let out_path = dir.join("out.xlsx");

        let workbook = SheetWorkbook {
            title: "Validari.xlsx".to_string(),
            sheets: vec![SheetTabData {
                id: "sheet-1".to_string(),
                name: "Date".to_string(),
                cells: HashMap::from([
                    (
                        "0,5".to_string(),
                        SheetCellData {
                            raw: "Roșu".to_string(),
                            value: None,
                            style: None,
                            is_text: false,
                            save_raw: None,
                            value_changed: false,
                        },
                    ),
                    (
                        "1,5".to_string(),
                        SheetCellData {
                            raw: "Verde".to_string(),
                            value: None,
                            style: None,
                            is_text: false,
                            save_raw: None,
                            value_changed: false,
                        },
                    ),
                ]),
                col_widths: None,
                row_heights: None,
                merges: None,
                validations: Some(vec![
                    SheetDataValidation {
                        ranges: vec![SheetMergeRange {
                            start_row: 1,
                            start_col: 0,
                            end_row: 4,
                            end_col: 0,
                        }],
                        source: SheetDataValidationSource::List {
                            items: vec!["Da".to_string(), "Nu".to_string(), "În curs".to_string()],
                        },
                        strict: None,
                        allow_blank: None,
                        resolved: None,
                    },
                    SheetDataValidation {
                        ranges: vec![SheetMergeRange {
                            start_row: 1,
                            start_col: 1,
                            end_row: 4,
                            end_col: 1,
                        }],
                        source: SheetDataValidationSource::Range {
                            range_ref: "$F$1:$F$2".to_string(),
                        },
                        strict: Some(false),
                        allow_blank: None,
                        resolved: None,
                    },
                ]),
                charts: None,
                structure_edited: false,
                unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };
        fs::write(&json_path, serde_json::to_string(&workbook).unwrap()).unwrap();
        xlsx_write(json_path.to_str().unwrap(), out_path.to_str().unwrap()).unwrap();

        let read = xlsx_read(out_path.to_str().unwrap()).unwrap();
        let dvs = read.sheets[0].validations.as_ref().expect("validations");
        assert_eq!(dvs.len(), 2);
        assert_eq!(
            dvs[0].source,
            SheetDataValidationSource::List {
                items: vec!["Da".to_string(), "Nu".to_string(), "În curs".to_string()],
            }
        );
        assert_eq!(dvs[0].strict, None);
        assert_eq!(
            dvs[1].source,
            SheetDataValidationSource::Range {
                range_ref: "$F$1:$F$2".to_string(),
            }
        );
        assert_eq!(dvs[1].strict, Some(false));

        let _ = fs::remove_dir_all(&dir);
    }
}
