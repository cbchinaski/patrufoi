//! Tipurile și opțiunile graficelor din .xlsx: ce citim din `chartN.xml` și cum îl scriem la loc.

use crate::xlsx_ops::SheetChart;
use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader as XmlReader;
use rust_xlsxwriter::{Chart, ChartDataLabel, ChartEmptyCells, ChartLegendPosition, ChartSeries, ChartType};
use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ChartOptions {
    /// `"bar"` = bare orizontale; lipsă = coloane.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bar_dir: Option<String>,
    /// `"stacked"` / `"percentStacked"`; lipsă = alăturat.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub grouping: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub legend: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub show_values: Option<bool>,
    /// Fără titlu scris: Excel pune singur numele seriei.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub auto_title: Option<bool>,
    /// Celulele goale la linie și XY: `"zero"` sau `"span"` (unite); lipsă = întrerupere.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub blanks_as: Option<String>,
    /// Desenează și datele din rândurile și coloanele ascunse (`plotVisOnly="0"`).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub plot_hidden: Option<bool>,
}

/// Rândul și coloana ultimei celule din Excel: marchează un „Puncte XY” fără valori X.
const NO_X_ROW: u32 = 1_048_575;
const NO_X_COL: u16 = 16_383;
const NO_X_REF: &str = "$XFD$1048576";

fn val_attr(e: &BytesStart) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == "val")
        .map(|a| a.value.to_string())
}

/// Opțiunile graficului și dacă titlul e legat de o celulă.
/// `None` = graficul are ceva fără echivalent și rămâne „nesuportat” (nu îl simplificăm).
pub fn read_options(xml: &str, kind: &str, series_count: usize) -> Option<(ChartOptions, bool)> {
    let mut reader = XmlReader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut path: Vec<String> = Vec::new();

    let mut bar_dir = String::new();
    let mut grouping = String::new();
    let mut scatter_style = String::new();
    let mut blanks_as = String::new();
    let mut plot_hidden = false;
    let mut legend: Option<String> = None;
    let mut show_values = false;
    let mut has_title = false;
    let mut title_has_tx = false;
    let mut title_linked = false;
    let mut auto_title_deleted = false;
    let mut series_total = 0usize;
    let mut series_without_line = 0usize;
    let mut cur_line_hidden = false;
    let mut x_refs: Vec<String> = Vec::new();
    let mut cur_x = String::new();

    loop {
        let event = reader.read_event().ok()?;
        let (element, is_empty) = match &event {
            Event::Start(e) => (Some(e), false),
            Event::Empty(e) => (Some(e), true),
            Event::Text(t) => {
                let in_x = path.iter().any(|p| p == "xVal") && path.last().is_some_and(|p| p == "f");
                if in_x {
                    cur_x = t.to_string();
                }
                (None, false)
            }
            Event::End(e) => {
                if e.name().local_name().as_ref() == "ser" {
                    series_total += 1;
                    if cur_line_hidden {
                        series_without_line += 1;
                    }
                    x_refs.push(std::mem::take(&mut cur_x));
                }
                path.pop();
                (None, false)
            }
            Event::Eof => break,
            _ => (None, false),
        };
        let Some(e) = element else { continue };
        let name = e.name().local_name().as_ref().to_string();
        let parent = path.last().map(String::as_str).unwrap_or("");
        let inside = |tag: &str| path.iter().any(|p| p == tag);
        let in_chart_title = path.windows(2).any(|w| w[0] == "chart" && w[1] == "title");

        match name.as_str() {
            "barDir" => bar_dir = val_attr(e).unwrap_or_default(),
            "grouping" if inside("plotArea") => grouping = val_attr(e).unwrap_or_default(),
            "scatterStyle" => scatter_style = val_attr(e).unwrap_or_default(),
            "dispBlanksAs" => blanks_as = val_attr(e).unwrap_or_else(|| "zero".to_string()),
            "plotVisOnly" => plot_hidden = val_attr(e).is_some_and(|v| v == "0" || v == "false"),
            "ser" => cur_line_hidden = false,
            "noFill" if path.ends_with(&["ser".into(), "spPr".into(), "ln".into()]) => {
                cur_line_hidden = true
            }
            "showVal" if inside("dLbls") => {
                show_values |= val_attr(e).is_none_or(|v| v == "1" || v == "true")
            }
            "title" if parent == "chart" => has_title = true,
            "tx" if parent == "title" && in_chart_title => title_has_tx = true,
            "strRef" if in_chart_title => title_linked = true,
            "autoTitleDeleted" => {
                auto_title_deleted = val_attr(e).is_none_or(|v| v == "1" || v == "true")
            }
            "legend" if parent == "chart" => legend = Some("right".to_string()),
            "legendPos" if parent == "legend" => {
                legend = Some(
                    match val_attr(e).as_deref() {
                        Some("b") => "bottom",
                        Some("t") => "top",
                        Some("l") => "left",
                        _ => "right",
                    }
                    .to_string(),
                )
            }
            _ => {}
        }
        if !is_empty {
            path.push(name);
        }
    }

    // O serie fără interval de valori (numere scrise direct în grafic) s-ar pierde.
    if series_total != series_count {
        return None;
    }
    let stacked = matches!(grouping.as_str(), "stacked" | "percentStacked");
    if kind == "line" && stacked {
        return None;
    }
    if kind == "scatter" {
        if scatter_style != "marker" && series_without_line != series_total {
            return None;
        }
        if x_refs.windows(2).any(|w| w[0] != w[1]) {
            return None;
        }
    }

    let round = matches!(kind, "pie" | "doughnut");
    let auto_title = (!has_title || !title_has_tx)
        && !auto_title_deleted
        && (has_title || series_count == 1 || kind == "pie");
    let options = ChartOptions {
        bar_dir: (kind == "bar" && bar_dir == "bar").then(|| "bar".to_string()),
        grouping: (matches!(kind, "bar" | "area") && stacked).then_some(grouping),
        legend: Some(legend.unwrap_or_else(|| "none".to_string())),
        show_values: (show_values || !round).then_some(show_values),
        auto_title: auto_title.then_some(true),
        // La coloane, bare și arie nu se vede nicio diferență.
        blanks_as: (matches!(kind, "line" | "scatter") && matches!(blanks_as.as_str(), "zero" | "span"))
            .then_some(blanks_as),
        plot_hidden: plot_hidden.then_some(true),
    };
    Some((options, title_linked))
}

fn chart_type(chart: &SheetChart) -> ChartType {
    let grouping = chart.options.grouping.as_deref().unwrap_or("clustered");
    let horizontal = chart.options.bar_dir.as_deref() == Some("bar");
    match chart.kind.as_str() {
        "line" => ChartType::Line,
        "pie" => ChartType::Pie,
        "doughnut" => ChartType::Doughnut,
        "scatter" => ChartType::Scatter,
        "area" => match grouping {
            "stacked" => ChartType::AreaStacked,
            "percentStacked" => ChartType::AreaPercentStacked,
            _ => ChartType::Area,
        },
        _ => match (horizontal, grouping) {
            (false, "stacked") => ChartType::ColumnStacked,
            (false, "percentStacked") => ChartType::ColumnPercentStacked,
            (false, _) => ChartType::Column,
            (true, "stacked") => ChartType::BarStacked,
            (true, "percentStacked") => ChartType::BarPercentStacked,
            (true, _) => ChartType::Bar,
        },
    }
}

/// Graficul gol, cu tip, dimensiuni, titlu și legendă; seriile le adaugă apelantul.
pub fn new_chart(data: &SheetChart) -> Chart {
    let mut chart = Chart::new(chart_type(data));
    chart.set_width(data.width_px.clamp(240, 1200));
    chart.set_height(data.height_px.clamp(160, 800));
    if !data.title.trim().is_empty() {
        chart.title().set_name(&data.title);
    } else if data.options.auto_title != Some(true) {
        chart.title().set_hidden();
    }
    // Aceleași valori implicite ca `effectiveLegend` din aplicație.
    let legend = data.options.legend.as_deref().unwrap_or(
        if matches!(data.kind.as_str(), "pie" | "doughnut") {
            "right"
        } else if data.series.len() >= 2 {
            "top"
        } else {
            "none"
        },
    );
    let position = match legend {
        "none" => None,
        "bottom" => Some(ChartLegendPosition::Bottom),
        "top" => Some(ChartLegendPosition::Top),
        "left" => Some(ChartLegendPosition::Left),
        _ => Some(ChartLegendPosition::Right),
    };
    match data.options.blanks_as.as_deref() {
        Some("zero") => {
            chart.show_empty_cells_as(ChartEmptyCells::Zero);
        }
        Some("span") => {
            chart.show_empty_cells_as(ChartEmptyCells::Connected);
        }
        _ => {}
    }
    if data.options.plot_hidden == Some(true) {
        chart.show_hidden_data();
    }
    match position {
        Some(p) => chart.legend().set_position(p),
        None => chart.legend().set_hidden(),
    };
    chart
}

pub fn style_series(series: &mut ChartSeries, data: &SheetChart) {
    // Aceeași regulă ca `effectiveShowValues` din aplicație.
    let show = data.options.show_values.unwrap_or_else(|| {
        let points = data
            .series
            .iter()
            .map(|s| {
                let r = &s.values_ref;
                (r.max_row - r.min_row + 1) as usize * (r.max_col - r.min_col + 1) as usize
            })
            .max()
            .unwrap_or(0);
        matches!(data.kind.as_str(), "bar" | "line") && points * data.series.len() <= 14
    });
    if show {
        series.set_data_label(ChartDataLabel::new().show_value());
    }
}

/// Biblioteca cere valori X la „Puncte XY”; punem un reper, scos apoi din XML.
pub fn set_missing_x(series: &mut ChartSeries, sheet: &str) {
    series.set_categories((sheet, NO_X_ROW, NO_X_COL, NO_X_ROW, NO_X_COL));
}

pub fn strip_missing_x(data: Vec<u8>) -> Vec<u8> {
    let Ok(mut xml) = String::from_utf8(data.clone()) else {
        return data;
    };
    let mut from = 0;
    while let Some(start) = xml[from..].find("<c:xVal>").map(|i| i + from) {
        let Some(end) = xml[start..].find("</c:xVal>").map(|i| i + start + "</c:xVal>".len()) else {
            break;
        };
        if xml[start..end].contains(NO_X_REF) {
            xml.replace_range(start..end, "");
            from = start;
        } else {
            from = end;
        }
    }
    xml.into_bytes()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xlsx_ops::{
        xlsx_read, xlsx_write, SheetCellData, SheetCellRangeRef, SheetChartAnchor, SheetChartSeries,
        SheetTabData, SheetWorkbook,
    };
    use std::fs;
    use std::io::{Read as _, Write as _};
    use std::path::{Path, PathBuf};
    use zip::write::SimpleFileOptions;
    use zip::{ZipArchive, ZipWriter};

    fn column(col: u16, from: u32, to: u32) -> SheetCellRangeRef {
        SheetCellRangeRef {
            sheet: "Date".to_string(),
            min_row: from,
            max_row: to,
            min_col: col,
            max_col: col,
        }
    }

    fn chart(kind: &str, options: ChartOptions) -> SheetChart {
        SheetChart {
            id: "c".to_string(),
            kind: kind.to_string(),
            title: "Titlu".to_string(),
            anchor: SheetChartAnchor { row: 0, col: 5 },
            width_px: 480,
            height_px: 288,
            fixed_size: false,
            categories_ref: Some(column(0, 1, 3)),
            series: vec![
                SheetChartSeries { name_ref: Some(column(1, 0, 0)), values_ref: column(1, 1, 3) },
                SheetChartSeries { name_ref: Some(column(2, 0, 0)), values_ref: column(2, 1, 3) },
            ],
            options,
        }
    }

    fn options(bar_dir: Option<&str>, grouping: Option<&str>, legend: &str, values: bool) -> ChartOptions {
        ChartOptions {
            bar_dir: bar_dir.map(str::to_string),
            grouping: grouping.map(str::to_string),
            legend: Some(legend.to_string()),
            show_values: Some(values),
            auto_title: None,
            blanks_as: None,
            plot_hidden: None,
        }
    }

    fn write(name: &str, charts: Vec<SheetChart>) -> PathBuf {
        let dir = std::env::temp_dir().join(format!("patrufoi_charts_{name}_{}", std::process::id()));
        fs::create_dir_all(&dir).unwrap();
        let mut cells = std::collections::HashMap::new();
        for (r, row) in [["Luna", "A", "B"], ["Ian", "3", "-2"], ["Feb", "", "4"], ["Mar", "5", "6"]]
            .iter()
            .enumerate()
        {
            for (c, raw) in row.iter().enumerate() {
                cells.insert(
                    format!("{r},{c}"),
                    SheetCellData { raw: raw.to_string(), value: None, style: None, is_text: false, save_raw: None, value_changed: false },
                );
            }
        }
        let workbook = SheetWorkbook {
            title: "Date".to_string(),
            sheets: vec![SheetTabData {
                id: "s".to_string(),
                name: "Date".to_string(),
                row_heights: Default::default(),
                cells,
                col_widths: None,
                merges: None,
                validations: None,
                charts: Some(charts),
                structure_edited: false, unreadable: false,
                hidden: Default::default(),
            }],
            unsupported_chart_count: None,
        };
        let json = dir.join("in.json");
        let xlsx = dir.join("out.xlsx");
        fs::write(&json, serde_json::to_string(&workbook).unwrap()).unwrap();
        xlsx_write(json.to_str().unwrap(), xlsx.to_str().unwrap()).unwrap();
        xlsx
    }

    fn part(path: &Path, name: &str) -> String {
        let mut archive = ZipArchive::new(fs::File::open(path).unwrap()).unwrap();
        let mut out = String::new();
        archive.by_name(name).unwrap().read_to_string(&mut out).unwrap();
        out
    }

    fn cleanup(path: &Path) {
        let _ = fs::remove_dir_all(path.parent().unwrap());
    }

    fn read_back(path: &Path) -> (Vec<SheetChart>, usize) {
        let workbook = xlsx_read(path.to_str().unwrap()).unwrap();
        (
            workbook.sheets[0].charts.clone().unwrap_or_default(),
            workbook.unsupported_chart_count.unwrap_or(0),
        )
    }

    /// Copiază fișierul, cu `chart1.xml` modificat.
    fn patched(path: &Path, change: impl Fn(String) -> String) -> PathBuf {
        let out = path.with_file_name("patched.xlsx");
        let mut archive = ZipArchive::new(fs::File::open(path).unwrap()).unwrap();
        let mut writer = ZipWriter::new(fs::File::create(&out).unwrap());
        for i in 0..archive.len() {
            let mut entry = archive.by_index(i).unwrap();
            let name = entry.name().unwrap().into_owned();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            if name == "xl/charts/chart1.xml" {
                let before = String::from_utf8(data).unwrap();
                let after = change(before.clone());
                assert_ne!(before, after, "modificarea nu s-a aplicat");
                data = after.into_bytes();
            }
            writer.start_file(&name, SimpleFileOptions::default()).unwrap();
            writer.write_all(&data).unwrap();
        }
        writer.finish().unwrap();
        out
    }

    #[test]
    fn every_kind_and_grouping_survives_a_round_trip() {
        let cases: [(&str, Option<&str>, Option<&str>, &str); 14] = [
            ("bar", None, None, "<c:barDir val=\"col\"/>"),
            ("bar", None, Some("stacked"), "<c:grouping val=\"stacked\"/>"),
            ("bar", None, Some("percentStacked"), "<c:grouping val=\"percentStacked\"/>"),
            ("bar", Some("bar"), None, "<c:barDir val=\"bar\"/>"),
            ("bar", Some("bar"), Some("stacked"), "<c:grouping val=\"stacked\"/>"),
            ("bar", Some("bar"), Some("percentStacked"), "<c:grouping val=\"percentStacked\"/>"),
            ("line", None, None, "<c:lineChart>"),
            ("area", None, None, "<c:areaChart>"),
            ("area", None, Some("stacked"), "<c:grouping val=\"stacked\"/>"),
            ("area", None, Some("percentStacked"), "<c:grouping val=\"percentStacked\"/>"),
            ("pie", None, None, "<c:pieChart>"),
            ("doughnut", None, None, "<c:doughnutChart>"),
            ("scatter", None, None, "<c:xVal>"),
            ("scatter", None, None, "<c:scatterChart>"),
        ];
        for (i, (kind, bar_dir, grouping, marker)) in cases.iter().enumerate() {
            let legend = ["right", "bottom", "top", "left", "none"][i % 5];
            let values = i % 2 == 0;
            let sent = options(*bar_dir, *grouping, legend, values);
            let path = write("kinds", vec![chart(kind, sent.clone())]);
            let xml = part(&path, "xl/charts/chart1.xml");
            assert!(xml.contains(marker), "{kind} {grouping:?}: lipsește {marker}");
            assert_eq!(xml.matches("<c:ser>").count(), 2, "{kind}");
            assert_eq!(xml.contains("<c:showVal val=\"1\"/>"), values, "{kind} {values}");
            assert_eq!(xml.contains("<c:legend>"), legend != "none", "{kind} {legend}");

            let (charts, unsupported) = read_back(&path);
            assert_eq!(unsupported, 0, "{kind} {grouping:?}");
            assert_eq!(charts[0].kind, *kind);
            let mut expected = sent;
            // La plăcintă și inel, lipsa etichetelor rămâne „implicit”.
            if matches!(*kind, "pie" | "doughnut") && !values {
                expected.show_values = None;
            }
            assert_eq!(charts[0].options, expected, "{kind} {grouping:?}");
            assert_eq!(charts[0].title, "Titlu");
            assert_eq!(charts[0].categories_ref, Some(column(0, 1, 3)), "{kind}");
            assert_eq!(charts[0].series, chart(kind, ChartOptions::default()).series, "{kind}");
            cleanup(&path);
        }
    }

    #[test]
    fn a_chart_from_an_older_autosave_is_written_as_it_looked() {
        let path = write("legacy", vec![chart("bar", ChartOptions::default())]);
        let xml = part(&path, "xl/charts/chart1.xml");
        assert!(xml.contains("<c:barDir val=\"col\"/>"));
        assert!(xml.contains("<c:legendPos val=\"t\"/>"));
        assert!(xml.contains("<c:showVal val=\"1\"/>"));
        cleanup(&path);
    }

    #[test]
    fn scatter_without_x_values_has_no_x_range() {
        let mut data = chart("scatter", ChartOptions::default());
        data.categories_ref = None;
        let path = write("nox", vec![data]);
        let xml = part(&path, "xl/charts/chart1.xml");
        assert!(xml.contains("<c:yVal>") && !xml.contains("<c:xVal>"));
        let (charts, unsupported) = read_back(&path);
        assert_eq!((charts.len(), unsupported), (1, 0));
        assert_eq!(charts[0].categories_ref, None);
        cleanup(&path);
    }

    #[test]
    fn missing_title_and_empty_title_are_kept_apart() {
        let mut hidden = chart("bar", ChartOptions::default());
        hidden.title = String::new();
        let mut automatic = hidden.clone();
        automatic.series.truncate(1);
        automatic.options.auto_title = Some(true);
        let path = write("titles", vec![hidden, automatic]);
        assert!(part(&path, "xl/charts/chart1.xml").contains("<c:autoTitleDeleted val=\"1\"/>"));
        assert!(!part(&path, "xl/charts/chart2.xml").contains("autoTitleDeleted"));
        let (charts, _) = read_back(&path);
        assert_eq!((charts[0].title.as_str(), charts[0].options.auto_title), ("", None));
        assert_eq!((charts[1].title.as_str(), charts[1].options.auto_title), ("", Some(true)));
        cleanup(&path);
    }

    #[test]
    fn blanks_as_zero_or_connected_survive_a_round_trip() {
        for (kind, mode, kept) in
            [("line", "zero", true), ("line", "span", true), ("scatter", "zero", true), ("bar", "zero", false)]
        {
            let mut data = chart(kind, ChartOptions::default());
            data.options.blanks_as = Some(mode.to_string());
            let path = write("blanks", vec![data]);
            assert!(part(&path, "xl/charts/chart1.xml").contains(&format!("<c:dispBlanksAs val=\"{mode}\"/>")));
            let (charts, _) = read_back(&path);
            assert_eq!(charts[0].options.blanks_as.as_deref(), kept.then_some(mode), "{kind}");
            cleanup(&path);
        }
    }

    #[test]
    fn plotting_hidden_cells_survives_a_round_trip() {
        for on in [None, Some(true)] {
            let mut data = chart("bar", ChartOptions::default());
            data.options.plot_hidden = on;
            let path = write("plot_hidden", vec![data]);
            assert_eq!(read_back(&path).0[0].options.plot_hidden, on);
            cleanup(&path);
        }
    }

    #[test]
    fn a_missing_plot_flag_depends_on_the_excel_that_wrote_the_file() {
        let path = write("plot_missing", vec![chart("bar", ChartOptions::default())]);
        let bare = patched(&path, |xml| xml.replace("<c:plotVisOnly val=\"1\"/>", ""));
        assert_eq!(read_back(&bare).0[0].options.plot_hidden, Some(true));
        let newer = bare.with_file_name("newer.xlsx");
        let mut archive = ZipArchive::new(fs::File::open(&bare).unwrap()).unwrap();
        let mut writer = ZipWriter::new(fs::File::create(&newer).unwrap());
        for i in 0..archive.len() {
            let mut entry = archive.by_index(i).unwrap();
            let name = entry.name().unwrap().into_owned();
            let mut data = String::new();
            entry.read_to_string(&mut data).unwrap();
            let data = data.replace("<AppVersion>12.0000", "<AppVersion>16.0300").replace("lastEdited=\"4\"", "lastEdited=\"7\"");
            writer.start_file(&name, SimpleFileOptions::default()).unwrap();
            writer.write_all(data.as_bytes()).unwrap();
        }
        writer.finish().unwrap();
        assert_eq!(read_back(&newer).0[0].options.plot_hidden, None);
        cleanup(&path);
    }

    #[test]
    fn variants_without_an_equivalent_are_counted_not_simplified() {
        let check = |name: &str, kind: &str, change: &dyn Fn(String) -> String| {
            let path = write(name, vec![chart(kind, ChartOptions::default())]);
            let (charts, unsupported) = read_back(&patched(&path, change));
            assert_eq!((charts.len(), unsupported), (0, 1), "{name}");
            cleanup(&path);
        };
        check("radar", "line", &|x| x.replace("c:lineChart>", "c:radarChart>"));
        check("threed", "bar", &|x| x.replace("c:barChart>", "c:bar3DChart>"));
        check("combo", "bar", &|x| x.replace("</c:barChart>", "</c:barChart><c:lineChart></c:lineChart>"));
        check("secondary", "bar", &|x| x.replace("</c:barChart>", "</c:barChart><c:barChart></c:barChart>"));
        check("stackedline", "line", &|x| {
            x.replace("<c:grouping val=\"standard\"/>", "<c:grouping val=\"stacked\"/>")
        });
        check("scatterlines", "scatter", &|x| x.replace("<a:noFill/>", ""));
        check("literal", "bar", &|x| x.replacen("<c:val>", "<c:other>", 1).replacen("</c:val>", "</c:other>", 1));
    }
}
