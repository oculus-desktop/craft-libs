//! The embedded workbook of a new or edited chart, which PowerPoint opens to edit its data.

use craft_opc::{Compression, ZipOut};
use craft_xml::Writer;

use crate::chart::{Chart, ChartType};

/// Most cells one workbook holds; a chart with more data is saved without one.
const MAX_CELLS: usize = 2_000_000;
/// The columns of a worksheet.
const MAX_COLUMNS: usize = 16_384;

#[derive(Clone)]
enum Cell {
    Empty,
    Text(String),
    Number(f64),
    /// A number shown in the category format.
    Formatted(f64),
}

fn column(mut i: usize) -> String {
    let mut s = String::new();
    loop {
        s.insert(0, char::from(b'A' + (i % 26) as u8));
        if i < 26 {
            return s;
        }
        i = i / 26 - 1;
    }
}

fn number(v: Option<f64>) -> Cell {
    v.filter(|v| v.is_finite()).map_or(Cell::Empty, Cell::Number)
}

/// Lay the chart's data out on one sheet and point the returned chart's series at it: names in
/// row 1, categories (or x values) in column A, one column per series. A scatter series with x
/// values of its own gets its own x column, and a bubble series a column of sizes. `None` when
/// there is no data or too much of it.
pub(crate) fn build(c: &Chart) -> Option<(Chart, Vec<u8>)> {
    let xy = matches!(c.kind, ChartType::Scatter | ChartType::Bubble);
    let bubble = c.kind == ChartType::Bubble;
    let points = c.series.iter().map(|s| s.values.len()).max().unwrap_or(0);
    let rows = if xy { points } else { points.max(c.categories.len()) };
    let width = c.series.len().saturating_mul(if bubble { 3 } else { 2 }).saturating_add(1);
    if c.series.is_empty() || rows == 0 || width > MAX_COLUMNS || rows.saturating_mul(width) > MAX_CELLS {
        return None;
    }

    let xs_of = |s: &crate::chart::Series| -> Vec<Option<f64>> {
        if s.x_values.is_empty() { (1..=s.values.len()).map(|v| Some(v as f64)).collect() } else { s.x_values.clone() }
    };
    let mut columns: Vec<(String, Vec<Cell>)> = vec![];
    if !xy {
        let labels = (0..c.categories.len())
            .map(|i| {
                let text = c.categories.get(i).map(|t| t.trim()).unwrap_or_default();
                match (&c.category_format, text.parse::<f64>()) {
                    (Some(_), Ok(v)) if v.is_finite() => Cell::Formatted(v),
                    _ => Cell::Text(c.category_label(i)),
                }
            })
            .collect();
        columns.push((String::new(), labels));
    }

    let mut chart = c.clone();
    chart.raw = None;
    chart.kept = Default::default();
    let range = |col: usize, n: usize| format!("Sheet1!${0}$2:${0}${1}", column(col), n + 1);
    let mut shared_x: Option<(usize, Vec<Option<f64>>)> = None;
    for (s, out) in c.series.iter().zip(&mut chart.series) {
        let n = if xy { s.values.len() } else { rows };
        let x = if xy {
            let xs = xs_of(s);
            match &shared_x {
                Some((col, shared)) if *shared == xs => *col,
                _ => {
                    columns.push((String::new(), xs.iter().map(|v| number(*v)).collect()));
                    let col = columns.len() - 1;
                    shared_x = Some((col, xs));
                    col
                }
            }
        } else {
            0
        };
        columns.push((s.name.clone(), s.values.iter().map(|v| number(*v)).collect()));
        let values = columns.len() - 1;
        out.refs.name = Some(format!("Sheet1!${}$1", column(values)));
        out.refs.categories = Some(range(x, n));
        out.refs.values = Some(range(values, n));
        out.refs.sizes = None;
        if bubble {
            let sizes =
                if s.sizes.is_empty() { s.values.iter().map(|_| Cell::Number(1.0)).collect() } else { s.sizes.iter().map(|v| number(*v)).collect() };
            columns.push(("Size".to_string(), sizes));
            out.refs.sizes = Some(range(columns.len() - 1, n));
        }
    }
    let bytes = package(&columns, rows, c.category_format.as_deref(), c.date_1904)?;
    Some((chart, bytes))
}

fn sheet(columns: &[(String, Vec<Cell>)], rows: usize) -> Vec<u8> {
    let mut w = Writer::document();
    w.tag("worksheet").attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main").open();
    w.open("sheetData", &[]);
    for row in 0..=rows {
        w.tag("row").attr("r", row + 1).open();
        for (i, (name, cells)) in columns.iter().enumerate() {
            let cell = match row.checked_sub(1) {
                None if name.is_empty() => Cell::Empty,
                None => Cell::Text(name.clone()),
                Some(at) => cells.get(at).cloned().unwrap_or(Cell::Empty),
            };
            let at = format!("{}{}", column(i), row + 1);
            match cell {
                Cell::Empty => {}
                Cell::Text(t) => {
                    w.tag("c").attr("r", at).attr("t", "inlineStr").open();
                    w.open("is", &[]);
                    w.tag("t").attr("xml:space", "preserve").open();
                    w.text(&t);
                    w.close();
                    w.close();
                    w.close();
                }
                Cell::Number(v) | Cell::Formatted(v) => {
                    let style = u8::from(matches!(cell, Cell::Formatted(_)));
                    w.tag("c").attr("r", at).attr("s", style).open();
                    w.leaf("v", &[], &v.to_string());
                    w.close();
                }
            }
        }
        w.close();
    }
    w.close();
    w.close();
    w.into_bytes()
}

fn styles(format: &str) -> Vec<u8> {
    let mut w = Writer::document();
    w.tag("styleSheet").attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main").open();
    w.tag("numFmts").attr("count", 1).open();
    w.tag("numFmt").attr("numFmtId", 164).attr("formatCode", format).empty();
    w.close();
    w.raw(concat!(
        r#"<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>"#,
        r#"<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>"#,
        r#"<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>"#,
        r#"<cellXfs count="2"><xf xfId="0"/><xf numFmtId="164" xfId="0" applyNumberFormat="1"/></cellXfs>"#,
        r#"<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#,
    ));
    w.close();
    w.into_bytes()
}

fn package(columns: &[(String, Vec<Cell>)], rows: usize, format: Option<&str>, date_1904: bool) -> Option<Vec<u8>> {
    const TYPES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#;
    const ROOT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#;
    const PARTS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#;
    let workbook = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="{}"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        u8::from(date_1904)
    );
    let mut zip = ZipOut::new();
    for (name, data) in [
        ("[Content_Types].xml", TYPES.as_bytes().to_vec()),
        ("_rels/.rels", ROOT.as_bytes().to_vec()),
        ("xl/workbook.xml", workbook.into_bytes()),
        ("xl/_rels/workbook.xml.rels", PARTS.as_bytes().to_vec()),
        ("xl/styles.xml", styles(format.unwrap_or("General"))),
        ("xl/worksheets/sheet1.xml", sheet(columns, rows)),
    ] {
        zip.add(name, &data, Compression::Deflate).ok()?;
    }
    zip.finish().ok()
}
