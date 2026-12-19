//! New and edited charts carry a workbook holding their data.

use super::common;

use std::sync::Arc;

use common::{bytes_of, deck, export, import, part};
use craft_pptx::chart::{Chart, ChartType};
use craft_pptx::{Shape, ShapeId, ShapeKind};

const BOOK: &str = "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx";

fn saved(chart: Chart) -> Vec<u8> {
    let mut p = deck();
    let shape = Shape { id: ShapeId(p.alloc_id().expect("id")), kind: ShapeKind::Chart(Box::new(chart)), ..Default::default() };
    Arc::make_mut(&mut p.slides[0]).shapes.push(shape);
    export(&p)
}

fn sheet_of(pptx: &[u8]) -> String {
    let book = bytes_of(pptx, BOOK);
    let read = craft_xlsx::Document::read(&book, &craft_xlsx::Limits::default()).expect("a readable workbook");
    assert_eq!(read.worksheets.len(), 1);
    part(&book, "xl/worksheets/sheet1.xml")
}

#[test]
fn a_new_chart_embeds_its_data() {
    let mut chart = Chart::sample(ChartType::Column);
    chart.categories = vec!["North & South".into(), "East".into()];
    chart.series.truncate(1);
    chart.series[0].name = "Sales".into();
    chart.series[0].values = vec![Some(1.5), Some(2.0)];
    let pptx = saved(chart);

    let xml = part(&pptx, "ppt/charts/chart1.xml");
    assert!(xml.ends_with(r#"<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>"#), "{xml}");
    assert!(xml.contains("<c:f>Sheet1!$A$2:$A$3</c:f>") && xml.contains("<c:f>Sheet1!$B$2:$B$3</c:f>"), "{xml}");
    let rels = part(&pptx, "ppt/charts/_rels/chart1.xml.rels");
    assert!(rels.contains("../embeddings/Microsoft_Excel_Worksheet1.xlsx") && rels.contains("relationships/package"), "{rels}");
    let sheet = sheet_of(&pptx);
    for wanted in ["North &amp; South", "East", "Sales", r#"<c r="B2" s="0"><v>1.5</v></c>"#] {
        assert!(sheet.contains(wanted), "{wanted}: {sheet}");
    }
}

#[test]
fn an_edited_chart_gets_a_workbook_of_its_new_data_and_keeps_it() {
    let p = import(&saved(Chart::sample(ChartType::Column)));
    let mut p = p;
    let ShapeKind::Chart(chart) = &mut Arc::make_mut(&mut p.slides[0]).shapes[0].kind else { panic!("a chart") };
    chart.series[0].values[0] = Some(4242.0);
    let edited = export(&p);
    assert!(sheet_of(&edited).contains("<v>4242</v>"));

    // Unchanged since it was read: the same workbook goes back.
    let again = export(&import(&edited));
    let pkg = craft_opc::Package::open(&again, &craft_pptx::LIMITS).expect("package");
    let kept = pkg.names().find(|n| n.starts_with("ppt/embeddings/")).expect("a workbook").to_string();
    assert_eq!(bytes_of(&again, &kept), bytes_of(&edited, BOOK));
}

#[test]
fn scatter_and_bubble_series_get_their_own_columns() {
    let mut chart = Chart::sample(ChartType::Bubble);
    chart.series.truncate(2);
    for (i, s) in chart.series.iter_mut().enumerate() {
        s.x_values = vec![Some(1.0 + i as f64), Some(5.0)];
        s.values = vec![Some(2.0), Some(3.0)];
        s.sizes = vec![Some(7.0), Some(8.0)];
    }
    let pptx = saved(chart);
    let xml = part(&pptx, "ppt/charts/chart1.xml");
    // x, values and sizes of the first series are columns A to C, of the second D to F.
    for range in ["$A$2:$A$3", "$B$2:$B$3", "$C$2:$C$3", "$D$2:$D$3", "$E$2:$E$3", "$F$2:$F$3"] {
        assert!(xml.contains(&format!("<c:f>Sheet1!{range}</c:f>")), "{range}: {xml}");
    }
    assert!(sheet_of(&pptx).contains(r#"<c r="D2" s="0"><v>2</v></c>"#));
}
