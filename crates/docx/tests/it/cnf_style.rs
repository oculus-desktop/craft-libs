//! `w:cnfStyle` survives a save (ported from storytold/wordcraft#5013).

use std::io::{Read, Write};

pub(crate) fn docx(body: &str, styles: Option<&str>) -> Vec<u8> {
    let root = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
    let doc_rels = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#;
    let doc = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
    );
    let mut parts = vec![("_rels/.rels", root.to_string()), ("word/document.xml", doc)];
    if let Some(s) = styles {
        parts.push(("word/_rels/document.xml.rels", doc_rels.to_string()));
        parts.push((
            "word/styles.xml",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{s}</w:styles>"#),
        ));
    }
    let mut zw = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, xml) in &parts {
        zw.start_file(*name, zip::write::SimpleFileOptions::default()).unwrap();
        zw.write_all(xml.as_bytes()).unwrap();
    }
    zw.finish().unwrap().into_inner()
}

pub(crate) fn part(bytes: &[u8], name: &str) -> String {
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut s = String::new();
    z.by_name(name).unwrap().read_to_string(&mut s).unwrap();
    s
}


#[test]
fn conditional_table_flags_survive_two_saves_in_all_property_locations() {
    let styles = r#"
        <w:style w:type="character" w:styleId="RunFlags"><w:rPr><w:cnfStyle w:val="100000000000" w:firstRow="1" w:oddVBand="0"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="ParaFlags"><w:pPr><w:cnfStyle w:val="010000000000" w:lastRow="0"/></w:pPr></w:style>
    "#;
    let body = r#"
        <w:p><w:pPr><w:pStyle w:val="ParaFlags"/><w:outlineLvl w:val="2"/></w:pPr>
          <w:r><w:rPr><w:rStyle w:val="RunFlags"/><w:cnfStyle w:val="000100000000" w:lastColumn="0"/></w:rPr><w:t>flags</w:t></w:r>
        </w:p>
        <w:p><w:pPr><w:outlineLvl w:val="2"/><w:cnfStyle w:val="101010101010" w:firstRow="1" w:lastRow="0"/></w:pPr><w:r><w:t>direct flags</w:t></w:r></w:p>
        <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>
          <w:tr><w:trPr><w:cnfStyle w:val="000010000000" w:evenVBand="1"/></w:trPr>
            <w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/><w:cnfStyle w:val="000001000000" w:firstRowLastColumn="0"/></w:tcPr>
              <w:p><w:r><w:t>cell</w:t></w:r></w:p>
            </w:tc>
          </w:tr>
        </w:tbl>
    "#;
    let mut doc = craft_docx::read(&docx(body, Some(styles))).unwrap();
    let mut paragraphs = doc.body.iter().filter_map(|b| b.as_para());
    let paragraph = paragraphs.next().unwrap();
    let direct_paragraph = paragraphs.next().unwrap();
    assert_eq!(paragraph.props.cnf_style, None);
    assert_eq!(direct_paragraph.props.cnf_style.as_ref().and_then(|c| c.first_row), Some(true));
    assert_eq!(direct_paragraph.props.cnf_style.as_ref().and_then(|c| c.last_row), Some(false));
    assert_eq!(paragraph.runs[0].props.style.as_deref(), Some("RunFlags"));
    assert_eq!(paragraph.runs[0].props.cnf_style.as_ref().and_then(|c| c.last_column), Some(false));
    assert_eq!(doc.styles.get("RunFlags").unwrap().chr.cnf_style.as_ref().and_then(|c| c.first_row), Some(true));
    assert_eq!(doc.styles.get("ParaFlags").unwrap().para.cnf_style.as_ref().and_then(|c| c.last_row), Some(false));
    let table = doc.body.iter().find_map(|b| b.as_table()).unwrap();
    assert_eq!(table.rows[0].props.cnf_style.as_ref().and_then(|c| c.even_v_band), Some(true));
    assert_eq!(table.rows[0].cells[0].props.cnf_style.as_ref().and_then(|c| c.first_row_last_column), Some(false));

    let mut inherited = doc.styles.get("RunFlags").unwrap().chr.clone();
    inherited.overlay(&paragraph.runs[0].props);
    assert_eq!(inherited.cnf_style.as_ref().and_then(|c| c.first_row), Some(true));
    assert_eq!(inherited.cnf_style.as_ref().and_then(|c| c.last_column), Some(false));

    for pass in 0..2 {
        let out = craft_docx::write(&doc).unwrap();
        let style_xml = part(&out, "word/styles.xml");
        assert!(style_xml.contains(r#"w:cnfStyle w:val="100000000000" w:firstRow="1" w:oddVBand="0""#), "pass {pass}: {style_xml}");
        assert!(style_xml.contains(r#"w:cnfStyle w:val="010000000000" w:lastRow="0""#), "pass {pass}: {style_xml}");
        let document_xml = part(&out, "word/document.xml");
        let direct_ppr = document_xml
            .split("<w:p>")
            .find(|paragraph| paragraph.contains("direct flags"))
            .unwrap()
            .split_once("<w:pPr>")
            .unwrap()
            .1
            .split_once("</w:pPr>")
            .unwrap()
            .0;
        assert!(direct_ppr.find("w:outlineLvl").unwrap() < direct_ppr.find("w:cnfStyle").unwrap(), "pass {pass}: {direct_ppr}");
        assert!(direct_ppr.contains(r#"w:cnfStyle w:val="101010101010" w:firstRow="1" w:lastRow="0""#), "pass {pass}: {direct_ppr}");
        for flag in [
            r#"w:cnfStyle w:val="000100000000" w:lastColumn="0""#,
            r#"w:cnfStyle w:val="000010000000" w:evenVBand="1""#,
            r#"w:cnfStyle w:val="000001000000" w:firstRowLastColumn="0""#,
        ] {
            assert!(document_xml.contains(flag), "pass {pass}: missing {flag} in {document_xml}");
        }
        doc = craft_docx::read(&out).unwrap();
        let direct_paragraph = doc.body.iter().filter_map(|b| b.as_para()).nth(1).unwrap();
        assert_eq!(direct_paragraph.props.cnf_style.as_ref().and_then(|c| c.first_row), Some(true), "pass {pass}");
        assert_eq!(direct_paragraph.props.cnf_style.as_ref().and_then(|c| c.last_row), Some(false), "pass {pass}");
    }
}
