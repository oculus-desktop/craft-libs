//! A picture bullet (`w:numPicBullet` / `w:lvlPicBulletId`, ECMA-376 §17.9.20/§17.9.10) and its
//! image survive a save.

use std::io::{Read, Write};

fn docx() -> Vec<u8> {
    const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml""#;
    let rels = |list: &str| {
        format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{list}</Relationships>"#
        )
    };
    let rel = |id: &str, kind: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#)
    };
    let parts = [
        ("_rels/.rels", rels(&rel("rId1", "officeDocument", "word/document.xml"))),
        ("word/_rels/document.xml.rels", rels(&rel("rId1", "numbering", "numbering.xml"))),
        ("word/_rels/numbering.xml.rels", rels(&rel("rId7", "image", "media/bullet.png"))),
        (
            "word/document.xml",
            format!(
                r#"<w:document {W}><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>item</w:t></w:r></w:p></w:body></w:document>"#
            ),
        ),
        (
            "word/numbering.xml",
            format!(
                r#"<w:numbering {W}><w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape id="b" style="width:9pt;height:9pt"><v:imagedata r:id="rId7"/></v:shape></w:pict></w:numPicBullet><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlPicBulletId w:val="0"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ),
        ),
        ("word/media/bullet.png", "\u{89}PNG\r\n".to_string()),
    ];
    let mut zw = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, body) in &parts {
        zw.start_file(*name, zip::write::SimpleFileOptions::default()).unwrap();
        zw.write_all(body.as_bytes()).unwrap();
    }
    zw.finish().unwrap().into_inner()
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut s = String::new();
    z.by_name(name).unwrap().read_to_string(&mut s).unwrap();
    s
}

#[test]
fn picture_bullets_survive_two_saves() {
    let mut doc = craft_docx::read(&docx()).unwrap();
    for pass in 0..2 {
        let out = craft_docx::write(&doc).unwrap();
        let xml = part(&out, "word/numbering.xml");
        assert!(xml.contains(r#"<w:numPicBullet w:numPicBulletId="0"><w:pict>"#), "pass {pass}: {xml}");
        assert!(xml.contains(r#"<w:lvlPicBulletId w:val="0"/>"#), "pass {pass}: {xml}");
        assert!(xml.find("w:numPicBullet").unwrap() < xml.find("w:abstractNum").unwrap(), "pass {pass}: {xml}");
        let rels = part(&out, "word/_rels/numbering.xml.rels");
        let id = rels.split("Id=\"").nth(1).unwrap().split('"').next().unwrap();
        assert!(rels.contains("Target=\"media/bullet.png\""), "pass {pass}: {rels}");
        assert!(xml.contains(&format!(r#"<v:imagedata r:id="{id}"/>"#)), "pass {pass}: {xml} {rels}");
        doc = craft_docx::read(&out).unwrap();
    }
}
