//! A drop cap's framed paragraph keeps with the paragraph it starts.

use super::cnf_style::{docx, part};

#[test]
fn a_drop_cap_frame_is_written_with_keep_next() {
    let body = r#"<w:p><w:pPr><w:keepNext/><w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/></w:pPr><w:r><w:rPr><w:sz w:val="117"/></w:rPr><w:t>T</w:t></w:r></w:p><w:p><w:r><w:t>he rest of the paragraph.</w:t></w:r></w:p>"#;
    let mut doc = craft_docx::read(&docx(body, None)).unwrap();
    for pass in 0..2 {
        let out = craft_docx::write(&doc).unwrap();
        let xml = part(&out, "word/document.xml");
        let frame = xml.split("</w:p>").next().unwrap();
        assert!(frame.contains("w:framePr") && frame.contains("<w:keepNext/>"), "pass {pass}: {frame}");
        assert_eq!(xml.matches("w:keepNext").count(), 1, "pass {pass}: {xml}");
        doc = craft_docx::read(&out).unwrap();
    }
}
