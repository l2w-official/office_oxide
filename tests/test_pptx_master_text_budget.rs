//! A `.pptx` layout's or master's static text copied onto each slide that
//! shows it (ECMA-376 Part 1 §19.3.1.38 `showMasterSp`) is charged to the
//! text budget like any copy; a copy that does not fit is left off that slide
//! alone, never a later slide's own text, and every rendering leaves off the
//! same copies.
//!
//! Its own file: it changes the process-wide text limit, which the other
//! `.pptx` tests read without the limit lock. The package is built in code
//! (AGENTS.md rule 4).

mod common;

use std::io::{Cursor, Write};

use common::LimitScope;
use office_oxide::limits::{max_text_chars, set_max_text_chars};
use office_oxide::{Document, DocumentFormat};

const NS: &str = r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_PML: &str = "application/vnd.openxmlformats-officedocument.presentationml.";

const MASTER_STATIC: &str = "Text that I added to the master slide";

fn text_sp(text: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

fn rels(entries: &[(String, &str, String)]) -> Vec<u8> {
    let body: String = entries
        .iter()
        .map(|(id, ty, target)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/{ty}" Target="{target}"/>"#)
        })
        .collect();
    format!(r#"<?xml version="1.0"?><Relationships xmlns="{PKG_REL}">{body}</Relationships>"#)
        .into_bytes()
}

/// A deck of one slide per entry of `own`, each a text box of that text, all
/// on one layout whose master holds the text box `MASTER_STATIC`.
fn deck(own: &[&str]) -> Vec<u8> {
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    let mut overrides = String::new();
    let mut part = |name: &str, ct: &str, data: Vec<u8>| {
        overrides
            .push_str(&format!(r#"<Override PartName="/{name}" ContentType="{CT_PML}{ct}"/>"#));
        parts.push((name.to_string(), data));
    };
    let mut ids = String::new();
    let mut pres_rels = Vec::new();
    for (i, text) in own.iter().enumerate() {
        let n = i + 1;
        ids.push_str(&format!(r#"<p:sldId id="{}" r:id="rId{n}"/>"#, 255 + n));
        pres_rels.push((format!("rId{n}"), "slide", format!("slides/slide{n}.xml")));
        part(
            &format!("ppt/slides/slide{n}.xml"),
            "slide+xml",
            format!(
                r#"<?xml version="1.0"?><p:sld {NS}><p:cSld><p:spTree>{}</p:spTree></p:cSld></p:sld>"#,
                text_sp(text)
            )
            .into_bytes(),
        );
    }
    part(
        "ppt/presentation.xml",
        "presentation.main+xml",
        format!(
            r#"<?xml version="1.0"?><p:presentation {NS}><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#
        )
        .into_bytes(),
    );
    part(
        "ppt/slideLayouts/slideLayout1.xml",
        "slideLayout+xml",
        format!(
            r#"<?xml version="1.0"?><p:sldLayout {NS}><p:cSld><p:spTree></p:spTree></p:cSld></p:sldLayout>"#
        )
        .into_bytes(),
    );
    part(
        "ppt/slideMasters/slideMaster1.xml",
        "slideMaster+xml",
        format!(
            r#"<?xml version="1.0"?><p:sldMaster {NS}><p:cSld><p:spTree>{}</p:spTree></p:cSld></p:sldMaster>"#,
            text_sp(MASTER_STATIC)
        )
        .into_bytes(),
    );
    for n in 1..=own.len() {
        parts.push((
            format!("ppt/slides/_rels/slide{n}.xml.rels"),
            rels(&[("rIdLay".into(), "slideLayout", "../slideLayouts/slideLayout1.xml".into())]),
        ));
    }
    parts.push((
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels".into(),
        rels(&[("rIdM".into(), "slideMaster", "../slideMasters/slideMaster1.xml".into())]),
    ));
    parts.push(("ppt/_rels/presentation.xml.rels".into(), rels(&pres_rels)));
    parts.push((
        "_rels/.rels".into(),
        rels(&[("rId1".into(), "officeDocument", "ppt/presentation.xml".into())]),
    ));
    parts.push((
        "[Content_Types].xml".into(),
        format!(
            r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>"#
        )
        .into_bytes(),
    ));
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let opts = zip::write::SimpleFileOptions::default();
    for (name, data) in &parts {
        zip.start_file(name.as_str(), opts).unwrap();
        zip.write_all(data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// A master copy that does not fit is left off its slide without spending
/// what is left of the budget: a later slide's own text that fits is kept,
/// and plain text, markdown and the IR leave off the same copies. Charging a
/// slide's own text and its copies together used to end the deck at the
/// first slide whose copy did not fit.
#[test]
fn test_pptx_master_copy_past_the_budget_keeps_later_slides() {
    let open = |bytes: Vec<u8>| {
        Document::from_reader(Cursor::new(bytes), DocumentFormat::Pptx).expect("open pptx")
    };
    let mut limits = LimitScope::new();
    // A copy costs its converted form, formatting included, as a shared notes
    // body does: measured on the deck read at the default limit.
    let copy_cost = {
        let ir = open(deck(&["Slide 1!!"])).to_ir();
        let elements = &ir.sections[0].elements;
        assert_eq!(elements.len(), 2, "{elements:#?}");
        serde_json::to_vec(&elements[1..]).unwrap().len()
    };
    // Three slides' own text and one copy of the master's text fit; what is
    // left after two slides' own text and that copy is less than a copy, and
    // enough for the third slide's own text.
    let own = "Slide 1!!".len() + 2;
    limits.set(max_text_chars, set_max_text_chars, 3 * own + copy_cost + copy_cost / 2);
    let doc = open(deck(&["Slide 1!!", "Slide 2!!", "Slide 3!!"]));
    let ir = doc.to_ir();
    for (name, text) in [
        ("plain_text", doc.plain_text()),
        ("to_markdown", doc.to_markdown()),
        ("ir.plain_text", ir.plain_text()),
    ] {
        for own in ["Slide 1!!", "Slide 2!!", "Slide 3!!"] {
            assert!(text.contains(own), "{name} lost {own:?}: {text:?}");
        }
        assert_eq!(text.matches(MASTER_STATIC).count(), 1, "{name}: {text:?}");
        assert!(text.find(MASTER_STATIC) < text.find("Slide 2!!"), "{name}: {text:?}");
    }
    for (name, text) in [
        ("plain_text", doc.plain_text()),
        ("to_markdown", doc.to_markdown()),
    ] {
        assert!(text.contains("set_max_text_chars"), "{name} is not marked cut: {text:?}");
    }
    assert!(ir.metadata.text_truncated);
    assert!(
        ir.metadata
            .warnings
            .iter()
            .any(|w| w.contains("set_max_text_chars")),
        "{:?}",
        ir.metadata.warnings
    );
}

/// Under a budget too small for any copy of the master's text, every slide
/// keeps its own text and no rendering carries a copy.
#[test]
fn test_pptx_master_copy_larger_than_the_budget_costs_no_slide_its_text() {
    let mut limits = LimitScope::new();
    limits.set(
        max_text_chars,
        set_max_text_chars,
        3 * "Slide 1!!".len() + MASTER_STATIC.len() + 10,
    );
    let bytes = deck(&["Slide 1!!", "Slide 2!!", "Slide 3!!"]);
    let doc = Document::from_reader(Cursor::new(bytes), DocumentFormat::Pptx).expect("open pptx");
    let ir = doc.to_ir();
    let renderings = [
        ("plain_text", doc.plain_text()),
        ("to_markdown", doc.to_markdown()),
        ("ir.plain_text", ir.plain_text()),
    ];
    for (name, text) in &renderings {
        for own in ["Slide 1!!", "Slide 2!!", "Slide 3!!"] {
            assert!(text.contains(own), "{name} lost {own:?}: {text:?}");
        }
    }
    let copies: Vec<usize> = renderings
        .iter()
        .map(|(_, text)| text.matches(MASTER_STATIC).count())
        .collect();
    assert!(copies.iter().all(|&n| n == copies[0]), "{renderings:#?}");
}
