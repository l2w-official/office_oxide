//! A `.pptx` layout's or master's static text copied onto each slide that
//! shows it (ECMA-376 Part 1 §19.3.1.38 `showMasterSp`) is charged to the
//! text budget like any copy, after every slide's own text: a copy, fitting
//! or not, never costs a slide its own text, one that does not fit is left
//! off that slide alone, and every rendering keeps the same slides and
//! copies. Markdown is held to the budget at its own size too, and the IR
//! charges every copy it holds to one budget.
//!
//! Its own file: it changes the process-wide text limit, which the other
//! `.pptx` tests read without the limit lock. The package is built in code
//! (AGENTS.md rule 4).

mod common;

use std::io::{Cursor, Write};

use common::LimitScope;
use office_oxide::limits::{max_text_chars, set_max_text_chars};
use office_oxide::{Document, DocumentFormat};

fn open(bytes: Vec<u8>) -> Document {
    Document::from_reader(Cursor::new(bytes), DocumentFormat::Pptx).expect("open pptx")
}

/// What a copy of the master's text costs the budget: its converted form,
/// formatting included, as a shared notes body is charged, measured on the
/// deck read at the default limit.
fn master_copy_cost() -> usize {
    let ir = open(deck(&["Slide 1!!"])).to_ir();
    let elements = &ir.sections[0].elements;
    assert_eq!(elements.len(), 2, "{elements:#?}");
    serde_json::to_vec(&elements[1..]).unwrap().len()
}

/// The characters of `text` other than the truncation notice's line.
fn chars_but_notice(text: &str) -> usize {
    text.lines()
        .filter(|line| !line.contains("set_max_text_chars"))
        .map(|line| line.chars().count() + 1)
        .sum()
}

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
    let slides: Vec<String> = own.iter().map(|text| text_sp(text)).collect();
    deck_of(&slides, None)
}

/// As [`deck`], with each slide's shape tree given whole, and every slide
/// related to one shared notes part holding `notes` when there is one.
fn deck_of(slides: &[String], notes: Option<&str>) -> Vec<u8> {
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    let mut overrides = String::new();
    let mut part = |name: &str, ct: &str, data: Vec<u8>| {
        overrides
            .push_str(&format!(r#"<Override PartName="/{name}" ContentType="{CT_PML}{ct}"/>"#));
        parts.push((name.to_string(), data));
    };
    let mut ids = String::new();
    let mut pres_rels = Vec::new();
    for (i, tree) in slides.iter().enumerate() {
        let n = i + 1;
        ids.push_str(&format!(r#"<p:sldId id="{}" r:id="rId{n}"/>"#, 255 + n));
        pres_rels.push((format!("rId{n}"), "slide", format!("slides/slide{n}.xml")));
        part(
            &format!("ppt/slides/slide{n}.xml"),
            "slide+xml",
            format!(
                r#"<?xml version="1.0"?><p:sld {NS}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld></p:sld>"#
            )
            .into_bytes(),
        );
    }
    if let Some(notes) = notes {
        part(
            "ppt/notesSlides/notesSlide1.xml",
            "notesSlide+xml",
            format!(
                r#"<?xml version="1.0"?><p:notes {NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{notes}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"#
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
    for n in 1..=slides.len() {
        let mut slide_rels =
            vec![("rIdLay".into(), "slideLayout", "../slideLayouts/slideLayout1.xml".into())];
        if notes.is_some() {
            slide_rels.push(("rIdN".into(), "notesSlide", "../notesSlides/notesSlide1.xml".into()));
        }
        parts.push((format!("ppt/slides/_rels/slide{n}.xml.rels"), rels(&slide_rels)));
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
    let mut limits = LimitScope::new();
    let copy_cost = master_copy_cost();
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

/// Markdown is held to the budget at its own rendered size: a slide whose
/// plain text fits but whose Markdown (escapes, emphasis markers) does not
/// is cut, and the output says so. Deciding the slides on plain text alone
/// let Markdown run to several times the limit with no notice.
#[test]
fn test_pptx_markdown_past_the_budget_is_cut_with_a_notice() {
    let mut limits = LimitScope::new();
    // One slide of 1,000 asterisks: 1,002 characters of plain text, each
    // asterisk escaped in Markdown.
    let stars = deck(&[&"*".repeat(1_000)]);
    // 300 pairs of a plain run and a bold one: each bold run is wrapped in
    // emphasis markers in Markdown.
    let runs: String = (0..300)
        .map(|_| r#"<a:r><a:t>x</a:t></a:r><a:r><a:rPr b="1"/><a:t>*</a:t></a:r>"#)
        .collect();
    let bold = deck_of(
        &[format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p>{runs}</a:p></p:txBody></p:sp>"#
        )],
        None,
    );
    for (name, bytes, limit) in [("asterisks", stars, 1_100), ("bold runs", bold, 700)] {
        limits.set(max_text_chars, set_max_text_chars, limit);
        let doc = open(bytes);
        assert!(doc.plain_text().chars().count() <= limit, "{name}: plain text is over");
        let md = doc.to_markdown();
        assert!(
            chars_but_notice(&md) <= limit,
            "{name}: markdown of {} characters under a {limit} budget",
            md.chars().count()
        );
        assert!(md.contains("set_max_text_chars"), "{name}: markdown not marked cut: {md:?}");
    }
}

/// A copy that fits is charged only after every slide's own text, so it
/// never takes a later slide's own text off the budget: under a budget that
/// holds both slides' own text but not a copy as well, no rendering keeps a
/// copy and every one keeps the second slide.
#[test]
fn test_pptx_master_copy_that_fits_never_costs_a_later_slide_its_text() {
    let mut limits = LimitScope::new();
    let copy_cost = master_copy_cost();
    let second = "b".repeat(100);
    // The first slide's own text and one copy fit, with 50 characters to
    // spare: less than the second slide's own text.
    limits.set(max_text_chars, set_max_text_chars, ("S1".len() + 2) + copy_cost + 50);
    let doc = open(deck(&["S1", &second]));
    let ir = doc.to_ir();
    let renderings = [
        ("plain_text", doc.plain_text()),
        ("to_markdown", doc.to_markdown()),
        ("ir.plain_text", ir.plain_text()),
    ];
    for (name, text) in &renderings {
        assert!(text.contains("S1"), "{name} lost the first slide: {text:?}");
        assert!(text.contains(&second), "{name} lost the second slide: {text:?}");
        assert_eq!(text.matches(MASTER_STATIC).count(), 0, "{name}: {text:?}");
    }
    assert!(renderings[0].1.contains("set_max_text_chars"));
    assert!(renderings[1].1.contains("set_max_text_chars"));
    assert!(ir.metadata.text_truncated);
}

/// The IR carries the slides plain text and Markdown keep: a slide whose own
/// text the budget cuts is cut from the IR too, which says so.
#[test]
fn test_pptx_ir_cuts_the_slides_plain_text_cuts() {
    let mut limits = LimitScope::new();
    let own = ["a".repeat(10), "b".repeat(10), "c".repeat(100)];
    // Two slides' own text fit and the third's does not; no copy of the
    // master's text fits.
    limits.set(max_text_chars, set_max_text_chars, 2 * (10 + 2) + 50);
    let doc = open(deck(&[&own[0], &own[1], &own[2]]));
    let ir = doc.to_ir();
    let renderings = [
        ("plain_text", doc.plain_text()),
        ("to_markdown", doc.to_markdown()),
        ("ir.plain_text", ir.plain_text()),
    ];
    for (name, text) in &renderings {
        assert!(text.contains(&own[0]) && text.contains(&own[1]), "{name}: {text:?}");
        assert!(!text.contains(&own[2]), "{name} kept the slide cut: {text:?}");
    }
    assert_eq!(ir.sections.len(), 2, "{:#?}", ir.sections);
    assert!(ir.metadata.text_truncated);
}

/// Every copy in the IR — layout and master text, shared notes — is charged
/// to one budget: their converted size together stays within the limit.
#[test]
fn test_pptx_ir_copies_share_one_budget() {
    let mut limits = LimitScope::new();
    let copy_cost = master_copy_cost();
    let notes = "n".repeat(50);
    // Both slides' own text in plain text, each with its notes, and both
    // copies of the master's text.
    let own = ("S1".len() + 2) + "\n\n[Notes]\n".len() + notes.len();
    let limit = 2 * own + 2 * copy_cost;
    limits.set(max_text_chars, set_max_text_chars, limit);
    let doc = open(deck_of(&[text_sp("S1"), text_sp("S2")], Some(&notes)));
    let ir = doc.to_ir();
    let copied: usize = ir
        .sections
        .iter()
        .map(|s| {
            serde_json::to_vec(&s.elements[1..]).unwrap().len() - 2
                + s.speaker_notes
                    .as_ref()
                    .map_or(0, |n| serde_json::to_vec(n).unwrap().len())
        })
        .sum();
    assert!(copied <= limit, "the IR copied {copied} characters under a {limit} budget");
}
