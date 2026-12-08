//! A legacy `.ppt` master's static text copied onto each slide that shows it
//! ([MS-PPT] `SlideAtom.slideFlags.fMasterObjects`) is charged to the text
//! budget like any copy; a copy that does not fit is left out of that slide
//! alone, never the slide's own text.
//!
//! Its own file: it changes the process-wide text limit, which the other
//! `.ppt` tests read without the limit lock.

mod common;

use common::LimitScope;
use common::ppt::*;
use office_oxide::ir::{Element, InlineContent};
use office_oxide::limits::{max_text_chars, set_max_text_chars};
use office_oxide::{Document, DocumentFormat};
use std::io::Cursor;

const MASTER_STATIC: &str = "Text that I added to the master slide";

fn on_master(text: &str) -> PptSlide {
    PptSlide {
        shapes: text_shape(1, text, &[]),
        master: Some(0),
        follow_master_objects: true,
        ..Default::default()
    }
}

fn texts(elements: &[Element]) -> Vec<String> {
    elements
        .iter()
        .filter_map(|e| match e {
            Element::Paragraph(p) => Some(&p.content),
            _ => None,
        })
        .map(|content| {
            content
                .iter()
                .filter_map(|c| match c {
                    InlineContent::Text(t) => Some(t.text.as_str()),
                    _ => None,
                })
                .collect()
        })
        .collect()
}

#[test]
fn test_ppt_master_copy_past_the_budget_keeps_the_slides_own_text() {
    let mut limits = LimitScope::new();
    // "Slide one", the master's text once and "Slide two" fit; the second
    // copy of the master's text does not.
    limits.set(
        max_text_chars,
        set_max_text_chars,
        2 * "Slide one".len() + MASTER_STATIC.len() + 10,
    );
    let deck = PptBuilder {
        slides: vec![on_master("Slide one"), on_master("Slide two")],
        masters: vec![text_shape(4, MASTER_STATIC, &[])], // Tx_TYPE_OTHER
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    let ir = doc.to_ir();
    assert_eq!(ir.sections.len(), 2, "{:#?}", ir.sections);
    assert_eq!(texts(&ir.sections[0].elements), ["Slide one", MASTER_STATIC]);
    assert_eq!(texts(&ir.sections[1].elements), ["Slide two"]);
    assert!(
        ir.metadata
            .warnings
            .iter()
            .any(|w| w.contains("set_max_text_chars")),
        "{:?}",
        ir.metadata.warnings
    );
}
