//! A legacy `.ppt` master's static text copied onto each slide that shows it
//! ([MS-PPT] `SlideAtom.slideFlags.fMasterObjects`) is charged to the text
//! budget like any copy, after every slide's own text: a copy, fitting or
//! not, never costs a slide its own text, and one that does not fit is left
//! out of that slide alone.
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

/// A master copy that does not fit is left off its slide without spending
/// what is left of the budget: a later slide's own text that fits is kept.
/// Refusing one copy used to exhaust the budget and end the walk, dropping
/// every later slide.
#[test]
fn test_ppt_master_copy_past_the_budget_keeps_later_slides() {
    let mut limits = LimitScope::new();
    // Three slides' own text and the master's text once fit; no second
    // copy of the master's text does.
    limits.set(
        max_text_chars,
        set_max_text_chars,
        3 * "Slide 1!!".len() + MASTER_STATIC.len() + 10,
    );
    let deck = PptBuilder {
        slides: vec![
            on_master("Slide 1!!"),
            on_master("Slide 2!!"),
            on_master("Slide 3!!"),
        ],
        masters: vec![text_shape(4, MASTER_STATIC, &[])], // Tx_TYPE_OTHER
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    let ir = doc.to_ir();
    assert_eq!(ir.sections.len(), 3, "{:#?}", ir.sections);
    assert_eq!(texts(&ir.sections[0].elements), ["Slide 1!!", MASTER_STATIC]);
    assert_eq!(texts(&ir.sections[1].elements), ["Slide 2!!"]);
    assert_eq!(texts(&ir.sections[2].elements), ["Slide 3!!"]);
    for (name, text) in [
        ("plain_text", doc.plain_text()),
        ("markdown", doc.to_markdown()),
    ] {
        assert!(text.contains("Slide 3!!"), "{name}: {text:?}");
        assert_eq!(text.matches(MASTER_STATIC).count(), 1, "{name}: {text:?}");
    }
    assert!(
        ir.metadata
            .warnings
            .iter()
            .any(|w| w.contains("set_max_text_chars")),
        "{:?}",
        ir.metadata.warnings
    );
}

/// Every slide's own text is charged before any copy of the master's text,
/// so even a copy that fits never takes a later slide's own text off the
/// budget. Charging each slide's copies right after its own text let the
/// first slide's copy leave too little for the second slide.
#[test]
fn test_ppt_master_copy_that_fits_never_costs_a_later_slide_its_text() {
    let mut limits = LimitScope::new();
    let second = "b".repeat(100);
    // Both slides' own text fit, with 20 characters to spare: less than a
    // copy of the master's text, which fits after the first slide's alone.
    limits.set(max_text_chars, set_max_text_chars, "S1".len() + second.len() + 20);
    let deck = PptBuilder {
        slides: vec![on_master("S1"), on_master(&second)],
        masters: vec![text_shape(4, MASTER_STATIC, &[])], // Tx_TYPE_OTHER
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    let ir = doc.to_ir();
    assert_eq!(ir.sections.len(), 2, "{:#?}", ir.sections);
    assert_eq!(texts(&ir.sections[0].elements), ["S1"]);
    assert_eq!(texts(&ir.sections[1].elements), [second.as_str()]);
    for (name, text) in [
        ("plain_text", doc.plain_text()),
        ("markdown", doc.to_markdown()),
    ] {
        assert!(text.contains(&second), "{name}: {text:?}");
        assert!(!text.contains(MASTER_STATIC), "{name}: {text:?}");
    }
    assert!(
        ir.metadata
            .warnings
            .iter()
            .any(|w| w.contains("set_max_text_chars")),
        "{:?}",
        ir.metadata.warnings
    );
}
