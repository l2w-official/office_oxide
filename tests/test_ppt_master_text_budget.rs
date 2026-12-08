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
    let plain = doc.plain_text();
    assert!(plain.contains("Slide 3!!"), "{plain:?}");
    assert_eq!(plain.matches(MASTER_STATIC).count(), 1, "{plain:?}");
    // Markdown, held to the budget again at its own size (each slide's
    // heading too), keeps no more and may cut more, saying so.
    let md = doc.to_markdown();
    assert!(md.matches(MASTER_STATIC).count() <= 1, "{md:?}");
    assert!(md.contains("Slide 3!!") || md.contains("set_max_text_chars"), "{md:?}");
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
    let plain = doc.plain_text();
    assert!(plain.contains(&second), "{plain:?}");
    assert!(!plain.contains(MASTER_STATIC), "{plain:?}");
    // Markdown keeps no copy either, and may cut more, saying so.
    let md = doc.to_markdown();
    assert!(!md.contains(MASTER_STATIC), "{md:?}");
    assert!(md.contains(&second) || md.contains("set_max_text_chars"), "{md:?}");
    assert!(
        ir.metadata
            .warnings
            .iter()
            .any(|w| w.contains("set_max_text_chars")),
        "{:?}",
        ir.metadata.warnings
    );
}

fn on_master_with_notes(text: &str, notes: &str, orphan: bool) -> PptSlide {
    PptSlide {
        notes: Some(notes.to_string()),
        link_notes_from_slide: !orphan,
        notes_orphan: orphan,
        ..on_master(text)
    }
}

/// A notes page that belongs to no slide is never charged: it is never
/// shown, so it cannot cost the slides their master copies. Every notes
/// page used to be read and charged before any copy, starving the copies
/// with text no rendering shows.
#[test]
fn test_ppt_orphan_notes_page_costs_no_copy() {
    let mut limits = LimitScope::new();
    limits.set(
        max_text_chars,
        set_max_text_chars,
        2 * "S1".len() + 2 * MASTER_STATIC.len() + 40,
    );
    let deck = PptBuilder {
        slides: vec![
            on_master("S1"),
            on_master_with_notes("S2", &"N".repeat(500), true),
        ],
        masters: vec![text_shape(4, MASTER_STATIC, &[])], // Tx_TYPE_OTHER
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    let plain = doc.plain_text();
    assert_eq!(plain.matches(MASTER_STATIC).count(), 2, "{plain:?}");
    let ir = doc.to_ir();
    assert_eq!(ir.sections.len(), 2);
    assert!(ir.sections.iter().all(|s| s.speaker_notes.is_none()), "{:#?}", ir.sections);
    assert!(!ir.metadata.text_truncated, "{:?}", ir.metadata.warnings);
}

/// A slide's notes page is its own text, as a `.pptx` slide's is: a slide
/// whose notes do not fit is cut with every later one, and the copies on
/// the slides before it still get what is left. Notes were charged as
/// copies after every slide's own text, so a large notes page spent the
/// budget the earlier slides' master copies needed and its slide was kept
/// without them.
#[test]
fn test_ppt_slide_whose_notes_do_not_fit_is_cut_and_spares_earlier_copies() {
    let mut limits = LimitScope::new();
    limits.set(
        max_text_chars,
        set_max_text_chars,
        2 * "S1".len() + 2 * MASTER_STATIC.len() + 40,
    );
    let deck = PptBuilder {
        slides: vec![
            on_master("S1"),
            on_master_with_notes("S2", &"N".repeat(500), false),
        ],
        masters: vec![text_shape(4, MASTER_STATIC, &[])], // Tx_TYPE_OTHER
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    let ir = doc.to_ir();
    assert_eq!(ir.sections.len(), 1, "{:#?}", ir.sections);
    assert_eq!(texts(&ir.sections[0].elements), ["S1", MASTER_STATIC]);
    for text in [doc.plain_text(), doc.to_markdown()] {
        assert!(!text.contains("S2"), "{text:?}");
        assert_eq!(text.matches(MASTER_STATIC).count(), 1, "{text:?}");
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

/// A slide whose notes fit keeps them in the IR, beside the master copy
/// plain text keeps.
#[test]
fn test_ppt_slide_keeps_its_notes_beside_its_master_copy() {
    let mut limits = LimitScope::new();
    let notes = "N".repeat(100);
    limits.set(
        max_text_chars,
        set_max_text_chars,
        "S1".len() + notes.len() + MASTER_STATIC.len() + 20,
    );
    let deck = PptBuilder {
        slides: vec![on_master_with_notes("S1", &notes, false)],
        masters: vec![text_shape(4, MASTER_STATIC, &[])], // Tx_TYPE_OTHER
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    let ir = doc.to_ir();
    assert_eq!(texts(&ir.sections[0].elements), ["S1", MASTER_STATIC]);
    let kept = texts(ir.sections[0].speaker_notes.as_deref().unwrap_or_default());
    assert_eq!(kept, [notes.as_str()]);
    assert!(!ir.metadata.text_truncated, "{:?}", ir.metadata.warnings);
}

/// Markdown is held to the budget at its own size: a slide whose text fits
/// but whose Markdown (each `*` escaped, the slide's heading) does not is
/// cut, and the output says so. It used to run to twice the budget.
#[test]
fn test_ppt_markdown_past_the_budget_is_cut_with_a_notice() {
    let mut limits = LimitScope::new();
    let limit = 150;
    limits.set(max_text_chars, set_max_text_chars, limit);
    let stars = "*".repeat(100);
    let deck = PptBuilder {
        slides: vec![PptSlide {
            shapes: text_shape(1, &stars, &[]),
            ..Default::default()
        }],
        ..Default::default()
    };
    let doc = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt).unwrap();
    assert!(doc.plain_text().contains(&stars));
    let md = doc.to_markdown();
    let notice = md
        .lines()
        .find(|l| l.contains("set_max_text_chars"))
        .unwrap_or_else(|| panic!("markdown is not marked cut: {md:?}"));
    assert!(
        md.chars().count() <= limit + notice.chars().count() + 2,
        "markdown of {} characters under a {limit} budget",
        md.chars().count()
    );
}
