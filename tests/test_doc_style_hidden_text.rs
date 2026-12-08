//! Hidden text in a `.doc` resolved through the style sheet, not only through
//! a run's own character properties.
//!
//! [MS-DOC] §2.4.6.1 builds a character's properties from its paragraph's
//! style (with that style's `istdBase` chain), then its character style
//! (`sprmCIstd`), then its own CHPX. `sprmCFVanish` (0x083C, §2.6.1) takes a
//! ToggleOperand (§2.9.339): `0x00` off, `0x01` on, `0x80` the style's value
//! and `0x81` its opposite. A paragraph whose style hides it, and a run whose
//! `0x81` flips a visible style to hidden, are hidden text and stay out unless
//! the caller asks for hidden text.
//!
//! The documents are built in code (AGENTS.md rule #4).

mod common;

use std::io::Cursor;

use common::{FibTweaks, Para, Style, build_streams_with_styles, style_sheet};
use office_oxide::options::ParseOptions;
use office_oxide::{Document, DocumentFormat};

fn para(text: &'static str) -> Para {
    Para {
        text,
        terminator: '\r',
        grpprl: Vec::new(),
    }
}

/// `Normal` (istd 0), a paragraph style that hides its text (istd 1), a
/// paragraph style based on it that states nothing itself (istd 2), and a
/// character style that hides its text (istd 3).
fn styles() -> Vec<Style<'static>> {
    vec![
        Style::new(0, "Normal"),
        Style::based_on("Hidden Text", 0).hidden(0x01),
        Style::based_on("Hidden Child", 1),
        Style::based_on("Hidden Run", 0).kind(2).hidden(0x01),
    ]
}

/// Open `paras` (paragraph `i` in style `istds[i]`), the first `runs`
/// characters each carrying the CHPX `grpprl`, with or without hidden text.
fn open(paras: &[Para], istds: &[u16], runs: usize, grpprl: &[u8], hidden: bool) -> Document {
    let tweaks = FibTweaks {
        chpx_runs: runs,
        chpx_grpprl: grpprl.to_vec(),
        ..Default::default()
    };
    let (word_doc, table) =
        build_streams_with_styles(paras, istds, &style_sheet(&styles()), tweaks);
    let bytes = common::build_doc_from_streams(&word_doc, &table);
    let mut options = ParseOptions::default();
    options.include_hidden_text = hidden;
    Document::from_reader_with(Cursor::new(bytes), DocumentFormat::Doc, &options)
        .expect("synthetic .doc must parse")
}

/// Every output a caller reads text from.
fn outputs(doc: &Document) -> [(&'static str, String); 3] {
    [
        ("plain_text", doc.plain_text()),
        ("markdown", doc.to_markdown()),
        ("html", doc.to_html()),
    ]
}

fn assert_left_out_then_kept(
    paras: &[Para],
    istds: &[u16],
    runs: usize,
    grpprl: &[u8],
    secret: &str,
) {
    for (name, text) in outputs(&open(paras, istds, runs, grpprl, false)) {
        assert!(!text.contains(secret), "{name} shows hidden {secret:?}: {text:?}");
        assert!(text.contains("Shown"), "{name} lost the visible text: {text:?}");
    }
    for (name, text) in outputs(&open(paras, istds, runs, grpprl, true)) {
        assert!(text.contains(secret), "{name} left out {secret:?} when asked for it: {text:?}");
    }
}

#[test]
fn test_doc_paragraph_style_hidden_text_is_left_out() {
    let paras = [
        para("Shown first."),
        para("Secret paragraph"),
        para("Shown last."),
    ];
    assert_left_out_then_kept(&paras, &[0, 1, 0], 0, &[], "Secret");
}

#[test]
fn test_doc_hidden_text_is_inherited_through_the_base_style() {
    let paras = [
        para("Shown first."),
        para("Secret inherited"),
        para("Shown last."),
    ];
    assert_left_out_then_kept(&paras, &[0, 2, 0], 0, &[], "Secret");
}

#[test]
fn test_doc_character_style_hidden_text_is_left_out() {
    // sprmCIstd (0x4A30, [MS-DOC] §2.6.1) = istd 3 on the first paragraph.
    let paras = [para("Secret run"), para("Shown after.")];
    assert_left_out_then_kept(&paras, &[0, 0], 11, &[0x30, 0x4A, 0x03, 0x00], "Secret");
}

#[test]
fn test_doc_vanish_0x81_over_a_visible_style_is_hidden() {
    // sprmCFVanish 0x81 = the opposite of the style's value; Normal is shown.
    let paras = [para("Secret flipped"), para("Shown after.")];
    assert_left_out_then_kept(&paras, &[0, 0], 15, &[0x3C, 0x08, 0x81], "Secret");
}

#[test]
fn test_doc_vanish_0x81_over_a_hidden_style_is_shown() {
    // The same operand inside a hidden-styled paragraph shows the run; the
    // rest of that style's paragraphs stay hidden.
    let paras = [para("Shown flipped."), para("Secret styled")];
    for hidden in [false, true] {
        let doc = open(&paras, &[1, 1], 15, &[0x3C, 0x08, 0x81], hidden);
        for (name, text) in outputs(&doc) {
            assert!(text.contains("Shown flipped."), "{name} hid a run 0x81 shows: {text:?}");
            assert_eq!(text.contains("Secret"), hidden, "{name}: {text:?}");
        }
    }
}

/// [MS-DOC] `ChpxFkp.crun` goes up to 0x65. A CHPX page of 64 or more runs
/// was refused whole, so the runs on it lost their own `sprmCFVanish 0x81`
/// and fell back to their paragraph's hidden style: visible text was hidden.
#[test]
fn test_doc_runs_on_a_full_chpx_page_keep_their_own_vanish() {
    let text = "Shown in a hidden paragraph by its own runs: ninety nine of them, all on one CHPX page, ends here.";
    // The paragraph and its mark are exactly the 99 runs.
    assert_eq!(text.len() + 1, 99);
    let paras = [para(text), para("Secret styled")];
    let tweaks = FibTweaks {
        chpx_runs: 99,
        chpx_runs_per_page: 99,
        chpx_grpprl: vec![0x3C, 0x08, 0x81],
        ..Default::default()
    };
    let (word_doc, table) =
        build_streams_with_styles(&paras, &[1, 1], &style_sheet(&styles()), tweaks);
    let doc = Document::from_reader(
        Cursor::new(common::build_doc_from_streams(&word_doc, &table)),
        DocumentFormat::Doc,
    )
    .expect("synthetic .doc must parse");
    for (name, out) in outputs(&doc) {
        assert!(out.contains(text), "{name} hid runs whose own operand shows them: {out:?}");
        assert!(!out.contains("Secret"), "{name}: {out:?}");
    }
}
