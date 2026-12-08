//! Hidden and deleted text in a `.doc`'s other stories: footnotes, headers,
//! comments, endnotes and text boxes.
//!
//! [MS-DOC] §2.4.1 puts every story in the one character space the piece
//! table addresses, and the CHPX FKPs (§2.9.35) and PAPX FKPs cover all of
//! it, not only the main text. A run whose `sprmCFVanish` (0x083C, §2.6.1)
//! is on, a paragraph whose style hides it (§2.4.6.6), and a run marked
//! deleted by `sprmCFRMarkDel` (0x0800, §2.6.1) are left out of every story
//! the same way they are left out of the main text, unless the caller asks
//! for hidden or deleted text.
//!
//! The documents are built in code (AGENTS.md rule #4).

mod common;

use std::io::Cursor;

use common::{
    FibTweaks, Para, Style, Subdocs, build_streams_with_styles_and_subdocs, style_sheet,
    with_comment_plcs,
};
use office_oxide::options::ParseOptions;
use office_oxide::{Document, DocumentFormat};

/// The main text: one visible paragraph.
const MAIN: &str = "Body text.";

/// The story under test: a run the CHPX formats, a visible paragraph, a
/// paragraph in a hidden style, and a last visible paragraph. Each story
/// splitter (`PlcfHdd`, `PlcfandTxt`, `PlcftxbxTxt`) cuts it at CP offsets
/// into this text, so leaving characters out must not move those cuts.
const STORY: &str = "Secretrun Kept one.\rStyledsecret paragraph\rKept two.";

/// `Normal` (istd 0) and a paragraph style that hides its text (istd 1).
fn styles() -> Vec<Style<'static>> {
    vec![
        Style::new(0, "Normal"),
        Style::based_on("Hidden Text", 0).hidden(0x01),
    ]
}

#[derive(Clone, Copy, Debug)]
enum Story {
    Footnote,
    Header,
    Comment,
    Endnote,
    TextBox,
}

/// The story text as the subdocument holds it: a footnote or endnote opens
/// with its auto-numbered reference mark (0x02, [MS-DOC] §2.4.1), a comment
/// with its annotation reference mark (0x05).
fn story_text(story: Story) -> &'static str {
    match story {
        Story::Footnote | Story::Endnote => {
            "\u{2}Secretrun Kept one.\rStyledsecret paragraph\rKept two."
        },
        Story::Comment => "\u{5}Secretrun Kept one.\rStyledsecret paragraph\rKept two.",
        Story::Header | Story::TextBox => STORY,
    }
}

/// Open a document whose only subdocument is `story`, the "Secretrun" run of
/// that story carrying the CHPX `grpprl`, and "Styledsecret paragraph"
/// (with its mark) in the hidden style.
fn open(story: Story, grpprl: &[u8], hidden: bool, deleted: bool) -> Document {
    let text = story_text(story);
    let mut subdocs = Subdocs::default();
    match story {
        Story::Footnote => subdocs.footnotes = text,
        Story::Header => subdocs.headers = text,
        Story::Comment => subdocs.comments = text,
        Story::Endnote => subdocs.endnotes = text,
        Story::TextBox => subdocs.textboxes = text,
    }
    // The story starts after the main paragraph and its mark; the builder
    // ends the story with one more paragraph mark.
    let base = MAIN.chars().count() as u32 + 1;
    let at = |needle: &str| text.find(needle).expect("needle in story") as u32;
    let run = at("Secretrun");
    let para = at("Styledsecret");
    let para_end = at("Kept two.");
    let story_len = text.chars().count() as u32 + 1;

    let mut tweaks = FibTweaks {
        chpx_runs: "Secretrun".len(),
        chpx_grpprl: grpprl.to_vec(),
        chpx_first_cp: base + run,
        story_paragraphs: vec![(base + para, base + para_end, 1)],
        ..Default::default()
    };
    match story {
        // Six empty separator stories, then section 1's even header (empty),
        // its odd header (the whole story) and four empty stories; then the
        // end of the last story and the ignored final entry ([MS-DOC] Plcfhdd).
        Story::Header => {
            let l = story_len;
            tweaks.plcf_hdd = vec![0, 0, 0, 0, 0, 0, 0, 0, l, l, l, l, l, l];
        },
        // One box over the story, then the placeholder story.
        Story::TextBox => tweaks.plcf_txbx_txt = vec![0, story_len - 1, story_len],
        _ => {},
    }
    let paras = [Para {
        text: MAIN,
        terminator: '\r',
        grpprl: Vec::new(),
    }];
    let (mut word_doc, mut table) = build_streams_with_styles_and_subdocs(
        &paras,
        &[0],
        &style_sheet(&styles()),
        &subdocs,
        tweaks,
    );
    if let Story::Comment = story {
        // One comment over the whole story ([MS-DOC] PlcfandTxt).
        with_comment_plcs(&mut word_doc, &mut table, &[0, story_len, story_len]);
    }
    let bytes = common::build_doc_from_streams(&word_doc, &table);
    let mut options = ParseOptions::default();
    options.include_hidden_text = hidden;
    options.include_deleted_text = deleted;
    Document::from_reader_with(Cursor::new(bytes), DocumentFormat::Doc, &options)
        .expect("synthetic .doc must parse")
}

/// Every output a caller reads text from, the IR included.
fn outputs(doc: &Document) -> [(&'static str, String); 4] {
    [
        ("plain_text", doc.plain_text()),
        ("markdown", doc.to_markdown()),
        ("html", doc.to_html()),
        ("ir", format!("{:?}", doc.to_ir())),
    ]
}

/// sprmCFVanish (0x083C) = 1.
const VANISH: [u8; 3] = [0x3C, 0x08, 0x01];
/// sprmCFRMarkDel (0x0800) = 1.
const DELETED: [u8; 3] = [0x00, 0x08, 0x01];

fn assert_story_hides_hidden_text(story: Story) {
    for (name, text) in outputs(&open(story, &VANISH, false, false)) {
        assert!(!text.contains("Secretrun"), "{story:?} {name} shows a hidden run: {text:?}");
        assert!(
            !text.contains("Styledsecret"),
            "{story:?} {name} shows a hidden-style paragraph: {text:?}"
        );
        assert!(text.contains("Kept one."), "{story:?} {name} lost visible text: {text:?}");
        assert!(text.contains("Kept two."), "{story:?} {name} lost visible text: {text:?}");
    }
    for (name, text) in outputs(&open(story, &VANISH, true, false)) {
        assert!(
            text.contains("Secretrun") && text.contains("Styledsecret"),
            "{story:?} {name} left out hidden text when asked for it: {text:?}"
        );
    }
}

fn assert_story_leaves_out_deleted_text(story: Story) {
    for (name, text) in outputs(&open(story, &DELETED, false, false)) {
        assert!(!text.contains("Secretrun"), "{story:?} {name} shows a deleted run: {text:?}");
        assert!(text.contains("Kept one."), "{story:?} {name} lost visible text: {text:?}");
    }
    for (name, text) in outputs(&open(story, &DELETED, true, true)) {
        assert!(
            text.contains("Secretrun"),
            "{story:?} {name} left out deleted text when asked for it: {text:?}"
        );
    }
}

#[test]
fn test_doc_footnote_hidden_text_is_left_out() {
    assert_story_hides_hidden_text(Story::Footnote);
}

#[test]
fn test_doc_header_hidden_text_is_left_out() {
    assert_story_hides_hidden_text(Story::Header);
}

#[test]
fn test_doc_comment_hidden_text_is_left_out() {
    assert_story_hides_hidden_text(Story::Comment);
}

#[test]
fn test_doc_endnote_hidden_text_is_left_out() {
    assert_story_hides_hidden_text(Story::Endnote);
}

#[test]
fn test_doc_text_box_hidden_text_is_left_out() {
    assert_story_hides_hidden_text(Story::TextBox);
}

#[test]
fn test_doc_deleted_text_is_left_out_of_every_story() {
    for story in [
        Story::Footnote,
        Story::Header,
        Story::Comment,
        Story::Endnote,
        Story::TextBox,
    ] {
        assert_story_leaves_out_deleted_text(story);
    }
}

/// The text of a header or footer, paragraph by paragraph.
fn header_footer_text(hf: &Option<office_oxide::ir::HeaderFooter>) -> String {
    use office_oxide::ir::{Element, InlineContent};
    let mut out = Vec::new();
    for e in hf.iter().flat_map(|h| h.content.iter()) {
        if let Element::Paragraph(p) = e {
            let mut line = String::new();
            for c in &p.content {
                if let InlineContent::Text(t) = c {
                    line.push_str(&t.text);
                }
            }
            out.push(line);
        }
    }
    out.join("\n")
}

/// `PlcfHdd` cuts the header document at CP offsets ([MS-DOC] Plcfhdd).
/// Hidden text in one story must not move the cut that starts the next: the
/// footer after a header with a hidden run keeps its first characters.
#[test]
fn test_doc_hidden_text_does_not_move_the_next_story_boundary() {
    let header = "Secretrun Head.\r";
    let subdocs = Subdocs {
        headers: "Secretrun Head.\rFoot words.",
        ..Default::default()
    };
    let a = header.len() as u32;
    // The header document and the builder's final mark.
    let l = subdocs.headers.len() as u32 + 1;
    let base = MAIN.len() as u32 + 1;
    let tweaks = FibTweaks {
        chpx_runs: "Secretrun".len(),
        chpx_grpprl: VANISH.to_vec(),
        chpx_first_cp: base,
        // Six separators; section 1: even header empty, odd header [0, a),
        // even footer empty, odd footer [a, l), first-page stories empty.
        plcf_hdd: vec![0, 0, 0, 0, 0, 0, 0, 0, a, a, l, l, l, l],
        ..Default::default()
    };
    let paras = [Para {
        text: MAIN,
        terminator: '\r',
        grpprl: Vec::new(),
    }];
    let (word_doc, table) = build_streams_with_styles_and_subdocs(
        &paras,
        &[0],
        &style_sheet(&styles()),
        &subdocs,
        tweaks,
    );
    let doc = Document::from_reader(
        Cursor::new(common::build_doc_from_streams(&word_doc, &table)),
        DocumentFormat::Doc,
    )
    .expect("synthetic .doc must parse");
    let ir = doc.to_ir();
    assert_eq!(header_footer_text(&ir.sections[0].header), "Head.");
    assert_eq!(header_footer_text(&ir.sections[0].footer), "Foot words.");
}

/// A hidden paragraph mark in a story still separates the paragraphs on
/// either side of it ([MS-DOC] §2.4.1), as it does in the main text: leaving
/// it out glued the last word of one to the first word of the next.
#[test]
fn test_doc_hidden_paragraph_mark_in_a_story_still_separates_the_text() {
    let subdocs = Subdocs {
        textboxes: "Glued one\rGlued two",
        ..Default::default()
    };
    let base = MAIN.len() as u32 + 1;
    let story_len = subdocs.textboxes.len() as u32 + 1;
    let tweaks = FibTweaks {
        // The one hidden character is the mark after "Glued one".
        chpx_runs: 1,
        chpx_grpprl: VANISH.to_vec(),
        chpx_first_cp: base + "Glued one".len() as u32,
        plcf_txbx_txt: vec![0, story_len - 1, story_len],
        ..Default::default()
    };
    let paras = [Para {
        text: MAIN,
        terminator: '\r',
        grpprl: Vec::new(),
    }];
    let (word_doc, table) = build_streams_with_styles_and_subdocs(
        &paras,
        &[0],
        &style_sheet(&styles()),
        &subdocs,
        tweaks,
    );
    let doc = Document::from_reader(
        Cursor::new(common::build_doc_from_streams(&word_doc, &table)),
        DocumentFormat::Doc,
    )
    .expect("synthetic .doc must parse");
    for (name, text) in outputs(&doc) {
        assert!(text.contains("Glued one") && text.contains("Glued two"), "{name}: {text:?}");
        assert!(!text.contains("oneGlued"), "{name} glued two paragraphs: {text:?}");
    }
}

/// Deleted text in a story is cut out with its paragraph mark, as in the
/// main text: a deleted paragraph is gone from the accepted view. Keeping
/// the mark, as hidden text keeps it, left an empty paragraph behind.
#[test]
fn test_doc_deleted_paragraph_in_a_story_leaves_no_mark() {
    let subdocs = Subdocs {
        textboxes: "Kept one\rDeleted para\rKept two",
        ..Default::default()
    };
    let base = MAIN.len() as u32 + 1;
    let story_len = subdocs.textboxes.len() as u32 + 1;
    let open = |grpprl: &[u8]| {
        let tweaks = FibTweaks {
            // "Deleted para" and its mark.
            chpx_runs: "Deleted para\r".len(),
            chpx_grpprl: grpprl.to_vec(),
            chpx_first_cp: base + "Kept one\r".len() as u32,
            plcf_txbx_txt: vec![0, story_len - 1, story_len],
            ..Default::default()
        };
        let paras = [Para {
            text: MAIN,
            terminator: '\r',
            grpprl: Vec::new(),
        }];
        let (word_doc, table) = build_streams_with_styles_and_subdocs(
            &paras,
            &[0],
            &style_sheet(&styles()),
            &subdocs,
            tweaks,
        );
        Document::from_reader(
            Cursor::new(common::build_doc_from_streams(&word_doc, &table)),
            DocumentFormat::Doc,
        )
        .expect("synthetic .doc must parse")
        .plain_text()
    };
    let text = open(&DELETED);
    assert!(!text.contains("Deleted"), "{text:?}");
    assert!(
        text.contains("Kept one\nKept two"),
        "a deleted paragraph left its mark: {text:?}"
    );
    // Hidden, the same paragraph keeps its mark.
    let text = open(&VANISH);
    assert!(text.contains("Kept one\n\nKept two"), "{text:?}");
}
