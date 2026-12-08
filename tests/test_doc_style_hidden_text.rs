//! Hidden text in a `.doc` resolved through the style sheet, not only through
//! a run's own character properties.
//!
//! [MS-DOC] §2.4.6.6 builds a character's properties from its paragraph's
//! style (with that style's `istdBase` chain), then its character style
//! (`sprmCIstd`), then its own CHPX. `sprmCFVanish` (0x083C, §2.6.1) takes a
//! ToggleOperand (§2.9.327): `0x00` off, `0x01` on, `0x80` the style's value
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
/// paragraph style based on it that states nothing itself (istd 2), a
/// character style that hides its text (istd 3), a character style that
/// states nothing (istd 4), a character style whose `0x81` flips the value
/// beneath it (istd 5), and paragraph styles with an operand no
/// ToggleOperand has: over a visible style (istd 6, 7 and 8, the last two
/// with the high bit set) and over a hidden one (istd 9).
fn styles() -> Vec<Style<'static>> {
    vec![
        Style::new(0, "Normal"),
        Style::based_on("Hidden Text", 0).hidden(0x01),
        Style::based_on("Hidden Child", 1),
        Style::based_on("Hidden Run", 0).kind(2).hidden(0x01),
        Style::based_on("Plain Run", 0).kind(2).font(0),
        Style::based_on("Flip Run", 0).kind(2).hidden(0x81),
        Style::based_on("Corrupt Hidden", 0).hidden(0x05),
        Style::based_on("Corrupt High", 0).hidden(0x83),
        Style::based_on("Corrupt Max", 0).hidden(0xFF),
        Style::based_on("Corrupt Over Hidden", 1).hidden(0x05),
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

/// Open `paras` with the style sheet `stsh`, letting `patch` change the
/// `WordDocument` stream before the file is built.
fn open_patched(
    paras: &[Para],
    istds: &[u16],
    stsh: &[u8],
    tweaks: FibTweaks,
    patch: impl FnOnce(&mut Vec<u8>),
) -> Document {
    let (mut word_doc, table) = build_streams_with_styles(paras, istds, stsh, tweaks);
    patch(&mut word_doc);
    Document::from_reader(
        Cursor::new(common::build_doc_from_streams(&word_doc, &table)),
        DocumentFormat::Doc,
    )
    .expect("synthetic .doc must parse")
}

fn warnings(doc: &Document) -> Vec<String> {
    doc.to_ir().metadata.warnings
}

/// `0x80`/`0x81` are relative to the style's value ([MS-DOC] §2.9.327). When
/// the paragraph styles cannot be read (no `PlcfBtePapx`), that value is not
/// known: the run stays visible, as it did before styles were read, and the
/// file says hidden text could not be resolved. Resolving against "shown"
/// instead hid a run whose `0x81` shows it inside a hidden-styled paragraph.
#[test]
fn test_doc_relative_vanish_without_paragraph_styles_stays_visible_and_warns() {
    let paras = [para("Shown flipped."), para("Styled paragraph")];
    let tweaks = || FibTweaks {
        chpx_runs: 15,
        chpx_grpprl: vec![0x3C, 0x08, 0x81],
        ..Default::default()
    };
    // lcbPlcfBtePapx (FibRgFcLcb97 at 0x0106) = 0: no paragraph properties.
    let no_papx = |wd: &mut Vec<u8>| wd[0x0106..0x010A].copy_from_slice(&0u32.to_le_bytes());
    let doc = open_patched(&paras, &[1, 1], &style_sheet(&styles()), tweaks(), no_papx);
    for (name, text) in outputs(&doc) {
        assert!(text.contains("Shown flipped."), "{name} hid a run of unknown style: {text:?}");
    }
    assert!(warnings(&doc).iter().any(|w| w.contains("hidden text")), "{:?}", warnings(&doc));
    // No style sheet at all: the same.
    let doc = open_patched(&paras, &[1, 1], &[], tweaks(), |_| {});
    for (name, text) in outputs(&doc) {
        assert!(text.contains("Shown flipped."), "{name} hid a run of unknown style: {text:?}");
    }
    assert!(warnings(&doc).iter().any(|w| w.contains("hidden text")));
}

/// A hidden paragraph mark ([MS-DOC] §2.4.1: 0x0D ends a paragraph, 0x07 a
/// cell) still separates the text on either side of it: leaving the mark out
/// with the hidden text glued the last word of one paragraph to the first
/// of the next, and one table cell to the next.
#[test]
fn test_doc_hidden_paragraph_and_cell_marks_still_separate_the_text() {
    // Both paragraphs in the hidden style; the runs over their words carry
    // 0x81 and show them, so only the marks are hidden.
    let paras = [
        para("Structure"),
        Para {
            text: "Cellone",
            terminator: '\u{7}',
            grpprl: Vec::new(),
        },
        para("Structural Formula"),
    ];
    let tweaks = FibTweaks {
        chpx_runs: 9,
        chpx_grpprl: vec![0x3C, 0x08, 0x81],
        ..Default::default()
    };
    let doc = open_patched(&paras, &[1, 0, 0], &style_sheet(&styles()), tweaks, |_| {});
    let text = doc.plain_text();
    assert!(text.contains("Structure") && text.contains("Structural Formula"), "{text:?}");
    assert!(
        !text.contains("StructureCellone"),
        "a hidden paragraph mark glued words: {text:?}"
    );
    let cells = [
        para("Shown"),
        Para {
            text: "Cell",
            terminator: '\u{7}',
            grpprl: Vec::new(),
        },
        para("Next"),
    ];
    // The cell's mark hidden through its paragraph's style; its word shown.
    let tweaks = FibTweaks {
        chpx_runs: 10,
        chpx_grpprl: vec![0x3C, 0x08, 0x81],
        ..Default::default()
    };
    let doc = open_patched(&cells, &[0, 1, 0], &style_sheet(&styles()), tweaks, |_| {});
    let text = doc.plain_text();
    assert!(!text.contains("CellNext"), "a hidden cell mark glued two cells: {text:?}");
}

/// A character style that states nothing leaves the paragraph style's value
/// beneath it, so a run's `0x81` in a hidden paragraph shows the run
/// ([MS-DOC] §2.4.6.6 stacks the character style over the paragraph style).
#[test]
fn test_doc_vanish_0x81_under_a_silent_character_style_in_a_hidden_paragraph_shows() {
    // sprmCIstd = 4 (Plain Run), then sprmCFVanish 0x81.
    let grpprl = [0x30, 0x4A, 0x04, 0x00, 0x3C, 0x08, 0x81];
    let paras = [para("Shown flipped."), para("Secret styled")];
    for hidden in [false, true] {
        for (name, text) in outputs(&open(&paras, &[1, 1], 15, &grpprl, hidden)) {
            assert!(text.contains("Shown flipped."), "{name}: {text:?}");
            assert_eq!(text.contains("Secret"), hidden, "{name}: {text:?}");
        }
    }
}

/// A character style's own `0x81` is relative to the paragraph style beneath
/// it: it hides a run in a visible paragraph and shows one in a hidden one.
#[test]
fn test_doc_character_style_0x81_is_relative_to_the_paragraph_style() {
    // sprmCIstd = 5 (Flip Run).
    let grpprl = [0x30, 0x4A, 0x05, 0x00];
    let paras = [para("Secret flipped"), para("Shown after.")];
    assert_left_out_then_kept(&paras, &[0, 0], 15, &grpprl, "Secret");
    let paras = [para("Shown flipped."), para("Secret styled")];
    for (name, text) in outputs(&open(&paras, &[1, 1], 15, &grpprl, false)) {
        assert!(text.contains("Shown flipped."), "{name}: {text:?}");
        assert!(!text.contains("Secret"), "{name}: {text:?}");
    }
}

/// `sprmCIstd` resets the run's character properties to its paragraph
/// style's before the character style applies ([MS-DOC] §2.6.1), so a
/// `sprmCFVanish` earlier in the same list no longer counts; `sprmCPlain`
/// does the same without a character style.
#[test]
fn test_doc_vanish_before_a_style_reset_in_the_same_list_does_not_count() {
    let paras = [para("Shown reset."), para("Shown after.")];
    for grpprl in [
        // sprmCFVanish 0x01, then sprmCIstd = 0.
        vec![0x3C, 0x08, 0x01, 0x30, 0x4A, 0x00, 0x00],
        // sprmCFVanish 0x01, then sprmCPlain.
        vec![0x3C, 0x08, 0x01, 0x33, 0x2A, 0x00],
    ] {
        for (name, text) in outputs(&open(&paras, &[0, 0], 13, &grpprl, false)) {
            assert!(text.contains("Shown reset."), "{name} {grpprl:02X?}: {text:?}");
        }
    }
    // After the reset the operand counts again.
    let grpprl = [0x30, 0x4A, 0x00, 0x00, 0x3C, 0x08, 0x01];
    let paras = [para("Secret after reset"), para("Shown after.")];
    assert_left_out_then_kept(&paras, &[0, 0], 18, &grpprl, "Secret");
}

/// A style's `sprmCFVanish` with an operand no ToggleOperand has ([MS-DOC]
/// §2.9.327 defines only `0x00`, `0x01`, `0x80` and `0x81`) states nothing:
/// the style takes its base style's value. Reading a high-bit operand such as
/// `0x83` or `0xFF` as relative hid every paragraph of a style based on a
/// visible one, while the warning said that text was shown.
#[test]
fn test_doc_style_with_a_corrupt_vanish_operand_states_nothing_and_warns() {
    for istd in [7, 8, 6] {
        let paras = [para("Shown styled."), para("Shown after.")];
        let doc =
            open_patched(&paras, &[istd, 0], &style_sheet(&styles()), FibTweaks::default(), |_| {});
        for (name, text) in outputs(&doc) {
            assert!(text.contains("Shown styled."), "istd {istd} {name}: {text:?}");
        }
        let warnings = warnings(&doc);
        assert!(
            warnings
                .iter()
                .any(|w| w.contains("hidden-text") && w.contains("ignored")),
            "istd {istd}: {warnings:?}"
        );
    }
    // Over a hidden base style the text stays hidden: the operand says nothing.
    let paras = [para("Secret styled"), para("Shown after.")];
    assert_left_out_then_kept(&paras, &[9, 0], 0, &[], "Secret");
}

/// A run's own `sprmCFVanish` with an operand no ToggleOperand has states
/// nothing either: the run takes its style's value, and the file says so.
#[test]
fn test_doc_run_with_a_corrupt_vanish_operand_takes_its_style_value() {
    for operand in [0x83, 0xFF, 0x05] {
        let grpprl = [0x3C, 0x08, operand];
        let paras = [para("Shown corrupt."), para("Shown after.")];
        let doc = open(&paras, &[0, 0], 14, &grpprl, false);
        for (name, text) in outputs(&doc) {
            assert!(text.contains("Shown corrupt."), "{operand:#04X} {name}: {text:?}");
        }
        let warnings = warnings(&doc);
        assert!(
            warnings
                .iter()
                .any(|w| w.contains("run(s)") && w.contains("ignored")),
            "{operand:#04X}: {warnings:?}"
        );
        // In a hidden paragraph the run is hidden with it.
        let paras = [para("Secret corrupt"), para("Shown after.")];
        for (name, text) in outputs(&open(&paras, &[1, 0], 14, &grpprl, false)) {
            assert!(!text.contains("Secret"), "{operand:#04X} {name}: {text:?}");
            assert!(text.contains("Shown after."), "{operand:#04X} {name}: {text:?}");
        }
    }
}

/// `sprmCMajority` (0xCA47, [MS-DOC] §2.6.1) resets a property to the
/// paragraph style's only where the text's value equals the value its
/// CMajorityOperand list states (§2.9.39; the default when it states none),
/// and MUST be ignored under any character style but the default (`istd` 10).
/// Resetting unconditionally hid a run whose own `sprmCFVanish 0x00` shows
/// it inside a hidden-styled paragraph.
#[test]
fn test_doc_majority_resets_hidden_text_only_where_the_values_match() {
    let paras = [para("Run majority."), para("Secret styled")];
    let shown_in_hidden_paragraph = |grpprl: &[u8], expect_shown: bool| {
        for (name, text) in outputs(&open(&paras, &[1, 1], 14, grpprl, false)) {
            assert_eq!(
                text.contains("Run majority."),
                expect_shown,
                "{grpprl:02X?} {name}: {text:?}"
            );
            assert!(!text.contains("Secret"), "{grpprl:02X?} {name}: {text:?}");
        }
    };
    // Shown by the run (0x00); the list says hidden (0x01): no match, shown.
    shown_in_hidden_paragraph(&[0x3C, 0x08, 0x00, 0x47, 0xCA, 0x03, 0x3C, 0x08, 0x01], true);
    // The list says shown, as the run is: reset to the hidden style.
    shown_in_hidden_paragraph(&[0x3C, 0x08, 0x00, 0x47, 0xCA, 0x03, 0x3C, 0x08, 0x00], false);
    // A list stating no hidden text compares with the default, shown: reset.
    shown_in_hidden_paragraph(&[0x3C, 0x08, 0x00, 0x47, 0xCA, 0x00], false);
    // Under a character style other than istd 10 the SPRM is ignored.
    shown_in_hidden_paragraph(
        &[
            0x30, 0x4A, 0x04, 0x00, 0x3C, 0x08, 0x00, 0x47, 0xCA, 0x03, 0x3C, 0x08, 0x00,
        ],
        true,
    );
}

/// A CP no paragraph's PAPX covers has no known paragraph style, so a
/// relative `sprmCFVanish` there (`0x81`, [MS-DOC] §2.9.327) cannot be
/// resolved: the run stays shown and the file says so, as when no paragraph
/// style can be read at all. Taking "shown" as the style there hid the run.
#[test]
fn test_doc_relative_vanish_where_no_paragraph_covers_the_text_stays_visible_and_warns() {
    let paras = [para("Gap flipped."), para("Secret styled")];
    let tweaks = FibTweaks {
        chpx_runs: 13,
        chpx_grpprl: vec![0x3C, 0x08, 0x81],
        ..Default::default()
    };
    // The first PAPX FKP page (right after the two FIB pages) starts its
    // paragraph 4 characters late: CPs 0..4 belong to no paragraph.
    let gap = |wd: &mut Vec<u8>| {
        let at = 2 * 512;
        let fc0 = u32::from_le_bytes(wd[at..at + 4].try_into().unwrap());
        wd[at..at + 4].copy_from_slice(&(fc0 + 2 * 4).to_le_bytes());
    };
    let doc = open_patched(&paras, &[1, 1], &style_sheet(&styles()), tweaks, gap);
    let text = doc.plain_text();
    assert!(text.contains("Gap flipped."), "a run of unknown style was hidden: {text:?}");
    assert!(!text.contains("Secret"), "{text:?}");
    let warnings = warnings(&doc);
    assert!(warnings.iter().any(|w| w.contains("relative to its style")), "{warnings:?}");
}

/// Deleted revision text (`sprmCFRMarkDel`, [MS-DOC] §2.6.1) leaves the flat
/// text whole, its paragraph and cell marks included: a deleted paragraph or
/// row is gone from the accepted view. Only hidden text keeps its marks,
/// since it stays in the document and still separates the text around it.
#[test]
fn test_doc_deleted_paragraph_leaves_no_mark_in_the_flat_text() {
    let paras = [para("Deleted para"), para("Shown last.")];
    let doc = open(&paras, &[0, 0], 13, &[0x00, 0x08, 0x01], false);
    let text = doc.plain_text();
    assert!(!text.contains("Deleted"), "{text:?}");
    assert!(
        text.starts_with("Shown last."),
        "a deleted paragraph left its mark behind: {text:?}"
    );
    // The same paragraph hidden keeps its mark.
    let doc = open(&paras, &[0, 0], 13, &[0x3C, 0x08, 0x01], false);
    assert!(doc.plain_text().starts_with("\nShown last."), "{:?}", doc.plain_text());
}

/// A piece's property modifier (`Pcd.prm`, [MS-DOC] §2.9.177; here a `Prm1`
/// naming a `Prc`, §2.9.208/§2.9.209) is part of each character's properties
/// (§2.4.6.6) as a run's CHPX is: its `sprmCFVanish 0x01` hides the text.
#[test]
fn test_doc_vanish_in_a_piece_modifier_hides_the_text() {
    let tweaks = FibTweaks {
        piece_prc: vec![0x3C, 0x08, 0x01],
        ..Default::default()
    };
    let paras = [para("Secret piece."), para("Secret too.")];
    let doc = open_patched(&paras, &[0, 0], &style_sheet(&styles()), tweaks, |_| {});
    for (name, text) in outputs(&doc) {
        assert!(!text.contains("Secret"), "{name}: {text:?}");
    }
}

/// So a relative `sprmCFVanish` in a piece modifier whose style value is
/// unknown (no paragraph styles, or text no paragraph covers) is reported as
/// one in a run is: it leaves the text shown and says so. Looking only at
/// the runs' own CHPX showed the text but said nothing.
#[test]
fn test_doc_relative_vanish_in_a_piece_modifier_stays_visible_and_warns() {
    let relative = || FibTweaks {
        piece_prc: vec![0x3C, 0x08, 0x81],
        ..Default::default()
    };
    // lcbPlcfBtePapx (FibRgFcLcb97 at 0x0106) = 0: no paragraph properties.
    let no_papx = |wd: &mut Vec<u8>| wd[0x0106..0x010A].copy_from_slice(&0u32.to_le_bytes());
    // The first PAPX FKP page starts its paragraph 4 characters late.
    let gap = |wd: &mut Vec<u8>| {
        let at = 2 * 512;
        let fc0 = u32::from_le_bytes(wd[at..at + 4].try_into().unwrap());
        wd[at..at + 4].copy_from_slice(&(fc0 + 2 * 4).to_le_bytes());
    };
    let paras = [para("Shown flipped."), para("Styled paragraph")];
    let stsh = style_sheet(&styles());
    for (case, doc) in [
        ("no paragraph styles", open_patched(&paras, &[1, 1], &stsh, relative(), no_papx)),
        ("no style sheet", open_patched(&paras, &[1, 1], &[], relative(), |_| {})),
        ("a gap in the PAPX", open_patched(&paras, &[1, 1], &stsh, relative(), gap)),
    ] {
        for (name, text) in outputs(&doc) {
            assert!(text.contains("Shown flipped."), "{case}: {name} hid it: {text:?}");
        }
        let warnings = warnings(&doc);
        assert!(
            warnings.iter().any(|w| w.contains("relative to its style")),
            "{case}: {warnings:?}"
        );
    }
}

/// A piece modifier's `sprmCFVanish` operand that is not a ToggleOperand
/// ([MS-DOC] §2.9.327) is ignored and reported, as one in a run is.
#[test]
fn test_doc_corrupt_vanish_in_a_piece_modifier_is_ignored_and_warns() {
    // No style states a corrupt operand of its own: any warning is the
    // modifier's.
    let stsh = style_sheet(&[Style::new(0, "Normal")]);
    for operand in [0x83, 0xFF, 0x05] {
        let tweaks = FibTweaks {
            piece_prc: vec![0x3C, 0x08, operand],
            ..Default::default()
        };
        let paras = [para("Shown corrupt."), para("Shown after.")];
        let doc = open_patched(&paras, &[0, 0], &stsh, tweaks, |_| {});
        for (name, text) in outputs(&doc) {
            assert!(text.contains("Shown corrupt."), "{operand:#04X} {name}: {text:?}");
        }
        let warnings = warnings(&doc);
        assert!(
            warnings
                .iter()
                .any(|w| w.contains("hidden-text operand") && w.contains("ignored")),
            "{operand:#04X}: {warnings:?}"
        );
    }
}

/// The warning counts the runs and the distinct piece modifiers that carry
/// an operand no ToggleOperand has, each by its own name. Many pieces can
/// name one modifier ([MS-DOC] §2.9.177 `Prm1` indexes one `Prc`): it was
/// counted once per piece, under one figure shared with the runs.
#[test]
fn test_doc_corrupt_vanish_warning_counts_runs_and_distinct_modifiers() {
    let stsh = style_sheet(&[Style::new(0, "Normal")]);
    let paras = [para("Shown corrupt."), para("Shown after.")];
    let corrupt_warning = |doc: &Document| {
        warnings(doc)
            .into_iter()
            .find(|w| w.contains("hidden-text operand") && w.contains("ignored"))
            .unwrap_or_default()
    };
    // Three pieces naming one modifier: one modifier.
    let tweaks = FibTweaks {
        piece_prc: vec![0x3C, 0x08, 0x83],
        piled_pieces: 3,
        ..Default::default()
    };
    let w = corrupt_warning(&open_patched(&paras, &[0, 0], &stsh, tweaks, |_| {}));
    assert!(w.starts_with("1 piece modifier(s) state"), "{w:?}");
    assert!(!w.contains("run(s)"), "{w:?}");
    // Runs and a modifier: each counted under its own name.
    let tweaks = FibTweaks {
        piece_prc: vec![0x3C, 0x08, 0x83],
        chpx_runs: 2,
        chpx_grpprl: vec![0x3C, 0x08, 0xFF],
        ..Default::default()
    };
    let w = corrupt_warning(&open_patched(&paras, &[0, 0], &stsh, tweaks, |_| {}));
    assert!(w.starts_with("2 character run(s) and 1 piece modifier(s) state"), "{w:?}");
}

/// A piece modifier whose `sprmCFVanish` operand is a ToggleOperand
/// (`0x00`, `0x01`, or `0x80`/`0x81` relative to styles that can be read)
/// states something: no warning names it.
#[test]
fn test_doc_valid_vanish_in_a_piece_modifier_does_not_warn() {
    // Every style that states a valid operand, or none.
    let stsh = style_sheet(&styles()[..6]);
    for operand in [0x00u8, 0x01, 0x80, 0x81] {
        let tweaks = FibTweaks {
            piece_prc: vec![0x3C, 0x08, operand],
            ..Default::default()
        };
        let paras = [para("Alpha."), para("Beta.")];
        let doc = open_patched(&paras, &[0, 0], &stsh, tweaks, |_| {});
        let w = warnings(&doc);
        assert!(
            !w.iter()
                .any(|w| w.contains("sprmCFVanish") || w.contains("relative to its style")),
            "{operand:#04X}: {w:?}"
        );
    }
}
