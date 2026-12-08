#![no_main]

// The legacy `.doc` style sheet (STSH) sits behind a valid CFB container, a
// valid FIB and a valid piece table; byte-level fuzzing of whole files almost
// never gets that far. This target builds a well-formed one-to-four paragraph
// `.doc` in code and hands the fuzzer's bytes in as the style sheet itself,
// plus the paragraphs' style indexes, so every run reaches the STSH parser, the
// `istdBase` walk and the heading resolution. Optional character runs carry a
// fuzzed CHPX (a character style, hidden-text operands), so the hidden-text
// resolution through paragraph and character styles is reached too, with the
// paragraph styles dropped or a gap in them. None may
// panic, overflow or hang; a malformed sheet must degrade to "no style" and a
// warning.
#[path = "../../tests/common/mod.rs"]
mod common;

use std::io::Cursor;

use common::{FibTweaks, Para, build_doc_from_streams, build_streams_with_styles};
use libfuzzer_sys::fuzz_target;
use office_oxide::{Document, DocumentFormat};

const TEXTS: [&str; 4] = ["Introduction.", "Second Heading", "Third Heading", "Fourth Heading"];

fuzz_target!(|data: &[u8]| {
    // byte 0: paragraph count (1-4) in its low two bits, and in the other six
    // the number of one-character CHPX runs from the start of the text (0:
    // none); with runs, the next byte is the length (at most 32) of the CHPX
    // they share, then the CHPX itself; then one little-endian u16 istd per
    // paragraph; the rest is the style sheet.
    let Some((&head, mut rest)) = data.split_first() else {
        return;
    };
    let n = usize::from(head % 4) + 1;
    let runs = usize::from(head >> 2);
    let mut chpx = Vec::new();
    if runs > 0 {
        let Some((&len, tail)) = rest.split_first() else {
            return;
        };
        let len = usize::from(len % 33);
        if tail.len() < len {
            return;
        }
        chpx = tail[..len].to_vec();
        rest = &tail[len..];
    }
    if rest.len() < 2 * n {
        return;
    }
    let (istd_bytes, stsh) = rest.split_at(2 * n);
    let istds: Vec<u16> = istd_bytes
        .chunks_exact(2)
        .map(|c| u16::from_le_bytes([c[0], c[1]]))
        .collect();
    let paras: Vec<Para> = (0..n)
        .map(|i| Para {
            text: TEXTS[i],
            terminator: '\r',
            grpprl: Vec::new(),
        })
        .collect();
    let tweaks = FibTweaks {
        chpx_runs: runs,
        chpx_grpprl: chpx,
        ..Default::default()
    };
    let (mut word_doc, table) = build_streams_with_styles(&paras, &istds, stsh, tweaks);
    // An odd-length input drops the paragraph properties (lcbPlcfBtePapx =
    // 0), so hidden text is resolved with the paragraph styles unknown.
    if data.len() % 2 == 1 {
        word_doc[0x0106..0x010A].copy_from_slice(&0u32.to_le_bytes());
    }
    // A length divisible by three starts the first paragraph's PAPX (the FKP
    // page after the builder's two FIB pages) two characters late, so some
    // text belongs to no paragraph and its paragraph style is unknown.
    if data.len() % 3 == 0 {
        let at = 2 * 512;
        if let Some(fc) = word_doc.get_mut(at..at + 4) {
            let late = u32::from_le_bytes([fc[0], fc[1], fc[2], fc[3]]).wrapping_add(4);
            fc.copy_from_slice(&late.to_le_bytes());
        }
    }
    let bytes = build_doc_from_streams(&word_doc, &table);
    if let Ok(doc) = Document::from_reader(Cursor::new(bytes), DocumentFormat::Doc) {
        let _ = doc.plain_text();
        let _ = doc.to_markdown();
        let _ = doc.to_ir();
    }
});
