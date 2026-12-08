#![no_main]

// The legacy `.doc` reader splits the merged comment story into comments by
// the boundary CPs of `PlcfandTxt`. Whole-file fuzzing rarely reaches that
// behind a valid CFB container, FIB, piece table and a matching `PlcfandRef`.
// This target builds a well-formed `.doc` with a comment story in code and
// lets the fuzzer choose the boundary CPs (as little-endian u16s, so they land
// inside, on and past the story): backwards, repeated and out-of-range
// boundaries must neither panic nor make the output grow with the number of
// ranges. The first two bytes place a stretch of hidden one-character runs
// (`sprmCFVanish`) anywhere in the body or the story, so the masking of
// excluded text that keeps the boundaries in place is reached too.
#[path = "../../tests/common/mod.rs"]
mod common;

use std::io::Cursor;

use common::{
    build_doc_streams, cfb_with_streams, prose_grpprl, with_comment_plcs, FibTweaks, Para, Subdocs,
};
use libfuzzer_sys::fuzz_target;
use office_oxide::{Document, DocumentFormat};

const STORY: &str = "comment text of a few words, long enough to be cut in many places";

fuzz_target!(|data: &[u8]| {
    let Some((&[runs, first], data)) = data.split_first_chunk::<2>() else {
        return;
    };
    let cps: Vec<u32> = data
        .chunks_exact(2)
        .take(2_000)
        .map(|c| u32::from(u16::from_le_bytes([c[0], c[1]])) % 100)
        .collect();
    if cps.len() < 3 {
        return;
    }
    let paras = vec![Para {
        text: "body",
        terminator: '\r',
        grpprl: prose_grpprl(),
    }];
    let subdocs = Subdocs {
        comments: STORY,
        ..Default::default()
    };
    // "body\r" then the story and its mark: 5 + STORY.len() + 1 CPs.
    let space = 5 + STORY.len() as u32 + 1;
    let runs = usize::from(runs % 64);
    let first = u32::from(first) % space;
    let tweaks = FibTweaks {
        chpx_runs: runs.min((space - first) as usize),
        chpx_grpprl: vec![0x3C, 0x08, 0x01], // sprmCFVanish = 1
        chpx_first_cp: first,
        ..Default::default()
    };
    let (mut word_doc, mut table) = build_doc_streams(&paras, &subdocs, tweaks);
    with_comment_plcs(&mut word_doc, &mut table, &cps);
    let bytes = cfb_with_streams(&[("WordDocument", &word_doc), ("0Table", &table)]);
    if let Ok(doc) = Document::from_reader(Cursor::new(bytes), DocumentFormat::Doc) {
        let ir = doc.to_ir();
        // The story is copied at most once however the boundaries fall.
        assert!(ir.plain_text().len() < 64 * STORY.len());
    }
});
