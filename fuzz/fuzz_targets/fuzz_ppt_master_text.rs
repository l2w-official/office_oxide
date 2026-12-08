#![no_main]

// Slide-master static text and header/footer containers of a legacy `.ppt`
// sit behind a valid CFB container, persist directory and master list; whole
// file fuzzing rarely reaches them. This target builds a well-formed deck in
// code and lets the fuzzer write the masters' shapes and each slide's extra
// children (a `PerSlideHeadersFootersContainer`, say), and choose which
// master each slide names and whether it shows the master's objects, whether
// it has a notes page and whether that page shows the notes master's header
// and footer. None
// may panic, overflow or hang, and the slides stay one section each: master
// text is part of the slides that show it, never a slide of its own.
#[path = "../../tests/common/mod.rs"]
mod common;

use std::io::Cursor;

use common::ppt::{PptBuilder, PptSlide};
use libfuzzer_sys::fuzz_target;
use office_oxide::{Document, DocumentFormat};

fuzz_target!(|data: &[u8]| {
    // byte 0: slide count (1-4) in bits 0-1, master count (0-3) in bits 2-3,
    // bit 4 a shown notes header and footer; then per slide one byte (bits
    // 0-1 the master it names, bit 2 shows the master's objects, bit 3 a
    // notes page, bit 4 that page hides its master's objects); the rest is
    // split evenly between the masters' shapes and the slides' extra
    // children.
    let Some((&head, rest)) = data.split_first() else {
        return;
    };
    let slides = usize::from(head & 3) + 1;
    let masters = usize::from((head >> 2) & 3);
    if rest.len() < slides {
        return;
    }
    let (picks, bytes) = rest.split_at(slides);
    let parts = (masters + slides).max(1);
    let chunk = bytes.len() / parts;
    let mut chunks = bytes.chunks(chunk.max(1));
    let masters: Vec<Vec<u8>> = (0..masters)
        .map(|_| chunks.next().unwrap_or_default().to_vec())
        .collect();
    let slides: Vec<PptSlide> = picks
        .iter()
        .map(|&pick| PptSlide {
            shapes: chunks.next().unwrap_or_default().to_vec(),
            master: (!masters.is_empty()).then(|| usize::from(pick & 3) % masters.len()),
            follow_master_objects: pick & 4 != 0,
            notes: (pick & 8 != 0).then(|| "Notes".to_string()),
            link_notes_from_slide: true,
            notes_hide_master_objects: pick & 16 != 0,
            ..Default::default()
        })
        .collect();
    let count = slides.len();
    let doc_children = if head & 16 != 0 {
        common::ppt::headers_footers(
            4,
            0x0010 | 0x0020, // fHasHeader | fHasFooter ([MS-PPT] HeadersFootersAtom)
            &[(1, "Notes header"), (2, "Notes footer")],
        )
    } else {
        Vec::new()
    };
    let deck = PptBuilder {
        slides,
        masters,
        doc_children,
        ..Default::default()
    };
    if let Ok(doc) = Document::from_reader(Cursor::new(deck.build()), DocumentFormat::Ppt) {
        let _ = doc.plain_text();
        let _ = doc.to_markdown();
        assert_eq!(doc.to_ir().sections.len(), count);
    }
});
