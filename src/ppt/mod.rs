//! Pure Rust reader for legacy PowerPoint Binary (.ppt) files.
//!
//! # Example
//!
//! ```no_run
//! use office_oxide::ppt::PptDocument;
//!
//! let doc = PptDocument::open("presentation.ppt").unwrap();
//! println!("{}", doc.plain_text());
//! ```
//!
//! # The text budget
//!
//! Under the text budget ([`crate::limits::set_max_text_chars`]) a deck is
//! read in two passes, by the rule a `.pptx` keeps too:
//!
//! 1. Each slide's **own text** — its shapes and the notes page it names
//!    ([MS-PPT] `SlideAtom.notesIdRef`, or the page's `NotesAtom.slideIdRef`)
//!    — is charged slide by slide, in order, and the deck ends, with a
//!    warning, at the first slide whose own text does not fit. A notes page
//!    no kept slide names is never read.
//! 2. Then each **copy** on the slides kept — the header and footer text,
//!    the master's static text (`SlideAtom.slideFlags.fMasterObjects`) and
//!    the notes page's header and footer — is charged in slide order when it
//!    fits what is left. One that does not fit is left off its slide alone,
//!    so a copy never costs a slide its own text.
//!
//! [`crate::ppt::PptDocument::plain_text`], its `to_markdown` and the IR
//! show the same slides and copies (the notes themselves only in the IR's
//! speaker notes). Markdown is charged again at its own, longer size and may
//! cut more, saying so at its end.

mod document;
mod downrev;
mod error;
pub mod images;
mod persist;
mod records;
mod style;
mod table;
mod text;

pub use crate::core::OfficeDocument;
pub use document::PptDocument;
pub use error::{PptError, Result};
pub use images::{ImageFormat, PptImage};
pub use style::{CharFormat, CharFormatSpan, ParaFormat, ParaFormatSpan};
pub use table::TableBlock;
pub use text::{LinkRange, OleObjectInfo, SlideText, TextRun, TextType};

/// The per-element types of this reader, for the size table in
/// `type_sizes`.
#[cfg(test)]
pub(crate) mod element_types {
    pub(crate) use super::table::TableCellData;
}
