//! Slide layouts and slide masters.
//!
//! Text placed directly on a layout or master — outside any placeholder,
//! e.g. a company-name footer or boilerplate — is drawn on every slide
//! that uses it, unless the slide or its layout hides the master's shapes
//! (`showMasterSp="0"`, ECMA-376 Part 1 §19.3.1.38 for `<p:sld>`, and the
//! same attribute of `<p:sldLayout>`).
//!
//! It is part of **each slide that shows it**: [`PptxDocument::plain_text`],
//! [`PptxDocument::to_markdown`], the per-slide renderings and the IR (and
//! so HTML) carry it in that slide, after the slide's own text, each
//! distinct text once per slide ([`PptxDocument::static_text_for_slide`]).
//! The deck keeps exactly one section per slide, so section `n` is slide
//! `n`. Leaving the text out (the python-pptx default) loses text that is
//! visibly on the slides and that Apache POI/Tika extract.
//!
//! Under the text budget ([`crate::limits::set_max_text_chars`]) one rule
//! holds for `.pptx` and `.ppt` alike, in two passes:
//!
//! 1. A slide's **own text** — its shapes, its chart and SmartArt frames,
//!    the notes page it names and its comments — is charged slide by slide,
//!    in order, and the deck ends, with a notice, at the first slide whose
//!    own text does not fit. That slide and every later one are cut; a
//!    slide kept has all its own text.
//! 2. Then each **copy** on the slides kept (layout and master static text
//!    here; for a `.ppt`, header and footer text and the notes page's
//!    header and footer as well) is charged in slide order when it fits
//!    what the slides' own text left. One that does not fit is left off its
//!    slide alone, with the notice, so a copy never costs a slide its own
//!    text.
//!
//! [`PptxDocument::plain_text`], [`PptxDocument::to_markdown`] and the IR
//! keep the same slides and copies. Markdown is charged again at its own,
//! longer size and may cut more, with the notice. The IR keeps every kept
//! slide's notes, comments and frame text; their copies' size in bytes
//! (formatting and link targets included) is bounded by the memory budget,
//! not by the text budget (see [`crate::limits::set_max_memory_bytes`]).
//! [`PptxDocument::master_static_text`] is the deck-wide summary: each
//! distinct text once.
//! Legacy `.ppt` decks do the same: each slide that shows its master
//! carries the master's static text (see `ppt::PptDocument::master_text`).
//!
//! Placeholders are never static text: on a layout or master they hold
//! PowerPoint's prompts ("Click to edit Master title style"), which no
//! slide shows. [`PptxDocument::static_text_for_slide`] returns what one
//! slide displays.

use super::shape::{Shape, TextBody, TextContent};
use super::{PptxDocument, slide::extract_plain_text_from_body};

/// Title of the trailing section that used to carry a deck's master and
/// layout static text, once per document.
#[deprecated(
    since = "0.1.18",
    note = "no rendering has a trailing master section any more: master and layout static \
            text is part of each slide that shows it (see `PptxDocument::static_text_for_slide`)"
)]
pub const MASTER_TEXT_SECTION_TITLE: &str = "Slide Master";

/// A slide layout (`ppt/slideLayouts/slideLayoutN.xml`).
#[derive(Debug, Clone)]
pub struct SlideLayout {
    /// The layout's part name.
    pub part_name: String,
    /// `<p:cSld name>`.
    pub name: String,
    /// Every shape on the layout, placeholders included.
    pub shapes: Vec<Shape>,
    /// Index into [`PptxDocument::masters`] of the master this layout
    /// belongs to.
    pub master_index: Option<usize>,
    /// `<p:sldLayout showMasterSp>` — whether the master's shapes are drawn
    /// on slides using this layout (default `true`).
    pub show_master_shapes: bool,
}

/// A slide master (`ppt/slideMasters/slideMasterN.xml`).
#[derive(Debug, Clone)]
pub struct SlideMaster {
    /// The master's part name.
    pub part_name: String,
    /// `<p:cSld name>`.
    pub name: String,
    /// Every shape on the master, placeholders included.
    pub shapes: Vec<Shape>,
}

impl PptxDocument {
    /// The text of the non-placeholder shapes the slide at `index` shows
    /// from its layout and master (layout first), honouring
    /// `showMasterSp`. Placeholders are excluded: on a layout or master
    /// they hold prompt text ("Click to edit…"), and the slide's own
    /// placeholders replace them.
    /// A text on both the layout and the master is returned once. This is
    /// the static text every rendering of the slide carries, after the
    /// slide's own text.
    pub fn static_text_for_slide(&self, index: usize) -> Vec<String> {
        self.slide_static_bodies(index)
            .into_iter()
            .map(|(_, text)| text)
            .collect()
    }

    /// [`Self::static_text_for_slide`] with each text's body, for renderers
    /// that keep its paragraphs and formatting.
    pub(crate) fn slide_static_bodies(&self, index: usize) -> Vec<(&TextBody, String)> {
        let mut seen = std::collections::HashSet::new();
        self.static_bodies_for_slide(index)
            .into_iter()
            .filter(|(_, text)| seen.insert(text.clone()))
            .collect()
    }

    /// The static layout and master text of the whole deck: every text
    /// [`Self::static_text_for_slide`] returns for any slide, each distinct
    /// text once, in first-use order. No rendering carries this list as a
    /// section; each slide carries its own share of it.
    pub fn master_static_text(&self) -> Vec<String> {
        let mut seen = std::collections::HashSet::new();
        let mut out = Vec::new();
        for index in 0..self.slides.len() {
            for (_, text) in self.static_bodies_for_slide(index) {
                if seen.insert(text.clone()) {
                    out.push(text);
                }
            }
        }
        out
    }

    fn static_bodies_for_slide(&self, index: usize) -> Vec<(&TextBody, String)> {
        let mut out = Vec::new();
        let Some(slide) = self.slides.get(index) else {
            return out;
        };
        if slide.hide_master_shapes {
            return out;
        }
        let Some(layout) = slide.layout_index.and_then(|i| self.layouts.get(i)) else {
            return out;
        };
        collect_static_bodies(&layout.shapes, &mut out);
        if layout.show_master_shapes {
            if let Some(master) = layout.master_index.and_then(|i| self.masters.get(i)) {
                collect_static_bodies(&master.shapes, &mut out);
            }
        }
        out
    }
}

fn collect_static_bodies<'a>(shapes: &'a [Shape], out: &mut Vec<(&'a TextBody, String)>) {
    for shape in shapes {
        match shape {
            Shape::AutoShape(auto) if auto.placeholder.is_none() => {
                if let Some(ref tb) = auto.text_body {
                    if let Some(text) = static_text(tb) {
                        out.push((tb, text));
                    }
                }
            },
            Shape::Group(g) => collect_static_bodies(&g.children, out),
            _ => {},
        }
    }
}

fn static_text(tb: &TextBody) -> Option<String> {
    // Fields (slide number, date) on a layout are placeholders for the
    // slide's own value; their cached text is not the slide's.
    let has_text = tb
        .paragraphs
        .iter()
        .flat_map(|p| &p.content)
        .any(|c| matches!(c, TextContent::Run(r) if !r.text.trim().is_empty()));
    if !has_text {
        return None;
    }
    let text = extract_plain_text_from_body(tb);
    let text = text.trim();
    (!text.is_empty()).then(|| text.to_string())
}
