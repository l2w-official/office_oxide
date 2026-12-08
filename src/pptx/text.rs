use super::PptxDocument;
use super::shape::{
    GraphicContent, Shape, ShapePosition, Table, TableCell, TableRow, TextBody, TextContent,
};

impl PptxDocument {
    /// What was lost to the parts that could not be read, one warning for
    /// each part listed and one for the rest, as `Metadata::warnings` lists
    /// them and as every rendering writes them, with the kind of each: a
    /// part that held text is an unreadable part, one that holds none (a
    /// theme, a font) a repair, and the parts left out of the list a cut.
    /// Empty when every part read.
    pub(crate) fn unreadable_notices(&self) -> crate::core::notice::Notices {
        let mut out = crate::core::notice::Notices::new();
        for (part, err) in &self.unreadable_parts {
            out.push(
                crate::options::DamageKind::UnreadablePart,
                format!("skipped unreadable part {part}: {err}"),
            );
        }
        for (part, err) in &self.cosmetic_parts {
            out.push(
                crate::options::DamageKind::Recovered,
                format!("skipped unreadable part {part}: {err}"),
            );
        }
        if self.unreadable_parts_omitted > 0 {
            out.push(
                crate::options::DamageKind::Truncated,
                crate::core::unreadable::omitted_warning(self.unreadable_parts_omitted),
            );
        }
        out
    }

    /// The warnings for the unreadable parts that can change the text, and
    /// for the rest left out of the list: what every rendering writes in
    /// band. A part that holds no text (a theme, a font) is only in
    /// [`Self::unreadable_notices`].
    pub(crate) fn unreadable_text_warnings(&self) -> Vec<String> {
        self.unreadable_parts
            .iter()
            .map(|(part, err)| format!("skipped unreadable part {part}: {err}"))
            .chain(
                (self.unreadable_parts_omitted > 0).then(|| {
                    crate::core::unreadable::omitted_warning(self.unreadable_parts_omitted)
                }),
            )
            .collect()
    }

    /// Whether a part that can change the text could not be read.
    pub(crate) fn unreadable_loses_text(&self) -> bool {
        self.unreadable_parts_omitted > 0 || !self.unreadable_parts.is_empty()
    }

    /// Extract plain text from the entire presentation.
    ///
    /// Shapes are spatially sorted (top-to-bottom, left-to-right) per slide.
    /// Slides are separated by `\n\n---\n\n`.
    ///
    /// Text placed directly on a slide layout or master (outside
    /// placeholders) is part of each slide that shows it, after the slide's
    /// own text; see the [`super::layout`] module for how the text budget
    /// shares out between slides and copies.
    pub fn plain_text(&self) -> String {
        let _scale = crate::limits::InputSizeScope::new(self.input_bytes);
        let _text_scope = crate::limits::begin_copied_text_budget();
        let mut parts = Vec::new();
        // Notes shared by many slides are printed with each (see
        // `crate::limits`), so the slides' text is charged to the budget,
        // as are the layout and master copies (see `static_copy_plan`).
        // Each slide's text is read once, for the plan and for the output.
        let (slides, plan) = self.plan_slides();
        for (slide, kept) in slides.iter().zip(&plan.kept) {
            let text = slide.join(kept);
            if !text.is_empty() {
                parts.push(text);
            }
        }
        let notice = plan.notice();
        parts.extend(notice.clone());
        // The parts that could not be read, charged to the budget before
        // the budget's own notice is read.
        let unreadable = crate::core::unreadable::report_lines(
            &self.unreadable_text_warnings(),
            crate::core::unreadable::ReportTarget::Plain,
        );
        if !unreadable.is_empty() {
            parts.push(unreadable.join("\n"));
        }
        // Chart and SmartArt text is shared by the frames that name it and
        // copied into the output once per frame; past the copied-text budget
        // a frame's text is left out, and its slide with it (see
        // `plan_slides`). Both notices name the same budget: one is given.
        parts.extend(crate::limits::copied_text_notice().filter(|n| Some(n) != notice.as_ref()));
        parts.join(SLIDE_SEPARATOR)
    }

    /// Extract plain text from a single slide by index.
    pub fn slide_plain_text(&self, index: usize) -> Option<String> {
        let _scale = crate::limits::InputSizeScope::new(self.input_bytes);
        let _text_scope = crate::limits::begin_copied_text_budget();
        let mut text = self.slide_plain(index)?;
        if let Some(notice) = crate::limits::copied_text_notice() {
            text.push_str("\n\n");
            text.push_str(&notice);
        }
        Some(text)
    }

    /// [`Self::slide_plain_text`] within the copied-text budget the caller
    /// has begun, with every layout and master copy.
    fn slide_plain(&self, index: usize) -> Option<String> {
        let slide = self.slide_plain_parts(index)?;
        Some(slide.join(&vec![true; slide.copies.len()]))
    }

    /// A slide's plain text in its parts: its own text, and the layout and
    /// master static text copied onto it ([`Self::slide_static_bodies`]).
    fn slide_plain_parts(&self, index: usize) -> Option<SlidePlainParts<'_>> {
        let slide = self.slides.get(index)?;
        if let Some(ref err) = slide.parse_error {
            return Some(SlidePlainParts {
                head: vec![unreadable_slide_notice(&slide.name, err)],
                ..Default::default()
            });
        }
        let mut entries = Vec::new();
        let mut incomplete = false;
        collect_text_entries(&slide.shapes, &mut entries, &mut incomplete);
        entries.sort_by(|a, b| spatial_cmp(&a.0, &b.0));

        let head = entries
            .into_iter()
            .map(|(_, text)| text)
            .filter(|text| !text.is_empty())
            .collect();
        // The layout and master static text the slide shows, after its own.
        // Every body is listed, empty or not, so that its position matches
        // `slide_static_bodies` for the other renderers.
        let copies = self
            .slide_static_bodies(index)
            .into_iter()
            .map(|(body, _)| (plain_text_from_body(body), body))
            .collect();

        let mut tail = String::new();
        if let Some(ref notes) = slide.notes {
            let text = super::slide::extract_plain_text_from_body(notes);
            if !text.is_empty() {
                tail.push_str("\n\n[Notes]\n");
                tail.push_str(&text);
            }
        }
        // Slide comments are review content; `to_ir()` carries them as
        // endnotes, and this direct renderer dropped them — a slide whose
        // only content was its comments came back empty.
        for c in slide.comments() {
            tail.push_str("\n\n");
            tail.push_str(&comment_marker(c.author.as_deref()));
            tail.push_str(": ");
            tail.push_str(c.text.trim());
        }

        Some(SlidePlainParts {
            head,
            copies,
            tail,
            incomplete,
        })
    }

    /// Which slides, and which layout and master copies on each, the
    /// document's text budget keeps, decided once on the slides' plain text
    /// so that [`Self::plain_text`], [`Self::to_markdown`] and the IR keep
    /// the same slides and copies (see [`allot`]).
    pub(crate) fn static_copy_plan(&self) -> StaticCopyPlan {
        let _scale = crate::limits::InputSizeScope::new(self.input_bytes);
        // Chart and SmartArt text read here is charged to a budget of its
        // own, not to the caller's copies.
        let _text_scope = crate::limits::begin_copied_text_budget();
        self.plan_slides().1
    }

    /// [`Self::static_copy_plan`] within the copied-text budget the caller
    /// has begun, with the plain text of each slide it read: every slide it
    /// keeps, and the first it cuts.
    ///
    /// A slide's own text is its shapes' (chart and SmartArt frames'
    /// included), its notes' and its comments'. It is charged with the
    /// separator that sets it off from the slide before, which the output
    /// holds too. Chart and SmartArt text is shared by the frames that name
    /// it and charged to the copied-text budget as it is read; a frame whose
    /// text that budget refuses leaves its slide's own text incomplete, so
    /// that slide does not fit and the deck ends there.
    fn plan_slides(&self) -> (Vec<SlidePlainParts<'_>>, StaticCopyPlan) {
        // The cost of a copy of each body, by its address: a layout's or
        // master's body is copied onto many slides and converted once.
        let mut costs: std::collections::HashMap<usize, usize> = std::collections::HashMap::new();
        let mut budget = crate::limits::TextBudget::new();
        let mut slides = Vec::new();
        let mut parts = Vec::new();
        let mut own_total = 0usize;
        for i in 0..self.slides.len() {
            // The slides past the first whose own text does not fit are cut
            // (see `allot`): none is read.
            if own_total > budget.limit() {
                break;
            }
            let Some(slide) = self.slide_plain_parts(i) else {
                break;
            };
            let own = if slide.incomplete {
                usize::MAX
            } else {
                slide.own_chars().saturating_add(if i > 0 {
                    SLIDE_SEPARATOR.chars().count()
                } else {
                    0
                })
            };
            own_total = own_total.saturating_add(own);
            let copies = slide
                .copies
                .iter()
                .map(|(text, body)| {
                    Some(
                        *costs
                            .entry(std::ptr::from_ref::<TextBody>(body) as usize)
                            .or_insert_with(|| static_copy_cost(text, body)),
                    )
                })
                .collect();
            slides.push((own, copies));
            parts.push(slide);
        }
        let kept = allot(&mut budget, &slides);
        let plan = StaticCopyPlan {
            notice: budget.cut().then(|| budget.notice()),
            kept,
        };
        (parts, plan)
    }

    /// Convert the entire presentation to markdown.
    ///
    /// Layout and master static text is part of each slide that shows it,
    /// as for [`Self::plain_text`]. The slides and copies are those plain
    /// text keeps, held to the text budget again at their Markdown size.
    pub fn to_markdown(&self) -> String {
        let _scale = crate::limits::InputSizeScope::new(self.input_bytes);
        let _text_scope = crate::limits::begin_copied_text_budget();
        let mut parts = Vec::new();
        // The slides and layout and master copies plain text keeps, held to
        // the budget again at their Markdown size, which escapes and
        // emphasis markers can make several times their plain text: by the
        // same rule, every slide's own Markdown first, then each copy the
        // plan keeps when it fits what is left.
        let plan = self.static_copy_plan();
        let mut budget = crate::limits::TextBudget::new();
        let mut slides = Vec::new();
        let mut costs: Vec<(usize, Vec<Option<usize>>)> = Vec::new();
        let mut own_total = 0usize;
        for i in 0..plan.slides() {
            // As in `static_copy_plan`: past the first slide whose own
            // Markdown does not fit, none is rendered.
            if own_total > budget.limit() {
                break;
            }
            let slide = self
                .slide_markdown_parts(i, &|copy| plan.keeps(i, copy))
                .unwrap_or_default();
            // Its own Markdown and the blank line that sets it off from the
            // slide before. A frame's text the copied-text budget refused
            // leaves the slide incomplete: it does not fit, and the Markdown
            // ends there. A link target refused does not: the picture or
            // run is kept without it, and the budget's notice says so.
            let own = if slide.incomplete {
                usize::MAX
            } else {
                slide.own_chars().saturating_add(if i > 0 { 2 } else { 0 })
            };
            own_total = own_total.saturating_add(own);
            let copies = slide
                .copies
                .iter()
                .map(|md| {
                    md.as_ref().map(|md| {
                        if md.is_empty() {
                            0
                        } else {
                            md.chars().count() + 2
                        }
                    })
                })
                .collect();
            costs.push((own, copies));
            slides.push(slide);
        }
        let kept = allot(&mut budget, &costs);
        for (slide, kept) in slides.iter().zip(&kept) {
            parts.push(slide.join(kept));
        }
        // One notice for any cut: they all name the same budget.
        let notice = plan
            .notice()
            .or_else(|| budget.cut().then(|| budget.notice()));
        parts.extend(notice.clone());
        // The parts that could not be read, as in plain_text().
        let unreadable = crate::core::unreadable::report_lines(
            &self.unreadable_text_warnings(),
            crate::core::unreadable::ReportTarget::Markdown,
        );
        if !unreadable.is_empty() {
            parts.push(unreadable.join("\n\n"));
        }
        // A picture's link target is copied into the output once per picture;
        // past the copied-text budget the picture is named without it.
        parts.extend(crate::limits::copied_text_notice().filter(|n| Some(n) != notice.as_ref()));
        parts.join("\n\n")
    }

    /// Convert a single slide to markdown by index.
    pub fn slide_to_markdown(&self, index: usize) -> Option<String> {
        let _scale = crate::limits::InputSizeScope::new(self.input_bytes);
        let _text_scope = crate::limits::begin_copied_text_budget();
        let slide = self.slide_markdown_parts(index, &|_| true)?;
        let mut md = slide.join(&vec![true; slide.copies.len()]);
        if let Some(notice) = crate::limits::copied_text_notice() {
            md.push_str("\n\n");
            md.push_str(&notice);
        }
        Some(md)
    }

    /// A slide's Markdown in its parts, within the copied-text budget the
    /// caller has begun: its heading and own shapes, the layout and master
    /// static text copied onto it that `keep` names (one entry per body of
    /// [`Self::slide_static_bodies`], by position; `None` for one left
    /// out, which is never rendered), and its notes and comments.
    fn slide_markdown_parts(
        &self,
        index: usize,
        keep: &dyn Fn(usize) -> bool,
    ) -> Option<SlideMarkdownParts> {
        let slide = self.slides.get(index)?;
        if let Some(ref err) = slide.parse_error {
            return Some(SlideMarkdownParts {
                head: format!(
                    "## Slide {}\n\n{}",
                    index + 1,
                    unreadable_slide_notice(&slide.name, err)
                ),
                ..Default::default()
            });
        }
        let mut head = String::new();

        // Slide heading: use title placeholder text or "Slide N"
        let title = find_title_text(&slide.shapes);
        if let Some(ref title) = title {
            head.push_str(&format!("## {title}\n\n"));
        } else {
            head.push_str(&format!("## Slide {}\n\n", index + 1));
        }

        let mut entries = Vec::new();
        let mut incomplete = false;
        collect_markdown_entries(&slide.shapes, &mut entries, &mut incomplete);
        entries.sort_by(|a, b| spatial_cmp(&a.0, &b.0));

        for (_, md) in &entries {
            if !md.is_empty() {
                head.push_str(md);
                head.push_str("\n\n");
            }
        }
        // The layout and master static text the slide shows, after its own.
        let copies = self
            .slide_static_bodies(index)
            .into_iter()
            .enumerate()
            .map(|(copy, (body, _))| keep(copy).then(|| markdown_from_body(body)))
            .collect();

        let mut tail = String::new();
        if let Some(ref notes) = slide.notes {
            // Same `markdown_from_body` ordinary slide body text already
            // uses, so bold/italic/strikethrough/bullets in notes get
            // rendered too, not flattened to plain lines.
            // Labelled and quoted exactly as the IR renderer does.
            let md = markdown_from_body(notes);
            if !md.is_empty() {
                tail.push_str("> **Notes:**\n");
                for line in md.lines() {
                    tail.push_str("> ");
                    tail.push_str(line);
                    tail.push('\n');
                }
                tail.push('\n');
            }
        }
        for c in slide.comments() {
            tail.push_str(&format!(
                "> **{}:** {}\n\n",
                comment_marker(c.author.as_deref()),
                c.text.trim()
            ));
        }

        Some(SlideMarkdownParts {
            head,
            copies,
            tail,
            incomplete,
        })
    }
}

/// A slide's Markdown in parts (see `PptxDocument::slide_markdown_parts`).
#[derive(Debug, Default)]
struct SlideMarkdownParts {
    /// Its heading and its own shapes' Markdown, each block ended by a
    /// blank line.
    head: String,
    /// The layout and master static text copied onto it, one entry per body
    /// of `slide_static_bodies` (an empty body is an empty entry, one left
    /// out `None`).
    copies: Vec<Option<String>>,
    /// Its notes and comments, each block ended by a blank line.
    tail: String,
    /// Whether a chart or SmartArt frame's text was refused by the
    /// copied-text budget, leaving the slide's own Markdown incomplete.
    incomplete: bool,
}

impl SlideMarkdownParts {
    /// What the slide's own Markdown costs the budget: everything but the
    /// copies.
    fn own_chars(&self) -> usize {
        self.head.chars().count() + self.tail.chars().count()
    }

    /// The slide's Markdown with the copies `kept` says.
    fn join(&self, kept: &[bool]) -> String {
        let mut result = self.head.clone();
        for (md, _) in self
            .copies
            .iter()
            .zip(kept)
            .filter_map(|(md, keep)| md.as_ref().map(|md| (md, *keep)))
            .filter(|(md, keep)| *keep && !md.is_empty())
        {
            result.push_str(md);
            result.push_str("\n\n");
        }
        result.push_str(&self.tail);
        result.trim_end().to_string()
    }
}

/// What sets one slide's plain text off from the next.
const SLIDE_SEPARATOR: &str = "\n\n---\n\n";

/// A slide's plain text in parts (see `PptxDocument::slide_plain_parts`).
#[derive(Debug, Default)]
struct SlidePlainParts<'a> {
    /// Its own shapes' text, one entry per shape, in reading order.
    head: Vec<String>,
    /// The layout and master static text copied onto it, with its body, one
    /// entry per body of `slide_static_bodies` (an empty body is an empty
    /// entry).
    copies: Vec<(String, &'a TextBody)>,
    /// Its notes and comments, each led by its separator.
    tail: String,
    /// Whether a chart or SmartArt frame's text was refused by the
    /// copied-text budget, leaving the slide's own text incomplete.
    incomplete: bool,
}

impl SlidePlainParts<'_> {
    /// What the slide's own text costs the budget: everything but the copies.
    fn own_chars(&self) -> usize {
        self.head
            .iter()
            .map(|t| t.chars().count() + 2)
            .sum::<usize>()
            + self.tail.chars().count()
    }

    /// The slide's text with the copies `kept` says.
    fn join(&self, kept: &[bool]) -> String {
        let mut parts: Vec<&str> = self.head.iter().map(String::as_str).collect();
        parts.extend(
            self.copies
                .iter()
                .zip(kept)
                .filter(|((text, _), keep)| **keep && !text.is_empty())
                .map(|((text, _), _)| text.as_str()),
        );
        let mut result = parts.join("\n\n");
        result.push_str(&self.tail);
        result
    }
}

/// Share `budget` out over a deck's slides, each given as the cost of its
/// own text and of each layout or master copy on it (`None` for a copy that
/// is not offered): the slides kept, from the first, and for each the copies
/// it keeps.
///
/// Every slide's own text is charged first, in slide order, and the deck
/// ends at the first slide whose own text does not fit. Only then is each
/// copy on the slides kept charged, in slide order, when it fits what is
/// left; one that does not fit is left off its slide alone, spending
/// nothing. So no copy, fitting or not, ever takes a slide's own text off
/// the budget. A copy that costs nothing (an empty body) is kept.
fn allot(
    budget: &mut crate::limits::TextBudget,
    slides: &[(usize, Vec<Option<usize>>)],
) -> Vec<Vec<bool>> {
    let kept = slides
        .iter()
        .take_while(|(own, _)| budget.charge_if_fits(*own))
        .count();
    slides
        .get(..kept)
        .unwrap_or_default()
        .iter()
        .map(|(_, copies)| {
            copies
                .iter()
                .map(|cost| cost.is_some_and(|cost| cost == 0 || budget.charge_if_fits(cost)))
                .collect()
        })
        .collect()
}

/// What a copy of a layout's or master's `body` (plain text `text`) costs
/// the budget, charged like a shared notes body copied into the IR: the
/// size of its converted form, which holds its formatting and link targets
/// as well as its text, so no rendering can multiply a small text with much
/// formatting without bound. Nothing for a body that converts to nothing.
fn static_copy_cost(text: &str, body: &TextBody) -> usize {
    let mut converted = Vec::new();
    crate::convert_pptx::convert_text_body(body, &mut converted);
    if converted.is_empty() {
        return 0;
    }
    serde_json::to_vec(&converted)
        .map_or(usize::MAX, |v| v.len())
        .max(text.chars().count() + 2)
}

/// The slides of a deck the text budget keeps, and which layout and master
/// copies each carries (see `PptxDocument::static_copy_plan`).
#[derive(Debug)]
pub(crate) struct StaticCopyPlan {
    /// Per slide kept: whether each body of `slide_static_bodies` is.
    kept: Vec<Vec<bool>>,
    /// The truncation notice, when a slide or a copy was left out.
    notice: Option<String>,
}

impl StaticCopyPlan {
    /// How many slides, from the first, the budget keeps.
    pub(crate) fn slides(&self) -> usize {
        self.kept.len()
    }

    /// Whether each body of slide `slide`'s `slide_static_bodies` is kept;
    /// empty for a slide past [`Self::slides`].
    fn kept(&self, slide: usize) -> &[bool] {
        self.kept.get(slide).map_or(&[], Vec::as_slice)
    }

    /// Whether slide `slide` carries its `copy`th layout or master body.
    pub(crate) fn keeps(&self, slide: usize, copy: usize) -> bool {
        self.kept(slide).get(copy).copied().unwrap_or(false)
    }

    /// The truncation notice, when anything was left out.
    pub(crate) fn notice(&self) -> Option<String> {
        self.notice.clone()
    }
}

// ---------------------------------------------------------------------------
// Spatial sorting
// ---------------------------------------------------------------------------

fn spatial_cmp(a: &Option<ShapePosition>, b: &Option<ShapePosition>) -> std::cmp::Ordering {
    match (a, b) {
        (Some(a), Some(b)) => a.y.cmp(&b.y).then(a.x.cmp(&b.x)),
        (Some(_), None) => std::cmp::Ordering::Less,
        (None, Some(_)) => std::cmp::Ordering::Greater,
        (None, None) => std::cmp::Ordering::Equal,
    }
}

// ---------------------------------------------------------------------------
// Plain text collection
// ---------------------------------------------------------------------------

/// Collect (position, plain_text) entries from shapes, recursing into groups.
///
/// `incomplete` is set when a chart or SmartArt frame's text is refused by
/// the copied-text budget: the slide's own text is then not whole.
fn collect_text_entries(
    shapes: &[Shape],
    entries: &mut Vec<(Option<ShapePosition>, String)>,
    incomplete: &mut bool,
) {
    for shape in shapes {
        match shape {
            Shape::AutoShape(auto) => {
                if let Some(ref tb) = auto.text_body {
                    let text = plain_text_from_body(tb);
                    if !text.is_empty() {
                        entries.push((auto.position.clone(), text));
                    }
                }
            },
            Shape::Picture(pic) => {
                // A picture's description is a placeholder, bracketed as
                // the IR's `plain_text()` renders it; unmarked, it read as
                // slide text (no reference extractor shows it at all).
                if let Some(ref alt) = pic.alt_text {
                    let alt = alt.split_whitespace().collect::<Vec<_>>().join(" ");
                    if !alt.is_empty() {
                        entries.push((pic.position.clone(), format!("[{alt}]")));
                    }
                }
            },
            Shape::Group(grp) => {
                collect_text_entries(&grp.children, entries, incomplete);
            },
            Shape::GraphicFrame(gf) => match &gf.content {
                GraphicContent::Table(tbl) => {
                    let text = plain_text_from_table(tbl);
                    if !text.is_empty() {
                        entries.push((gf.position.clone(), text));
                    }
                },
                // SmartArt and embedded-chart text: `Document::plain_text()`
                // dispatches here, a separate path from `to_ir()` (which
                // already reads `GraphicContent::Text` correctly) — the
                // same dual-renderer gap already hit for XLS dates
                // and XLSX formulas, this time for chart text.
                GraphicContent::Text(lines) => {
                    // Joined text is a copy of the part's shared lines:
                    // charged before it is made.
                    let text =
                        if crate::limits::charge_copied_text(super::shape::lines_cost(lines, 1)) {
                            lines.join("\n")
                        } else {
                            *incomplete = true;
                            String::new()
                        };
                    if !text.is_empty() {
                        entries.push((gf.position.clone(), text));
                    }
                },
                // An OLE object has no text; its preview is a picture.
                GraphicContent::OleObject(_) | GraphicContent::Unknown => {},
            },
            Shape::Connector(_) => {},
        }
    }
}

/// The text standing in for a slide whose part could not be read — the
/// same notice on every rendering surface.
pub(crate) fn unreadable_slide_notice(part: &str, err: &str) -> String {
    format!("[unreadable slide {part:?}: {err}]")
}

/// `Comment (Author)` — the label the IR's endnote carries as its marker.
fn comment_marker(author: Option<&str>) -> String {
    match author {
        Some(a) => format!("Comment ({a})"),
        None => "Comment".to_string(),
    }
}

fn plain_text_from_body(body: &TextBody) -> String {
    let mut parts = Vec::new();
    for para in &body.paragraphs {
        let mut para_text = String::new();
        for content in &para.content {
            match content {
                TextContent::Run(run) => para_text.push_str(&run.text),
                TextContent::LineBreak => para_text.push('\n'),
                TextContent::Field(field) => para_text.push_str(&field.text),
            }
        }
        parts.push(para_text);
    }
    parts.join("\n")
}

/// Resolve `grid_span`/`row_span` into a proper 2-D grid, so a merged
/// cell's neighbours land at their true column position instead of
/// shifting left to fill the gap. Mirrors `ir_render.rs::table_grid`
/// exactly — this crate hit the identical "flat cell list, not a grid"
/// bug shape a third time here, on PPTX's own default text/markdown
/// renderers, after DOCX's read side and the write path.
fn pptx_table_grid(table: &Table) -> Vec<Vec<Option<&TableCell>>> {
    // A raw PPTX row's `cells` includes h_merge/v_merge *continuation*
    // placeholders alongside the real, span-owning cell — unlike the IR's
    // `Table`, which never carries them at all (convert_pptx_table drops
    // them before building `TableRow`). Summing every cell's grid_span,
    // continuation placeholders included, double-counted the columns a
    // merge already covers.
    fn real_cells(r: &TableRow) -> impl Iterator<Item = &TableCell> {
        r.cells.iter().filter(|c| !c.h_merge && !c.v_merge)
    }
    let cell_total: usize = table.rows.iter().map(|r| real_cells(r).count()).sum();
    let width = table
        .rows
        .iter()
        .map(|r| {
            real_cells(r)
                .map(|c| c.grid_span.max(1) as usize)
                .sum::<usize>()
        })
        .max()
        .unwrap_or(0)
        .min(cell_total.saturating_mul(1_000).max(1));
    let mut grid: Vec<Vec<Option<&TableCell>>> = vec![vec![None; width]; table.rows.len()];
    let mut covered: Vec<Vec<bool>> = vec![vec![false; width]; table.rows.len()];

    for (r, row) in table.rows.iter().enumerate() {
        let mut c = 0usize;
        for cell in &row.cells {
            if cell.h_merge || cell.v_merge {
                continue;
            }
            while c < width && covered[r][c] {
                c += 1;
            }
            if c >= width {
                break;
            }
            grid[r][c] = Some(cell);
            let cs = cell.grid_span.max(1) as usize;
            let rs = cell.row_span.max(1) as usize;
            for dr in 0..rs {
                for dc in 0..cs {
                    if r + dr < covered.len() && c + dc < width {
                        covered[r + dr][c + dc] = true;
                    }
                }
            }
            c += cs;
        }
    }
    grid
}

fn cell_plain_text(cell: &TableCell) -> String {
    cell.text_body
        .as_ref()
        .map(plain_text_from_body)
        .unwrap_or_default()
}

fn plain_text_from_table(table: &Table) -> String {
    let grid = pptx_table_grid(table);
    let rows: Vec<String> = grid
        .iter()
        .map(|row| {
            row.iter()
                .map(|slot| slot.map(cell_plain_text).unwrap_or_default())
                .collect::<Vec<_>>()
                .join("\t")
        })
        .collect();
    rows.join("\n")
}

// ---------------------------------------------------------------------------
// Markdown collection
// ---------------------------------------------------------------------------

/// Collect (position, Markdown) entries from shapes, recursing into groups.
///
/// `incomplete` is set when a chart or SmartArt frame's text is refused by
/// the copied-text budget. A picture's link target refused is not: the
/// picture is still named, by its description, without it.
fn collect_markdown_entries(
    shapes: &[Shape],
    entries: &mut Vec<(Option<ShapePosition>, String)>,
    incomplete: &mut bool,
) {
    for shape in shapes {
        match shape {
            Shape::AutoShape(auto) => {
                // Skip title placeholder — already used as heading
                if auto
                    .placeholder
                    .as_ref()
                    .is_some_and(|ph| is_title_placeholder(ph.ph_type.as_deref()))
                {
                    continue;
                }
                if let Some(ref tb) = auto.text_body {
                    let md = markdown_from_body(tb);
                    if !md.is_empty() {
                        entries.push((auto.position.clone(), md));
                    }
                }
            },
            Shape::Picture(pic) => {
                let alt = pic.alt_text.as_deref().unwrap_or("");
                // A linked picture has a real, addressable source.
                let src = pic
                    .link_target
                    .as_deref()
                    .filter(|u| crate::limits::charge_copied_text(u.len()))
                    .and_then(crate::ir_render::safe_url)
                    .map(|u| crate::ir_render::escape_markdown_url(&u))
                    .unwrap_or_default();
                if !alt.is_empty() || !src.is_empty() {
                    entries.push((
                        pic.position.clone(),
                        format!("![{}]({src})", crate::core::markdown::image_alt(alt)),
                    ));
                }
            },
            Shape::Group(grp) => {
                collect_markdown_entries(&grp.children, entries, incomplete);
            },
            Shape::GraphicFrame(gf) => match &gf.content {
                GraphicContent::Table(tbl) => {
                    let md = markdown_table(tbl);
                    if !md.is_empty() {
                        entries.push((gf.position.clone(), md));
                    }
                },
                GraphicContent::Text(lines) => {
                    let md =
                        if crate::limits::charge_copied_text(super::shape::lines_cost(lines, 1)) {
                            lines.join("\n")
                        } else {
                            *incomplete = true;
                            String::new()
                        };
                    if !md.is_empty() {
                        entries.push((gf.position.clone(), md));
                    }
                },
                // An OLE object has no text; its preview is a picture.
                GraphicContent::OleObject(_) | GraphicContent::Unknown => {},
            },
            Shape::Connector(_) => {},
        }
    }
}

/// A text body as markdown, through the same block conversion and
/// renderer `to_ir()` uses: which paragraphs are list items, how runs of
/// them nest and number, and how blocks are separated are decided in one
/// place. This renderer used to mark only indented paragraphs as bullets,
/// so a level-0 bulleted list rendered as plain lines, numbered items lost
/// their numbers, and the result disagreed with the IR markdown.
fn markdown_from_body(body: &TextBody) -> String {
    let mut elements = Vec::new();
    crate::convert_pptx::convert_text_body(body, &mut elements);
    crate::ir_render::render_blocks_markdown(&elements)
}

fn markdown_table(table: &Table) -> String {
    if table.rows.is_empty() {
        return String::new();
    }

    let grid = pptx_table_grid(table);
    let col_count = grid.first().map(Vec::len).unwrap_or(0);
    if col_count == 0 {
        return String::new();
    }
    let md_rows: Vec<Vec<String>> = grid
        .iter()
        .map(|row| {
            row.iter()
                .map(|slot| {
                    slot.map(|cell| {
                        cell.text_body
                            .as_ref()
                            .map(|tb| crate::core::markdown::escape_cell(&plain_text_from_body(tb)))
                            .unwrap_or_default()
                    })
                    .unwrap_or_default()
                })
                .collect()
        })
        .collect();

    let mut result = String::new();

    // Header row
    if let Some(header) = md_rows.first() {
        result.push('|');
        for cell in header {
            result.push_str(&format!(" {cell} |"));
        }
        result.push('\n');

        // Separator
        result.push('|');
        for _ in 0..col_count {
            result.push_str(" --- |");
        }
        result.push('\n');
    }

    // Data rows
    for row in md_rows.iter().skip(1) {
        result.push('|');
        for cell in row {
            result.push_str(&format!(" {cell} |"));
        }
        result.push('\n');
    }

    // Remove trailing newline
    if result.ends_with('\n') {
        result.pop();
    }

    result
}

// ---------------------------------------------------------------------------
// Title extraction
// ---------------------------------------------------------------------------

fn is_title_placeholder(ph_type: Option<&str>) -> bool {
    matches!(ph_type, Some("title" | "ctrTitle"))
}

fn find_title_text(shapes: &[Shape]) -> Option<String> {
    for shape in shapes {
        match shape {
            Shape::AutoShape(auto)
                if auto
                    .placeholder
                    .as_ref()
                    .is_some_and(|ph| is_title_placeholder(ph.ph_type.as_deref())) =>
            {
                if let Some(ref tb) = auto.text_body {
                    let text = plain_text_from_body(tb);
                    if !text.is_empty() {
                        return Some(text);
                    }
                }
            },
            Shape::Group(grp) => {
                if let Some(title) = find_title_text(&grp.children) {
                    return Some(title);
                }
            },
            _ => {},
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use crate::pptx::PptxDocument;
    use crate::pptx::presentation::PresentationInfo;
    use crate::pptx::shape::*;
    use crate::pptx::slide::Slide;

    fn make_doc(slides: Vec<Slide>) -> PptxDocument {
        PptxDocument {
            slide_pictures: Vec::new(),
            lazy_pictures: false,
            input_bytes: 0,
            core_properties: None,
            app_properties: None,
            package_properties: Default::default(),
            has_macros: false,
            presentation: PresentationInfo {
                slides: Vec::new(),
                slide_size: None,
            },
            slides,
            theme: None,
            embedded_fonts: Vec::new(),
            unreadable_parts: Vec::new(),
            unreadable_parts_omitted: 0,
            cosmetic_parts: Vec::new(),
            layouts: Vec::new(),
            masters: Vec::new(),
        }
    }

    /// One `TextBody` paragraph per line — mirrors what a real notes
    /// slide's body placeholder parses into.
    fn notes_body(lines: &[&str]) -> TextBody {
        TextBody {
            paragraphs: lines
                .iter()
                .map(|line| TextParagraph {
                    level: 0,
                    alignment: None,
                    space_before_hundredths_pt: None,
                    content: vec![TextContent::Run(TextRun {
                        text: line.to_string(),
                        bold: None,
                        italic: None,
                        strikethrough: false,
                        hyperlink: None,
                        font_size_hundredths_pt: None,
                        color_rgb: None,
                        ..Default::default()
                    })],
                    ..Default::default()
                })
                .collect(),
        }
    }

    fn text_shape(name: &str, text: &str, x: i64, y: i64) -> Shape {
        Shape::AutoShape(AutoShape {
            id: 1,
            name: name.to_string(),
            alt_text: None,
            position: Some(ShapePosition {
                x,
                y,
                cx: 1000,
                cy: 500,
            }),
            text_body: Some(TextBody {
                paragraphs: vec![TextParagraph {
                    level: 0,
                    alignment: None,
                    space_before_hundredths_pt: None,
                    content: vec![TextContent::Run(TextRun {
                        text: text.to_string(),
                        bold: None,
                        italic: None,
                        strikethrough: false,
                        hyperlink: None,
                        font_size_hundredths_pt: None,
                        color_rgb: None,
                        ..Default::default()
                    })],
                    ..Default::default()
                }],
            }),
            placeholder: None,
            hyperlink: None,
        })
    }

    fn title_shape(text: &str) -> Shape {
        Shape::AutoShape(AutoShape {
            id: 1,
            name: "Title".to_string(),
            alt_text: None,
            position: Some(ShapePosition {
                x: 0,
                y: 0,
                cx: 9000,
                cy: 1000,
            }),
            text_body: Some(TextBody {
                paragraphs: vec![TextParagraph {
                    level: 0,
                    alignment: None,
                    space_before_hundredths_pt: None,
                    content: vec![TextContent::Run(TextRun {
                        text: text.to_string(),
                        bold: None,
                        italic: None,
                        strikethrough: false,
                        hyperlink: None,
                        font_size_hundredths_pt: None,
                        color_rgb: None,
                        ..Default::default()
                    })],
                    ..Default::default()
                }],
            }),
            placeholder: Some(PlaceholderInfo {
                ph_type: Some("title".to_string()),
                idx: Some(0),
            }),
            hyperlink: None,
        })
    }

    #[test]
    fn test_spatial_sort_order() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![
                text_shape("Bottom", "bottom text", 100, 5000),
                text_shape("Top", "top text", 200, 100),
                text_shape("Middle", "middle text", 50, 2500),
            ],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let text = doc.slide_plain_text(0).unwrap();
        assert_eq!(text, "top text\n\nmiddle text\n\nbottom text");
    }

    #[test]
    fn test_plain_text_with_notes() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![text_shape("Text", "Hello", 0, 0)],
            notes: Some(std::sync::Arc::new(notes_body(&["Speaker notes"]))),
            background_rgb: None,
            ..Default::default()
        }]);

        let text = doc.slide_plain_text(0).unwrap();
        assert_eq!(text, "Hello\n\n[Notes]\nSpeaker notes");
    }

    #[test]
    fn test_plain_text_multi_slide() {
        let doc = make_doc(vec![
            Slide {
                name: String::new(),
                shapes: vec![text_shape("A", "Slide one", 0, 0)],
                notes: None,
                background_rgb: None,
                ..Default::default()
            },
            Slide {
                name: String::new(),
                shapes: vec![text_shape("B", "Slide two", 0, 0)],
                notes: None,
                background_rgb: None,
                ..Default::default()
            },
        ]);

        let text = doc.plain_text();
        assert_eq!(text, "Slide one\n\n---\n\nSlide two");
    }

    #[test]
    fn test_markdown_with_title() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![
                title_shape("My Title"),
                text_shape("Body", "Body text", 0, 2000),
            ],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(md.starts_with("## My Title\n\n"));
        assert!(md.contains("Body text"));
        // Title should not be duplicated in body
        assert_eq!(md.matches("My Title").count(), 1);
    }

    #[test]
    fn test_markdown_formatting() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![Shape::AutoShape(AutoShape {
                id: 1,
                name: "Text".to_string(),
                alt_text: None,
                position: Some(ShapePosition {
                    x: 0,
                    y: 0,
                    cx: 1000,
                    cy: 500,
                }),
                text_body: Some(TextBody {
                    paragraphs: vec![TextParagraph {
                        level: 0,
                        alignment: None,
                        space_before_hundredths_pt: None,
                        content: vec![
                            TextContent::Run(TextRun {
                                text: "bold".to_string(),
                                bold: Some(true),
                                italic: None,
                                strikethrough: false,
                                hyperlink: None,
                                font_size_hundredths_pt: None,
                                color_rgb: None,
                                ..Default::default()
                            }),
                            TextContent::Run(TextRun {
                                text: " and ".to_string(),
                                bold: None,
                                italic: None,
                                strikethrough: false,
                                hyperlink: None,
                                font_size_hundredths_pt: None,
                                color_rgb: None,
                                ..Default::default()
                            }),
                            TextContent::Run(TextRun {
                                text: "italic".to_string(),
                                bold: None,
                                italic: Some(true),
                                strikethrough: false,
                                hyperlink: None,
                                font_size_hundredths_pt: None,
                                color_rgb: None,
                                ..Default::default()
                            }),
                        ],
                        ..Default::default()
                    }],
                }),
                placeholder: None,
                hyperlink: None,
            })],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(md.contains("**bold** and *italic*"));
    }

    #[test]
    fn test_markdown_notes_blockquote() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![text_shape("Text", "Content", 0, 0)],
            notes: Some(std::sync::Arc::new(notes_body(&["Note line 1", "Note line 2"]))),
            background_rgb: None,
            ..Default::default()
        }]);

        let md = doc.slide_to_markdown(0).unwrap();
        // Two note paragraphs: two blocks inside one labelled quote, laid
        // out as the IR renderer lays them out.
        assert!(md.contains("> **Notes:**\n> Note line 1\n> \n> Note line 2"), "{md}");
        let ir = crate::convert_pptx::pptx_to_ir(&doc).to_markdown();
        assert!(ir.contains("> **Notes:**\n> Note line 1\n> \n> Note line 2"), "{ir}");
    }

    /// Speaker notes used to be flattened to plain text
    /// before ever reaching a renderer, so a bold run in notes rendered
    /// as plain text even though the identical formatting survives for
    /// ordinary slide body text via the same `TextRun`/`markdown_run`
    /// path.
    #[test]
    fn test_markdown_notes_preserve_bold_formatting() {
        let notes = TextBody {
            paragraphs: vec![TextParagraph {
                level: 0,
                alignment: None,
                space_before_hundredths_pt: None,
                content: vec![TextContent::Run(TextRun {
                    text: "THIS LINE IS BOLD".to_string(),
                    bold: Some(true),
                    italic: None,
                    strikethrough: false,
                    hyperlink: None,
                    font_size_hundredths_pt: None,
                    color_rgb: None,
                    ..Default::default()
                })],
                ..Default::default()
            }],
        };
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![text_shape("Text", "Content", 0, 0)],
            notes: Some(std::sync::Arc::new(notes)),
            background_rgb: None,
            ..Default::default()
        }]);

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(
            md.contains("> **THIS LINE IS BOLD**"),
            "bold formatting must survive in notes markdown: {md:?}"
        );
    }

    #[test]
    fn test_markdown_table() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![Shape::GraphicFrame(GraphicFrame {
                id: 1,
                name: "Table".to_string(),
                position: Some(ShapePosition {
                    x: 0,
                    y: 0,
                    cx: 9000,
                    cy: 3000,
                }),
                content: GraphicContent::Table(Table {
                    first_row_header: true,
                    last_row_header: false,
                    rows: vec![
                        TableRow {
                            cells: vec![
                                TableCell {
                                    text_body: Some(TextBody {
                                        paragraphs: vec![TextParagraph {
                                            level: 0,
                                            alignment: None,
                                            space_before_hundredths_pt: None,
                                            content: vec![TextContent::Run(TextRun {
                                                text: "H1".to_string(),
                                                bold: None,
                                                italic: None,
                                                strikethrough: false,
                                                hyperlink: None,
                                                font_size_hundredths_pt: None,
                                                color_rgb: None,
                                                ..Default::default()
                                            })],
                                            ..Default::default()
                                        }],
                                    }),
                                    grid_span: 1,
                                    row_span: 1,
                                    h_merge: false,
                                    v_merge: false,
                                },
                                TableCell {
                                    text_body: Some(TextBody {
                                        paragraphs: vec![TextParagraph {
                                            level: 0,
                                            alignment: None,
                                            space_before_hundredths_pt: None,
                                            content: vec![TextContent::Run(TextRun {
                                                text: "H2".to_string(),
                                                bold: None,
                                                italic: None,
                                                strikethrough: false,
                                                hyperlink: None,
                                                font_size_hundredths_pt: None,
                                                color_rgb: None,
                                                ..Default::default()
                                            })],
                                            ..Default::default()
                                        }],
                                    }),
                                    grid_span: 1,
                                    row_span: 1,
                                    h_merge: false,
                                    v_merge: false,
                                },
                            ],
                        },
                        TableRow {
                            cells: vec![
                                TableCell {
                                    text_body: Some(TextBody {
                                        paragraphs: vec![TextParagraph {
                                            level: 0,
                                            alignment: None,
                                            space_before_hundredths_pt: None,
                                            content: vec![TextContent::Run(TextRun {
                                                text: "A".to_string(),
                                                bold: None,
                                                italic: None,
                                                strikethrough: false,
                                                hyperlink: None,
                                                font_size_hundredths_pt: None,
                                                color_rgb: None,
                                                ..Default::default()
                                            })],
                                            ..Default::default()
                                        }],
                                    }),
                                    grid_span: 1,
                                    row_span: 1,
                                    h_merge: false,
                                    v_merge: false,
                                },
                                TableCell {
                                    text_body: Some(TextBody {
                                        paragraphs: vec![TextParagraph {
                                            level: 0,
                                            alignment: None,
                                            space_before_hundredths_pt: None,
                                            content: vec![TextContent::Run(TextRun {
                                                text: "B".to_string(),
                                                bold: None,
                                                italic: None,
                                                strikethrough: false,
                                                hyperlink: None,
                                                font_size_hundredths_pt: None,
                                                color_rgb: None,
                                                ..Default::default()
                                            })],
                                            ..Default::default()
                                        }],
                                    }),
                                    grid_span: 1,
                                    row_span: 1,
                                    h_merge: false,
                                    v_merge: false,
                                },
                            ],
                        },
                    ],
                }),
            })],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(md.contains("| H1 | H2 |"));
        assert!(md.contains("| --- | --- |"));
        assert!(md.contains("| A | B |"));
    }

    fn text_cell(
        text: &str,
        grid_span: u32,
        row_span: u32,
        h_merge: bool,
        v_merge: bool,
    ) -> TableCell {
        let text_body = if h_merge || v_merge {
            None
        } else {
            Some(TextBody {
                paragraphs: vec![TextParagraph {
                    level: 0,
                    alignment: None,
                    space_before_hundredths_pt: None,
                    content: vec![TextContent::Run(TextRun {
                        text: text.to_string(),
                        bold: None,
                        italic: None,
                        strikethrough: false,
                        hyperlink: None,
                        font_size_hundredths_pt: None,
                        color_rgb: None,
                        ..Default::default()
                    })],
                    ..Default::default()
                }],
            })
        };
        TableCell {
            text_body,
            grid_span,
            row_span,
            h_merge,
            v_merge,
        }
    }

    /// merged-cell tables rendered with the wrong column
    /// count and shifted/misaligned content: both plain_text_from_table
    /// and markdown_table filtered out h_merge/v_merge continuation
    /// cells and then just pushed the *remaining* cells into a flat
    /// list (`col_count = cells.len()`), with no grid/covered-position
    /// tracking — the same "flat cell list, not a grid" bug shape
    /// already found and fixed for DOCX's read side and write
    /// path. A 2x2 grid where row 0's first cell spans both
    /// columns must still show row 1's two cells at their true
    /// positions, with row 0's merged cell's content followed by one
    /// blank slot, not shifted left.
    #[test]
    fn test_markdown_and_plain_text_tables_handle_merged_cells() {
        let table = Table {
            first_row_header: false,
            last_row_header: false,
            rows: vec![
                TableRow {
                    cells: vec![
                        text_cell("Merged", 2, 1, false, false),
                        text_cell("", 1, 1, true, false),
                    ],
                },
                TableRow {
                    cells: vec![
                        text_cell("A", 1, 1, false, false),
                        text_cell("B", 1, 1, false, false),
                    ],
                },
            ],
        };
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![Shape::GraphicFrame(super::super::shape::GraphicFrame {
                id: 1,
                name: "Table".to_string(),
                position: Some(ShapePosition {
                    x: 0,
                    y: 0,
                    cx: 9000,
                    cy: 3000,
                }),
                content: GraphicContent::Table(table),
            })],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let plain = doc.slide_plain_text(0).unwrap();
        assert!(
            plain.contains("A\tB"),
            "row 1's cells must stay at their true columns: {plain:?}"
        );

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(md.contains("| Merged |  |"), "row 0 must show 2 columns: {md:?}");
        assert!(md.contains("| A | B |"), "row 1 must not shift left: {md:?}");
    }

    /// `Document::plain_text()`/`to_markdown()` dispatch to this module, a
    /// separate path from `to_ir()` (which already read
    /// `GraphicContent::Text` correctly). `GraphicContent::Text` covers
    /// both SmartArt and embedded-chart text — neither reached
    /// plain_text/markdown before this fix.
    #[test]
    fn test_graphic_content_text_reaches_plain_text_and_markdown() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![Shape::GraphicFrame(super::super::shape::GraphicFrame {
                id: 1,
                name: "Chart".to_string(),
                position: Some(ShapePosition {
                    x: 0,
                    y: 0,
                    cx: 9000,
                    cy: 3000,
                }),
                content: GraphicContent::Text(std::sync::Arc::from(vec![
                    "Title: Dollars per Group".to_string(),
                    "Categories: Group 1, Group 2".to_string(),
                ])),
            })],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let plain = doc.slide_plain_text(0).unwrap();
        assert!(plain.contains("Dollars per Group"), "plain: {plain:?}");
        assert!(plain.contains("Group 1, Group 2"), "plain: {plain:?}");

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(md.contains("Dollars per Group"), "markdown: {md:?}");
    }

    #[test]
    fn test_markdown_hyperlink() {
        let doc = make_doc(vec![Slide {
            name: String::new(),
            shapes: vec![Shape::AutoShape(AutoShape {
                id: 1,
                name: "Text".to_string(),
                alt_text: None,
                position: Some(ShapePosition {
                    x: 0,
                    y: 0,
                    cx: 1000,
                    cy: 500,
                }),
                text_body: Some(TextBody {
                    paragraphs: vec![TextParagraph {
                        level: 0,
                        alignment: None,
                        space_before_hundredths_pt: None,
                        content: vec![TextContent::Run(TextRun {
                            text: "Click here".to_string(),
                            bold: None,
                            italic: None,
                            strikethrough: false,
                            hyperlink: Some(HyperlinkInfo {
                                target: HyperlinkTarget::External("https://example.com".into()),
                                tooltip: None,
                            }),
                            font_size_hundredths_pt: None,
                            color_rgb: None,
                            ..Default::default()
                        })],
                        ..Default::default()
                    }],
                }),
                placeholder: None,
                hyperlink: None,
            })],
            notes: None,
            background_rgb: None,
            ..Default::default()
        }]);

        let md = doc.slide_to_markdown(0).unwrap();
        assert!(md.contains("[Click here](https://example.com)"));
    }
}
