//! The rule every legacy `.ppt` rendering keeps under the text budget,
//! checked over a family of decks and every budget from nothing to more
//! than the whole deck, rather than one budget per defect.
//!
//! The rule: a slide's own text (its shapes and the notes page it names) is
//! charged first, slide by slide, and the deck ends at the first slide
//! whose own text does not fit; a notes page no kept slide names costs
//! nothing. Then the copies on each slide kept ([MS-PPT] header and footer
//! text, the master's static text under `SlideAtom.slideFlags.fMasterObjects`,
//! the notes page's header and footer) are charged in slide order, each
//! when it fits what is left. Plain text, Markdown and the IR keep the same
//! slides and copies; Markdown is held to the budget again at its own size
//! and may cut more, saying so.
//!
//! Its own file: it changes the process-wide text limit, which a `.ppt` is
//! read under. The decks are built in code (AGENTS.md rule 4).

mod common;

use std::collections::BTreeMap;
use std::io::Cursor;

use common::LimitScope;
use common::ppt::*;
use office_oxide::limits::{max_text_chars, set_max_text_chars};
use office_oxide::{Document, DocumentFormat};

const HF_HAS_HEADER: u16 = 0x10;
const HF_HAS_FOOTER: u16 = 0x20;

/// Every text in these decks is made of tokens, `Q` and lowercase letters
/// and digits, so a token survives Markdown's escapes and can be found in
/// any rendering. Shape tokens start `Qs`, notes `Qn`, an orphan notes
/// page's `Qo`; every copy's start `Qm`.
fn tokens(text: &str) -> Vec<String> {
    let mut out = Vec::new();
    let mut chars = text.char_indices().peekable();
    while let Some((i, c)) = chars.next() {
        if c != 'Q' {
            continue;
        }
        let mut end = i + 1;
        while let Some(&(j, d)) = chars.peek() {
            if d.is_ascii_lowercase() || d.is_ascii_digit() {
                end = j + d.len_utf8();
                chars.next();
            } else {
                break;
            }
        }
        if end > i + 1 {
            out.push(text[i..end].to_string());
        }
    }
    out
}

fn bag<'a>(tokens: impl IntoIterator<Item = &'a String>) -> BTreeMap<String, usize> {
    let mut out = BTreeMap::new();
    for t in tokens {
        *out.entry(t.clone()).or_insert(0) += 1;
    }
    out
}

fn is_copy(t: &str) -> bool {
    t.starts_with("Qm")
}

fn is_notes(t: &str) -> bool {
    t.starts_with("Qn")
}

struct DeckSpec {
    name: &'static str,
    slides: Vec<PptSlide>,
    /// Each slide's own tokens: its shapes' and its attached notes'.
    own: Vec<Vec<String>>,
    masters: Vec<String>,
    /// The deck's slide footer and its notes pages' header, when shown.
    footer: Option<String>,
    notes_header: Option<String>,
}

impl DeckSpec {
    /// The deck without the notes pages that no slide up to `cut` (the first
    /// slide cut) names: what is left when those pages cost nothing.
    fn notes_only_before(&self, cut: usize) -> Vec<u8> {
        let mut slides = self.slides.clone();
        for (i, s) in slides.iter_mut().enumerate() {
            if s.notes_orphan || i > cut {
                s.notes = None;
            }
        }
        DeckSpec {
            name: self.name,
            slides,
            own: self.own.clone(),
            masters: self.masters.clone(),
            footer: self.footer.clone(),
            notes_header: self.notes_header.clone(),
        }
        .build(true)
    }

    fn build(&self, copies: bool) -> Vec<u8> {
        let mut doc_children = Vec::new();
        if copies {
            if let Some(f) = &self.footer {
                doc_children.extend(headers_footers(3, HF_HAS_FOOTER, &[(2, f)]));
            }
            if let Some(h) = &self.notes_header {
                doc_children.extend(headers_footers(4, HF_HAS_HEADER, &[(1, h)]));
            }
        }
        PptBuilder {
            slides: self.slides.clone(),
            masters: self
                .masters
                .iter()
                .map(|m| {
                    if copies {
                        text_shape(4, m, &[])
                    } else {
                        Vec::new()
                    }
                })
                .collect(),
            doc_children,
            ..Default::default()
        }
        .build()
    }
}

/// A slide on `master` of one text shape per entry of `own`.
fn slide(master: usize, own: &[&str]) -> (PptSlide, Vec<String>) {
    let shapes = own.iter().flat_map(|t| text_shape(1, t, &[])).collect();
    (
        PptSlide {
            shapes,
            master: Some(master),
            follow_master_objects: true,
            ..Default::default()
        },
        own.iter().flat_map(|t| tokens(t)).collect(),
    )
}

fn with_notes((mut s, mut own): (PptSlide, Vec<String>), notes: &str) -> (PptSlide, Vec<String>) {
    s.notes = Some(notes.to_string());
    s.link_notes_from_slide = true;
    own.extend(tokens(notes));
    (s, own)
}

/// A slide whose notes page names no slide and is named by none.
fn with_orphan_notes(
    (mut s, own): (PptSlide, Vec<String>),
    notes: &str,
) -> (PptSlide, Vec<String>) {
    s.notes = Some(notes.to_string());
    s.notes_orphan = true;
    (s, own)
}

fn deck(
    name: &'static str,
    slides: Vec<(PptSlide, Vec<String>)>,
    masters: &[&str],
    copies: bool,
) -> DeckSpec {
    let (slides, own) = slides.into_iter().unzip();
    DeckSpec {
        name,
        slides,
        own,
        masters: masters.iter().map(|m| m.to_string()).collect(),
        footer: copies.then(|| "Qmf deck footer".to_string()),
        notes_header: copies.then(|| "Qmh notes header".to_string()),
    }
}

fn decks() -> Vec<DeckSpec> {
    let a = "Qma static text on master A";
    let b = "Qmb on master B | *starred*";
    vec![
        deck("no slides", vec![], &[a], true),
        deck(
            "one slide with notes",
            vec![with_notes(slide(0, &["Qs0a"]), &"Qn0 ".repeat(20))],
            &[a],
            false,
        ),
        deck(
            "three slides, one empty, an orphan notes page",
            vec![
                with_notes(slide(0, &["Qs0a *x* | y", "Qs0b"]), "Qn0 note"),
                slide(0, &[]),
                with_orphan_notes(slide(0, &["Qs2a ****"]), &"Qo2 ".repeat(30)),
            ],
            &[a],
            true,
        ),
        deck(
            "six slides on two masters",
            vec![
                with_notes(slide(0, &["Qs0a | a | b"]), "Qn0"),
                slide(1, &[]),
                with_notes(slide(1, &["Qs2a", "Qs2b ****"]), &"Qn2 ".repeat(8)),
                with_notes(slide(0, &["Qs3a"]), "Qn3 one"),
                with_orphan_notes(slide(0, &[]), "Qo4 lost"),
                slide(1, &["Qs5a *", "Qs5b"]),
            ],
            &[a, b],
            true,
        ),
    ]
}

struct Run {
    plain: String,
    markdown: String,
    /// Per IR slide: the tokens of its elements, and of its notes.
    ir: Vec<(Vec<String>, Vec<String>)>,
    truncated: bool,
}

fn run(bytes: &[u8]) -> Run {
    let doc = Document::from_reader(Cursor::new(bytes.to_vec()), DocumentFormat::Ppt).unwrap();
    let ir = doc.to_ir();
    Run {
        plain: doc.plain_text(),
        markdown: doc.to_markdown(),
        truncated: ir.metadata.text_truncated,
        ir: ir
            .sections
            .iter()
            .map(|s| {
                (
                    tokens(&serde_json::to_string(&s.elements).unwrap()),
                    s.speaker_notes
                        .as_ref()
                        .map(|n| tokens(&serde_json::to_string(n).unwrap()))
                        .unwrap_or_default(),
                )
            })
            .collect(),
    }
}

fn notice_marker(text: &str) -> bool {
    text.contains("set_max_text_chars")
}

fn check(deck: &DeckSpec, limit: usize, with: &Run, without: &Run, unread: &Run) -> Vec<String> {
    let mut bad = Vec::new();
    let n = deck.slides.len();
    let kept = with.ir.len();
    let notice_len = format!(
        "[output truncated: the document's text exceeds the {limit} character budget \
         (office_oxide::limits::set_max_text_chars)]"
    )
    .chars()
    .count();
    let everywhere: Vec<String> = tokens(&with.plain)
        .into_iter()
        .chain(tokens(&with.markdown))
        .chain(with.ir.iter().flat_map(|(e, n)| e.iter().chain(n).cloned()))
        .collect();

    // (a) Every kept slide has all its own text (its notes in the IR's
    // notes); every slide after them has none of it anywhere, and a notes
    // page no slide names is never read.
    let plain = bag(&tokens(&with.plain));
    for (i, own) in deck.own.iter().enumerate() {
        for t in own {
            if i < kept {
                let (elements, notes) = &with.ir[i];
                let in_ir = if is_notes(t) {
                    notes.contains(t)
                } else {
                    elements.contains(t)
                };
                if !in_ir || (!is_notes(t) && !plain.contains_key(t)) {
                    bad.push(format!("(a) kept slide {i} lost {t}"));
                }
            } else if everywhere.contains(t) {
                bad.push(format!("(a) slide {i} is cut but {t} is present"));
            }
        }
    }
    if let Some(t) = everywhere.iter().find(|t| t.starts_with("Qo")) {
        bad.push(format!("(a) the orphan notes page's {t} is present"));
    }
    // A notes page that no kept slide names is not charged: without those
    // pages the deck keeps the same slides, copies and notes.
    if unread.ir != with.ir {
        bad.push(format!(
            "(a) notes pages no kept slide names cost copies: {:?} without them, {:?} with",
            unread.ir, with.ir
        ));
    }
    if kept < n && !with.truncated {
        bad.push(format!("(a) {} slides cut and the IR not marked truncated", n - kept));
    }

    // (b) Copies never cost a slide its own text.
    if with.ir.len() != without.ir.len() {
        bad.push(format!(
            "(b) {} slides with copies, {} without",
            with.ir.len(),
            without.ir.len()
        ));
    }
    for (i, (a, b)) in with.ir.iter().zip(&without.ir).enumerate() {
        let own =
            |(e, n): &(Vec<String>, Vec<String>)| bag(e.iter().chain(n).filter(|t| !is_copy(t)));
        if own(a) != own(b) {
            bad.push(format!("(b) slide {i}: own {:?} with copies, {:?} without", own(a), own(b)));
        }
    }

    // (c) Plain text holds the IR's slide text and copies (the notes page's
    // printed header and footer too); (d) the IR's notes are each kept
    // slide's own notes, checked in (a), plus its notes-page copies.
    let ir_shown = bag(with
        .ir
        .iter()
        .flat_map(|(e, n)| e.iter().chain(n.iter().filter(|t| is_copy(t)))));
    if plain != ir_shown {
        bad.push(format!("(c) plain text {plain:?} but IR {ir_shown:?}"));
    }
    let md_notice = notice_marker(&with.markdown);
    let md: Vec<Vec<String>> = with
        .markdown
        .split("## Slide ")
        .skip(1)
        .map(tokens)
        .collect();
    if md.len() > kept || (md.len() < kept && !md_notice) {
        bad.push(format!("(c) markdown keeps {} slides, the IR {kept}", md.len()));
    }
    for (i, (m, (e, notes))) in md.iter().zip(&with.ir).enumerate() {
        let ir_shown: Vec<String> = e
            .iter()
            .chain(notes.iter().filter(|t| is_copy(t)))
            .cloned()
            .collect();
        let own = |v: &Vec<String>| bag(v.iter().filter(|t| !is_copy(t)));
        let copies = |v: &Vec<String>| bag(v.iter().filter(|t| is_copy(t)));
        if own(m) != own(&ir_shown) {
            bad.push(format!("(c) markdown slide {i}: {:?}, IR {:?}", own(m), own(&ir_shown)));
        }
        let (mc, ic) = (copies(m), copies(&ir_shown));
        if mc.iter().any(|(t, c)| ic.get(t).is_none_or(|ic| c > ic)) {
            bad.push(format!("(c) markdown slide {i} has copies {mc:?} the IR lacks {ic:?}"));
        }
        if mc != ic && !md_notice {
            bad.push(format!("(c) markdown slide {i} copies {mc:?}, IR {ic:?}, no notice"));
        }
    }

    // (e) No rendering runs past the limit by more than its notice.
    if limit >= notice_len {
        for (name, text, sep) in [("plain", &with.plain, 2), ("markdown", &with.markdown, 2)] {
            let chars = text.chars().count();
            let allowed = limit
                + if notice_marker(text) {
                    notice_len + sep
                } else {
                    0
                };
            if chars > allowed {
                bad.push(format!("(e) {name} is {chars} characters under a {limit} limit"));
            }
        }
    }
    bad
}

#[test]
fn test_ppt_text_budget_invariants_hold_at_every_limit() {
    let mut limits = LimitScope::new();
    let mut failures: BTreeMap<String, (usize, usize, String)> = BTreeMap::new();
    for deck in decks() {
        let (bytes, bare) = (deck.build(true), deck.build(false));
        let full = {
            let r = run(&bytes);
            r.plain.chars().count() + r.markdown.chars().count() + 400
        };
        let step = (full / 1_500).max(1);
        for limit in (0..=full + 20).step_by(step) {
            limits.set(max_text_chars, set_max_text_chars, limit);
            let (with, without) = (run(&bytes), run(&bare));
            let unread = run(&deck.notes_only_before(with.ir.len()));
            for f in check(&deck, limit, &with, &without, &unread) {
                let class: String = f.chars().take(6).collect();
                let e = failures
                    .entry(format!("{}: {class}", deck.name))
                    .or_insert((limit, 0, f));
                e.1 += 1;
            }
        }
    }
    let report: Vec<String> = failures
        .iter()
        .map(|(k, (limit, count, f))| format!("{k} x{count}, first at limit {limit}: {f}"))
        .collect();
    assert!(report.is_empty(), "invariants broken:\n{}", report.join("\n"));
}
