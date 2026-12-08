//! The rule every `.pptx` rendering keeps under the text budget, checked
//! over a family of decks and every budget from nothing to more than the
//! whole deck, rather than one budget per defect.
//!
//! The rule: a slide's own text (its shapes, chart and SmartArt frame text,
//! its notes and its comments) is charged first, slide by slide, and the
//! deck ends at the first slide whose own text does not fit. Then each
//! layout or master copy (ECMA-376 Part 1 §19.3.1.38 `showMasterSp`) on a
//! slide kept is charged, in slide order, when it fits what is left. Plain
//! text, Markdown and the IR keep the same slides and copies; Markdown is
//! held to the budget again at its own size and may cut more, saying so.
//!
//! Its own file: it changes the process-wide text limit. The packages are
//! built in code (AGENTS.md rule 4).

mod common;

use std::collections::BTreeMap;
use std::io::{Cursor, Write};

use common::LimitScope;
use office_oxide::ir::DocumentIR;
use office_oxide::limits::{max_text_chars, set_max_text_chars};
use office_oxide::{Document, DocumentFormat};

const NS: &str = r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_PML: &str = "application/vnd.openxmlformats-officedocument.presentationml.";

/// Every text in these decks is made of tokens, `Q` and lowercase letters
/// and digits, so a token survives Markdown's escapes and emphasis markers
/// and can be found in any rendering. Own text tokens start `Qs` (shapes),
/// `Qn` (notes) and `Qc` (comments); a master's static text is `Qm…`.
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

fn is_copy(token: &str) -> bool {
    token.starts_with("Qm")
}

/// A count of each token.
fn bag<'a>(tokens: impl IntoIterator<Item = &'a String>) -> BTreeMap<String, usize> {
    let mut out = BTreeMap::new();
    for t in tokens {
        *out.entry(t.clone()).or_insert(0) += 1;
    }
    out
}

#[derive(Clone, Default)]
struct SlideSpec {
    /// Each shape's `p:sp` or `p:graphicFrame` XML.
    shapes: Vec<String>,
    notes: Option<String>,
    comments: Vec<String>,
    /// Which master (through its own layout) the slide is on.
    master: usize,
    /// Own-text tokens, in any order.
    own: Vec<String>,
}

struct DeckSpec {
    name: &'static str,
    slides: Vec<SlideSpec>,
    /// Each master's static text, empty for a master that shows nothing.
    masters: Vec<String>,
}

impl DeckSpec {
    /// The same deck with masters that show nothing: what every slide's own
    /// text comes to with no copy to charge.
    fn without_copies(&self) -> DeckSpec {
        DeckSpec {
            name: self.name,
            slides: self.slides.clone(),
            masters: vec![String::new(); self.masters.len()],
        }
    }
}

fn text_sp(id: usize, text: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="T{id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="{y}"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>"#,
        y = id * 100
    )
}

/// A text box of `pairs` pairs of a plain run and a bold one: Markdown
/// wraps each bold run in emphasis markers.
fn bold_sp(id: usize, slide: usize, pairs: usize) -> (String, Vec<String>) {
    let mut runs = String::new();
    let mut own = Vec::new();
    for k in 0..pairs {
        let t = format!("Qs{slide}b{k}");
        runs.push_str(&format!(
            r#"<a:r><a:t> x </a:t></a:r><a:r><a:rPr b="1"/><a:t>{t}</a:t></a:r>"#
        ));
        own.push(t);
    }
    (
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="B{id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="{y}"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p>{runs}</a:p></p:txBody></p:sp>"#,
            y = id * 100
        ),
        own,
    )
}

/// A graphic frame of a kind the reader does not model, whose `a:t` text
/// is the frame's text, as a chart's or SmartArt's is.
fn frame(id: usize, text: &str) -> String {
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="F{id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="{y}"/><a:ext cx="10" cy="10"/></p:xfrm><a:graphic><a:graphicData uri="urn:example:frame"><a:p><a:r><a:t>{text}</a:t></a:r></a:p></a:graphicData></a:graphic></p:graphicFrame>"#,
        y = id * 100
    )
}

fn rels(entries: &[(String, String, String)]) -> Vec<u8> {
    let body: String = entries
        .iter()
        .map(|(id, ty, target)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/{ty}" Target="{target}"/>"#)
        })
        .collect();
    format!(r#"<?xml version="1.0"?><Relationships xmlns="{PKG_REL}">{body}</Relationships>"#)
        .into_bytes()
}

fn build(deck: &DeckSpec) -> Vec<u8> {
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    let mut overrides = String::new();
    let mut part = |name: String, ct: &str, data: Vec<u8>| {
        overrides
            .push_str(&format!(r#"<Override PartName="/{name}" ContentType="{CT_PML}{ct}"/>"#));
        parts.push((name, data));
    };
    let mut ids = String::new();
    let mut pres_rels = Vec::new();
    let mut later_rels = Vec::new();
    for (i, slide) in deck.slides.iter().enumerate() {
        let n = i + 1;
        ids.push_str(&format!(r#"<p:sldId id="{}" r:id="rId{n}"/>"#, 255 + n));
        pres_rels.push((format!("rId{n}"), "slide".to_string(), format!("slides/slide{n}.xml")));
        let tree: String = slide.shapes.concat();
        part(
            format!("ppt/slides/slide{n}.xml"),
            "slide+xml",
            format!(
                r#"<?xml version="1.0"?><p:sld {NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{tree}</p:spTree></p:cSld></p:sld>"#
            )
            .into_bytes(),
        );
        let mut slide_rels = vec![(
            "rIdLay".to_string(),
            "slideLayout".to_string(),
            format!("../slideLayouts/slideLayout{}.xml", slide.master + 1),
        )];
        if let Some(notes) = &slide.notes {
            part(
                format!("ppt/notesSlides/notesSlide{n}.xml"),
                "notesSlide+xml",
                format!(
                    r#"<?xml version="1.0"?><p:notes {NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>{notes}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>"#
                )
                .into_bytes(),
            );
            slide_rels.push((
                "rIdN".into(),
                "notesSlide".into(),
                format!("../notesSlides/notesSlide{n}.xml"),
            ));
        }
        if !slide.comments.is_empty() {
            let cms: String = slide
                .comments
                .iter()
                .enumerate()
                .map(|(k, c)| {
                    format!(
                        r#"<p:cm authorId="0" idx="{}"><p:pos x="0" y="0"/><p:text>{c}</p:text></p:cm>"#,
                        k + 1
                    )
                })
                .collect();
            part(
                format!("ppt/comments/comment{n}.xml"),
                "comments+xml",
                format!(r#"<?xml version="1.0"?><p:cmLst {NS}>{cms}</p:cmLst>"#).into_bytes(),
            );
            slide_rels.push((
                "rIdC".into(),
                "comments".into(),
                format!("../comments/comment{n}.xml"),
            ));
        }
        later_rels.push((format!("ppt/slides/_rels/slide{n}.xml.rels"), rels(&slide_rels)));
    }
    part(
        "ppt/presentation.xml".into(),
        "presentation.main+xml",
        format!(
            r#"<?xml version="1.0"?><p:presentation {NS}><p:sldIdLst>{ids}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#
        )
        .into_bytes(),
    );
    for (m, text) in deck.masters.iter().enumerate() {
        let n = m + 1;
        part(
            format!("ppt/slideLayouts/slideLayout{n}.xml"),
            "slideLayout+xml",
            format!(
                r#"<?xml version="1.0"?><p:sldLayout {NS}><p:cSld><p:spTree></p:spTree></p:cSld></p:sldLayout>"#
            )
            .into_bytes(),
        );
        let tree = if text.is_empty() {
            String::new()
        } else {
            text_sp(2, text)
        };
        part(
            format!("ppt/slideMasters/slideMaster{n}.xml"),
            "slideMaster+xml",
            format!(
                r#"<?xml version="1.0"?><p:sldMaster {NS}><p:cSld><p:spTree>{tree}</p:spTree></p:cSld></p:sldMaster>"#
            )
            .into_bytes(),
        );
        later_rels.push((
            format!("ppt/slideLayouts/_rels/slideLayout{n}.xml.rels"),
            rels(&[(
                "rIdM".into(),
                "slideMaster".into(),
                format!("../slideMasters/slideMaster{n}.xml"),
            )]),
        ));
    }
    parts.extend(later_rels);
    parts.push(("ppt/_rels/presentation.xml.rels".into(), rels(&pres_rels)));
    parts.push((
        "_rels/.rels".into(),
        rels(&[("rId1".into(), "officeDocument".into(), "ppt/presentation.xml".into())]),
    ));
    parts.push((
        "[Content_Types].xml".into(),
        format!(
            r#"<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>"#
        )
        .into_bytes(),
    ));
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let opts = zip::write::SimpleFileOptions::default();
    for (name, data) in &parts {
        zip.start_file(name.as_str(), opts).unwrap();
        zip.write_all(data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// A slide of plain text boxes, one per token.
fn slide(master: usize, own: &[&str]) -> SlideSpec {
    SlideSpec {
        shapes: own
            .iter()
            .enumerate()
            .map(|(k, t)| text_sp(k + 2, t))
            .collect(),
        master,
        own: own.iter().flat_map(|t| tokens(t)).collect(),
        ..Default::default()
    }
}

fn with_notes(mut s: SlideSpec, notes: &str) -> SlideSpec {
    s.own.extend(tokens(notes));
    s.notes = Some(notes.to_string());
    s
}

fn with_comment(mut s: SlideSpec, comment: &str) -> SlideSpec {
    s.own.extend(tokens(comment));
    s.comments.push(comment.to_string());
    s
}

fn decks() -> Vec<DeckSpec> {
    let master_a = "Qma static text on master A".to_string();
    let master_b = "Qmb on master B | *starred*".to_string();
    let (bold, bold_own) = bold_sp(3, 0, 12);
    let mut bold_slide = slide(0, &["Qs0a"]);
    bold_slide.shapes.push(bold);
    bold_slide.own.extend(bold_own);
    let mut framed = slide(1, &["Qs5a"]);
    framed.shapes.push(frame(4, "Qs5f chart words"));
    framed.own.push("Qs5f".into());
    vec![
        DeckSpec {
            name: "no slides",
            slides: vec![],
            masters: vec![master_a.clone()],
        },
        DeckSpec {
            name: "one slide with notes",
            slides: vec![with_notes(slide(0, &["Qs0a"]), &"Qn0 ".repeat(20))],
            masters: vec![master_a.clone()],
        },
        DeckSpec {
            name: "three slides, one empty",
            slides: vec![
                bold_slide.clone(),
                slide(0, &[]),
                with_comment(
                    with_notes(slide(0, &["*Qs2a* | **Qs2b**"]), "Qn2 note"),
                    "Qc2 review",
                ),
            ],
            masters: vec![master_a.clone()],
        },
        DeckSpec {
            name: "six slides on two masters",
            slides: vec![
                with_notes(slide(0, &["Qs0a | a | b"]), "Qn0"),
                slide(1, &[]),
                with_notes(slide(1, &["Qs2a", "Qs2b ****"]), &"Qn2 ".repeat(8)),
                with_comment(slide(0, &["Qs3a"]), "Qc3 one"),
                slide(0, &[]),
                with_comment(with_notes(framed, "Qn5"), "Qc5 two"),
            ],
            masters: vec![master_a, master_b],
        },
    ]
}

/// Each slide's tokens in the IR: its elements, notes and comments.
fn ir_slides(ir: &DocumentIR) -> Vec<Vec<String>> {
    ir.sections
        .iter()
        .map(|s| {
            let mut out = tokens(&serde_json::to_string(&s.elements).unwrap());
            if let Some(notes) = &s.speaker_notes {
                out.extend(tokens(&serde_json::to_string(notes).unwrap()));
            }
            out
        })
        .collect()
}

fn notice_marker(text: &str) -> bool {
    text.contains("set_max_text_chars")
}

struct Run {
    plain: String,
    markdown: String,
    ir: Vec<Vec<String>>,
    ir_truncated: bool,
    /// The IR's slides' serialized size: more than any copy costs.
    ir_size: usize,
}

fn run(doc: &Document) -> Run {
    let ir = doc.to_ir();
    Run {
        plain: doc.plain_text(),
        markdown: doc.to_markdown(),
        ir_truncated: ir.metadata.text_truncated,
        ir: ir_slides(&ir),
        ir_size: serde_json::to_vec(&ir.sections).unwrap().len(),
    }
}

/// Check every invariant for one deck under one limit; the failures, each
/// named by the invariant it breaks.
fn check(deck: &DeckSpec, limit: usize, with: &Run, without: &Run) -> Vec<String> {
    let mut bad = Vec::new();
    let n = deck.slides.len();
    let kept = with.ir.len();
    let notice_len = format!(
        "[output truncated: the document's text exceeds the {limit} character budget \
         (office_oxide::limits::set_max_text_chars)]"
    )
    .chars()
    .count();

    // (a) Every kept slide has all its own text, in the IR and in plain
    // text; every slide after them has none of it anywhere.
    let plain_tokens = bag(&tokens(&with.plain));
    for (i, s) in deck.slides.iter().enumerate() {
        for t in &s.own {
            let in_plain = plain_tokens.contains_key(t);
            let in_ir = with.ir.get(i).is_some_and(|ir| ir.contains(t));
            if i < kept && !(in_plain && in_ir) {
                bad.push(format!("(a) kept slide {i} lost {t} (plain {in_plain}, ir {in_ir})"));
            }
            if i >= kept && (in_plain || with.ir.iter().flatten().any(|x| x == t)) {
                bad.push(format!("(a) slide {i} is cut but {t} is present"));
            }
        }
    }
    if kept < n && !notice_marker(&with.plain) {
        bad.push(format!("(a) {} slides cut with no notice", n - kept));
    }

    // (b) Copies never cost a slide its own text: the same deck with
    // masters that show nothing keeps the same slides and own text.
    if with.ir.len() != without.ir.len() {
        bad.push(format!(
            "(b) {} slides with copies, {} without",
            with.ir.len(),
            without.ir.len()
        ));
    }
    for (i, (a, b)) in with.ir.iter().zip(&without.ir).enumerate() {
        let own = |v: &Vec<String>| bag(v.iter().filter(|t| !is_copy(t)));
        if own(a) != own(b) {
            bad.push(format!(
                "(b) slide {i}: own text {:?} with copies, {:?} without",
                own(a),
                own(b)
            ));
        }
    }

    // (c, d) Plain text holds exactly the IR's slides, copies, notes and
    // comments: each plain-text block is the next IR slide with any text.
    let blocks: Vec<BTreeMap<String, usize>> = with
        .plain
        .split("\n\n---\n\n")
        .filter(|b| !notice_marker(b))
        .map(|b| bag(&tokens(b)))
        .filter(|b| !b.is_empty())
        .collect();
    let ir_blocks: Vec<BTreeMap<String, usize>> =
        with.ir.iter().map(bag).filter(|b| !b.is_empty()).collect();
    if blocks != ir_blocks {
        bad.push(format!("(c/d) plain text {blocks:?} but IR {ir_blocks:?}"));
    }
    // Markdown: one block per slide, from its heading; its slides are the
    // first of the IR's, each with all its own text and no copy the IR
    // lacks. Fewer slides or copies only with the notice.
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
    for (i, (m, ir)) in md.iter().zip(&with.ir).enumerate() {
        let own = |v: &Vec<String>| bag(v.iter().filter(|t| !is_copy(t)));
        let copies = |v: &Vec<String>| bag(v.iter().filter(|t| is_copy(t)));
        if own(m) != own(ir) {
            bad.push(format!("(c) markdown slide {i}: {:?}, IR {:?}", own(m), own(ir)));
        }
        let (mc, ic) = (copies(m), copies(ir));
        let fewer = mc.iter().any(|(t, c)| ic.get(t).is_none_or(|ic| c > ic));
        if fewer {
            bad.push(format!("(c) markdown slide {i} has copies {mc:?} the IR lacks {ic:?}"));
        }
        if mc != ic && !md_notice {
            bad.push(format!(
                "(c) markdown slide {i} copies {mc:?} differ from IR {ic:?} with no notice"
            ));
        }
    }
    if kept < n && !with.ir_truncated {
        bad.push("(c) IR cut slides without text_truncated".into());
    }

    // (e) No rendering runs past the limit by more than its notice.
    if limit >= notice_len {
        for (name, text, sep) in [("plain", &with.plain, 7), ("markdown", &with.markdown, 2)] {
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
fn test_pptx_text_budget_invariants_hold_at_every_limit() {
    let mut limits = LimitScope::new();
    let mut failures: BTreeMap<String, (usize, usize, String)> = BTreeMap::new();
    for deck in decks() {
        let bytes = build(&deck);
        let bare = build(&deck.without_copies());
        let doc = Document::from_reader(Cursor::new(bytes), DocumentFormat::Pptx).unwrap();
        let bare = Document::from_reader(Cursor::new(bare), DocumentFormat::Pptx).unwrap();
        let full = {
            let r = run(&doc);
            // A copy costs its converted size, more than its text: sweep
            // past what every rendering of the whole deck comes to.
            r.plain.chars().count() + r.markdown.chars().count() + r.ir_size
        };
        let step = (full / 1_500).max(1);
        for limit in (0..=full + 20).step_by(step) {
            limits.set(max_text_chars, set_max_text_chars, limit);
            let (with, without) = (run(&doc), run(&bare));
            for f in check(&deck, limit, &with, &without) {
                let class: String = f.chars().take(5).collect();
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
