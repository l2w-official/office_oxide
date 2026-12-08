//! CHPX (character properties) parsing for Word binary documents.
//!
//! Character properties live in CHPX FKP (Formatted CHpx Page) pages,
//! indexed by the PlcBteChpx in the Table stream — the character-property
//! analogue of [`super::papx`]'s PAPX walk, and structurally simpler:
//!
//! - `PlcBteChpx` (in the Table stream): `(n+1)` u32 FCs bounding each text
//!   range, then `n` `PnFkpChpx` u32s whose low 22 bits are a page number.
//!   Same shape as `PlcfBtePapx`.
//! - Each 512-byte `ChpxFkp` page sits at `pn * 512` in the WordDocument
//!   stream and holds `rgfc[crun + 1]` (u32 FCs bounding each run),
//!   `rgb[crun]` (1-byte word-offsets into the page; `rgb[i] * 2` is the
//!   byte offset of that run's `Chpx`, or 0 = no CHPX for that run), then
//!   `crun` (1 byte, the page's last byte).
//! - A `Chpx` is `[cb:1][grpprl: cb bytes]` — unlike a PAPX, there is no
//!   `cw`/`istd`/Word8-re-read framing to strip first.
//!
//! Verified against [MS-DOC] §3.4 "Example of a PlcBteChpx" (its own worked
//! byte-for-byte example), not derived from the PAPX layout by analogy.
//!
//! The `grpprl` is decoded by [`super::sprm::extract_chp_props`].

use std::collections::HashMap;

use super::piece_table::{ExcludedRange, Piece};
use super::sprm::{ChpProps, extract_chp_props, toggle};
use super::styles::{StyleDef, style_vanish};

/// What the character properties of a run inherit from the style sheet: the
/// styles, and the paragraph style of each stretch of the main text.
///
/// [MS-DOC] §2.4.6.6 builds a character's properties from its paragraph's
/// style, then its character style (`sprmCIstd`), then its own CHPX. Only the
/// hidden-text flag (`sprmCFVanish`) is resolved through the styles here: it
/// decides which text is read at all.
#[derive(Debug, Clone, Copy)]
pub(crate) struct CharStyles<'a> {
    styles: &'a [StyleDef],
    /// `(cp_start, cp_end, istd)` of each paragraph, as
    /// `papx::paragraph_style_ranges` returns them; `None` when the
    /// paragraphs' styles could not be read (no PAPX), so the style value a
    /// relative operand needs is unknown.
    paragraphs: Option<&'a [(u32, u32, u16)]>,
}

impl<'a> CharStyles<'a> {
    pub(crate) fn new(styles: &'a [StyleDef], paragraphs: Option<&'a [(u32, u32, u16)]>) -> Self {
        Self { styles, paragraphs }
    }

    /// No style sheet: every run's own CHPX alone decides, and a relative
    /// operand, whose style value is unknown, leaves the run shown.
    pub(crate) fn none() -> Self {
        Self {
            styles: &[],
            paragraphs: None,
        }
    }

    /// Whether a relative `sprmCFVanish` operand ([MS-DOC] §2.9.327) can be
    /// resolved: the style sheet was read, and the paragraphs' styles too
    /// whenever any style states hidden text.
    pub(crate) fn resolves_relative_vanish(&self) -> bool {
        !self.styles.is_empty()
            && (self.paragraphs.is_some() || self.styles.iter().all(|s| s.own_vanish.is_none()))
    }
}

/// Every character `grpprl` that can set a run's properties: each run's
/// CHPX, and each piece's property modifier (`Pcd.prm`, resolved into
/// `Piece::prm_grpprl`), which [MS-DOC] §2.4.6.6 applies over the CHPX of
/// the characters the piece holds (see `apply_piece_prms`).
fn character_grpprls<'a>(
    runs: &'a [FkpRun],
    pieces: &'a [Piece],
) -> impl Iterator<Item = &'a [u8]> {
    runs.iter().map(|r| r.grpprl.as_slice()).chain(
        pieces
            .iter()
            .filter(|p| !p.prm_grpprl.is_empty() && p.cp_end > p.cp_start)
            .map(|p| p.prm_grpprl.as_slice()),
    )
}

/// Whether any run or piece modifier carries a relative `sprmCFVanish`
/// operand (`0x80`/`0x81`, [MS-DOC] §2.9.327): the text whose hidden-text
/// flag needs the styles.
pub(crate) fn has_relative_vanish(runs: &[FkpRun], pieces: &[Piece]) -> bool {
    character_grpprls(runs, pieces).any(|grpprl| {
        extract_chp_props(grpprl)
            .vanish_operand
            .is_some_and(super::sprm::is_relative_toggle)
    })
}

/// How many runs, and how many distinct piece modifiers, carry a
/// `sprmCFVanish` operand that is not a ToggleOperand ([MS-DOC] §2.9.327),
/// which states nothing and is ignored.
///
/// Many pieces can name one modifier (a `Prm1` indexes one `Prc` of the
/// CLX's `RgPrc`, §2.9.177), and each piece holds its own copy of it, so a
/// modifier is counted once by what it states, however many pieces name it.
pub(crate) fn count_ignored_vanish(runs: &[FkpRun], pieces: &[Piece]) -> (usize, usize) {
    let runs = runs
        .iter()
        .filter(|r| super::sprm::has_ignored_vanish(&r.grpprl))
        .count();
    let modifiers: std::collections::HashSet<&[u8]> = pieces
        .iter()
        .filter(|p| !p.prm_grpprl.is_empty() && p.cp_end > p.cp_start)
        .map(|p| p.prm_grpprl.as_slice())
        .filter(|grpprl| super::sprm::has_ignored_vanish(grpprl))
        .collect();
    (runs, modifiers.len())
}

/// A run's hidden-text flag from its own operand and the style value beneath
/// it, `None` when that value is unknown: then a relative operand leaves the
/// run shown, since hiding text takes certainty.
fn resolve_vanish(operand: Option<u8>, style_hidden: Option<bool>) -> bool {
    match (operand, style_hidden) {
        (Some(op), Some(style)) => toggle(op, style),
        (Some(op), None) => !super::sprm::is_relative_toggle(op) && toggle(op, false),
        (None, style) => style.unwrap_or(false),
    }
}

/// A character-run descriptor recovered from a CHPX FKP page.
#[derive(Debug, Clone)]
pub struct FkpRun {
    /// Start FC (file character position) of the run, inclusive.
    pub fc_start: u32,
    /// End FC of the run, exclusive.
    pub fc_end: u32,
    /// The CHP `grpprl` bytes (without the `cb` length byte).
    pub grpprl: Vec<u8>,
}

/// Parse every CHPX FKP page referenced by the PlcBteChpx.
///
/// `word_doc` is the WordDocument stream (where FKP pages live);
/// `table_stream` holds the PlcBteChpx itself. Returns one `FkpRun` per
/// character run across all pages, in no particular order.
pub fn parse_chpx_runs(
    word_doc: &[u8],
    table_stream: &[u8],
    fc_plcf_bte_chpx: u32,
    lcb_plcf_bte_chpx: u32,
) -> Vec<FkpRun> {
    let start = fc_plcf_bte_chpx as usize;
    if lcb_plcf_bte_chpx < 4 || start + 4 > table_stream.len() {
        return Vec::new();
    }
    let end = (start + lcb_plcf_bte_chpx as usize).min(table_stream.len());
    let plc = &table_stream[start..end];

    // PlcBteChpx: (n+1) u32 FCs, then n u32 PnFkpChpx. n = (lcb - 4) / 8.
    let n = (plc.len().saturating_sub(4)) / 8;
    if n == 0 {
        return Vec::new();
    }
    let fc_arr = (n + 1) * 4;
    if fc_arr + n * 4 > plc.len() {
        return Vec::new();
    }

    // Bound the FKP walk the same way `parse_papx_paragraphs` does: a
    // malformed PlcBteChpx must not drive unbounded/repeated page parsing
    // (AGENTS.md rule 6).
    let max_pages = word_doc.len() / 512;
    let n = n.min(max_pages);

    let mut out = Vec::new();
    let mut visited = std::collections::HashSet::with_capacity(n.min(64));
    for i in 0..n {
        let pn_bte = u32::from_le_bytes([
            plc[fc_arr + i * 4],
            plc[fc_arr + i * 4 + 1],
            plc[fc_arr + i * 4 + 2],
            plc[fc_arr + i * 4 + 3],
        ]);
        let pn = (pn_bte & 0x003F_FFFF) as usize;
        if !visited.insert(pn) {
            continue;
        }
        if let Some(page) = word_doc.get(pn * 512..pn * 512 + 512) {
            parse_fkp_page(page, &mut out);
        }
    }
    out
}

/// Parse a single 512-byte CHPX FKP page, appending `FkpRun`s to `out`.
fn parse_fkp_page(page: &[u8], out: &mut Vec<FkpRun>) {
    // [MS-DOC] `ChpxFkp.crun`: at least 0x01 and at most 0x65, the most
    // `rgfc` (4 bytes each, one extra) and `rgb` (1 byte each) that fit the
    // page. 0x1D is the `PapxFkp` bound, not this one: a page of 64 or more
    // runs is ordinary, and refusing it dropped every run on it.
    const MAX_CHPX_FKP_RUNS: usize = 0x65;
    let crun = page[511] as usize;
    if crun == 0 || crun > MAX_CHPX_FKP_RUNS {
        return;
    }

    // rgfc: crun + 1 u32 file positions.
    let mut rgfc = Vec::with_capacity(crun + 1);
    let mut pos = 0usize;
    for _ in 0..=crun {
        if pos + 4 > page.len() {
            return;
        }
        rgfc.push(u32::from_le_bytes([page[pos], page[pos + 1], page[pos + 2], page[pos + 3]]));
        pos += 4;
    }

    // rgb: crun 1-byte word-offsets. rgb[i] * 2 is the byte offset (from the
    // page start) of that run's Chpx; 0 = no CHPX for that run.
    for i in 0..crun {
        let rgb_off = pos + i;
        if rgb_off >= page.len() {
            break;
        }
        let word_off = page[rgb_off] as usize;
        let fc_start = rgfc[i];
        let fc_end = rgfc[i + 1];
        let grpprl = if word_off == 0 {
            Vec::new()
        } else {
            extract_chpx_grpprl(page, word_off)
        };
        out.push(FkpRun {
            fc_start,
            fc_end,
            grpprl,
        });
    }
}

/// Extract the CHP `grpprl` from a page at the given word offset.
///
/// Layout: `[cb:1][grpprl: cb bytes]` — no `cw`/`istd` header, no Word8
/// re-read (that quirk is PAPX-specific).
fn extract_chpx_grpprl(page: &[u8], word_off: usize) -> Vec<u8> {
    let p = word_off * 2;
    if p >= page.len() {
        return Vec::new();
    }
    let cb = page[p] as usize;
    let start = p + 1;
    let end = (start + cb).min(page.len());
    if start >= end {
        return Vec::new();
    }
    page[start..end].to_vec()
}

/// Resolve the CP ranges within `[0, text_len)` whose CHP excludes them
/// from the accepted view — deleted revision-mark text (`sprmCFRMarkDel`)
/// or hidden text (`sprmCFVanish`) — merged and sorted.
///
/// This is the "at minimum" fix for deleted revision-mark text: the accepted-view policy
/// already applied to DOCX's `w:del` extended to DOC, without attempting
/// the larger goal of full character-formatting fidelity.
///
/// Takes an already-parsed run list, produced once by [`parse_chpx_runs`]
/// — the caller (`document.rs`) also needs those same runs for
/// [`resolve_chp_segments`] and must not re-walk the whole
/// CHPX FKP once per consumer.
pub(crate) fn resolve_excluded_cp_ranges_from_runs(
    runs: &[FkpRun],
    pieces: &[Piece],
    text_len: u32,
    styles: CharStyles,
) -> Vec<ExcludedRange> {
    // Through `resolve_chp_cp_runs`, so a piece modifier that deletes or
    // hides a piece's text counts as well as the run's own CHPX, and a style
    // that hides it as well.
    let mut excluded: Vec<ExcludedRange> = resolve_chp_cp_runs(runs, pieces, styles)
        .into_iter()
        .filter(|(_, _, props)| props.is_excluded())
        .map(|(a, b, props)| ExcludedRange {
            start: a.min(text_len),
            end: b.min(text_len),
            keep_marks: !props.is_excluded_as_deleted(),
        })
        .filter(|r| r.end > r.start)
        .collect();

    excluded.sort_unstable_by_key(|r| r.start);
    merge_excluded(excluded)
}

/// Merge excluded ranges (sorted by start) into a disjoint set, joining
/// overlapping or adjacent ones that agree on [`ExcludedRange::keep_marks`].
/// Where two that disagree overlap (only a malformed CHPX makes runs
/// overlap) the earlier one keeps the overlap.
fn merge_excluded(ranges: Vec<ExcludedRange>) -> Vec<ExcludedRange> {
    let mut out: Vec<ExcludedRange> = Vec::with_capacity(ranges.len());
    for mut range in ranges {
        if let Some(last) = out.last_mut() {
            if range.start <= last.end {
                if range.keep_marks == last.keep_marks {
                    last.end = last.end.max(range.end);
                    continue;
                }
                if range.end <= last.end {
                    continue;
                }
                range.start = last.end;
            }
        }
        out.push(range);
    }
    out
}

/// Resolve the character-property segments covering
/// `[para_cp_start, para_cp_end)` for one paragraph.
///
/// Fully contiguous and gap-filled: any CP within the paragraph's range
/// that no CHPX run covers gets `ChpProps::default()`, so callers never
/// need a separate "no formatting" fallback path, and a document with no
/// CHPX at all (`sorted_cp_runs` empty) degrades to one all-default
/// segment spanning the whole paragraph — byte-for-byte what decoding it
/// in one shot already produced before this function existed.
///
/// Bounded and malformed-input-safe: overlapping/out-of-order runs (a
/// corrupted or adversarial FKP) never produce overlapping output segments
/// or an unbounded result — each run only ever contributes the portion of
/// its own range beyond what a lower-sorted run already claimed.
///
/// Takes `sorted_cp_runs` — every CHPX run for the *whole document*,
/// already FC→CP-converted and sorted by `cp_start` via
/// [`resolve_chp_cp_runs`]. This is deliberate: `build_paragraphs` calls
/// this once per paragraph, and the FC→CP walk is itself `O(pieces)`. Doing the
/// FC→CP conversion (and the `extract_chp_props` decode) per paragraph
/// instead of once for the whole document turned a real corpus sweep into
/// an effectively unbounded `O(runs × pieces × paragraphs)` — the exact
/// shape of hang AGENTS.md rule 6 exists to rule out — so this function
/// only ever binary-searches into an already-converted, already-sorted
/// slice, touching each run at most once across the whole document.
pub fn resolve_chp_segments(
    sorted_cp_runs: &[(u32, u32, ChpProps)],
    para_cp_start: u32,
    para_cp_end: u32,
) -> Vec<(u32, u32, ChpProps)> {
    if para_cp_end <= para_cp_start {
        return Vec::new();
    }
    // First run whose `cp_start` is at or past the paragraph's start. Any
    // run entirely before this index also ends before `para_cp_start`
    // *unless* it's a run that started earlier but extends into this
    // paragraph — back up one extra slot to catch that overlap without
    // having to scan from the very beginning. Backing up exactly one slot
    // is exact for a well-formed CHPX (its runs
    // are contiguous and non-overlapping, so at most one earlier run can
    // straddle into this paragraph). A malformed/adversarial CHPX with
    // several long overlapping runs could in principle need to back up
    // further to find every one that reaches into `[para_cp_start,
    // para_cp_end)`; the cost of missing one there is a mis-attributed
    // stretch falling back to `ChpProps::default()`, not a panic, a hang,
    // or duplicated output (the per-run clipping below already guards
    // against that) — an acceptable degradation for a case a real Word
    // writer never produces, traded for keeping this a binary search
    // instead of a bounded backward scan.
    let start_idx = sorted_cp_runs.partition_point(|&(s, _, _)| s < para_cp_start);
    let start_idx = start_idx.saturating_sub(1);

    let mut out = Vec::new();
    let mut cursor = para_cp_start;
    for &(s, e, ref props) in &sorted_cp_runs[start_idx..] {
        if s >= para_cp_end {
            break; // sorted by cp_start: every later run starts even later
        }
        let seg_start = s.max(cursor).max(para_cp_start);
        let seg_end = e.min(para_cp_end);
        if seg_end <= seg_start {
            continue; // this run doesn't actually reach the paragraph, or is fully covered already
        }
        if seg_start > cursor {
            out.push((cursor, seg_start, ChpProps::default()));
        }
        out.push((seg_start, seg_end, props.clone()));
        cursor = seg_end;
    }
    if cursor < para_cp_end {
        out.push((cursor, para_cp_end, ChpProps::default()));
    }
    out
}

/// Convert every CHPX run for the whole document from FC to CP once,
/// decode each one's `ChpProps` once, and sort by `cp_start` — the
/// document-level precomputation [`resolve_chp_segments`] relies on to stay
/// linear instead of doing this per paragraph.
///
/// Each run's hidden-text flag is then resolved through `styles` (see
/// [`apply_style_vanish`]).
pub(crate) fn resolve_chp_cp_runs(
    runs: &[FkpRun],
    pieces: &[Piece],
    styles: CharStyles,
) -> Vec<(u32, u32, ChpProps)> {
    let fc_index = super::papx::PieceFcIndex::new(pieces);
    let mut out: Vec<(u32, u32, ChpProps)> = runs
        .iter()
        .flat_map(|r| {
            let props = extract_chp_props(&r.grpprl);
            fc_index
                .cp_ranges(r.fc_start, r.fc_end)
                .into_iter()
                .map(move |(a, b)| (a, b, props.clone()))
        })
        .collect();
    out.sort_unstable_by_key(|&(s, _, _)| s);
    apply_style_vanish(apply_piece_prms(out, pieces), styles)
}

/// The hidden-text value of the styles beneath a run ([MS-DOC] §2.4.6.6): its
/// paragraph style's, then its character style's over it. `None` when no
/// paragraph style is known and no character style decides alone (its value
/// would depend on the paragraph's).
fn style_hidden_at(styles: &[StyleDef], para: Option<u16>, istd_char: Option<u16>) -> Option<bool> {
    match (para, istd_char) {
        (Some(para), istd_char) => {
            let from_paragraph = style_vanish(styles, para, false);
            Some(match istd_char {
                Some(istd) => style_vanish(styles, istd, from_paragraph),
                None => from_paragraph,
            })
        },
        (None, Some(istd)) => {
            let shown = style_vanish(styles, istd, false);
            (shown == style_vanish(styles, istd, true)).then_some(shown)
        },
        (None, None) => None,
    }
}

/// Whether some run's relative `sprmCFVanish` operand (`0x80`/`0x81`,
/// [MS-DOC] §2.9.327) is left unresolved, and its run shown, because the
/// style value beneath it is unknown: the style sheet or the paragraph styles
/// could not be read, or no paragraph covers the run (a gap in the PAPX).
pub(crate) fn relative_vanish_unresolved(
    runs: &[FkpRun],
    pieces: &[Piece],
    styles: CharStyles,
) -> bool {
    if !has_relative_vanish(runs, pieces) {
        return false;
    }
    if !styles.resolves_relative_vanish() {
        return true;
    }
    // Every style value is known where no style hides; otherwise the
    // paragraphs were read, and a run is unresolved only outside them.
    let Some(paragraphs) = styles.paragraphs else {
        return false;
    };
    if styles.styles.iter().all(|s| s.own_vanish.is_none()) {
        return false;
    }
    let mut covered: Vec<(u32, u32)> = paragraphs
        .iter()
        .filter(|&&(a, b, _)| b > a)
        .map(|&(a, b, _)| (a, b))
        .collect();
    covered.sort_unstable_by_key(|&(a, _)| a);
    let covered = merge_ranges(covered);
    let is_covered = |a: u32, b: u32| {
        let after = covered.partition_point(|&(start, _)| start <= a);
        after.checked_sub(1).is_some_and(|i| covered[i].1 >= b)
    };
    resolve_chp_cp_runs(runs, pieces, CharStyles::none())
        .iter()
        .any(|(a, b, props)| {
            props
                .vanish_operand
                .is_some_and(super::sprm::is_relative_toggle)
                && style_hidden_at(styles.styles, None, props.istd_char).is_none()
                && !is_covered(*a, *b)
        })
}

/// Resolve each run's hidden-text flag through the style sheet ([MS-DOC]
/// §2.4.6.6): the paragraph style's value (with its `istdBase` chain), then
/// the character style's (`sprmCIstd`) over it, then the run's own
/// `sprmCFVanish`, whose `0x80`/`0x81` operands are relative to that style
/// value (§2.9.327).
///
/// A paragraph style can hide text no CHPX run covers, so the result covers
/// the paragraphs as well as the runs, split wherever either changes.
///
/// When the style value is unknown (no style sheet, or no paragraph styles
/// while some style states hidden text), a relative operand leaves its run
/// shown — the rule before styles were read — rather than resolving it
/// against "shown", which hid the runs whose `0x81` shows them.
fn apply_style_vanish(
    runs: Vec<(u32, u32, ChpProps)>,
    styles: CharStyles,
) -> Vec<(u32, u32, ChpProps)> {
    // No style sheet: the flag each run decoded alone stands.
    if styles.styles.is_empty() {
        return runs;
    }
    let set = |mut runs: Vec<(u32, u32, ChpProps)>,
               style_of: &dyn Fn(&ChpProps) -> Option<bool>| {
        for (_, _, props) in &mut runs {
            props.vanish = resolve_vanish(props.vanish_operand, style_of(props));
        }
        runs
    };
    // No style hides: every style value is "shown".
    if styles.styles.iter().all(|s| s.own_vanish.is_none()) {
        return set(runs, &|_| Some(false));
    }
    let Some(para_ranges) = styles.paragraphs else {
        // The paragraph styles are unknown.
        return set(runs, &|props| style_hidden_at(styles.styles, None, props.istd_char));
    };
    let mut paragraphs: Vec<(u32, u32, u16)> = para_ranges
        .iter()
        .copied()
        .filter(|(a, b, _)| b > a)
        .collect();
    paragraphs.sort_unstable_by_key(|&(a, _, _)| a);
    let mut bounds: Vec<u32> = runs
        .iter()
        .flat_map(|&(a, b, _)| [a, b])
        .chain(paragraphs.iter().flat_map(|&(a, b, _)| [a, b]))
        .collect();
    bounds.sort_unstable();
    bounds.dedup();

    // The covering range of `cp`: the last one starting at or before it, if
    // it reaches past `cp`. Overlaps only come from a malformed file; the
    // later-starting range then wins, as in `resolve_chp_segments`.
    fn covering<T>(ranges: &[(u32, u32, T)], cp: u32) -> Option<&T> {
        let after = ranges.partition_point(|&(a, _, _)| a <= cp);
        let (_, end, value) = ranges.get(after.checked_sub(1)?)?;
        (cp < *end).then_some(value)
    }

    let mut cache: HashMap<(Option<u16>, Option<u16>), Option<bool>> = HashMap::new();
    let mut out: Vec<(u32, u32, ChpProps)> = Vec::with_capacity(runs.len());
    for pair in bounds.windows(2) {
        let (a, b) = (pair[0], pair[1]);
        let run = covering(&runs, a);
        let para = covering(&paragraphs, a).copied();
        if run.is_none() && para.is_none() {
            continue;
        }
        let mut props = run.cloned().unwrap_or_default();
        // A CP no paragraph covers (a gap in the PAPX) has no known
        // paragraph style: as when none can be read, a relative operand there
        // leaves its run shown (reported by `relative_vanish_unresolved`).
        let style_hidden = *cache
            .entry((para, props.istd_char))
            .or_insert_with(|| style_hidden_at(styles.styles, para, props.istd_char));
        props.vanish = resolve_vanish(props.vanish_operand, style_hidden);
        match out.last_mut() {
            Some(last) if last.1 == a && last.2 == props => last.1 = b,
            _ => out.push((a, b, props)),
        }
    }
    out
}

/// Layer each piece's own property modifier (`Pcd.prm`, resolved into
/// `Piece::prm_grpprl`) over the CHPX runs it covers. [MS-DOC] §2.4.6.6:
/// a character's properties are its CHPX, then the piece's `prm`.
///
/// Returns the input untouched when no piece carries a modifier (every
/// file that was never fast-saved). Otherwise the result is a gap-filled,
/// contiguous cover of the characters the runs and modified pieces span,
/// split at every modified piece boundary.
fn apply_piece_prms(
    runs: Vec<(u32, u32, ChpProps)>,
    pieces: &[Piece],
) -> Vec<(u32, u32, ChpProps)> {
    let mut modified: Vec<&Piece> = pieces
        .iter()
        .filter(|p| !p.prm_grpprl.is_empty() && p.cp_end > p.cp_start)
        .collect();
    if modified.is_empty() {
        return runs;
    }
    modified.sort_unstable_by_key(|p| p.cp_start);
    let end = runs
        .iter()
        .map(|r| r.1)
        .chain(modified.iter().map(|p| p.cp_end))
        .max()
        .unwrap_or(0);
    let mut out = Vec::new();
    for (s, e, props) in resolve_chp_segments(&runs, 0, end) {
        let mut cursor = s;
        let first = modified.partition_point(|p| p.cp_end <= s);
        for p in &modified[first..] {
            if p.cp_start >= e {
                break;
            }
            let (a, b) = (p.cp_start.max(s), p.cp_end.min(e));
            if a > cursor {
                out.push((cursor, a, props.clone()));
            }
            let mut layered = props.clone();
            super::sprm::apply_chp_grpprl(&mut layered, &p.prm_grpprl);
            out.push((a, b, layered));
            cursor = b;
        }
        if cursor < e {
            out.push((cursor, e, props));
        }
    }
    out
}

/// Merge overlapping/adjacent `(start, end)` ranges (already sorted by
/// start) into a minimal disjoint set.
fn merge_ranges(ranges: Vec<(u32, u32)>) -> Vec<(u32, u32)> {
    let mut out: Vec<(u32, u32)> = Vec::with_capacity(ranges.len());
    for (start, end) in ranges {
        if let Some(last) = out.last_mut() {
            if start <= last.1 {
                last.1 = last.1.max(end);
                continue;
            }
        }
        out.push((start, end));
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn unicode_piece(fc: u32, cp_end: u32) -> Piece {
        Piece {
            cp_start: 0,
            cp_end,
            fc,
            is_compressed: false,
            prm_grpprl: Vec::new(),
        }
    }

    /// Regression, byte-for-byte from [MS-DOC] §3.4's own worked example:
    /// a page with 3 runs, two carrying a Chpx (word offsets 0xFA and
    /// 0xF8) and one with no CHPX (word offset 0).
    #[test]
    fn test_parse_fkp_page_matches_spec_worked_example() {
        let mut page = vec![0u8; 512];
        // rgfc[0..4] = 0x400, 0x407, 0x410, 0x411
        page[0..4].copy_from_slice(&0x400u32.to_le_bytes());
        page[4..8].copy_from_slice(&0x407u32.to_le_bytes());
        page[8..12].copy_from_slice(&0x410u32.to_le_bytes());
        page[12..16].copy_from_slice(&0x411u32.to_le_bytes());
        // rgb[0..3] = 0xFA, 0xF8, 0x00
        page[16] = 0xFA;
        page[17] = 0xF8;
        page[18] = 0x00;
        page[511] = 3; // crun

        // chpx[0] at word offset 0xFA -> byte 0x1F4: cb=9, 9-byte grpprl.
        let chpx0_grpprl = [0x42, 0x0A, 0x07, 0x70, 0x1C, 0xFF, 0x99, 0x00, 0x00];
        page[0x1F4] = chpx0_grpprl.len() as u8;
        page[0x1F5..0x1F5 + chpx0_grpprl.len()].copy_from_slice(&chpx0_grpprl);

        // chpx[1] at word offset 0xF8 -> byte 0x1F0: cb=3, 3-byte grpprl.
        let chpx1_grpprl = [0x3E, 0x08, 0x01];
        page[0x1F0] = chpx1_grpprl.len() as u8;
        page[0x1F1..0x1F1 + chpx1_grpprl.len()].copy_from_slice(&chpx1_grpprl);

        let mut out = Vec::new();
        parse_fkp_page(&page, &mut out);
        assert_eq!(out.len(), 3);
        assert_eq!(out[0].fc_start, 0x400);
        assert_eq!(out[0].fc_end, 0x407);
        assert_eq!(out[0].grpprl, chpx0_grpprl);
        assert_eq!(out[1].fc_start, 0x407);
        assert_eq!(out[1].fc_end, 0x410);
        assert_eq!(out[1].grpprl, chpx1_grpprl);
        assert_eq!(out[2].fc_start, 0x410);
        assert_eq!(out[2].fc_end, 0x411);
        assert!(out[2].grpprl.is_empty(), "rgb[2] == 0 means no CHPX for that run");
    }

    /// [MS-DOC] `ChpxFkp.crun` goes up to 0x65; a page of 64 or more runs
    /// was refused whole, so every run on it lost its character properties.
    #[test]
    fn test_parse_fkp_page_reads_up_to_0x65_runs() {
        for crun in [64usize, 0x65] {
            let mut page = vec![0u8; 512];
            for k in 0..=crun {
                page[4 * k..4 * k + 4].copy_from_slice(&(0x400 + k as u32).to_le_bytes());
            }
            page[511] = crun as u8;
            let mut out = Vec::new();
            parse_fkp_page(&page, &mut out);
            assert_eq!(out.len(), crun, "crun {crun}");
        }
        let mut page = vec![0u8; 512];
        page[511] = 0x66;
        let mut out = Vec::new();
        parse_fkp_page(&page, &mut out);
        assert!(out.is_empty(), "past 0x65 the page cannot hold its runs");
    }

    #[test]
    fn test_extract_chpx_grpprl_no_header_stripping() {
        let mut page = vec![0u8; 512];
        page[10] = 3; // cb = 3
        page[11..14].copy_from_slice(&[0xAA, 0xBB, 0xCC]);
        // word_off * 2 == 10 -> word_off == 5
        assert_eq!(extract_chpx_grpprl(&page, 5), vec![0xAA, 0xBB, 0xCC]);
    }

    #[test]
    fn test_resolve_excluded_cp_ranges_finds_deleted_and_hidden_runs() {
        // Two runs: cp[0,3) normal, cp[3,6) deleted (sprmCFRMarkDel = 1).
        // Exercises the same two-step pipeline `document.rs` uses:
        // `parse_chpx_runs` (byte-level FKP walk) then
        // `resolve_excluded_cp_ranges_from_runs` (CP-range resolution).
        // `parse_chpx_runs` only reads the FKP page out of `word_doc` (via
        // the page number); it never dereferences a piece's `fc` against
        // `word_doc`, so `word_doc` here IS the FKP page (page 0) and the
        // piece's `fc = 0x800` is a purely notional text-storage offset,
        // exactly as in a real file where the FKP page and the text it
        // describes live in unrelated regions of the WordDocument stream.
        let pieces = [unicode_piece(0x800, 6)];

        let mut page = vec![0u8; 512];
        page[0..4].copy_from_slice(&(0x800u32).to_le_bytes());
        page[4..8].copy_from_slice(&(0x800 + 3 * 2u32).to_le_bytes());
        page[8..12].copy_from_slice(&(0x800 + 6 * 2u32).to_le_bytes());
        page[12] = 0; // rgb[0]: no CHPX -> not deleted
        page[13] = 200; // rgb[1]: word offset 200 -> byte 400
        page[511] = 2; // crun

        let del_grpprl = [0x00, 0x08, 0x01]; // sprmCFRMarkDel = 1
        page[400] = del_grpprl.len() as u8;
        page[401..401 + del_grpprl.len()].copy_from_slice(&del_grpprl);

        // PlcBteChpx: 2 FCs (unused by this function beyond sizing) + 1
        // PnFkpChpx naming page 0.
        let mut plc = Vec::new();
        plc.extend_from_slice(&0u32.to_le_bytes());
        plc.extend_from_slice(&1024u32.to_le_bytes());
        plc.extend_from_slice(&0u32.to_le_bytes()); // page 0

        let runs = parse_chpx_runs(&page, &plc, 0, plc.len() as u32);
        let deleted = resolve_excluded_cp_ranges_from_runs(&runs, &pieces, 6, CharStyles::none());
        assert_eq!(deleted, vec![excluded(3, 6, false)], "a deleted range loses its marks");

        // Hidden text (sprmCFVanish = 1) is excluded the same way: Word
        // does not display it, and it used to surface as visible text.
        let vanish_grpprl = [0x3C, 0x08, 0x01];
        page[400] = vanish_grpprl.len() as u8;
        page[401..401 + vanish_grpprl.len()].copy_from_slice(&vanish_grpprl);
        let runs = parse_chpx_runs(&page, &plc, 0, plc.len() as u32);
        let hidden = resolve_excluded_cp_ranges_from_runs(&runs, &pieces, 6, CharStyles::none());
        assert_eq!(hidden, vec![excluded(3, 6, true)], "a hidden range keeps its marks");
    }

    /// A piece modifier layers over the CHPX of the characters it covers:
    /// a piece hidden by its `prm` is excluded like a hidden CHPX run, and
    /// a bold `prm` makes the piece bold on top of its run's italics.
    #[test]
    fn test_piece_prm_layers_over_chpx_runs() {
        let mut hidden = unicode_piece(0x800, 6);
        hidden.cp_start = 3;
        hidden.fc = 0x800 + 6;
        hidden.prm_grpprl = vec![0x3C, 0x08, 0x01]; // sprmCFVanish
        let mut first = unicode_piece(0x800, 3);
        first.prm_grpprl = vec![0x35, 0x08, 0x01]; // sprmCFBold
        let pieces = [first, hidden];
        // One italic run over the whole text.
        let runs = vec![FkpRun {
            fc_start: 0x800,
            fc_end: 0x800 + 12,
            grpprl: vec![0x36, 0x08, 0x01],
        }];
        let cp_runs = resolve_chp_cp_runs(&runs, &pieces, CharStyles::none());
        let at = |cp: u32| {
            cp_runs
                .iter()
                .find(|(s, e, _)| *s <= cp && cp < *e)
                .map(|(_, _, p)| p.clone())
                .unwrap()
        };
        assert!(at(0).bold && at(0).italic && !at(0).vanish);
        assert!(at(4).vanish && at(4).italic && !at(4).bold);
        assert_eq!(
            resolve_excluded_cp_ranges_from_runs(&runs, &pieces, 6, CharStyles::none()),
            vec![excluded(3, 6, true)]
        );
    }

    /// `resolve_chp_segments` decodes each `FkpRun`'s own `grpprl` via
    /// `extract_chp_props`, so a props-carrying test run needs a real
    /// encoded grpprl, not just the struct's `props` field (which doesn't
    /// exist — `FkpRun` only carries raw bytes). `sprmCFBold(0x0835) = 1`.
    fn bold_grpprl() -> Vec<u8> {
        vec![0x35, 0x08, 0x01]
    }

    #[test]
    fn test_resolve_chp_segments_empty_runs_yields_one_default_segment() {
        let segs = resolve_chp_segments(&[], 0, 10);
        assert_eq!(segs, vec![(0, 10, ChpProps::default())]);
    }

    #[test]
    fn test_resolve_chp_segments_out_of_range_is_empty() {
        assert!(resolve_chp_segments(&[], 10, 10).is_empty());
        assert!(resolve_chp_segments(&[], 10, 5).is_empty());
    }

    #[test]
    fn test_resolve_chp_segments_single_run_covers_whole_paragraph() {
        let pieces = [unicode_piece(0x800, 10)];
        let runs = vec![FkpRun {
            fc_start: 0x800,
            fc_end: 0x800 + 10 * 2,
            grpprl: bold_grpprl(),
        }];
        let segs =
            resolve_chp_segments(&resolve_chp_cp_runs(&runs, &pieces, CharStyles::none()), 0, 10);
        assert_eq!(
            segs,
            vec![(
                0,
                10,
                ChpProps {
                    bold: true,
                    ..Default::default()
                }
            )]
        );
    }

    /// A run covering only the middle of the paragraph gap-fills both
    /// sides with default (unformatted) props.
    #[test]
    fn test_resolve_chp_segments_middle_run_gap_fills_both_sides() {
        let pieces = [unicode_piece(0x800, 10)];
        let runs = vec![FkpRun {
            fc_start: 0x800 + 3 * 2,
            fc_end: 0x800 + 7 * 2,
            grpprl: bold_grpprl(),
        }];
        let segs =
            resolve_chp_segments(&resolve_chp_cp_runs(&runs, &pieces, CharStyles::none()), 0, 10);
        assert_eq!(
            segs,
            vec![
                (0, 3, ChpProps::default()),
                (
                    3,
                    7,
                    ChpProps {
                        bold: true,
                        ..Default::default()
                    }
                ),
                (7, 10, ChpProps::default()),
            ]
        );
    }

    /// A run entirely outside `[para_cp_start, para_cp_end)` contributes
    /// nothing — the whole paragraph gap-fills to default.
    #[test]
    fn test_resolve_chp_segments_run_outside_paragraph_is_ignored() {
        let pieces = [unicode_piece(0x800, 20)];
        let runs = vec![FkpRun {
            fc_start: 0x800 + 15 * 2,
            fc_end: 0x800 + 18 * 2,
            grpprl: bold_grpprl(),
        }];
        let segs =
            resolve_chp_segments(&resolve_chp_cp_runs(&runs, &pieces, CharStyles::none()), 0, 10);
        assert_eq!(segs, vec![(0, 10, ChpProps::default())]);
    }

    /// Overlapping/malformed runs must not produce overlapping output
    /// segments (AGENTS.md rule 6) — a later-sorted run only contributes
    /// the portion of its range beyond what an earlier one already
    /// claimed.
    #[test]
    fn test_resolve_chp_segments_overlapping_runs_do_not_duplicate_coverage() {
        let pieces = [unicode_piece(0x800, 10)];
        let runs = vec![
            FkpRun {
                fc_start: 0x800,
                fc_end: 0x800 + 5 * 2,
                grpprl: bold_grpprl(),
            },
            // Overlaps [0,5) by [2,5); only [5,8) is new.
            FkpRun {
                fc_start: 0x800 + 2 * 2,
                fc_end: 0x800 + 8 * 2,
                grpprl: Vec::new(),
            },
        ];
        let segs =
            resolve_chp_segments(&resolve_chp_cp_runs(&runs, &pieces, CharStyles::none()), 0, 10);
        // Total coverage must be exactly [0,10) with no gaps or overlaps.
        let mut cursor = 0u32;
        for &(s, e, _) in &segs {
            assert_eq!(s, cursor, "segments must be contiguous, no gap or overlap");
            assert!(e > s);
            cursor = e;
        }
        assert_eq!(cursor, 10);
    }

    #[test]
    fn test_resolve_chp_cp_runs_converts_and_sorts() {
        let pieces = [unicode_piece(0x800, 10)];
        // Deliberately out of FC/CP order: the second run's CP range (5..8)
        // comes before the first's (0..3) in the input slice.
        let runs = vec![
            FkpRun {
                fc_start: 0x800 + 5 * 2,
                fc_end: 0x800 + 8 * 2,
                grpprl: Vec::new(),
            },
            FkpRun {
                fc_start: 0x800,
                fc_end: 0x800 + 3 * 2,
                grpprl: bold_grpprl(),
            },
        ];
        let cp_runs = resolve_chp_cp_runs(&runs, &pieces, CharStyles::none());
        assert_eq!(cp_runs.len(), 2);
        assert_eq!((cp_runs[0].0, cp_runs[0].1), (0, 3));
        assert!(cp_runs[0].2.bold);
        assert_eq!((cp_runs[1].0, cp_runs[1].1), (5, 8));
    }

    /// Regression: `resolve_chp_segments` must stay fast (binary search +
    /// bounded scan) as the document-wide run count grows, not degrade
    /// into a linear-per-call scan. A real 780-file corpus sweep hung for
    /// minutes before this fix, because `build_paragraphs` calls this once
    /// per paragraph and the pre-fix version re-scanned (and FC→CP
    /// re-converted) every run in the whole document on every call —
    /// `O(runs × pieces × paragraphs)`. 5,000 runs × 2,000 simulated
    /// paragraph queries finishing well under a second is a low-flake way
    /// to catch a regression back to that shape without hard-coding a
    /// brittle exact time bound.
    #[test]
    fn test_resolve_chp_segments_stays_fast_with_many_runs_and_many_queries() {
        let pieces = [unicode_piece(0, 20_000)];
        let runs: Vec<FkpRun> = (0..5_000u32)
            .map(|i| FkpRun {
                fc_start: i * 4,
                fc_end: i * 4 + 4,
                grpprl: if i % 2 == 0 {
                    bold_grpprl()
                } else {
                    Vec::new()
                },
            })
            .collect();
        let cp_runs = resolve_chp_cp_runs(&runs, &pieces, CharStyles::none());

        let start = std::time::Instant::now();
        for p in 0..2_000u32 {
            let seg = resolve_chp_segments(&cp_runs, p * 10, p * 10 + 8);
            assert!(!seg.is_empty());
        }
        let elapsed = start.elapsed();
        assert!(
            elapsed.as_secs() < 5,
            "5,000 runs × 2,000 queries took {elapsed:?} — likely back to O(runs) per query"
        );
    }

    fn excluded(start: u32, end: u32, keep_marks: bool) -> ExcludedRange {
        ExcludedRange {
            start,
            end,
            keep_marks,
        }
    }

    /// Hidden and deleted ranges stay apart where they meet, so a deleted
    /// range never keeps the marks a hidden one beside it keeps; an overlap
    /// between them goes to the earlier one.
    #[test]
    fn test_merge_excluded_joins_only_ranges_that_agree_on_marks() {
        assert_eq!(
            merge_excluded(vec![
                excluded(0, 3, true),
                excluded(2, 5, true),
                excluded(5, 8, false),
                excluded(6, 7, true),
                excluded(7, 10, true),
            ]),
            vec![
                excluded(0, 5, true),
                excluded(5, 8, false),
                excluded(8, 10, true)
            ]
        );
    }

    #[test]
    fn test_merge_ranges_combines_overlaps_and_keeps_disjoint() {
        assert_eq!(merge_ranges(vec![(0, 3), (2, 5), (8, 10)]), vec![(0, 5), (8, 10)]);
        assert_eq!(merge_ranges(vec![]), Vec::<(u32, u32)>::new());
    }

    /// Regression (AGENTS.md rule 6): many PnFkpChpx entries pointing at the
    /// same page must parse that page once, not repeatedly.
    #[test]
    fn test_chpx_fkp_walk_is_bounded() {
        let mut word_doc = vec![0u8; 512];
        word_doc[511] = 1; // crun = 1
        word_doc[0..4].copy_from_slice(&0x800u32.to_le_bytes());
        word_doc[4..8].copy_from_slice(&0x802u32.to_le_bytes());
        word_doc[8] = 0; // no CHPX

        let n: usize = 1000;
        let mut plc = Vec::new();
        for _ in 0..=n {
            plc.extend_from_slice(&0u32.to_le_bytes());
        }
        for _ in 0..n {
            plc.extend_from_slice(&0u32.to_le_bytes());
        }

        let out = parse_chpx_runs(&word_doc, &plc, 0, plc.len() as u32);
        assert_eq!(out.len(), 1, "same page referenced 1000× must parse once, not 1000×");
    }
}
