//! Where a session save puts each comment's range markers and reference, from the live anchors,
//! and whether the saved body selects what the session does.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

use docx_parse::formatting::TextFormatting;
use docx_parse::inline::{Run, RunContent, RunType};
use docx_parse::paragraph::Paragraph;
use docx_parse::relationships::office_document_path;
use docx_parse::serializer::read_written_body;
use docx_parse::xml::{ParseBudget, ParseLimits, parse_xml};
use docx_parse::{BlockContent, ParseError};

use super::threads::SavedThreads;
use super::{BODY_STORY, may_hold_markers, read_markers};
use crate::identity::{ParagraphOrigin, ParagraphRef};
use crate::save::session::{SessionSaveError, Unsupported};
use crate::seed::SourceMetadata;
use crate::structured::source::COMMENTS_PART;
use crate::{EditingDoc, ResolvedCommentAnchor};

mod markers;
mod measure;

use markers::{ReferenceRun, holds_marks, reference_runs, settle_references, with_markers};
use measure::{LiveParagraph, Mark, Measured, Place, live_paragraphs, measure, sorted};

const REFUSED: Unsupported = Unsupported::Comments;
const REFERENCE_STYLE: &str = "CommentReference";

#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
enum Kind {
    Start,
    End,
    Reference,
}

impl From<super::Marker> for Kind {
    fn from(marker: super::Marker) -> Self {
        match marker {
            super::Marker::Start => Self::Start,
            super::Marker::End => Self::End,
            super::Marker::Reference => Self::Reference,
        }
    }
}

/// Comment markers by kind and id, counted.
type MarkerCounts = BTreeMap<(Kind, String), usize>;

/// A body paragraph by index, and a place in it.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
struct Spot {
    paragraph: usize,
    place: Place,
}

/// The body blocks a selection can hold, in order.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum Block {
    Paragraph(usize),
    Container,
}

/// A saved body paragraph by index, and a text offset in it.
type SavedSpot = (usize, u32);

/// What the saved body must hold for one comment.
#[derive(Debug)]
struct ExpectedComment {
    range: Option<(SavedSpot, SavedSpot)>,
    reference: Option<(SavedSpot, ExpectedReference)>,
}

#[derive(Debug)]
enum ExpectedReference {
    /// The source's reference run, unchanged.
    Source,
    Written(ReferenceRun),
}

/// The comment markers a save writes into the body.
pub(in crate::save) struct SavedAnchors {
    /// Session keys of body paragraphs whose markers differ from the source's.
    pub(in crate::save) affected: BTreeSet<String>,
    comments: BTreeMap<u32, ExpectedComment>,
    /// The text of every saved paragraph a range reaches, once however many do. With the blocks
    /// and each range's ends, it is what every comment selects.
    covered: BTreeMap<usize, Vec<u16>>,
    /// The markers of the source's own body paragraphs; its other markers must stay.
    source_marks: MarkerCounts,
    removed: BTreeSet<String>,
    blocks: Vec<Block>,
    styles: Option<Arc<SourceMetadata>>,
    package_depth: usize,
}

/// What the session says about a live body paragraph besides its text.
#[derive(Default)]
struct Origin {
    ordinal: Option<u32>,
    synthetic: bool,
}

impl EditingDoc {
    /// Puts the comment markers and references of `threads` into `content`, the projected body
    /// whose top-level paragraphs are those of `keys`, where the live anchors have them.
    ///
    /// Refuses anchors a save cannot keep: outside the body's own paragraphs, unresolved, in
    /// several pieces, at a boundary the paragraph's markup cannot hold, or leaving a thread
    /// without any marker when it had one.
    pub(in crate::save) fn project_anchors(
        &self,
        content: &mut [BlockContent],
        keys: &[String],
        threads: &SavedThreads,
    ) -> Result<SavedAnchors, Unsupported> {
        let segments = self.story_segments(BODY_STORY).map_err(|_| REFUSED)?;
        let live = live_paragraphs(&segments).ok_or(REFUSED)?;
        let mut blocks = Vec::new();
        let mut paragraphs: Vec<&mut Arc<Paragraph>> = Vec::new();
        for block in content {
            match block {
                BlockContent::Paragraph(paragraph) => {
                    blocks.push(Block::Paragraph(paragraphs.len()));
                    paragraphs.push(paragraph);
                }
                BlockContent::Table(_) | BlockContent::BlockSdt(_) => {
                    blocks.push(Block::Container);
                }
                BlockContent::RawXml(_) => {}
            }
        }
        if paragraphs.len() != keys.len() || live.len() != keys.len() {
            return Err(REFUSED);
        }
        let origins = self.body_origins(keys);
        let source = SourceAnchors::read(self).ok_or(REFUSED)?;
        let plan = AnchorPlan::new(self, &live, &origins, &source, threads)?;

        let mut affected = BTreeSet::new();
        let mut placed = Vec::new();
        for (index, paragraph) in paragraphs.iter().enumerate() {
            let marks = plan.marks(index);
            let measured = origins[index]
                .ordinal
                .and_then(|ordinal| source.paragraphs.get(&ordinal));
            let before = measured.map_or(&[] as &[Mark], |measured| measured.marks.as_slice());
            let moved = sorted(&marks) != sorted(before);
            if moved {
                affected.insert(keys[index].clone());
            }
            let references = &live[index].flow.references;
            if marks.is_empty() && before.is_empty() && references.is_empty() {
                continue;
            }
            let ranges = if moved {
                browser_order(&marks)
            } else {
                before
                    .iter()
                    .copied()
                    .filter(|mark| mark.kind != Kind::Reference)
                    .collect()
            };
            let mut content = paragraph.content.clone();
            let here: BTreeSet<u32> = before
                .iter()
                .filter(|mark| mark.kind == Kind::Reference)
                .map(|mark| mark.id)
                .collect();
            let written = settle_references(&mut content, &plan.kept[index], &here)
                .then(|| with_markers(content, &ranges, &plan.generated))
                .flatten()
                .map(|content| Paragraph {
                    content,
                    ..Paragraph::clone(paragraph)
                });
            match written {
                Some(written) => placed.push((index, moved, marks, written)),
                None if moved => return Err(REFUSED),
                None => {}
            }
        }
        let written: Vec<&Paragraph> = placed.iter().map(|(.., written)| written).collect();
        let read =
            measure(&written, source.styles.as_deref(), self.package_depth.get()).ok_or(REFUSED)?;
        for ((index, moved, marks, written), read) in placed.into_iter().zip(read) {
            if sorted(&read.marks) == sorted(&marks)
                && (!moved || read.flow.units == live[index].flow.units)
            {
                *paragraphs[index] = Arc::new(written);
            } else if moved {
                return Err(REFUSED);
            }
        }
        plan.expected(live, &origins, &blocks, source, affected, threads)
            .ok_or(REFUSED)
    }

    fn body_origins(&self, keys: &[String]) -> Vec<Origin> {
        let identities = self.paragraph_identities();
        let mut origins: BTreeMap<&str, Origin> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| match &identity.paragraph {
                ParagraphRef::Session { story, para_id } if story == BODY_STORY => Some((
                    para_id.as_str(),
                    Origin {
                        ordinal: identity
                            .source
                            .as_ref()
                            .map(|source| source.paragraph_ordinal),
                        synthetic: identity.origin == ParagraphOrigin::Synthetic,
                    },
                )),
                _ => None,
            })
            .collect();
        keys.iter()
            .map(|key| origins.remove(key.as_str()).unwrap_or_default())
            .collect()
    }
}

/// The comment markers of the source body's own paragraphs.
struct SourceAnchors {
    /// Paragraphs holding a marker, by ordinal.
    paragraphs: BTreeMap<u32, Measured>,
    /// The ordinal and place of each marker, by kind and comment id.
    marks: BTreeMap<(Kind, u32), Vec<(u32, Place)>>,
    /// Reference runs by comment id.
    references: BTreeMap<u32, ReferenceRun>,
    /// The comments that are no reply in the source.
    roots: BTreeSet<u32>,
    /// Whether it has the character style a browser save gives a reply's reference.
    reference_style: bool,
    styles: Option<Arc<SourceMetadata>>,
    package_depth: usize,
}

impl SourceAnchors {
    fn read(doc: &EditingDoc) -> Option<Self> {
        let envelope = doc.projected_source()?;
        let package = &envelope.document.package;
        let marked: Vec<(u32, &Paragraph)> = package
            .document
            .content
            .iter()
            .filter_map(|block| match block {
                BlockContent::Paragraph(paragraph) if holds_marks(paragraph) => {
                    Some(paragraph.source_ordinal.map(|at| (at, &**paragraph)))
                }
                _ => None,
            })
            .collect::<Option<_>>()?;
        let styles = doc.source_metadata();
        let marked_paragraphs: Vec<&Paragraph> = marked.iter().map(|(_, at)| *at).collect();
        let measured = measure(
            &marked_paragraphs,
            styles.as_deref(),
            doc.package_depth.get(),
        )?;
        let mut references = BTreeMap::new();
        for (id, run) in marked_paragraphs
            .iter()
            .flat_map(|paragraph| reference_runs(&paragraph.content))
        {
            references.entry(id?).or_insert(run);
        }
        let paragraphs: BTreeMap<u32, Measured> = marked
            .iter()
            .map(|(ordinal, _)| *ordinal)
            .zip(measured)
            .collect();
        let mut marks: BTreeMap<_, Vec<_>> = BTreeMap::new();
        for (&ordinal, paragraph) in &paragraphs {
            for mark in &paragraph.marks {
                let found = marks.entry((mark.kind, mark.id)).or_default();
                found.push((ordinal, mark.place));
            }
        }
        Some(Self {
            paragraphs,
            marks,
            references,
            roots: package
                .document
                .comments
                .iter()
                .flatten()
                .filter(|comment| comment.parent_id.is_none())
                .map(|comment| word_id(comment.id))
                .collect::<Option<_>>()?,
            reference_style: package.styles.as_ref().is_some_and(|styles| {
                styles.styles.iter().any(|style| {
                    style.style_id == REFERENCE_STYLE && style.style_type == "character"
                })
            }),
            styles,
            package_depth: doc.package_depth.get(),
        })
    }

    fn marks(&self, kind: Kind, id: u32) -> &[(u32, Place)] {
        self.marks.get(&(kind, id)).map_or(&[], Vec::as_slice)
    }
}

/// Where every marker of the saved comments goes.
struct AnchorPlan {
    ranges: BTreeMap<u32, (Spot, Spot)>,
    references: BTreeMap<u32, Spot>,
    /// References written after a range end that has none, by comment id.
    generated: BTreeMap<u32, Run>,
    /// For each paragraph, the comment each of its live references stays with, if any.
    kept: Vec<Vec<Option<u32>>>,
    /// The markers in each paragraph that holds any.
    marks: BTreeMap<usize, Vec<Mark>>,
}

impl AnchorPlan {
    fn new(
        doc: &EditingDoc,
        live: &[LiveParagraph],
        origins: &[Origin],
        source: &SourceAnchors,
        threads: &SavedThreads,
    ) -> Result<Self, Unsupported> {
        let mut parents = BTreeMap::new();
        for comment in &threads.comments {
            let id = word_id(comment.id).ok_or(REFUSED)?;
            let parent = match comment.parent_id {
                Some(parent) => Some(word_id(parent).ok_or(REFUSED)?),
                None => None,
            };
            if parents.insert(id, parent).is_some() {
                return Err(REFUSED);
            }
        }
        let saved: BTreeSet<u32> = threads.word_ids.values().copied().collect();
        if saved.len() != threads.word_ids.len() || !saved.iter().eq(parents.keys()) {
            return Err(REFUSED);
        }

        let mut carets = Carets::new(live, origins, source);
        let mut ranges = BTreeMap::new();
        for (session, &id) in &threads.word_ids {
            let ends = [Kind::Start, Kind::End].map(|kind| source.marks(kind, id));
            if ends.iter().any(|marks| marks.len() > 1) || ends[0].len() != ends[1].len() {
                return Err(REFUSED);
            }
            let anchors = doc.resolve_comment(session).map_err(|_| REFUSED)?;
            let range = match selection(&anchors)? {
                Some((start, end)) => Some((
                    locate(live, start).ok_or(REFUSED)?,
                    locate(live, end).ok_or(REFUSED)?,
                )),
                // A source range around nothing has no anchor, so its place is only known while
                // its paragraph is as it was.
                None => match (ends[0].first(), ends[1].first()) {
                    (Some(start), Some(end)) => Some(carets.find(*start, *end).ok_or(REFUSED)?),
                    _ => None,
                },
            };
            if let Some(range) = range {
                ranges.insert(id, range);
            }
        }

        let mut kept: Vec<Vec<Option<u32>>> = Vec::with_capacity(live.len());
        let mut found: BTreeMap<u32, Vec<(usize, Spot)>> = BTreeMap::new();
        for (index, paragraph) in live.iter().enumerate() {
            let flow = &paragraph.flow;
            for (nth, (raw, id)) in flow.references.iter().enumerate() {
                let spot = Spot {
                    paragraph: index,
                    place: flow.place(*raw),
                };
                match threads.word_ids.get(id) {
                    Some(&id) => found.entry(id).or_default().push((nth, spot)),
                    None if id
                        .parse()
                        .is_ok_and(|id: u32| threads.removed.contains(&id)) => {}
                    None => return Err(REFUSED),
                }
            }
            kept.push(vec![None; flow.references.len()]);
        }
        let mut references = BTreeMap::new();
        let mut generated = BTreeMap::new();
        let mut lenders = BTreeMap::new();
        for (&id, &parent) in &parents {
            let range = ranges.get(&id);
            let held = found.get(&id).and_then(|found| {
                found.iter().find(|(_, spot)| {
                    range.is_none_or(|(_, end)| {
                        spot.paragraph == end.paragraph && spot.place.at >= end.place.at
                    })
                })
            });
            if let Some(&(nth, spot)) = held {
                kept[spot.paragraph][nth] = Some(id);
                references.insert(id, spot);
            } else if let Some((_, end)) = range {
                let lender =
                    parent.and_then(|parent| lender(parent, &parents, source, &mut lenders));
                let run = generated_reference(id, parent.is_some(), lender, source);
                generated.insert(id, run);
                references.insert(id, *end);
            } else if parent.is_none()
                && (!source.roots.contains(&id) || !source.marks(Kind::Reference, id).is_empty())
            {
                // Word shows no thread without a marker, so only one the source has so may stay.
                return Err(REFUSED);
            }
        }

        let mut marks: BTreeMap<usize, Vec<Mark>> = BTreeMap::new();
        let mut mark = |kind, id, spot: Spot| {
            let place = spot.place;
            let marks = marks.entry(spot.paragraph).or_default();
            marks.push(Mark { kind, id, place });
        };
        for (&id, (start, end)) in &ranges {
            mark(Kind::Start, id, *start);
            mark(Kind::End, id, *end);
        }
        for (&id, spot) in &references {
            mark(Kind::Reference, id, *spot);
        }
        // A save leaves out the empty paragraphs the editor added.
        if marks
            .keys()
            .any(|&index| unsaved(&live[index], &origins[index]))
        {
            return Err(REFUSED);
        }
        Ok(Self {
            ranges,
            references,
            generated,
            kept,
            marks,
        })
    }

    fn marks(&self, paragraph: usize) -> Vec<Mark> {
        self.marks.get(&paragraph).cloned().unwrap_or_default()
    }

    fn expected(
        self,
        live: Vec<LiveParagraph>,
        origins: &[Origin],
        blocks: &[Block],
        source: SourceAnchors,
        affected: BTreeSet<String>,
        threads: &SavedThreads,
    ) -> Option<SavedAnchors> {
        let mut saved = 0;
        let indexes: Vec<Option<usize>> = live
            .iter()
            .zip(origins)
            .map(|(paragraph, origin)| {
                (!unsaved(paragraph, origin)).then(|| {
                    saved += 1;
                    saved - 1
                })
            })
            .collect();
        let at = |spot: &Spot| Some((*indexes.get(spot.paragraph)?.as_ref()?, spot.place.text_at));
        let blocks: Vec<Block> = blocks
            .iter()
            .filter_map(|block| match block {
                Block::Paragraph(index) => indexes[*index].map(Block::Paragraph),
                Block::Container => Some(Block::Container),
            })
            .collect();
        let mut comments = BTreeMap::new();
        for &id in threads.word_ids.values() {
            let range = match self.ranges.get(&id) {
                Some((start, end)) => Some((at(start)?, at(end)?)),
                None => None,
            };
            let reference = match self.references.get(&id) {
                Some(spot) => {
                    let run = match self.generated.get(&id) {
                        Some(run) => ExpectedReference::Written(ReferenceRun::of(run, None)),
                        None => ExpectedReference::Source,
                    };
                    Some((at(spot)?, run))
                }
                None => None,
            };
            comments.insert(id, ExpectedComment { range, reference });
        }
        let reached = reached(comments.values());
        let covered = live
            .into_iter()
            .zip(&indexes)
            .filter_map(|(paragraph, index)| {
                let index = index.filter(|index| reached.contains(index))?;
                Some((index, paragraph.flow.units))
            })
            .collect();
        let mut source_marks = MarkerCounts::new();
        for mark in source
            .paragraphs
            .values()
            .flat_map(|paragraph| &paragraph.marks)
        {
            *source_marks
                .entry((mark.kind, mark.id.to_string()))
                .or_default() += 1;
        }
        Some(SavedAnchors {
            affected,
            comments,
            covered,
            source_marks,
            removed: threads.removed.iter().map(u32::to_string).collect(),
            blocks,
            styles: source.styles,
            package_depth: source.package_depth,
        })
    }
}

impl SavedAnchors {
    /// Reads the comment markers of the `saved` parts back: each comment's own where the session
    /// has them, once, in order and around the same text, with its reference run as planned, and
    /// every other marker as in `source`, which may lack its media.
    pub(in crate::save) fn check_saved(
        &self,
        source: &[(String, Vec<u8>)],
        saved: &[(String, Vec<u8>)],
        limits: &ParseLimits,
    ) -> Result<(), SessionSaveError> {
        let failed = |error: ParseError| SessionSaveError::Write(error.to_string());
        let mut budget = ParseBudget::new(limits);
        let main = office_document_path(source, &mut budget).map_err(failed)?;
        let names: BTreeSet<&str> = source
            .iter()
            .chain(saved)
            .map(|(name, _)| name.as_str())
            .filter(|name| !name.eq_ignore_ascii_case(COMMENTS_PART))
            .collect();
        let mut expected = None;
        let mut found = None;
        for name in names {
            let [before, after] = [source, saved].map(|parts| {
                let part = parts.iter().find(|(part, _)| part == name);
                part.map(|(_, bytes)| bytes.as_slice())
            });
            let body = name.eq_ignore_ascii_case(&main);
            if before == after && !body {
                continue;
            }
            let before = self.without_removed(marker_counts(name, before, limits)?);
            let after = marker_counts(name, after, limits)?;
            if body {
                (expected, found) = (Some(before), Some(after));
            } else if before != after {
                return Err(REFUSED.into());
            }
        }
        let kept = expected.and_then(|markers| self.with_own_marks(markers));
        if kept.is_none() || kept != found || self.reads_back(source, saved, limits) != Some(true) {
            return Err(REFUSED.into());
        }
        Ok(())
    }

    fn without_removed(&self, mut markers: MarkerCounts) -> MarkerCounts {
        markers.retain(|(_, id), _| !self.removed.contains(id));
        markers
    }

    /// `markers`, those of the source body, with the ones of its own paragraphs replaced by the
    /// ones the save writes.
    fn with_own_marks(&self, mut markers: MarkerCounts) -> Option<MarkerCounts> {
        for (key, count) in self.without_removed(self.source_marks.clone()) {
            let left = markers.get_mut(&key)?;
            *left = left.checked_sub(count)?;
        }
        markers.retain(|_, count| *count > 0);
        for (id, comment) in &self.comments {
            let mut add = |kind| *markers.entry((kind, id.to_string())).or_default() += 1;
            if comment.range.is_some() {
                add(Kind::Start);
                add(Kind::End);
            }
            if comment.reference.is_some() {
                add(Kind::Reference);
            }
        }
        Some(markers)
    }

    fn reads_back(
        &self,
        source: &[(String, Vec<u8>)],
        saved: &[(String, Vec<u8>)],
        limits: &ParseLimits,
    ) -> Option<bool> {
        let content = read_written_body(saved, limits)?;
        let mut paragraphs: Vec<&Paragraph> = Vec::new();
        let mut blocks = Vec::new();
        for block in &content {
            match block {
                BlockContent::Paragraph(paragraph) => {
                    blocks.push(Block::Paragraph(paragraphs.len()));
                    paragraphs.push(paragraph);
                }
                BlockContent::Table(_) | BlockContent::BlockSdt(_) => blocks.push(Block::Container),
                BlockContent::RawXml(_) => {}
            }
        }
        if blocks != self.blocks {
            return Some(false);
        }
        let read: BTreeSet<usize> = (0..paragraphs.len())
            .filter(|index| self.covered.contains_key(index) || holds_marks(paragraphs[*index]))
            .collect();
        let chosen: Vec<&Paragraph> = read
            .iter()
            .map(|&index| paragraphs.get(index).copied())
            .collect::<Option<_>>()?;
        let measured: BTreeMap<usize, Measured> = read
            .into_iter()
            .zip(measure(
                &chosen,
                self.styles.as_deref(),
                self.package_depth,
            )?)
            .collect();
        let same_text = self.covered.iter().all(|(index, units)| {
            measured
                .get(index)
                .is_some_and(|paragraph| paragraph.flow.units == *units)
        });
        if !same_text {
            return Some(false);
        }

        // Each marker's paragraph and text offset, with its order in the body.
        let mut marks: BTreeMap<(Kind, u32), (usize, SavedSpot)> = BTreeMap::new();
        let all = measured
            .iter()
            .flat_map(|(&index, paragraph)| paragraph.marks.iter().map(move |mark| (index, mark)));
        for (order, (index, mark)) in all.enumerate() {
            let spot = (index, mark.place.text_at);
            if marks.insert((mark.kind, mark.id), (order, spot)).is_some() {
                return Some(false);
            }
        }
        let written = runs_by_id(chosen.iter().copied())?;
        let mut source_runs = None;
        for (&id, comment) in &self.comments {
            let [start, end, reference] =
                [Kind::Start, Kind::End, Kind::Reference].map(|kind| marks.remove(&(kind, id)));
            let ordered = match (start, end, reference) {
                (Some(start), Some(end), Some(reference)) => start.0 < end.0 && end.0 < reference.0,
                (None, None, _) => true,
                _ => false,
            };
            let spot = |mark: Option<(usize, SavedSpot)>| mark.map(|(_, spot)| spot);
            if !ordered
                || spot(start) != comment.range.map(|(start, _)| start)
                || spot(end) != comment.range.map(|(_, end)| end)
                || spot(reference) != comment.reference.as_ref().map(|(spot, _)| *spot)
            {
                return Some(false);
            }
            let run = written.get(&id);
            let as_planned = match comment.reference.as_ref().map(|(_, run)| run) {
                None => true,
                Some(ExpectedReference::Written(planned)) => run == Some(planned),
                Some(ExpectedReference::Source) => {
                    if source_runs.is_none() {
                        source_runs = Some(source_reference_runs(source, limits)?);
                    }
                    run.is_some() && run == source_runs.as_ref()?.get(&id)
                }
            };
            if !as_planned {
                return Some(false);
            }
        }
        Some(marks.is_empty())
    }
}

/// The reference runs in the body's own paragraphs of the `source` parts.
fn source_reference_runs(
    source: &[(String, Vec<u8>)],
    limits: &ParseLimits,
) -> Option<BTreeMap<u32, ReferenceRun>> {
    let content = read_written_body(source, limits)?;
    runs_by_id(content.iter().filter_map(|block| match block {
        BlockContent::Paragraph(paragraph) => Some(&**paragraph),
        _ => None,
    }))
}

/// The reference run of each comment in `paragraphs`; `None` where one repeats or has no id.
fn runs_by_id<'a>(
    paragraphs: impl IntoIterator<Item = &'a Paragraph>,
) -> Option<BTreeMap<u32, ReferenceRun>> {
    let mut runs = BTreeMap::new();
    for (id, run) in paragraphs
        .into_iter()
        .flat_map(|paragraph| reference_runs(&paragraph.content))
    {
        if runs.insert(id?, run).is_some() {
            return None;
        }
    }
    Some(runs)
}

fn marker_counts(
    part: &str,
    xml: Option<&[u8]>,
    limits: &ParseLimits,
) -> Result<MarkerCounts, SessionSaveError> {
    let mut counts = MarkerCounts::new();
    let markup = part.ends_with(".xml") || xml.is_some_and(super::is_markup);
    let Some(xml) = xml.filter(|xml| markup && may_hold_markers(xml)) else {
        return Ok(counts);
    };
    let document = parse_xml(xml, part, &mut ParseBudget::new(limits))
        .map_err(|error| SessionSaveError::Write(error.to_string()))?;
    let mut markers = Vec::new();
    if let Some(root) = document.root() {
        read_markers(root, false, &mut markers);
    }
    for (marker, id, _) in markers {
        *counts.entry((marker.into(), id)).or_default() += 1;
    }
    Ok(counts)
}

fn word_id(id: f64) -> Option<u32> {
    (id.fract() == 0.0 && (0.0..=f64::from(u32::MAX)).contains(&id)).then_some(id as u32)
}

/// Whether a save leaves `paragraph` out: one the editor added, with nothing typed in it.
fn unsaved(paragraph: &LiveParagraph, origin: &Origin) -> bool {
    origin.synthetic && paragraph.flow.units.is_empty() && paragraph.flow.references.is_empty()
}

/// The one body range `anchors` cover, in story offsets; `None` without an anchor. A range whose
/// text is gone can resolve with its ends crossed around text typed there later, and is a caret.
fn selection(anchors: &[ResolvedCommentAnchor]) -> Result<Option<(u32, u32)>, Unsupported> {
    let mut ranges = Vec::with_capacity(anchors.len());
    for anchor in anchors {
        if anchor.story != BODY_STORY {
            return Err(REFUSED);
        }
        ranges.push((anchor.start.min(anchor.end), anchor.end));
    }
    ranges.sort_unstable();
    let mut ranges = ranges.into_iter();
    let Some((start, mut end)) = ranges.next() else {
        return Ok(None);
    };
    for (next, last) in ranges {
        if next > end {
            return Err(REFUSED);
        }
        end = end.max(last);
    }
    Ok(Some((start, end)))
}

/// Where the story offset `raw` is; `None` before a block embed, as no paragraph can hold a
/// marker there.
fn locate(live: &[LiveParagraph], raw: u32) -> Option<Spot> {
    let paragraph = live.partition_point(|paragraph| paragraph.end < raw);
    let found = live.get(paragraph)?;
    Some(Spot {
        paragraph,
        place: found.flow.place(raw.checked_sub(found.inline)?),
    })
}

/// Finds where source ranges around nothing still are, reading each paragraph once.
struct Carets<'a> {
    live: &'a [LiveParagraph],
    source: &'a SourceAnchors,
    paragraphs: BTreeMap<u32, usize>,
    unchanged: BTreeMap<u32, bool>,
}

impl<'a> Carets<'a> {
    fn new(live: &'a [LiveParagraph], origins: &[Origin], source: &'a SourceAnchors) -> Self {
        Self {
            live,
            source,
            paragraphs: origins
                .iter()
                .enumerate()
                .filter_map(|(index, origin)| Some((origin.ordinal?, index)))
                .collect(),
            unchanged: BTreeMap::new(),
        }
    }

    /// The ends of the source range between `start` and `end`; `None` when it selects something
    /// or its paragraph is gone or changed.
    fn find(&mut self, start: (u32, Place), end: (u32, Place)) -> Option<(Spot, Spot)> {
        let (ordinal, place) = start;
        let paragraph = *self.paragraphs.get(&ordinal)?;
        let now = &self.live[paragraph].flow;
        let was = &self.source.paragraphs.get(&ordinal)?.flow;
        let unchanged = *self
            .unchanged
            .entry(ordinal)
            .or_insert_with(|| now.units == was.units && now.references == was.references);
        let spot = |place| Spot { paragraph, place };
        (unchanged && end.0 == ordinal && end.1.text_at == place.text_at)
            .then(|| (spot(place), spot(end.1)))
    }
}

/// The saved paragraphs the ranges of `comments` reach.
fn reached<'a>(comments: impl Iterator<Item = &'a ExpectedComment>) -> BTreeSet<usize> {
    let mut spans: Vec<(usize, usize)> = comments
        .filter_map(|comment| comment.range)
        .map(|(start, end)| (start.0, end.0))
        .collect();
    spans.sort_unstable();
    let mut reached = BTreeSet::new();
    let mut next = 0;
    for (start, end) in spans {
        reached.extend(start.max(next)..=end);
        next = next.max(end + 1);
    }
    reached
}

/// The nearest comment from `id` up its thread whose reference run the source has. `known` keeps
/// what each comment passed on the way found, so a long thread is walked once.
fn lender(
    id: u32,
    parents: &BTreeMap<u32, Option<u32>>,
    source: &SourceAnchors,
    known: &mut BTreeMap<u32, Option<u32>>,
) -> Option<u32> {
    let mut passed = Vec::new();
    let mut next = Some(id);
    let found = loop {
        let Some(id) = next else { break None };
        if let Some(found) = known.get(&id) {
            break *found;
        }
        if source.references.contains_key(&id) {
            break Some(id);
        }
        // Ends a thread that loops back here.
        known.insert(id, None);
        passed.push(id);
        next = parents.get(&id).copied().flatten();
    };
    known.extend(passed.into_iter().map(|id| (id, found)));
    found
}

/// The run a browser save writes after the range end of comment `id`; a reply's has the
/// formatting of its [`lender`].
fn generated_reference(id: u32, reply: bool, lender: Option<u32>, source: &SourceAnchors) -> Run {
    let mut formatting = lender
        .and_then(|lender| source.references.get(&lender))
        .and_then(|run| run.formatting.clone());
    let styled = !reply || source.reference_style;
    if styled {
        formatting = Some(TextFormatting {
            style_id: Some(REFERENCE_STYLE.to_owned()),
            ..formatting.unwrap_or_default()
        });
    }
    Run {
        node_type: RunType::Run,
        formatting,
        property_changes: None,
        content: vec![RunContent::CommentReference {
            id: Some(f64::from(id)),
        }],
        direction_scopes: Vec::new(),
    }
}

/// The range markers of `marks` as a browser save orders them at one offset: ranges closing,
/// then carets, then ranges opening, each by id.
fn browser_order(marks: &[Mark]) -> Vec<Mark> {
    let starts: BTreeSet<(u32, u32)> = marks
        .iter()
        .filter(|mark| mark.kind == Kind::Start)
        .map(|mark| (mark.id, mark.place.at))
        .collect();
    let carets: BTreeSet<(u32, u32)> = marks
        .iter()
        .filter(|mark| mark.kind == Kind::End)
        .map(|mark| (mark.id, mark.place.at))
        .filter(|end| starts.contains(end))
        .collect();
    let mut ranges: Vec<Mark> = marks
        .iter()
        .copied()
        .filter(|mark| mark.kind != Kind::Reference)
        .collect();
    ranges.sort_by_key(|mark| {
        let rank = match mark.kind {
            _ if carets.contains(&(mark.id, mark.place.at)) => 1,
            Kind::End => 0,
            _ => 2,
        };
        (mark.place.at, rank, mark.id, mark.kind)
    });
    ranges
}

#[cfg(test)]
mod tests;
