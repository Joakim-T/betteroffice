//! The comments a session save writes: kept as their source bytes while nothing touches them or
//! what they cover, otherwise written from the session and read back.

use std::cmp::Ordering::{self, Equal};
use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

use docx_parse::BlockContent;
use docx_parse::comments::Comment;
use docx_parse::relationships::{
    RelationshipTarget, office_document_path, parse_relationships, resolve_relationship_target,
};
use docx_parse::s9::S9DocumentBodyWire;
use docx_parse::serializer::S13ParagraphIds;
use docx_parse::xml::{
    ParseBudget, ParseLimits, XmlDocument, XmlElement, XmlNode, namespaces, parse_xml,
};
use docx_parse::{ParseError, Relationship};
use sha2::{Digest, Sha256};
use yrs::{Map, MapRef, ReadTxn, Transact};

use super::session::{SessionSaveError, Unsupported};
use crate::comment_seed::metadata_seeded;
use crate::identity::{ParagraphIdentities, ParagraphRef, SourceIndex};
use crate::structured::source::COMMENTS_PART;
use crate::{EditingDoc, SegmentContent};

mod anchors;
mod threads;

use anchors::SavedAnchors;
use threads::SavedThreads;

const BODY_STORY: &str = "body";
const COMMENT_PARTS: [&str; 5] = [
    "comments",
    "commentsExtended",
    "commentsIds",
    "commentsExtensible",
    "people",
];

const COMMENT_IDS_PART: &str = "word/commentsIds.xml";

/// Every field a stored comment may hold.
const COMMENT_FIELDS: [&str; 6] = ["anchors", "author", "body", "date", "done", "parentId"];

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Marker {
    Start,
    End,
    Reference,
}

/// The source paragraphs a comment's markers sit in, by ordinal.
#[derive(Clone, Copy, Debug, Default)]
pub(super) struct CommentSpan {
    range: Option<(u32, u32)>,
    reference: Option<u32>,
}

/// The comment definitions and markers of a package.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub struct SourceComments {
    parts: Vec<(String, Vec<u8>)>,
    linked: bool,
    defined: Vec<String>,
    /// Markers in part and document order; no ordinal where a save cannot keep one.
    markers: Vec<(Marker, String, Option<u32>)>,
}

impl SourceComments {
    pub fn read(parts: &[(String, Vec<u8>)], limits: &ParseLimits) -> Result<Self, ParseError> {
        let mut budget = ParseBudget::new(limits);
        budget.record_source_ordinals();
        let find = |path: &str| {
            parts
                .iter()
                .find(|(part, _)| part.eq_ignore_ascii_case(path))
        };
        let main = office_document_path(parts, &mut budget)?;
        let mut stories = BTreeSet::from([
            "word/footnotes.xml".to_owned(),
            "word/endnotes.xml".to_owned(),
        ]);
        let mut owned = BTreeSet::from([COMMENTS_PART.to_owned(), rels_path(COMMENTS_PART)]);
        let mut comment_targets = Vec::new();
        let mut unresolved = false;
        let rels = rels_path(&main);
        if let Some((_, xml)) = find(&rels) {
            for relationship in parse_relationships(xml, &rels, &mut budget)?.values() {
                let kind = relationship_kind(relationship);
                let story = matches!(kind, "header" | "footer" | "footnotes" | "endnotes");
                if !story && !COMMENT_PARTS.contains(&kind) {
                    continue;
                }
                let target = match resolve_relationship_target(&main, relationship) {
                    Ok(RelationshipTarget::Internal(target)) => Some(target.to_ascii_lowercase()),
                    Ok(RelationshipTarget::External(_)) => None,
                    Err(_) if story => {
                        unresolved = true;
                        continue;
                    }
                    Err(error) => return Err(error),
                };
                if kind == "comments" {
                    comment_targets.push(target.clone());
                }
                if let Some(target) = target {
                    if story {
                        stories.insert(target);
                    } else {
                        owned.insert(target);
                    }
                }
            }
        }
        if unresolved {
            // A reader may still find the part the target means, so any part may be that story.
            stories.extend(
                parts
                    .iter()
                    .filter(|(_, xml)| is_markup(xml) && may_hold_markers(xml))
                    .map(|(part, _)| part.to_ascii_lowercase())
                    .filter(|part| !owned.contains(part)),
            );
        }
        stories.remove(&main.to_ascii_lowercase());

        let mut markers = Vec::new();
        for story in std::iter::once(&main).chain(&stories) {
            let Some((part, xml)) = find(story).filter(|(_, xml)| may_hold_markers(xml)) else {
                continue;
            };
            let document = parse_xml(xml, part, &mut budget)?;
            if let Some(root) = document.root() {
                read_markers(root, story == &main, &mut markers);
            }
        }
        let mut defined = Vec::new();
        if let Some((part, xml)) = find(COMMENTS_PART) {
            let document = parse_xml(xml, part, &mut budget)?;
            if let Some(root) = document.root() {
                defined.extend(
                    root.child_elements()
                        .filter(|child| child.local_name() == "comment")
                        .map(|child| marker_id(child).to_owned()),
                );
                read_markers(root, false, &mut markers);
            }
        }
        Ok(Self {
            parts: parts
                .iter()
                .filter(|(part, _)| owned.contains(&part.to_ascii_lowercase()))
                .cloned()
                .collect(),
            linked: matches!(comment_targets.as_slice(), [Some(target)] if target == COMMENTS_PART),
            defined,
            markers,
        })
    }

    pub fn is_empty(&self) -> bool {
        self.defined.is_empty() && self.markers.is_empty()
    }

    /// Refuses comments whose definitions, markers or relationship are missing, repeated or
    /// outside a top-level body paragraph.
    pub fn validate(&self) -> Result<(), Unsupported> {
        self.spans().map(|_| ())
    }

    fn spans(&self) -> Result<BTreeMap<&str, CommentSpan>, Unsupported> {
        if self.is_empty() {
            return Ok(BTreeMap::new());
        }
        let mut spans = BTreeMap::new();
        for id in &self.defined {
            let canonical = id
                .parse::<i32>()
                .is_ok_and(|number| number >= 0 && number.to_string() == *id);
            if !canonical || spans.insert(id.as_str(), CommentSpan::default()).is_some() {
                return Err(Unsupported::Comments);
            }
        }
        if !self.linked {
            return Err(Unsupported::Comments);
        }
        let mut open = BTreeMap::new();
        for (marker, id, ordinal) in &self.markers {
            let id = id.as_str();
            let (Some(span), Some(ordinal)) = (spans.get_mut(id), *ordinal) else {
                return Err(Unsupported::Comments);
            };
            let fresh = span.range.is_none() && span.reference.is_none();
            let valid = match marker {
                Marker::Start => fresh && open.insert(id, ordinal).is_none(),
                Marker::End => {
                    fresh
                        && open.remove(id).is_some_and(|start| {
                            span.range = Some((start, ordinal));
                            true
                        })
                }
                Marker::Reference => {
                    !open.contains_key(id) && span.reference.replace(ordinal).is_none()
                }
            };
            if !valid {
                return Err(Unsupported::Comments);
            }
        }
        let unreferenced = |span: &CommentSpan| span.range.is_some() && span.reference.is_none();
        if !open.is_empty() || spans.values().any(unreferenced) {
            return Err(Unsupported::Comments);
        }
        Ok(spans)
    }

    /// Refuses a written package that changed a comment part or moved, dropped or added a marker.
    fn check_saved(
        &self,
        saved: &[(String, Vec<u8>)],
        limits: &ParseLimits,
    ) -> Result<(), SessionSaveError> {
        let saved = Self::read(saved, limits)
            .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        saved.validate()?;
        let order = |comments: &Self| -> Vec<(Marker, String)> {
            comments
                .markers
                .iter()
                .map(|(marker, id, _)| (*marker, id.clone()))
                .collect()
        };
        let part_map = |comments: &Self| -> BTreeMap<String, Vec<u8>> {
            comments.parts.iter().cloned().collect()
        };
        if order(self) != order(&saved) || part_map(self) != part_map(&saved) {
            return Err(Unsupported::Comments.into());
        }
        Ok(())
    }
}

/// The placed comments of a source package, with what each selects in the seeded body.
pub(crate) struct PlacedComments {
    source: SourceComments,
    selections: BTreeMap<String, Option<Selection>>,
    /// The paragraphs a save must not write: first and last ordinals, sorted and disjoint.
    covered: Vec<(u32, u32)>,
    covered_digest: [u8; 32],
}

/// What a source package says about its comments: `None` when it holds none.
pub(crate) type CommentEvidence = Result<Option<Arc<PlacedComments>>, Unsupported>;

/// Reads the comments of the package `bytes` and seeds it to learn what they select.
pub(crate) fn evidence(bytes: &[u8], limits: &ParseLimits) -> CommentEvidence {
    let refused = |_| Unsupported::Comments;
    let parts = ooxml_opc::unzip_parts(bytes).map_err(refused)?;
    let source = SourceComments::read(&parts, limits).map_err(|_| Unsupported::Comments)?;
    drop(parts);
    if source.is_empty() {
        return Ok(None);
    }
    let spans = source.spans()?;
    let seed = EditingDoc::new(1);
    crate::seed::seed_stories_with_limits(&seed, bytes, limits).map_err(refused)?;
    let body = BodyText::read(&seed, &seed.paragraph_identities()).ok_or(Unsupported::Comments)?;
    let mut selections = BTreeMap::new();
    let mut covered = Vec::new();
    for (id, span) in spans {
        let selection = body.selection(&seed, id).ok_or(Unsupported::Comments)?;
        if span.range != selection.map(|selection| (selection.start.0, selection.end.0)) {
            return Err(Unsupported::Comments);
        }
        selections.insert(id.to_owned(), selection);
        covered.extend(span.range);
        covered.extend(span.reference.map(|ordinal| (ordinal, ordinal)));
    }
    let covered = merged(covered);
    let covered_digest = body.digest(&covered).ok_or(Unsupported::Comments)?;
    Ok(Some(Arc::new(PlacedComments {
        source,
        selections,
        covered,
        covered_digest,
    })))
}

/// `spans` sorted, with those sharing a paragraph joined.
fn merged(mut spans: Vec<(u32, u32)>) -> Vec<(u32, u32)> {
    spans.sort_unstable();
    let mut merged: Vec<(u32, u32)> = Vec::new();
    for (start, end) in spans {
        match merged.last_mut() {
            Some(last) if start <= last.1 => last.1 = last.1.max(end),
            _ => merged.push((start, end)),
        }
    }
    merged
}

impl PlacedComments {
    /// Whether `edits`, as [`super::session::WrittenParagraphs::edits`] lists them, write a
    /// marker's paragraph or anything between a comment's first and last one.
    pub(super) fn covers(&self, edits: &BTreeSet<(u32, Ordering)>) -> bool {
        self.covered
            .iter()
            .any(|&(first, last)| edits.range((first, Equal)..=(last, Equal)).next().is_some())
    }
}

/// How a save writes the comments of a session that holds some.
pub(super) enum CommentPlan {
    /// The source's, which the save leaves as their source bytes.
    Kept(Arc<PlacedComments>),
    /// The session's, through [`EditingDoc::write_comments`].
    Written,
}

/// What a save's comments must read back as.
pub(super) enum CommentCheck {
    Kept(Arc<PlacedComments>),
    Written(Box<WrittenComments>),
}

pub(super) struct WrittenComments {
    threads: SavedThreads,
    anchors: SavedAnchors,
}

impl CommentCheck {
    pub(super) fn is_written(&self) -> bool {
        matches!(self, Self::Written(_))
    }

    /// Has the package write take the session's comments over the source's.
    pub(super) fn plan_write(&self, ids: &mut S13ParagraphIds) {
        let Self::Written(written) = self else {
            return;
        };
        ids.removed_comment_ids = written.threads.removed.iter().map(u32::to_string).collect();
        if written.threads.changed {
            ids.patched_parts.retain(|part| part.part != COMMENTS_PART);
        }
    }

    /// Refuses a package `saved` over `source` whose comments are not the ones planned.
    pub(super) fn check_saved(
        &self,
        source: &[(String, Vec<u8>)],
        saved: &[(String, Vec<u8>)],
        limits: &ParseLimits,
    ) -> Result<(), SessionSaveError> {
        match self {
            Self::Kept(placed) => placed.source.check_saved(saved, limits),
            Self::Written(written) => {
                SourceComments::read(saved, limits)
                    .map_err(|error| SessionSaveError::Write(error.to_string()))?
                    .validate()?;
                written.threads.check_saved(source, saved, limits)?;
                written.anchors.check_saved(source, saved, limits)
            }
        }
    }
}

/// The ids a save wrote its comments with, by Word comment id; empty when it kept the source's.
#[derive(Default)]
pub(super) struct WrittenCommentIds(BTreeMap<String, CommentIds>);

#[derive(Default)]
struct CommentIds {
    /// That of the last paragraph, which the companion parts name the comment by.
    para_id: Option<String>,
    durable_id: Option<String>,
    paragraphs: Vec<Option<String>>,
}

impl WrittenCommentIds {
    /// Reads the comment parts of the package `check` verified as `saved`.
    pub(super) fn read(
        check: &CommentCheck,
        saved: &[(String, Vec<u8>)],
        limits: &ParseLimits,
    ) -> Result<Self, SessionSaveError> {
        let mut ids = Self::default();
        if !matches!(check, CommentCheck::Written(written) if written.threads.changed) {
            return Ok(ids);
        }
        let mut budget = ParseBudget::new(limits);
        let mut parse = |path: &str| {
            saved
                .iter()
                .find(|(part, _)| part.eq_ignore_ascii_case(path))
                .map(|(part, xml)| parse_xml(xml, part, &mut budget))
                .transpose()
                .map_err(|error| SessionSaveError::Write(error.to_string()))
        };
        let (comments, companions) = (parse(COMMENTS_PART)?, parse(COMMENT_IDS_PART)?);
        let mut durable = BTreeMap::new();
        for entry in children(companions.as_ref(), "commentId") {
            if let Some(para_id) = entry.attribute(Some("w16cid"), "paraId")
                && let Some(id) = entry.attribute(Some("w16cid"), "durableId")
            {
                durable.insert(para_id.to_ascii_uppercase(), id.to_owned());
            }
        }
        for comment in children(comments.as_ref(), "comment") {
            let paragraphs: Vec<_> = comment
                .child_elements()
                .filter(|child| child.local_name() == "p")
                .map(|child| child.attribute(Some("w14"), "paraId").map(str::to_owned))
                .collect();
            let para_id = paragraphs
                .iter()
                .rev()
                .find_map(|id| id.as_deref().map(str::to_ascii_uppercase));
            let durable_id = ["w16cid", "w16cex"]
                .into_iter()
                .find_map(|prefix| comment.attribute(Some(prefix), "durableId"))
                .or_else(|| durable.get(para_id.as_ref()?).map(String::as_str))
                .map(str::to_owned);
            ids.0.insert(
                marker_id(comment).to_owned(),
                CommentIds {
                    para_id,
                    durable_id,
                    paragraphs,
                },
            );
        }
        Ok(ids)
    }

    /// Gives `comments` the ids they were written with, as reopening the package reads them.
    pub(super) fn adopt(&self, comments: &mut [Comment]) {
        for comment in comments {
            let Some(ids) = self.0.get(&comment.id.to_string()) else {
                continue;
            };
            comment.para_id.clone_from(&ids.para_id);
            if comment.durable_id.is_none() {
                comment.durable_id.clone_from(&ids.durable_id);
            }
            if comment.content.len() == ids.paragraphs.len() {
                for (paragraph, id) in comment.content.iter_mut().zip(&ids.paragraphs) {
                    if id.is_some() {
                        paragraph.para_id.clone_from(id);
                    }
                }
            }
            let mut blocks: Vec<_> = comment
                .block_content
                .iter_mut()
                .filter_map(|block| match block {
                    BlockContent::Paragraph(paragraph) => Some(paragraph),
                    _ => None,
                })
                .collect();
            if blocks.len() == ids.paragraphs.len() {
                for (paragraph, id) in blocks.iter_mut().zip(&ids.paragraphs) {
                    if id.is_some() && paragraph.para_id != *id {
                        Arc::make_mut(paragraph).para_id.clone_from(id);
                    }
                }
            }
        }
    }
}

/// The elements named `name` directly under the root of `document`.
fn children<'a>(
    document: Option<&'a XmlDocument>,
    name: &'a str,
) -> impl Iterator<Item = &'a XmlElement> {
    document
        .and_then(XmlDocument::root)
        .into_iter()
        .flat_map(|root| root.child_elements())
        .filter(move |child| child.local_name() == name)
}

/// A selection's ends as source paragraph ordinals and UTF-16 offsets in them.
#[derive(Clone, Copy, Debug, PartialEq)]
struct Selection {
    start: (u32, u32),
    end: (u32, u32),
}

/// The live body as UTF-16 units, embeds as one unit each, and its source paragraphs.
struct BodyText {
    units: Vec<u16>,
    /// Each paragraph's first unit, pilcrow and source ordinal.
    paragraphs: Vec<(u32, u32, Option<u32>)>,
}

impl BodyText {
    fn read(doc: &EditingDoc, identities: &ParagraphIdentities) -> Option<Self> {
        let ordinals: BTreeMap<&str, u32> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| match (&identity.paragraph, &identity.source) {
                (ParagraphRef::Session { story, para_id }, Some(source)) if story == BODY_STORY => {
                    Some((para_id.as_str(), source.paragraph_ordinal))
                }
                _ => None,
            })
            .collect();
        let mut units = Vec::new();
        let mut paragraphs = Vec::new();
        let mut start = 0;
        for segment in doc.story_segments(BODY_STORY).ok()? {
            match segment.content {
                SegmentContent::Text(text) => units.extend(text.encode_utf16()),
                SegmentContent::OtherEmbed { .. } => units.push(0xfffc),
                SegmentContent::Pilcrow(properties) => {
                    let pilcrow = units.len() as u32;
                    let ordinal = ordinals.get(properties.para_id.as_str()).copied();
                    paragraphs.push((start, pilcrow, ordinal));
                    units.push(u16::from(b'\n'));
                    start = pilcrow + 1;
                }
            }
        }
        Some(Self { units, paragraphs })
    }

    fn locate(&self, offset: u32) -> Option<(u32, u32)> {
        let index = self
            .paragraphs
            .partition_point(|&(_, pilcrow, _)| pilcrow < offset);
        let &(start, _, ordinal) = self.paragraphs.get(index)?;
        Some((ordinal?, offset - start))
    }

    /// Where comment `id` sits, `Some(None)` when it has no range; `None` when that is not one
    /// range of the body.
    fn selection(&self, doc: &EditingDoc, id: &str) -> Option<Option<Selection>> {
        match doc.resolve_comment(id).ok()?.as_slice() {
            [] => Some(None),
            [anchor] if anchor.story == BODY_STORY => Some(Some(Selection {
                start: self.locate(anchor.start)?,
                end: self.locate(anchor.end)?,
            })),
            _ => None,
        }
    }

    /// A digest of the text and source ordinals of every paragraph from the first to the last of
    /// each of `spans`, which are disjoint.
    fn digest(&self, spans: &[(u32, u32)]) -> Option<[u8; 32]> {
        let mut ends: BTreeMap<u32, (usize, usize)> = BTreeMap::new();
        for (index, &(_, _, ordinal)) in self.paragraphs.iter().enumerate() {
            if let Some(ordinal) = ordinal {
                ends.entry(ordinal).or_insert((index, index)).1 = index;
            }
        }
        let mut digest = Sha256::new();
        for (first, last) in spans {
            let (from, to) = (ends.get(first)?.0, ends.get(last)?.1);
            for &(start, pilcrow, ordinal) in self.paragraphs.get(from..=to)? {
                digest.update(ordinal.map_or(u64::MAX, u64::from).to_le_bytes());
                for unit in &self.units[start as usize..=pilcrow as usize] {
                    digest.update(unit.to_le_bytes());
                }
            }
        }
        Some(digest.finalize().into())
    }
}

impl EditingDoc {
    /// Refuses the session's source comments when a save could not keep them.
    // Used by betteroffice-docx; not part of the stable API.
    #[doc(hidden)]
    pub fn check_source_comments(&self) -> Result<(), SessionSaveError> {
        let source = self.source_index().ok_or(SessionSaveError::NoSource)?;
        self.kept_comments(&source, &self.paragraph_identities(), true)
            .map(|_| ())
            .map_err(Into::into)
    }

    /// How a save writes the session's comments; `None` when there are none. Without `writable`,
    /// refuses all but [`CommentPlan::Kept`]. See [`Self::kept_comments`] for `markers`.
    pub(super) fn comment_plan(
        &self,
        source: &SourceIndex,
        identities: &ParagraphIdentities,
        markers: bool,
        writable: bool,
    ) -> Result<Option<CommentPlan>, Unsupported> {
        match self.kept_comments(source, identities, markers) {
            Ok(kept) => return Ok(kept.map(CommentPlan::Kept)),
            Err(refusal) if !writable => return Err(refusal),
            Err(_) => {}
        }
        let defined = source.comment_evidence().clone()?.is_some();
        let txn = self.yrs_doc().transact();
        if defined && !metadata_seeded(&txn) {
            return Err(Unsupported::Comments);
        }
        let ids: Vec<String> = txn
            .get_map(crate::COMMENTS)
            .iter()
            .flat_map(|comments| comments.keys(&txn))
            .map(str::to_owned)
            .collect();
        drop(txn);
        let in_body = |id: &String| {
            self.resolve_comment(id)
                .is_ok_and(|anchors| anchors.iter().all(|anchor| anchor.story == BODY_STORY))
        };
        if !ids.iter().all(in_body) {
            return Err(Unsupported::Comments);
        }
        Ok(Some(CommentPlan::Written))
    }

    /// Puts the session's comments and their markers into the projected `body`, whose paragraphs
    /// are those of `keys`; refuses a marker change in a paragraph the save does not write.
    pub(super) fn write_comments(
        &self,
        body: &mut S9DocumentBodyWire,
        keys: &[String],
        writes: impl Fn(&str) -> bool,
    ) -> Result<CommentCheck, Unsupported> {
        let threads = self.saved_threads(body.comments.as_deref().unwrap_or_default())?;
        let anchors = self.project_anchors(&mut body.content, keys, &threads)?;
        if !anchors.affected.iter().all(|key| writes(key)) {
            return Err(Unsupported::Comments);
        }
        if threads.changed {
            body.comments = Some(threads.comments.clone());
        }
        Ok(CommentCheck::Written(Box::new(WrittenComments {
            threads,
            anchors,
        })))
    }

    /// The source comments when their values, selections and ids are the source's; `None` when
    /// there are none. `markers` also refuses markers in a source that defines no comment.
    pub(super) fn kept_comments(
        &self,
        source: &SourceIndex,
        identities: &ParagraphIdentities,
        markers: bool,
    ) -> Result<Option<Arc<PlacedComments>>, Unsupported> {
        let ids = self.source_comment_ids(true)?;
        if ids.is_none() && !markers {
            return Ok(None);
        }
        let (ids, placed) = match (ids, source.comment_evidence().clone()?) {
            (None, None) => return Ok(None),
            (Some(ids), Some(placed)) => (ids, placed),
            _ => return Err(Unsupported::Comments),
        };
        if !ids.iter().eq(placed.selections.keys()) {
            return Err(Unsupported::Comments);
        }
        let body = BodyText::read(self, identities).ok_or(Unsupported::Comments)?;
        let kept = placed
            .selections
            .iter()
            .all(|(id, selection)| body.selection(self, id) == Some(*selection));
        if !kept || body.digest(&placed.covered) != Some(placed.covered_digest) {
            return Err(Unsupported::Comments);
        }
        Ok(Some(placed))
    }

    /// Refuses comments added, removed, reanchored or given other values or ids than the source's.
    /// Where each still sits is for [`EditingDoc::matches_selective_save_seed`] to compare.
    pub(super) fn refuse_comment_edits(&self) -> Result<(), Unsupported> {
        let Some(ids) = self.source_comment_ids(false)? else {
            return Ok(());
        };
        let reanchored = self.source_metadata().is_some_and(|source| {
            let written = source.read().comment_writes.snapshot();
            written
                .iter()
                .any(|(_, field)| field.as_deref() == Some("anchors"))
        });
        if reanchored || ids.iter().any(|id| self.resolve_comment(id).is_err()) {
            return Err(Unsupported::Comments);
        }
        Ok(())
    }

    /// The ids of the stored comments, all with their source values; `None` when neither the
    /// session nor the source holds one. Refuses one an earlier save published an ID for, which
    /// the source lacks. `metadata` refuses state seeded without real values, which cannot tell a
    /// cleared field from a placeholder.
    fn source_comment_ids(&self, metadata: bool) -> Result<Option<BTreeSet<String>>, Unsupported> {
        let source = self.source_metadata();
        let ids = {
            let txn = self.yrs_doc().transact();
            let mut ids = BTreeSet::new();
            for (id, comment) in txn
                .get_map(crate::COMMENTS)
                .iter()
                .flat_map(|map| map.iter(&txn))
            {
                let fields = comment
                    .cast::<MapRef>()
                    .map_err(|_| Unsupported::Comments)?;
                if fields.keys(&txn).any(|key| !COMMENT_FIELDS.contains(&key)) {
                    return Err(Unsupported::Comments);
                }
                ids.insert(id.to_owned());
            }
            let defined = source
                .as_ref()
                .is_some_and(|source| !source.read().comments.is_empty());
            if ids.is_empty() && !defined {
                return Ok(None);
            }
            if !metadata_seeded(&txn)
                && (metadata
                    || source.as_ref().is_none_or(|source| {
                        !ids.iter().eq(source
                            .read()
                            .seeded_comments
                            .iter()
                            .collect::<BTreeSet<_>>())
                    }))
            {
                return Err(Unsupported::Comments);
            }
            ids
        };
        if source.is_none()
            || !self.changed_comment_metadata().is_empty()
            || self.published_comments().keys().any(|id| ids.contains(id))
        {
            return Err(Unsupported::Comments);
        }
        Ok(Some(ids))
    }
}

/// Whether the package writer refused because it could not place comment markers without losing
/// other markup. It reports that only as text.
pub(super) fn refuses_markers(error: &ParseError) -> bool {
    let ParseError::Canonical(message) = error else {
        return false;
    };
    message
        .strip_prefix("S13 package save: DOCX_MINIMAL_PATCH [UNSUPPORTED_STRUCTURE] ")
        .and_then(|rest| rest.split_once(": "))
        .is_some_and(|(_, detail)| {
            detail.starts_with("marker: moving a comment would drop ")
                || detail == "marker: the patch does not hold the model's comment markers"
        })
}

fn rels_path(part: &str) -> String {
    let (directory, name) = part.rsplit_once('/').unwrap_or(("", part));
    let separator = if directory.is_empty() { "" } else { "/" };
    format!("{directory}{separator}_rels/{name}.rels")
}

fn relationship_kind(relationship: &Relationship) -> &str {
    relationship
        .relationship_type
        .rsplit('/')
        .next()
        .unwrap_or_default()
}

/// Whether parsing `xml` could find a comment marker. XML names hold no references, so a part
/// without the bytes every marker's local name shares has none under any prefix, unless its
/// encoding can spell them otherwise (UTF-16 holds NUL, ISO-2022-JP escapes) or a DTD supplies them.
fn may_hold_markers(xml: &[u8]) -> bool {
    let holds = |bytes: &[u8]| memchr::memmem::find(xml, bytes).is_some();
    holds(b"commentR")
        || memchr::memchr2(0, 0x1b, xml).is_some()
        || holds(b"<!DOCTYPE")
        || std::str::from_utf8(xml).is_err()
}

/// Whether the first byte past byte order marks, white space and UTF-16 padding opens a tag.
fn is_markup(xml: &[u8]) -> bool {
    xml.iter()
        .find(|byte| !b"\0\t\n\r \xbb\xbf\xef\xfe\xff".contains(byte))
        == Some(&b'<')
}

fn marker_id(element: &XmlElement) -> &str {
    element.attribute(Some("w"), "id").unwrap_or_default()
}

fn marker(element: &XmlElement, scopes: &[&XmlElement]) -> Option<Marker> {
    let marker = match element.local_name() {
        "commentRangeStart" => Marker::Start,
        "commentRangeEnd" => Marker::End,
        "commentReference" => Marker::Reference,
        _ => return None,
    };
    let prefix = element.namespace_prefix();
    let declaration = prefix.map_or_else(|| "xmlns".to_owned(), |prefix| format!("xmlns:{prefix}"));
    std::iter::once(element)
        .chain(scopes.iter().rev().copied())
        .find_map(|scope| scope.attributes.get(&declaration))
        .map_or(prefix == Some("w"), |uri| {
            matches!(
                uri.as_str(),
                namespaces::W | "http://purl.oclc.org/ooxml/wordprocessingml/main"
            )
        })
        .then_some(marker)
}

/// Collects the comment markers under `root`, with an ordinal for those a save can keep: range
/// markers directly in a top-level body paragraph, references in one of its own runs.
fn read_markers(root: &XmlElement, main: bool, markers: &mut Vec<(Marker, String, Option<u32>)>) {
    let mut scopes: Vec<&XmlElement> = Vec::new();
    let mut pending = vec![(root, 0)];
    while let Some((element, depth)) = pending.pop() {
        scopes.truncate(depth);
        if let Some(marker) = marker(element, &scopes) {
            let paragraph = match (marker, scopes.as_slice()) {
                (Marker::Start | Marker::End, [_, body, paragraph]) => Some((body, paragraph)),
                (Marker::Reference, [_, body, paragraph, run]) if run.matches_name("w", "r") => {
                    Some((body, paragraph))
                }
                _ => None,
            };
            let ordinal = paragraph
                .filter(|(body, _)| main && body.matches_name("w", "body"))
                .and_then(|(_, paragraph)| paragraph.paragraph_ordinal);
            markers.push((marker, marker_id(element).to_owned(), ordinal));
        }
        scopes.push(element);
        pending.extend(element.children.iter().rev().filter_map(|node| match node {
            XmlNode::Element(child) => Some((child, depth + 1)),
            _ => None,
        }));
    }
}
