//! Edits inside table cells and content controls: which of them a save writes, and what a save
//! holding them must read back as.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::rc::Rc;
use std::sync::Arc;

use docx_parse::BlockContent;
use docx_parse::inline::{InlineNode, Run, RunContent, RunType};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::serializer::S13SaveRequest;
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, XmlNode, parse_xml};
use yrs::Any;

use super::readback::{holds_block, paragraphs_by_ordinal};
use super::{
    SOURCE_CONTAINER_KINDS, STORY_DEFERRALS_KEPT, SessionSaveError, Unsupported, WrittenParagraphs,
    holds_spanning_field, read_source_part, retained_run_content,
};
use crate::content_controls::lock_state;
use crate::identity::{
    ParagraphIdentities, ParagraphOrigin, ParagraphRef, SourceIndex, cell_formatting,
};
use crate::projection::{ProjectionDeferral, ProjectionError, ProjectionFamily};
use crate::save::parse_source_part;
use crate::structured::source::{cell_table, story_root};
use crate::{EditingDoc, SegmentContent, StorySegment};

/// Elements a story shows or a reader recomputes; a written paragraph must hold every other one its
/// source does.
const SHOWN: &[&str] = &[
    "r",
    "t",
    "tab",
    "br",
    "cr",
    "sym",
    "noBreakHyphen",
    "softHyphen",
    "ins",
    "del",
    "delText",
    "proofErr",
    "lastRenderedPageBreak",
];
/// The `w:` run and paragraph properties the model holds.
const MODELED: &[&str] = &[
    "adjustRightInd",
    "autoSpaceDE",
    "autoSpaceDN",
    "b",
    "bCs",
    "bidi",
    "caps",
    "cnfStyle",
    "color",
    "contextualSpacing",
    "cs",
    "del",
    "dstrike",
    "effect",
    "em",
    "emboss",
    "highlight",
    "i",
    "iCs",
    "imprint",
    "ind",
    "ins",
    "jc",
    "keepLines",
    "keepNext",
    "kern",
    "lang",
    "numPr",
    "outline",
    "outlineLvl",
    "pBdr",
    "pStyle",
    "pageBreakBefore",
    "position",
    "rFonts",
    "rPr",
    "rStyle",
    "rtl",
    "sectPr",
    "shadow",
    "shd",
    "smallCaps",
    "snapToGrid",
    "spacing",
    "strike",
    "suppressAutoHyphens",
    "suppressLineNumbers",
    "sz",
    "szCs",
    "tabs",
    "u",
    "vanish",
    "vertAlign",
    "w",
    "widowControl",
    "w14:cntxtAlts",
    "w14:ligatures",
];

/// A paragraph and the story it is directly in.
pub(super) struct StoryParagraph {
    pub(super) key: String,
    pub(super) story: String,
}

/// A root story as the projection and the source hold it.
pub(super) struct RootStory<'a> {
    pub(super) story: &'a str,
    pub(super) part: &'a str,
    pub(super) content: &'a mut [BlockContent],
    pub(super) deferred: &'a [ProjectionDeferral],
    /// Its source blocks, in which a kept tab or line break must have a counterpart.
    pub(super) original: &'a [BlockContent],
}

/// What a save writes inside the tables and content controls of one root story.
#[derive(Default)]
pub(super) struct NestedEdits {
    /// The nested paragraphs it changes or adds.
    pub(super) written: BTreeSet<String>,
    /// How many of those the source lacks.
    pub(super) inserted: usize,
    /// The source ordinals of those it removes, each from a cell the session still holds.
    pub(super) removed: BTreeSet<u32>,
}

/// The segments the session and the saved package hold for a written paragraph, that paragraph and
/// the run formatting its cell's table style gives.
pub(super) type ReadParagraph = (
    Vec<StorySegment>,
    Vec<StorySegment>,
    Arc<Paragraph>,
    Option<serde_json::Value>,
);

impl EditingDoc {
    /// Every paragraph of `root` in document order, those of its cells and content controls included.
    pub(super) fn story_paragraphs(
        &self,
        root: &str,
    ) -> Result<Vec<StoryParagraph>, SessionSaveError> {
        let mut paragraphs = Vec::new();
        self.collect_paragraphs(root, &mut paragraphs)?;
        Ok(paragraphs)
    }

    fn collect_paragraphs(
        &self,
        story: &str,
        paragraphs: &mut Vec<StoryParagraph>,
    ) -> Result<(), SessionSaveError> {
        let segments = self
            .story_segments(story)
            .map_err(|error| ProjectionError::StoryRead {
                story_id: story.to_owned(),
                error,
            })?;
        for segment in segments {
            match segment.content {
                SegmentContent::Pilcrow(properties) => paragraphs.push(StoryParagraph {
                    key: properties.para_id,
                    story: story.to_owned(),
                }),
                SegmentContent::OtherEmbed { kind, payload } => {
                    for child in child_stories(&kind, &payload).into_iter().flatten() {
                        self.collect_paragraphs(&child, paragraphs)?;
                    }
                }
                SegmentContent::Text(_) => {}
            }
        }
        Ok(())
    }

    /// Checks what `written` does inside the tables and content controls of a root story, and
    /// refuses what its projection or the writer cannot carry. A paragraph of one run that only
    /// gained or lost text is retyped from its source and named in `written.retained`.
    pub(super) fn prepare_nested(
        &self,
        root: RootStory<'_>,
        source: &SourceIndex,
        identities: &ParagraphIdentities,
        written: &mut WrittenParagraphs,
    ) -> Result<NestedEdits, SessionSaveError> {
        let refused = || SessionSaveError::from(Unsupported::NestedParagraph);
        let RootStory {
            story: root,
            part,
            content,
            deferred,
            original,
        } = root;
        let synthetic = nested_synthetic_keys(identities);
        let mut paragraphs = self.story_paragraphs(root)?;
        paragraphs.retain(|paragraph| paragraph.story != root);
        let mut edits = NestedEdits::default();
        let mut stories: BTreeMap<&str, Vec<&str>> = BTreeMap::new();
        let mut edited: BTreeSet<&str> = BTreeSet::new();
        for StoryParagraph { key, story } in &paragraphs {
            stories.entry(story).or_default().push(key);
            let authored = !written.seeded.contains_key(key) && !synthetic.contains(key);
            // The writer adds paragraphs to cells, not directly to content controls.
            if authored && cell_table(story).is_none() {
                return Err(refused());
            }
            if authored || written.changed.contains(key) {
                edits.written.insert(key.clone());
                edits.inserted += usize::from(authored);
                edited.insert(story);
            }
        }
        let mut shortened: BTreeSet<&str> = BTreeSet::new();
        let mut removed = &written.removed - &self.seeded_ordinals(root);
        for &story in stories.keys() {
            if removed.is_empty() {
                break;
            }
            let here = &removed & &self.seeded_ordinals(story);
            if here.is_empty() {
                continue;
            }
            if cell_table(story).is_none() {
                return Err(refused());
            }
            removed = &removed - &here;
            edits.removed.extend(here);
            shortened.insert(story);
        }
        edited.extend(&shortened);
        if edited.is_empty() {
            return Ok(edits);
        }

        let originals = paragraphs_by_ordinal(original);
        let mut retyped = BTreeMap::new();
        let mut retained = BTreeSet::new();
        for StoryParagraph { key, story } in &paragraphs {
            if written.changed.contains(key)
                && let Some(&(ordinal, inherited)) = written.plain_text.get(key)
                && let Some(original) = originals.get(&ordinal)
                && let Some(text) = self.plain_text(story, key)
                && let Some(paragraph) = retype(original, &text, inherited)
            {
                retyped.insert(ordinal, Arc::new(paragraph));
                retained.insert(key.clone());
            }
        }
        let projected = |key: &str| edits.written.contains(key) && !retained.contains(key);

        for deferral in deferred {
            let kind = deferral.kind.as_str();
            let Some((&story, keys)) = stories.get_key_value(deferral.story_id.as_str()) else {
                continue;
            };
            if !edited.contains(story) || deferral.block || SOURCE_CONTAINER_KINDS.contains(&kind) {
                continue;
            }
            let refuses = match deferral.paragraph {
                None => {
                    !STORY_DEFERRALS_KEPT.contains(&kind)
                        && (shortened.contains(story) || keys.iter().any(|key| projected(key)))
                }
                Some(at) => keys.get(at).is_some_and(|key| {
                    projected(key)
                        && !(deferral.family == ProjectionFamily::Fields
                            && matches!(kind, "tab" | "break")
                            && written
                                .seeded
                                .get(*key)
                                .and_then(|ordinal| originals.get(ordinal))
                                .is_some_and(|original| self.keeps_breaks(story, key, original)))
                }),
            };
            if refuses {
                return Err(refused());
            }
        }

        let neighbours: BTreeSet<u32> = edited
            .iter()
            .flat_map(|story| self.seeded_ordinals(story))
            .collect();
        refuse_closed_controls(source, part, &neighbours)?;

        if !retyped.is_empty() {
            replace_nested(content, &retyped);
        }
        let seeded: BTreeSet<u32> = written.seeded.values().copied().collect();
        let mut blocks = Vec::new();
        collect_nested(content, false, &mut blocks);
        // A cell a vertical merge covers has no story, so its paragraphs are not the session's.
        blocks.retain(|paragraph| {
            paragraph
                .source_ordinal
                .is_none_or(|ordinal| seeded.contains(&ordinal))
        });
        let held: Vec<&str> = paragraphs
            .iter()
            .map(|paragraph| paragraph.key.as_str())
            .filter(|key| !synthetic.contains(*key))
            .collect();
        let settled = blocks.len() == held.len()
            && blocks.iter().zip(&held).all(|(paragraph, key)| {
                paragraph.source_ordinal == written.seeded.get(*key).copied()
                    && !(projected(key) && paragraph.content.iter().any(holds_spanning_field))
            });
        if !settled {
            return Err(refused());
        }
        written.nested = true;
        written.nested_inserted += edits.inserted;
        written.retained.extend(retained);
        Ok(edits)
    }

    /// The text of a paragraph holding nothing else, but for the blocks ahead of it.
    pub(super) fn plain_text(&self, story: &str, key: &str) -> Option<String> {
        let mut text = String::new();
        for segment in self.paragraph_segments(story, key).ok()?? {
            match &segment.content {
                SegmentContent::Text(value) => text.push_str(value),
                SegmentContent::Pilcrow(_) => {}
                SegmentContent::OtherEmbed { .. } if holds_block(&segment) => {}
                SegmentContent::OtherEmbed { .. } => return None,
            }
        }
        Some(text)
    }

    /// Whether a paragraph holds as many tabs and line breaks as its source, so that the
    /// projection, which takes them from there in order, gave each its own.
    fn keeps_breaks(&self, story: &str, key: &str, source: &Paragraph) -> bool {
        let Ok(Some(segments)) = self.paragraph_segments(story, key) else {
            return false;
        };
        let (mut live, mut original) = ((0, 0), (0, 0));
        for segment in &segments {
            match &segment.content {
                SegmentContent::Text(text) => live.0 += text.matches('\t').count(),
                SegmentContent::OtherEmbed { kind, .. } if kind == "tab" => live.0 += 1,
                SegmentContent::OtherEmbed { kind, .. } if kind == "break" => live.1 += 1,
                _ => {}
            }
        }
        for content in &source.content {
            let ParagraphContent::Inline(InlineNode::Run(run)) = content else {
                continue;
            };
            for item in &run.content {
                match item {
                    RunContent::Tab => original.0 += 1,
                    RunContent::Break { break_type, .. }
                        if !matches!(break_type.as_deref(), Some("page" | "column")) =>
                    {
                        original.1 += 1;
                    }
                    _ => {}
                }
            }
        }
        live == original
    }

    /// Reads the nested paragraphs `written`, by key, back from `content`, the saved blocks of
    /// `root`: each table or content control holding one is seeded whole, so its cells resolve the
    /// table's style as the session's do. `None` when the two hold different paragraphs.
    pub(super) fn read_nested(
        &self,
        root: &str,
        content: &[BlockContent],
        written: &HashMap<&str, Arc<Paragraph>>,
    ) -> Option<Vec<ReadParagraph>> {
        let blocks: Vec<&BlockContent> = content
            .iter()
            .filter(|block| matches!(block, BlockContent::Table(_) | BlockContent::BlockSdt(_)))
            .collect();
        let containers: Vec<Vec<String>> = self
            .story_segments(root)
            .ok()?
            .iter()
            .filter_map(|segment| match &segment.content {
                SegmentContent::OtherEmbed { kind, payload } => child_stories(kind, payload),
                _ => None,
            })
            .collect();
        if blocks.len() != containers.len() {
            return None;
        }
        let (metadata, source) = (self.source_metadata(), self.source_index());
        let mut read = Vec::new();
        for (index, (block, children)) in blocks.into_iter().zip(containers).enumerate() {
            let mut held = Vec::new();
            for child in &children {
                self.collect_paragraphs(child, &mut held).ok()?;
            }
            if !held
                .iter()
                .any(|paragraph| written.contains_key(paragraph.key.as_str()))
            {
                continue;
            }
            let name = format!("saved{index}");
            let reopened = self.seeded_blocks(&[(name.clone(), block.clone())])?;
            let saved = reopened.story_paragraphs(&name).ok()?;
            if saved.len() != held.len() {
                return None;
            }
            for (held, saved) in held.iter().zip(&saved) {
                let Some(paragraph) = written.get(held.key.as_str()) else {
                    continue;
                };
                let segments = |doc: &EditingDoc, at: &StoryParagraph| {
                    let mut segments = doc.paragraph_segments(&at.story, &at.key).ok()??;
                    segments.retain(|segment| !holds_block(segment));
                    Some(segments)
                };
                read.push((
                    segments(self, held)?,
                    segments(&reopened, saved)?,
                    Arc::clone(paragraph),
                    cell_formatting(metadata.as_deref(), source.as_deref(), &held.story).1,
                ));
            }
        }
        (read.len() == written.len()).then_some(read)
    }
}

/// The keys of the paragraphs seeding added to cells and content controls without one.
pub(super) fn nested_synthetic_keys(identities: &ParagraphIdentities) -> BTreeSet<String> {
    identities
        .paragraphs
        .iter()
        .filter(|identity| identity.origin == ParagraphOrigin::Synthetic)
        .filter_map(|identity| match &identity.paragraph {
            ParagraphRef::Session { story, para_id } if story_root(story) != story => {
                Some(para_id.clone())
            }
            _ => None,
        })
        .collect()
}

/// The stories of a table's cells or a content control, in order; `None` for any other embed.
fn child_stories(kind: &str, payload: &BTreeMap<String, Any>) -> Option<Vec<String>> {
    let story = |value: Option<&Any>| crate::read_types::payload_str(value).map(str::to_owned);
    match kind {
        "blockSdt" => Some(story(payload.get("story")).into_iter().collect()),
        "table" => {
            let mut stories = Vec::new();
            if let Some(Any::Array(rows)) = payload.get("rows") {
                for row in rows.iter() {
                    let Any::Map(row) = row else { continue };
                    let Some(Any::Array(cells)) = row.get("cells") else {
                        continue;
                    };
                    stories.extend(cells.iter().filter_map(|cell| match cell {
                        Any::Map(cell) => story(cell.get("story")),
                        _ => None,
                    }));
                }
            }
            Some(stories)
        }
        _ => None,
    }
}

/// `source`, a paragraph of at most one run of text, holding `text`; `None` when the run could not
/// carry it, or states formatting the text `inherited` instead.
fn retype(source: &Paragraph, text: &str, inherited: bool) -> Option<Paragraph> {
    let mut run = match source.content.as_slice() {
        [] => Run {
            node_type: RunType::Run,
            formatting: None,
            property_changes: None,
            content: Vec::new(),
            direction_scopes: Vec::new(),
        },
        [ParagraphContent::Inline(InlineNode::Run(run))]
            if run
                .content
                .iter()
                .all(|content| matches!(content, RunContent::Text { .. }))
                && !(inherited && run.formatting.is_some()) =>
        {
            run.clone()
        }
        _ => return None,
    };
    let mut paragraph = source.clone();
    paragraph.content.clear();
    if !text.is_empty() {
        let mut content = retained_run_content(text).ok()?;
        if let (
            [
                RunContent::Text {
                    preserve_space: Some(true),
                    ..
                },
            ],
            [RunContent::Text { preserve_space, .. }],
        ) = (run.content.as_slice(), content.as_mut_slice())
        {
            *preserve_space = Some(true);
        }
        run.content = content;
        paragraph
            .content
            .push(ParagraphContent::Inline(InlineNode::Run(run)));
    }
    Some(paragraph)
}

/// Puts `paragraphs`, by source ordinal, into the tables and content controls of `blocks`.
fn replace_nested(blocks: &mut [BlockContent], paragraphs: &BTreeMap<u32, Arc<Paragraph>>) {
    fn replace(blocks: &mut [BlockContent], paragraphs: &BTreeMap<u32, Arc<Paragraph>>) {
        for block in blocks.iter_mut() {
            if let BlockContent::Paragraph(paragraph) = block
                && let Some(replacement) = paragraph
                    .source_ordinal
                    .and_then(|ordinal| paragraphs.get(&ordinal))
            {
                *paragraph = Arc::clone(replacement);
            }
        }
        replace_nested(blocks, paragraphs);
    }
    for block in blocks {
        match block {
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        replace(&mut cell.content, paragraphs);
                    }
                }
            }
            BlockContent::BlockSdt(control) => {
                replace(&mut Arc::make_mut(control).content, paragraphs);
            }
            BlockContent::Paragraph(_) | BlockContent::RawXml(_) => {}
        }
    }
}

/// The paragraphs in the tables and content controls of `blocks`, in document order, and those
/// directly in it when `nested`.
fn collect_nested<'a>(
    blocks: &'a [BlockContent],
    nested: bool,
    paragraphs: &mut Vec<&'a Arc<Paragraph>>,
) {
    for block in blocks {
        match block {
            BlockContent::Paragraph(paragraph) if nested => paragraphs.push(paragraph),
            BlockContent::Table(table) => {
                for cell in table.rows.iter().flat_map(|row| &row.cells) {
                    collect_nested(&cell.content, true, paragraphs);
                }
            }
            BlockContent::BlockSdt(control) => collect_nested(&control.content, true, paragraphs),
            BlockContent::Paragraph(_) | BlockContent::RawXml(_) => {}
        }
    }
}

/// Refuses an edit beside the source paragraphs `ordinals` when one is in a content control, at any
/// level, that locks its content, shows its placeholder, which Word discards on the next edit, or
/// is bound to data, which Word reads its text from.
fn refuse_closed_controls(
    source: &SourceIndex,
    part: &str,
    ordinals: &BTreeSet<u32>,
) -> Result<(), SessionSaveError> {
    let xml = read_source_part(&source.bytes(), part).map_err(SessionSaveError::Write)?;
    if memchr::memmem::find(&xml, b"sdtPr").is_none() {
        return Ok(());
    }
    let mut budget = ParseBudget::new(&source.parse_limits);
    budget.record_source_ordinals();
    let root = parse_source_part(&xml, part, &mut budget)
        .map_err(|error| SessionSaveError::Write(error.to_string()))?;
    let mut pending: Vec<_> = root.iter().map(|root| (root, false)).collect();
    while let Some((element, closed)) = pending.pop() {
        let closed = closed || (element.matches_name("w", "sdt") && is_closed(element));
        if closed
            && element
                .paragraph_ordinal
                .is_some_and(|ordinal| ordinals.contains(&ordinal))
        {
            return Err(Unsupported::NestedParagraph.into());
        }
        pending.extend(element.child_elements().map(|child| (child, closed)));
    }
    Ok(())
}

fn is_closed(control: &XmlElement) -> bool {
    let Some(properties) = control.child("w", "sdtPr") else {
        return false;
    };
    let lock = properties
        .child("w", "lock")
        .and_then(|lock| lock.attribute(Some("w"), "val"));
    let (locked, _, known) = lock_state(lock);
    locked
        || !known
        || properties.child_by_local_name("dataBinding").is_some()
        || properties
            .child("w", "showingPlcHdr")
            .is_some_and(|flag| flag.parse_boolean_attribute(Some("w"), "val") != Some(false))
}

/// How many pairs of characters [`keeps_unread_formatting`] compares at most.
const COMPARISON_LIMIT: usize = 4_000_000;

/// A character a paragraph shows, or a stand-in for an element, with the elements around its run
/// and the properties of that run that the model lacks.
type Unit = (char, Option<Rc<str>>);

/// What neither a story nor the model holds of a paragraph.
#[derive(Default)]
struct Unread {
    /// Its paragraph and mark properties, then its elements, each with its attributes.
    markup: Vec<String>,
    text: Vec<Unit>,
}

/// Whether `saved`, a written paragraph, holds each element of `source` the comparison of segments
/// misses and each paragraph and mark property the model lacks, with their values and no other.
pub(super) fn keeps_unread_markup(source: &str, saved: &str) -> Option<bool> {
    Some(read_unread(&[source])?.markup == read_unread(&[saved])?.markup)
}

/// Whether the text the paragraphs `saved` keep of `source`, those a save wrote in one cell or
/// content control, keeps the run properties the model lacks: matching characters with the same
/// ones must keep as much text as matching characters alone. False when too long to tell.
pub(super) fn keeps_unread_formatting(source: &[&str], saved: &[&str]) -> Option<bool> {
    let (source, saved) = (read_unread(source)?.text, read_unread(saved)?.text);
    let (mut source, mut saved) = (source.as_slice(), saved.as_slice());
    while let ([first, before @ ..], [other, after @ ..]) = (source, saved)
        && first == other
    {
        (source, saved) = (before, after);
    }
    while let ([before @ .., last], [after @ .., other]) = (source, saved)
        && last == other
    {
        (source, saved) = (before, after);
    }
    if source
        .iter()
        .chain(saved)
        .all(|(_, properties)| properties.is_none())
    {
        return Some(true);
    }
    if source
        .len()
        .checked_mul(saved.len())
        .is_none_or(|pairs| pairs > COMPARISON_LIMIT)
    {
        return Some(false);
    }
    Some(
        common_units(source, saved, |left, right| left.0 == right.0)
            == common_units(source, saved, |left, right| left == right),
    )
}

/// The length of the longest common subsequence of `left` and `right`.
fn common_units(left: &[Unit], right: &[Unit], same: impl Fn(&Unit, &Unit) -> bool) -> usize {
    let mut row = vec![0; right.len() + 1];
    for left in left {
        let mut diagonal = 0;
        for (at, right) in right.iter().enumerate() {
            let above = row[at + 1];
            row[at + 1] = if same(left, right) {
                diagonal + 1
            } else {
                above.max(row[at])
            };
            diagonal = above;
        }
    }
    row[right.len()]
}

fn read_unread(paragraphs: &[&str]) -> Option<Unread> {
    let limits = ParseLimits::default();
    let mut unread = Unread::default();
    for xml in paragraphs {
        let document = parse_xml(xml.as_bytes(), "", &mut ParseBudget::new(&limits)).ok()?;
        collect_unread(document.root()?, None, &mut unread);
    }
    Some(unread)
}

fn collect_unread(element: &XmlElement, properties: Option<&Rc<str>>, unread: &mut Unread) {
    for child in element.child_elements() {
        let shown = match child.local_name() {
            "pPr" => {
                let own = unread_properties(child);
                let mark = child.child("w", "rPr").map(unread_properties);
                let mark = mark.unwrap_or_default();
                unread
                    .markup
                    .extend(own.iter().map(|property| format!("paragraph {property}")));
                unread
                    .markup
                    .extend(mark.iter().map(|property| format!("mark {property}")));
                continue;
            }
            "rPr" => continue,
            "r" => {
                let own = child
                    .child("w", "rPr")
                    .map(unread_properties)
                    .filter(|own| !own.is_empty())
                    .map(|own| own.concat());
                let own: Option<Rc<str>> = match (properties, own) {
                    (Some(around), Some(own)) => Some(Rc::from(format!("{around}{own}"))),
                    (around, own) => own.map(Rc::from).or_else(|| around.cloned()),
                };
                collect_unread(child, own.as_ref(), unread);
                continue;
            }
            "t" | "delText" => {
                let text = child.text_content();
                let units = text
                    .chars()
                    .map(|character| (character, properties.cloned()));
                unread.text.extend(units);
                continue;
            }
            "tab" => Some('\t'),
            "br" if matches!(child.attribute(Some("w"), "type"), Some("page" | "column")) => None,
            "br" | "cr" => Some('\n'),
            "noBreakHyphen" => Some('\u{2011}'),
            "softHyphen" => Some('\u{ad}'),
            "sym" => Some('\u{fffc}'),
            name if SHOWN.contains(&name) => {
                collect_unread(child, properties, unread);
                continue;
            }
            _ => None,
        };
        unread
            .text
            .push((shown.unwrap_or('\u{fffc}'), properties.cloned()));
        if shown.is_none() {
            let mut tag = String::new();
            push_tag(child, &mut tag);
            let around = format!("{}{tag}", properties.map_or("", |around| &**around));
            unread.markup.push(tag);
            collect_unread(child, Some(&Rc::from(around)), unread);
        }
    }
}

/// The properties directly in `element` that the model lacks, in one order whatever the source's.
fn unread_properties(element: &XmlElement) -> Vec<String> {
    let mut properties: Vec<String> = element
        .child_elements()
        .filter(|property| {
            let name = property.name.strip_prefix("w:").unwrap_or(&property.name);
            !MODELED.contains(&name)
        })
        .map(|property| {
            let mut text = String::new();
            push_element(property, &mut text);
            text
        })
        .collect();
    properties.sort_unstable();
    properties
}

fn push_element(element: &XmlElement, output: &mut String) {
    push_tag(element, output);
    for child in &element.children {
        match child {
            XmlNode::Element(child) => push_element(child, output),
            XmlNode::Text(text) | XmlNode::CData(text) => output.push_str(text.trim()),
        }
    }
    output.push_str("</>");
}

/// Appends the name and attributes of `element`, but for its namespace declarations.
fn push_tag(element: &XmlElement, output: &mut String) {
    let attributes: BTreeMap<&String, &String> = element
        .attributes
        .iter()
        .filter(|(name, _)| *name != "xmlns" && !name.starts_with("xmlns:"))
        .collect();
    output.push_str(&format!("<{} {attributes:?}>", element.name));
}

/// Drops from `request` the one empty paragraph of each cell a vertical merge covers, when the save
/// adds or removes paragraphs: the writer places those by the paragraphs it is told of, which the
/// session, having no story for such a cell, leaves out.
pub(super) fn drop_covered_paragraphs(request: &mut S13SaveRequest) {
    let moves = request
        .paragraph_ids
        .iter()
        .flat_map(|ids| &ids.spliced_parts)
        .any(|part| !part.inserted.is_empty() || !part.removed.is_empty());
    if moves {
        clear_covered_cells(&mut request.document.content);
        let furniture = request
            .header_entries
            .iter_mut()
            .chain(&mut request.footer_entries);
        for (_, story) in furniture {
            clear_covered_cells(&mut story.content);
        }
        for note in request.footnotes.iter_mut().chain(&mut request.endnotes) {
            clear_covered_cells(&mut note.content);
        }
    }
}

fn clear_covered_cells(blocks: &mut [BlockContent]) {
    for block in blocks {
        match block {
            BlockContent::Table(table) => {
                let merged = table.rows.iter().flat_map(|row| &row.cells).any(|cell| {
                    let formatting = cell.formatting.as_ref();
                    formatting.is_some_and(|cell| cell.v_merge.as_deref() == Some("continue"))
                });
                let kept = merged
                    .then(|| serde_json::to_value(&**table).ok())
                    .flatten()
                    .map(|table| crate::seed::source_cells(&table));
                let nested = table
                    .rows
                    .iter()
                    .flat_map(|row| &row.cells)
                    .flat_map(|cell| &cell.content)
                    .any(|block| !matches!(block, BlockContent::Paragraph(_)));
                if kept.is_none() && !nested {
                    continue;
                }
                for (at, row) in Arc::make_mut(table).rows.iter_mut().enumerate() {
                    for (index, cell) in row.cells.iter_mut().enumerate() {
                        let covered = kept.as_ref().is_some_and(|kept| {
                            kept.get(at).is_some_and(|kept| !kept.contains(&index))
                        });
                        if covered && is_blank(&cell.content) {
                            cell.content.clear();
                        } else {
                            clear_covered_cells(&mut cell.content);
                        }
                    }
                }
            }
            BlockContent::BlockSdt(control) => {
                clear_covered_cells(&mut Arc::make_mut(control).content);
            }
            BlockContent::Paragraph(_) | BlockContent::RawXml(_) => {}
        }
    }
}

fn is_blank(content: &[BlockContent]) -> bool {
    matches!(content, [BlockContent::Paragraph(paragraph)]
        if paragraph.content.is_empty()
            && paragraph.p_pr_ins.is_none()
            && paragraph.p_pr_del.is_none()
            && paragraph.property_changes.is_none())
}
