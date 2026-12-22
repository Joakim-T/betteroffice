//! Reads the paragraphs a save wrote back from the saved parts and compares them with the
//! session. Both sides resolve styles as seeding does, so what is compared is what a reader of the
//! saved file sees, not how the writer spelled it.

use std::cell::{OnceCell, RefCell};
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::rc::Rc;
use std::sync::Arc;

use docx_parse::BlockContent;
use docx_parse::formatting::{TextFormatting, text_scale};
use docx_parse::inline::{InlineNode, Run, RunContent, RunType};
use docx_parse::media::media_token_index;
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::paragraph_identity::{ParagraphOccurrence, paragraph_occurrences};
use docx_parse::s9::S9PackageWire;
use docx_parse::serializer::s13::element_span;
use docx_parse::serializer::{read_written_body, read_written_package};
use docx_parse::xml::ParseLimits;
use serde_json::{Map, Value, json};
use yrs::Any;

use super::nested::{
    ReadParagraph, StoryParagraph, keeps_unread_formatting, keeps_unread_markup,
    nested_synthetic_keys,
};
use super::{
    BODY_STORY, PartCheck, SOURCE_CONTAINER_KINDS, WrittenParagraphs, drop_moved_breaks,
    synthetic_keys,
};
use crate::identity::{ParagraphRef, SpliceAnchor};
use crate::projection::runs;
use crate::save::definitions::Definitions;
use crate::save::sections::json_equal;
use crate::seed::RunInheritance;
use crate::{EditingDoc, SegmentContent, StorySegment};

type Properties = Map<String, Value>;

/// Run properties the writer states as off, so a run without one must not read back with it.
const CLEARABLE: [&str; 13] = [
    "bold",
    "italic",
    "allCaps",
    "smallCaps",
    "strike",
    "doubleStrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "hidden",
    "rtl",
    "underline",
];
const FONT_SLOTS: [(&str, &str); 4] = [
    ("ascii", "asciiTheme"),
    ("hAnsi", "hAnsiTheme"),
    ("eastAsia", "eastAsiaTheme"),
    ("cs", "csTheme"),
];
const PARAGRAPH_PROPERTIES: [&str; 28] = [
    "pStyle",
    "numPr",
    "alignment",
    "bidi",
    "spaceBefore",
    "spaceAfter",
    "spaceBeforeLines",
    "spaceAfterLines",
    "beforeAutospacing",
    "afterAutospacing",
    "lineSpacing",
    "lineSpacingRule",
    "indentLeft",
    "indentRight",
    "indentFirstLine",
    "contextualSpacing",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "outlineLevel",
    "widowControl",
    "snapToGrid",
    "autoSpaceDE",
    "autoSpaceDN",
    "adjustRightInd",
    "borders",
    "shading",
    "tabs",
];
/// Properties a paragraph keeps from a list or style it has left, which it never states.
const LENT_PROPERTIES: [&str; 6] = [
    "indentLeft",
    "indentRight",
    "indentFirstLine",
    "borders",
    "shading",
    "tabs",
];

/// The parts of a saved package and the stories read from them.
pub(super) struct SavedStories<'a> {
    parts: &'a [(String, Vec<u8>)],
    pub(super) limits: &'a ParseLimits,
    /// Whether the save wrote a story besides the body, so that one read serves them all.
    auxiliary: bool,
    package: OnceCell<Option<S9PackageWire>>,
}

impl<'a> SavedStories<'a> {
    pub(super) fn new(
        parts: &'a [(String, Vec<u8>)],
        limits: &'a ParseLimits,
        auxiliary: bool,
    ) -> Self {
        Self {
            parts,
            limits,
            auxiliary,
            package: OnceCell::new(),
        }
    }

    pub(super) fn package(&self) -> Option<&S9PackageWire> {
        self.package
            .get_or_init(|| read_written_package(self.parts, self.limits))
            .as_ref()
    }

    /// The blocks of the root story `story`.
    fn blocks(&self, story: &str) -> Option<Vec<BlockContent>> {
        if story == BODY_STORY && !self.auxiliary {
            return read_written_body(self.parts, self.limits);
        }
        story_blocks(self.package()?, story).map(<[BlockContent]>::to_vec)
    }
}

/// The blocks `package` holds for the root story `story`.
pub(super) fn story_blocks<'a>(
    package: &'a S9PackageWire,
    story: &str,
) -> Option<&'a [BlockContent]> {
    if story == BODY_STORY {
        return Some(&package.document.content);
    }
    let (prefix, id) = story.split_once(':')?;
    let notes = match prefix {
        "hf" => {
            return package
                .header_entries
                .iter()
                .chain(&package.footer_entries)
                .flatten()
                .find(|(entry, _)| entry == id)
                .map(|(_, story)| story.content.as_slice());
        }
        "fn" => &package.footnotes,
        "en" => &package.endnotes,
        _ => return None,
    };
    notes
        .iter()
        .flatten()
        .find(|note| note.id.to_string() == id)
        .map(|note| note.content.as_slice())
}

/// A live paragraph of the part a check covers.
struct Held<'a> {
    key: String,
    root: &'a String,
    story: String,
    /// Whether it is in a table cell or content control of `root`.
    nested: bool,
    authored: bool,
}

/// Whether the paragraphs directly in `blocks` are those at the saved ordinals `expected`.
fn holds_in_order(blocks: &[BlockContent], expected: &[u32]) -> bool {
    blocks
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some(paragraph.source_ordinal),
            _ => None,
        })
        .eq(expected.iter().copied().map(Some))
}

impl EditingDoc {
    /// Whether each paragraph `check` wrote over `before` reads back from `after`, its part in
    /// `stories`, as the session holds it; `None` when one cannot be read.
    pub(super) fn reads_back(
        &self,
        check: &PartCheck,
        before: &[u8],
        after: &[u8],
        stories: &SavedStories<'_>,
        definitions: &Definitions,
    ) -> Option<bool> {
        let written = &check.written;
        if written.changed.is_empty()
            && written.inserted.is_empty()
            && (check.is_body() || written.removed.is_empty())
        {
            return Some(true);
        }
        let before_xml = std::str::from_utf8(before).ok()?;
        let after_xml = std::str::from_utf8(after).ok()?;
        let source = paragraph_occurrences(before_xml)?;
        let saved = paragraph_occurrences(after_xml)?;
        let (kept, inserted) = saved_ordinals(written, source.len() as u32);
        let mut read = Vec::new();
        for key in &written.changed {
            let ordinal = *written.seeded.get(key)?;
            let at = *kept.get(&ordinal)?;
            if written.spliced
                && occurrence_xml(before_xml, &source, ordinal)?
                    == occurrence_xml(after_xml, &saved, at)?
            {
                return Some(false);
            }
            read.push((key.as_str(), at));
        }
        let nested_synthetic = nested_synthetic_keys(&check.identities);
        let mut keys = Vec::new();
        for root in &check.stories {
            let synthetic = synthetic_keys(&check.identities, root);
            let paragraphs = if written.nested {
                self.story_paragraphs(root).ok()?
            } else {
                let keys = self.story_keys(root).ok()?.into_iter();
                keys.map(|key| StoryParagraph {
                    key,
                    story: root.clone(),
                })
                .collect()
            };
            keys.extend(paragraphs.into_iter().map(|StoryParagraph { key, story }| {
                let nested = story != *root;
                let synthetic = if nested {
                    nested_synthetic.contains(&key)
                } else {
                    synthetic.contains(&key)
                };
                let authored = !written.seeded.contains_key(&key) && !synthetic;
                Held {
                    key,
                    root,
                    story,
                    nested,
                    authored,
                }
            }));
        }
        let authored: Vec<&str> = keys
            .iter()
            .filter(|held| held.authored)
            .map(|held| held.key.as_str())
            .collect();
        if authored.len() != inserted.len() {
            return Some(false);
        }
        let landed: HashMap<&str, u32> = authored.into_iter().zip(inserted).collect();
        for held in keys.iter().filter(|held| held.authored) {
            read.push((held.key.as_str(), *landed.get(held.key.as_str())?));
        }

        let places: HashMap<&str, &Held<'_>> =
            keys.iter().map(|held| (held.key.as_str(), held)).collect();
        let mut contents = Vec::new();
        let mut blocks = HashMap::new();
        for story in &check.stories {
            let content = stories.blocks(story)?;
            if !check.is_body() {
                let expected: Vec<u32> = keys
                    .iter()
                    .filter(|held| held.root == story && !held.nested)
                    .filter_map(|held| {
                        let kept = written.seeded.get(&held.key).and_then(|at| kept.get(at));
                        kept.or_else(|| landed.get(held.key.as_str())).copied()
                    })
                    .collect();
                if !holds_in_order(&content, &expected) {
                    return Some(false);
                }
            }
            blocks.insert(story.as_str(), paragraphs_by_ordinal(&content));
            contents.push((story, content));
        }
        let mut source_blocks = None;
        let mut direct = Vec::with_capacity(read.len());
        let mut retained = Vec::new();
        let mut nested: HashMap<&str, HashMap<&str, Arc<Paragraph>>> = HashMap::new();
        for (key, at) in read {
            let held = *places.get(key)?;
            let paragraph = Arc::clone(blocks.get(held.root.as_str())?.get(&at)?);
            if !held.nested {
                direct.push((key.to_owned(), paragraph));
                continue;
            }
            // Also a retained one: the writer may have fallen back from its patch to the model.
            if let Some(&ordinal) = written.seeded.get(key)
                && !keeps_unread_markup(
                    occurrence_xml(before_xml, &source, ordinal)?,
                    occurrence_xml(after_xml, &saved, at)?,
                )?
            {
                return Some(false);
            }
            if !written.retained.contains(key) {
                nested
                    .entry(held.root.as_str())
                    .or_default()
                    .insert(key, paragraph);
                continue;
            }
            if source_blocks.is_none() {
                source_blocks = Some(source_paragraphs(
                    &check.part,
                    before,
                    stories.parts,
                    stories.limits,
                )?);
            }
            let source = source_blocks.as_ref()?.get(written.seeded.get(key)?)?;
            let expected = retyped(source, self.nested_text(check, key)?)?;
            retained.push((key.to_owned(), paragraph, Arc::new(expected)));
        }
        let changed: BTreeSet<u32> = written
            .changed
            .iter()
            .filter_map(|key| written.seeded.get(key).copied())
            .collect();
        let mut stories: BTreeMap<&str, Vec<&str>> = BTreeMap::new();
        for held in keys.iter().filter(|held| held.nested) {
            let at = match written.seeded.get(&held.key) {
                Some(ordinal) if changed.contains(ordinal) => kept.get(ordinal),
                None if held.authored => landed.get(held.key.as_str()),
                _ => continue,
            };
            let xml = occurrence_xml(after_xml, &saved, *at?)?;
            stories.entry(held.story.as_str()).or_default().push(xml);
        }
        for (story, after) in stories {
            let before = self
                .seeded_ordinals(story)
                .into_iter()
                .filter(|ordinal| changed.contains(ordinal) || written.removed.contains(ordinal))
                .map(|ordinal| occurrence_xml(before_xml, &source, ordinal))
                .collect::<Option<Vec<_>>>()?;
            if !keeps_unread_formatting(&before, &after)? {
                return Some(false);
            }
        }
        let moved_breaks = if check.is_body() {
            self.moved_breaks(written)?
        } else {
            HashMap::new()
        };
        let mut compared: Vec<ReadParagraph> = Vec::new();
        let reopened = if direct.is_empty() {
            None
        } else {
            Some(self.seeded_with(&direct)?)
        };
        for (key, paragraph) in direct {
            let mut live = self
                .paragraph_segments(places.get(key.as_str())?.root, &key)
                .ok()??;
            live.retain(|segment| !holds_block(segment));
            drop_moved_breaks(&mut live, moved_breaks.get(&key));
            let saved = reopened.as_ref()?.story_segments(&key).ok()?;
            compared.push((live, saved, paragraph, None));
        }
        for (key, paragraph, expected) in retained {
            let seeded = |paragraph: &Arc<Paragraph>| {
                let paragraph = [(key.clone(), Arc::clone(paragraph))];
                self.seeded_with(&paragraph)?.story_segments(&key).ok()
            };
            compared.push((seeded(&expected)?, seeded(&paragraph)?, paragraph, None));
        }
        for (story, content) in &contents {
            if let Some(nested) = nested.get(story.as_str()) {
                compared.extend(self.read_nested(story, content, nested)?);
            }
        }
        let comparison = Comparison::new(self);
        for (mut live, mut saved, paragraph, table) in compared {
            definitions.settle_live(&mut live);
            if check.places_references {
                live.retain(|segment| !is_comment_reference(segment));
                saved.retain(|segment| !is_comment_reference(segment));
            }
            if !comparison.same_paragraph(&live, &saved, &paragraph, table.as_ref())? {
                return Some(false);
            }
        }
        Some(true)
    }

    /// A scratch session holding each of `paragraphs` as the story its key names, resolved
    /// against this session's styles.
    pub(super) fn seeded_with(
        &self,
        paragraphs: &[(String, Arc<Paragraph>)],
    ) -> Option<EditingDoc> {
        let blocks: Vec<_> = paragraphs
            .iter()
            .map(|(key, paragraph)| (key.clone(), BlockContent::Paragraph(Arc::clone(paragraph))))
            .collect();
        self.seeded_blocks(&blocks)
    }

    /// A scratch session holding each of `blocks` as the story it is paired with, resolved against
    /// this session's styles.
    pub(super) fn seeded_blocks(&self, blocks: &[(String, BlockContent)]) -> Option<EditingDoc> {
        let blocks = blocks
            .iter()
            .map(|(story, block)| Some((story.clone(), [serde_json::to_value(block).ok()?])))
            .collect::<Option<Vec<_>>>()?;
        let stories: Vec<_> = blocks
            .iter()
            .map(|(key, blocks)| (key.clone(), blocks.as_slice()))
            .collect();
        let doc = EditingDoc::new(1);
        doc.package_depth.set(self.package_depth.get());
        crate::seed::seed_blocks(&doc, self.source_metadata().as_deref(), &stories).ok()?;
        Some(doc)
    }

    /// The text of a source paragraph in a table cell or content control.
    fn nested_text(&self, body: &PartCheck, key: &str) -> Option<String> {
        let story =
            body.identities
                .paragraphs
                .iter()
                .find_map(|identity| match &identity.paragraph {
                    ParagraphRef::Session { story, para_id }
                        if para_id == key && identity.source.is_some() =>
                    {
                        Some(story)
                    }
                    _ => None,
                })?;
        self.plain_text(story, key)
    }
}

/// Where the paragraphs `written` keeps and inserts land among the saved ones: the kept by
/// source ordinal, the inserted in order.
pub(super) fn saved_ordinals(
    written: &WrittenParagraphs,
    source: u32,
) -> (BTreeMap<u32, u32>, Vec<u32>) {
    let mut anchors = written.inserted.iter().peekable();
    let mut saved = 0..;
    let mut kept = BTreeMap::new();
    let mut inserted = Vec::new();
    for ordinal in 0..source {
        while anchors
            .next_if(|anchor| **anchor == SpliceAnchor::Before(ordinal))
            .is_some()
        {
            inserted.extend(saved.next());
        }
        if !written.removed.contains(&ordinal) {
            kept.extend(saved.next().map(|at| (ordinal, at)));
        }
        while anchors
            .next_if(|anchor| **anchor == SpliceAnchor::After(ordinal))
            .is_some()
        {
            inserted.extend(saved.next());
        }
    }
    (kept, inserted)
}

/// Whether `segment` is a block ahead of the paragraph, which only shares its unit.
pub(super) fn holds_block(segment: &StorySegment) -> bool {
    matches!(&segment.content, SegmentContent::OtherEmbed { kind, .. }
        if SOURCE_CONTAINER_KINDS.contains(&kind.as_str()))
}

/// Whether `segment` is the reference of a numbered comment.
fn is_comment_reference(segment: &StorySegment) -> bool {
    matches!(&segment.content, SegmentContent::OtherEmbed { kind, payload }
        if kind == "field"
            && matches!(payload.get("commentId"), Some(Any::Number(_)))
            && matches!(payload.get("modelKind"), Some(Any::String(kind)) if &**kind == "commentReference"))
}

fn occurrence_xml<'a>(
    xml: &'a str,
    paragraphs: &[ParagraphOccurrence],
    ordinal: u32,
) -> Option<&'a str> {
    let rest = &xml[paragraphs.get(ordinal as usize)?.tag.start..];
    rest.get(element_span(rest, &[])?)
}

/// Every paragraph of `blocks` by source ordinal, those in tables and content controls included.
pub(super) fn paragraphs_by_ordinal(blocks: &[BlockContent]) -> BTreeMap<u32, Arc<Paragraph>> {
    let mut paragraphs = BTreeMap::new();
    let mut pending: Vec<&BlockContent> = blocks.iter().collect();
    while let Some(block) = pending.pop() {
        match block {
            BlockContent::Paragraph(paragraph) => {
                if let Some(ordinal) = paragraph.source_ordinal {
                    paragraphs.insert(ordinal, Arc::clone(paragraph));
                }
            }
            BlockContent::Table(table) => pending.extend(
                table
                    .rows
                    .iter()
                    .flat_map(|row| &row.cells)
                    .flat_map(|cell| &cell.content),
            ),
            BlockContent::BlockSdt(control) => pending.extend(&control.content),
            BlockContent::RawXml(_) => {}
        }
    }
    paragraphs
}

/// The paragraphs of `body`, the source bytes of `part`, read beside the other saved `parts`.
fn source_paragraphs(
    part: &str,
    body: &[u8],
    parts: &[(String, Vec<u8>)],
    limits: &ParseLimits,
) -> Option<BTreeMap<u32, Arc<Paragraph>>> {
    let source: Vec<_> = parts
        .iter()
        .filter(|(path, _)| path != part && !path.contains("/media/"))
        .cloned()
        .chain([(part.to_owned(), body.to_vec())])
        .collect();
    Some(paragraphs_by_ordinal(&read_written_body(&source, limits)?))
}

/// `source`, a paragraph of at most one run, holding `text` instead: all a nested write changes.
/// A run without text seeds nothing for typed text to inherit, so its formatting is not expected.
fn retyped(source: &Paragraph, text: String) -> Option<Paragraph> {
    let holds_text = |run: &Run| {
        !run.content
            .iter()
            .all(|content| matches!(content, RunContent::Text { text, .. } if text.is_empty()))
    };
    let mut run = match source.content.as_slice() {
        [ParagraphContent::Inline(InlineNode::Run(run))] if holds_text(run) => run.clone(),
        [] | [ParagraphContent::Inline(InlineNode::Run(_))] => Run {
            node_type: RunType::Run,
            formatting: None,
            property_changes: None,
            content: Vec::new(),
            direction_scopes: Vec::new(),
        },
        _ => return None,
    };
    run.content = vec![RunContent::Text {
        text,
        preserve_space: None,
    }];
    let mut paragraph = source.clone();
    paragraph.content = vec![ParagraphContent::Inline(InlineNode::Run(run))];
    Some(paragraph)
}

/// What a run gets from its table, paragraph and run style alone.
struct Inherited {
    attrs: Properties,
    run: Properties,
}

/// A text run or embed with its story attributes and the run properties they amount to.
struct Piece<'a> {
    content: &'a SegmentContent,
    attrs: Properties,
    run: Properties,
}

/// The styles a paragraph gives its runs: the run formatting of its table's and the id of its own.
#[derive(Clone, Copy)]
struct ParagraphStyles<'a> {
    table: Option<&'a Value>,
    paragraph: Option<&'a str>,
}

type StyleKey = (Option<String>, Option<String>, Option<String>);

/// Compares paragraphs of `session` with saved ones, by what the styles they name give.
pub(super) struct Comparison<'a> {
    session: &'a EditingDoc,
    styles: RefCell<RunInheritance>,
    inherited: RefCell<HashMap<StyleKey, Rc<Inherited>>>,
}

impl<'a> Comparison<'a> {
    pub(super) fn new(session: &'a EditingDoc) -> Self {
        let styles = session.source_metadata().map_or_else(
            || RunInheritance::new(None),
            |source| source.projection_inheritance(),
        );
        Self {
            session,
            styles: RefCell::new(styles),
            inherited: RefCell::default(),
        }
    }

    /// Whether `saved`, the segments seeded from `paragraph`, hold what `live` does. `table` is the
    /// run formatting the table style gives the cell holding both.
    pub(super) fn same_paragraph(
        &self,
        live: &[StorySegment],
        saved: &[StorySegment],
        paragraph: &Paragraph,
        table: Option<&Value>,
    ) -> Option<bool> {
        let (live_mark, saved_mark) = (mark(live)?, mark(saved)?);
        if !same_mark(&live_mark, &saved_mark) {
            return Some(false);
        }
        let style = ParagraphStyles {
            table,
            paragraph: saved_mark.get("pStyle").and_then(Value::as_str),
        };
        let (live, saved) = (pieces(live)?, pieces(saved)?);
        Some(self.same_pieces(&live, &saved, style) && self.same_script(&live, paragraph, style))
    }

    fn inherited(&self, style: ParagraphStyles<'_>, run: Option<&str>) -> Rc<Inherited> {
        let ParagraphStyles { table, paragraph } = style;
        let key = (
            table.map(Value::to_string),
            paragraph.map(str::to_owned),
            run.map(str::to_owned),
        );
        Rc::clone(self.inherited.borrow_mut().entry(key).or_insert_with(|| {
            let mut styles = self.styles.borrow_mut();
            let attrs = match table {
                Some(table) => styles.table_run_attrs(paragraph, run, table.clone()),
                None => styles.run_attrs(paragraph, run),
            };
            let attrs: Properties = attrs.into_iter().collect();
            let run = effective(&attrs);
            Rc::new(Inherited { attrs, run })
        }))
    }

    fn same_pieces(
        &self,
        live: &[Piece<'_>],
        saved: &[Piece<'_>],
        style: ParagraphStyles<'_>,
    ) -> bool {
        let (mut live, mut saved) = (live.iter(), saved.iter());
        let (mut next_live, mut next_saved) = (live.next(), saved.next());
        let (mut live_at, mut saved_at) = (0, 0);
        loop {
            let (a, b) = match (next_live, next_saved) {
                (Some(a), Some(b)) => (a, b),
                (None, None) => return true,
                _ => return false,
            };
            let text = match (a.content, b.content) {
                (SegmentContent::Text(x), SegmentContent::Text(y)) => {
                    let (x, y) = (&x[live_at..], &y[saved_at..]);
                    let width = x.len().min(y.len());
                    let shared = x.get(..width);
                    if shared.is_none() || shared != y.get(..width) {
                        return false;
                    }
                    (live_at, saved_at) = (live_at + width, saved_at + width);
                    if width == x.len() {
                        (next_live, live_at) = (live.next(), 0);
                    }
                    if width == y.len() {
                        (next_saved, saved_at) = (saved.next(), 0);
                    }
                    shared.unwrap_or_default()
                }
                (
                    SegmentContent::OtherEmbed {
                        kind: x,
                        payload: live_payload,
                    },
                    SegmentContent::OtherEmbed {
                        kind: y,
                        payload: saved_payload,
                    },
                ) => {
                    if x != y || !self.same_payload(x, live_payload, saved_payload) {
                        return false;
                    }
                    (next_live, next_saved) = (live.next(), saved.next());
                    ""
                }
                _ => return false,
            };
            let run_style = b.run.get("styleId").and_then(Value::as_str);
            let inherited = self.inherited(style, run_style);
            if !same_marks(&a.attrs, &b.attrs) || !same_run(a, b, text, &inherited.run) {
                return false;
            }
        }
    }

    /// Whether `paragraph` states the languages and complex-script toggles `live` sets, which
    /// seeding leaves out of the story.
    fn same_script(
        &self,
        live: &[Piece<'_>],
        paragraph: &Paragraph,
        style: ParagraphStyles<'_>,
    ) -> bool {
        const TOGGLES: [&str; 2] = ["boldCs", "italicCs"];
        let set = |piece: &Piece<'_>| {
            piece.attrs.get("language").is_some_and(Value::is_object)
                || TOGGLES
                    .iter()
                    .any(|key| piece.attrs.get(*key).is_some_and(Value::is_boolean))
        };
        if !live.iter().any(set) {
            return true;
        }
        let mut characters = Vec::new();
        for content in &paragraph.content {
            match content {
                ParagraphContent::Inline(node) => push_characters(node, &mut characters),
                ParagraphContent::Tracked(change) => {
                    for node in &change.content {
                        push_characters(node, &mut characters);
                    }
                }
                _ => {}
            }
        }
        let mut characters = characters.into_iter();
        for piece in live {
            let SegmentContent::Text(text) = piece.content else {
                continue;
            };
            for character in text.chars() {
                let Some((saved, formatting)) = characters.next() else {
                    return false;
                };
                if saved != character || !same_language(piece.attrs.get("language"), formatting) {
                    return false;
                }
                for key in TOGGLES {
                    let Some(value) = piece.attrs.get(key).and_then(Value::as_bool) else {
                        continue;
                    };
                    let direct = formatting.and_then(|formatting| match key {
                        "boldCs" => formatting.bold_cs,
                        _ => formatting.italic_cs,
                    });
                    let run_style = formatting.and_then(|run| run.style_id.as_deref());
                    let saved = direct.unwrap_or_else(|| {
                        let inherited = self.inherited(style, run_style);
                        inherited.attrs.get(key).and_then(Value::as_bool) == Some(true)
                    });
                    if saved != value {
                        return false;
                    }
                }
            }
        }
        characters.next().is_none()
    }

    fn same_payload(
        &self,
        kind: &str,
        live: &BTreeMap<String, Any>,
        saved: &BTreeMap<String, Any>,
    ) -> bool {
        let canonical = |payload: &BTreeMap<String, Any>| {
            let mut payload = runs::attributes(payload).ok()?;
            if kind == "field" {
                payload.remove("fieldData");
            }
            Some(self.canonical_payload("", Value::Object(payload)))
        };
        match (canonical(live), canonical(saved)) {
            (Some(Some(live)), Some(Some(saved))) => close(&live, &saved),
            (Some(None), Some(None)) => true,
            _ => false,
        }
    }

    /// `value` without unset fields and the ids a write may renumber, its embedded JSON parsed and
    /// its pictures as their bytes.
    fn canonical_payload(&self, key: &str, value: Value) -> Option<Value> {
        match value {
            _ if matches!(key, "rId" | "docPr" | "sourceOrdinal" | "sourceRun") => None,
            Value::Null | Value::Bool(false) => None,
            Value::String(text) if text.is_empty() => None,
            Value::String(text) if matches!(key, "src" | "dataUrl") => {
                let url = media_token_index(&text)
                    .and_then(|_| self.session.media_table()?.resolve(&text))
                    .unwrap_or(text);
                let bytes = url
                    .split_once(";base64,")
                    .map(|(_, bytes)| bytes.to_owned());
                Some(Value::String(bytes.unwrap_or(url)))
            }
            Value::String(text) if key == "xml" => {
                Some(Value::String(without_namespace_declarations(&text)))
            }
            Value::String(text) if key.ends_with("Json") => match serde_json::from_str(&text) {
                Ok(value @ (Value::Object(_) | Value::Array(_))) => {
                    self.canonical_payload("", value)
                }
                _ => Some(Value::String(text)),
            },
            Value::Array(values) => Some(Value::Array(
                values
                    .into_iter()
                    .map(|value| self.canonical_payload("", value).unwrap_or(Value::Null))
                    .collect(),
            )),
            Value::Object(fields) => {
                let fields: Properties = fields
                    .into_iter()
                    .filter_map(|(key, value)| {
                        let value = self.canonical_payload(&key, value)?;
                        Some((key, value))
                    })
                    .collect();
                (!fields.is_empty()).then_some(Value::Object(fields))
            }
            value => Some(value),
        }
    }
}

/// Equality that forgives the fraction of a pixel a size loses to whole EMUs.
fn close(left: &Value, right: &Value) -> bool {
    match (left, right) {
        (Value::Number(left), Value::Number(right)) => left
            .as_f64()
            .zip(right.as_f64())
            .is_some_and(|(left, right)| (left - right).abs() < 1e-3),
        (Value::Array(left), Value::Array(right)) => {
            left.len() == right.len() && left.iter().zip(right).all(|(a, b)| close(a, b))
        }
        (Value::Object(left), Value::Object(right)) => {
            left.len() == right.len()
                && left
                    .iter()
                    .all(|(key, a)| right.get(key).is_some_and(|b| close(a, b)))
        }
        _ => left == right,
    }
}

fn without_namespace_declarations(xml: &str) -> String {
    let mut output = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(at) = rest.find(" xmlns") {
        output.push_str(&rest[..at]);
        let declaration = &rest[at..];
        let end = declaration
            .find(['"', '\''])
            .and_then(|open| {
                let quote = declaration[open..].chars().next()?;
                Some(open + 1 + declaration[open + 1..].find(quote)? + 1)
            })
            .unwrap_or(declaration.len());
        rest = &declaration[end..];
    }
    output.push_str(rest);
    output
}

fn mark(segments: &[StorySegment]) -> Option<Properties> {
    segments.iter().find_map(|segment| match &segment.content {
        SegmentContent::Pilcrow(properties) => runs::attributes(&properties.values).ok(),
        _ => None,
    })
}

fn pieces(segments: &[StorySegment]) -> Option<Vec<Piece<'_>>> {
    segments
        .iter()
        .filter(|segment| match &segment.content {
            SegmentContent::Text(text) => !text.is_empty(),
            SegmentContent::OtherEmbed { .. } => true,
            SegmentContent::Pilcrow(_) => false,
        })
        .map(|segment| {
            let attrs = runs::attributes(&segment.attributes).ok()?;
            Some(Piece {
                content: &segment.content,
                run: effective(&attrs),
                attrs,
            })
        })
        .collect()
}

fn push_characters<'a>(
    node: &'a InlineNode,
    characters: &mut Vec<(char, Option<&'a TextFormatting>)>,
) {
    match node {
        InlineNode::Run(run) => {
            let formatting = run.formatting.as_ref();
            for content in &run.content {
                let character = match content {
                    RunContent::Text { text, .. } => {
                        characters.extend(text.chars().map(|character| (character, formatting)));
                        None
                    }
                    RunContent::Tab => Some('\t'),
                    RunContent::SoftHyphen => Some('\u{ad}'),
                    RunContent::NoBreakHyphen => Some('\u{2011}'),
                    RunContent::Symbol { char: code, .. } => {
                        u32::from_str_radix(code, 16).ok().and_then(char::from_u32)
                    }
                    _ => None,
                };
                characters.extend(character.map(|character| (character, formatting)));
            }
        }
        InlineNode::Hyperlink(link) => {
            for child in link.structured_children.as_ref().unwrap_or(&link.children) {
                push_characters(child, characters);
            }
        }
        InlineNode::Tracked(change) => {
            for child in &change.content {
                push_characters(child, characters);
            }
        }
        _ => {}
    }
}

fn same_language(live: Option<&Value>, saved: Option<&TextFormatting>) -> bool {
    let Some(live) = live.and_then(Value::as_object) else {
        return true;
    };
    let saved = saved.and_then(|formatting| formatting.language.as_ref());
    [
        (
            live.get("latin").or_else(|| live.get("val")),
            saved.and_then(|language| language.latin.as_deref()),
        ),
        (
            live.get("eastAsia"),
            saved.and_then(|language| language.east_asia.as_deref()),
        ),
        (
            live.get("bidi"),
            saved.and_then(|language| language.bidi.as_deref()),
        ),
    ]
    .into_iter()
    .all(|(live, saved)| live.is_none_or(|live| live.as_str() == saved))
}

/// The author and date of a revision, whose id a save renumbers.
fn stamp(revision: Option<&Value>) -> Option<(&str, &str)> {
    let revision = revision?.as_object()?;
    let field = |key| {
        revision
            .get(key)
            .and_then(Value::as_str)
            .map_or("", str::trim)
    };
    let author = field("author");
    Some((
        if author.is_empty() { "Unknown" } else { author },
        field("date"),
    ))
}

fn same_marks(live: &Properties, saved: &Properties) -> bool {
    let link = |attrs: &Properties| {
        let link = attrs.get("hyperlink")?.as_object()?;
        let field = |key| {
            link.get(key)
                .and_then(Value::as_str)
                .unwrap_or_default()
                .to_owned()
        };
        let history = link.get("history").and_then(Value::as_bool);
        Some((field("href"), field("tooltip"), history))
    };
    [crate::INS, crate::DEL]
        .iter()
        .all(|key| stamp(live.get(*key)) == stamp(saved.get(*key)))
        && link(live) == link(saved)
        && holds_change(live, crate::format::RPR_CHANGE)
            == holds_change(saved, crate::format::RPR_CHANGE)
}

fn holds_change(attrs: &Properties, key: &str) -> bool {
    attrs.get(key).is_some_and(|value| match value {
        Value::Null | Value::Bool(false) => false,
        Value::Array(changes) => !changes.is_empty(),
        _ => true,
    })
}

/// The run properties `attrs` amount to, as the writer rounds and the parser reads them.
fn effective(attrs: &Properties) -> Properties {
    let mut run = runs::direct(attrs);
    for key in ["boldCs", "italicCs", "language"] {
        run.remove(key);
    }
    for key in [
        "fontSize",
        "fontSizeCs",
        "spacing",
        "position",
        "scale",
        "kerning",
    ] {
        let Some(value) = run.get(key).and_then(Value::as_f64) else {
            continue;
        };
        let rounded = (value + 0.5).floor();
        let read = if key == "scale" {
            text_scale(rounded)
        } else {
            Some(rounded)
        };
        match read {
            Some(value) => run.insert(key.to_owned(), json!(value)),
            None => run.remove(key),
        };
    }
    if let Some(Value::String(highlight)) = run.get_mut("highlight") {
        *highlight = highlight.trim_start_matches('#').to_ascii_lowercase();
    }
    if let Some(value) = run.get_mut("color") {
        *value = color(value);
    }
    if let Some(Value::Object(underline)) = run.get_mut("underline")
        && let Some(value) = underline.remove("color")
    {
        let value = color(&value);
        if value.as_object().is_some_and(|fields| !fields.is_empty()) {
            underline.insert("color".to_owned(), value);
        }
    }
    run
}

fn color(value: &Value) -> Value {
    let fields: Properties = ["rgb", "themeColor", "themeTint", "themeShade"]
        .into_iter()
        .filter_map(|key| {
            let value = value.get(key)?.as_str()?.trim_start_matches('#');
            (!value.is_empty() && !value.eq_ignore_ascii_case("auto"))
                .then(|| (key.to_owned(), Value::String(value.to_ascii_lowercase())))
        })
        .collect();
    Value::Object(fields)
}

/// The value of `key` in `run` unless it reads the same as none.
fn stated<'a>(run: &'a Properties, key: &str) -> Option<&'a Value> {
    run.get(key).filter(|value| match key {
        "spacing" | "position" | "kerning" => value.as_f64() != Some(0.0),
        "highlight" | "emphasisMark" | "effect" => value.as_str() != Some("none"),
        "underline" => value.get("style").and_then(Value::as_str) != Some("none"),
        "color" => value.as_object().is_some_and(|fields| !fields.is_empty()),
        _ => true,
    })
}

/// Whether two runs over `text` look alike. A property the live run does not state may read back
/// as its styles give it, except one the writer would have stated as off.
fn same_run(live: &Piece<'_>, saved: &Piece<'_>, text: &str, inherited: &Properties) -> bool {
    let keys: BTreeSet<&String> = live.run.keys().chain(saved.run.keys()).collect();
    keys.into_iter()
        .filter(|key| *key != "fontFamily")
        .all(|key| {
            let (a, b) = (stated(&live.run, key), stated(&saved.run, key));
            let from_style = stated(inherited, key);
            match (a, b) {
                (None, None) => true,
                (Some(a), Some(b)) => {
                    json_equal(a, b) || (key == "underline" && same_underline(a, b, from_style))
                }
                (Some(_), None) => false,
                (None, Some(b)) => {
                    let lent = key == "underline" && live.attrs.contains_key("underline");
                    !live.run.contains_key(key)
                        && (lent || !CLEARABLE.contains(&key.as_str()))
                        && from_style.is_some_and(|style| json_equal(style, b))
                }
            }
        })
        && same_fonts(&live.run, &saved.run, text, inherited)
}

/// Whether the underlines differ only by a color the live one leaves to its style.
fn same_underline(live: &Value, saved: &Value, style: Option<&Value>) -> bool {
    live.get("style") == saved.get("style")
        && live.get("color").is_none()
        && saved.get("color") == style.and_then(|style| style.get("color"))
}

type FontSlot<'a> = (Option<&'a str>, Option<&'a str>);

fn font_slot<'a>(run: &'a Properties, name: &str, theme: &str) -> FontSlot<'a> {
    let field = |key: &str| {
        run.get("fontFamily")
            .and_then(|fonts| fonts.get(key))
            .and_then(Value::as_str)
            .filter(|font| !font.is_empty())
    };
    (field(name), field(theme))
}

/// A theme font reads back with or without the name it resolves to.
fn same_font(left: FontSlot<'_>, right: FontSlot<'_>) -> bool {
    left.1 == right.1
        && (left.0 == right.0 || (left.1.is_some() && (left.0.is_none() || right.0.is_none())))
}

fn same_fonts(live: &Properties, saved: &Properties, text: &str, inherited: &Properties) -> bool {
    // A symbol reads back with its one font in every slot.
    let symbol = text
        .chars()
        .any(|character| matches!(character, '\u{f000}'..='\u{f8ff}'));
    let named = |font: &str| {
        FONT_SLOTS
            .iter()
            .any(|(name, theme)| font_slot(live, name, theme).0 == Some(font))
    };
    FONT_SLOTS.iter().all(|(name, theme)| {
        let (a, b) = (font_slot(live, name, theme), font_slot(saved, name, theme));
        same_font(a, b)
            || (a == (None, None) && same_font(b, font_slot(inherited, name, theme)))
            || (symbol && a.0.is_none_or(|font| b.0 == Some(font)) && b.0.is_some_and(named))
    })
}

/// Whether two paragraph marks give their paragraph the same properties. One the live mark does
/// not hold may read back from a style or list, but not as the paragraph's own.
fn same_mark(live: &Properties, saved: &Properties) -> bool {
    let original = |mark: &Properties, key: &str| -> Option<bool> {
        let original = mark.get("_originalFormatting")?.as_object()?;
        let present = |key: &str| original.get(key).is_some_and(|value| !value.is_null());
        Some(match key {
            "pStyle" => present("styleId"),
            "numPr" => present("numPr") && !present("numPrFromStyle"),
            key => present(key),
        })
    };
    let same = |key: &str| {
        let equal = match (property(live, key), property(saved, key)) {
            (Some(live), Some(saved)) => json_equal(&live, &saved),
            (None, None) => true,
            _ => false,
        };
        if equal {
            return true;
        }
        let held = live.get(key).is_some_and(|value| !value.is_null());
        let lent = LENT_PROPERTIES.contains(&key) && original(live, key) == Some(false);
        original(saved, key) != Some(true) && (!held || lent)
    };
    [crate::PPR_INS, crate::PPR_DEL]
        .iter()
        .all(|key| stamp(live.get(*key)) == stamp(saved.get(*key)))
        && holds_change(live, crate::PPR_CHANGE) == holds_change(saved, crate::PPR_CHANGE)
        && PARAGRAPH_PROPERTIES.into_iter().all(same)
}

/// The paragraph property `key` of `mark` as it reads back, or `None` when it has no effect.
fn property(mark: &Properties, key: &str) -> Option<Value> {
    let value = mark.get(key).filter(|value| !value.is_null())?;
    match key {
        "spaceBefore" | "spaceAfter" | "spaceBeforeLines" | "spaceAfterLines" | "lineSpacing"
        | "indentLeft" | "indentRight" | "indentFirstLine" => {
            let mut value = value.as_f64()?;
            if key == "indentFirstLine" && mark.get("hangingIndent") == Some(&Value::Bool(true)) {
                value = -(value.abs() + 0.5).floor();
            } else {
                value = (value + 0.5).floor();
            }
            (value != 0.0).then(|| json!(value))
        }
        "numPr" => {
            let field = |key| value.get(key).and_then(Value::as_f64);
            let list = field("numId").filter(|id| *id != 0.0)?;
            Some(json!([list, field("ilvl").unwrap_or(0.0)]))
        }
        "lineSpacingRule" => (value != "auto").then(|| value.clone()),
        "borders" | "shading" | "tabs" => loose(value),
        "beforeAutospacing" | "afterAutospacing" | "bidi" | "contextualSpacing" | "keepNext"
        | "keepLines" | "pageBreakBefore" => (value == &Value::Bool(true)).then(|| value.clone()),
        _ => Some(value.clone()),
    }
}

/// `value` without the defaults the writer spells out.
fn loose(value: &Value) -> Option<Value> {
    match value {
        Value::Null | Value::Bool(false) => None,
        Value::Number(number) if number.as_f64() == Some(0.0) => None,
        Value::String(text) if text.is_empty() => None,
        Value::String(text) => Some(Value::String(text.to_ascii_lowercase())),
        Value::Array(values) => {
            let values: Vec<_> = values.iter().filter_map(loose).collect();
            (!values.is_empty()).then_some(Value::Array(values))
        }
        Value::Object(fields) => {
            let fields: Properties = fields
                .iter()
                .filter(|(key, value)| {
                    !matches!(
                        (key.as_str(), value.as_str()),
                        ("pattern", Some("clear")) | ("leader", Some("none"))
                    ) && !(*key == "auto" && value.as_bool() == Some(true))
                })
                .filter_map(|(key, value)| Some((key.clone(), loose(value)?)))
                .collect();
            (!fields.is_empty()).then_some(Value::Object(fields))
        }
        value => Some(value.clone()),
    }
}
