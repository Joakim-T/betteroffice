//! The comments a session save writes, with their values, reply links and Word ids, and the check
//! that the saved comment parts hold them and lost nothing else.

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::sync::Arc;

use docx_parse::inline::{InlineNode, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::paragraph_identity::{
    allocate_paragraph_id_where, format_paragraph_id, parse_paragraph_id,
};
use docx_parse::relationships::{
    RelationshipTarget, office_document_path, parse_relationships, resolve_relationship_target,
};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};
use docx_parse::{BlockContent, Comment};
use serde_json::{Value, json};
use yrs::{Any, Map, MapRef, Out, ReadTxn, Transact};

use super::{COMMENT_FIELDS, relationship_kind, rels_path};
use crate::comment_seed::metadata_seeded;
use crate::identity::{PublishedComments, PublishedRevisions, SavedComment};
use crate::save::session::{SessionSaveError, Unsupported};
use crate::structured::source::COMMENTS_PART;
use crate::{COMMENTS, EditingDoc};

const EXTENDED_PART: &str = "word/commentsExtended.xml";
const IDS_PART: &str = "word/commentsIds.xml";
const EXTENSIBLE_PART: &str = "word/commentsExtensible.xml";
/// The parts a comment change may write, by relationship type.
const WRITTEN_PARTS: [(&str, &str); 4] = [
    ("comments", COMMENTS_PART),
    ("commentsExtended", EXTENDED_PART),
    ("commentsIds", IDS_PART),
    ("commentsExtensible", EXTENSIBLE_PART),
];
const PEOPLE_PART: &str = "word/people.xml";
const CONTENT_TYPES: &str = "[Content_Types].xml";
/// Elements replacing a comment's plain body may drop, with everything in the last two.
const PLAIN_BODY: [&str; 7] = ["p", "r", "t", "br", "annotationRef", "pPr", "rPr"];

/// The comments a save writes.
pub(in crate::save) struct SavedThreads {
    /// The source's that remain, in source order, then new ones by session id. One the source
    /// gave no paragraph ID has the one an earlier save published for it.
    pub comments: Vec<Comment>,
    /// The Word id of every comment the save writes, by session id.
    pub word_ids: BTreeMap<String, u32>,
    /// Word ids of the source or of an earlier save whose comments are deleted.
    pub removed: BTreeSet<u32>,
    /// Whether anything differs from the source; if not, its comment parts keep their bytes.
    pub changed: bool,
    /// What the session changed of each source comment it changed.
    edits: BTreeMap<u32, Edit>,
    added: BTreeSet<u32>,
    published: BTreeMap<u32, SavedComment>,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
struct Edit {
    author: bool,
    date: bool,
    /// Its resolution or parent.
    thread: bool,
    body: Option<BodyEdit>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum BodyEdit {
    /// Other text in the source's runs.
    Text,
    /// Other paragraphs or runs.
    Replaced,
}

/// A comment as the shared state stores it.
struct Stored {
    author: Option<String>,
    date: Option<String>,
    done: bool,
    parent: Option<String>,
    body: Option<Any>,
}

impl Stored {
    fn read<T: ReadTxn>(fields: &MapRef, txn: &T) -> Result<Self, Unsupported> {
        if fields.keys(txn).any(|key| !COMMENT_FIELDS.contains(&key)) {
            return Err(Unsupported::Comments);
        }
        let text = |key: &str| match fields.get(txn, key) {
            None | Some(Out::Any(Any::Null | Any::Undefined)) => Ok(None),
            Some(Out::Any(Any::String(value))) => {
                Ok(Some(value.to_string()).filter(|value| !value.is_empty()))
            }
            Some(_) => Err(Unsupported::Comments),
        };
        Ok(Self {
            author: text("author")?,
            date: text("date")?,
            parent: text("parentId")?,
            done: match fields.get(txn, "done") {
                None | Some(Out::Any(Any::Null | Any::Undefined)) => false,
                Some(Out::Any(Any::Bool(done))) => done,
                Some(_) => return Err(Unsupported::Comments),
            },
            body: match fields.get(txn, "body") {
                None | Some(Out::Any(Any::Null | Any::Undefined)) => None,
                Some(Out::Any(body)) => Some(body),
                Some(_) => return Err(Unsupported::Comments),
            },
        })
    }

    /// The date a save writes, refused when Word would not read it back as one.
    fn saved_date(&self) -> Result<Option<String>, Unsupported> {
        match &self.date {
            Some(date) if !is_word_date(date) => Err(Unsupported::Comments),
            date => Ok(date.clone()),
        }
    }
}

impl EditingDoc {
    /// The comments a save over `source`, the source package's, writes. Refuses values it could
    /// not write and state that cannot tell them from the seed's placeholders. Reads only.
    pub(in crate::save) fn saved_threads(
        &self,
        source: &[Comment],
    ) -> Result<SavedThreads, Unsupported> {
        let mut origin = BTreeMap::new();
        for comment in source {
            let id = word_id(comment.id).ok_or(Unsupported::Comments)?;
            if origin.insert(id, comment).is_some() {
                return Err(Unsupported::Comments);
            }
        }
        let mut changes: BTreeMap<String, Vec<String>> = BTreeMap::new();
        let mut reported_whole = BTreeSet::new();
        for (id, field) in self.changed_comment_metadata() {
            match field {
                Some(field) => changes.entry(id).or_default().push(field),
                None => {
                    reported_whole.insert(id);
                }
            }
        }
        let metadata = self.source_metadata();
        let mut stored = BTreeMap::new();
        let seeded = {
            let txn = self.yrs_doc().transact();
            for (id, comment) in txn
                .get_map(COMMENTS)
                .iter()
                .flat_map(|comments| comments.iter(&txn))
            {
                let fields = comment
                    .cast::<MapRef>()
                    .map_err(|_| Unsupported::Comments)?;
                stored.insert(id.to_owned(), Stored::read(&fields, &txn)?);
            }
            metadata_seeded(&txn)
        };
        let unchanged = |ids: BTreeMap<String, u32>| SavedThreads {
            comments: source.to_vec(),
            word_ids: ids,
            removed: BTreeSet::new(),
            changed: false,
            edits: BTreeMap::new(),
            added: BTreeSet::new(),
            published: BTreeMap::new(),
        };
        let Some(metadata) = metadata else {
            return if source.is_empty() && stored.is_empty() {
                Ok(unchanged(BTreeMap::new()))
            } else {
                Err(Unsupported::Comments)
            };
        };
        let read = metadata.read();
        let published = self.published_comments();
        if !seeded && !(source.is_empty() && read.seeded_comments.is_empty()) {
            let placeholders: BTreeSet<&String> = read.seeded_comments.iter().collect();
            if !published.is_empty()
                || !changes.is_empty()
                || !reported_whole.is_empty()
                || !stored.keys().eq(placeholders)
            {
                return Err(Unsupported::Comments);
            }
            let ids = origin.keys().map(|id| (id.to_string(), *id)).collect();
            return Ok(unchanged(ids));
        }

        if self.paragraphs_hold_any(&published) {
            return Err(Unsupported::Comments);
        }
        let revisions = self.published_revisions();
        let word_ids = word_ids(origin.keys(), stored.keys(), &published, &revisions)
            .ok_or(Unsupported::Comments)?;
        let is_source = |key: &str| {
            word_ids
                .get(key)
                .is_some_and(|id| origin.contains_key(id) && id.to_string() == key)
        };
        let mut removed: BTreeSet<u32> = origin
            .keys()
            .filter(|id| !stored.contains_key(&id.to_string()))
            .copied()
            .collect();
        removed.extend(
            published
                .values()
                .filter(|comment| !stored.contains_key(&comment.key))
                .map(|comment| comment.word_id),
        );
        let parent_of = |comment: &Stored| match &comment.parent {
            None => Ok(None),
            Some(parent) => word_ids
                .get(parent)
                .map(|id| Some(f64::from(*id)))
                .ok_or(Unsupported::Comments),
        };

        let seeds: BTreeMap<&str, &[Value]> = read
            .comments
            .iter()
            .map(|seed| {
                let body = seed.seed_body.as_ref().unwrap_or(&seed.body);
                (seed.id.as_str(), body.as_slice())
            })
            .collect();
        let mut comments = Vec::with_capacity(stored.len());
        let mut edits = BTreeMap::new();
        let mut restored = false;
        for comment in source {
            let id = word_id(comment.id).ok_or(Unsupported::Comments)?;
            let key = id.to_string();
            let Some(live) = stored.get(&key) else {
                continue;
            };
            if reported_whole.contains(&key) {
                return Err(Unsupported::Comments);
            }
            let mut written = comment.clone();
            if let Some(known) = published.get(&key) {
                // An earlier save gave it an ID the source, which this one starts from, lacks.
                if written.para_id.is_some() {
                    return Err(Unsupported::Comments);
                }
                written.para_id = Some(known.para_id.clone());
                restored = true;
            }
            let Some(fields) = changes.get(&key) else {
                let orphaned = comment
                    .parent_id
                    .and_then(word_id)
                    .is_some_and(|parent| removed.contains(&parent));
                if orphaned {
                    return Err(Unsupported::Comments);
                }
                comments.push(written);
                continue;
            };
            let mut edit = Edit::default();
            written.parent_id = parent_of(live)?;
            for field in fields {
                match field.as_str() {
                    "author" => {
                        written.author = live.author.clone().unwrap_or_default();
                        edit.author = true;
                    }
                    "date" => {
                        written.date = live.saved_date()?;
                        edit.date = true;
                    }
                    "done" => {
                        written.done = Some(live.done);
                        written.status = status(live.done);
                        edit.thread = true;
                    }
                    "parentId" => edit.thread = true,
                    "body" => {
                        let seed = seeds.get(key.as_str()).ok_or(Unsupported::Comments)?;
                        let body = edit_body(&mut written, live.body.as_ref(), seed)
                            .ok_or(Unsupported::Comments)?;
                        edit.body = Some(body);
                    }
                    _ => return Err(Unsupported::Comments),
                }
            }
            comments.push(written);
            edits.insert(id, edit);
        }

        let mut added = BTreeSet::new();
        let mut ids = NewIds::new(self, source, &published);
        for (key, live) in stored.iter().filter(|(key, _)| !is_source(key)) {
            if read.seeded_comments.contains(key) {
                return Err(Unsupported::Comments);
            }
            let id = word_ids[key];
            let known = published.get(key);
            let (para_id, durable_id) = match known {
                Some(known) => (known.para_id.clone(), known.durable_id.clone()),
                None => (
                    ids.paragraph(id).ok_or(Unsupported::Comments)?,
                    ids.durable(key),
                ),
            };
            let mut content = new_body(live.body.as_ref()).ok_or(Unsupported::Comments)?;
            if let Some(last) = content.last_mut() {
                last.para_id = Some(para_id.clone());
            }
            comments.push(Comment {
                id: f64::from(id),
                author: live.author.clone().unwrap_or_default(),
                initials: None,
                date: live.saved_date()?,
                content,
                parent_id: parent_of(live)?,
                done: Some(live.done),
                status: status(live.done),
                author_id: None,
                durable_id,
                para_id: Some(para_id),
                date_utc: None,
                palette_index: 0.0,
                block_content: Vec::new(),
            });
            added.insert(id);
        }
        let changed =
            restored || comments.len() != source.len() || !edits.is_empty() || !added.is_empty();
        if changed && holds_cycle(&comments) {
            return Err(Unsupported::Comments);
        }
        Ok(SavedThreads {
            published: published
                .into_values()
                .filter(|comment| stored.contains_key(&comment.key))
                .map(|comment| (comment.word_id, comment))
                .collect(),
            comments,
            word_ids,
            removed,
            changed,
            edits,
            added,
        })
    }

    /// The Word identities `docx`, just saved from this state, gave the comments whose source
    /// does not fix them: new ones, and source ones that had no paragraph ID. Refuses bytes that
    /// lost a published one, or that hold one this could not report.
    pub(crate) fn written_comment_ids(&self, docx: &[u8]) -> Result<Vec<SavedComment>, String> {
        let keys: BTreeSet<String> = {
            let txn = self.yrs_doc().transact();
            txn.get_map(COMMENTS)
                .iter()
                .flat_map(|comments| comments.keys(&txn).map(str::to_owned))
                .collect()
        };
        if keys.is_empty() {
            return Ok(Vec::new());
        }
        let metadata = self
            .source_metadata()
            .ok_or("the session has no source comments")?;
        let source: BTreeSet<u32> = metadata
            .read()
            .comments
            .iter()
            .filter_map(|comment| comment.id.parse().ok())
            .collect();
        let published = self.published_comments();
        let revisions = self.published_revisions();
        let ids = word_ids(source.iter(), keys.iter(), &published, &revisions)
            .ok_or("the comments have no Word ids")?;
        let package = self.source_index().ok_or("the session has no source")?;
        let original = Identities::read(&package.bytes())?;
        let written = Identities::read(docx)?;
        let mut saved = Vec::new();
        for (key, word_id) in ids {
            let (para_id, durable_id) = written.of_comment(word_id);
            if let Some(known) = published.get(&key)
                && !known.is_held(para_id, durable_id)
            {
                return Err(format!(
                    "comment {key:?} was saved without its published ids"
                ));
            }
            let fixed = original.of_comment(word_id);
            if source.contains(&word_id) && fixed.0.is_some() {
                if (para_id, durable_id) != fixed {
                    return Err(format!("comment {key:?} was saved with other ids"));
                }
                continue;
            }
            let Some(para_id) = para_id else {
                if source.contains(&word_id) {
                    continue;
                }
                return Err(format!("comment {key:?} was saved without a paragraph ID"));
            };
            let free =
                parse_paragraph_id(para_id).is_some_and(|id| !self.source_holds_paragraph_id(id));
            if !free || (durable_id.is_none() && !source.contains(&word_id)) {
                return Err(format!("comment {key:?} was saved without usable ids"));
            }
            saved.push(SavedComment {
                para_id: para_id.clone(),
                durable_id: durable_id.cloned(),
                key,
                word_id,
            });
        }
        Ok(saved)
    }
}

/// Paragraph and durable ids for comments no save has published.
struct NewIds<'a> {
    doc: &'a EditingDoc,
    reserved: Option<BTreeSet<u32>>,
    /// Durable ids in use; `None` while no save has published any, when the writer draws them.
    durable: Option<BTreeSet<u32>>,
}

impl<'a> NewIds<'a> {
    fn new(doc: &'a EditingDoc, source: &[Comment], published: &PublishedComments) -> Self {
        let durable = (!published.is_empty()).then(|| {
            let source = source.iter().map(|comment| &comment.durable_id);
            let published = published.values().map(|comment| &comment.durable_id);
            source
                .chain(published)
                .flatten()
                .filter_map(|id| u32::from_str_radix(id, 16).ok())
                .collect()
        });
        Self {
            doc,
            reserved: None,
            durable,
        }
    }

    /// The one the package writer would allocate, unless something holds or held it.
    fn paragraph(&mut self, word_id: u32) -> Option<String> {
        let reserved = self
            .reserved
            .get_or_insert_with(|| self.doc.reserved_paragraph_ids());
        let owner = format!("comment:{word_id}");
        let id = allocate_paragraph_id_where(&owner, |id| reserved.contains(&id))?;
        reserved.insert(id);
        Some(format_paragraph_id(id))
    }

    fn durable(&mut self, key: &str) -> Option<String> {
        let used = self.durable.as_mut()?;
        let owner = format!("comment-durable:{key}");
        let id = allocate_paragraph_id_where(&owner, |id| used.contains(&id))?;
        used.insert(id);
        Some(format_paragraph_id(id))
    }
}

/// The Word id of each of `live`, which is in ascending order, as the browser's `savedCommentIds`
/// gives them: a source comment keeps its own and a published one what it was published with. Any
/// other keeps a numeric id nothing used, or takes the next after every used one, passing over
/// those published for `revisions`. `None` when no id Word accepts is left.
fn word_ids<'a>(
    source: impl Iterator<Item = &'a u32>,
    live: impl Iterator<Item = &'a String>,
    published: &PublishedComments,
    revisions: &PublishedRevisions,
) -> Option<BTreeMap<String, u32>> {
    let source: BTreeSet<u32> = source.copied().collect();
    let mut used = source.clone();
    used.extend(published.values().map(|comment| comment.word_id));
    let valid = |id: &u32| i32::try_from(*id).is_ok();
    let mut next = used.last().map_or(Some(1), |last| last.checked_add(1))?;
    used.extend(revisions.keys());
    let mut ids = BTreeMap::new();
    for key in live {
        let numeric = key
            .bytes()
            .all(|byte| byte.is_ascii_digit())
            .then(|| key.parse::<u32>().ok())
            .flatten()
            .filter(valid);
        let own = numeric.filter(|id| source.contains(id) && id.to_string() == *key);
        let id = match (own, published.get(key)) {
            (Some(own), _) => own,
            (None, Some(known)) => known.word_id,
            (None, None) => match numeric.filter(|id| !used.contains(id)) {
                Some(free) => free,
                None => {
                    while used.contains(&next) {
                        next = next.checked_add(1)?;
                    }
                    Some(next).filter(valid)?
                }
            },
        };
        used.insert(id);
        ids.insert(key.clone(), id);
    }
    let distinct: BTreeSet<u32> = ids.values().copied().collect();
    (distinct.len() == ids.len()).then_some(ids)
}

fn word_id(id: f64) -> Option<u32> {
    (id.fract() == 0.0 && (0.0..=f64::from(i32::MAX)).contains(&id)).then_some(id as u32)
}

fn status(done: bool) -> String {
    if done { "resolved" } else { "active" }.to_owned()
}

/// Whether following parents from some comment never ends.
fn holds_cycle(comments: &[Comment]) -> bool {
    let parents: BTreeMap<u32, u32> = comments
        .iter()
        .filter_map(|comment| Some((word_id(comment.id)?, word_id(comment.parent_id?)?)))
        .collect();
    let mut settled = BTreeSet::new();
    for start in parents.keys() {
        let mut path = BTreeSet::new();
        let mut at = *start;
        while !settled.contains(&at) {
            if !path.insert(at) {
                return true;
            }
            match parents.get(&at) {
                Some(parent) => at = *parent,
                None => break,
            }
        }
        settled.extend(path);
    }
    false
}

/// Whether `date` is `YYYY-MM-DDTHH:MM:SS`, with or without a fraction and `Z`. The writer takes
/// any other time zone for UTC.
fn is_word_date(date: &str) -> bool {
    let Some((moment, rest)) = date.split_at_checked(19) else {
        return false;
    };
    let shaped = moment
        .bytes()
        .zip(b"0000-00-00T00:00:00")
        .all(|(byte, shape)| match shape {
            b'0' => byte.is_ascii_digit(),
            shape => byte == *shape,
        });
    let rest = rest.strip_suffix('Z').unwrap_or(rest);
    let fraction = rest.strip_prefix('.').is_some_and(|digits| {
        !digits.is_empty() && digits.bytes().all(|byte| byte.is_ascii_digit())
    });
    shaped && (rest.is_empty() || fraction)
}

/// `date` without its fraction of a second and `Z`, neither of which every part writes.
fn whole_seconds(date: &str) -> &str {
    let date = date.strip_suffix('Z').unwrap_or(date);
    date.split_once('.').map_or(date, |(whole, _)| whole)
}

/// Gives `comment` the body `stored`, in its own runs when only their text differs from `seed`.
fn edit_body(comment: &mut Comment, stored: Option<&Any>, seed: &[Value]) -> Option<BodyEdit> {
    if let Some(texts) = edited_texts(comment, stored, seed) {
        let blockless = comment.block_content.is_empty();
        let blocks = comment
            .block_content
            .iter_mut()
            .filter_map(|block| match block {
                BlockContent::Paragraph(paragraph) => Some(Arc::make_mut(paragraph)),
                _ => None,
            });
        let in_blocks = retext(blocks, &texts) || blockless;
        return (retext(comment.content.iter_mut(), &texts) && in_blocks).then_some(BodyEdit::Text);
    }
    comment.content = new_body(stored)?;
    comment.block_content = Vec::new();
    Some(BodyEdit::Replaced)
}

/// The text of every text node of `comment` once its body is `stored`; `None` when more than text
/// differs from `seed` or the body holds more than runs and bookmarks.
fn edited_texts(comment: &Comment, stored: Option<&Any>, seed: &[Value]) -> Option<Vec<String>> {
    let plain = comment
        .block_content
        .iter()
        .all(|block| matches!(block, BlockContent::Paragraph(_)))
        && comment.content.iter().all(|paragraph| {
            paragraph.content.iter().all(|item| {
                matches!(
                    item,
                    ParagraphContent::Inline(
                        InlineNode::Run(_)
                            | InlineNode::BookmarkStart(_)
                            | InlineNode::BookmarkEnd(_)
                    )
                )
            })
        });
    if !plain {
        return None;
    }
    match stored? {
        Any::String(text) => {
            let [paragraph] = comment.content.as_slice() else {
                return None;
            };
            let mut contents = run_contents(paragraph);
            let one = matches!(contents.next(), Some(RunContent::Text { .. }));
            (one && contents.next().is_none() && !text.is_empty()).then(|| vec![text.to_string()])
        }
        Any::Array(blocks) if blocks.len() == seed.len() => {
            let mut texts = Vec::new();
            for (block, seed) in blocks.iter().zip(seed) {
                let block = serde_json::to_value(block).ok()?;
                if !same_but_text(&block, seed, &mut texts) {
                    return None;
                }
            }
            Some(texts)
        }
        _ => None,
    }
}

fn run_contents(paragraph: &Paragraph) -> impl Iterator<Item = &RunContent> {
    paragraph.content.iter().flat_map(|item| match item {
        ParagraphContent::Inline(InlineNode::Run(run)) => run.content.as_slice(),
        _ => &[],
    })
}

/// Sets the text nodes of `paragraphs` to `texts` in order; whether there are as many of both.
fn retext<'a>(paragraphs: impl Iterator<Item = &'a mut Paragraph>, texts: &[String]) -> bool {
    let mut texts = texts.iter();
    for paragraph in paragraphs {
        for item in &mut paragraph.content {
            let ParagraphContent::Inline(InlineNode::Run(run)) = item else {
                continue;
            };
            for content in &mut run.content {
                if let RunContent::Text { text, .. } = content {
                    let Some(edited) = texts.next() else {
                        return false;
                    };
                    text.clone_from(edited);
                }
            }
        }
    }
    texts.next().is_none()
}

/// Whether `stored` is `seed` with other text, which goes to `texts` in order. Neither a
/// paragraph's identity nor how its spaces are kept counts.
fn same_but_text(stored: &Value, seed: &Value, texts: &mut Vec<String>) -> bool {
    match (stored, seed) {
        (Value::Object(stored), Value::Object(seed)) => {
            let is_text = |value: &serde_json::Map<String, Value>| {
                value.get("type").and_then(Value::as_str) == Some("text")
            };
            if is_text(stored) && is_text(seed) {
                let text = stored.get("text").and_then(Value::as_str);
                texts.extend(text.map(str::to_owned));
                return text.is_some();
            }
            let counts = |key: &str| {
                !matches!(
                    key,
                    "paraId" | "textId" | "sourceOrdinal" | "repeatedParaId" | "paraIdAttribute"
                )
            };
            let fields = |value: &serde_json::Map<String, Value>| {
                value.keys().filter(|key| counts(key)).count()
            };
            fields(stored) == fields(seed)
                && seed
                    .iter()
                    .filter(|(key, _)| counts(key))
                    .all(|(key, seed)| {
                        stored
                            .get(key)
                            .is_some_and(|stored| same_but_text(stored, seed, texts))
                    })
        }
        (Value::Array(stored), Value::Array(seed)) => {
            stored.len() == seed.len()
                && stored
                    .iter()
                    .zip(seed)
                    .all(|(stored, seed)| same_but_text(stored, seed, texts))
        }
        (Value::Number(stored), Value::Number(seed)) => stored.as_f64() == seed.as_f64(),
        _ => stored == seed,
    }
}

/// The paragraphs of a new body; `None` when the comment writer would drop some of it.
fn new_body(stored: Option<&Any>) -> Option<Vec<Paragraph>> {
    let of_text = |text: &str| {
        let content = if text.is_empty() {
            json!([])
        } else {
            json!([{ "type": "run", "formatting": {}, "content": [{ "type": "text", "text": text }] }])
        };
        serde_json::from_value(json!({
            "type": "paragraph", "formatting": {}, "content": content,
        }))
        .ok()
        .map(|paragraph| vec![paragraph])
    };
    match stored {
        None | Some(Any::Null | Any::Undefined) => of_text(""),
        Some(Any::String(text)) => of_text(text),
        Some(Any::Array(blocks)) if blocks.is_empty() => of_text(""),
        Some(Any::Array(blocks)) => blocks.iter().map(new_paragraph).collect(),
        Some(_) => None,
    }
}

fn new_paragraph(block: &Any) -> Option<Paragraph> {
    let value = serde_json::to_value(block).ok()?;
    if value.get("type").and_then(Value::as_str) != Some("paragraph") {
        return None;
    }
    let mut paragraph: Paragraph = serde_json::from_value(value).ok()?;
    let plain = !formatted(&paragraph.formatting, &[])
        && paragraph.property_changes.is_none()
        && paragraph.p_pr_ins.is_none()
        && paragraph.p_pr_del.is_none()
        && paragraph.section_properties.is_none()
        && paragraph.content.iter().all(|item| {
            let ParagraphContent::Inline(InlineNode::Run(run)) = item else {
                return false;
            };
            !formatted(&run.formatting, &["bold", "italic"])
                && run.property_changes.is_none()
                && run.direction_scopes.is_empty()
                && run.content.iter().all(|content| match content {
                    RunContent::Text { .. } => true,
                    RunContent::Break { break_type, clear } => {
                        clear.is_none()
                            && matches!(break_type.as_deref(), None | Some("textWrapping"))
                    }
                    _ => false,
                })
        });
    if !plain {
        return None;
    }
    paragraph.para_id = None;
    paragraph.repeated_para_id = None;
    paragraph.para_id_attribute = None;
    paragraph.source_ordinal = None;
    paragraph.text_id = None;
    paragraph.extra_attributes.clear();
    paragraph.list_rendering = None;
    paragraph.rendered_page_break_before = None;
    Some(paragraph)
}

/// Whether `formatting` holds any property but `known`.
fn formatted(formatting: &impl serde::Serialize, known: &[&str]) -> bool {
    match serde_json::to_value(formatting) {
        Ok(Value::Null) => false,
        Ok(Value::Object(properties)) => properties
            .iter()
            .any(|(key, value)| !value.is_null() && !known.contains(&key.as_str())),
        _ => true,
    }
}

type Parts = [(String, Vec<u8>)];

fn find<'a>(parts: &'a Parts, path: &str) -> Option<&'a [u8]> {
    parts
        .iter()
        .find(|(part, _)| part.eq_ignore_ascii_case(path))
        .map(|(_, bytes)| bytes.as_slice())
}

impl SavedThreads {
    /// Refuses a package `saved` over `source` whose comment parts do not hold these comments,
    /// still hold a deleted one, or lost or changed anything else.
    pub(in crate::save) fn check_saved(
        &self,
        source: &[(String, Vec<u8>)],
        saved: &[(String, Vec<u8>)],
        limits: &ParseLimits,
    ) -> Result<(), SessionSaveError> {
        let kept = |path: &str| find(source, path) == find(saved, path);
        let held = if !kept(&rels_path(COMMENTS_PART)) || !kept(PEOPLE_PART) {
            None
        } else if self.changed {
            self.check_links(source, saved, limits)
                .and_then(|()| self.check_parts(source, saved, limits))
        } else {
            let linked = links(source, limits);
            (WRITTEN_PARTS.iter().all(|(_, path)| kept(path))
                && linked.is_some()
                && linked == links(saved, limits))
            .then_some(())
        };
        held.ok_or_else(|| Unsupported::Comments.into())
    }

    /// Every comment part is linked once and typed, beside every link and type of the source.
    fn check_links(&self, source: &Parts, saved: &Parts, limits: &ParseLimits) -> Option<()> {
        let linked = links(saved, limits)?;
        for (kind, path) in WRITTEN_PARTS {
            let targets = linked.iter().filter(|(linked, _)| linked == kind);
            let expected = find(saved, path).is_some();
            let mut targets = targets.map(|(_, target)| target);
            let target = targets.next();
            let right = match target {
                Some(target) => expected && target.eq_ignore_ascii_case(path),
                None => !expected,
            };
            if !right || targets.next().is_some() {
                return None;
            }
        }
        let relationships = |parts: &Parts| {
            let mut budget = ParseBudget::new(limits);
            let rels = rels_path(&office_document_path(parts, &mut budget).ok()?);
            match find(parts, &rels) {
                Some(xml) => parse_relationships(xml, &rels, &mut budget).ok(),
                None => Some(Default::default()),
            }
        };
        let (before, after) = (relationships(source)?, relationships(saved)?);
        if !before.iter().all(|(id, link)| after.get(id) == Some(link)) {
            return None;
        }
        let types = |parts: &Parts| {
            let xml = find(parts, CONTENT_TYPES)?;
            let document = parse_xml(xml, CONTENT_TYPES, &mut ParseBudget::new(limits)).ok()?;
            let mut types: Vec<XmlElement> = document.root()?.child_elements().cloned().collect();
            types.sort_by_cached_key(XmlElement::to_xml);
            Some(types)
        };
        let (before, after) = (types(source)?, types(saved)?);
        let mut remaining = after.iter();
        if !before
            .iter()
            .all(|entry| remaining.any(|candidate| candidate == entry))
        {
            return None;
        }
        WRITTEN_PARTS
            .iter()
            .filter(|(_, path)| find(saved, path).is_some())
            .all(|(kind, path)| {
                let mut typed = after.iter().filter(|entry| {
                    entry
                        .attributes
                        .get("PartName")
                        .is_some_and(|name| name.trim_start_matches('/').eq_ignore_ascii_case(path))
                });
                let one = typed
                    .next()
                    .and_then(|entry| entry.attributes.get("ContentType"));
                one.is_some_and(|one| one.ends_with(&format!(".{kind}+xml")))
                    && typed.next().is_none()
            })
            .then_some(())
    }

    fn check_parts(&self, source: &Parts, saved: &Parts, limits: &ParseLimits) -> Option<()> {
        let part = |parts, path| Part::find(parts, path, limits);
        let models: BTreeMap<u32, &Comment> = self
            .comments
            .iter()
            .map(|comment| Some((word_id(comment.id)?, comment)))
            .collect::<Option<_>>()?;
        let (before, after) = (part(source, COMMENTS_PART)?, part(saved, COMMENTS_PART)??);
        let (ids_before, ids_after) = (part(source, IDS_PART)?, part(saved, IDS_PART)?);
        let extended = (part(source, EXTENDED_PART)?, part(saved, EXTENDED_PART)?);
        let extensible = (
            part(source, EXTENSIBLE_PART)?,
            part(saved, EXTENSIBLE_PART)?,
        );
        let mut written = after.children.iter();
        let mut gained = BTreeSet::new();
        let (mut gone_paragraphs, mut gone_durable) = (BTreeSet::new(), BTreeSet::new());
        let source_ids = Identities::of(before.as_ref(), ids_before.as_ref());
        if let Some(before) = &before {
            if before.shell != after.shell {
                return None;
            }
            for (element, xml) in &before.children {
                let id = comment_id(element);
                if let Some(id) = id.filter(|id| self.removed.contains(id)) {
                    if let Some(para) = source_ids.paragraphs.get(&id) {
                        gone_durable.extend(source_ids.durable.get(para).cloned());
                        gone_paragraphs.insert(para.clone());
                    }
                    continue;
                }
                let (saved_element, saved_xml) = written.next()?;
                let Some(id) = id else {
                    if xml != saved_xml {
                        return None;
                    }
                    continue;
                };
                let mut saved_xml = (*saved_xml).to_owned();
                let para_ids = (last_paragraph_id(element), last_paragraph_id(saved_element));
                match para_ids {
                    (None, Some(para_id)) => {
                        parse_paragraph_id(&para_id)?;
                        saved_xml = without_paragraph_id(&saved_xml, xml, &para_id);
                        gained.insert(id);
                    }
                    (before, after) if before != after => return None,
                    _ => {}
                }
                check_kept(
                    self.edits.get(&id).copied().unwrap_or_default(),
                    models.get(&id)?,
                    (element, *xml),
                    (saved_element, &saved_xml),
                )?;
            }
        }
        let mut new = self.added.clone();
        for (element, _) in written {
            let id = comment_id(element)?;
            if !new.remove(&id) {
                return None;
            }
            check_added(models.get(&id)?, element)?;
        }
        if !new.is_empty() {
            return None;
        }

        let ids = Identities::of(Some(&after), ids_after.as_ref());
        let mut seen = BTreeSet::new();
        let mut paragraphs = ids.paragraphs.values();
        if !paragraphs.all(|id| seen.insert(id) && !gone_paragraphs.contains(id)) {
            return None;
        }
        let fresh: BTreeSet<u32> = self.added.union(&gained).copied().collect();
        let of = |ids_of: &BTreeSet<u32>| -> BTreeSet<String> {
            ids_of
                .iter()
                .filter_map(|id| ids.paragraphs.get(id).cloned())
                .collect()
        };
        let durable_of = |ids_of: &BTreeSet<u32>| -> BTreeSet<String> {
            of(ids_of)
                .iter()
                .filter_map(|para| ids.durable.get(para).cloned())
                .collect()
        };
        let edited = |changed: fn(&Edit) -> bool| -> BTreeSet<u32> {
            self.edits
                .iter()
                .filter(|(_, edit)| changed(edit))
                .map(|(id, _)| *id)
                .collect()
        };
        check_rows(
            (extended.0.as_ref(), extended.1.as_ref()),
            "paraId",
            &gone_paragraphs,
            &["done", "paraIdParent"],
            &of(&edited(|edit| edit.thread)),
            &of(&models.keys().copied().collect()),
        )?;
        check_rows(
            (ids_before.as_ref(), ids_after.as_ref()),
            "paraId",
            &gone_paragraphs,
            &[],
            &BTreeSet::new(),
            &of(&fresh),
        )?;
        check_rows(
            (extensible.0.as_ref(), extensible.1.as_ref()),
            "durableId",
            &gone_durable,
            &["dateUtc"],
            &durable_of(&edited(|edit| edit.date)),
            &durable_of(&fresh),
        )?;
        let dates = extensible
            .1
            .map(|part| part.keyed("dateUtc", "durableId"))
            .unwrap_or_default();

        let threads = Threads::of(&after, extended.1.as_ref())?;
        for (id, model) in &models {
            let (done, parent) = threads.get(*id)?;
            if done != (model.done == Some(true)) || parent != model.parent_id.and_then(word_id) {
                return None;
            }
            let para = ids.paragraphs.get(id);
            let durable = para.and_then(|para| ids.durable.get(para));
            if let Some(published) = self.published.get(id)
                && !published.is_held(para, durable)
            {
                return None;
            }
            if self.added.contains(id) {
                if para != model.para_id.as_ref() || !threads.rows.contains_key(para?) {
                    return None;
                }
                if model.durable_id.is_some() && durable != model.durable_id.as_ref() {
                    return None;
                }
                durable?;
            }
            let dated = self.added.contains(id) || self.edits.get(id).is_some_and(|edit| edit.date);
            if dated
                && let Some(date) = durable.and_then(|durable| dates.get(durable))
                && model.date.as_deref().map(whole_seconds) != Some(whole_seconds(date))
            {
                return None;
            }
        }
        let mut durable = BTreeSet::new();
        let new = durable_of(&fresh);
        (ids.durable
            .values()
            .all(|id| durable.insert(id) || !new.contains(id))
            && new.is_disjoint(&source_ids.durable.values().cloned().collect()))
        .then_some(())
    }
}

/// The comment parts the main document links, by relationship type, in order.
fn links(parts: &Parts, limits: &ParseLimits) -> Option<Vec<(String, String)>> {
    let mut budget = ParseBudget::new(limits);
    let main = office_document_path(parts, &mut budget).ok()?;
    let rels = rels_path(&main);
    let Some(xml) = find(parts, &rels) else {
        return Some(Vec::new());
    };
    let mut links = Vec::new();
    for relationship in parse_relationships(xml, &rels, &mut budget).ok()?.values() {
        let kind = relationship_kind(relationship);
        if WRITTEN_PARTS.iter().any(|(written, _)| *written == kind) {
            match resolve_relationship_target(&main, relationship).ok()? {
                RelationshipTarget::Internal(target) => links.push((kind.to_owned(), target)),
                RelationshipTarget::External(_) => return None,
            }
        }
    }
    links.sort();
    Some(links)
}

/// A comment part as its root's children, with their source text and everything around them, a
/// self-closing root read as an empty one.
struct Part<'a> {
    shell: String,
    children: Vec<(XmlElement, &'a str)>,
}

impl<'a> Part<'a> {
    /// `Some(None)` when `parts` has no such part and `None` when it does not read.
    fn find(parts: &'a Parts, path: &str, limits: &ParseLimits) -> Option<Option<Self>> {
        let Some(bytes) = find(parts, path) else {
            return Some(None);
        };
        let xml = std::str::from_utf8(bytes).ok()?;
        let document = parse_xml(bytes, path, &mut ParseBudget::new(limits)).ok()?;
        let spans = child_spans(xml)?;
        let elements: Vec<XmlElement> = document.root()?.child_elements().cloned().collect();
        if elements.len() != spans.len() {
            return None;
        }
        let mut shell = String::new();
        let mut at = 0;
        for span in &spans {
            shell.push_str(&xml[at..span.start]);
            at = span.end;
        }
        match tags(xml)?.first() {
            Some(root) if root.empty => {
                shell.push_str(&xml[at..root.range.end - 2]);
                shell.push_str(&format!("></{}>", root.name));
                shell.push_str(&xml[root.range.end..]);
            }
            _ => shell.push_str(&xml[at..]),
        }
        let children = elements
            .into_iter()
            .zip(spans.into_iter().map(|span| &xml[span]))
            .collect();
        Some(Some(Self { shell, children }))
    }

    /// The `value` attribute of each child holding both it and `key`, by `key` in upper case.
    fn keyed(&self, value: &str, key: &str) -> BTreeMap<String, String> {
        self.children
            .iter()
            .filter_map(|(child, _)| {
                Some((
                    local_attribute(child, key)?.to_ascii_uppercase(),
                    local_attribute(child, value)?.to_owned(),
                ))
            })
            .collect()
    }
}

/// Refuses companion rows, keyed by the attribute `key`, that are not the source's without the
/// `gone` ones, then ones for `fresh`. Those in `edited` may differ in the attributes `editable`.
fn check_rows(
    (before, after): (Option<&Part<'_>>, Option<&Part<'_>>),
    key: &str,
    gone: &BTreeSet<String>,
    editable: &[&str],
    edited: &BTreeSet<String>,
    fresh: &BTreeSet<String>,
) -> Option<()> {
    let Some(after) = after else {
        return before.is_none().then_some(());
    };
    let row_key = |row: &XmlElement| local_attribute(row, key).map(str::to_ascii_uppercase);
    let mut held = BTreeSet::new();
    let mut rows = after.children.iter();
    if let Some(before) = before {
        if before.shell != after.shell {
            return None;
        }
        for (row, xml) in &before.children {
            let key = row_key(row);
            if key.as_ref().is_some_and(|key| gone.contains(key)) {
                continue;
            }
            let (saved, saved_xml) = rows.next()?;
            let same = xml == saved_xml
                || (key.as_ref().is_some_and(|key| edited.contains(key))
                    && row.name == saved.name
                    && row.children == saved.children
                    && same_attributes(row, saved, editable));
            if !same {
                return None;
            }
            held.extend(key);
        }
    }
    for (row, _) in rows {
        let key = row_key(row)?;
        if !fresh.contains(&key) || !held.insert(key) {
            return None;
        }
    }
    let parents = after
        .children
        .iter()
        .filter_map(|(row, _)| local_attribute(row, "paraIdParent"));
    let orphaned = parents
        .map(str::to_ascii_uppercase)
        .any(|parent| gone.contains(&parent));
    (!orphaned && held.is_disjoint(gone)).then_some(())
}

/// Refuses a source comment that differs from its source by more than `edit`, or whose edited
/// values are not `model`'s.
fn check_kept(
    edit: Edit,
    model: &Comment,
    (source, source_xml): (&XmlElement, &str),
    (saved, saved_xml): (&XmlElement, &str),
) -> Option<()> {
    let split = |xml: &str| Some(tags(xml)?.first()?.range.end);
    let (source_tag, source_body) = source_xml.split_at(split(source_xml)?);
    let (saved_tag, saved_body) = saved_xml.split_at(split(saved_xml)?);
    if edit.author || edit.date {
        let edited: Vec<&str> = [(edit.author, "author"), (edit.date, "date")]
            .into_iter()
            .filter_map(|(edited, name)| edited.then_some(name))
            .collect();
        let author = saved.attribute(Some("w"), "author");
        let date = saved.attribute(Some("w"), "date").map(whole_seconds);
        if !same_attributes(source, saved, &edited)
            || (edit.author && author != Some(model.author.as_str()))
            || (edit.date && date != model.date.as_deref().map(whole_seconds))
        {
            return None;
        }
    } else if source_tag != saved_tag {
        return None;
    }
    let held = match edit.body {
        None => source_body == saved_body,
        Some(BodyEdit::Text) => {
            let expected: Vec<&str> = model
                .content
                .iter()
                .flat_map(run_contents)
                .filter_map(|content| match content {
                    RunContent::Text { text, .. } => Some(text.as_str()),
                    _ => None,
                })
                .collect();
            without_text(source_body)? == without_text(saved_body)? && texts(saved) == expected
        }
        Some(BodyEdit::Replaced) => {
            lines(saved) == model_lines(model) && rich_elements(source) == rich_elements(saved)
        }
    };
    held.then_some(())
}

/// Refuses a new comment written with other values than `model`'s.
fn check_added(model: &Comment, saved: &XmlElement) -> Option<()> {
    let date = saved.attribute(Some("w"), "date").map(whole_seconds);
    (saved.attribute(Some("w"), "author") == Some(model.author.as_str())
        && date == model.date.as_deref().map(whole_seconds)
        && lines(saved) == model_lines(model)
        && rich_elements(saved).is_empty())
    .then_some(())
}

fn comment_id(element: &XmlElement) -> Option<u32> {
    (element.local_name() == "comment")
        .then(|| element.attribute(Some("w"), "id")?.parse().ok())
        .flatten()
}

/// The paragraph ID the companion parts name a comment by, as the parser reads it.
fn last_paragraph_id(comment: &XmlElement) -> Option<String> {
    comment
        .child_elements()
        .filter(|child| child.local_name() == "p")
        .filter_map(|paragraph| paragraph.attribute(Some("w14"), "paraId"))
        .last()
        .map(str::to_ascii_uppercase)
}

/// `saved` without the paragraph ID it gained over `source`, and the namespace that came with it.
fn without_paragraph_id(saved: &str, source: &str, para_id: &str) -> String {
    let attribute = format!(" w14:paraId=\"{para_id}\"");
    let saved = saved.replacen(&attribute, "", 1);
    let namespace = " xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";
    if saved.matches(namespace).count() > source.matches(namespace).count() {
        saved.replacen(namespace, "", 1)
    } else {
        saved
    }
}

fn local_attribute<'a>(element: &'a XmlElement, name: &str) -> Option<&'a str> {
    element
        .attributes
        .iter()
        .find(|(key, _)| key.rsplit(':').next() == Some(name))
        .map(|(_, value)| value.as_str())
}

/// Whether two elements have the same attributes but for those with a local name in `editable`.
fn same_attributes(left: &XmlElement, right: &XmlElement, editable: &[&str]) -> bool {
    let fixed = |element: &XmlElement| -> BTreeMap<String, String> {
        element
            .attributes
            .iter()
            .filter(|(key, _)| {
                !key.rsplit(':')
                    .next()
                    .is_some_and(|name| editable.contains(&name))
            })
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect()
    };
    fixed(left) == fixed(right)
}

/// A paragraph's text by formatting: whether bold, whether italic, and the text with `\u{b}` for
/// a line break.
type Line = Vec<(bool, bool, String)>;

fn push_text(line: &mut Line, bold: bool, italic: bool, text: &str) {
    match line.last_mut() {
        _ if text.is_empty() => {}
        Some((last_bold, last_italic, last)) if (*last_bold, *last_italic) == (bold, italic) => {
            last.push_str(text);
        }
        _ => line.push((bold, italic, text.to_owned())),
    }
}

fn model_lines(comment: &Comment) -> Vec<Line> {
    let mut lines: Vec<Line> = Vec::new();
    for paragraph in &comment.content {
        let mut line = Line::new();
        for item in &paragraph.content {
            let ParagraphContent::Inline(InlineNode::Run(run)) = item else {
                continue;
            };
            let formatting = run.formatting.as_ref();
            let bold = formatting.is_some_and(|formatting| formatting.bold == Some(true));
            let italic = formatting.is_some_and(|formatting| formatting.italic == Some(true));
            for content in &run.content {
                match content {
                    RunContent::Text { text, .. } => push_text(&mut line, bold, italic, text),
                    RunContent::Break { .. } => push_text(&mut line, bold, italic, "\u{b}"),
                    _ => {}
                }
            }
        }
        lines.push(line);
    }
    lines
}

fn lines(comment: &XmlElement) -> Vec<Line> {
    let on = |run: &XmlElement, property: &str| {
        run.child_by_local_name("rPr")
            .and_then(|properties| properties.child_by_local_name(property))
            .is_some_and(|property| {
                property.parse_boolean_attribute(Some("w"), "val") != Some(false)
            })
    };
    comment
        .child_elements()
        .filter(|child| child.local_name() == "p")
        .map(|paragraph| {
            let mut line = Line::new();
            for run in paragraph
                .child_elements()
                .filter(|child| child.local_name() == "r")
            {
                let (bold, italic) = (on(run, "b"), on(run, "i"));
                for content in run.child_elements() {
                    match content.local_name() {
                        "t" => push_text(&mut line, bold, italic, &content.text_content()),
                        "br" => push_text(&mut line, bold, italic, "\u{b}"),
                        _ => {}
                    }
                }
            }
            line
        })
        .collect()
}

/// The names of the elements in a comment, but for those of a plain body, in document order.
fn rich_elements(comment: &XmlElement) -> Vec<&str> {
    let mut names = Vec::new();
    let mut pending: Vec<&XmlElement> = comment.child_elements().collect();
    pending.reverse();
    while let Some(element) = pending.pop() {
        let name = element.local_name();
        if !PLAIN_BODY.contains(&name) {
            names.push(name);
        }
        if !matches!(name, "pPr" | "rPr") {
            let children: Vec<&XmlElement> = element.child_elements().collect();
            pending.extend(children.into_iter().rev());
        }
    }
    names
}

/// The content of every text element of a comment, in document order.
fn texts(comment: &XmlElement) -> Vec<String> {
    let mut texts = Vec::new();
    let mut pending = vec![comment];
    while let Some(element) = pending.pop() {
        if element.local_name() == "t" {
            texts.push(element.text_content());
            continue;
        }
        let children: Vec<&XmlElement> = element.child_elements().collect();
        pending.extend(children.into_iter().rev());
    }
    texts
}

/// Each comment's resolution and parent, as the parser joins them.
struct Threads {
    inline: BTreeMap<u32, (Option<String>, bool, Option<u32>)>,
    by_paragraph: BTreeMap<String, u32>,
    /// Each extended row's parent paragraph and resolution, by its own paragraph.
    rows: BTreeMap<String, (Option<String>, bool)>,
}

impl Threads {
    fn of(comments: &Part<'_>, extended: Option<&Part<'_>>) -> Option<Self> {
        let mut inline = BTreeMap::new();
        let mut by_paragraph = BTreeMap::new();
        for (comment, _) in &comments.children {
            let Some(id) = comment_id(comment) else {
                continue;
            };
            let para = last_paragraph_id(comment);
            by_paragraph.extend(para.clone().map(|para| (para, id)));
            let done = comment.parse_boolean_attribute(Some("w"), "done") == Some(true);
            let parent = local_attribute(comment, "parentId").and_then(|id| id.parse().ok());
            if inline.insert(id, (para, done, parent)).is_some() {
                return None;
            }
        }
        let mut rows = BTreeMap::new();
        for (row, _) in extended.iter().flat_map(|part| &part.children) {
            if let Some(para) = local_attribute(row, "paraId") {
                let parent = local_attribute(row, "paraIdParent").map(str::to_ascii_uppercase);
                let done = row.parse_boolean_attribute(Some("w15"), "done") == Some(true);
                rows.insert(para.to_ascii_uppercase(), (parent, done));
            }
        }
        Some(Self {
            inline,
            by_paragraph,
            rows,
        })
    }

    fn get(&self, id: u32) -> Option<(bool, Option<u32>)> {
        let (para, done, parent) = self.inline.get(&id)?;
        let row = para.as_ref().and_then(|para| self.rows.get(para));
        let above = row
            .and_then(|(parent, _)| parent.as_ref())
            .and_then(|parent| self.by_paragraph.get(parent).copied());
        Some((
            *done || row.is_some_and(|(_, done)| *done),
            parent.or(above),
        ))
    }
}

/// The paragraph ID of each comment in a package and the durable id of each of those.
struct Identities {
    paragraphs: BTreeMap<u32, String>,
    durable: BTreeMap<String, String>,
}

impl Identities {
    /// Those of the package `docx`, of which only the parts that hold them are inflated.
    fn read(docx: &[u8]) -> Result<Self, String> {
        let parts = ooxml_opc::unzip_parts_where(docx, u64::MAX, |path| {
            [COMMENTS_PART, IDS_PART]
                .iter()
                .any(|part| path.eq_ignore_ascii_case(part))
        })?;
        let limits = ParseLimits::default();
        let part =
            |path| Part::find(&parts, path, &limits).ok_or("the comment parts do not read back");
        Ok(Self::of(
            part(COMMENTS_PART)?.as_ref(),
            part(IDS_PART)?.as_ref(),
        ))
    }

    /// The paragraph and durable ids of comment `id`.
    fn of_comment(&self, id: u32) -> (Option<&String>, Option<&String>) {
        let para = self.paragraphs.get(&id);
        (para, para.and_then(|para| self.durable.get(para)))
    }

    fn of(comments: Option<&Part<'_>>, ids: Option<&Part<'_>>) -> Self {
        Self {
            paragraphs: comments
                .iter()
                .flat_map(|part| &part.children)
                .filter_map(|(comment, _)| {
                    Some((comment_id(comment)?, last_paragraph_id(comment)?))
                })
                .collect(),
            durable: ids
                .map(|ids| ids.keyed("durableId", "paraId"))
                .unwrap_or_default()
                .into_iter()
                .map(|(para, durable)| (para, durable.to_ascii_uppercase()))
                .collect(),
        }
    }
}

struct Tag<'a> {
    range: Range<usize>,
    name: &'a str,
    close: bool,
    empty: bool,
}

/// The tags of `xml`; `None` when it holds a comment, CDATA or a DTD, which no splice keeps.
fn tags(xml: &str) -> Option<Vec<Tag<'_>>> {
    let bytes = xml.as_bytes();
    let mut tags = Vec::new();
    let mut at = 0;
    while let Some(offset) = memchr::memchr(b'<', &bytes[at..]) {
        let start = at + offset;
        let rest = &xml[start..];
        if rest.starts_with("<?") {
            at = start + rest.find("?>")? + 2;
            continue;
        }
        if rest.starts_with("<!") {
            return None;
        }
        let mut quote = None;
        let length = rest.bytes().position(|byte| match quote {
            Some(open) => {
                if byte == open {
                    quote = None;
                }
                false
            }
            None => {
                if matches!(byte, b'"' | b'\'') {
                    quote = Some(byte);
                }
                byte == b'>'
            }
        })?;
        at = start + length + 1;
        let inner = &rest[1..length];
        let close = inner.starts_with('/');
        let name = inner.trim_start_matches('/');
        let end = name
            .find(|character: char| character.is_ascii_whitespace() || character == '/')
            .unwrap_or(name.len());
        tags.push(Tag {
            range: start..at,
            name: &name[..end],
            close,
            empty: !close && inner.ends_with('/'),
        });
    }
    Some(tags)
}

/// Where each child element of the root of `xml` is.
fn child_spans(xml: &str) -> Option<Vec<Range<usize>>> {
    let mut spans = Vec::new();
    let (mut depth, mut start) = (0usize, 0);
    for tag in tags(xml)? {
        if tag.close {
            depth = depth.checked_sub(1)?;
            if depth == 1 {
                spans.push(start..tag.range.end);
            }
            continue;
        }
        if depth == 1 {
            start = tag.range.start;
            if tag.empty {
                spans.push(tag.range);
            }
        }
        depth += usize::from(!tag.empty);
    }
    (depth == 0).then_some(spans)
}

/// `xml` without the content of its text elements or how they keep spaces.
fn without_text(xml: &str) -> Option<String> {
    let mut skeleton = String::new();
    let mut at = 0;
    for tag in tags(xml)?.iter().filter(|tag| tag.name == "w:t") {
        if !tag.close {
            skeleton.push_str(&xml[at..tag.range.start]);
            skeleton.push_str(&xml[tag.range.clone()].replacen(" xml:space=\"preserve\"", "", 1));
            at = tag.range.end;
        } else {
            at = tag.range.start;
        }
    }
    skeleton.push_str(&xml[at..]);
    Some(skeleton)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn ids(source: &[u32], live: &[&str], published: &[(&str, u32)]) -> Vec<u32> {
        ids_beside(source, live, published, &[])
    }

    fn ids_beside(
        source: &[u32],
        live: &[&str],
        published: &[(&str, u32)],
        revisions: &[u32],
    ) -> Vec<u32> {
        let live: BTreeSet<String> = live.iter().map(|key| (*key).to_owned()).collect();
        let published = published
            .iter()
            .map(|&(key, word_id)| {
                let comment = SavedComment {
                    key: key.to_owned(),
                    word_id,
                    para_id: format_paragraph_id(word_id),
                    durable_id: None,
                };
                (key.to_owned(), comment)
            })
            .collect();
        let revisions = revisions
            .iter()
            .map(|id| (*id, format!("7:{id}")))
            .collect();
        let ids = word_ids(source.iter(), live.iter(), &published, &revisions).unwrap();
        ids.into_values().collect()
    }

    #[test]
    fn new_comments_pass_over_published_revision_ids() {
        assert_eq!(ids_beside(&[], &["21:7", "21:9"], &[], &[1, 3]), [2, 4]);
        assert_eq!(ids_beside(&[4], &["4", "5"], &[], &[5]), [4, 6]);
        let last = i32::MAX as u32;
        assert_eq!(ids_beside(&[4], &["21:7"], &[], &[last]), [5]);
        assert_eq!(ids_beside(&[], &["21:7"], &[("21:7", 2)], &[1]), [2]);
    }

    #[test]
    fn word_ids_follow_the_browser_until_published_and_are_never_reused() {
        assert_eq!(ids(&[0, 4], &["0", "21:7", "21:9", "4"], &[]), [0, 5, 6, 4]);
        assert_eq!(ids(&[1], &["1", "3", "21:7"], &[]), [1, 2, 3]);
        let saved = [("21:7", 5), ("21:9", 6)];
        assert_eq!(ids(&[0, 4], &["0", "21:9", "4"], &saved), [0, 6, 4]);
        assert_eq!(ids(&[4], &["21:9", "21:91", "5"], &saved), [6, 7, 8]);
    }

    #[test]
    fn a_published_id_the_source_lacks_is_written_again_or_refused() {
        use crate::seed::fixture;
        let comments = format!(
            r#"<w:comments {}><w:comment w:id="1" w:author="Ann"><w:p>{}</w:p></w:comment></w:comments>"#,
            fixture::namespaces(),
            fixture::run("Remark")
        );
        let source = fixture::Package::new(&fixture::para("60000001", &fixture::run("Alpha")))
            .part("comments.xml", "rIdC", "comments", "comments", &comments)
            .bytes();
        let doc = EditingDoc::new(5);
        crate::seed_from_docx(&doc, &source).unwrap();
        let parsed = docx_parse::parse_docx_s8_projection(&source).unwrap();
        let parsed = parsed.body.comments.unwrap();
        assert!(!doc.saved_threads(&parsed).unwrap().changed);
        assert_eq!(doc.written_comment_ids(&source), Ok(Vec::new()));

        let publish = |para_id: &str, durable_id: Option<&str>| {
            let comment = SavedComment {
                key: "1".to_owned(),
                word_id: 1,
                para_id: para_id.to_owned(),
                durable_id: durable_id.map(str::to_owned),
            };
            doc.set_published_comments([("1".to_owned(), comment)].into());
        };
        publish("0000A001", None);
        let threads = doc.saved_threads(&parsed).unwrap();
        assert!(threads.changed);
        assert_eq!(threads.comments[0].para_id.as_deref(), Some("0000A001"));
        assert!(doc.written_comment_ids(&source).is_err());

        let mut parts = ooxml_opc::unzip_parts(&source).unwrap();
        let (_, xml) = parts
            .iter_mut()
            .find(|(part, _)| part == COMMENTS_PART)
            .unwrap();
        *xml = comments
            .replace("<w:p>", r#"<w:p w14:paraId="0000A001">"#)
            .into_bytes();
        let saved = ooxml_opc::rezip_parts(&parts).unwrap();
        let held = doc.written_comment_ids(&saved).unwrap();
        assert_eq!(held[0].para_id, "0000A001");
        for (para_id, durable_id) in [("0000A002", None), ("0000A001", Some("0000D001"))] {
            publish(para_id, durable_id);
            assert!(doc.written_comment_ids(&saved).is_err());
        }
    }

    #[test]
    fn an_id_word_cannot_hold_is_not_given() {
        let live = ["21:7".to_owned()];
        let source = [i32::MAX as u32];
        assert_eq!(
            word_ids(
                source.iter(),
                live.iter(),
                &PublishedComments::new(),
                &PublishedRevisions::new()
            ),
            None
        );
    }

    #[test]
    fn only_dates_the_writer_can_mark_as_utc_are_saved() {
        for date in [
            "2026-01-05T09:00:00",
            "2026-01-05T09:00:00Z",
            "2026-01-05T09:00:00.123Z",
        ] {
            assert!(is_word_date(date), "{date}");
        }
        for date in [
            "",
            "2026-01-05",
            "2026-01-05T09:00:00+02:00",
            "2026-01-05T09:00:00.Z",
            "när",
        ] {
            assert!(!is_word_date(date), "{date}");
        }
    }

    #[test]
    fn a_self_closing_root_reads_as_an_empty_one() {
        let shell = |xml: &str| {
            let parts = [(IDS_PART.to_owned(), xml.as_bytes().to_vec())];
            let part = Part::find(&parts, IDS_PART, &ParseLimits::default());
            part.unwrap().unwrap().shell
        };
        assert_eq!(shell(r#"<a x="1"/>"#), shell(r#"<a x="1"><b/></a>"#));
        assert_ne!(shell(r#"<a x="1"/>"#), shell(r#"<a x="2"></a>"#));
    }

    #[test]
    fn child_spans_read_quoted_and_empty_tags_and_refuse_comments() {
        let xml = r#"<?xml version="1.0"?><a x=">"> <b y="/>"><c/></b><d/></a>"#;
        let spans = child_spans(xml).unwrap();
        let children: Vec<&str> = spans.into_iter().map(|span| &xml[span]).collect();
        assert_eq!(children, [r#"<b y="/>"><c/></b>"#, "<d/>"]);
        assert_eq!(child_spans("<a><!-- <b/> --></a>"), None);
        assert_eq!(child_spans("<a><b></a>"), None);
    }
}
