//! The headers, footers and notes a save writes: planned from the root stories the session edited,
//! shared by every relationship naming their part, and read back as the saved package holds them.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

use docx_parse::BlockContent;
use docx_parse::header_footer::HeaderFooter;
use docx_parse::notes::Note;
use docx_parse::paragraph_identity::paragraph_occurrences;
use docx_parse::relationships::{RelationshipTarget, resolve_relationship_target};
use docx_parse::s9::S9PackageWire;
use docx_parse::serializer::S13SaveRequest;
use docx_parse::xml::{ParseBudget, ParseLimits};
use serde::Serialize;
use serde::de::DeserializeOwned;
use serde_json::Value;

use super::nested::{NestedEdits, RootStory};
use super::readback::{SavedStories, saved_ordinals, story_blocks};
use super::{
    PartCheck, Parts, SaveCheck, SessionSaveError, Unsupported, WrittenParagraphs,
    check_typed_characters, refuse_deferrals, refuse_spanning_fields, refuse_written_source_fields,
    relationship_owner, settle_paragraphs, synthetic_keys,
};
use crate::EditingDoc;
use crate::identity::{ParagraphIdentities, ParagraphSavePlan, SourceIndex, SplicedPart};
use crate::projection::ProjectionOutput;
use crate::save::parse_source_part;
use crate::structured::source::COMMENTS_PART;

const NOTE_MARKS: [&str; 2] = ["footnoteRef", "endnoteRef"];
/// Elements a story may leave out or the paragraph model may lose without the comparison of
/// segments showing it.
const HIDDEN_ELEMENTS: [&str; 5] = ["AlternateContent", "drawing", "object", "pict", "ptab"];

/// The parts besides the body that `plan` writes edits into.
pub(super) fn edited_parts<'a>(
    plan: &'a ParagraphSavePlan,
    body_part: &str,
) -> Vec<&'a SplicedPart> {
    plan.spliced_parts
        .iter()
        .filter(|part| {
            part.part != body_part
                && !(part.changed.is_empty()
                    && part.inserted.is_empty()
                    && part.removed.is_empty()
                    && part.paragraph_patches.is_empty()
                    && part.legacy_paragraphs.is_empty()
                    && part.table_patches.is_empty())
        })
        .collect()
}

/// Refuses written relationships of a header, footer or note part the session did not edit.
pub(super) fn refuse_unedited_links(
    checks: &[PartCheck],
    written: &Parts,
) -> Result<(), Unsupported> {
    for (part, _) in written {
        let owner = relationship_owner(part);
        if checks
            .iter()
            .any(|check| !check.is_edited() && owner.as_ref() == Some(&check.part))
        {
            return Err(Unsupported::Part { part: part.clone() });
        }
    }
    Ok(())
}

impl SaveCheck {
    /// Whether the save writes the header or footer `relationship_id`, through any relationship.
    pub fn edits_header_footer(&self, relationship_id: &str) -> bool {
        self.edits(|view| view.strip_prefix("hf:") == Some(relationship_id))
    }

    /// Whether the save writes the footnotes part, or else the endnotes part.
    pub fn edits_notes(&self, footnotes: bool) -> bool {
        let prefix = if footnotes { "fn:" } else { "en:" };
        self.edits(|view| view.starts_with(prefix))
    }

    fn edits(&self, matches: impl Fn(&str) -> bool) -> bool {
        self.auxiliary
            .iter()
            .filter(|check| check.is_edited())
            .any(|check| check.views.iter().any(|view| matches(view)))
    }
}

impl EditingDoc {
    /// Settles the `edited` parts in the projected package and returns the check of every
    /// header, footer and note part.
    pub(super) fn prepare_auxiliary(
        &self,
        output: &mut ProjectionOutput,
        source: &SourceIndex,
        edited: &[&SplicedPart],
        identities: &Arc<ParagraphIdentities>,
        body_part: &str,
        original: &S9PackageWire,
    ) -> Result<Vec<PartCheck>, SessionSaveError> {
        let main = source.body_part_path().unwrap_or(body_part);
        let mut pending = edited.to_vec();
        let mut checks = Vec::new();
        for path in source.story_part_paths().filter(|path| {
            *path != main && *path != body_part && !path.eq_ignore_ascii_case(COMMENTS_PART)
        }) {
            let check = match pending.iter().position(|part| part.part == path) {
                Some(at) => {
                    let part = pending.swap_remove(at);
                    self.prepare_part(output, source, part, identities, main, original)
                        .map_err(|error| match error {
                            SessionSaveError::Unsupported(_) => refused(path),
                            error => error,
                        })?
                }
                None => PartCheck {
                    part: path.to_owned(),
                    stories: Vec::new(),
                    views: Vec::new(),
                    written: WrittenParagraphs::default(),
                    identities: Arc::clone(identities),
                    assigned: BTreeMap::new(),
                    places_references: false,
                },
            };
            checks.push(check);
        }
        match pending.first() {
            Some(part) => Err(refused(&part.part)),
            None => Ok(checks),
        }
    }

    fn prepare_part(
        &self,
        output: &mut ProjectionOutput,
        source: &SourceIndex,
        part: &SplicedPart,
        identities: &Arc<ParagraphIdentities>,
        main: &str,
        original: &S9PackageWire,
    ) -> Result<PartCheck, SessionSaveError> {
        let refusal = || refused(&part.part);
        if !part.section_only.is_empty() || !part.table_patches.is_empty() {
            return Err(refusal());
        }
        let mut written = written_paragraphs(part);
        let mut stories = Vec::new();
        let mut top_level = BTreeSet::new();
        let mut removable = BTreeSet::new();
        let mut authored = 0;
        for story in &part.stories {
            let keys = self.story_keys(story)?;
            let synthetic = synthetic_keys(identities, story);
            let seeded = self.seeded_ordinals(story);
            let new = keys
                .iter()
                .filter(|key| !written.seeded.contains_key(*key) && !synthetic.contains(*key))
                .count();
            let nested = match story_content(&mut output.document.package, story) {
                Some(content) => self.prepare_nested(
                    RootStory {
                        story,
                        part: &part.part,
                        content,
                        deferred: &output.deferred,
                        original: story_blocks(original, story).unwrap_or_default(),
                    },
                    source,
                    identities,
                    &mut written,
                )?,
                None => NestedEdits::default(),
            };
            if new == 0
                && nested.written.is_empty()
                && nested.removed.is_empty()
                && seeded.is_disjoint(&written.removed)
                && !keys.iter().any(|key| written.changed.contains(key))
            {
                continue;
            }
            refuse_deferrals(output, story, &keys, &written, false, None)?;
            let content = story_content(&mut output.document.package, story).ok_or_else(refusal)?;
            refuse_spanning_fields(content, &keys, &written)?;
            let (_, inserted) = settle_paragraphs(content, &keys, &synthetic, &written)?;
            if inserted != new {
                return Err(refusal());
            }
            authored += new + nested.inserted;
            removable.extend(seeded);
            removable.extend(nested.removed);
            top_level.extend(keys);
            top_level.extend(nested.written);
            stories.push(story.clone());
        }
        if stories.is_empty()
            || authored != written.inserted.len()
            || !written.changed.is_subset(&top_level)
            || !written.removed.is_subset(&removable)
        {
            return Err(refusal());
        }
        let changed = part.changed.iter().copied();
        refuse_written_source_fields(source, &part.part, &written, &[], changed, true)?;
        check_typed_characters(part)?;
        let views = if stories[0].starts_with("hf:") {
            share_story(&mut output.document.package, main, part).ok_or_else(refusal)?
        } else {
            stories.clone()
        };
        Ok(PartCheck {
            part: part.part.clone(),
            stories,
            views,
            written,
            identities: Arc::clone(identities),
            assigned: BTreeMap::new(),
            places_references: false,
        })
    }
}

fn refused(part: &str) -> SessionSaveError {
    Unsupported::Part {
        part: part.to_owned(),
    }
    .into()
}

fn written_paragraphs(part: &SplicedPart) -> WrittenParagraphs {
    let changed: BTreeSet<u32> = part.changed.iter().copied().collect();
    WrittenParagraphs {
        spliced: true,
        seeded: part
            .paragraphs
            .iter()
            .map(|(ordinal, key)| (key.clone(), *ordinal))
            .collect(),
        changed: part
            .paragraphs
            .iter()
            .filter(|(ordinal, _)| changed.contains(ordinal))
            .map(|(_, key)| key.clone())
            .collect(),
        inserted: part.inserted.clone(),
        removed: part.removed.iter().copied().collect(),
        ..WrittenParagraphs::default()
    }
}

fn story_content<'a>(
    package: &'a mut S9PackageWire,
    story: &str,
) -> Option<&'a mut Vec<BlockContent>> {
    let (prefix, id) = story.split_once(':')?;
    let notes = match prefix {
        "hf" => {
            return package
                .header_entries
                .iter_mut()
                .chain(&mut package.footer_entries)
                .flatten()
                .find(|(entry, _)| entry == id)
                .map(|(_, story)| &mut story.content);
        }
        "fn" => &mut package.footnotes,
        "en" => &mut package.endnotes,
        _ => return None,
    };
    notes
        .iter_mut()
        .flatten()
        .find(|note| note.id.to_string() == id)
        .map(|note| &mut note.content)
}

/// Gives every header and footer read from `part` the content of the one story it is written
/// from, and returns their stories.
fn share_story(package: &mut S9PackageWire, main: &str, part: &SplicedPart) -> Option<Vec<String>> {
    let [story] = part.stories.as_slice() else {
        return None;
    };
    let names_part = |id: &str| {
        package
            .relationship_entries
            .iter()
            .find(|(entry, _)| entry == id)
            .is_some_and(|(_, relationship)| {
                matches!(
                    resolve_relationship_target(main, relationship),
                    Ok(RelationshipTarget::Internal(target))
                        if target.eq_ignore_ascii_case(&part.part)
                )
            })
    };
    let views: Vec<String> = package
        .header_entries
        .iter()
        .chain(&package.footer_entries)
        .flatten()
        .filter(|(id, _)| names_part(id))
        .map(|(id, _)| format!("hf:{id}"))
        .collect();
    if !views.contains(story) {
        return None;
    }
    let content = story_content(package, story)?.clone();
    for view in views.iter().filter(|view| *view != story) {
        story_content(package, view)?.clone_from(&content);
    }
    Some(views)
}

/// The edited headers, footers and notes as the saved package holds them, their paragraphs
/// carrying the ordinals of the source they were written over.
#[derive(Default)]
pub(super) struct WrittenStories {
    headers_footers: BTreeMap<String, HeaderFooter>,
    footnotes: Option<WrittenNotes>,
    endnotes: Option<WrittenNotes>,
}

struct WrittenNotes {
    content: Vec<Note>,
    separators: Vec<Note>,
}

impl WrittenStories {
    /// Reads the stories `check` wrote; `None` when they are missing or lost an element.
    pub(super) fn read(
        &mut self,
        check: &PartCheck,
        before: &[u8],
        after: &[u8],
        saved: &SavedStories<'_>,
    ) -> Option<()> {
        if check.is_body() || !check.is_edited() {
            return Some(());
        }
        let written = &check.written;
        let hidden = |xml: &[u8], removed: &BTreeSet<u32>| {
            hidden_elements(&check.part, xml, removed, saved.limits)
        };
        if hidden(before, &written.removed)? != hidden(after, &BTreeSet::new())? {
            return None;
        }
        let source = paragraph_occurrences(std::str::from_utf8(before).ok()?)?;
        let moved = !written.inserted.is_empty() || !written.removed.is_empty();
        let ordinals: Option<BTreeMap<u32, u32>> = moved.then(|| {
            let (kept, _) = saved_ordinals(written, source.len() as u32);
            kept.into_iter()
                .map(|(ordinal, at)| (at, ordinal))
                .collect()
        });
        let ordinals = ordinals.as_ref();
        let package = saved.package()?;
        for id in check
            .views
            .iter()
            .filter_map(|view| view.strip_prefix("hf:"))
        {
            let (_, story) = package
                .header_entries
                .iter()
                .chain(&package.footer_entries)
                .flatten()
                .find(|(entry, _)| entry == id)?;
            self.headers_footers
                .insert(id.to_owned(), with_source_ordinals(story, ordinals)?);
        }
        for (prefix, notes, separators, slot) in [
            (
                "fn:",
                &package.footnotes,
                &package.footnote_separators,
                &mut self.footnotes,
            ),
            (
                "en:",
                &package.endnotes,
                &package.endnote_separators,
                &mut self.endnotes,
            ),
        ] {
            if check.views.iter().any(|view| view.starts_with(prefix)) {
                let read = |notes: &Option<Vec<Note>>| match notes {
                    Some(notes) => with_source_ordinals(notes, ordinals),
                    None => Some(Vec::new()),
                };
                *slot = Some(WrittenNotes {
                    content: read(notes)?,
                    separators: read(separators)?,
                });
            }
        }
        Some(())
    }

    pub(super) fn adopt(&self, request: &mut S13SaveRequest) {
        for (id, story) in request
            .header_entries
            .iter_mut()
            .chain(&mut request.footer_entries)
        {
            if let Some(written) = self.headers_footers.get(id) {
                story.clone_from(written);
            }
        }
        if let Some(written) = &self.footnotes {
            request.footnotes.clone_from(&written.content);
            request.footnote_separators.clone_from(&written.separators);
        }
        if let Some(written) = &self.endnotes {
            request.endnotes.clone_from(&written.content);
            request.endnote_separators.clone_from(&written.separators);
        }
    }
}

/// `value` with each saved paragraph ordinal replaced by its source one, or by none for a
/// paragraph the source lacks.
fn with_source_ordinals<T: Clone + Serialize + DeserializeOwned>(
    value: &T,
    ordinals: Option<&BTreeMap<u32, u32>>,
) -> Option<T> {
    let Some(ordinals) = ordinals else {
        return Some(value.clone());
    };
    let mut wire = serde_json::to_value(value).ok()?;
    let mut pending = vec![&mut wire];
    while let Some(value) = pending.pop() {
        match value {
            Value::Array(values) => pending.extend(values),
            Value::Object(fields) => {
                if let Some(saved) = fields.get("sourceOrdinal").and_then(Value::as_u64) {
                    match ordinals.get(&u32::try_from(saved).ok()?) {
                        Some(&source) => fields.insert("sourceOrdinal".to_owned(), source.into()),
                        None => fields.remove("sourceOrdinal"),
                    };
                }
                pending.extend(fields.iter_mut().map(|(_, value)| value));
            }
            _ => {}
        }
    }
    serde_json::from_value(wire).ok()
}

/// How many of each element the comparison of segments cannot see `xml` holds, outside the
/// paragraphs `removed`. The number marks of notes count wherever they are.
fn hidden_elements(
    part: &str,
    xml: &[u8],
    removed: &BTreeSet<u32>,
    limits: &ParseLimits,
) -> Option<BTreeMap<String, usize>> {
    let mut budget = ParseBudget::new(limits);
    budget.record_source_ordinals();
    let root = parse_source_part(xml, part, &mut budget).ok()??;
    let mut counts = BTreeMap::new();
    let mut pending = vec![(&root, false)];
    while let Some((element, gone)) = pending.pop() {
        let gone = gone
            || element
                .paragraph_ordinal
                .is_some_and(|ordinal| removed.contains(&ordinal));
        let name = element.local_name();
        if NOTE_MARKS.contains(&name) || (!gone && HIDDEN_ELEMENTS.contains(&name)) {
            *counts.entry(name.to_owned()).or_default() += 1;
        }
        pending.extend(element.child_elements().map(|child| (child, gone)));
    }
    Some(counts)
}
