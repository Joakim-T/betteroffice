//! The list definitions and style languages a session save writes beside the stories: planned over
//! the source numbering and styles parts, whose own bytes they keep.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

use docx_parse::BlockContent;
use docx_parse::formatting::RunLanguage;
use docx_parse::numbering::{NumberingDefinitions, parse_numbering};
use docx_parse::paragraph::Paragraph;
use docx_parse::relationships::{Relationship, parse_relationships, relationship_types};
use docx_parse::s9::{S9PackageWire, S9WireEnvelope};
use docx_parse::serializer::{
    CreatedList, DefinitionKind, DefinitionPart, S13SaveRequest, definition_part, free_list_ids,
    numbering_content_type, numbering_with_lists, patch_style_languages,
};
use docx_parse::styles::{StyleDefinitions, direct_style_languages, parse_style_definitions};
use docx_parse::xml::{ParseBudget, ParseLimits};
use serde_json::Value;

use super::session::{SessionSaveError, Unsupported};
use crate::identity::SourceIndex;
use crate::projection::{ProjectionOutput, created_list_placeholder};
use crate::{CreatedListDefinition, EditingDoc, ListKind, SegmentContent, StorySegment};

const CONTENT_TYPES_PART: &str = "[Content_Types].xml";

type Parts = [(String, Vec<u8>)];

/// What a save writes to the numbering and styles parts.
pub(super) struct Definitions {
    source: Arc<S9WireEnvelope>,
    /// The numId of each created list a saved paragraph is on, by its key.
    lists: BTreeMap<String, u32>,
    numbering: Option<(DefinitionPart, Vec<u8>)>,
    /// The relationship a save gave a new numbering part, once [`Self::check_saved`] read it.
    relationship: Option<(String, Relationship)>,
    styles: Option<WrittenStyles>,
}

struct WrittenStyles {
    path: String,
    bytes: Vec<u8>,
    /// Shared, as saves move these checks by value and the definitions are large inline.
    read: Arc<StyleDefinitions>,
}

impl EditingDoc {
    /// Plans the numbering and styles parts and gives the projected paragraphs on created lists
    /// their numIds.
    pub(super) fn plan_definitions(
        &self,
        output: &mut ProjectionOutput,
        package: &Arc<S9WireEnvelope>,
        source: &SourceIndex,
    ) -> Result<Definitions, SessionSaveError> {
        let mut definitions = Definitions::unchanged(Arc::clone(package));
        let languages = self
            .checked_style_languages_json()
            .ok_or(Unsupported::StyleLanguages)?;
        let created = self.created_list_definitions();
        let lists = !created.is_empty() || !output.created_list_sites.is_empty();
        if languages == "{}" && !lists {
            return Ok(definitions);
        }
        let parts = ooxml_opc::unzip_parts_where(
            &source.bytes(),
            ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES,
            |part| {
                let part = part.to_ascii_lowercase();
                part.ends_with(".xml") || part.ends_with(".rels")
            },
        )
        .map_err(SessionSaveError::Write)?;
        let limits = &source.parse_limits;
        if languages != "{}" {
            definitions.styles = definitions
                .plan_styles(&languages, &parts, limits)
                .ok_or(Unsupported::StyleLanguages)?;
        }
        if lists {
            let in_use = self.list_definition_keys_in_use();
            definitions
                .plan_numbering(output, &created, &in_use, &parts, limits)
                .ok_or(Unsupported::CreatedLists)?;
        }
        Ok(definitions)
    }
}

impl Definitions {
    pub(super) fn unchanged(source: Arc<S9WireEnvelope>) -> Self {
        Self {
            source,
            lists: BTreeMap::new(),
            numbering: None,
            relationship: None,
            styles: None,
        }
    }

    pub(super) fn is_changed(&self) -> bool {
        self.numbering.is_some() || self.styles.is_some()
    }

    /// The styles as the saved package holds them.
    pub(super) fn styles(&self) -> Option<Arc<StyleDefinitions>> {
        match &self.styles {
            Some(styles) => Some(Arc::clone(&styles.read)),
            None => self.source.document.package.styles.clone().map(Arc::new),
        }
    }

    /// Gives `request` the relationship the save named a new numbering part by.
    pub(super) fn adopt_relationship(&self, request: &mut S13SaveRequest) {
        request
            .relationship_entries
            .extend(self.relationship.clone());
    }

    /// Gives a paragraph read from the session the list ids this save writes.
    pub(super) fn settle_live(&self, live: &mut [StorySegment]) {
        if self.lists.is_empty() {
            return;
        }
        for segment in live {
            if let SegmentContent::Pilcrow(mark) = &mut segment.content {
                crate::list_definitions::name_saved_list(&mut mark.values, |key| {
                    self.lists.get(key).copied()
                });
            }
        }
    }

    /// The outer `None` refuses a language the source styles cannot take on its own.
    fn plan_styles(
        &self,
        languages: &str,
        parts: &Parts,
        limits: &ParseLimits,
    ) -> Option<Option<WrittenStyles>> {
        let part = definition_part(parts, DefinitionKind::Styles, limits).ok()?;
        let xml = part_text(parts, &part.path)?;
        let written = patch_style_languages(xml, languages).ok()?;
        let mut budget = ParseBudget::new(limits);
        let stated = direct_style_languages(written.as_bytes(), &part.path, &mut budget).ok()?;
        if !states_languages(&stated, languages)? {
            return None;
        }
        if written == xml {
            return Some(None);
        }
        let package = &self.source.document.package;
        let mut budget = ParseBudget::new(limits);
        let read = parse_style_definitions(
            written.as_bytes(),
            Some(&package.theme),
            &part.path,
            &mut budget,
        )
        .ok()?;
        let source = package.styles.as_ref()?;
        if source.doc_defaults.is_some() != read.doc_defaults.is_some()
            || without_languages(source)? != without_languages(&read)?
        {
            return None;
        }
        Some(Some(WrittenStyles {
            path: part.path,
            bytes: written.into_bytes(),
            read: Arc::new(read),
        }))
    }

    /// `None` when a list some paragraph is on cannot be written, or was not projected.
    fn plan_numbering(
        &mut self,
        output: &mut ProjectionOutput,
        created: &[CreatedListDefinition],
        in_use: &BTreeSet<String>,
        parts: &Parts,
        limits: &ParseLimits,
    ) -> Option<()> {
        let written: BTreeSet<&String> = output
            .created_list_sites
            .iter()
            .map(|site| &site.key)
            .collect();
        if !in_use.iter().all(|key| written.contains(key)) {
            return None;
        }
        if written.is_empty() {
            return Some(());
        }
        let package = &mut output.document.package;
        let part = definition_part(parts, DefinitionKind::Numbering, limits).ok()?;
        let (first_num, first_abstract) =
            free_list_ids(parts, &part, named_num_ids(package), limits).ok()?;
        let mut lists = Vec::with_capacity(written.len());
        let mut placeholders = BTreeMap::new();
        for (index, key) in written.into_iter().enumerate() {
            let definition = created.iter().find(|definition| definition.key == *key)?;
            let id = |first: u64| {
                i32::try_from(first.checked_add(index as u64)?)
                    .ok()
                    .map(i32::unsigned_abs)
            };
            let list = CreatedList {
                key: key.clone(),
                bullet: definition.kind == ListKind::Bullet,
                levels: definition
                    .level_formats()
                    .into_iter()
                    .zip(definition.level_texts.iter().cloned())
                    .collect(),
                num_id: id(first_num)?,
                abstract_num_id: id(first_abstract)?,
            };
            let placeholder = created_list_placeholder(key) as i64;
            if placeholders.insert(placeholder, list.num_id).is_some() {
                return None;
            }
            lists.push(list);
        }

        let xml = if part.held {
            Some(part_text(parts, &part.path)?)
        } else {
            None
        };
        let written = numbering_with_lists(xml, &lists).ok()?;
        let mut budget = ParseBudget::new(limits);
        let read = parse_numbering(Some(written.as_bytes()), &part.path, &mut budget)
            .ok()?
            .definitions;
        if !adds_only(&self.source.document.package.numbering, &read, &lists) {
            return None;
        }
        let settled: usize = stories_mut(package)
            .map(|blocks| settle(blocks, &placeholders))
            .sum();
        if settled < output.created_list_sites.len() {
            return None;
        }
        package.numbering = read;
        self.lists = lists
            .into_iter()
            .map(|list| (list.key, list.num_id))
            .collect();
        self.numbering = Some((part, written.into_bytes()));
        Some(())
    }

    /// Adds the styles part to `written`. The package writer writes the numbering part itself,
    /// from the definitions of its request.
    pub(super) fn write_styles(&self, written: &mut Vec<(String, Vec<u8>)>) {
        if let Some(styles) = &self.styles {
            written.push((styles.path.clone(), styles.bytes.clone()));
        }
    }

    /// Whether the saved `parts` hold what was planned, with a new numbering part named and typed;
    /// keeps the relationship naming it.
    pub(super) fn check_saved(
        &mut self,
        parts: &Parts,
        limits: &ParseLimits,
    ) -> Result<(), Unsupported> {
        let holds = |path: &str, bytes: &[u8]| {
            parts
                .iter()
                .any(|(part, saved)| part == path && saved == bytes)
        };
        if let Some(styles) = &self.styles
            && !holds(&styles.path, &styles.bytes)
        {
            return Err(Unsupported::StyleLanguages);
        }
        if let Some((part, bytes)) = &self.numbering {
            let named = definition_part(parts, DefinitionKind::Numbering, limits)
                .is_ok_and(|saved| saved.held && saved.path == part.path);
            let typed = part.held
                || part_text(parts, CONTENT_TYPES_PART)
                    .is_some_and(|types| numbering_content_type(types).is_ok_and(|t| t == types));
            if !named || !typed || !holds(&part.path, bytes) {
                return Err(Unsupported::CreatedLists);
            }
            if !part.related {
                let link = numbering_link(parts, &part.relationships, limits);
                self.relationship = Some(link.ok_or(Unsupported::CreatedLists)?);
            }
        }
        Ok(())
    }
}

/// The relationship by which the relationships part at `path` names a numbering part.
fn numbering_link(
    parts: &Parts,
    path: &str,
    limits: &ParseLimits,
) -> Option<(String, Relationship)> {
    let (path, xml) = parts.iter().find(|(part, _)| part == path)?;
    parse_relationships(xml, path, &mut ParseBudget::new(limits))
        .ok()?
        .into_iter()
        .find(|(_, link)| link.relationship_type == relationship_types::NUMBERING)
}

/// Whether `stated`, the languages each style states itself, holds every slot of `languages` as
/// set or cleared there. A cleared one may still be inherited.
fn states_languages(stated: &BTreeMap<String, RunLanguage>, languages: &str) -> Option<bool> {
    let languages: BTreeMap<String, BTreeMap<String, Option<String>>> =
        serde_json::from_str(languages).ok()?;
    Some(languages.iter().all(|(style, slots)| {
        slots.iter().all(|(slot, language)| {
            stated.get(style).is_some_and(|stated| {
                let stated = match slot.as_str() {
                    "lang" => &stated.latin,
                    "eastAsia" => &stated.east_asia,
                    "bidi" => &stated.bidi,
                    _ => return false,
                };
                stated == language
            })
        })
    }))
}

fn part_text<'a>(parts: &'a Parts, path: &str) -> Option<&'a str> {
    let (_, bytes) = parts.iter().find(|(part, _)| part == path)?;
    std::str::from_utf8(bytes).ok()
}

/// `styles` without the languages it states or the run properties that held nothing else.
fn without_languages(styles: &StyleDefinitions) -> Option<Value> {
    fn strip(value: &mut Value) {
        match value {
            Value::Object(fields) => {
                fields.remove("language");
                fields.values_mut().for_each(strip);
                fields.retain(|_, value| value.as_object().is_none_or(|held| !held.is_empty()));
            }
            Value::Array(values) => values.iter_mut().for_each(strip),
            _ => {}
        }
    }
    let mut value = serde_json::to_value(styles).ok()?;
    strip(&mut value);
    Some(value)
}

/// Whether `saved` holds `source` and, once each, `lists`.
fn adds_only(
    source: &NumberingDefinitions,
    saved: &NumberingDefinitions,
    lists: &[CreatedList],
) -> bool {
    let mut kept = saved.clone();
    let written = lists.iter().all(|list| {
        let (num_id, abstract_num_id) = (f64::from(list.num_id), f64::from(list.abstract_num_id));
        let mut held = false;
        kept.nums.retain(|num| {
            let ours = num.num_id == num_id;
            held |= ours && num.abstract_num_id == abstract_num_id;
            !ours
        });
        let mut defined = false;
        kept.abstract_nums.retain(|definition| {
            let ours = definition.abstract_num_id == abstract_num_id;
            defined |= ours
                && definition
                    .levels
                    .iter()
                    .map(|level| (&level.num_fmt, &level.lvl_text))
                    .eq(list.levels.iter().map(|(format, text)| (format, text)));
            !ours
        });
        held && defined
    });
    written
        && kept == *source
        && saved.nums.len() == kept.nums.len() + lists.len()
        && saved.abstract_nums.len() == kept.abstract_nums.len() + lists.len()
}

fn stories_mut(package: &mut S9PackageWire) -> impl Iterator<Item = &mut Vec<BlockContent>> {
    let S9PackageWire {
        document,
        header_entries,
        footer_entries,
        footnotes,
        endnotes,
        footnote_separators,
        endnote_separators,
        ..
    } = package;
    let headers_footers = header_entries
        .iter_mut()
        .chain(footer_entries)
        .flatten()
        .map(|(_, story)| &mut story.content);
    let notes = [footnotes, endnotes, footnote_separators, endnote_separators]
        .into_iter()
        .flatten()
        .flatten()
        .map(|note| &mut note.content);
    std::iter::once(&mut document.content)
        .chain(headers_footers)
        .chain(notes)
}

/// The numIds the projected paragraphs name, those of created lists aside. Comments need no look:
/// the source's are read from their part, and a new one that names a list is refused.
fn named_num_ids(package: &mut S9PackageWire) -> Vec<u64> {
    let mut ids = Vec::new();
    for blocks in stories_mut(package) {
        ids.extend(
            paragraphs(blocks)
                .filter_map(num_id)
                .filter(|id| *id >= 0.0)
                .map(|id| id.ceil() as u64),
        );
    }
    ids
}

fn num_id(paragraph: &Paragraph) -> Option<f64> {
    paragraph.formatting.as_ref()?.num_pr.as_ref()?.num_id
}

/// Every paragraph of `blocks`, those in tables and content controls included, in no order.
fn paragraphs(blocks: &[BlockContent]) -> impl Iterator<Item = &Paragraph> {
    let mut pending: Vec<&BlockContent> = blocks.iter().collect();
    std::iter::from_fn(move || {
        while let Some(block) = pending.pop() {
            match block {
                BlockContent::Paragraph(paragraph) => return Some(&**paragraph),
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
        None
    })
}

/// Replaces the placeholders in `blocks` with the numIds `ids` has for them and returns how many
/// it did, copying only the blocks that hold one.
fn settle(blocks: &mut [BlockContent], ids: &BTreeMap<i64, u32>) -> usize {
    let saved = |id: f64| ids.get(&(id as i64)).copied();
    let mut settled = 0;
    for block in blocks {
        if !paragraphs(std::slice::from_ref(block))
            .filter_map(num_id)
            .any(|id| saved(id).is_some())
        {
            continue;
        }
        match block {
            BlockContent::Paragraph(paragraph) => {
                if let Some(id) = Arc::make_mut(paragraph)
                    .formatting
                    .as_mut()
                    .and_then(|formatting| formatting.num_pr.as_mut())
                    .and_then(|numbering| numbering.num_id.as_mut())
                    && let Some(num_id) = saved(*id)
                {
                    *id = f64::from(num_id);
                    settled += 1;
                }
            }
            BlockContent::Table(table) => {
                for row in &mut Arc::make_mut(table).rows {
                    for cell in &mut row.cells {
                        settled += settle(&mut cell.content, ids);
                    }
                }
            }
            BlockContent::BlockSdt(control) => {
                settled += settle(&mut Arc::make_mut(control).content, ids);
            }
            BlockContent::RawXml(_) => {}
        }
    }
    settled
}
