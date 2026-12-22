//! Projects the edited table cells and block content controls of a native save. Their containers
//! keep the source structure; only the content of an edited story, or of one holding it, is live.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

use docx_parse::BlockContent;

use super::{
    ProjectionContext, ProjectionError, ProjectionFamily, ProjectionHooks, StoryPosition,
    StoryState, json_value,
};

pub(super) struct Hooks;

/// See [`crate::EditingDoc::edited_nested_paragraphs`].
type EditedParagraphs = BTreeMap<String, BTreeSet<String>>;

#[derive(Default)]
pub(super) struct StoryData {
    /// Set on nested stories, to those of their root.
    edited: Option<Arc<EditedParagraphs>>,
}

impl ProjectionHooks for Hooks {
    fn family(&self) -> ProjectionFamily {
        ProjectionFamily::Tables
    }

    fn finish_story(
        &self,
        context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
    ) -> Result<(), ProjectionError> {
        if !context.native_save || context.input.root_stories.is_some() {
            return Ok(());
        }
        let edited = match story.state.tables.edited.clone() {
            Some(edited) => {
                keep_unedited(context, story, &edited);
                edited
            }
            None if story
                .result
                .blocks
                .iter()
                .any(|block| address(block).is_some()) =>
            {
                Arc::new(context.doc.edited_nested_paragraphs(context.txn))
            }
            None => return Ok(()),
        };
        if edited.is_empty() {
            return Ok(());
        }
        let source = context.source;
        let ids: HashMap<*const (), &str> = source
            .containers
            .iter()
            .filter_map(|(id, block)| Some((address(block)?, id.as_str())))
            .collect();
        let mut blocks = std::mem::take(&mut story.result.blocks);
        for block in &mut blocks {
            if let Some(id) = address(block).and_then(|at| ids.get(&at)) {
                project_container(context, story, block, id, &edited)?;
            }
        }
        story.result.blocks = blocks;
        Ok(())
    }
}

/// The allocation of a table or content control, which a retained block shares with its source.
fn address(block: &BlockContent) -> Option<*const ()> {
    match block {
        BlockContent::Table(table) => Some(Arc::as_ptr(table).cast()),
        BlockContent::BlockSdt(control) => Some(Arc::as_ptr(control).cast()),
        BlockContent::Paragraph(_) | BlockContent::RawXml(_) => None,
    }
}

/// Puts the source back for each paragraph of a nested story whose content is as seeded.
fn keep_unedited(
    context: &ProjectionContext<'_, '_>,
    story: &mut StoryPosition<'_>,
    edited: &EditedParagraphs,
) {
    let edited = edited.get(story.id);
    let result = &mut story.result;
    let paragraphs = result.blocks.iter_mut().filter_map(|block| match block {
        BlockContent::Paragraph(paragraph) => Some(paragraph),
        _ => None,
    });
    for (paragraph, key) in paragraphs.zip(&result.paragraph_session_keys) {
        if edited.is_none_or(|edited| !edited.contains(key))
            && let Some(source) = context.source.paragraphs.get(key)
        {
            *paragraph = Arc::clone(source);
        }
    }
}

/// Whether `edited` names `story` or one nested in it.
fn holds_edit(edited: &EditedParagraphs, story: &str) -> bool {
    let nested = format!("{story}:");
    edited.contains_key(story)
        || edited
            .range(nested.clone()..)
            .next()
            .is_some_and(|(id, _)| id.starts_with(&nested))
}

fn project_container(
    context: &mut ProjectionContext<'_, '_>,
    story: &mut StoryPosition<'_>,
    block: &mut BlockContent,
    id: &str,
    edited: &Arc<EditedParagraphs>,
) -> Result<(), ProjectionError> {
    if !holds_edit(edited, id) {
        return Ok(());
    }
    match block {
        BlockContent::Table(table) => {
            let cells = crate::seed::source_cells(&json_value(&**table)?);
            for (row, kept) in cells.iter().enumerate() {
                for (cell, &at) in kept.iter().enumerate() {
                    let child = format!("{id}:r{row}c{cell}");
                    if holds_edit(edited, &child) {
                        let content = project_child(context, story, &child, edited)?;
                        Arc::make_mut(table).rows[row].cells[at].content = content;
                    }
                }
            }
        }
        BlockContent::BlockSdt(control) => {
            let content = project_child(context, story, id, edited)?;
            Arc::make_mut(control).content = content;
        }
        BlockContent::Paragraph(_) | BlockContent::RawXml(_) => {}
    }
    Ok(())
}

/// The blocks of nested story `id`, resolved against its cell's table style.
fn project_child(
    context: &mut ProjectionContext<'_, '_>,
    story: &mut StoryPosition<'_>,
    id: &str,
    edited: &Arc<EditedParagraphs>,
) -> Result<Vec<BlockContent>, ProjectionError> {
    let (table_paragraph_formatting, table_run_formatting) =
        crate::identity::cell_formatting(context.source_metadata, context.source_index, id);
    let state = StoryState {
        table_paragraph_formatting,
        table_run_formatting,
        tables: StoryData {
            edited: Some(Arc::clone(edited)),
        },
        ..StoryState::default()
    };
    let child = context.project_content_story(id, state)?;
    let result = &mut story.result;
    result
        .session_revision_placeholders
        .extend(&child.session_revision_placeholders);
    result
        .created_list_sites
        .extend_from_slice(&child.created_list_sites);
    result.deferred.extend_from_slice(&child.deferred);
    Ok(child.blocks.clone())
}
