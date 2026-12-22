use docx_parse::inline::{InlineNode, Run, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use yrs::Any;

use super::{
    Attrs, Lowered, ProjectionContext, ProjectionError, ProjectionFamily, ProjectionHooks,
    StoryPosition, runs::AuthoredRuns,
};
use crate::{ParagraphProperties, SegmentContent, StorySegment};

pub(super) struct Hooks;
pub(super) type StoryData = ();

pub(super) const MARKS: &[&str] = &["fieldResult", "hyperlink"];

pub(super) fn defer_boundary_content(
    context: &ProjectionContext<'_, '_>,
    story: &mut StoryPosition<'_>,
    attrs: &Attrs,
    authored: &AuthoredRuns<'_>,
    source: Option<&Paragraph>,
) {
    let auxiliary = context.saves_auxiliary_root(story.id);
    let paragraph = Some(story.state.paragraph_index);
    if matches!(attrs.get("pageBreakBeforeRun"), Some(Any::Bool(true))) {
        story
            .result
            .defer(ProjectionFamily::Fields, "pageBreak", story.id, paragraph);
    }
    // Seeding gives these breaks a story unit in the body only.
    if auxiliary {
        for (kind, break_type) in [("pageBreak", "page"), ("columnBreak", "column")] {
            if source.map_or_else(
                || authored.has_flow_breaks(),
                |source| holds_flow_break(source, break_type),
            ) {
                story
                    .result
                    .defer(ProjectionFamily::Fields, kind, story.id, paragraph);
            }
        }
    }
    // A split copies the run boundaries to its new half, while the marks stay with the source
    // paragraph, or are placed by `restore_opening_note_marks` once that is gone.
    let unwritten_marks = if auxiliary {
        source.is_some_and(|source| leading_note_marks(source).is_none())
    } else {
        authored.has_note_marks()
    };
    if unwritten_marks {
        story
            .result
            .defer(ProjectionFamily::Fields, "noteMarks", story.id, paragraph);
    }
}

fn holds_flow_break(source: &Paragraph, kind: &str) -> bool {
    source.content.iter().any(|content| {
        matches!(content, ParagraphContent::Inline(InlineNode::Run(run))
            if run.content.iter().any(|item| {
                matches!(item, RunContent::Break { break_type: Some(break_type), .. } if break_type == kind)
            }))
    })
}

fn is_note_mark(item: &RunContent) -> bool {
    matches!(
        item,
        RunContent::FootnoteRefMark | RunContent::EndnoteRefMark
    )
}

pub(super) fn note_marks(paragraph: &Paragraph) -> usize {
    let mut pending = Vec::new();
    for content in &paragraph.content {
        match content {
            ParagraphContent::Inline(node) => pending.push(node),
            ParagraphContent::Tracked(change) => pending.extend(&change.content),
            _ => {}
        }
    }
    let mut count = 0;
    while let Some(node) = pending.pop() {
        match node {
            InlineNode::Run(run) => {
                count += run.content.iter().filter(|item| is_note_mark(item)).count();
            }
            InlineNode::Tracked(change) => pending.extend(&change.content),
            InlineNode::Hyperlink(link) => pending.extend(&link.children),
            InlineNode::InlineSdt(control) => pending.extend(&control.content),
            _ => {}
        }
    }
    count
}

/// The number marks opening `source`, which no story unit carries; `None` when it holds any
/// other one, whose place the session cannot tell.
pub(super) fn leading_note_marks(source: &Paragraph) -> Option<Vec<ParagraphContent>> {
    let mut marks = Vec::new();
    let mut found = 0;
    for content in &source.content {
        let ParagraphContent::Inline(InlineNode::Run(run)) = content else {
            break;
        };
        let leading = run
            .content
            .iter()
            .take_while(|item| is_note_mark(item))
            .count();
        if leading == 0 {
            break;
        }
        found += leading;
        if leading == run.content.len() {
            marks.push(content.clone());
            continue;
        }
        if run.property_changes.is_some() {
            return None;
        }
        marks.push(super::runs::inline(Run {
            content: run.content[..leading].to_vec(),
            ..run.clone()
        }));
        break;
    }
    (found == note_marks(source)).then_some(marks)
}

impl ProjectionHooks for Hooks {
    fn family(&self) -> ProjectionFamily {
        ProjectionFamily::Fields
    }

    fn wrap(
        &self,
        _context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        segment: &StorySegment,
        _lowered: &mut Lowered,
    ) -> Result<(), ProjectionError> {
        if matches!(segment.content, SegmentContent::Text(_)) {
            return Ok(());
        }
        for mark in MARKS
            .iter()
            .copied()
            .filter(|mark| super::story::has_mark(segment, mark))
        {
            story.defer_here(self.family(), mark);
        }
        Ok(())
    }

    fn finish_paragraph(
        &self,
        _context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        _properties: Option<&ParagraphProperties>,
        source: Option<&Paragraph>,
        paragraph: &mut Paragraph,
    ) -> Result<(), ProjectionError> {
        if let Some(rendered_break) = source.and_then(|source| source.rendered_page_break_before) {
            story.defer_here(self.family(), "pageBreak");
            paragraph.rendered_page_break_before = Some(rendered_break);
        }
        Ok(())
    }
}
