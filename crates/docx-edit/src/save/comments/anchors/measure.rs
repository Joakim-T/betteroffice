//! Where markers sit in a paragraph, in the units the session counts. A model paragraph is
//! measured by seeding it, so both sides always count alike.

use std::sync::Arc;

use docx_parse::BlockContent;
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use serde_json::Value;
use yrs::Any;

use super::{Kind, word_id};
use crate::ops::utf16_len;
use crate::seed::SourceMetadata;
use crate::{EditingDoc, SegmentContent, StorySegment};

/// A UTF-16 offset in a paragraph, inline embeds counting one. Both leave out page and column
/// breaks, which seeding moves to other paragraphs.
#[derive(Clone, Copy, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub(super) struct Place {
    pub(super) at: u32,
    /// `at` without the comment references before it, which a save adds and drops.
    pub(super) text_at: u32,
}

#[derive(Clone, Copy, Debug)]
pub(super) struct Mark {
    pub(super) kind: Kind,
    pub(super) id: u32,
    pub(super) place: Place,
}

/// `marks` by kind, id and text offset, for comparing two paragraphs' markers.
pub(super) fn sorted(marks: &[Mark]) -> Vec<(Kind, u32, u32)> {
    let mut sorted: Vec<_> = marks
        .iter()
        .map(|mark| (mark.kind, mark.id, mark.place.text_at))
        .collect();
    sorted.sort_unstable();
    sorted
}

/// A paragraph's inline content, without its block embeds.
#[derive(Debug, Default)]
pub(super) struct Flow {
    /// The text with a unit per embed, but none for breaks and comment references.
    pub(super) units: Vec<u16>,
    /// Each comment reference's offset among all units, and its comment.
    pub(super) references: Vec<(u32, String)>,
    /// The offsets of page and column breaks among all units.
    breaks: Vec<u32>,
    width: u32,
}

impl Flow {
    fn push(&mut self, segment: &StorySegment) {
        match &segment.content {
            SegmentContent::Text(text) => {
                self.units.extend(text.encode_utf16());
                self.width += utf16_len(text);
            }
            SegmentContent::OtherEmbed { kind, payload } => {
                if matches!(kind.as_str(), "pageBreak" | "columnBreak") {
                    self.breaks.push(self.width);
                } else if matches!(payload.get("modelKind"), Some(Any::String(kind)) if &**kind == "commentReference")
                {
                    let id = match payload.get("commentId") {
                        Some(Any::Number(id)) => id.to_string(),
                        Some(Any::BigInt(id)) => id.to_string(),
                        Some(Any::String(id)) => id.to_string(),
                        _ => String::new(),
                    };
                    self.references.push((self.width, id));
                } else {
                    self.units.push(if kind == "tab" {
                        u16::from(b'\t')
                    } else {
                        0xfffc
                    });
                }
                self.width += 1;
            }
            SegmentContent::Pilcrow(_) => {}
        }
    }

    /// Adds `next`, the content after this.
    fn append(&mut self, next: Self) {
        let start = self.width;
        self.units.extend(next.units);
        let references = next.references.into_iter();
        self.references
            .extend(references.map(|(at, id)| (start + at, id)));
        self.breaks
            .extend(next.breaks.into_iter().map(|at| start + at));
        self.width += next.width;
    }

    /// The place at `raw`, an offset among all units.
    pub(super) fn place(&self, raw: u32) -> Place {
        let breaks = self.breaks.partition_point(|at| *at < raw) as u32;
        let references = self.references.partition_point(|(at, _)| *at < raw) as u32;
        Place {
            at: raw - breaks,
            text_at: raw - breaks - references,
        }
    }
}

/// A live body paragraph.
#[derive(Debug)]
pub(super) struct LiveParagraph {
    /// The story offset its inline content starts at, after any block embeds.
    pub(super) inline: u32,
    /// The story offset of its pilcrow.
    pub(super) end: u32,
    pub(super) flow: Flow,
}

/// The paragraphs of a story; `None` where a block embed follows text in one.
pub(super) fn live_paragraphs(segments: &[StorySegment]) -> Option<Vec<LiveParagraph>> {
    let mut paragraphs = Vec::new();
    let mut flow = Flow::default();
    let mut inline = 0;
    let mut offset = 0;
    for segment in segments {
        match &segment.content {
            SegmentContent::Pilcrow(_) => {
                paragraphs.push(LiveParagraph {
                    inline,
                    end: offset,
                    flow: std::mem::take(&mut flow),
                });
                offset += 1;
                inline = offset;
            }
            SegmentContent::OtherEmbed { kind, .. }
                if matches!(kind.as_str(), "table" | "blockSdt" | "opaque") =>
            {
                if !flow.units.is_empty() || !flow.references.is_empty() {
                    return None;
                }
                flow = Flow::default();
                offset += 1;
                inline = offset;
            }
            _ => {
                flow.push(segment);
                offset = inline + flow.width;
            }
        }
    }
    Some(paragraphs)
}

/// A model paragraph as seeding reads it.
#[derive(Debug)]
pub(super) struct Measured {
    pub(super) flow: Flow,
    /// Its comment markers, in order.
    pub(super) marks: Vec<Mark>,
}

/// Seeds `paragraphs` into a scratch session to learn their text and where their markers are.
/// Seeding keeps no lone range marker, so the content between two is seeded on its own.
pub(super) fn measure(
    paragraphs: &[&Paragraph],
    styles: Option<&SourceMetadata>,
    package_depth: usize,
) -> Option<Vec<Measured>> {
    if paragraphs.is_empty() {
        return Some(Vec::new());
    }
    let mut stories: Vec<(String, [Value; 1])> = Vec::new();
    // Each paragraph's stories, with the range markers after each.
    let mut layouts: Vec<Vec<(usize, Vec<(Kind, u32)>)>> = Vec::with_capacity(paragraphs.len());
    for paragraph in paragraphs {
        let mut bare = Paragraph::clone(paragraph);
        let content = std::mem::take(&mut bare.content);
        bare.para_id = None;
        bare.repeated_para_id = None;
        bare.para_id_attribute = None;
        bare.source_ordinal = None;
        bare.section_properties = None;
        let mut pieces: Vec<(Vec<ParagraphContent>, Vec<(Kind, u32)>)> = vec![Default::default()];
        for item in content {
            let (piece, markers) = pieces.last_mut()?;
            match item {
                ParagraphContent::CommentRange(marker) => {
                    let kind = if marker.node_type == "commentRangeStart" {
                        Kind::Start
                    } else {
                        Kind::End
                    };
                    markers.push((kind, word_id(marker.id)?));
                }
                item if markers.is_empty() => piece.push(item),
                item => pieces.push((vec![item], Vec::new())),
            }
        }
        let mut layout = Vec::with_capacity(pieces.len());
        for (content, markers) in pieces {
            let block = BlockContent::Paragraph(Arc::new(Paragraph {
                content,
                ..bare.clone()
            }));
            layout.push((stories.len(), markers));
            stories.push((
                format!("piece{}", stories.len()),
                [serde_json::to_value(block).ok()?],
            ));
        }
        layouts.push(layout);
    }
    let doc = EditingDoc::new(1);
    doc.package_depth.set(package_depth);
    let blocks: Vec<(String, &[Value])> = stories
        .iter()
        .map(|(story, blocks)| (story.clone(), blocks.as_slice()))
        .collect();
    crate::seed::seed_blocks(&doc, styles, &blocks).ok()?;
    layouts
        .into_iter()
        .map(|layout| {
            let mut flow = Flow::default();
            let mut marks = Vec::new();
            for (story, markers) in layout {
                let mut piece = Flow::default();
                for segment in doc.story_segments(&stories[story].0).ok()? {
                    piece.push(&segment);
                }
                let known = flow.references.len();
                flow.append(piece);
                for (raw, id) in &flow.references[known..] {
                    marks.push(Mark {
                        kind: Kind::Reference,
                        id: id.parse().ok()?,
                        place: flow.place(*raw),
                    });
                }
                let place = flow.place(flow.width);
                marks.extend(
                    markers
                        .into_iter()
                        .map(|(kind, id)| Mark { kind, id, place }),
                );
            }
            Some(Measured { flow, marks })
        })
        .collect()
}
