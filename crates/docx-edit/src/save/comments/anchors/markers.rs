//! Edits comment markers in the content of a model paragraph.

use std::collections::{BTreeMap, BTreeSet};

use docx_parse::formatting::TextFormatting;
use docx_parse::inline::{InlineNode, Run, RunContent, RunPropertyChange};
use docx_parse::paragraph::{CommentRange, Paragraph, ParagraphContent, TrackedInline};

use super::{Kind, Mark, word_id};
use crate::ops::utf16_len;

/// What a comment's reference run holds besides the reference.
#[derive(Clone, Debug, PartialEq)]
pub(super) struct ReferenceRun {
    /// `None` for formatting that says nothing.
    pub(super) formatting: Option<TextFormatting>,
    property_changes: Option<Vec<RunPropertyChange>>,
    /// The kind, author and date of the tracked change around it.
    change: Option<(String, String, Option<String>)>,
}

impl ReferenceRun {
    pub(super) fn of(run: &Run, change: Option<&TrackedInline>) -> Self {
        Self {
            formatting: run
                .formatting
                .clone()
                .filter(|formatting| *formatting != TextFormatting::default()),
            property_changes: run.property_changes.clone(),
            change: change.map(|change| {
                let info = &change.info;
                (
                    change.node_type.clone(),
                    info.author.clone(),
                    info.date.clone(),
                )
            }),
        }
    }
}

/// The comment references of `content` that seeding gives an embed, in order, by comment id.
pub(super) fn reference_runs(content: &[ParagraphContent]) -> Vec<(Option<u32>, ReferenceRun)> {
    fn visit(
        node: &InlineNode,
        change: Option<&TrackedInline>,
        found: &mut Vec<(Option<u32>, ReferenceRun)>,
    ) {
        match node {
            InlineNode::Run(run) => {
                for item in &run.content {
                    if let RunContent::CommentReference { id } = item {
                        found.push((id.and_then(word_id), ReferenceRun::of(run, change)));
                    }
                }
            }
            InlineNode::Hyperlink(link) => {
                for child in link.structured_children.as_ref().unwrap_or(&link.children) {
                    visit(child, change, found);
                }
            }
            InlineNode::Tracked(change) => {
                for child in &change.content {
                    visit(child, Some(change), found);
                }
            }
            _ => {}
        }
    }
    let mut found = Vec::new();
    for item in content {
        match item {
            ParagraphContent::Inline(node) => visit(node, None, &mut found),
            ParagraphContent::Tracked(change) => {
                for node in &change.content {
                    visit(node, Some(change), &mut found);
                }
            }
            _ => {}
        }
    }
    found
}

pub(super) fn holds_marks(paragraph: &Paragraph) -> bool {
    let range = |item: &ParagraphContent| matches!(item, ParagraphContent::CommentRange(_));
    paragraph.content.iter().any(range) || !reference_runs(&paragraph.content).is_empty()
}

/// Gives each comment reference of `content` the comment `kept` holds for it, in order, and
/// clears the others for [`with_markers`] to drop. A reference the source does not have
/// `here` leaves the direction elements of its old paragraph. False when `kept` counts others than there are.
pub(super) fn settle_references(
    content: &mut [ParagraphContent],
    kept: &[Option<u32>],
    here: &BTreeSet<u32>,
) -> bool {
    fn runs<'a>(node: &'a mut InlineNode, found: &mut Vec<&'a mut Run>) {
        match node {
            InlineNode::Run(run) => found.push(run),
            InlineNode::Hyperlink(link) => {
                let link = &mut **link;
                let children = link
                    .structured_children
                    .as_mut()
                    .unwrap_or(&mut link.children);
                children.iter_mut().for_each(|child| runs(child, found));
            }
            InlineNode::Tracked(change) => {
                let children = change.content.iter_mut();
                children.for_each(|child| runs(child, found));
            }
            _ => {}
        }
    }
    let mut found = Vec::new();
    for item in content {
        match item {
            ParagraphContent::Inline(node) => runs(node, &mut found),
            ParagraphContent::Tracked(change) => {
                let children = change.content.iter_mut();
                children.for_each(|child| runs(child, &mut found));
            }
            _ => {}
        }
    }
    let mut kept = kept.iter();
    for run in found {
        let mut moved = false;
        for item in &mut run.content {
            let RunContent::CommentReference { id } = item else {
                continue;
            };
            let Some(comment) = kept.next() else {
                return false;
            };
            *id = comment.map(f64::from);
            moved |= comment.is_some_and(|comment| !here.contains(&comment));
        }
        if moved {
            run.direction_scopes.clear();
        }
    }
    kept.next().is_none()
}

/// `content` with only the range markers of `ranges`, sorted by place, splitting runs, links and
/// tracked changes around them, and with a run of `references` after its comment's range end.
/// Cleared references are left out. `None` when a marker falls inside content that has no
/// position there.
pub(super) fn with_markers(
    content: Vec<ParagraphContent>,
    ranges: &[Mark],
    references: &BTreeMap<u32, Run>,
) -> Option<Vec<ParagraphContent>> {
    let mut cuts: Vec<u32> = ranges.iter().map(|mark| mark.place.at).collect();
    cuts.dedup();
    let mut result = Vec::with_capacity(content.len() + ranges.len());
    let mut ranges = ranges.iter().peekable();
    let mut emit = |upto: u32, result: &mut Vec<ParagraphContent>| {
        while let Some(mark) = ranges.next_if(|mark| mark.place.at <= upto) {
            let end = mark.kind == Kind::End;
            result.push(ParagraphContent::CommentRange(CommentRange {
                node_type: if end {
                    "commentRangeEnd"
                } else {
                    "commentRangeStart"
                }
                .to_owned(),
                id: f64::from(mark.id),
                offset: None,
            }));
            if let Some(run) = references.get(&mark.id).filter(|_| end) {
                result.push(ParagraphContent::Inline(InlineNode::Run(run.clone())));
            }
        }
    };
    let mut start = 0;
    emit(start, &mut result);
    for item in content {
        if matches!(item, ParagraphContent::CommentRange(_)) {
            continue;
        }
        let end = start + width(&item);
        let first = cuts.partition_point(|at| *at <= start);
        let inside = &cuts[first..first + cuts[first..].partition_point(|at| *at < end)];
        if inside.is_empty() {
            result.extend(without_cleared(item));
        } else {
            let offsets: Vec<u32> = inside.iter().map(|at| at - start).collect();
            for (piece, at) in cut(item, &offsets)?
                .into_iter()
                .zip(inside.iter().chain([&end]))
            {
                result.extend(without_cleared(piece));
                emit(*at, &mut result);
            }
        }
        start = end;
        emit(start, &mut result);
    }
    (cuts.last().is_none_or(|at| *at <= start)).then_some(result)
}

/// `item` without its cleared references; `None` when it held nothing else.
fn without_cleared(mut item: ParagraphContent) -> Option<ParagraphContent> {
    /// Whether `node` is left with nothing after losing a reference.
    fn emptied(node: &mut InlineNode) -> bool {
        match node {
            InlineNode::Run(run) => {
                let held = run.content.len();
                run.content
                    .retain(|item| !matches!(item, RunContent::CommentReference { id: None }));
                run.content.is_empty() && held > 0
            }
            InlineNode::Hyperlink(link) => {
                let link = &mut **link;
                let children = link
                    .structured_children
                    .as_mut()
                    .unwrap_or(&mut link.children);
                emptied_all(children)
            }
            InlineNode::Tracked(change) => emptied_all(&mut change.content),
            _ => false,
        }
    }
    fn emptied_all(nodes: &mut Vec<InlineNode>) -> bool {
        let held = nodes.len();
        nodes.retain_mut(|node| !emptied(node));
        nodes.is_empty() && held > 0
    }
    let empty = match &mut item {
        ParagraphContent::Inline(node) => emptied(node),
        ParagraphContent::Tracked(change) => emptied_all(&mut change.content),
        _ => false,
    };
    (!empty).then_some(item)
}

/// The units of `item` before page and column breaks, which hold none.
fn width(item: &ParagraphContent) -> u32 {
    match item {
        ParagraphContent::Inline(node) => node_width(node),
        ParagraphContent::Tracked(change) => change.content.iter().map(node_width).sum(),
        _ => 0,
    }
}

fn node_width(node: &InlineNode) -> u32 {
    match node {
        InlineNode::Run(run) => run.content.iter().map(run_content_width).sum(),
        InlineNode::Hyperlink(link) => {
            let children = link.structured_children.as_ref().unwrap_or(&link.children);
            children.iter().map(node_width).sum()
        }
        InlineNode::Tracked(change) => change.content.iter().map(node_width).sum(),
        InlineNode::SimpleField(_)
        | InlineNode::ComplexField(_)
        | InlineNode::InlineSdt(_)
        | InlineNode::Math(_) => 1,
        InlineNode::BookmarkStart(_) | InlineNode::BookmarkEnd(_) | InlineNode::RawXml(_) => 0,
    }
}

fn run_content_width(item: &RunContent) -> u32 {
    match item {
        RunContent::Text { text, .. } => utf16_len(text),
        RunContent::Symbol { char, .. } => u32::from_str_radix(char, 16)
            .ok()
            .and_then(char::from_u32)
            .map_or(0, |character| character.len_utf16() as u32),
        RunContent::Break { break_type, .. } => {
            u32::from(!matches!(break_type.as_deref(), Some("page" | "column")))
        }
        RunContent::Tab
        | RunContent::SoftHyphen
        | RunContent::NoBreakHyphen
        | RunContent::FootnoteRef { .. }
        | RunContent::EndnoteRef { .. }
        | RunContent::CommentReference { .. }
        | RunContent::Drawing { .. }
        | RunContent::Shape { .. }
        | RunContent::HorizontalRule { .. }
        | RunContent::Chart { .. }
        | RunContent::OpaqueDrawing { .. } => 1,
        _ => 0,
    }
}

/// `item` cut at the offsets `cuts`, ascending and all inside it, into one more piece than there
/// are cuts; `None` when it has no position at one.
fn cut(item: ParagraphContent, cuts: &[u32]) -> Option<Vec<ParagraphContent>> {
    match item {
        ParagraphContent::Inline(node) => {
            let pieces = cut_node(node, cuts)?.into_iter();
            Some(pieces.map(ParagraphContent::Inline).collect())
        }
        ParagraphContent::Tracked(change) => {
            let pieces = cut_change(change, cuts)?.into_iter();
            Some(pieces.map(ParagraphContent::Tracked).collect())
        }
        _ => None,
    }
}

fn cut_change(mut change: TrackedInline, cuts: &[u32]) -> Option<Vec<TrackedInline>> {
    let content = std::mem::take(&mut change.content);
    let pieces = cut_items(content, cuts, node_width, cut_node)?.into_iter();
    Some(
        pieces
            .map(|content| TrackedInline {
                content,
                ..change.clone()
            })
            .collect(),
    )
}

fn cut_node(node: InlineNode, cuts: &[u32]) -> Option<Vec<InlineNode>> {
    match node {
        InlineNode::Run(mut run) => {
            let content = std::mem::take(&mut run.content);
            let pieces = cut_items(content, cuts, run_content_width, cut_text)?.into_iter();
            Some(
                pieces
                    .map(|content| {
                        InlineNode::Run(Run {
                            content,
                            ..run.clone()
                        })
                    })
                    .collect(),
            )
        }
        InlineNode::Hyperlink(mut link) if link.structured_children.is_none() => {
            let children = std::mem::take(&mut link.children);
            let pieces = cut_items(children, cuts, node_width, cut_node)?.into_iter();
            Some(
                pieces
                    .map(|children| {
                        let mut piece = link.clone();
                        piece.children = children;
                        InlineNode::Hyperlink(piece)
                    })
                    .collect(),
            )
        }
        InlineNode::Tracked(change) => {
            let pieces = cut_change(*change, cuts)?.into_iter();
            Some(
                pieces
                    .map(|change| InlineNode::Tracked(Box::new(change)))
                    .collect(),
            )
        }
        _ => None,
    }
}

fn cut_text(item: RunContent, cuts: &[u32]) -> Option<Vec<RunContent>> {
    let RunContent::Text {
        text,
        preserve_space,
    } = item
    else {
        return None;
    };
    let mut pieces = Vec::with_capacity(cuts.len() + 1);
    let mut piece = |text: &str| {
        pieces.push(RunContent::Text {
            text: text.to_owned(),
            preserve_space,
        });
    };
    let mut cuts = cuts.iter().peekable();
    let (mut start, mut units) = (0, 0);
    for (index, character) in text.char_indices() {
        if cuts.next_if(|at| **at == units).is_some() {
            piece(&text[start..index]);
            start = index;
        }
        units += character.len_utf16() as u32;
    }
    piece(&text[start..]);
    // A cut left over falls inside a surrogate pair.
    cuts.next().is_none().then_some(pieces)
}

/// `items` in the groups the ascending offsets `cuts` part them into, cutting any item one falls
/// inside.
fn cut_items<T>(
    items: Vec<T>,
    cuts: &[u32],
    width: impl Fn(&T) -> u32,
    cut: impl Fn(T, &[u32]) -> Option<Vec<T>>,
) -> Option<Vec<Vec<T>>> {
    let mut groups = Vec::with_capacity(cuts.len() + 1);
    let mut group = Vec::new();
    let mut left = cuts;
    let mut start = 0;
    for item in items {
        let end = start + width(&item);
        while let Some((_, rest)) = left.split_first().filter(|(at, _)| **at <= start) {
            groups.push(std::mem::take(&mut group));
            left = rest;
        }
        let (inside, rest) = left.split_at(left.partition_point(|at| *at < end));
        if inside.is_empty() {
            group.push(item);
        } else {
            let offsets: Vec<u32> = inside.iter().map(|at| at - start).collect();
            let mut pieces = cut(item, &offsets)?.into_iter();
            group.extend(pieces.next());
            for piece in pieces {
                groups.push(std::mem::replace(&mut group, vec![piece]));
            }
            left = rest;
        }
        start = end;
    }
    groups.push(group);
    (groups.len() == cuts.len() + 1).then_some(groups)
}
