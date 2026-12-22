use std::collections::{BTreeSet, HashMap};

use docx_parse::inline::{InlineNode, Run, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent, TrackedChangeInfo};
use yrs::{Any, Map, ReadTxn};

use super::{
    Lowered, LoweringInput, ProjectionContext, ProjectionError, ProjectionFamily, ProjectionHooks,
    StoryPosition, attr_string, runs,
};
use crate::save::revision_ids::{SaveRevisionIds, js_space};
use crate::seed::SourceMetadata;
use crate::{ParagraphProperties, SegmentContent, StorySegment};

pub(super) struct Hooks;
pub(super) const MARKS: &[&str] = &["ins", "del", "rPrChange"];

#[derive(Default)]
pub(super) struct StoryData {
    raw_mark_offsets: Vec<usize>,
    /// The source runs holding a comment reference, by the bits of its id; read on first use.
    references: Option<HashMap<u64, Run>>,
}

/// The reference runs directly in the paragraphs of `context`'s source.
fn source_references(context: &ProjectionContext<'_, '_>) -> HashMap<u64, Run> {
    let mut references = HashMap::new();
    for content in context
        .source
        .paragraphs
        .values()
        .flat_map(|paragraph| &paragraph.content)
    {
        let ParagraphContent::Inline(InlineNode::Run(run)) = content else {
            continue;
        };
        for item in &run.content {
            if let RunContent::CommentReference { id: Some(id) } = item {
                references.entry(id.to_bits()).or_insert_with(|| Run {
                    content: vec![item.clone()],
                    ..run.clone()
                });
            }
        }
    }
    references
}

/// Whether the session or its source holds a comment, so that a save checks where every
/// reference goes.
pub(super) fn holds_comments(txn: &impl ReadTxn, source: Option<&SourceMetadata>) -> bool {
    txn.get_map(crate::COMMENTS)
        .is_some_and(|comments| comments.len(txn) > 0)
        || source.is_some_and(|source| !source.read().comments.is_empty())
}

impl ProjectionHooks for Hooks {
    fn family(&self) -> ProjectionFamily {
        ProjectionFamily::Markers
    }

    fn setup_story(
        &self,
        context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        _segments: &[StorySegment],
    ) -> Result<(), ProjectionError> {
        if context.source.has_comment_ranges || context.markers.has_comments(story.id) {
            story
                .result
                .defer(self.family(), "commentRanges", story.id, None);
        }
        story.state.markers.raw_mark_offsets = context.markers.raw_offsets(context.txn, story.id);
        if context.source.has_revision_ranges {
            story
                .result
                .defer(self.family(), "revisions", story.id, None);
        }
        Ok(())
    }

    /// A native save writes a comment's reference with its source run, wherever it moved to. A
    /// selective one, which names its root stories, does not check references and defers them.
    fn lower(
        &self,
        context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        input: LoweringInput<'_>,
    ) -> Result<Lowered, ProjectionError> {
        if !context.native_save
            || context.input.root_stories.is_some()
            || story.id != "body"
            || attr_string(input.payload, "modelKind") != Some("commentReference")
            || !context.holds_comments
        {
            return Ok(Lowered::Deferred);
        }
        let Some(Any::Number(id)) = input.payload.get("commentId") else {
            return Ok(Lowered::Deferred);
        };
        let references = story
            .state
            .markers
            .references
            .get_or_insert_with(|| source_references(context));
        Ok(references
            .get(&id.to_bits())
            .map_or(Lowered::Deferred, |run| {
                Lowered::Inline(vec![runs::inline(run.clone())])
            }))
    }

    fn wrap(
        &self,
        _context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        segment: &StorySegment,
        _content: &mut Lowered,
    ) -> Result<(), ProjectionError> {
        if matches!(segment.content, SegmentContent::Text(_)) {
            return Ok(());
        }
        for kind in MARKS
            .iter()
            .copied()
            .filter(|kind| super::story::has_mark(segment, kind))
        {
            story.defer_here(self.family(), kind);
        }
        Ok(())
    }

    fn finish_paragraph(
        &self,
        context: &mut ProjectionContext<'_, '_>,
        story: &mut StoryPosition<'_>,
        props: Option<&ParagraphProperties>,
        source: Option<&Paragraph>,
        paragraph: &mut Paragraph,
    ) -> Result<(), ProjectionError> {
        let index = Some(story.state.paragraph_index);
        let live = |kind| {
            props
                .and_then(|props| props.values.get(kind))
                .is_some_and(|value| match value {
                    Any::Null | Any::Undefined => false,
                    Any::Array(entries) => !entries.is_empty(),
                    _ => true,
                })
        };
        let source_mark =
            source.is_some_and(|source| source.p_pr_ins.is_some() || source.p_pr_del.is_some());
        for (kind, marker, retained) in [
            (
                "pPrIns",
                &mut paragraph.p_pr_ins,
                source.and_then(|source| source.p_pr_ins.as_ref()),
            ),
            (
                "pPrDel",
                &mut paragraph.p_pr_del,
                source.and_then(|source| source.p_pr_del.as_ref()),
            ),
        ] {
            let value = props.and_then(|props| props.values.get(kind));
            *marker = if context.save_revision_ids.is_none()
                || (!source_mark && is_session_revision(value))
            {
                tracked_info(
                    value,
                    None,
                    &mut story.result.session_revision_placeholders,
                    context.save_revision_ids.as_deref_mut(),
                )
            } else {
                None
            };
            if marker.is_none() && live(kind) {
                story.defer_here(self.family(), kind);
                *marker = retained.cloned();
            }
        }
        if live("pPrChange") {
            story.defer_here(self.family(), "pPrChange");
            paragraph.property_changes = source.and_then(|source| source.property_changes.clone());
        }
        if live("bookmarks") {
            story
                .result
                .defer(self.family(), "bookmarks", story.id, index);
        } else {
            paragraph
                .content
                .retain(|entry| !matches!(entry.node_type(), "bookmarkStart" | "bookmarkEnd"));
        }
        if story.state.markers.raw_mark_offsets[story
            .state
            .markers
            .raw_mark_offsets
            .partition_point(|offset| *offset < story.state.paragraph_start)..]
            .first()
            .is_some_and(|offset| *offset <= story.state.offset)
            || source.is_some_and(|source| {
                source
                    .content
                    .iter()
                    .any(|inline| inline.node_type() == "rawXml")
            })
        {
            story
                .result
                .defer(self.family(), "rawInline", story.id, index);
        }
        Ok(())
    }
}

pub(super) fn revision_id(value: &HashMap<String, Any>) -> Option<&Any> {
    let field = |key| {
        value
            .get(key)
            .filter(|value| !matches!(value, Any::Null | Any::Undefined))
    };
    field("revisionId").or_else(|| field("id"))
}

pub(super) fn is_session_revision(value: Option<&Any>) -> bool {
    let Some(Any::Map(value)) = value else {
        return false;
    };
    let Some(Any::String(id)) = revision_id(value) else {
        return false;
    };
    id.split_once(':').is_some_and(|(client, clock)| {
        [client, clock]
            .into_iter()
            .all(|part| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit()))
    })
}

/// The change info a revision mark carries; a session revision gets a placeholder id unless `mapped`.
pub(super) fn tracked_info(
    value: Option<&Any>,
    mapped: Option<f64>,
    placeholders: &mut BTreeSet<u64>,
    save_ids: Option<&mut SaveRevisionIds>,
) -> Option<TrackedChangeInfo> {
    let Some(Any::Map(value)) = value else {
        return None;
    };
    let field = |key: &str| {
        value
            .get(key)
            .filter(|value| !matches!(value, Any::Null | Any::Undefined))
    };
    let text = |key: &str| match field(key) {
        Some(Any::String(text)) if !text.is_empty() => Some(text.to_string()),
        _ => None,
    };
    let id = match (mapped, revision_id(value)) {
        (Some(id), _) => id,
        (None, Some(Any::Number(id))) if id.is_finite() => *id,
        (None, Some(Any::BigInt(id))) => *id as f64,
        (None, Some(Any::String(id))) => parse_js_number(id).unwrap_or_else(|| {
            let (placeholder, number) = if let Some(save_ids) = save_ids {
                save_ids.placeholder(id)
            } else {
                let placeholder = fnv53(id);
                (placeholder, placeholder as f64)
            };
            placeholders.insert(placeholder);
            number
        }),
        _ => 0.0,
    };
    Some(TrackedChangeInfo {
        id,
        author: text("author").unwrap_or_else(|| "Unknown".to_owned()),
        date: text("date"),
    })
}

/// The finite number JavaScript's `Number(text)` reads, if any.
fn parse_js_number(text: &str) -> Option<f64> {
    let text = text.trim_matches(js_space);
    if text.is_empty() {
        return Some(0.0);
    }
    for (prefix, radix) in [("0x", 16_u32), ("0o", 8), ("0b", 2)] {
        if text
            .get(..2)
            .is_some_and(|head| head.eq_ignore_ascii_case(prefix))
        {
            return parse_radix_number(&text[2..], radix);
        }
    }
    if !text
        .bytes()
        .all(|byte| byte.is_ascii_digit() || matches!(byte, b'+' | b'-' | b'.' | b'e' | b'E'))
    {
        return None;
    }
    text.parse::<f64>().ok().filter(|value| value.is_finite())
}

fn parse_radix_number(digits: &str, radix: u32) -> Option<f64> {
    if digits.is_empty() {
        return None;
    }
    let mut leading = 0_u64;
    let mut shift = 0;
    let mut sticky = false;
    let width = radix.trailing_zeros();
    for digit in digits.chars() {
        let digit = u64::from(digit.to_digit(radix)?);
        if leading < 1 << 54 {
            leading = (leading << width) | digit;
        } else {
            shift += width;
            sticky |= digit != 0;
            if shift > 1023 {
                return None;
            }
        }
    }
    let dropped = (u64::BITS - leading.leading_zeros()).saturating_sub(53);
    if dropped == 0 {
        return Some(leading as f64);
    }
    let half = 1 << (dropped - 1);
    let tail = leading & ((half << 1) - 1);
    let high = leading >> dropped;
    let rounded = high + u64::from(tail > half || (tail == half && (sticky || high & 1 != 0)));
    let number = rounded as f64 * 2.0_f64.powi((shift + dropped) as i32);
    number.is_finite().then_some(number)
}

pub(super) fn fnv53(text: &str) -> u64 {
    let hash = text.bytes().fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
        (hash ^ u64::from(byte)).wrapping_mul(0x0100_0000_01b3)
    });
    hash & ((1 << 53) - 1)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_revision_ids_as_javascript_numbers() {
        for (text, number) in [
            ("12", Some(12.0)),
            (" 7 ", Some(7.0)),
            ("\u{feff}7\u{2029}", Some(7.0)),
            ("\u{0085}7", None),
            ("", Some(0.0)),
            ("0x1A", Some(26.0)),
            (
                "0x1000000000000081",
                Some(f64::from_bits(0x43b0_0000_0000_0001)),
            ),
            ("1e3", Some(1000.0)),
            ("41:2", None),
            ("Infinity", None),
            ("-0x1", None),
            ("é", None),
        ] {
            assert_eq!(parse_js_number(text), number, "{text}");
        }
    }

    #[test]
    fn repro_m9_nel_prefixed_revision_id_is_a_session_id() {
        let revision_id = "\u{0085}7";
        let stamp = Any::from(std::collections::HashMap::from([(
            "revisionId".to_owned(),
            Any::from(revision_id),
        )]));
        let mut placeholders = BTreeSet::new();
        let info = tracked_info(Some(&stamp), None, &mut placeholders, None).unwrap();
        let expected = fnv53(revision_id);

        assert_eq!(
            (info.id, placeholders),
            (expected as f64, BTreeSet::from([expected]))
        );
    }
}
