//! Moves comment markers within a paragraph's source XML, and finds the markup a rewrite of the
//! paragraph from the model would lose instead.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::Range;

use super::{
    POSITIONED, canonical_id, comment_marker_markup, comment_removal_spans, has_comment_markers,
    marks, paragraph_span,
};
use crate::paragraph_identity::{Tag, attribute, paragraph_occurrences, tags, unescaped};

const MARKERS: [&str; 3] = [
    "w:commentRangeStart",
    "w:commentRangeEnd",
    "w:commentReference",
];

/// A comment marker by element name, canonical ID and offset in the paragraph's text.
type Anchor = (String, String, usize);

fn anchors(xml: &str) -> Option<Vec<Anchor>> {
    Some(
        marks(xml)?
            .comments
            .into_iter()
            .map(|(name, id, offset)| (name, canonical_id(id), offset))
            .collect(),
    )
}

/// The markers of each paragraph of the part `xml` that holds any, in order.
fn paragraph_anchors(xml: &str) -> Option<Vec<Vec<Anchor>>> {
    if !has_comment_markers(xml) {
        return Some(Vec::new());
    }
    let mut all = Vec::new();
    for occurrence in paragraph_occurrences(xml)? {
        let paragraph = &xml[paragraph_span(xml, &occurrence)?];
        if has_comment_markers(paragraph) {
            all.push(anchors(paragraph)?);
        }
    }
    Some(all)
}

/// The markup the part `source` loses as `written` when that also moves comment markers.
pub(in crate::serializer) fn part_loss(source: &str, written: &str) -> Vec<String> {
    let before = paragraph_anchors(source);
    if before.is_some() && before == paragraph_anchors(written) {
        return Vec::new();
    }
    lost_markup(source, written)
}

fn without_comment_markers(xml: &str) -> Option<String> {
    Some(without_spans(
        xml,
        &comment_removal_spans(xml, |_, _| true)?,
    ))
}

/// `xml` without `spans`, which are in order and disjoint.
fn without_spans(xml: &str, spans: &[Range<usize>]) -> String {
    let mut result = String::with_capacity(xml.len());
    let mut cursor = 0;
    for span in spans {
        result.push_str(&xml[cursor..span.start]);
        cursor = span.end;
    }
    result.push_str(&xml[cursor..]);
    result
}

/// The markup of `source` that `written` lacks, comment markers and what Word recomputes aside:
/// elements by their path and attributes by their value. Properties and attributes only have to
/// occur, as runs may merge or split. Never empty when either cannot be read.
pub(in crate::serializer) fn lost_markup(source: &str, written: &str) -> Vec<String> {
    fn signatures(xml: &str) -> Option<BTreeMap<String, usize>> {
        let xml = without_comment_markers(xml)?;
        let mut found = BTreeMap::new();
        let mut path: Vec<&str> = Vec::new();
        for tag in tags(&xml)? {
            if tag.end {
                path.pop();
                continue;
            }
            let at = format!("{}/{}", path.join("/"), tag.name);
            if !tag.empty {
                path.push(tag.name);
            }
            if matches!(tag.name, "w:proofErr" | "w:lastRenderedPageBreak") {
                continue;
            }
            for (name, range) in &tag.attributes {
                let value = unescaped(&xml, range.clone())?;
                let recomputed = name.starts_with("xmlns")
                    || name.contains(":rsid")
                    || name.ends_with(":paraId")
                    || name.ends_with(":textId")
                    || *name == "xml:space"
                    || (*name == "w:val" && matches!(value.as_str(), "1" | "true" | "on"));
                if !recomputed {
                    *found.entry(format!("{at}@{name}={value}")).or_insert(0) += 1;
                }
            }
            if !matches!(tag.name, "w:r" | "w:rPr" | "w:t") {
                *found.entry(at).or_insert(0) += 1;
            }
        }
        Some(found)
    }
    let Some((source, written)) = signatures(source).zip(signatures(written)) else {
        return vec!["unreadable markup".to_owned()];
    };
    let mut lost: Vec<String> = source
        .into_iter()
        .filter(|(markup, count)| {
            let kept = written.get(markup).copied().unwrap_or(0);
            if markup.contains('@') || markup.contains("Pr/") {
                kept == 0
            } else {
                kept < *count
            }
        })
        .map(|(markup, _)| markup.rsplit('/').next().unwrap_or_default().to_owned())
        .collect();
    lost.sort();
    lost.dedup();
    lost
}

/// Whether two paragraphs as the writer writes them differ in nothing but comment markers and
/// where their runs split.
fn same_beside_markers(left: &str, right: &str) -> bool {
    /// What is open around some leaves, and each: a text element's name and text, or the markup
    /// of another element.
    type Leaves = (String, Vec<(String, String)>);

    /// Lists `leaf` under what is open around it, which is read again only once it `changed`.
    fn push(groups: &mut Vec<Leaves>, open: &[String], changed: &mut bool, leaf: (String, String)) {
        if std::mem::take(changed) {
            let around = open.concat();
            if groups.last().is_none_or(|(last, _)| *last != around) {
                groups.push((around, Vec::new()));
            }
        }
        let Some((_, leaves)) = groups.last_mut() else {
            return;
        };
        match leaves.last_mut() {
            Some((name, text)) if !name.is_empty() && *name == leaf.0 => text.push_str(&leaf.1),
            _ => leaves.push(leaf),
        }
    }

    fn flow(xml: &str) -> Option<Vec<Leaves>> {
        let xml = without_comment_markers(xml)?;
        let parsed = tags(&xml)?;
        let mut groups = Vec::new();
        let mut open: Vec<String> = Vec::new();
        let mut changed = true;
        let mut text = None;
        let mut skip = 0;
        for (index, tag) in parsed.iter().enumerate().skip(1) {
            if index < skip {
                continue;
            }
            if tag.end {
                if let Some(start) = text.take() {
                    let text = unescaped(&xml, start..tag.range.start)?;
                    push(
                        &mut groups,
                        &open,
                        &mut changed,
                        (tag.name.to_owned(), text),
                    );
                } else {
                    open.pop();
                    changed = true;
                }
                continue;
            }
            let raw = &xml[tag.range.clone()];
            if matches!(tag.name, "w:rPr" | "w:pPr") {
                let end = if tag.empty {
                    index
                } else {
                    closing(&parsed, index)?
                };
                let properties = xml[tag.range.start..parsed[end].range.end].to_owned();
                if parsed[index - 1].name == "w:r" && !parsed[index - 1].end {
                    *open.last_mut()? = properties;
                    changed = true;
                } else {
                    push(
                        &mut groups,
                        &open,
                        &mut changed,
                        (String::new(), properties),
                    );
                }
                skip = end + 1;
            } else if tag.empty {
                push(
                    &mut groups,
                    &open,
                    &mut changed,
                    (String::new(), raw.to_owned()),
                );
            } else if matches!(tag.name, "w:t" | "w:delText" | "w:instrText") {
                text = Some(tag.range.end);
            } else {
                open.push(if tag.name == "w:r" {
                    String::new()
                } else {
                    raw.to_owned()
                });
                changed = true;
            }
        }
        Some(groups)
    }
    flow(left)
        .zip(flow(right))
        .is_some_and(|(left, right)| left == right)
}

/// The index of the end tag of the element `parsed[index]` opens.
fn closing(parsed: &[Tag<'_>], index: usize) -> Option<usize> {
    let mut depth = 0usize;
    for (at, tag) in parsed.iter().enumerate().skip(index) {
        if tag.end {
            depth = depth.checked_sub(1)?;
            if depth == 0 {
                return Some(at);
            }
        } else if !tag.empty {
            depth += 1;
        }
    }
    None
}

/// `source`, a paragraph's source XML, with only the markers of `comments` moved to where
/// `written`, the model's paragraph, holds them. `rewritten` is the source paragraph as the writer
/// writes it, which shows that `written` changes nothing else. `budget` is what is left of the
/// bytes a save may read and write for this. Fails with the reason it cannot.
pub(in crate::serializer) fn placed_markers(
    source: &str,
    rewritten: &str,
    written: &str,
    comments: impl Fn(&str) -> bool,
    budget: &mut usize,
) -> Result<String, &'static str> {
    *budget = budget
        .checked_sub(source.len() + rewritten.len() + written.len())
        .ok_or("the part has too many to place")?;
    if !same_beside_markers(rewritten, written) {
        return Err("the paragraph has other edits");
    }
    with_moved_markers(source, written, comments, budget)
        .ok_or("a marker has no place in the source runs")
}

/// [`placed_markers`] once `written` is known to change nothing else. A marker that stays keeps
/// its source markup, also where others join it.
fn with_moved_markers(
    source: &str,
    written: &str,
    comments: impl Fn(&str) -> bool,
    budget: &mut usize,
) -> Option<String> {
    let wanted = anchors(written)?;
    let held = anchors(source)?;
    if held.iter().any(|(_, id, _)| !comments(id)) {
        return None;
    }
    let source_tags = tags(source)?;
    let written_tags = tags(written)?;
    let source_markers = marker_indexes(&source_tags);
    let written_markers = marker_indexes(&written_tags);
    if source_markers.len() != held.len() || written_markers.len() != wanted.len() {
        return None;
    }
    let staying: HashMap<&Anchor, usize> = held.iter().zip(source_markers).collect();
    let places: HashSet<&Anchor> = wanted.iter().collect();
    let joined: HashSet<usize> = wanted
        .iter()
        .filter(|anchor| !staying.contains_key(anchor))
        .map(|(_, _, offset)| *offset)
        .collect();
    let kept: HashSet<(&str, &str)> = held
        .iter()
        .filter(|anchor| places.contains(anchor) && !joined.contains(&anchor.2))
        .map(|(name, id, _)| (name.as_str(), id.as_str()))
        .collect();
    let base = without_spans(
        source,
        &comment_removal_spans(source, |name, id| !kept.contains(&(name, id)))?,
    );
    let mut missing: Vec<Missing> = Vec::new();
    for (anchor, index) in wanted.iter().zip(written_markers) {
        let (name, _, offset) = anchor;
        if !joined.contains(offset) {
            continue;
        }
        let markup = match staying.get(anchor) {
            Some(index) => &source[comment_marker_markup(&source_tags, *index)?],
            None => &written[comment_marker_markup(&written_tags, index)?],
        };
        match missing.last_mut() {
            Some(last) if last.offset == *offset => last.markup.push_str(markup),
            _ => missing.push(Missing {
                offset: *offset,
                starts: name == MARKERS[0],
                markup: markup.to_owned(),
            }),
        }
    }
    let result = with_markers(&base, &missing, budget)?;
    (anchors(&result)? == wanted && marks(&result)?.text == marks(source)?.text).then_some(result)
}

/// The tags of the comment markers in `parsed`, in order.
fn marker_indexes(parsed: &[Tag<'_>]) -> Vec<usize> {
    parsed
        .iter()
        .enumerate()
        .filter(|(_, tag)| !tag.end && MARKERS.contains(&tag.name))
        .map(|(index, _)| index)
        .collect()
}

/// The markers at one offset, and whether they start with a range start.
struct Missing {
    offset: usize,
    starts: bool,
    markup: String,
}

/// Where markers at one offset can go.
#[derive(Default)]
struct Place {
    /// The first and last place between the paragraph's children.
    between: Option<(usize, usize)>,
    /// The first place between the children of one of its runs, and that run.
    within: Option<(usize, usize)>,
}

/// `xml` copied with insertions, in order.
struct Writer<'a, 'x> {
    xml: &'x str,
    parsed: &'a [Tag<'x>],
    result: String,
    cursor: usize,
    budget: &'a mut usize,
    /// The run last split, with its start tag and properties.
    run: Option<(usize, String)>,
    /// The text element being split, whose last piece has no start tag yet.
    text: Option<usize>,
}

impl Writer<'_, '_> {
    /// Copies up to `range` and writes `markup` in its place.
    fn write(&mut self, range: Range<usize>, markup: &str) -> Option<()> {
        let copied = self.xml.get(self.cursor..range.start)?;
        *self.budget = self.budget.checked_sub(copied.len() + markup.len())?;
        self.result.push_str(copied);
        self.result.push_str(markup);
        self.cursor = range.end;
        Some(())
    }

    /// Ends `run` at `at` and opens it again after `markup`.
    fn split_run(&mut self, at: usize, run: usize, markup: &str) -> Option<()> {
        if self.run.as_ref().is_none_or(|(split, _)| *split != run) {
            self.run = Some((run, run_opening(self.xml, self.parsed, run)?));
        }
        self.write(at..at, "</w:r>")?;
        self.write(at..at, markup)?;
        let (_, opening) = self.run.take()?;
        self.write(at..at, &opening)?;
        self.run = Some((run, opening));
        Some(())
    }

    /// As [`Self::split_run`], within its text element `text`, which [`Self::end_text`] ends.
    fn split_text(&mut self, at: usize, run: usize, text: usize, markup: &str) -> Option<()> {
        let tag = &self.parsed[text];
        if self.text.is_none() {
            self.write(tag.range.clone(), "")?;
            self.text = Some(text);
        }
        self.start_piece(text, at)?;
        self.write(at..at, &format!("</{}>", tag.name))?;
        self.split_run(at, run, markup)
    }

    /// Starts the last piece of a split text element, whose content ends at `end`.
    fn end_text(&mut self, end: usize) -> Option<()> {
        match self.text.take() {
            Some(text) => self.start_piece(text, end),
            None => Some(()),
        }
    }

    /// Writes the start tag of the piece of `text` from the cursor to `end`.
    fn start_piece(&mut self, text: usize, end: usize) -> Option<()> {
        let piece = self.xml.get(self.cursor..end)?;
        let opening = piece_opening(self.xml, &self.parsed[text], piece)?;
        self.write(self.cursor..self.cursor, &opening)
    }

    /// Writes the first of `missing`, those at `offset`, at `place` and returns the others.
    fn settle<'m>(
        &mut self,
        mut missing: &'m [Missing],
        offset: usize,
        place: Place,
    ) -> Option<&'m [Missing]> {
        while let Some((marker, others)) = missing.split_first()
            && marker.offset <= offset
        {
            if marker.offset != offset {
                return None;
            }
            if let Some((first, last)) = place.between {
                let at = if marker.starts { last } else { first };
                self.write(at..at, &marker.markup)?;
            } else {
                let (at, run) = place.within?;
                self.split_run(at, run, &marker.markup)?;
            }
            missing = others;
        }
        Some(missing)
    }
}

/// `xml`, a paragraph, with `missing`, in the order of their offsets in its text: between its
/// children where one ends there, or else in one of its own runs, which they split. One pass.
fn with_markers(xml: &str, mut missing: &[Missing], budget: &mut usize) -> Option<String> {
    let parsed = tags(xml)?;
    let mut writer = Writer {
        xml,
        parsed: &parsed,
        result: String::with_capacity(xml.len()),
        cursor: 0,
        budget,
        run: None,
        text: None,
    };
    let mut open: Vec<usize> = Vec::new();
    let mut at = 0;
    let mut in_text = 0usize;
    let mut in_properties = 0usize;
    let mut previous = 0;
    let mut place = Place::default();
    for (index, tag) in parsed.iter().enumerate() {
        if missing.is_empty() {
            break;
        }
        let own = open
            .get(1)
            .copied()
            .filter(|run| parsed[*run].name == "w:r");
        if in_text > 0 {
            let raw = previous..tag.range.start;
            let length = unescaped(xml, raw.clone())?.chars().count();
            if length > 0 {
                missing = writer.settle(missing, at, std::mem::take(&mut place))?;
            }
            let mut read = 0;
            let mut position = raw.start;
            while let Some((marker, others)) = missing.split_first()
                && marker.offset < at + length
            {
                let run = own.filter(|_| open.len() == 3)?;
                let within = marker.offset.checked_sub(at)?;
                position += raw_position(&xml[position..raw.end], within.checked_sub(read)?)?;
                read = within;
                writer.split_text(position, run, *open.last()?, &marker.markup)?;
                missing = others;
            }
            writer.end_text(raw.end)?;
            at += length;
        }
        previous = tag.range.end;
        let text = matches!(tag.name, "w:t" | "w:delText");
        let properties = tag.name.ends_with("Pr");
        if tag.end {
            open.pop();
            if text {
                in_text = in_text.saturating_sub(1);
            } else if properties {
                in_properties = in_properties.saturating_sub(1);
            }
        } else {
            if text {
                in_text += usize::from(!tag.empty);
            } else if properties {
                in_properties += usize::from(!tag.empty);
            } else if in_properties == 0 && POSITIONED.contains(&tag.name) {
                missing = writer.settle(missing, at, std::mem::take(&mut place))?;
                at += 1;
            }
            if !tag.empty {
                open.push(index);
            }
        }
        if missing.first().is_none_or(|marker| marker.offset != at) {
            continue;
        }
        let end = tag.range.end;
        let starts = index == 0 && !parsed.get(1).is_some_and(|next| next.name == "w:pPr");
        if open.len() == 1 && (tag.end || tag.empty || starts) {
            place.between = Some((place.between.map_or(end, |(first, _)| first), end));
        } else if open.len() == 2 && (tag.end || tag.empty) && place.within.is_none() {
            place.within = own.map(|run| (end, run));
        }
    }
    if !writer.settle(missing, at, place)?.is_empty() {
        return None;
    }
    writer.write(xml.len()..xml.len(), "")?;
    Some(writer.result)
}

/// The start tag of the run `parsed[run]` opens, with its properties. `None` where they hold a
/// tracked change, which cannot be written twice.
fn run_opening(xml: &str, parsed: &[Tag<'_>], run: usize) -> Option<String> {
    let mut opening = xml[parsed[run].range.clone()].to_owned();
    if let Some(tag) = parsed.get(run + 1).filter(|tag| tag.name == "w:rPr") {
        let end = if tag.empty {
            run + 1
        } else {
            closing(parsed, run + 1)?
        };
        if parsed[run + 1..=end]
            .iter()
            .any(|tag| attribute(tag, "w:id").is_some())
        {
            return None;
        }
        opening.push_str(&xml[tag.range.start..parsed[end].range.end]);
    }
    Some(opening)
}

/// The start tag `text` for `piece` of its content: as it is, but preserving space where only the
/// split puts white space at an end of the text.
fn piece_opening(xml: &str, text: &Tag<'_>, piece: &str) -> Option<String> {
    let raw = &xml[text.range.clone()];
    if let Some(value) = attribute(text, "xml:space") {
        return (unescaped(xml, value)? == "preserve").then(|| raw.to_owned());
    }
    let piece = unescaped(piece, 0..piece.len())?;
    let space = [' ', '\t', '\n', '\r'];
    if !piece.starts_with(space) && !piece.ends_with(space) {
        return Some(raw.to_owned());
    }
    Some(format!(
        "{} xml:space=\"preserve\">",
        raw.strip_suffix('>')?
    ))
}

/// Where the character `count` of the escaped `text` starts.
fn raw_position(text: &str, count: usize) -> Option<usize> {
    let mut position = 0;
    for _ in 0..count {
        let rest = &text[position..];
        position += if rest.starts_with('&') {
            rest.find(';')? + 1
        } else {
            rest.chars().next()?.len_utf8()
        };
    }
    Some(position)
}

/// The content of the paragraph `xml` after its start tag, which a paragraph ID patch leaves alone.
pub(in crate::serializer) fn paragraph_content(xml: &str) -> Option<&str> {
    let parsed = tags(xml)?;
    xml.get(parsed.first()?.range.end..)
}

#[cfg(test)]
mod tests {
    use super::*;

    const GLOW: &str = r#"<w:rPr><w:b/><w14:glow w14:rad="63500"/></w:rPr>"#;
    const REFERENCE: &str = r#"<w:r><w:commentReference w:id="7"/></w:r>"#;

    #[test]
    fn markers_split_a_source_run_and_keep_what_the_writer_drops() {
        let source = format!(
            r#"<w:p x:keep="1"><w:pPr><w:jc w:val="left"/></w:pPr><w:r w:rsidR="1">{GLOW}<w:t>a &amp; b c</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>"#
        );
        let bold = "<w:rPr><w:b/></w:rPr>";
        let start = r#"<w:commentRangeStart w:id="7"/>"#;
        let end = r#"<w:commentRangeEnd w:id="7"/>"#;
        let rewritten = format!(
            r#"<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r>{bold}<w:t>a &amp; b c</w:t></w:r></w:p>"#
        );
        let written = format!(
            r#"<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r>{bold}<w:t xml:space="preserve">a &amp; </w:t></w:r>{start}<w:r>{bold}<w:t>b c</w:t></w:r>{end}{REFERENCE}</w:p>"#
        );
        assert_eq!(
            lost_markup(&source, &rewritten),
            ["w14:glow", "w14:glow@w14:rad=63500", "w:p@x:keep=1"]
        );
        let placed =
            placed_markers(&source, &rewritten, &written, |id| id == "7", &mut 10_000).unwrap();
        assert_eq!(
            placed,
            format!(
                r#"<w:p x:keep="1"><w:pPr><w:jc w:val="left"/></w:pPr><w:r w:rsidR="1">{GLOW}<w:t xml:space="preserve">a &amp; </w:t></w:r>{start}<w:r w:rsidR="1">{GLOW}<w:t>b c</w:t></w:r>{end}{REFERENCE}<w:proofErr w:type="spellEnd"/></w:p>"#
            )
        );
        assert!(lost_markup(&source, &placed).is_empty());

        let restyled = written.replace("<w:b/>", "<w:i/>");
        assert!(placed_markers(&source, &rewritten, &restyled, |_| true, &mut 10_000).is_err());
        let removed =
            placed_markers(&placed, &rewritten, &rewritten, |_| true, &mut 10_000).unwrap();
        assert!(!has_comment_markers(&removed), "{removed}");
        assert!(lost_markup(&source, &removed).is_empty());
    }

    #[test]
    fn split_text_preserves_space_only_where_the_split_leaves_some_at_an_end() {
        let place = |attributes: &str, pieces: [&str; 3]| {
            let text = pieces.concat();
            let [head, inside, tail] = pieces;
            let paragraph = |content: String| format!("<w:p>{content}</w:p>");
            let run = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
            let source = paragraph(format!("<w:r><w:t{attributes}>{text}</w:t></w:r>"));
            let written = paragraph(format!(
                r#"{}<w:commentRangeStart w:id="7"/>{}<w:commentRangeEnd w:id="7"/>{REFERENCE}{}"#,
                run(head),
                run(inside),
                run(tail)
            ));
            let rewritten = paragraph(run(&text));
            let placed =
                placed_markers(&source, &rewritten, &written, |_| true, &mut 10_000).unwrap();
            placed
                .split("<w:t")
                .skip(1)
                .map(|text| text.split_once('>').unwrap().0.to_owned())
                .collect::<Vec<_>>()
        };
        let preserve = r#" xml:space="preserve""#;
        assert_eq!(place("", ["Iota", " un", "touched"]), ["", preserve, ""]);
        assert_eq!(
            place("", ["a&#32;", "b  c", "\td"]),
            [preserve, "", preserve]
        );
        let authored = r#" x:keep="1""#;
        let both = format!("{authored}{preserve}");
        assert_eq!(
            place(authored, ["a ", "b", "c"]),
            [both.as_str(), authored, authored]
        );
        let own = r#" xml:space='preserve' x:keep="1""#;
        assert_eq!(place(own, ["a", "b", "c"]), [own; 3]);
    }

    #[test]
    fn many_overlapping_ranges_are_placed_within_a_budget_of_bytes() {
        const COUNT: usize = 300;
        let bold = "<w:rPr><w:b/></w:rPr>";
        let text = "\u{e5}".repeat(COUNT);
        let source = format!("<w:p><w:r>{GLOW}<w:t>{text}</w:t></w:r></w:p>");
        let rewritten = format!("<w:p><w:r>{bold}<w:t>{text}</w:t></w:r></w:p>");
        let starts: String = (0..COUNT)
            .map(|id| {
                format!("<w:commentRangeStart w:id=\"{id}\"/><w:r>{bold}<w:t>\u{e5}</w:t></w:r>")
            })
            .collect();
        let ends: String = (0..COUNT)
            .map(|id| {
                format!(
                    "<w:commentRangeEnd w:id=\"{id}\"/><w:r><w:commentReference w:id=\"{id}\"/></w:r>"
                )
            })
            .collect();
        let written = format!("<w:p>{starts}{ends}</w:p>");
        let place = |budget: usize| {
            let mut left = budget;
            let placed = placed_markers(&source, &rewritten, &written, |_| true, &mut left);
            (placed, budget - left)
        };
        let (placed, used) = place(1 << 20);
        let placed = placed.unwrap();
        assert_eq!(anchors(&placed), anchors(&written));
        assert_eq!(placed.matches(GLOW).count(), COUNT);
        let read = source.len() + rewritten.len() + written.len();
        assert_eq!(used, read + placed.len());
        assert!(place(used - 1).0.is_err());
        assert!(place(read - 1).0.is_err());
    }
}
