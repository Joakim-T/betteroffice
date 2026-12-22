use std::cell::Cell;

use docx_parse::serializer::S13PreparedParts;
use yrs::Any;

use super::readback::Comparison;
use super::*;
use crate::seed::fixture::{Package, image, namespaces, para, run};
use crate::{EditCtx, FormatPolicy, Position, SimpleFormat, StoryRange, seed_from_docx};

const PART: &str = "word/document.xml";
const LINKS: &str = "word/_rels/document.xml.rels";
const HEADER: &str = "word/header1.xml";
const HEADER_LINKS: &str = "word/_rels/header1.xml.rels";
const FOOTER: &str = "word/footer1.xml";
const NOTES: &str = "word/footnotes.xml";
const DANGLING: &str = r#"<Relationship Id="rIdNew" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/missing.png"/></Relationships>"#;
const STYLES: &str =
    r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;

/// What goes wrong between the writer and its verification.
#[derive(Clone, Copy, Debug)]
enum Fault {
    /// The named part keeps its source bytes.
    Stale(&'static str),
    StaleParagraph,
    Whole,
    Kept(&'static str),
    Dropped(&'static str),
    IllegalCharacter,
    IllegalReference,
    Unclosed,
    UneditedParagraph,
    DanglingLink,
    LostLink,
    /// Each pair replaces the first of its texts in the written body with the second.
    Replace(&'static [(&'static str, &'static str)]),
    /// Replaces the first of the two texts in the named part, written or not, with the second.
    ReplaceIn(&'static str, &'static str, &'static str),
}

thread_local! {
    static FAULT: Cell<Option<Fault>> = const { Cell::new(None) };
}

pub(super) fn inject(
    mut write: S13PreparedParts,
    source: &[(String, Vec<u8>)],
) -> S13PreparedParts {
    let Some(fault) = FAULT.get() else {
        return write;
    };
    let mut replace = |part: &str, from: &str, to: &str| {
        if !write.written.iter().any(|(path, _)| path == part) {
            let unwritten = source.iter().find(|(path, _)| path == part).unwrap();
            write.written.push(unwritten.clone());
        }
        let (_, xml) = write
            .written
            .iter_mut()
            .find(|(path, _)| path == part)
            .unwrap();
        let text = String::from_utf8(std::mem::take(xml)).unwrap();
        assert!(text.contains(from), "{text}");
        *xml = text.replacen(from, to, 1).into_bytes();
    };
    let mut body = |from: &str, to: &str| replace(PART, from, to);
    match fault {
        Fault::Stale(part) => {
            assert!(write.written.iter().any(|(path, _)| path == part));
            write.written.retain(|(path, _)| path != part);
        }
        Fault::StaleParagraph => body("Alpha!", "Alpha?"),
        Fault::Whole => write.whole.push(PART.to_owned()),
        Fault::Kept(part) => {
            write.report.kept_unchanged.insert(part.to_owned(), 1);
        }
        Fault::Dropped(part) => write.report.structure_dropped.push(DroppedStructure {
            part: part.to_owned(),
            dropped: vec!["w:drawing".to_owned()],
            paragraphs: Vec::new(),
        }),
        Fault::IllegalCharacter => body("Alpha!", "Alpha!\u{1}"),
        Fault::IllegalReference => body("Alpha!", "Alpha!&#1;"),
        Fault::Unclosed => body("Alpha!</w:t>", "Alpha!"),
        Fault::UneditedParagraph => body("Beta", "Bet"),
        Fault::Replace(pairs) => {
            for (from, to) in pairs {
                body(from, to);
            }
        }
        Fault::ReplaceIn(part, from, to) => replace(part, from, to),
        Fault::DanglingLink | Fault::LostLink => {
            let (_, links) = source.iter().find(|(path, _)| path == LINKS).unwrap();
            let links = std::str::from_utf8(links).unwrap();
            let (from, to) = if matches!(fault, Fault::LostLink) {
                ("\"rIdStyles\"", "\"rIdOther\"")
            } else {
                ("</Relationships>", DANGLING)
            };
            assert!(links.contains(from), "{links}");
            let links = links.replacen(from, to, 1).into_bytes();
            write.written.push((LINKS.to_owned(), links));
        }
    }
    write
}

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn source() -> Vec<u8> {
    let first = para("1A000001", &run("Alpha"));
    Package::new(&format!("{first}{}", para("1A000002", &run("Beta"))))
        .styles(STYLES)
        .bytes()
}

fn edited() -> EditingDoc {
    let doc = open(&source());
    let ctx = EditCtx::local("Editor", "2026-01-01T00:00:00Z");
    doc.insert_text(&ctx, Position::new("body", 5), "!", FormatPolicy::Inherit)
        .unwrap();
    doc
}

#[test]
fn faults_after_planning_refuse_the_check_and_the_save_alike() {
    let whole = format!("Unsupported(WholePart {{ part: {PART:?} }})");
    let header = "Unsupported(Part { part: \"word/header1.xml\" })".to_owned();
    let links = format!("Unsupported(Part {{ part: {LINKS:?} }})");
    let invalid = format!("InvalidXml {{ part: {PART:?}");
    for (fault, expected) in [
        (Fault::Stale(PART), &whole),
        (Fault::StaleParagraph, &whole),
        (Fault::Whole, &whole),
        (Fault::Kept(PART), &whole),
        (Fault::Dropped(PART), &whole),
        (Fault::UneditedParagraph, &whole),
        (Fault::Kept("word/header1.xml"), &header),
        (Fault::Dropped("word/header1.xml"), &header),
        (Fault::DanglingLink, &links),
        (Fault::LostLink, &links),
        (Fault::IllegalCharacter, &invalid),
        (Fault::IllegalReference, &invalid),
        (Fault::Unclosed, &invalid),
    ] {
        let doc = edited();
        let options = SessionSaveOptions::default();
        let request = doc.save_docx_request(&options).unwrap();
        assert!(request.is_some());
        assert!(doc.saved_revision_ids.lock().unwrap().is_some());
        assert_fault_refused(&doc, fault, expected);
    }
}

/// `fault` refuses the check and the save alike and leaves the session able to save.
fn assert_fault_refused(doc: &EditingDoc, fault: Fault, expected: &str) {
    let options = SessionSaveOptions::default();
    let numbered = doc.saved_revision_ids.lock().unwrap().clone();
    let (state, version) = (doc.encode_state_as_update_v1(), doc.version());

    FAULT.set(Some(fault));
    let checked = format!("{:?}", doc.check_save(&options).unwrap_err());
    let saved = format!("{:?}", doc.save_docx_with_options(&options).unwrap_err());
    FAULT.set(None);

    assert!(checked.starts_with(expected), "{fault:?}: {checked}");
    assert_eq!(checked, saved, "{fault:?}");
    assert_eq!(*doc.saved_revision_ids.lock().unwrap(), numbered);
    assert_eq!(doc.encode_state_as_update_v1(), state);
    assert_eq!(doc.version(), version);
    doc.check_save(&options).unwrap();
    assert_eq!(*doc.saved_revision_ids.lock().unwrap(), numbered);
    doc.save_docx_with_options(&options).unwrap();
}

#[test]
fn faults_in_written_definitions_refuse_the_check_and_the_save_alike() {
    const NUMBERING: &str = "word/numbering.xml";
    const STYLES_PART: &str = "word/styles.xml";
    let held = format!(
        r#"<w:numbering {}><w:abstractNum w:abstractNumId="3"/><w:num w:numId="4"><w:abstractNumId w:val="3"/></w:num></w:numbering>"#,
        namespaces()
    );
    let package = |numbering: bool| {
        let package = Package::new(&para("1A000001", &run("Alpha"))).styles(STYLES);
        if numbering {
            package.numbering(&held).bytes()
        } else {
            package.bytes()
        }
    };
    let lists = "Unsupported(CreatedLists)".to_owned();
    let languages = "Unsupported(StyleLanguages)".to_owned();
    let replace = Fault::ReplaceIn;
    for (numbering, fault, expected) in [
        (false, Fault::Stale(STYLES_PART), &languages),
        (false, replace(STYLES_PART, "sv-SE", "sv-FI"), &languages),
        (false, Fault::Stale(NUMBERING), &refusing(LINKS)),
        (false, Fault::Stale(LINKS), &lists),
        (false, Fault::Stale(CONTENT_TYPES_PART), &lists),
        (
            false,
            replace(LINKS, "numbering.xml", "lists.xml"),
            &refusing(LINKS),
        ),
        (
            false,
            replace(LINKS, "relationships/numbering", "relationships/other"),
            &lists,
        ),
        (
            false,
            replace(CONTENT_TYPES_PART, "numbering+xml", "other+xml"),
            &lists,
        ),
        (false, replace(NUMBERING, "bullet", "decimal"), &lists),
        (true, Fault::Stale(NUMBERING), &lists),
        (
            true,
            replace(NUMBERING, "betteroffice-list:", "other:"),
            &lists,
        ),
        (
            true,
            replace(NUMBERING, r#"w:numId="4""#, r#"w:numId="8""#),
            &lists,
        ),
    ] {
        let doc = open(&package(numbering));
        let attrs = doc
            .ensure_list_definition(&ctx(), "body", "1A000001", crate::ListKind::Bullet)
            .unwrap();
        for (key, value) in attrs {
            doc.set_paragraph_attr("1A000001", key, value).unwrap();
        }
        doc.set_style_language(&ctx(), None, r#"{"lang":"sv-SE"}"#)
            .unwrap();
        assert_fault_refused(&doc, fault, expected);
    }
}

/// A header two relationships share, a footer and two footnotes after a separator.
fn stories() -> Vec<u8> {
    let ns = namespaces();
    let note = |id: &str, key: &str, text: &str| {
        let mark = "<w:r><w:footnoteRef/></w:r>";
        let paragraph = para(key, &format!("{mark}{}", run(text)));
        format!(r#"<w:footnote w:id="{id}">{paragraph}</w:footnote>"#)
    };
    let reference = |id: &str| format!(r#"<w:r><w:footnoteReference w:id="{id}"/></w:r>"#);
    let body = format!(
        concat!(
            "{}{}{}",
            r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>"#,
            r#"<w:headerReference w:type="first" r:id="rIdFirst"/>"#,
            r#"<w:footerReference w:type="default" r:id="rIdFooter"/><w:titlePg/></w:sectPr>"#,
        ),
        para("1A000001", &run("Alpha")),
        para("1A000002", &format!("{}{}", run("One"), reference("1"))),
        para("1A000003", &format!("{}{}", run("Two"), reference("2"))),
    );
    let header = format!(
        "<w:hdr {ns}>{}{}</w:hdr>",
        para("1A000011", &run("Band")),
        para("1A000012", &image("rIdLogo", "Logo")),
    );
    let footer = format!("<w:ftr {ns}>{}</w:ftr>", para("1A000021", &run("Foot")));
    let notes = format!(
        concat!(
            r#"<w:footnotes {}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/>"#,
            "</w:r></w:p></w:footnote>{}{}</w:footnotes>",
        ),
        ns,
        note("1", "1A000031", "First"),
        note("2", "1A000032", "Second"),
    );
    Package::new(&body)
        .styles(STYLES)
        .part("header1.xml", "rIdHeader", "header", "header", &header)
        .rel("rIdFirst", "header", "header1.xml")
        .part_rel("header1.xml", "rIdLogo", "image", "media/image1.png")
        .part("footer1.xml", "rIdFooter", "footer", "footer", &footer)
        .part(
            "footnotes.xml",
            "rIdNotes",
            "footnotes",
            "footnotes",
            &notes,
        )
        .bytes()
}

fn type_in(doc: &EditingDoc, story: &str, index: u32, text: &str) {
    let at = Position::new(story, index);
    doc.insert_text(&ctx(), at, text, FormatPolicy::Inherit)
        .unwrap();
}

fn texts(doc: &EditingDoc, story: &str) -> Vec<String> {
    let paragraphs = doc.paragraphs(story).unwrap();
    paragraphs.into_iter().map(|p| p.text).collect()
}

/// Refuses as an edit to `part`.
fn refusing(part: &str) -> String {
    format!("Unsupported(Part {{ part: {part:?} }})")
}

#[test]
fn faults_in_an_edited_header_or_note_refuse_the_check_and_the_save_alike() {
    let invalid = |part: &str| format!("InvalidXml {{ part: {part:?}");
    let replace = Fault::ReplaceIn;
    for (fault, expected) in [
        (Fault::Stale(HEADER), refusing(HEADER)),
        (Fault::Kept(HEADER), refusing(HEADER)),
        (replace(HEADER, "Band!", "Band?"), refusing(HEADER)),
        (replace(HEADER, "Logo", "Other"), refusing(HEADER)),
        (replace(HEADER, "Band!", "Band!\u{1}"), invalid(HEADER)),
        (replace(HEADER, "Band!</w:t>", "Band!"), invalid(HEADER)),
        (
            replace(HEADER_LINKS, "image1.png", "image2.png"),
            refusing(HEADER_LINKS),
        ),
        (Fault::Stale(NOTES), refusing(NOTES)),
        (replace(NOTES, "Second!", "Second?"), refusing(NOTES)),
        (replace(NOTES, "First", "Fist"), refusing(NOTES)),
        (
            replace(NOTES, r#"w:id="1""#, r#"w:id="7""#),
            refusing(NOTES),
        ),
        (
            replace(NOTES, "<w:separator/>", "<w:continuationSeparator/>"),
            refusing(NOTES),
        ),
        (
            replace(
                NOTES,
                r#"1A000032"><w:r><w:footnoteRef/>"#,
                r#"1A000032"><w:r>"#,
            ),
            refusing(NOTES),
        ),
        (replace(NOTES, "Second!", "Second!&#1;"), invalid(NOTES)),
        (replace(FOOTER, "Foot", "Fool"), refusing(FOOTER)),
    ] {
        let doc = open(&stories());
        type_in(&doc, BODY_STORY, 5, "!");
        type_in(&doc, "hf:rIdHeader", 4, "!");
        type_in(&doc, "fn:2", 6, "!");
        let request = doc.save_docx_request(&SessionSaveOptions::default());
        assert_eq!(format!("{:?}", request.unwrap_err()), refusing(HEADER));
        assert_fault_refused(&doc, fault, &expected);
    }
}

#[test]
fn a_shared_header_saves_one_edited_view_and_refuses_two() {
    let source = stories();
    for (edited, other) in [
        ("hf:rIdHeader", "hf:rIdFirst"),
        ("hf:rIdFirst", "hf:rIdHeader"),
    ] {
        let doc = open(&source);
        type_in(&doc, edited, 4, "!");
        let saved = open(&assert_checked_as_saved(
            &doc,
            &SessionSaveOptions::default(),
        ));
        for view in [edited, other] {
            assert_eq!(texts(&saved, view), texts(&doc, edited), "{view}");
        }
        assert_eq!(texts(&saved, BODY_STORY), texts(&doc, BODY_STORY));

        type_in(&doc, other, 4, "?");
        for result in [
            doc.check_save(&SessionSaveOptions::default()).map(|_| ()),
            doc.save_docx().map(|_| ()),
        ] {
            assert_eq!(format!("{:?}", result.unwrap_err()), refusing(HEADER));
        }
    }
}

#[test]
fn a_split_note_and_header_are_adopted_as_the_saved_package_reads() {
    let source = stories();
    let doc = open(&source);
    for (story, index) in [("fn:1", 3), ("hf:rIdHeader", 2)] {
        doc.split_paragraph(&ctx(), Position::new(story, index), None)
            .unwrap();
    }
    let options = SessionSaveOptions::default();
    let prepared = doc.prepare_document_save(&options).unwrap().unwrap();
    assert!(prepared.check.edits_header_footer("rIdFirst"));
    assert!(!prepared.check.edits_header_footer("rIdFooter"));
    assert!(prepared.check.edits_notes(true) && !prepared.check.edits_notes(false));
    let mut request = prepared.request.clone();
    let parts = ooxml_opc::unzip_parts(&source).unwrap();
    let limits = ParseLimits::default();
    let written = doc
        .write_prepared_save(prepared.request, prepared.check, &parts, &limits)
        .unwrap();
    written.adopt_stories(&mut request);

    let read = |content: &[BlockContent]| -> Vec<(Option<u32>, String)> {
        let paragraphs = content.iter().filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) => Some(paragraph),
            _ => None,
        });
        paragraphs
            .map(|paragraph| (paragraph.source_ordinal, get_paragraph_text(paragraph)))
            .collect()
    };
    let [(_, shared), (_, first)] = request.header_entries.as_slice() else {
        panic!("{:?}", request.header_entries);
    };
    assert_eq!(read(&shared.content), read(&first.content));
    let kept: Vec<_> = read(&shared.content).iter().map(|(at, _)| *at).collect();
    assert_eq!(kept.iter().flatten().collect::<Vec<_>>(), [&0, &1]);
    assert_eq!(kept.len(), 3);
    let notes: Vec<_> = request
        .footnotes
        .iter()
        .map(|note| read(&note.content))
        .collect();
    assert_eq!(notes[0].len(), 2);
    let marks = |block: &BlockContent| {
        let BlockContent::Paragraph(paragraph) = block else {
            panic!("{block:?}");
        };
        let runs = paragraph
            .content
            .iter()
            .filter_map(|content| match content {
                ParagraphContent::Inline(InlineNode::Run(run)) => Some(&run.content),
                _ => None,
            });
        runs.flatten()
            .filter(|content| matches!(content, RunContent::FootnoteRefMark))
            .count()
    };
    let marked: Vec<_> = request.footnotes[0].content.iter().map(marks).collect();
    assert_eq!(marked, [1, 0]);
    assert_eq!(notes[1], [(Some(2), "Second".to_owned())]);

    let saved = open(&doc.save_docx().unwrap().bytes);
    for story in [BODY_STORY, "hf:rIdHeader", "hf:rIdFooter", "fn:1", "fn:2"] {
        assert_eq!(texts(&saved, story), texts(&doc, story), "{story}");
    }
}

#[test]
fn a_write_reads_back_wherever_its_paragraphs_land() {
    let ctx = EditCtx::local("Editor", "2026-01-01T00:00:00Z");
    let doc = open(&source());
    let at = |index| Position::new("body", index);
    doc.split_paragraph(&ctx, at(2), None).unwrap();
    doc.insert_text(&ctx, at(0), "New ", FormatPolicy::Inherit)
        .unwrap();
    doc.insert_text(&ctx.clone().suggesting(), at(4), "s", FormatPolicy::Inherit)
        .unwrap();
    doc.delete_range(&ctx, StoryRange::new("body", 9, 10))
        .unwrap();
    let options = SessionSaveOptions::default();
    let report = doc.check_save(&options).unwrap();
    let saved = doc.save_docx().unwrap();
    assert_eq!(report.changed_parts, saved.report.changed_parts);
    let texts = |doc: &EditingDoc| -> Vec<String> {
        let paragraphs = doc.paragraphs("body").unwrap();
        paragraphs.into_iter().map(|p| p.text).collect()
    };
    assert_eq!(texts(&open(&saved.bytes)), texts(&doc));
}

/// The check reports what the save does, and only the save touches the session.
fn assert_checked_as_saved(doc: &EditingDoc, options: &SessionSaveOptions) -> Vec<u8> {
    let (state, version) = (doc.encode_state_as_update_v1(), doc.version());
    let report = doc.check_save(options).unwrap();
    assert_eq!(doc.encode_state_as_update_v1(), state);
    assert_eq!(doc.version(), version);
    let saved = doc.save_docx_with_options(options).unwrap();
    assert_eq!(format!("{report:?}"), format!("{:?}", saved.report));
    open(&saved.bytes);
    saved.bytes
}

#[test]
fn the_check_covers_bookmark_and_stamp_writes() {
    let marked = format!(
        r#"<w:bookmarkStart w:id="9" w:name="mark"/>{}<w:bookmarkEnd w:id="9"/>"#,
        run("Alpha")
    );
    let doc = open(&Package::new(&para("1A000001", &marked)).bytes());
    let ctx = EditCtx::local("Editor", "2026-01-01T00:00:00Z");
    doc.insert_text(&ctx, Position::new("body", 2), "x", FormatPolicy::Inherit)
        .unwrap();
    assert_checked_as_saved(&doc, &SessionSaveOptions::default());

    let mut parts = Package::new(&para("1A000001", &run("Alpha"))).parts();
    let core =
        format!(r#"<cp:coreProperties xmlns:cp="{CORE_PROPERTIES_NS}"></cp:coreProperties>"#);
    parts.push((CORE_PROPERTIES_PART.to_owned(), core.into_bytes()));
    let doc = open(&ooxml_opc::rezip_parts(&parts).unwrap());
    let stamp = |name: &str| SessionSaveOptions {
        modified_by: Some(name.to_owned()),
        ..Default::default()
    };
    assert_checked_as_saved(&doc, &stamp("Editor"));
    for result in [
        doc.check_save(&stamp("Edi\u{1}tor")).map(|_| ()),
        doc.save_docx_with_options(&stamp("Edi\u{1}tor"))
            .map(|_| ()),
    ] {
        assert!(
            matches!(&result, Err(SessionSaveError::InvalidXml { part, .. })
                if part == CORE_PROPERTIES_PART),
            "{result:?}"
        );
    }
}

const KEY: &str = "1A000001";
const HEADING: &str = concat!(
    r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
    r#"<w:style w:type="paragraph" w:styleId="Head"><w:name w:val="Head"/><w:pPr><w:keepNext/>"#,
    r#"<w:spacing w:before="240"/><w:ind w:left="720"/><w:jc w:val="center"/></w:pPr>"#,
    r#"<w:rPr><w:b/><w:color w:val="112233"/><w:sz w:val="32"/></w:rPr></w:style></w:styles>"#
);

fn ctx() -> EditCtx {
    EditCtx::local("Editor", "2026-01-01T00:00:00Z")
}

fn at(index: u32) -> Position {
    Position::new(BODY_STORY, index)
}

fn heading() -> Vec<u8> {
    let first = format!(r#"<w:pPr><w:pStyle w:val="Head"/></w:pPr>{}"#, run("Alpha"));
    let second = para("1A000002", &run("Beta"));
    Package::new(&format!("{}{second}", para(KEY, &first)))
        .styles(HEADING)
        .bytes()
}

fn fields() -> Vec<u8> {
    let content = concat!(
        r#"<w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE ">"#,
        r#"<w:r><w:t>4</w:t></w:r></w:fldSimple><w:r><w:tab/></w:r><w:r><w:br/></w:r>"#,
    );
    Package::new(&para(KEY, content)).styles(STYLES).bytes()
}

fn toggle(doc: &EditingDoc, start: u32, end: u32, format: SimpleFormat) {
    doc.toggle_format(&ctx(), StoryRange::new(BODY_STORY, start, end), format)
        .unwrap();
}

/// Types `text` at `index` with exactly the run attributes in `attrs`.
fn type_with(doc: &EditingDoc, index: u32, text: &str, attrs: &str) {
    let attrs = serde_json::from_str(attrs).unwrap();
    doc.insert_text(&ctx(), at(index), text, FormatPolicy::Explicit(attrs))
        .unwrap();
}

/// Each fault sits beside a text change that was written, so only the property it damages can
/// give it away.
#[test]
fn a_lost_or_stale_property_beside_a_written_text_change_refuses() {
    type Edit = fn(&EditingDoc);
    type Pairs = &'static [(&'static str, &'static str)];
    let cases: [(&str, Vec<u8>, Edit, Pairs); 14] = [
        (
            "lost bold",
            source(),
            |doc| toggle(doc, 0, 3, SimpleFormat::Bold),
            &[("<w:b/>", "")],
        ),
        (
            "moved bold boundary",
            source(),
            |doc| toggle(doc, 0, 3, SimpleFormat::Bold),
            &[("Alp</w:t>", "Al</w:t>"), ("ha!", "pha!")],
        ),
        (
            "bold the style turns back on",
            heading(),
            |doc| toggle(doc, 0, 3, SimpleFormat::Bold),
            &[(r#"<w:b w:val="0"/>"#, "")],
        ),
        (
            "stale color",
            source(),
            |doc| type_with(doc, 0, "x", r#"{"textColor":{"rgb":"FF0000"}}"#),
            &[("FF0000", "00FF00")],
        ),
        (
            "stale size",
            source(),
            |doc| type_with(doc, 0, "x", r#"{"fontSize":{"size":28}}"#),
            &[(r#""28""#, r#""30""#)],
        ),
        (
            "stale font",
            source(),
            |doc| {
                let fonts = r#"{"fontFamily":{"ascii":"Georgia","hAnsi":"Georgia"}}"#;
                type_with(doc, 0, "x", fonts);
            },
            &[(r#"w:hAnsi="Georgia""#, r#"w:hAnsi="Arial""#)],
        ),
        (
            "stale highlight",
            source(),
            |doc| type_with(doc, 0, "x", r#"{"highlight":"yellow"}"#),
            &[(r#""yellow""#, r#""green""#)],
        ),
        (
            "stale language",
            source(),
            |doc| type_with(doc, 0, "x", r#"{"language":{"latin":"sv-SE"}}"#),
            &[("sv-SE", "en-US")],
        ),
        (
            "stale alignment",
            source(),
            |doc| {
                doc.set_paragraph_attr(KEY, "alignment", Any::from("center"))
                    .unwrap();
            },
            &[(r#""center""#, r#""right""#)],
        ),
        (
            "lost paragraph style",
            heading(),
            |_| {},
            &[(r#"<w:pStyle w:val="Head"/>"#, "")],
        ),
        (
            "stale author",
            source(),
            |doc| {
                doc.insert_text(&ctx().suggesting(), at(0), "x", FormatPolicy::Plain)
                    .unwrap();
            },
            &[(r#"w:author="Editor""#, r#"w:author="Someone""#)],
        ),
        (
            "stale date",
            source(),
            |doc| {
                doc.insert_text(&ctx().suggesting(), at(0), "x", FormatPolicy::Plain)
                    .unwrap();
            },
            &[("2026-01-01T00:00:00Z", "2025-01-01T00:00:00Z")],
        ),
        (
            "stale field code",
            fields(),
            |_| {},
            &[(" PAGE ", " NUMPAGES ")],
        ),
        (
            "stale field result",
            fields(),
            |_| {},
            &[("<w:t>4</w:t>", "<w:t>5</w:t>")],
        ),
    ];
    let options = SessionSaveOptions::default();
    for (name, source, edit, pairs) in cases {
        let doc = open(&source);
        doc.insert_text(&ctx(), at(5), "!", FormatPolicy::Inherit)
            .unwrap();
        edit(&doc);
        doc.check_save(&options)
            .unwrap_or_else(|error| panic!("{name}: {error:?}"));
        FAULT.set(Some(Fault::Replace(pairs)));
        let checked = doc.check_save(&options);
        let saved = doc.save_docx_with_options(&options);
        FAULT.set(None);
        for result in [checked, saved.map(|saved| saved.report)] {
            assert!(
                matches!(&result, Err(SessionSaveError::Unsupported(Unsupported::WholePart { part }))
                    if part == PART),
                "{name}: {result:?}"
            );
        }
    }
}

#[test]
fn what_the_writer_and_parser_spell_differently_still_reads_back() {
    type Edit = fn(&EditingDoc);
    let cases: [(&str, Vec<u8>, Edit); 12] = [
        ("typing in a style", heading(), |doc| {
            doc.insert_text(&ctx(), at(2), "x", FormatPolicy::Inherit)
                .unwrap();
        }),
        ("unformatted typing in a style", heading(), |doc| {
            doc.insert_text(&ctx(), at(2), "x", FormatPolicy::Plain)
                .unwrap();
        }),
        ("turning style bold off", heading(), |doc| {
            toggle(doc, 0, 3, SimpleFormat::Bold);
        }),
        ("overriding a style color", heading(), |doc| {
            type_with(doc, 2, "x", r#"{"textColor":{"rgb":"ff0000"}}"#);
        }),
        ("splitting a styled paragraph", heading(), |doc| {
            doc.split_paragraph(&ctx(), at(2), None).unwrap();
        }),
        ("splitting at the end", heading(), |doc| {
            doc.split_paragraph(&ctx(), at(5), None).unwrap();
            doc.insert_text(&ctx(), at(6), "New", FormatPolicy::Inherit)
                .unwrap();
        }),
        ("a fractional size", source(), |doc| {
            type_with(doc, 2, "x", r#"{"fontSize":{"size":22.6}}"#);
        }),
        ("an unnamed highlight", source(), |doc| {
            type_with(doc, 2, "x", r##"{"highlight":"#abc123"}"##);
        }),
        ("one font slot", source(), |doc| {
            type_with(doc, 2, "x", r#"{"fontFamily":{"ascii":"Georgia"}}"#);
        }),
        ("a symbol", source(), |doc| {
            let fonts = r#"{"fontFamily":{"ascii":"Symbol","hAnsi":"Symbol"}}"#;
            type_with(doc, 2, "a\u{f0b7}b", fonts);
        }),
        ("special hyphens", source(), |doc| {
            doc.insert_text(&ctx(), at(2), "\u{ad}\u{2011}", FormatPolicy::Inherit)
                .unwrap();
        }),
        ("typing beside a field, tab and break", fields(), |doc| {
            doc.insert_text(&ctx(), at(0), "On ", FormatPolicy::Inherit)
                .unwrap();
        }),
    ];
    for (name, source, edit) in cases {
        let doc = open(&source);
        edit(&doc);
        doc.check_save(&SessionSaveOptions::default())
            .unwrap_or_else(|error| panic!("{name}: {error:?}"));
    }
}

/// Whether the first body paragraph of `parts` reads back as `live` holds it.
fn reads_as(live: &EditingDoc, parts: &Parts) -> bool {
    let blocks = read_written_body(parts, &ParseLimits::default()).unwrap();
    let paragraph = Arc::clone(source_paragraph(&blocks, 0).unwrap());
    let reopened = live
        .seeded_with(&[(KEY.to_owned(), Arc::clone(&paragraph))])
        .unwrap();
    let live_segments = live.paragraph_segments(BODY_STORY, KEY).unwrap().unwrap();
    let saved_segments = reopened.story_segments(KEY).unwrap();
    Comparison::new(live)
        .same_paragraph(&live_segments, &saved_segments, &paragraph, None)
        .unwrap()
}

/// `parts` with the first `from` in `part` replaced.
fn damaged(parts: &Parts, part: &str, from: &[u8], to: &[u8]) -> Parts {
    let mut parts = parts.clone();
    let (_, bytes) = parts.iter_mut().find(|(path, _)| path == part).unwrap();
    let start = memchr::memmem::find(bytes, from).unwrap();
    drop(bytes.splice(start..start + from.len(), to.iter().copied()));
    parts
}

/// The native projection refuses to rewrite links and pictures, so these compare a session with
/// saved parts directly.
#[test]
fn links_and_pictures_compare_by_what_they_point_at() {
    let link = concat!(
        r#"<w:hyperlink r:id="rIdLink" w:tooltip="Visit"><w:r><w:t>one</w:t></w:r></w:hyperlink>"#,
        r#"<w:hyperlink w:anchor="here"><w:r><w:t>two</w:t></w:r></w:hyperlink>"#,
    );
    let external = concat!(
        r#"<Relationship Id="rIdLink" "#,
        r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" "#,
        r#"Target="https://example.com/a" TargetMode="External"/></Relationships>"#,
    );
    let parts = damaged(
        &Package::new(&para(KEY, link)).parts(),
        LINKS,
        b"</Relationships>",
        external.as_bytes(),
    );
    let live = open(&ooxml_opc::rezip_parts(&parts).unwrap());
    assert!(reads_as(&live, &parts));
    for (part, from, to) in [
        (LINKS, "example.com/a", "example.com/b"),
        (PART, "Visit", "Leave"),
        (PART, "here", "there"),
        (PART, r#" w:anchor="here""#, ""),
    ] {
        let saved = damaged(&parts, part, from.as_bytes(), to.as_bytes());
        assert!(!reads_as(&live, &saved), "{from}");
    }

    let picture = format!("{}{}", run("Logo "), image("rIdImage", "Logo"));
    let parts = Package::new(&para(KEY, &picture))
        .rel("rIdImage", "image", "media/image1.png")
        .parts();
    let live = open(&ooxml_opc::rezip_parts(&parts).unwrap());
    assert!(reads_as(&live, &parts));
    let media = "word/media/image1.png";
    for (part, from, to) in [
        (media, &[0u8, 0, 0, 0][..], &[0u8, 0, 0, 1][..]),
        (PART, &b"914400"[..], &b"900000"[..]),
        (PART, &br#"descr="Logo""#[..], &br#"descr="Other""#[..]),
    ] {
        let saved = damaged(&parts, part, from, to);
        assert!(!reads_as(&live, &saved), "{from:?}");
    }
}

fn cell_package(content: &str) -> Vec<u8> {
    let body = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}"#,
        para(KEY, content),
        para("1A000002", &run("After"))
    );
    Package::new(&body).styles(STYLES).bytes()
}

/// Saves `doc` over `source` as the document API does: once as written, then once with each of
/// `faults`, which must refuse.
fn assert_document_write_detects(
    doc: &EditingDoc,
    source: &[u8],
    faults: &[&'static [(&'static str, &'static str)]],
) {
    let options = SessionSaveOptions::default();
    let write = |fault| {
        let prepared = doc.prepare_document_save(&options).unwrap().unwrap();
        let parts = ooxml_opc::unzip_parts(source).unwrap();
        FAULT.set(fault);
        let limits = ParseLimits::default();
        let written = doc.write_prepared_save(prepared.request, prepared.check, &parts, &limits);
        FAULT.set(None);
        written.map(|written| written.report)
    };
    write(None).unwrap();
    for &pairs in faults {
        let result = write(Some(Fault::Replace(pairs)));
        assert!(
            matches!(&result, Err(SessionSaveError::Unsupported(Unsupported::WholePart { part }))
                if part == PART),
            "{pairs:?}: {result:?}"
        );
    }
}

#[test]
fn typing_in_a_table_cell_reads_back_through_the_document_write() {
    let source = cell_package(
        "<w:pPr><w:jc w:val=\"center\"/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>Cell</w:t></w:r>",
    );
    let doc = open(&source);
    let end = Position::new("body:t0:r0c0", 4);
    doc.insert_text(&ctx(), end, "s", FormatPolicy::Inherit)
        .unwrap();
    assert_document_write_detects(
        &doc,
        &source,
        &[
            &[("Cells", "Cellz")],
            &[("<w:i/>", "")],
            &[(r#""center""#, r#""right""#)],
        ],
    );
}

/// A run without text gives typed text no formatting, so the write must not either.
#[test]
fn typing_into_a_textless_formatted_cell_run_reads_back_unformatted() {
    for empty in ["<w:t/>", ""] {
        let source = cell_package(&format!("<w:r><w:rPr><w:b/></w:rPr>{empty}</w:r>"));
        let doc = open(&source);
        let start = Position::new("body:t0:r0c0", 0);
        doc.insert_text(&ctx(), start, "Answer", FormatPolicy::Inherit)
            .unwrap();
        assert_document_write_detects(
            &doc,
            &source,
            &[
                &[("Answer", "Answers")],
                &[("<w:r><w:t>Answer", "<w:r><w:rPr><w:b/></w:rPr><w:t>Answer")],
            ],
        );
    }
}

#[test]
fn a_formatted_cell_edit_reads_back_through_the_document_write() {
    let source = cell_package(concat!(
        "<w:r><w:rPr><w:i/></w:rPr><w:t>Cell</w:t></w:r>",
        "<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t>tail</w:t></w:r>",
    ));
    let doc = open(&source);
    let end = Position::new("body:t0:r0c0", 8);
    doc.insert_text(&ctx(), end, "s", FormatPolicy::Inherit)
        .unwrap();
    assert_document_write_detects(
        &doc,
        &source,
        &[
            &[("tails", "tailz")],
            &[("<w:i/>", "")],
            &[("<w:b/>", "")],
            &[(
                "</w:r></w:p>",
                "</w:r><w:r><w:br w:type=\"page\"/></w:r></w:p>",
            )],
        ],
    );
}

/// One of several equal properties the model lacks is lost, changed or moved to other text.
#[test]
fn a_cell_edit_detects_each_unread_property() {
    let source = cell_package(concat!(
        r#"<w:pPr><w:textAlignment w:val="center"/><w:rPr><w:specVanish/></w:rPr></w:pPr>"#,
        r#"<w:r><w:rPr><w:noProof/></w:rPr><w:t>One</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> and </w:t></w:r>"#,
        r#"<w:r><w:rPr><w:noProof/><w:bdr w:val="single" w:sz="4"/></w:rPr><w:t>two</w:t></w:r>"#,
    ));
    let doc = open(&source);
    let middle = Position::new("body:t0:r0c0", 5);
    doc.insert_text(&ctx(), middle, "x", FormatPolicy::Inherit)
        .unwrap();
    assert_document_write_detects(
        &doc,
        &source,
        &[
            &[("<w:noProof/>", "")],
            &[("<w:noProof/><w:bdr", "<w:bdr")],
            &[(r#"w:sz="4"/>"#, r#"w:sz="8"/>"#)],
            &[
                (r#"<w:bdr w:val="single" w:sz="4"/>"#, ""),
                ("<w:i/>", r#"<w:i/><w:bdr w:val="single" w:sz="4"/>"#),
            ],
            &[("<w:specVanish/>", "")],
            &[
                ("<w:specVanish/>", ""),
                ("<w:noProof/>", "<w:noProof/><w:specVanish/>"),
            ],
            &[(
                r#"<w:textAlignment w:val="center"/>"#,
                r#"<w:textAlignment w:val="top"/>"#,
            )],
        ],
    );
}

/// A paragraph of one run keeps its source patch; written from the model instead, it would lose
/// what the model lacks while reading back the same.
#[test]
fn a_single_run_cell_edit_detects_a_fallback_to_the_model() {
    let source = cell_package(concat!(
        r#"<w:pPr><w:framePr w:w="1000"/><w:rPr><w:specVanish/></w:rPr></w:pPr>"#,
        "<w:r><w:rPr><w:noProof/></w:rPr><w:t>Cell</w:t></w:r>",
    ));
    let doc = open(&source);
    let end = Position::new("body:t0:r0c0", 4);
    doc.insert_text(&ctx(), end, "s", FormatPolicy::Inherit)
        .unwrap();
    assert_document_write_detects(
        &doc,
        &source,
        &[
            &[(r#"<w:framePr w:w="1000"/>"#, "")],
            &[(r#"w:w="1000""#, r#"w:w="2000""#)],
            &[("<w:specVanish/>", "")],
            &[("<w:noProof/>", "")],
        ],
    );
}
