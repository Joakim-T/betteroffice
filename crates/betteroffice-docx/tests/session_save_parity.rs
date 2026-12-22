//! One update saved by an editing session and by `Document`: the same parts or the same refusal.

use std::collections::{BTreeMap, BTreeSet};

use betteroffice_docx::{
    Document, EditCtx, EditRequest, Error, FormatPolicy, Paragraph, SaveOptions, SessionSaveError,
    StoryRange, Unsupported, get_paragraph_text,
};
use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::SessionSaveOptions;
use docx_edit::{EditingDoc, Position, UndoSession, seed_from_docx_with_generation};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
);
const MAIN: &str = "word/document.xml";
const CORE: &str = "docProps/core.xml";
const PLAIN: &str = "1A000001";
const ENCLOSED: &str = "1A000002";
const COLLAPSED: &str = "1A000003";
const SECTION_END: &str = "1A000004";
const CELL: &str = "1A000005";
const CONTROL: &str = "1A000006";
const HEADER: &str = "1A000009";
const FIRST: &str = "1A00000C";
const EVEN: &str = "1A00000D";
const FOOTER: &str = "1A00000F";
const FOOT_ONE: &str = "1A000021";
const FOOT_TWO: &str = "1A000022";
const FOOT_MIDDLE: &str = "1A000023";
const FOOT_TAIL: &str = "1A000024";
const END_ONE: &str = "1A000025";
const HEADER_PART: &str = "word/header1.xml";
const FIRST_PART: &str = "word/header2.xml";
const EVEN_PART: &str = "word/header3.xml";
const FOOTER_PART: &str = "word/footer1.xml";
const FOOTNOTES: &str = "word/footnotes.xml";
const ENDNOTES: &str = "word/endnotes.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
/// The id of a source insertion in the header for even pages.
const SOURCE_REVISION: u32 = 41;
const REPLICA: u64 = 7;
const PEER: u64 = 9;

fn paragraph(id: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}" w14:textId="77777777">{content}</w:p>"#)
}

fn run(text: &str) -> String {
    format!(r#"<w:r w:rsidR="00001234"><w:t>{text}</w:t></w:r>"#)
}

/// A bookmark around one paragraph's text and one collapsed before another's.
fn bookmarked() -> Vec<u8> {
    let start = |id: u32| format!(r#"<w:bookmarkStart w:id="{id}" w:name="mark{id}"/>"#);
    let end = |id: u32| format!(r#"<w:bookmarkEnd w:id="{id}"/>"#);
    package(&[
        paragraph(PLAIN, &run("Plain")),
        paragraph(ENCLOSED, &[start(1), run("Enclosed"), end(1)].concat()),
        paragraph(COLLAPSED, &[start(2), end(2), run("Collapsed")].concat()),
        paragraph("1A000007", &run("&#x4B;ept")),
    ])
}

/// A section end, a table cell and a content control.
fn structured() -> Vec<u8> {
    let section = r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="15840" w:h="12240"/></w:sectPr></w:pPr>"#;
    package(&[
        paragraph(PLAIN, &run("Plain")),
        paragraph(SECTION_END, &format!("{section}{}", run("Section"))),
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
            paragraph(CELL, &run("Cell"))
        ),
        format!(
            r#"<w:sdt><w:sdtPr><w:id w:val="20"/><w:text/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
            paragraph(CONTROL, &run("Control"))
        ),
        paragraph("1A000007", &run("&#x4B;ept")),
    ])
}

fn package(blocks: &[String]) -> Vec<u8> {
    let body = blocks.concat();
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#.to_owned(),
        ),
        (
            MAIN,
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(r#"<w:hdr {NS}>{}</w:hdr>"#, paragraph(HEADER, &run("Header"))),
        ),
        (
            CORE,
            r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"></cp:coreProperties>"#.to_owned(),
        ),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

/// Two sections sharing a header with a picture and a page field, headers for first and even
/// pages, a footer, and notes beside their separators.
fn furnished() -> Vec<u8> {
    let reference = |kind: &str, variant: &str, id: &str| {
        format!(r#"<w:{kind}Reference w:type="{variant}" r:id="{id}"/>"#)
    };
    let section = format!(
        "<w:pPr><w:sectPr>{}{}{}{}<w:titlePg/></w:sectPr></w:pPr>",
        reference("header", "default", "rIdHeader"),
        reference("header", "first", "rIdFirst"),
        reference("header", "even", "rIdEven"),
        reference("footer", "default", "rIdFooter"),
    );
    let noted = r#"<w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:footnoteReference w:id="3"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r>"#;
    let mut parts = parts(&package(&[
        paragraph(PLAIN, &run("Plain")),
        paragraph("1A000010", &format!("{}{noted}", run("Noted"))),
        paragraph(SECTION_END, &format!("{section}{}", run("Section"))),
        paragraph("1A000007", &run("&#x4B;ept")),
    ]));

    let field = r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let picture = r#"<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="457200"/><wp:docPr id="9" name="logo" descr="Logo"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
    let inserted = format!(
        r#"<w:ins w:id="{SOURCE_REVISION}" w:author="Source" w:date="2025-01-01T00:00:00Z">{}</w:ins>"#,
        run("added")
    );
    let notes = |kind: &str, notes: &[(u32, String)]| {
        let separators = [("separator", -1), ("continuationSeparator", 0)].map(|(name, id)| {
            format!(r#"<w:{kind} w:type="{name}" w:id="{id}"><w:p><w:r><w:{name}/></w:r></w:p></w:{kind}>"#)
        });
        let notes: String = notes
            .iter()
            .map(|(id, content)| format!(r#"<w:{kind} w:id="{id}">{content}</w:{kind}>"#))
            .collect();
        format!("<w:{kind}s {NS}>{}{notes}</w:{kind}s>", separators.concat())
    };
    let marked = |kind: &str, text: &str| {
        format!(
            r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:{kind}Ref/></w:r>{}"#,
            run(text)
        )
    };
    let story =
        |root: &str, content: &[String]| format!("<w:{root} {NS}>{}</w:{root}>", content.concat());
    let header = [
        paragraph(HEADER, &run("Header")),
        paragraph("1A00000A", picture),
        paragraph("1A00000B", field),
    ];
    let even = [
        paragraph(EVEN, &run("Even")),
        paragraph("1A00000E", &inserted),
    ];
    let footer = [
        paragraph(FOOTER, &run("Footer")),
        paragraph("1A000020", field),
    ];
    let footnotes = [
        (2, paragraph(FOOT_ONE, &marked("footnote", "Foot one"))),
        (
            3,
            [
                paragraph(FOOT_TWO, &marked("footnote", "Foot two")),
                paragraph(FOOT_MIDDLE, &run("Middle")),
                paragraph(FOOT_TAIL, &run("Tail")),
            ]
            .concat(),
        ),
    ];
    let endnotes = [(2, paragraph(END_ONE, &marked("endnote", "End one")))];
    let mut types = r#"<Default Extension="png" ContentType="image/png"/>"#.to_owned();
    let mut links = String::new();
    for (part, id, kind, xml) in [
        (HEADER_PART, "", "header", story("hdr", &header)),
        (
            FIRST_PART,
            "rIdFirst",
            "header",
            story("hdr", &[paragraph(FIRST, &run("First"))]),
        ),
        (EVEN_PART, "rIdEven", "header", story("hdr", &even)),
        (FOOTER_PART, "rIdFooter", "footer", story("ftr", &footer)),
        (
            FOOTNOTES,
            "rIdFootnotes",
            "footnotes",
            notes("footnote", &footnotes),
        ),
        (
            ENDNOTES,
            "rIdEndnotes",
            "endnotes",
            notes("endnote", &endnotes),
        ),
    ] {
        parts.insert(part.to_owned(), xml.into_bytes());
        if !id.is_empty() {
            let target = part.trim_start_matches("word/");
            types.push_str(&format!(r#"<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#));
            links.push_str(&format!(r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#));
        }
    }
    parts.insert(
        "word/_rels/header1.xml.rels".to_owned(),
        br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>"#.to_vec(),
    );
    parts.insert(
        "word/media/image1.png".to_owned(),
        vec![137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 0],
    );
    rewrite(&mut parts, TYPES, "</Types>", &format!("{types}</Types>"));
    let end = "</Relationships>";
    rewrite(&mut parts, RELS, end, &format!("{links}{end}"));
    zip(parts)
}

/// [`furnished`] with the last section naming the shared header by a relationship of its own,
/// so a session holds a story for each.
fn aliased() -> Vec<u8> {
    let mut parts = parts(&furnished());
    let last = r#"r:id="rIdHeader"/><w:pgSz"#;
    rewrite(
        &mut parts,
        MAIN,
        last,
        &last.replace("rIdHeader", "rIdAlias"),
    );
    let end = "</Relationships>";
    let alias = r#"<Relationship Id="rIdAlias" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>"#;
    rewrite(&mut parts, RELS, end, &format!("{alias}{end}"));
    zip(parts)
}

/// Replaces the one occurrence of `from` in `part`.
fn rewrite(parts: &mut BTreeMap<String, Vec<u8>>, part: &str, from: &str, to: &str) {
    let bytes = parts.get_mut(part).unwrap();
    let xml = std::str::from_utf8(bytes).unwrap();
    assert_eq!(xml.matches(from).count(), 1, "{from} in {part}: {xml}");
    *bytes = xml.replace(from, to).into_bytes();
}

fn zip(parts: BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

/// An editing session that joins `source` as `Document::open_collaborative` does.
fn session(source: &[u8], client_id: u64) -> EditingDoc {
    let generation = format!("{:x}", Sha256::digest(source));
    let hash = u64::from_str_radix(&generation[..16], 16).unwrap() & ((1 << 49) - 1);
    let seeded = EditingDoc::new(((1 << 53) - (1 << 49)) | hash.max(1));
    seed_from_docx_with_generation(&seeded, source, &generation[..32]).unwrap();
    let joined = EditingDoc::new(client_id);
    joined
        .join_seeded(&seeded, source.to_vec().into(), client_id)
        .unwrap();
    joined
}

/// An editing session that opens `source` as `Document::open` does, sharing it with no one.
fn standalone(source: &[u8]) -> EditingDoc {
    let generation = format!("{:x}", Sha256::digest(source));
    let doc = EditingDoc::new(1);
    seed_from_docx_with_generation(&doc, source, &generation[..32]).unwrap();
    doc
}

fn request(version: &str, steps: &Value) -> EditRequest {
    let request = json!({ "expectVersion": version, "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn insert_step(id: &str, at: &str) -> Value {
    json!({
        "op": "insertText",
        "target": { "kind": "paragraph", "story": "body", "paraId": id },
        "at": at,
        "text": "x",
    })
}

fn apply_steps(doc: &EditingDoc, steps: &Value) {
    let request = request(doc.version().as_str(), steps);
    let applied = doc.apply_edits(&request, &UndoSession::new());
    assert!(applied.unwrap().unwrap().applied);
}

fn local() -> EditCtx {
    EditCtx::local("Editor", "2026-01-01T00:00:00Z")
}

fn mark(doc: &EditingDoc, id: &str) -> Position {
    doc.paragraph_mark_position(id).unwrap()
}

/// Types `text` `back` units before the end of paragraph `id`.
fn type_with(doc: &EditingDoc, ctx: &EditCtx, id: &str, back: u32, text: &str) {
    let mut at = mark(doc, id);
    at.index -= back;
    doc.insert_text(ctx, at, text, FormatPolicy::Inherit)
        .unwrap();
}

fn type_text(doc: &EditingDoc, id: &str, back: u32, text: &str) {
    type_with(doc, &local(), id, back, text);
}

/// Types `text` `back` units before the end of the first paragraph of `story`.
fn type_in_story(doc: &EditingDoc, story: &str, back: u32, text: &str) {
    let first = doc.paragraphs(story).unwrap().remove(0);
    let at = Position::new(story, first.text.encode_utf16().count() as u32 - back);
    doc.insert_text(&local(), at, text, FormatPolicy::Inherit)
        .unwrap();
}

/// Deletes the last `len` units of paragraph `id`.
fn delete_tail(doc: &EditingDoc, id: &str, len: u32) {
    let end = mark(doc, id);
    let range = StoryRange::new(end.story, end.index - len, end.index);
    doc.delete_range(&local(), range).unwrap();
}

fn update(peer: &EditingDoc, edit: impl FnOnce(&EditingDoc)) -> Vec<u8> {
    let before = peer.encode_state_vector_v1();
    edit(peer);
    peer.encode_diff_v1(&before).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn part_xml(bytes: &[u8], part: &str) -> String {
    String::from_utf8(parts(bytes).remove(part).unwrap()).unwrap()
}

fn main_xml(bytes: &[u8]) -> String {
    part_xml(bytes, MAIN)
}

/// Asserts that `saved` holds the parts of `source` with only `changes` made.
fn assert_only_changed(source: &[u8], saved: &[u8], changes: &[Change], label: &str) {
    let mut expected = parts(source);
    for (part, from, to) in changes {
        rewrite(&mut expected, part, from, to);
    }
    let mut saved = parts(saved);
    for (part, bytes) in expected {
        let written = saved.remove(&part);
        let written = written.as_deref().map(String::from_utf8_lossy);
        assert_eq!(
            written,
            Some(String::from_utf8_lossy(&bytes)),
            "{label}: {part}"
        );
    }
    assert!(saved.is_empty(), "{label}: {:?}", saved.keys());
}

fn assert_model_is_saved(document: &Document, saved: &[u8]) {
    let reopened = Document::open(saved).unwrap();
    let read = |document: &Document| -> Vec<_> {
        let held = |paragraph: &Paragraph| {
            (
                paragraph.para_id.clone(),
                get_paragraph_text(paragraph),
                paragraph.content.clone(),
                paragraph.section_properties.clone(),
            )
        };
        document.paragraphs().into_iter().map(held).collect()
    };
    assert_eq!(read(document), read(&reopened));
    let blocks = |document: &Document| -> Vec<Vec<String>> {
        let sections = document.sections();
        sections
            .iter()
            .map(|section| {
                let content = section.content.iter();
                content
                    .filter_map(|block| match block {
                        betteroffice_docx::BlockContent::Paragraph(paragraph) => {
                            Some(get_paragraph_text(paragraph))
                        }
                        _ => None,
                    })
                    .collect()
            })
            .collect()
    };
    assert_eq!(blocks(document), blocks(&reopened));
    let stories = |document: &Document| -> Vec<_> {
        let model = document.model();
        let banners = model.headers.iter().chain(&model.footers);
        let banners = banners.map(|(id, story)| (id.clone(), &story.content));
        let notes = model.footnotes.iter().chain(&model.endnotes);
        banners
            .chain(notes.map(|note| (note.id.to_string(), &note.content)))
            .map(|(id, blocks)| {
                let paragraphs = blocks.iter().filter_map(|block| match block {
                    betteroffice_docx::BlockContent::Paragraph(paragraph) => {
                        Some((paragraph.para_id.clone(), paragraph.content.clone()))
                    }
                    _ => None,
                });
                (id, paragraphs.collect::<Vec<_>>())
            })
            .collect()
    };
    assert_eq!(stories(document), stories(&reopened));
}

fn stamp() -> SaveOptions {
    SaveOptions {
        modified_by: Some("Ada".to_owned()),
        ..SaveOptions::default()
    }
}

/// Applies `update` through both paths, which change the same `changed` parts, and returns the
/// bytes both save.
fn assert_saved(source: &[u8], update: &[u8], changed: &[&str], label: &str) -> Vec<u8> {
    let direct = session(source, REPLICA);
    direct.apply_update_v1(update).unwrap();
    let mut document = Document::open_collaborative(source, REPLICA).unwrap();
    assert!(
        document
            .apply_update_v1(update)
            .unwrap_or_else(|error| panic!("{label}: {error:?}"))
    );
    assert_same_save(&direct, &document, changed, label)
}

/// Asserts that `direct` and `document` save the same parts, of which `changed` differ from the
/// source and all hold the adopted model, and returns the bytes.
fn assert_same_save(
    direct: &EditingDoc,
    document: &Document,
    changed: &[&str],
    label: &str,
) -> Vec<u8> {
    let options = SessionSaveOptions::default();
    let checked = direct
        .check_save(&options)
        .unwrap_or_else(|error| panic!("{label}: {error:?}"));
    let direct = direct.save_docx_with_options(&options).unwrap();
    assert_eq!(checked.changed_parts, changed, "{label}");
    assert_eq!(direct.report.changed_parts, changed, "{label}");

    let report = document.save_report().unwrap();
    assert!(!report.whole_model_write, "{label}");
    assert!(report.kept_unchanged.is_none(), "{label}");
    assert!(report.structure_dropped.is_none(), "{label}");
    assert_eq!(parts(&report.bytes), parts(&direct.bytes), "{label}");
    assert_model_is_saved(document, &report.bytes);

    let mut stamped = parts(&document.save_with_options(stamp()).unwrap());
    let mut expected = parts(&report.bytes);
    let core = String::from_utf8(stamped.remove(CORE).unwrap()).unwrap();
    assert!(core.contains(">Ada<"), "{label}: {core}");
    expected.remove(CORE);
    assert_eq!(stamped, expected, "{label}");
    report.bytes
}

/// Applies `update` through both paths, which refuse it alike and change nothing.
fn assert_refused(source: &[u8], update: &[u8], label: &str) -> SessionSaveError {
    let direct = session(source, REPLICA);
    direct.apply_update_v1(update).unwrap();
    let options = SessionSaveOptions::default();
    let checked = direct.check_save(&options).expect_err(label);
    let saved = direct.save_docx_with_options(&options).expect_err(label);
    assert_eq!(format!("{checked:?}"), format!("{saved:?}"), "{label}");

    let mut document = Document::open_collaborative(source, REPLICA).unwrap();
    assert_rejected(&mut document, update, label, &checked);
    assert_eq!(document.save().unwrap(), source, "{label}");
    checked
}

fn assert_rejected(
    document: &mut Document,
    update: &[u8],
    label: &str,
    expected: &SessionSaveError,
) {
    let version = document.version();
    let state = document.encode_state_as_update_v1().unwrap();
    let model = document.model().clone();
    let saved = document.save().unwrap();
    match document.apply_update_v1(update) {
        Err(Error::SessionSave(error)) => {
            assert_eq!(format!("{error:?}"), format!("{expected:?}"), "{label}");
        }
        other => panic!("{label}: {other:?}"),
    }
    assert_eq!(document.version(), version, "{label}");
    assert_eq!(
        document.encode_state_as_update_v1().unwrap(),
        state,
        "{label}"
    );
    assert_eq!(document.model(), &model, "{label}");
    assert_eq!(document.save().unwrap(), saved, "{label}");
}

fn bookmarks(paragraph: usize) -> Unsupported {
    Unsupported::Paragraph {
        family: ProjectionFamily::Markers,
        kind: "bookmarks".to_owned(),
        paragraph,
    }
}

type Edit<'a> = &'a dyn Fn(&EditingDoc);
/// A part, the text the edit replaces there, and its replacement.
type Change<'a> = (&'a str, &'a str, &'a str);
type SavedCase<'a> = (&'a str, Edit<'a>, &'a [Change<'a>]);

fn assert_all_saved(source: &[u8], cases: &[SavedCase]) {
    for (label, edit, changes) in cases {
        let parts: BTreeSet<&str> = changes.iter().map(|(part, ..)| *part).collect();
        let parts: Vec<&str> = parts.into_iter().collect();
        let update = update(&session(source, PEER), edit);
        let saved = assert_saved(source, &update, &parts, label);
        assert_only_changed(source, &saved, changes, label);
    }
}

fn assert_all_refused(source: &[u8], cases: &[(&str, Edit, Unsupported)]) {
    for (label, edit, expected) in cases {
        match assert_refused(source, &update(&session(source, PEER), edit), label) {
            SessionSaveError::Unsupported(refused) => assert_eq!(&refused, expected, "{label}"),
            other => panic!("{label}: {other:?}"),
        }
    }
}

#[test]
fn both_paths_write_text_in_a_cell_a_control_and_a_section_end() {
    assert_all_saved(
        &structured(),
        &[
            (
                "body",
                &|peer| type_text(peer, PLAIN, 2, "x"),
                &[(MAIN, ">Plain<", ">Plaxin<")],
            ),
            (
                "cell",
                &|peer| type_text(peer, CELL, 2, "x"),
                &[(MAIN, ">Cell<", ">Cexll<")],
            ),
            (
                "content control",
                &|peer| type_text(peer, CONTROL, 2, "x"),
                &[(MAIN, ">Control<", ">Contrxol<")],
            ),
            (
                "section end",
                &|peer| type_text(peer, SECTION_END, 2, "x"),
                &[(MAIN, ">Section<", ">Sectixon<")],
            ),
            (
                "cell and section end",
                &|peer| {
                    type_text(peer, CELL, 2, "x");
                    type_text(peer, SECTION_END, 2, "x");
                },
                &[
                    (MAIN, ">Cell<", ">Cexll<"),
                    (MAIN, ">Section<", ">Sectixon<"),
                ],
            ),
        ],
    );
}

#[test]
fn both_standalone_paths_patch_the_text_of_a_bookmarked_paragraph() {
    let source = bookmarked();
    let delete = json!({
        "op": "deleteText",
        "target": { "kind": "paragraph", "story": "body", "paraId": ENCLOSED },
    });
    for (label, step, from, to) in [
        (
            "enclosing",
            insert_step(ENCLOSED, "start"),
            ">Enclosed<",
            ">xEnclosed<",
        ),
        ("enclosing, emptied", delete, ">Enclosed<", "><"),
        (
            "collapsed",
            insert_step(COLLAPSED, "start"),
            ">Collapsed<",
            ">xCollapsed<",
        ),
    ] {
        let steps = json!([step]);
        let direct = standalone(&source);
        apply_steps(&direct, &steps);
        let mut document = Document::open(&source).unwrap();
        let batch = request(document.version().as_str(), &steps);
        assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
        let saved = assert_same_save(&direct, &document, &[MAIN], label);
        assert_eq!(
            main_xml(&saved),
            main_xml(&source).replace(from, to),
            "{label}"
        );
    }
}

#[test]
fn both_standalone_paths_refuse_bookmark_text_they_cannot_patch() {
    let source = bookmarked();
    for (label, steps) in [
        (
            "at an enclosing bookmark's end",
            json!([insert_step(ENCLOSED, "end")]),
        ),
        (
            "beside another edit",
            json!([insert_step(ENCLOSED, "start"), insert_step(PLAIN, "end")]),
        ),
    ] {
        let direct = standalone(&source);
        apply_steps(&direct, &steps);
        let expected = direct
            .check_save(&SessionSaveOptions::default())
            .expect_err(label);
        assert!(
            matches!(&expected, SessionSaveError::Unsupported(what) if *what == bookmarks(1)),
            "{label}: {expected:?}"
        );
        let mut document = Document::open(&source).unwrap();
        let batch = request(document.version().as_str(), &steps);
        match document.apply_edits(&batch) {
            Err(Error::SessionSave(error)) => {
                assert_eq!(format!("{error:?}"), format!("{expected:?}"), "{label}");
            }
            other => panic!("{label}: {other:?}"),
        }
        assert_eq!(document.version(), batch.expect_version, "{label}");
        assert_eq!(document.save().unwrap(), source, "{label}");
    }
}

#[test]
fn a_collaborative_document_refuses_bookmark_text_and_accepts_later_typing() {
    let source = bookmarked();
    let mut document = Document::open_collaborative(&source, REPLICA).unwrap();
    let refused = SessionSaveError::Unsupported(bookmarks(1));
    let alone = update(&session(&source, PEER), |peer| {
        type_text(peer, ENCLOSED, 2, "x");
    });
    assert_rejected(&mut document, &alone, "alone", &refused);
    let mixed = update(&session(&source, PEER + 1), |peer| {
        type_text(peer, PLAIN, 2, "lost");
        type_text(peer, ENCLOSED, 2, "x");
    });
    assert_rejected(&mut document, &mixed, "mixed", &refused);
    let batch = request(
        document.version().as_str(),
        &json!([insert_step(ENCLOSED, "start")]),
    );
    assert!(matches!(
        document.apply_edits(&batch),
        Err(Error::SessionSave(SessionSaveError::Unsupported(what))) if what == bookmarks(1)
    ));

    let peer = session(&source, PEER + 2);
    for text in ["x", "y"] {
        let typed = update(&peer, |peer| type_text(peer, PLAIN, 2, text));
        assert!(document.apply_update_v1(&typed).unwrap(), "{text}");
    }
    let saved = document.save().unwrap();
    assert_eq!(
        main_xml(&saved),
        main_xml(&source).replace(">Plain<", ">Plaxyin<")
    );
    assert_model_is_saved(&document, &saved);
}

/// Splits paragraph `id` `back` units before its end.
fn split(doc: &EditingDoc, id: &str, back: u32) {
    let mut at = mark(doc, id);
    at.index -= back;
    doc.split_paragraph(&local(), at, None).unwrap();
}

#[test]
fn both_paths_write_suggested_split_and_removed_cell_paragraphs() {
    let second = paragraph("1A000008", &run("Second"));
    let mut source = parts(&structured());
    let first = paragraph(CELL, &run("Cell"));
    rewrite(&mut source, MAIN, &first, &format!("{first}{second}"));
    let source = zip(source);
    let suggest = local().suggesting();
    let cases: [(&str, Edit, &[&str]); 3] = [
        (
            "suggestion",
            &|peer| type_with(peer, &suggest, CELL, 2, "x"),
            &["Cexll", "Second"],
        ),
        (
            "split",
            &|peer| split(peer, CELL, 2),
            &["Ce", "ll", "Second"],
        ),
        (
            "removal",
            &|peer| {
                peer.delete_range(&local(), StoryRange::new("body:t0:r0c0", 4, 11))
                    .unwrap();
            },
            &["Cell"],
        ),
    ];
    for (label, edit, expected) in cases {
        let update = update(&session(&source, PEER), edit);
        let saved = assert_saved(&source, &update, &[MAIN], label);
        let texts: Vec<_> = standalone(&saved)
            .paragraphs("body:t0:r0c0")
            .unwrap()
            .into_iter()
            .map(|paragraph| paragraph.text)
            .collect();
        assert_eq!(texts, expected, "{label}");
        let (before, after) = (main_xml(&source), main_xml(&saved));
        let (head, _) = before.split_once(&first).unwrap();
        let (_, tail) = before.split_once(&second).unwrap();
        assert!(
            after.starts_with(head) && after.ends_with(tail),
            "{label}: {after}"
        );
    }
}

#[test]
fn both_paths_write_a_suggestion_in_a_control_and_refuse_a_locked_one() {
    let source = structured();
    let suggest = local().suggesting();
    let update = update(&session(&source, PEER), |peer| {
        type_with(peer, &suggest, CONTROL, 2, "x");
    });
    let saved = assert_saved(&source, &update, &[MAIN], "control");
    let xml = main_xml(&saved);
    let wrapper = r#"<w:sdt><w:sdtPr><w:id w:val="20"/><w:text/></w:sdtPr><w:sdtContent>"#;
    assert!(xml.contains(wrapper) && xml.contains("<w:ins "), "{xml}");

    let mut locked = parts(&source);
    let lock = r#"<w:id w:val="20"/><w:lock w:val="contentLocked"/>"#;
    rewrite(&mut locked, MAIN, r#"<w:id w:val="20"/>"#, lock);
    assert_all_refused(
        &zip(locked),
        &[(
            "typing in a locked control",
            &|peer| type_text(peer, CONTROL, 2, "x"),
            Unsupported::NestedParagraph,
        )],
    );
}

/// The paragraphs of `document` whose text is one of `texts`, with their ids.
fn ids_of(document: &Document, texts: &[&str]) -> Vec<(String, Option<String>)> {
    document
        .paragraphs()
        .into_iter()
        .map(|paragraph| (get_paragraph_text(paragraph), paragraph.para_id.clone()))
        .filter(|(text, _)| texts.contains(&text.as_str()))
        .collect()
}

/// Cell paragraphs keep their ids from save to save: an added one, one repeating its neighbour's
/// id, which opening replaces, and one the source gives none.
#[test]
fn cell_paragraph_ids_survive_saving_reopening_and_editing_again() {
    let mut source = parts(&structured());
    let cell = paragraph(CELL, &run("Cell"));
    let twin = paragraph(CELL, &run("Twin"));
    let bare = format!("<w:p>{}</w:p>", run("Bare"));
    rewrite(
        &mut source,
        MAIN,
        &cell,
        &[cell.as_str(), &twin, &bare].concat(),
    );
    let source = zip(source);

    let mut document = Document::open(&source).unwrap();
    let opened = ids_of(&document, &["Cell", "Twin", "Bare"]);
    let [(_, Some(cell_id)), (_, Some(twin_id)), (_, None)] = opened.as_slice() else {
        panic!("{opened:?}");
    };
    assert_eq!(cell_id, CELL);
    assert_ne!(twin_id, CELL);
    let insert = |id: &str, text: &str| {
        json!({
            "op": "insertText", "at": "end", "text": text,
            "target": { "kind": "paragraph", "story": "body:t0:r0c0", "paraId": id },
        })
    };
    let steps = json!([
        insert(twin_id, "!"),
        {
            "op": "insertParagraphs", "at": "end",
            "target": { "story": "body:t0:r0c0", "paraId": CELL },
            "paragraphs": [{ "text": "Added" }],
        },
    ]);
    let batch = request(document.version().as_str(), &steps);
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    // Without an id, a paragraph is addressed by its place.
    let bare_at = document
        .paragraphs()
        .iter()
        .position(|paragraph| get_paragraph_text(paragraph) == "Bare")
        .unwrap();
    document
        .replace_paragraph_text_at(bare_at, "Bare!")
        .unwrap();

    let ids = ids_of(&document, &["Cell", "Added", "Twin!", "Bare!"]);
    let texts: Vec<&str> = ids.iter().map(|(text, _)| text.as_str()).collect();
    assert_eq!(texts, ["Cell", "Added", "Twin!", "Bare!"]);
    let [(_, cell), (_, Some(added)), (_, twin), _] = ids.as_slice() else {
        panic!("{ids:?}");
    };
    assert_eq!(cell.as_deref(), Some(CELL));
    assert_eq!(twin, &opened[1].1);
    let held: Vec<&String> = ids.iter().filter_map(|(_, id)| id.as_ref()).collect();
    let distinct: BTreeSet<&String> = held.iter().copied().collect();
    assert_eq!(distinct.len(), held.len(), "{ids:?}");

    let first = document.save().unwrap();
    for id in &held {
        let attribute = format!(r#"w14:paraId="{id}""#);
        assert_eq!(main_xml(&first).matches(&attribute).count(), 1, "{id}");
    }
    let mut reopened = Document::open(&first).unwrap();
    assert_eq!(ids_of(&reopened, &texts), ids);

    let batch = request(reopened.version().as_str(), &json!([insert(added, "?")]));
    assert!(reopened.apply_edits(&batch).unwrap().unwrap().applied);
    let second = reopened.save().unwrap();
    assert_eq!(
        main_xml(&second),
        main_xml(&first).replace(">Added<", ">Added?<")
    );
    let read = ids_of(
        &Document::open(&second).unwrap(),
        &["Cell", "Added?", "Twin!", "Bare!"],
    );
    let only_ids = |ids: &[(String, Option<String>)]| -> Vec<Option<String>> {
        ids.iter().map(|(_, id)| id.clone()).collect()
    };
    assert_eq!(only_ids(&read), only_ids(&ids));
}

#[test]
fn both_paths_refuse_the_same_unsafe_edits() {
    let suggest = local().suggesting();
    assert_all_refused(
        &structured(),
        &[
            (
                "split content control paragraph",
                &|peer| split(peer, CONTROL, 2),
                Unsupported::NestedParagraph,
            ),
            (
                "suggestion in a section end",
                &|peer| type_with(peer, &suggest, SECTION_END, 2, "x"),
                Unsupported::Sections,
            ),
        ],
    );
    assert_all_refused(
        &bookmarked(),
        &[
            (
                "text inside an enclosing bookmark",
                &|peer| type_text(peer, ENCLOSED, 2, "x"),
                bookmarks(1),
            ),
            (
                "an enclosing bookmark emptied",
                &|peer| delete_tail(peer, ENCLOSED, 8),
                bookmarks(1),
            ),
            (
                "text after a collapsed bookmark",
                &|peer| type_text(peer, COLLAPSED, 9, "x"),
                bookmarks(2),
            ),
            (
                "suggestion inside a bookmark",
                &|peer| type_with(peer, &suggest, ENCLOSED, 2, "x"),
                bookmarks(1),
            ),
            (
                "bookmarked text beside another edit",
                &|peer| {
                    type_text(peer, ENCLOSED, 2, "x");
                    type_text(peer, PLAIN, 2, "x");
                },
                bookmarks(1),
            ),
            (
                "header beside a bookmark",
                &|peer| {
                    type_text(peer, ENCLOSED, 2, "x");
                    type_text(peer, HEADER, 2, "x");
                },
                bookmarks(1),
            ),
        ],
    );
}

#[test]
fn both_paths_refuse_text_xml_cannot_hold() {
    let source = structured();
    for id in [PLAIN, CELL] {
        let control = update(&session(&source, PEER), |peer| {
            type_text(peer, id, 2, "\u{1}");
        });
        let refused = assert_refused(&source, &control, id);
        assert!(
            matches!(&refused, SessionSaveError::InvalidXml { part, .. } if part == MAIN),
            "{id}: {refused:?}"
        );
    }
}

#[test]
fn both_paths_refuse_a_stamp_that_cannot_be_written() {
    let mut unprefixed = parts(&structured());
    unprefixed.insert(
        CORE.to_owned(),
        br#"<coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"></coreProperties>"#.to_vec(),
    );
    let unprefixed = ooxml_opc::rezip_parts(&unprefixed.into_iter().collect::<Vec<_>>()).unwrap();
    for (label, source, author) in [
        ("unprefixed core properties", unprefixed, "Ada"),
        ("control character", structured(), "A\u{1}da"),
    ] {
        let update = update(&session(&source, PEER), |peer| {
            type_text(peer, PLAIN, 2, "x");
        });
        let direct = session(&source, REPLICA);
        direct.apply_update_v1(&update).unwrap();
        let options = SessionSaveOptions {
            modified_by: Some(author.to_owned()),
            ..SessionSaveOptions::default()
        };
        let expected = direct.save_docx_with_options(&options).expect_err(label);
        match &expected {
            SessionSaveError::Unsupported(Unsupported::PackageMetadata) => {
                assert_eq!(author, "Ada", "{label}");
            }
            SessionSaveError::InvalidXml { part, .. } => {
                assert_eq!((part.as_str(), author), (CORE, "A\u{1}da"), "{label}");
            }
            other => panic!("{label}: {other:?}"),
        }

        let mut document = Document::open_collaborative(&source, REPLICA).unwrap();
        assert!(document.apply_update_v1(&update).unwrap());
        let saved = document.save().unwrap();
        let stamped = document.save_with_options(SaveOptions {
            modified_by: Some(author.to_owned()),
            ..SaveOptions::default()
        });
        match stamped {
            Err(Error::SessionSave(error)) => {
                assert_eq!(format!("{error:?}"), format!("{expected:?}"), "{label}");
            }
            other => panic!("{label}: {other:?}"),
        }
        assert_eq!(document.save().unwrap(), saved, "{label}");
    }
}

#[test]
fn a_refused_part_rejects_the_whole_batch_and_keeps_what_was_accepted() {
    let source = furnished();
    let peer = session(&source, PEER);
    let mut document = Document::open_collaborative(&source, REPLICA).unwrap();
    let accepted = update(&peer, |peer| type_text(peer, FOOT_ONE, 2, "x"));
    assert!(document.apply_update_v1(&accepted).unwrap());

    let refused = update(&peer, |peer| {
        type_text(peer, PLAIN, 2, "lost");
        type_text(peer, HEADER, 2, "lost");
        type_text(peer, END_ONE, 2, "\u{1}");
    });
    let direct = session(&source, REPLICA);
    direct.apply_update_v1(&accepted).unwrap();
    direct.apply_update_v1(&refused).unwrap();
    let expected = direct
        .check_save(&SessionSaveOptions::default())
        .expect_err("a control character");
    assert!(
        matches!(&expected, SessionSaveError::InvalidXml { part, .. } if part == ENDNOTES),
        "{expected:?}"
    );
    assert_rejected(&mut document, &refused, "endnote", &expected);

    let other = session(&source, PEER + 1);
    let next = update(&other, |other| {
        type_text(other, PLAIN, 2, "x");
        type_text(other, HEADER, 2, "x");
    });
    assert!(document.apply_update_v1(&next).unwrap());
    let recovered = session(&source, REPLICA);
    recovered.apply_update_v1(&accepted).unwrap();
    recovered.apply_update_v1(&next).unwrap();
    let changed = [MAIN, FOOTNOTES, HEADER_PART];
    let saved = assert_same_save(&recovered, &document, &changed, "recovered");
    assert_only_changed(
        &source,
        &saved,
        &[
            (MAIN, ">Plain<", ">Plaxin<"),
            (HEADER_PART, ">Header<", ">Headxer<"),
            (FOOTNOTES, ">Foot one<", ">Foot oxne<"),
        ],
        "recovered",
    );
}

#[test]
fn both_paths_write_text_in_headers_footers_and_notes() {
    assert_all_saved(
        &furnished(),
        &[
            (
                "header two sections share",
                &|peer| type_text(peer, HEADER, 2, "x"),
                &[(HEADER_PART, ">Header<", ">Headxer<")],
            ),
            (
                "text deleted from a header",
                &|peer| delete_tail(peer, HEADER, 2),
                &[(HEADER_PART, ">Header<", ">Head<")],
            ),
            (
                "first page header",
                &|peer| type_text(peer, FIRST, 2, "x"),
                &[(FIRST_PART, ">First<", ">Firxst<")],
            ),
            (
                "even page header beside a source insertion",
                &|peer| type_text(peer, EVEN, 2, "x"),
                &[(EVEN_PART, ">Even<", ">Evxen<")],
            ),
            (
                "footer",
                &|peer| type_text(peer, FOOTER, 2, "x"),
                &[(FOOTER_PART, ">Footer<", ">Footxer<")],
            ),
            (
                "two footnotes",
                &|peer| {
                    type_text(peer, FOOT_ONE, 2, "x");
                    delete_tail(peer, FOOT_TAIL, 2);
                },
                &[
                    (FOOTNOTES, ">Foot one<", ">Foot oxne<"),
                    (FOOTNOTES, ">Tail<", ">Ta<"),
                ],
            ),
            (
                "endnote",
                &|peer| type_text(peer, END_ONE, 2, "x"),
                &[(ENDNOTES, ">End one<", ">End oxne<")],
            ),
            (
                "the body, a header, a footer and both kinds of note",
                &|peer| {
                    for id in [PLAIN, HEADER, FOOTER, FOOT_TWO, END_ONE] {
                        type_text(peer, id, 2, "x");
                    }
                },
                &[
                    (MAIN, ">Plain<", ">Plaxin<"),
                    (HEADER_PART, ">Header<", ">Headxer<"),
                    (FOOTER_PART, ">Footer<", ">Footxer<"),
                    (FOOTNOTES, ">Foot two<", ">Foot txwo<"),
                    (ENDNOTES, ">End one<", ">End oxne<"),
                ],
            ),
        ],
    );
}

#[test]
fn a_header_and_footer_of_one_page_variant_leave_the_other_variants_alone() {
    const FIRST_FOOTER: (&str, &str) = ("word/footer2.xml", "1A000030");
    const EVEN_FOOTER: (&str, &str) = ("word/footer3.xml", "1A000031");
    let mut parts = parts(&furnished());
    for ((part, id), variant) in [(FIRST_FOOTER, "first"), (EVEN_FOOTER, "even")] {
        let footer = paragraph(id, &run("Variant"));
        let footer = format!("<w:ftr {NS}>{footer}</w:ftr>");
        parts.insert(part.to_owned(), footer.into_bytes());
        let target = part.trim_start_matches("word/");
        for (part, end, added) in [
            (
                TYPES,
                "</Types>",
                format!(
                    r#"<Override PartName="/{part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>"#
                ),
            ),
            (
                RELS,
                "</Relationships>",
                format!(
                    r#"<Relationship Id="{variant}Footer" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="{target}"/>"#
                ),
            ),
            (
                MAIN,
                "<w:titlePg/>",
                format!(r#"<w:footerReference w:type="{variant}" r:id="{variant}Footer"/>"#),
            ),
        ] {
            rewrite(&mut parts, part, end, &format!("{added}{end}"));
        }
    }
    let type_in = |peer: &EditingDoc, ids: [&str; 2]| {
        for id in ids {
            type_text(peer, id, 2, "x");
        }
    };
    assert_all_saved(
        &zip(parts),
        &[
            (
                "first page",
                &|peer| type_in(peer, [FIRST, FIRST_FOOTER.1]),
                &[
                    (FIRST_PART, ">First<", ">Firxst<"),
                    (FIRST_FOOTER.0, ">Variant<", ">Variaxnt<"),
                ],
            ),
            (
                "even pages",
                &|peer| type_in(peer, [EVEN, EVEN_FOOTER.1]),
                &[
                    (EVEN_PART, ">Even<", ">Evxen<"),
                    (EVEN_FOOTER.0, ">Variant<", ">Variaxnt<"),
                ],
            ),
        ],
    );
}

#[test]
fn notes_are_written_to_the_part_their_relationship_names() {
    const MOVED: &str = "word/notes/foot.xml";
    let mut parts = parts(&furnished());
    let notes = parts.remove(FOOTNOTES).unwrap();
    parts.insert(MOVED.to_owned(), notes);
    rewrite(
        &mut parts,
        TYPES,
        r#""/word/footnotes.xml""#,
        r#""/word/notes/foot.xml""#,
    );
    rewrite(
        &mut parts,
        RELS,
        r#""footnotes.xml""#,
        r#""notes/foot.xml""#,
    );
    assert_all_saved(
        &zip(parts),
        &[(
            "moved footnotes",
            &|peer| type_text(peer, FOOT_ONE, 2, "x"),
            &[(MOVED, ">Foot one<", ">Foot oxne<")],
        )],
    );
}

#[test]
fn a_header_with_two_relationships_is_written_once_from_its_only_edited_story() {
    let source = aliased();
    let (first, second) = ("hf:rIdHeader", "hf:rIdAlias");
    let changes: &[Change] = &[(HEADER_PART, ">Header<", ">Headxer<")];
    assert_all_saved(
        &source,
        &[
            ("first", &|peer| type_in_story(peer, first, 2, "x"), changes),
            (
                "second",
                &|peer| type_in_story(peer, second, 2, "x"),
                changes,
            ),
        ],
    );
    let refused = || Unsupported::Part {
        part: HEADER_PART.to_owned(),
    };
    assert_all_refused(
        &source,
        &[
            (
                "both, alike",
                &|peer| {
                    type_in_story(peer, first, 2, "x");
                    type_in_story(peer, second, 2, "x");
                },
                refused(),
            ),
            (
                "both, apart",
                &|peer| {
                    type_in_story(peer, first, 2, "x");
                    type_in_story(peer, second, 2, "y");
                },
                refused(),
            ),
        ],
    );
}

#[test]
fn both_paths_add_and_remove_paragraphs_in_a_header_and_several_notes() {
    let source = furnished();
    let peer = session(&source, PEER);
    let edits = update(&peer, |peer| {
        for id in [HEADER, FOOT_ONE] {
            let mut at = mark(peer, id);
            at.index -= 3;
            peer.split_paragraph(&local(), at, None).unwrap();
        }
        let start = mark(peer, FOOT_TWO).index + 1;
        let end = mark(peer, FOOT_MIDDLE);
        let middle = StoryRange::new(end.story, start, end.index + 1);
        peer.delete_range(&local(), middle).unwrap();
    });
    let held: Vec<_> = peer
        .paragraphs("fn:3")
        .unwrap()
        .into_iter()
        .map(|paragraph| (paragraph.para_id, paragraph.text))
        .collect();
    // Deleting a range joins what is left to its first deleted paragraph mark, id included.
    let expected = [(FOOT_TWO, "Foot two"), (FOOT_MIDDLE, "Tail")];
    assert_eq!(
        held,
        expected.map(|(id, text)| (id.to_owned(), text.to_owned()))
    );
    let changed = [FOOTNOTES, HEADER_PART];
    let saved = assert_saved(&source, &edits, &changed, "paragraphs");

    let (mut before, mut after) = (parts(&source), parts(&saved));
    for part in changed {
        before.remove(part);
        after.remove(part);
    }
    assert_eq!(after, before);

    let first_paragraph = |xml: &str| {
        let (first, rest) = xml.split_once("</w:p>").unwrap();
        (first.to_owned(), rest.to_owned())
    };
    let (_, untouched) = first_paragraph(&part_xml(&source, HEADER_PART));
    let (half, rest) = first_paragraph(&part_xml(&saved, HEADER_PART));
    let (other, rest) = first_paragraph(&rest);
    assert!(half.contains(HEADER) && half.contains(">Hea<"), "{half}");
    assert!(
        !other.contains(HEADER) && other.contains(">der<"),
        "{other}"
    );
    assert_eq!(rest, untouched, "the picture and the page field");

    let (was, now) = (part_xml(&source, FOOTNOTES), part_xml(&saved, FOOTNOTES));
    let note = r#"<w:footnote w:id="2">"#;
    let next = r#"<w:footnote w:id="3">"#;
    let (separators, _) = was.split_once(note).unwrap();
    let (kept, notes) = now.split_once(note).unwrap();
    assert_eq!(kept, separators);
    let (split, last) = notes.split_once(next).unwrap();
    let (half, rest) = first_paragraph(split);
    let (other, end) = first_paragraph(&rest);
    assert!(
        half.contains("<w:footnoteRef/>") && half.contains(">Foot <"),
        "{half}"
    );
    assert!(
        !other.contains("footnoteRef") && other.contains(">one<"),
        "{other}"
    );
    assert_eq!(end, "</w:footnote>");
    let (_, was) = was.split_once(next).unwrap();
    let middle = paragraph(FOOT_MIDDLE, &run("Middle"));
    let tail = paragraph(FOOT_TAIL, &run("Tail"));
    let (kept, end) = was.split_once(&format!("{middle}{tail}")).unwrap();
    let (survivor, text) = &held[1];
    assert_eq!(
        last,
        format!("{kept}{}{end}", paragraph(survivor, &run(text)))
    );
}

#[test]
fn both_paths_refuse_a_header_or_note_edit_they_cannot_write() {
    let source = furnished();
    for (id, part) in [(HEADER, HEADER_PART), (FOOT_ONE, FOOTNOTES)] {
        let control = update(&session(&source, PEER), |peer| {
            for valid in [PLAIN, FOOTER] {
                type_text(peer, valid, 2, "x");
            }
            type_text(peer, id, 2, "\u{1}");
        });
        let refused = assert_refused(&source, &control, part);
        assert!(
            matches!(&refused, SessionSaveError::InvalidXml { part: named, .. } if named == part),
            "{part}: {refused:?}"
        );
    }

    let table = |story: &'static str| {
        move |peer: &EditingDoc| {
            type_text(peer, PLAIN, 2, "x");
            peer.insert_table(&local(), Position::new(story, 0), 1, 1)
                .unwrap();
        }
    };
    let refused = |part: &str| Unsupported::Part {
        part: part.to_owned(),
    };
    assert_all_refused(
        &source,
        &[
            (
                "table in a header",
                &table("hf:rIdHeader"),
                refused(HEADER_PART),
            ),
            ("table in a footnote", &table("fn:2"), refused(FOOTNOTES)),
        ],
    );

    let created = update(&session(&source, PEER), |peer| {
        type_text(peer, FOOT_ONE, 2, "x");
        peer.create_story("fn:9", "New note", "Normal", "left")
            .unwrap();
    });
    let refused = assert_refused(&source, &created, "created note");
    assert!(
        match &refused {
            SessionSaveError::Unsupported(Unsupported::Part { part }) => part == FOOTNOTES,
            SessionSaveError::Unsupported(Unsupported::Story { kind, .. }) => kind == "fn:9",
            _ => false,
        },
        "{refused:?}"
    );
}

/// The ids of the `tag` elements of `part`.
fn revision_ids(bytes: &[u8], part: &str, tag: &str) -> Vec<u32> {
    let xml = part_xml(bytes, part);
    let open = format!("<{tag} ");
    xml.split(open.as_str())
        .skip(1)
        .map(|tag| {
            let id = tag.split_once(r#"w:id=""#).unwrap().1;
            id.split_once('"').unwrap().0.parse().unwrap()
        })
        .collect()
}

#[test]
fn both_paths_number_suggestions_in_the_body_a_header_and_a_note_apart() {
    let source = furnished();
    let suggest = local().suggesting();
    let edits = update(&session(&source, PEER), |peer| {
        let tail = |id: &str, len: u32| {
            let end = mark(peer, id);
            StoryRange::new(end.story, end.index - len, end.index)
        };
        type_with(peer, &suggest, PLAIN, 2, "x");
        peer.delete_range(&suggest, tail(HEADER, 2)).unwrap();
        peer.replace_range(&suggest, tail(FOOT_ONE, 3), "1")
            .unwrap();
    });
    let changed = [MAIN, FOOTNOTES, HEADER_PART];
    let saved = assert_saved(&source, &edits, &changed, "suggestions");
    let ids = |part: &str| ["w:ins", "w:del"].map(|tag| revision_ids(&saved, part, tag));
    let [body, header, note] = [ids(MAIN), ids(HEADER_PART), ids(FOOTNOTES)];
    assert_eq!(body.each_ref().map(Vec::len), [1, 0]);
    assert_eq!(header.each_ref().map(Vec::len), [0, 1]);
    assert_eq!(note.each_ref().map(Vec::len), [1, 1]);
    assert_eq!(note[0], note[1], "a replacement is one revision");
    let numbered = BTreeSet::from([body[0][0], header[1][0], note[0][0], SOURCE_REVISION]);
    assert_eq!(numbered.len(), 4, "{numbered:?}");
    assert!(numbered.iter().all(|id| (1..1 << 31).contains(id)));
    assert!(part_xml(&saved, HEADER_PART).contains("<w:delText>er</w:delText>"));
}

#[test]
fn a_model_change_after_a_bookmark_edit_keeps_the_bookmark() {
    let mut document = Document::open(&bookmarked()).unwrap();
    let batch = request(
        document.version().as_str(),
        &json!([insert_step(ENCLOSED, "start")]),
    );
    assert!(document.apply_edits(&batch).unwrap().unwrap().applied);
    document.model_mut();
    let xml = main_xml(&document.save().unwrap());
    let at = |text: &str| xml.find(text).unwrap_or_else(|| panic!("{text}: {xml}"));
    assert!(at(r#"w:name="mark1""#) < at("xEnclosed"));
    assert!(at("xEnclosed") < at("<w:bookmarkEnd "));
}
