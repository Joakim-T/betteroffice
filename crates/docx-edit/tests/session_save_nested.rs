//! Edits in table cells and content controls, of the body and of a header, saved and reopened.

use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use serde_json::Value;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#
);
const MAIN: &str = "word/document.xml";
const HEADER: &str = "word/header1.xml";
const STYLES: &str = concat!(
    r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
    r#"<w:style w:type="paragraph" w:styleId="Head"><w:name w:val="Head"/><w:pPr><w:spacing w:before="120"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>"#,
    r#"<w:style w:type="paragraph" w:styleId="Center"><w:name w:val="Center"/><w:pPr><w:widowControl w:val="0"/><w:jc w:val="center"/></w:pPr></w:style>"#,
    r#"<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:pPr><w:spacing w:after="0"/></w:pPr><w:rPr><w:sz w:val="18"/></w:rPr>"#,
    r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:i/><w:color w:val="112233"/></w:rPr></w:tblStylePr></w:style></w:styles>"#
);
/// A row header, whose cell holds a direct and a styled run, over a merged and an empty cell.
const TITLE: &str = "1B000001";
const SPANNED: &str = "1B000002";
const MERGED: &str = "1B000003";
const LIST_ONE: &str = "1B000004";
const LIST_TWO: &str = "1B000005";
const EMPTY: &str = "1B000006";
const INNER: &str = "1B000007";
const AFTER_INNER: &str = "1B000008";
const TITLE_CELL: &str = "body:t0:r0c0";
const LIST_CELL: &str = "body:t0:r1c1";
const EMPTY_CELL: &str = "body:t0:r2c0";
const OUTER_CELL: &str = "body:t0:r3c0";
const INNER_CELL: &str = "body:t0:r3c0:t0:r0c0";

fn paragraph(id: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}" w14:textId="77777777">{content}</w:p>"#)
}

fn run(text: &str) -> String {
    format!(r#"<w:r w:rsidR="00001234"><w:t>{text}</w:t></w:r>"#)
}

fn cell(properties: &str, content: &str) -> String {
    format!(
        r#"<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{properties}</w:tcPr>{content}</w:tc>"#
    )
}

fn table() -> String {
    let title = concat!(
        r#"<w:pPr><w:pStyle w:val="Head"/><w:jc w:val="center"/></w:pPr>"#,
        r#"<w:r><w:rPr><w:noProof/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">Under </w:t></w:r>"#,
        r#"<w:r><w:t>title</w:t></w:r>"#
    );
    let mark = r#"<w:pPr><w:rPr><w:b/><w:sz w:val="20"/></w:rPr></w:pPr>"#;
    let inner = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr>{}</w:tr></w:tbl>"#,
        cell("", &paragraph(INNER, &run("Inner")))
    );
    [
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="0020" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>"#.to_owned(),
        format!(
            "<w:tr><w:trPr><w:tblHeader/></w:trPr>{}{}</w:tr>",
            cell("", &paragraph(TITLE, title)),
            cell(r#"<w:gridSpan w:val="2"/>"#, &paragraph(SPANNED, &run("Spanned")))
        ),
        format!(
            "<w:tr>{}{}{}</w:tr>",
            cell(r#"<w:vMerge w:val="restart"/>"#, &paragraph(MERGED, &run("Merged"))),
            cell(
                r#"<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>"#,
                &[paragraph(LIST_ONE, &run("First")), paragraph(LIST_TWO, &run("Second"))].concat()
            ),
            cell("", &paragraph("1B000010", &run("&#x4B;ept")))
        ),
        format!(
            "<w:tr>{}{}{}</w:tr>",
            cell("<w:vMerge/>", &paragraph("1B000011", "")),
            cell("", &paragraph(EMPTY, mark)),
            cell("", &paragraph("1B000012", &run("&#x4B;ept too")))
        ),
        format!(
            "<w:tr>{}{}{}</w:tr>",
            cell("", &format!("{inner}{}", paragraph(AFTER_INNER, &run("Outer")))),
            cell("", &paragraph("1B000013", "")),
            cell("", &paragraph("1B000014", ""))
        ),
        "</w:tbl>".to_owned(),
    ]
    .concat()
}

/// A part beside the document: its file, relationship id, kind, content type and XML.
type Part<'a> = (&'a str, &'a str, &'a str, &'a str, String);

/// `body` with `section` for its section properties, beside the styles and `related`; a second
/// relationship to a file only links it.
fn package_with(body: &str, section: &str, related: &[Part<'_>]) -> Vec<u8> {
    let mut related = related.to_vec();
    related.push((
        "styles.xml",
        "rIdStyles",
        "styles",
        "styles",
        STYLES.to_owned(),
    ));
    let link = |id: &str, kind: &str, target: &str| {
        format!(
            r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#
        )
    };
    let links = |links: &str| {
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{links}</Relationships>"#
        )
    };
    let declared = |part: &str, kind: &str| {
        format!(
            r#"<Override PartName="/word/{part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
        )
    };
    let mut types = declared("document.xml", "document.main");
    let mut document_links = String::new();
    let mut parts = BTreeMap::from([(
        MAIN.to_owned(),
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{}{body}{}<w:sectPr>{section}</w:sectPr></w:body></w:document>"#,
            paragraph("1A000001", &run("Before")),
            paragraph("1A000002", &run("&#x41;fter")),
        ),
    )]);
    for (file, id, kind, content_type, xml) in related {
        document_links.push_str(&link(id, kind, file));
        if parts.insert(format!("word/{file}"), xml).is_none() {
            types.push_str(&declared(file, content_type));
        }
    }
    parts.insert(
        "[Content_Types].xml".to_owned(),
        format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{types}</Types>"#
        ),
    );
    parts.insert(
        "_rels/.rels".to_owned(),
        links(&link("rId1", "officeDocument", MAIN)),
    );
    parts.insert(
        "word/_rels/document.xml.rels".to_owned(),
        links(&document_links),
    );
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path, xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn story(root: &str, content: &str) -> String {
    format!("<w:{root} {NS}>{content}</w:{root}>")
}

fn header_reference(variant: &str, id: &str) -> String {
    format!(r#"<w:headerReference w:type="{variant}" r:id="{id}"/>"#)
}

fn package(body: &str, header: &str) -> Vec<u8> {
    package_with(
        body,
        &header_reference("default", "rIdHeader"),
        &[(
            "header1.xml",
            "rIdHeader",
            "header",
            "header",
            story("hdr", header),
        )],
    )
}

fn source() -> Vec<u8> {
    package(&table(), &paragraph("1A000009", &run("Header")))
}

fn open(bytes: &[u8]) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.seed_from_docx(bytes, None).unwrap();
    session
}

fn parts(bytes: &[u8]) -> BTreeMap<String, String> {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .map(|(path, bytes)| (path, String::from_utf8(bytes).unwrap()))
        .collect()
}

/// The paragraph texts of every story.
fn texts(session: &EditSessionCore) -> BTreeMap<String, Vec<String>> {
    session
        .story_ids()
        .into_iter()
        .map(|story| {
            let paragraphs: Value =
                serde_json::from_str(&session.paragraphs(&story).unwrap()).unwrap();
            let texts = paragraphs
                .as_array()
                .unwrap()
                .iter()
                .map(|paragraph| paragraph["text"].as_str().unwrap().to_owned())
                .collect();
            (story, texts)
        })
        .collect()
}

fn type_at(session: &EditSessionCore, story: &str, id: &str, at: u32, text: &str) {
    session
        .insert_text(story, id, at, text, None, None)
        .unwrap();
}

fn reviewer() -> (Option<String>, Option<String>) {
    (
        Some("Reviewer".to_owned()),
        Some("2026-01-01T00:00:00Z".to_owned()),
    )
}

/// Saves `session`, which changed `part` of `source` only between the markup before `first` and
/// after `last`, reopens the bytes and saves them again untouched. Returns the changed part.
fn save_within(
    source: &[u8],
    session: &EditSessionCore,
    part: &str,
    (first, last): (&str, &str),
    label: &str,
) -> String {
    let options = SessionSaveOptions::default();
    let checked = session
        .check_save(&options)
        .unwrap_or_else(|error| panic!("{label}: {error:?}"));
    let saved = session.save_docx(&options).unwrap();
    assert_eq!(checked.changed_parts, [part], "{label}");
    assert!(saved.report.kept_paragraphs.is_empty(), "{label}");
    assert!(saved.report.structure_dropped.is_empty(), "{label}");

    let (before, mut after) = (parts(source), parts(&saved.bytes));
    let written = after.remove(part).unwrap();
    for (path, xml) in &before {
        if path != part {
            assert_eq!(after.get(path), Some(xml), "{label}: {path}");
        }
    }
    let original = &before[part];
    let tag = |id: &str| format!(r#"<w:p w14:paraId="{id}""#);
    let head = &original[..original.find(&tag(first)).unwrap()];
    let tail = &original[original.find(&tag(last)).unwrap()..];
    let tail = &tail[tail.find("</w:p>").unwrap() + "</w:p>".len()..];
    assert!(written.starts_with(head), "{label}: {written}");
    assert!(written.ends_with(tail), "{label}: {written}");

    let reopened = open(&saved.bytes);
    assert_eq!(texts(&reopened), texts(session), "{label}");
    assert_eq!(
        reopened.save_docx(&options).unwrap().bytes,
        saved.bytes,
        "{label}"
    );
    written
}

fn refusal(session: &EditSessionCore, label: &str) -> Unsupported {
    let options = SessionSaveOptions::default();
    let checked = session.check_save(&options).expect_err(label);
    let saved = session.save_docx(&options).expect_err(label);
    assert_eq!(format!("{checked:?}"), format!("{saved:?}"), "{label}");
    match saved {
        SessionSaveError::Unsupported(refused) => refused,
        other => panic!("{label}: {other:?}"),
    }
}

#[test]
fn typing_beside_other_runs_changes_only_that_text() {
    let source = source();
    for (label, story, id, at, from, to) in [
        ("header row", TITLE_CELL, TITLE, 8, ">title<", ">tixtle<"),
        (
            "spanned cell",
            "body:t0:r0c1",
            SPANNED,
            2,
            ">Spanned<",
            ">Spxanned<",
        ),
        (
            "merged cell",
            "body:t0:r1c0",
            MERGED,
            2,
            ">Merged<",
            ">Mexrged<",
        ),
        ("nested table", INNER_CELL, INNER, 2, ">Inner<", ">Inxner<"),
    ] {
        let session = open(&source);
        type_at(&session, story, id, at, "x");
        let written = save_within(&source, &session, MAIN, (id, id), label);
        assert_eq!(written, parts(&source)[MAIN].replace(from, to), "{label}");
    }
}

#[test]
fn formatting_a_cell_keeps_its_table_style_and_the_formatting_beside_it() {
    let source = source();
    let session = open(&source);
    session
        .toggle_mark(
            TITLE_CELL,
            TITLE,
            6,
            TITLE,
            11,
            r#"{"type":"strike"}"#,
            None,
            None,
        )
        .unwrap();
    let written = save_within(&source, &session, MAIN, (TITLE, TITLE), "strike");
    assert!(written.contains(
        r#"<w:rPr><w:noProof/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">Under </w:t>"#
    ));
    assert!(written.contains("<w:strike/>"), "{written}");
    assert!(!written.contains("<w:i/>"), "the style's own: {written}");
}

#[test]
fn an_empty_cell_takes_text_in_the_formatting_of_its_mark() {
    let source = source();
    let session = open(&source);
    type_at(&session, EMPTY_CELL, EMPTY, 0, "Filled");
    let written = save_within(&source, &session, MAIN, (EMPTY, EMPTY), "empty");
    let cell = written
        .split(&format!(r#"w14:paraId="{EMPTY}""#))
        .nth(1)
        .unwrap();
    let cell = &cell[..cell.find("</w:p>").unwrap()];
    assert!(
        cell.contains(r#"<w:pPr><w:rPr><w:b/><w:sz w:val="20"/></w:rPr></w:pPr>"#),
        "{cell}"
    );
    let typed = &cell[cell.find("<w:r>").unwrap()..];
    assert!(
        typed.contains("<w:b/>") && typed.contains(">Filled<"),
        "{cell}"
    );
}

#[test]
fn splitting_merging_and_deleting_cell_paragraphs_reopens_beside_a_vertical_merge() {
    let source = source();
    type Edit<'a> = &'a dyn Fn(&EditSessionCore);
    let cases: [(&str, Edit, &[&str]); 4] = [
        (
            "split",
            &|session| {
                session
                    .split_paragraph(LIST_CELL, LIST_ONE, 2, None, None)
                    .unwrap();
            },
            &["Fi", "rst", "Second"],
        ),
        (
            "split at the end",
            &|session| {
                session
                    .split_paragraph(LIST_CELL, LIST_TWO, 6, None, None)
                    .unwrap();
            },
            &["First", "Second", ""],
        ),
        (
            "delete across paragraphs",
            &|session| {
                session
                    .delete_range(LIST_CELL, LIST_ONE, 2, LIST_TWO, 3, None, None)
                    .unwrap();
            },
            &["Fiond"],
        ),
        (
            "split and type elsewhere",
            &|session| {
                session
                    .split_paragraph(LIST_CELL, LIST_ONE, 2, None, None)
                    .unwrap();
                type_at(session, LIST_CELL, LIST_TWO, 0, "x");
            },
            &["Fi", "rst", "xSecond"],
        ),
    ];
    for (label, edit, expected) in cases {
        let session = open(&source);
        edit(&session);
        assert_eq!(texts(&session)[LIST_CELL], expected, "{label}");
        save_within(&source, &session, MAIN, (LIST_ONE, LIST_TWO), label);
    }
}

#[test]
fn suggestions_in_nested_cells_keep_their_authors() {
    let source = source();
    for (story, id, text) in [(LIST_CELL, LIST_ONE, "First"), (INNER_CELL, INNER, "Inner")] {
        let session = open(&source);
        let (author, date) = reviewer();
        session
            .insert_text(story, id, 2, "new ", author, date)
            .unwrap();
        let (author, date) = reviewer();
        session
            .delete_range(story, id, 7, id, 9, author, date)
            .unwrap();
        let written = save_within(&source, &session, MAIN, (id, id), text);
        for markup in ["<w:ins ", "<w:del ", r#"w:author="Reviewer""#, "<w:delText"] {
            assert!(written.contains(markup), "{markup}: {written}");
        }
        assert!(written.contains(">new <"), "{written}");
    }
}

#[test]
fn a_suggestion_that_would_lose_an_unread_property_is_refused() {
    let session = open(&source());
    let (author, date) = reviewer();
    session
        .insert_text(TITLE_CELL, TITLE, 8, "new", author, date)
        .unwrap();
    assert!(matches!(
        refusal(&session, "noProof"),
        Unsupported::WholePart { part } if part == MAIN
    ));
}

/// Both ends of a paragraph hold a property the model lacks, so keeping one must not hide losing
/// the other.
#[test]
fn every_run_keeps_its_unread_properties_or_the_edit_is_refused() {
    let unread = |text: &str| format!("<w:r><w:rPr><w:noProof/></w:rPr><w:t>{text}</w:t></w:r>");
    let content = [
        unread("One"),
        r#"<w:r><w:t xml:space="preserve"> and </w:t></w:r>"#.to_owned(),
        unread("two"),
    ]
    .concat();
    let source = package(&table().replace(&run("Second"), &content), "<w:p/>");
    let session = open(&source);
    type_at(&session, LIST_CELL, LIST_TWO, 5, "x");
    let written = save_within(&source, &session, MAIN, (LIST_TWO, LIST_TWO), "typing");
    assert_eq!(
        written,
        parts(&source)[MAIN].replace("> and <", "> axnd <"),
        "typing"
    );

    let session = open(&source);
    session
        .delete_range(LIST_CELL, LIST_TWO, 8, LIST_TWO, 11, None, None)
        .unwrap();
    let written = save_within(&source, &session, MAIN, (LIST_TWO, LIST_TWO), "deletion");
    assert!(written.contains(&unread("One")), "{written}");

    let split = open(&source);
    split
        .split_paragraph(LIST_CELL, LIST_TWO, 5, None, None)
        .unwrap();
    refusal(&split, "split");
    let suggested = open(&source);
    let (author, date) = reviewer();
    suggested
        .insert_text(LIST_CELL, LIST_TWO, 5, "x", author, date)
        .unwrap();
    refusal(&suggested, "suggestion");
}

/// Text typed right after a block takes no formatting from beside it, only what its styles give.
#[test]
fn text_after_a_nested_table_takes_the_size_of_the_table_style() {
    let source = source();
    let session = open(&source);
    type_at(&session, OUTER_CELL, AFTER_INNER, 1, "x");
    let written = save_within(
        &source,
        &session,
        MAIN,
        (AFTER_INNER, AFTER_INNER),
        "after a table",
    );
    let (_, cell) = written
        .split_once(&format!(r#"w14:paraId="{AFTER_INNER}""#))
        .unwrap();
    let (cell, _) = cell.split_once("</w:p>").unwrap();
    assert!(!cell.contains("<w:sz"), "the style's own: {cell}");
}

#[test]
fn one_save_writes_edits_at_every_level_of_a_table() {
    let source = source();
    let session = open(&source);
    type_at(&session, "body", "1A000001", 0, "x");
    type_at(&session, TITLE_CELL, TITLE, 11, "s");
    session
        .split_paragraph(LIST_CELL, LIST_ONE, 2, None, None)
        .unwrap();
    type_at(&session, INNER_CELL, INNER, 0, "x");
    // The nested table ahead of the paragraph takes its first position.
    type_at(&session, OUTER_CELL, AFTER_INNER, 1, "x");
    session
        .split_paragraph("body", "1A000002", 1, None, None)
        .unwrap();
    let written = save_within(&source, &session, MAIN, ("1A000001", "1A000002"), "levels");
    for kept in ["1B000010", "1B000011", "1B000012", "1B000013", "1B000014"] {
        assert!(written.contains(kept), "{kept}: {written}");
    }
    assert!(
        written.contains("&#x4B;ept") && written.contains("&#x4B;ept too"),
        "{written}"
    );
}

#[test]
fn a_table_in_a_header_saves_without_touching_the_body() {
    let source = package(
        "",
        &[table(), paragraph("1A000009", &run("Header"))].concat(),
    );
    let cell = |story: &str| story.replace("body", "hf:rIdHeader");
    let session = open(&source);
    type_at(&session, &cell(TITLE_CELL), TITLE, 8, "x");
    let written = save_within(&source, &session, HEADER, (TITLE, TITLE), "typing");
    assert_eq!(
        written,
        parts(&source)[HEADER].replace(">title<", ">tixtle<")
    );

    session
        .split_paragraph(&cell(LIST_CELL), LIST_ONE, 2, None, None)
        .unwrap();
    type_at(&session, "hf:rIdHeader", "1A000009", 7, "x");
    save_within(&source, &session, HEADER, (TITLE, "1A000009"), "split");
}

fn control(properties: &str, content: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="20"/>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

const CONTROL: &str = "1C000001";

#[test]
fn a_content_control_takes_text_and_keeps_its_wrapper() {
    let content = r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Bold </w:t></w:r><w:r><w:t>plain</w:t></w:r>"#;
    for properties in [
        "",
        r#"<w:lock w:val="sdtLocked"/>"#,
        r#"<w:tag w:val="name"/><w:text/>"#,
    ] {
        let source = package(&control(properties, &paragraph(CONTROL, content)), "<w:p/>");
        let session = open(&source);
        type_at(&session, "body:sdt0", CONTROL, 7, "x");
        let written = save_within(&source, &session, MAIN, (CONTROL, CONTROL), properties);
        assert_eq!(written, parts(&source)[MAIN].replace(">plain<", ">plxain<"));
    }
}

#[test]
fn a_control_word_would_overwrite_or_protects_is_refused_at_every_level() {
    let plain = paragraph(CONTROL, &run("Control"));
    let row = |cell: &str| {
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{cell}</w:tr></w:tbl>"#
        )
    };
    let bound =
        r#"<w:dataBinding w:xpath="/x" w:storeItemID="{00000000-0000-0000-0000-000000000000}"/>"#;
    for properties in [
        r#"<w:lock w:val="contentLocked"/>"#,
        r#"<w:lock w:val="sdtContentLocked"/>"#,
        "<w:showingPlcHdr/>",
        bound,
    ] {
        for (label, story, body) in [
            ("block", "body:sdt0", control(properties, &plain)),
            (
                "table in a control",
                "body:sdt0:t0:r0c0",
                control(properties, &row(&cell("", &plain))),
            ),
            (
                "control in a cell",
                "body:t0:r0c0:sdt0",
                row(&cell(
                    "",
                    &[control(properties, &plain), paragraph("1C000002", "")].concat(),
                )),
            ),
        ] {
            let label = format!("{label}: {properties}");
            let session = open(&package(&body, "<w:p/>"));
            type_at(&session, story, CONTROL, 2, "x");
            assert_eq!(
                refusal(&session, &label),
                Unsupported::NestedParagraph,
                "{label}"
            );
        }
    }
}

#[test]
fn unsafe_nested_edits_are_still_refused() {
    let source = package(
        &[table(), control("", &paragraph(CONTROL, &run("Control")))].concat(),
        "<w:p/>",
    );
    type Edit<'a> = &'a dyn Fn(&EditSessionCore);
    let cases: [(&str, Edit); 2] = [
        ("split in a content control", &|session| {
            session
                .split_paragraph("body:sdt0", CONTROL, 2, None, None)
                .unwrap();
        }),
        ("table width", &|session| {
            assert!(
                session
                    .set_table_width(r#"{"story":"body","tableIndex":0}"#, 6000.0)
                    .is_ok()
            );
        }),
    ];
    for (label, edit) in cases {
        let session = open(&source);
        edit(&session);
        refusal(&session, label);
    }

    let field = r#"<w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>2</w:t></w:r></w:fldSimple>"#;
    let link = r#"<w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink w:anchor="x"><w:r><w:t>there</w:t></w:r></w:hyperlink>"#;
    let marked = r#"<w:bookmarkStart w:id="1" w:name="x"/><w:r><w:t>Marked</w:t></w:r><w:bookmarkEnd w:id="1"/>"#;
    for (label, content) in [("field", field), ("link", link), ("bookmark", marked)] {
        let table = table().replace(&run("Second"), content);
        let source = package(&table, "<w:p/>");
        let session = open(&source);
        type_at(&session, LIST_CELL, LIST_TWO, 0, "x");
        refusal(&session, label);

        let session = open(&source);
        type_at(&session, LIST_CELL, LIST_ONE, 0, "x");
        save_within(&source, &session, MAIN, (LIST_ONE, LIST_ONE), label);
    }
}

/// A cell's story holds no unit for a page break, so nothing in the session shows it was lost.
#[test]
fn a_page_break_in_an_edited_cell_paragraph_is_kept_or_refused() {
    let page = r#"<w:br w:type="page"/>"#;
    let broken = format!("{}<w:r>{page}</w:r>{}", run("Broken"), run("tail"));
    let source = package(&table().replace(&run("Second"), &broken), "<w:p/>");
    for (author, date) in [(None, None), reviewer()] {
        let session = open(&source);
        session
            .insert_text(LIST_CELL, LIST_TWO, 2, "x", author, date)
            .unwrap();
        match session.save_docx(&SessionSaveOptions::default()) {
            Ok(saved) => assert!(parts(&saved.bytes)[MAIN].contains(page)),
            Err(SessionSaveError::Unsupported(_)) => {}
            Err(error) => panic!("{error:?}"),
        }
    }
}

const NOPROOF: &str = "<w:r><w:rPr><w:noProof/></w:rPr><w:t>Two</w:t></w:r>";

/// [`table`] with the content of the two list paragraphs replaced.
fn list_package(first: &str, second: &str) -> Vec<u8> {
    let table = table()
        .replace(&run("First"), first)
        .replace(&run("Second"), second);
    package(&table, "<w:p/>")
}

/// Joins the second list paragraph, whose text follows `at` units of the first.
fn join_list(session: &EditSessionCore, at: u32) {
    session
        .delete_range(LIST_CELL, LIST_ONE, at, LIST_TWO, 0, None, None)
        .unwrap();
}

/// Joining paragraphs leaves one plain run, which must neither drop what the model lacks from the
/// text it takes over nor spread it there.
#[test]
fn joined_cell_paragraphs_neither_lose_nor_spread_unread_markup() {
    let one = run("One");
    let place =
        r#"<w:smartTag w:uri="urn:test" w:element="place"><w:r><w:t>Two</w:t></w:r></w:smartTag>"#;
    let two = run("Two");
    let (noproof_one, place_one) = (NOPROOF.replace("Two", "One"), place.replace("Two", "One"));
    for (label, first, second) in [
        ("lost property", one.as_str(), NOPROOF),
        ("spread property", noproof_one.as_str(), two.as_str()),
        ("lost smart tag", one.as_str(), place),
        ("spread smart tag", place_one.as_str(), two.as_str()),
    ] {
        let source = list_package(first, second);
        let session = open(&source);
        join_list(&session, 3);
        assert_eq!(texts(&session)[LIST_CELL], ["OneTwo"], "{label}");
        match session.save_docx(&SessionSaveOptions::default()) {
            // Only a write that keeps both texts as they were may be accepted.
            Ok(saved) if label.starts_with("spread") => {
                let written = &parts(&saved.bytes)[MAIN];
                assert!(
                    written.contains(first) && written.contains(second),
                    "{label}: {written}"
                );
            }
            _ => {
                refusal(&session, label);
            }
        }

        // The same markup stays where only its own text or a neighbour changes.
        let session = open(&source);
        type_at(&session, LIST_CELL, LIST_ONE, 1, "x");
        let written = save_within(&source, &session, MAIN, (LIST_ONE, LIST_ONE), label);
        assert_eq!(
            written,
            parts(&source)[MAIN].replace(">One<", ">Oxne<"),
            "{label}"
        );
    }
    let source = list_package(&one, &two);
    let session = open(&source);
    join_list(&session, 3);
    save_within(&source, &session, MAIN, (LIST_ONE, LIST_TWO), "plain");
}

#[test]
fn a_smart_tag_survives_typing_and_refuses_a_rewrite() {
    let content = concat!(
        r#"<w:r><w:t xml:space="preserve">In </w:t></w:r>"#,
        r#"<w:smartTag w:uri="urn:test" w:element="place"><w:r><w:t>Boston</w:t></w:r></w:smartTag>"#,
        r#"<w:r><w:t xml:space="preserve"> now</w:t></w:r>"#,
    );
    let source = list_package(&run("First"), content);
    let session = open(&source);
    type_at(&session, LIST_CELL, LIST_TWO, 5, "x");
    let written = save_within(&source, &session, MAIN, (LIST_TWO, LIST_TWO), "typing");
    assert_eq!(
        written,
        parts(&source)[MAIN].replace(">Boston<", ">Boxston<")
    );

    let session = open(&source);
    let (author, date) = reviewer();
    session
        .insert_text(LIST_CELL, LIST_TWO, 1, "x", author, date)
        .unwrap();
    refusal(&session, "suggestion");
    let session = open(&source);
    session
        .split_paragraph(LIST_CELL, LIST_TWO, 5, None, None)
        .unwrap();
    refusal(&session, "split");
}

/// A rewritten paragraph in a control leaves its style's and table style's properties to them.
#[test]
fn a_suggestion_in_a_control_states_no_inherited_property() {
    let styled = paragraph(
        CONTROL,
        &format!(
            r#"<w:pPr><w:pStyle w:val="Center"/></w:pPr>{}"#,
            run("Control")
        ),
    );
    let plain = paragraph(CONTROL, &run("Control"));
    let in_cell = |content: &str| {
        table().replace(
            &paragraph("1B000010", &run("&#x4B;ept")),
            &[control("", content), paragraph("1B000010", "")].concat(),
        )
    };
    for (label, story, body, properties) in [
        (
            "body",
            "body:sdt0",
            control("", &styled),
            Some(r#"<w:pPr><w:pStyle w:val="Center"/></w:pPr>"#),
        ),
        (
            "styled cell",
            "body:t0:r1c2:sdt0",
            in_cell(&styled),
            Some(r#"<w:pPr><w:pStyle w:val="Center"/></w:pPr>"#),
        ),
        (
            "plain in a styled cell",
            "body:t0:r1c2:sdt0",
            in_cell(&plain),
            None,
        ),
    ] {
        let source = package(&body, "<w:p/>");
        let session = open(&source);
        let (author, date) = reviewer();
        session
            .insert_text(story, CONTROL, 2, "x", author, date)
            .unwrap();
        let written = save_within(&source, &session, MAIN, (CONTROL, CONTROL), label);
        let (_, written) = written
            .split_once(&format!(r#"w14:paraId="{CONTROL}""#))
            .unwrap();
        let (written, _) = written.split_once("</w:p>").unwrap();
        assert!(written.contains("<w:ins "), "{label}: {written}");
        match properties {
            Some(properties) => assert!(written.contains(properties), "{label}: {written}"),
            None => assert!(!written.contains("<w:pPr>"), "{label}: {written}"),
        }
    }
}

const BROKEN: &str = concat!(
    "<w:r><w:t>One</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>two</w:t></w:r>",
    "<w:r><w:br/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>three</w:t></w:r>",
);

#[test]
fn tabs_and_line_breaks_stay_in_the_cells_of_every_story() {
    let table = table().replace(&run("Second"), BROKEN);
    let header = [table.as_str(), &paragraph("1A000009", &run("Header"))].concat();
    for (part, root, source) in [
        (MAIN, "body", package(&table, "<w:p/>")),
        (HEADER, "hf:rIdHeader", package("", &header)),
    ] {
        let story = LIST_CELL.replace("body", root);
        let session = open(&source);
        type_at(&session, &story, LIST_TWO, 1, "x");
        let written = save_within(&source, &session, part, (LIST_TWO, LIST_TWO), root);
        assert_eq!(
            written,
            parts(&source)[part].replace(">One<", ">Oxne<"),
            "{root}"
        );

        let session = open(&source);
        let (author, date) = reviewer();
        session
            .insert_text(&story, LIST_TWO, 1, "x", author, date)
            .unwrap();
        let written = save_within(&source, &session, part, (LIST_TWO, LIST_TWO), root);
        for markup in ["<w:tab/>", "<w:br/>", "<w:b/>"] {
            assert_eq!(
                written.matches(markup).count(),
                parts(&source)[part].matches(markup).count(),
                "{root}: {markup}"
            );
        }

        // One more or one less no longer tells which source tab each is.
        let session = open(&source);
        type_at(&session, &story, LIST_TWO, 1, "\t");
        refusal(&session, "typed tab");
        let session = open(&source);
        session
            .delete_range(&story, LIST_TWO, 3, LIST_TWO, 4, None, None)
            .unwrap();
        refusal(&session, "deleted tab");
    }
}

#[test]
fn tables_in_footers_shared_headers_and_notes_save_in_their_own_part() {
    let footer = [table(), paragraph("1A000009", &run("Footer"))].concat();
    let source = package_with(
        "",
        r#"<w:footerReference w:type="default" r:id="rIdFooter"/>"#,
        &[(
            "footer1.xml",
            "rIdFooter",
            "footer",
            "footer",
            story("ftr", &footer),
        )],
    );
    let session = open(&source);
    let list = LIST_CELL.replace("body", "hf:rIdFooter");
    session
        .split_paragraph(&list, LIST_ONE, 2, None, None)
        .unwrap();
    save_within(
        &source,
        &session,
        "word/footer1.xml",
        (LIST_ONE, LIST_TWO),
        "footer",
    );

    let note = |id: u32, content: &str| {
        let mark = "<w:r><w:footnoteRef/></w:r>";
        let first = paragraph(&format!("1D00000{id}"), &format!("{mark}{}", run("Note")));
        format!(r#"<w:footnote w:id="{id}">{first}{content}</w:footnote>"#)
    };
    let notes = [
        r#"<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"#,
        r#"<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"#,
        &note(1, &paragraph("1D000011", &run("Kept"))),
        &note(2, &[table(), paragraph("1D000012", &run("Tail"))].concat()),
    ]
    .concat();
    let references = paragraph(
        "1A000003",
        r#"<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r>"#,
    );
    let source = package_with(
        &references,
        "",
        &[(
            "footnotes.xml",
            "rIdNotes",
            "footnotes",
            "footnotes",
            story("footnotes", &notes),
        )],
    );
    let session = open(&source);
    let part = "word/footnotes.xml";
    type_at(&session, &TITLE_CELL.replace("body", "fn:2"), TITLE, 8, "x");
    let written = save_within(&source, &session, part, (TITLE, TITLE), "note");
    assert_eq!(written, parts(&source)[part].replace(">title<", ">tixtle<"));

    let header = story(
        "hdr",
        &[table(), paragraph("1A000009", &run("Header"))].concat(),
    );
    let source = package_with(
        "",
        &[
            header_reference("default", "rIdHeader"),
            header_reference("first", "rIdFirst"),
        ]
        .concat(),
        &[
            (
                "header1.xml",
                "rIdHeader",
                "header",
                "header",
                header.clone(),
            ),
            ("header1.xml", "rIdFirst", "header", "header", header),
        ],
    );
    let session = open(&source);
    let title = |root: &str| TITLE_CELL.replace("body", root);
    type_at(&session, &title("hf:rIdHeader"), TITLE, 8, "x");
    let saved = session.save_docx(&SessionSaveOptions::default()).unwrap();
    let mut expected = parts(&source);
    let written = expected[HEADER].replace(">title<", ">tixtle<");
    expected.insert(HEADER.to_owned(), written);
    assert_eq!(parts(&saved.bytes), expected, "shared header");
    let reopened = texts(&open(&saved.bytes));
    for root in ["hf:rIdHeader", "hf:rIdFirst"] {
        if let Some(read) = reopened.get(&title(root)) {
            assert_eq!(read, &["Under tixtle"], "{root}");
        }
    }
}

#[test]
fn a_text_box_keeps_its_bytes_beside_edits_and_refuses_its_own() {
    let boxed = concat!(
        r#"<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="Text Box 31"/>"#,
        r#"<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>"#,
        r#"<wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>"#,
        r#"<w:p w14:paraId="1E000001"><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#,
    );
    // Its own paragraph shifts the ordinals of those after it.
    let first_cell = table().replace(&run("Merged"), boxed);
    let source = package(&first_cell, "<w:p/>");
    let session = open(&source);
    session
        .split_paragraph(LIST_CELL, LIST_ONE, 2, None, None)
        .unwrap();
    type_at(&session, EMPTY_CELL, EMPTY, 0, "Filled");
    let written = save_within(
        &source,
        &session,
        MAIN,
        (LIST_ONE, EMPTY),
        "beside a text box",
    );
    assert_eq!(written.matches(boxed).count(), 1);

    let session = open(&source);
    type_at(&session, "body:t0:r1c0", MERGED, 0, "x");
    refusal(&session, "typing beside its text box");

    let session = open(&list_package(&run("First"), boxed));
    session
        .delete_range(LIST_CELL, LIST_ONE, 5, LIST_TWO, 1, None, None)
        .unwrap();
    refusal(&session, "deleting a text box");
}

#[test]
fn only_an_open_control_takes_an_edit() {
    let content = paragraph(CONTROL, &run("Control"));
    for (properties, open_control) in [
        (r#"<w:showingPlcHdr w:val="0"/>"#, true),
        (r#"<w:showingPlcHdr w:val="false"/>"#, true),
        (r#"<w:lock w:val="unlocked"/>"#, true),
        (r#"<w:showingPlcHdr w:val="1"/>"#, false),
        (r#"<w:lock w:val="unknown"/>"#, false),
        (
            r#"<w15:dataBinding w:xpath="/x" w:storeItemID="{00000000-0000-0000-0000-000000000000}"/>"#,
            false,
        ),
    ] {
        let source = package(&[control(properties, &content), table()].concat(), "<w:p/>");
        let session = open(&source);
        type_at(&session, "body:sdt0", CONTROL, 2, "x");
        if open_control {
            let written = save_within(&source, &session, MAIN, (CONTROL, CONTROL), properties);
            assert_eq!(
                written,
                parts(&source)[MAIN].replace(">Control<", ">Coxntrol<")
            );
        } else {
            assert_eq!(
                refusal(&session, properties),
                Unsupported::NestedParagraph,
                "{properties}"
            );
        }

        // Untouched, it does not stand in the way of a cell in the same part.
        let session = open(&source);
        type_at(&session, TITLE_CELL, TITLE, 8, "x");
        let written = save_within(&source, &session, MAIN, (TITLE, TITLE), properties);
        assert!(written.contains(&control(properties, &content)));
    }
}

#[test]
fn structural_edits_are_refused() {
    let second = paragraph("1C000002", &run("More"));
    let body = [
        table(),
        control("", &[paragraph(CONTROL, &run("Control")), second].concat()),
    ]
    .concat();
    let source = package(&body, "<w:p/>");
    let last_row = r#"{"story":"body","tableIndex":0,"row":3,"column":0}"#;
    type Edit<'a> = &'a dyn Fn(&EditSessionCore);
    let cases: [(&str, Edit); 3] = [
        ("inserted row", &|session| {
            session.insert_row(last_row, true, None, None).unwrap();
        }),
        ("deleted row", &|session| {
            let range = format!(r#"{{"anchor":{last_row},"head":{last_row}}}"#);
            session.delete_row(&range, None, None).unwrap();
        }),
        ("paragraph deleted in a control", &|session| {
            session
                .delete_range("body:sdt0", CONTROL, 7, "1C000002", 4, None, None)
                .unwrap();
        }),
    ];
    for (label, edit) in cases {
        let session = open(&source);
        edit(&session);
        refusal(&session, label);
        // Beside a supported edit too: the save is all or nothing.
        type_at(&session, TITLE_CELL, TITLE, 8, "x");
        refusal(&session, label);
    }
}

/// Text in a cell a merge covers is in no story, so its paragraph keeps the writer from telling
/// where an added one goes.
#[test]
fn a_covered_cell_with_text_keeps_it_and_refuses_paragraph_changes() {
    let table = table().replace(
        &paragraph("1B000011", ""),
        &paragraph("1B000011", &run("Covered")),
    );
    let source = package(&table, "<w:p/>");
    let session = open(&source);
    type_at(&session, LIST_CELL, LIST_ONE, 2, "x");
    let written = save_within(&source, &session, MAIN, (LIST_ONE, LIST_ONE), "typing");
    assert!(written.contains(">Covered<"));

    let session = open(&source);
    session
        .split_paragraph(LIST_CELL, LIST_ONE, 2, None, None)
        .unwrap();
    refusal(&session, "added");
    let session = open(&source);
    session
        .delete_range(LIST_CELL, LIST_ONE, 5, LIST_TWO, 6, None, None)
        .unwrap();
    refusal(&session, "removed");
}

#[test]
fn a_comment_across_a_table_keeps_its_selection_while_a_cell_changes() {
    let start = paragraph(
        "1A000003",
        &format!(r#"<w:commentRangeStart w:id="0"/>{}"#, run("Start")),
    );
    let end = paragraph(
        "1A000004",
        &format!(
            r#"{}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>"#,
            run("End")
        ),
    );
    let comment = format!(
        r#"<w:comment w:id="0" w:author="Ann" w:date="2026-01-04T00:00:00Z" w:initials="A">{}</w:comment>"#,
        paragraph("1F000001", &run("Across"))
    );
    let source = package_with(
        &[start, table(), end].concat(),
        "",
        &[(
            "comments.xml",
            "rIdComments",
            "comments",
            "comments",
            story("comments", &comment),
        )],
    );
    let comments = |session: &EditSessionCore| -> Value {
        serde_json::from_str(&session.list_comments().unwrap()).unwrap()
    };
    type Edit<'a> = &'a dyn Fn(&EditSessionCore);
    let cases: [(&str, Edit); 3] = [
        ("typing", &|session| {
            type_at(session, LIST_CELL, LIST_ONE, 2, "x")
        }),
        ("split", &|session| {
            session
                .split_paragraph(LIST_CELL, LIST_ONE, 2, None, None)
                .unwrap();
        }),
        ("removal", &|session| {
            session
                .delete_range(LIST_CELL, LIST_ONE, 5, LIST_TWO, 6, None, None)
                .unwrap();
        }),
    ];
    for (label, edit) in cases {
        let session = open(&source);
        let before = comments(&session);
        edit(&session);
        save_within(&source, &session, MAIN, (LIST_ONE, LIST_TWO), label);
        let saved = session.save_docx(&SessionSaveOptions::default()).unwrap();
        let read = comments(&open(&saved.bytes));
        for field in ["author", "date", "ranges"] {
            assert_eq!(read[0][field], before[0][field], "{label}: {field}");
        }
    }
}
