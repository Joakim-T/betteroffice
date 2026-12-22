//! Native saves of comments, which must select in the saved file what they do in the session.

use std::collections::BTreeMap;
use std::fmt::Debug;
use std::sync::Arc;

use docx_edit::save::session::{SessionSave, SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{EditCtx, RawOp, SegmentContent};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15""#
);
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DOCUMENT: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const COMMENTS: &str = "word/comments.xml";
const START: &str = r#"<w:commentRangeStart w:id="0"/>"#;
const END: &str = r#"<w:commentRangeEnd w:id="0"/>"#;
const REFERENCE: &str = r#"<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>"#;
const HEADER: &str = r#"<w:p w14:paraId="1A000020"><w:r><w:t>Header</w:t></w:r></w:p>"#;

fn para(id: u32, content: &str) -> String {
    format!(r#"<w:p w14:paraId="1A00000{id}">{content}</w:p>"#)
}

fn run(text: &str) -> String {
    let space = if text.trim() == text {
        ""
    } else {
        r#" xml:space="preserve""#
    };
    format!("<w:r><w:t{space}>{text}</w:t></w:r>")
}

/// Plain paragraphs around a resolved comment in one paragraph, with an unanchored reply, and
/// one across three overlapping another.
fn source() -> Vec<u8> {
    let body = [
        para(1, &run("Alpha plain")),
        para(
            2,
            &[
                &run("Before "),
                START,
                r#"<w:r><w:rPr><w:b/></w:rPr><w:t>marked</w:t></w:r>"#,
                END,
                REFERENCE,
                &run(" after"),
            ]
            .concat(),
        ),
        para(3, &run("Gamma plain")),
        para(
            4,
            &format!(
                r#"{}<w:commentRangeStart w:id="2"/>{}"#,
                run("Delta "),
                run("start")
            ),
        ),
        para(
            5,
            &format!(
                r#"<w:commentRangeStart w:id="3"/>{}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>"#,
                run("Epsilon middle")
            ),
        ),
        para(
            6,
            &format!(
                r#"{}<w:commentRangeEnd w:id="2"/><w:r><w:commentReference w:id="2"/></w:r>{}"#,
                run("Zeta"),
                run(" tail")
            ),
        ),
        para(7, &run("Eta plain")),
        para(8, &run("Theta plain")),
    ]
    .concat();
    let comment = |id: u32, attributes: &str, content: &str| {
        format!(
            r#"<w:comment w:id="{id}" {attributes}><w:p w14:paraId="1B00000{id}">{content}</w:p></w:comment>"#
        )
    };
    let comments = [
        comment(
            0,
            r#"w:author="Ann" w:date="2026-01-04T00:00:00Z" w:initials="A""#,
            r#"<w:r><w:rPr><w:i/></w:rPr><w:t>Rich</w:t></w:r><w:r><w:t xml:space="preserve"> note</w:t></w:r>"#,
        ),
        comment(1, r#"w:author="Bo""#, &run("Reply")),
        comment(2, r#"w:author="Cy""#, &run("Across")),
        comment(3, r#"w:author="Di""#, &run("Overlapping")),
    ]
    .concat();
    let part = |name: &str, kind: &str| {
        format!(
            r#"<Override PartName="/word/{name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
        )
    };
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{}{}{}{}</Types>"#,
                part("document.xml", "document.main"),
                part("header1.xml", "header"),
                part("comments.xml", "comments"),
                part("commentsExtended.xml", "commentsExtended"),
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            RELS,
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OFFICE}/header" Target="header1.xml"/><Relationship Id="rId2" Type="{OFFICE}/comments" Target="comments.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>"#
            ),
        ),
        (
            DOCUMENT,
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        ("word/header1.xml", format!("<w:hdr {NS}>{HEADER}</w:hdr>")),
        (
            COMMENTS,
            format!("<w:comments {NS}>{comments}</w:comments>"),
        ),
        (
            "word/commentsExtended.xml",
            format!(
                r#"<w15:commentsEx {NS}><w15:commentEx w15:paraId="1B000000" w15:done="1"/><w15:commentEx w15:paraId="1B000001" w15:paraIdParent="1B000000" w15:done="0"/></w15:commentsEx>"#
            ),
        ),
    ];
    zip(parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect())
}

fn zip(parts: BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

/// `source` with `from`, which must occur, replaced once by `to` in `part`.
fn replaced(source: &[u8], part: &str, from: &str, to: &str) -> Vec<u8> {
    let mut parts = parts(source);
    let xml = String::from_utf8(parts[part].clone()).unwrap();
    assert!(xml.contains(from), "{from}");
    parts.insert(part.to_owned(), xml.replacen(from, to, 1).into_bytes());
    zip(parts)
}

fn core(client: u64) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    EditSessionCore::new(client, host)
}

fn seeded(bytes: &[u8]) -> EditSessionCore {
    let session = core(11);
    session.open_docx(bytes, true, None, None).unwrap();
    session
}

fn joined(bytes: &[u8], client: u64, state: &[u8]) -> EditSessionCore {
    let session = core(client);
    session.open_docx(bytes, false, None, None).unwrap();
    session.load(state).unwrap();
    session
}

fn read(json: String) -> Value {
    serde_json::from_str(&json).unwrap()
}

/// The key of the body paragraph starting with `prefix`.
fn key(session: &EditSessionCore, prefix: &str) -> String {
    read(session.paragraphs("body").unwrap())
        .as_array()
        .unwrap()
        .iter()
        .find(|paragraph| paragraph["text"].as_str().unwrap().starts_with(prefix))
        .unwrap_or_else(|| panic!("no paragraph {prefix}"))["paraId"]
        .as_str()
        .unwrap()
        .to_owned()
}

fn type_at(session: &EditSessionCore, prefix: &str, offset: u32, text: &str) {
    let key = key(session, prefix);
    session
        .insert_text("body", &key, offset, text, None, None)
        .unwrap();
}

/// Deletes from `start` to `end`, each a paragraph prefix and an offset.
fn delete(session: &EditSessionCore, start: (&str, u32), end: (&str, u32)) {
    let (first, last) = (key(session, start.0), key(session, end.0));
    session
        .delete_range("body", &first, start.1, &last, end.1, None, None)
        .unwrap();
}

fn save(session: &EditSessionCore) -> Result<SessionSave, SessionSaveError> {
    session.save_docx(&SessionSaveOptions::default())
}

fn assert_refused(session: &EditSessionCore, label: &str) {
    match save(session) {
        Err(SessionSaveError::Unsupported(Unsupported::Comments)) => {}
        Err(error) => panic!("{label}: {error:?}"),
        Ok(_) => panic!("{label}: saved"),
    }
}

/// Every comment's values and the text it selects, with `|` for a paragraph end and `*` for an
/// embed.
fn comments(session: &EditSessionCore) -> Vec<(Value, Vec<String>)> {
    let doc = docx_edit::EditingDoc::new(99);
    doc.apply_update_v1(&session.encode_state()).unwrap();
    let units: Vec<u16> = doc
        .story_segments("body")
        .unwrap()
        .into_iter()
        .flat_map(|segment| match segment.content {
            SegmentContent::Text(text) => text.encode_utf16().collect(),
            SegmentContent::Pilcrow(_) => vec![u16::from(b'|')],
            SegmentContent::OtherEmbed { .. } => vec![u16::from(b'*')],
        })
        .collect();
    read(session.list_comments().unwrap())
        .as_array()
        .unwrap()
        .iter()
        .map(|comment| {
            let anchors = session.resolve_comment(comment["id"].as_str().unwrap());
            let selected = |anchor: &Value| {
                let at = |end: &str| anchor[end].as_u64().unwrap() as usize;
                String::from_utf16(&units[at("start")..at("end")]).unwrap()
            };
            let anchors = read(anchors.unwrap());
            let selections = anchors.as_array().unwrap().iter().map(selected).collect();
            (comment.clone(), selections)
        })
        .collect()
}

#[test]
fn edits_beside_comments_save_live_and_after_a_restart() {
    let source = source();
    let base = seeded(&source).encode_state();
    let (first, second) = (joined(&source, 12, &base), joined(&source, 13, &base));
    let before = comments(&first);
    assert_eq!(before[0].0["done"], json!(true));
    assert_eq!(before[1].0["parentId"], json!("0"));

    let vector = first.encode_state_vector();
    type_at(&first, "Alpha", 5, " edited");
    type_at(&second, "Eta", 9, " too");
    let tail = [
        first.encode_diff(&vector).unwrap(),
        second.encode_diff(&vector).unwrap(),
    ];
    first.apply_update(&tail[1]).unwrap();
    second.apply_update(&tail[0]).unwrap();
    let recovered = joined(&source, 14, &base);
    for update in &tail {
        recovered.apply_update(update).unwrap();
    }

    let mut expected = parts(&source);
    let xml = String::from_utf8(expected[DOCUMENT].clone()).unwrap();
    let xml = xml
        .replace("Alpha plain", "Alpha edited plain")
        .replace("Eta plain", "Eta plain too");
    expected.insert(DOCUMENT.to_owned(), xml.into_bytes());
    for session in [&first, &second, &recovered] {
        let saved = save(session).unwrap();
        assert_eq!(saved.report.changed_parts, [DOCUMENT]);
        assert_eq!(parts(&saved.bytes), expected);
        assert_eq!(comments(session), comments(&seeded(&saved.bytes)));
        let selections = |comments: Vec<(Value, Vec<String>)>| -> Vec<_> {
            comments.into_iter().map(|(_, selected)| selected).collect()
        };
        assert_eq!(
            selections(comments(session)),
            [
                vec!["marked".to_owned()],
                vec![],
                vec!["start|Epsilon middle*|Zeta".to_owned()],
                vec!["Epsilon middle".to_owned()]
            ]
        );
    }
}

#[test]
fn paragraphs_come_and_go_beside_comments() {
    let source = source();
    let base = seeded(&source).encode_state();
    for (label, edit) in [
        (
            "split",
            (|session| {
                let key = key(session, "Gamma");
                session
                    .split_paragraph("body", &key, 5, None, None)
                    .unwrap();
            }) as fn(&EditSessionCore),
        ),
        ("remove", |session| {
            delete(session, ("Eta", 0), ("Theta", 0))
        }),
    ] {
        let session = joined(&source, 12, &base);
        edit(&session);
        let saved = save(&session).unwrap_or_else(|error| panic!("{label}: {error:?}"));
        assert_eq!(saved.report.changed_parts, [DOCUMENT], "{label}");
        let reopened = seeded(&saved.bytes);
        assert_eq!(comments(&reopened), comments(&session), "{label}");
        assert_eq!(texts(&reopened), texts(&session), "{label}");
    }
}

/// One range of the body paragraph starting with `prefix`.
fn range(session: &EditSessionCore, prefix: &str, start: u32, end: u32) -> Value {
    let key = key(session, prefix);
    json!({ "story": "body", "startPara": key, "startOffset": start, "endPara": key, "endOffset": end })
}

fn add(session: &EditSessionCore, ranges: Value) {
    let date = "2026-01-05T00:00:00Z";
    session
        .add_comment(&ranges.to_string(), "Dee", date, "\"New\"")
        .unwrap();
}

fn patch(session: &EditSessionCore, id: &str, patch: Value) {
    session
        .update_comment_metadata_json(id, &patch.to_string())
        .unwrap();
}

fn remove(session: &EditSessionCore, id: &str) {
    let doc = docx_edit::EditingDoc::new(99);
    doc.apply_update_v1(&session.encode_state()).unwrap();
    let op = RawOp::RemoveComment { id: id.to_owned() };
    doc.apply_raw_ops("body", vec![op], &EditCtx::local("", ""))
        .unwrap();
    let update = doc.encode_diff_v1(&session.encode_state_vector()).unwrap();
    session.apply_update(&update).unwrap();
}

/// What each comment says and selects, by author. Ids and references, which a save adds, are
/// left out, as is the range of a comment whose text is gone.
fn threads(session: &EditSessionCore) -> BTreeMap<String, Value> {
    fn text(body: &Value, found: &mut String) {
        match body {
            Value::String(value) => found.push_str(value),
            Value::Array(values) => values.iter().for_each(|value| text(value, found)),
            Value::Object(fields) => ["content", "text"]
                .iter()
                .filter_map(|key| fields.get(*key))
                .for_each(|value| text(value, found)),
            _ => {}
        }
    }
    let comments = comments(session);
    let author = |id: &Value| {
        let found = comments.iter().find(|(comment, _)| comment["id"] == *id);
        found.map(|(comment, _)| comment["author"].clone())
    };
    comments
        .iter()
        .map(|(comment, selections)| {
            let mut body = String::new();
            text(&comment["body"], &mut body);
            let selected: Vec<String> = selections
                .iter()
                .map(|selection| selection.replace('*', ""))
                .filter(|selection| !selection.is_empty())
                .collect();
            let thread = json!({
                "date": comment["date"],
                "done": comment["done"],
                "parent": author(&comment["parentId"]),
                "body": body,
                "selected": selected,
            });
            (comment["author"].as_str().unwrap().to_owned(), thread)
        })
        .collect()
}

fn texts(session: &EditSessionCore) -> Vec<String> {
    read(session.paragraphs("body").unwrap())
        .as_array()
        .unwrap()
        .iter()
        .map(|paragraph| paragraph["text"].as_str().unwrap().replace('\u{fffc}', ""))
        .collect()
}

fn document(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes)[DOCUMENT].clone()).unwrap()
}

/// The source XML of the fixture's body paragraph `id`.
fn paragraph(document: &str, id: u32) -> &str {
    let start = document
        .find(&format!(r#"<w:p w14:paraId="1A00000{id}">"#))
        .unwrap();
    let end = document[start..].find("</w:p>").unwrap();
    &document[start..start + end + "</w:p>".len()]
}

fn split(session: &EditSessionCore, prefix: &str, at: u32) {
    let key = key(session, prefix);
    session
        .split_paragraph("body", &key, at, None, None)
        .unwrap();
}

fn set_range(session: &EditSessionCore, id: &str, range: Value) {
    session
        .set_comment_ranges(id, &json!([range]).to_string())
        .unwrap();
}

type Edit = fn(&EditSessionCore);

struct Case {
    label: &'static str,
    edit: Edit,
    /// The source paragraphs the save may rewrite, besides the first.
    changed: &'static [u32],
    /// A comment's author, and the text it selects after the edit.
    author: &'static str,
    selected: &'static str,
}

fn case(
    label: &'static str,
    edit: Edit,
    changed: &'static [u32],
    author: &'static str,
    selected: &'static str,
) -> Case {
    Case {
        label,
        edit,
        changed,
        author,
        selected,
    }
}

fn difference<T: Debug + PartialEq>(what: &str, saved: &T, expected: &T) -> Option<String> {
    (saved != expected).then(|| format!("{what}: {saved:?}, expected {expected:?}"))
}

/// Everything a save of `session`, `source` after the edit of `case`, gets wrong.
fn problems(source: &[u8], session: &EditSessionCore, case: &Case) -> Vec<String> {
    let live = threads(session);
    let selected = if case.selected.is_empty() {
        json!([])
    } else {
        json!([case.selected])
    };
    let mut problems = Vec::new();
    problems.extend(difference(
        "the session's selection",
        &live.get(case.author).map(|thread| &thread["selected"]),
        &Some(&selected),
    ));
    let saved = match save(session) {
        Ok(saved) => saved.bytes,
        Err(error) => {
            problems.push(format!("not saved: {error:?}"));
            return problems;
        }
    };
    let (before, after) = (document(source), document(&saved));
    for id in (2..=8).filter(|id| !case.changed.contains(id)) {
        if !after.contains(paragraph(&before, id)) {
            problems.push(format!("paragraph {id} changed"));
        }
    }
    if parts(&saved)["word/header1.xml"] != parts(source)["word/header1.xml"] {
        problems.push("the header changed".to_owned());
    }
    let reopened = core(11);
    if let Err(error) = reopened.open_docx(&saved, true, None, None) {
        problems.push(format!("not reopened: {error:?}"));
        return problems;
    }
    problems.extend(difference("comments", &threads(&reopened), &live));
    problems.extend(difference("text", &texts(&reopened), &texts(session)));
    problems
}

#[test]
fn edits_to_a_comment_or_what_it_covers_are_saved() {
    let source = source();
    let base = seeded(&source).encode_state();
    let cases = [
        case(
            "before the range",
            |s| type_at(s, "Before", 0, "X"),
            &[2],
            "Ann",
            "marked",
        ),
        case(
            "against its start",
            |s| type_at(s, "Before", 7, "X"),
            &[2],
            "Ann",
            "marked",
        ),
        case(
            "inside it",
            |s| type_at(s, "Before", 9, "X"),
            &[2],
            "Ann",
            "maXrked",
        ),
        case(
            "against its end",
            |s| type_at(s, "Before", 13, "X"),
            &[2],
            "Ann",
            "marked",
        ),
        case(
            "surrogates",
            |s| {
                type_at(s, "Before", 9, "𝒳é");
                type_at(s, "Before", 0, "𝒳");
            },
            &[2],
            "Ann",
            "ma𝒳érked",
        ),
        case(
            "part deleted",
            |s| delete(s, ("Before", 9), ("Before", 11)),
            &[2],
            "Ann",
            "maed",
        ),
        case(
            "start deleted",
            |s| delete(s, ("Before", 3), ("Before", 9)),
            &[2],
            "Ann",
            "rked",
        ),
        case(
            "end and reference deleted",
            |s| delete(s, ("Before", 11), ("Before", 16)),
            &[2],
            "Ann",
            "mark",
        ),
        case(
            "text deleted",
            |s| delete(s, ("Before", 7), ("Before", 13)),
            &[2],
            "Ann",
            "",
        ),
        case(
            "after the reference",
            |s| type_at(s, "Zeta", 7, "X"),
            &[6],
            "Di",
            "Epsilon middle",
        ),
        case(
            "middle typing",
            |s| type_at(s, "Epsilon", 3, "X"),
            &[5],
            "Cy",
            "start|EpsXilon middle|Zeta",
        ),
        case(
            "suggestion",
            |s| {
                let key = key(s, "Epsilon");
                let (author, date) = ("Eve".to_owned(), "2026-01-05T00:00:00Z".to_owned());
                s.insert_text("body", &key, 3, "X", Some(author), Some(date))
                    .unwrap();
            },
            &[5],
            "Di",
            "EpsXilon middle",
        ),
        case(
            "middle paragraph removed",
            |s| delete(s, ("Epsilon", 0), ("Zeta", 0)),
            &[5, 6],
            "Cy",
            "start|Zeta",
        ),
        case(
            "paragraphs joined over a start",
            |s| delete(s, ("Delta", 3), ("Epsilon", 3)),
            &[4, 5],
            "Di",
            "ilon middle",
        ),
        case(
            "paragraphs deleted",
            |s| delete(s, ("Gamma", 0), ("Eta", 0)),
            &[3, 4, 5, 6, 7],
            "Cy",
            "",
        ),
        case(
            "split before the range",
            |s| split(s, "Before", 3),
            &[2],
            "Ann",
            "marked",
        ),
        case(
            "split in the range",
            |s| split(s, "Before", 10),
            &[2],
            "Ann",
            "mar|ked",
        ),
        case(
            "split at the reference",
            |s| split(s, "Epsilon", 14),
            &[5],
            "Di",
            "Epsilon middle",
        ),
        case(
            "narrowed",
            |s| set_range(s, "0", range(s, "Before", 7, 10)),
            &[2],
            "Ann",
            "mar",
        ),
        case(
            "moved",
            |s| set_range(s, "0", range(s, "Gamma", 0, 5)),
            &[2, 3],
            "Ann",
            "Gamma",
        ),
        case(
            "reply anchored",
            |s| set_range(s, "1", range(s, "Gamma", 0, 5)),
            &[3],
            "Bo",
            "Gamma",
        ),
        case(
            "added",
            |s| add(s, json!([range(s, "Gamma", 0, 5)])),
            &[3],
            "Dee",
            "Gamma",
        ),
        case(
            "overlapping",
            |s| add(s, json!([range(s, "Before", 2, 10)])),
            &[2],
            "Dee",
            "fore mar",
        ),
        case(
            "removed",
            |s| remove(s, "3"),
            &[5],
            "Cy",
            "start|Epsilon middle|Zeta",
        ),
        case("reply removed", |s| remove(s, "1"), &[], "Ann", "marked"),
        case(
            "reopened",
            |s| patch(s, "0", json!({ "done": false })),
            &[],
            "Ann",
            "marked",
        ),
        case(
            "resolved",
            |s| patch(s, "2", json!({ "done": true })),
            &[],
            "Di",
            "Epsilon middle",
        ),
        case(
            "author cleared",
            |s| patch(s, "0", json!({ "author": "" })),
            &[],
            "",
            "marked",
        ),
        case(
            "body",
            |s| patch(s, "0", json!({ "body": "Other" })),
            &[],
            "Ann",
            "marked",
        ),
        case(
            "reply detached onto text",
            |s| {
                set_range(s, "1", range(s, "Gamma", 0, 5));
                patch(s, "1", json!({ "parentId": null }));
            },
            &[3],
            "Bo",
            "Gamma",
        ),
    ];
    let mut failures = Vec::new();
    for case in &cases {
        let session = joined(&source, 12, &base);
        type_at(&session, "Alpha", 0, "Beside ");
        (case.edit)(&session);
        let recovered = joined(&source, 13, &session.encode_state());
        for (kind, session) in [("live", &session), ("recovered", &recovered)] {
            let problems = problems(&source, session, case).into_iter();
            failures.extend(problems.map(|problem| format!("{}, {kind}: {problem}", case.label)));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

/// The text of the runs of `document` marked `w:noProof`.
fn unproofed(document: &str) -> String {
    document
        .split("<w:r>")
        .filter(|run| run.contains("<w:noProof/>"))
        .flat_map(|run| run.split("<w:t").skip(1))
        .filter_map(|text| text.split_once('>')?.1.split_once('<'))
        .map(|(text, _)| text)
        .collect()
}

#[test]
fn ranges_change_around_a_run_marked_no_proof() {
    let source = replaced(&source(), DOCUMENT, "<w:b/>", "<w:noProof/>");
    let base = seeded(&source).encode_state();
    let cases = [
        case(
            "moved",
            |s| set_range(s, "0", range(s, "Gamma", 0, 5)),
            &[2, 3],
            "Ann",
            "Gamma",
        ),
        case(
            "narrowed",
            |s| set_range(s, "0", range(s, "Before", 7, 10)),
            &[2],
            "Ann",
            "mar",
        ),
        case(
            "overlapped",
            |s| add(s, json!([range(s, "Before", 2, 10)])),
            &[2],
            "Dee",
            "fore mar",
        ),
    ];
    let mut failures = Vec::new();
    for case in &cases {
        let session = joined(&source, 12, &base);
        type_at(&session, "Alpha", 0, "Beside ");
        (case.edit)(&session);
        let recovered = joined(&source, 13, &session.encode_state());
        for (kind, session) in [("live", &session), ("recovered", &recovered)] {
            let mut problems = problems(&source, session, case);
            if let Ok(saved) = save(session) {
                let kept = unproofed(&document(&saved.bytes));
                problems.extend(difference("w:noProof text", &kept, &"marked".to_owned()));
            }
            let problems = problems.into_iter();
            failures.extend(problems.map(|problem| format!("{}, {kind}: {problem}", case.label)));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn markers_follow_the_browser_order() {
    let source = source();
    let session = seeded(&source);
    add(&session, json!([range(&session, "Before", 2, 13)]));
    let saved = document(&save(&session).unwrap().bytes);
    let marked = paragraph(&saved, 2);
    let at = |marker: &str| {
        assert_eq!(marked.matches(marker).count(), 1, "{marker}: {marked}");
        marked.find(marker).unwrap()
    };
    let order = [
        r#"<w:commentRangeStart w:id="4"/>"#,
        START,
        END,
        r#"<w:commentRangeEnd w:id="4"/>"#,
        r#"<w:commentReference w:id="4"/>"#,
        r#"<w:commentReference w:id="0"/>"#,
    ]
    .map(at);
    assert!(order.is_sorted(), "{marked}");

    let session = seeded(&source);
    let ranges = json!([range(&session, "Before", 7, 10)]).to_string();
    session.set_comment_ranges("0", &ranges).unwrap();
    let saved = document(&save(&session).unwrap().bytes);
    let marked = paragraph(&saved, 2);
    assert!(marked.contains(&format!("{END}{REFERENCE}")), "{marked}");
    assert!(
        marked.find("mar<").unwrap() < marked.find(END).unwrap(),
        "{marked}"
    );
    assert!(
        marked.find(REFERENCE).unwrap() < marked.find("ked<").unwrap(),
        "{marked}"
    );
}

#[test]
fn anchors_a_save_cannot_keep_are_refused() {
    let source = source();
    let session = seeded(&source);
    let pieces = json!([range(&session, "Gamma", 0, 3), range(&session, "Eta", 0, 3)]);
    add(&session, pieces);
    assert_refused(&session, "two pieces");
    assert_refused(&joined(&source, 13, &session.encode_state()), "two pieces");

    let session = seeded(&source);
    remove(&session, "0");
    assert_refused(&session, "a reply without its thread");

    let session = seeded(&source);
    patch(&session, "1", json!({ "parentId": null }));
    assert_refused(&session, "a detached reply without a marker");
    assert_refused(
        &joined(&source, 13, &session.encode_state()),
        "a detached reply without a marker",
    );

    let gamma = para(3, &run("Gamma plain"));
    let table = format!(
        "<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{gamma}</w:tc></w:tr></w:tbl>"
    );
    let session = seeded(&replaced(&source, DOCUMENT, &gamma, &table));
    let cell = "body:t0:r0c0";
    let paragraphs = read(session.paragraphs(cell).unwrap());
    let key = &paragraphs[0]["paraId"];
    add(
        &session,
        json!([{ "story": cell, "startPara": key, "startOffset": 0, "endPara": key, "endOffset": 5 }]),
    );
    assert_refused(&session, "a table cell");

    let referenced = replaced(
        &source,
        DOCUMENT,
        &gamma,
        &para(
            3,
            &format!(
                r#"{}<w:r><w:commentReference w:id="1"/></w:r>"#,
                run("Gamma plain")
            ),
        ),
    );
    let unthreaded = replaced(
        &referenced,
        "word/commentsExtended.xml",
        r#"w15:paraIdParent="1B000000" "#,
        "",
    );
    let session = seeded(&unthreaded);
    delete(&session, ("Gamma", 5), ("Gamma", 12));
    assert_refused(&session, "a thread losing its only marker");
}

#[test]
fn a_source_thread_without_a_marker_stays_beside_an_edited_comment() {
    let source = replaced(
        &source(),
        "word/commentsExtended.xml",
        r#"w15:paraIdParent="1B000000" "#,
        "",
    );
    let session = seeded(&source);
    type_at(&session, "Before", 9, "X");
    let saved = save(&session).unwrap();
    assert_eq!(saved.report.changed_parts, [DOCUMENT]);
    assert_eq!(threads(&seeded(&saved.bytes)), threads(&session));
}

#[test]
fn a_source_whose_comments_cannot_be_placed_is_refused() {
    let source = source();
    let in_document = |from: &str, to: &str| replaced(&source, DOCUMENT, from, to);
    let gamma = para(3, &run("Gamma plain"));
    let reply = r#"<w:r><w:commentReference w:id="1"/></w:r>"#;
    let cases = [
        ("dangling start", in_document(END, "")),
        ("dangling end", in_document(START, "")),
        ("unreferenced range", in_document(REFERENCE, "")),
        (
            "undefined marker",
            in_document(
                &gamma,
                &para(
                    3,
                    &format!(r#"{}<w:commentRangeStart w:id="9"/>"#, run("Gamma plain")),
                ),
            ),
        ),
        ("repeated start", in_document(START, &START.repeat(2))),
        (
            "second range",
            in_document(
                &gamma,
                &para(3, &format!("{START}{}{END}", run("Gamma plain"))),
            ),
        ),
        (
            "repeated reference",
            in_document(REFERENCE, &REFERENCE.repeat(2)),
        ),
        (
            "empty range",
            replaced(
                &in_document(&format!("</w:r>{END}"), "</w:r>"),
                DOCUMENT,
                START,
                &format!("{START}{END}"),
            ),
        ),
        (
            "body-level marker",
            in_document(
                &gamma,
                &format!(r#"<w:commentRangeStart w:id="1"/>{gamma}"#),
            ),
        ),
        (
            "table cell",
            in_document(
                &gamma,
                &format!(
                    "<w:tbl><w:tblGrid><w:gridCol/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>",
                    para(3, reply)
                ),
            ),
        ),
        (
            "hyperlink",
            in_document(
                &gamma,
                &para(
                    3,
                    &format!(r#"<w:hyperlink w:anchor="a">{reply}</w:hyperlink>"#),
                ),
            ),
        ),
        (
            "header",
            replaced(
                &source,
                "word/header1.xml",
                HEADER,
                &para(9, &format!("{}{reply}", run("Header"))),
            ),
        ),
        (
            "repeated definition",
            replaced(&source, COMMENTS, r#"w:id="1""#, r#"w:id="0""#),
        ),
        (
            "loose id",
            replaced(&source, COMMENTS, r#"w:id="1""#, r#"w:id="01""#),
        ),
        (
            "no relationship",
            replaced(
                &source,
                RELS,
                &format!(
                    r#"<Relationship Id="rId2" Type="{OFFICE}/comments" Target="comments.xml"/>"#
                ),
                "",
            ),
        ),
    ];
    for (label, bytes) in cases {
        let session = seeded(&bytes);
        assert_eq!(save(&session).unwrap().bytes, bytes, "{label}");
        type_at(&session, "Alpha", 0, "Beside ");
        assert_refused(&session, label);
    }
}

/// `source` without its comment parts, relationships and markers.
fn uncommented(source: &[u8]) -> Vec<u8> {
    let mut parts = parts(source);
    parts.retain(|name, _| !name.starts_with("word/comments"));
    for (name, xml) in &mut parts {
        let mut text = String::from_utf8(xml.clone()).unwrap();
        let tag = match name.as_str() {
            RELS => "<Relationship Id=\"rId",
            "[Content_Types].xml" => "<Override PartName=\"/word/comments",
            DOCUMENT => "<w:comment",
            _ => continue,
        };
        while let Some(at) = text
            .match_indices(tag)
            .map(|(at, _)| at)
            .find(|&at| name != RELS || text[at..].split("/>").next().unwrap().contains("comments"))
        {
            let end = at + text[at..].find("/>").unwrap() + 2;
            text.replace_range(at..end, "");
        }
        *xml = text.into_bytes();
    }
    zip(parts)
}

#[test]
fn a_marker_no_definition_explains_is_refused() {
    let plain = uncommented(&source());
    let session = seeded(&plain);
    assert_eq!(read(session.list_comments().unwrap()), json!([]));
    type_at(&session, "Alpha", 0, "Beside ");
    assert!(save(&session).is_ok(), "no marker, no comment");

    let gamma = para(3, &run("Gamma plain"));
    let marked = |marker: &str| para(3, &format!("{}{marker}", run("Gamma plain")));
    let header = |marker: &str| para(9, &format!("{}{marker}", run("Header")));
    let level = |marker: &str| format!("{marker}{gamma}");
    let reference = r#"<w:r><w:commentReference w:id="0"/></w:r>"#;
    let cases = [
        (
            "header reference",
            "word/header1.xml",
            HEADER,
            header(reference),
        ),
        ("header range", "word/header1.xml", HEADER, header(START)),
        (
            "body reference",
            DOCUMENT,
            gamma.as_str(),
            marked(reference),
        ),
        ("body start", DOCUMENT, gamma.as_str(), marked(START)),
        ("body end", DOCUMENT, gamma.as_str(), marked(END)),
        (
            "outside a paragraph",
            DOCUMENT,
            gamma.as_str(),
            level(START),
        ),
    ];
    for (label, part, from, to) in cases {
        let missing = replaced(&plain, part, from, &to);
        let mut undefined = parts(&source());
        undefined.extend(parts(&missing));
        undefined.insert(
            COMMENTS.to_owned(),
            format!("<w:comments {NS}/>").into_bytes(),
        );
        undefined.insert(RELS.to_owned(), parts(&source())[RELS].clone());
        for (kind, bytes) in [("missing part", missing), ("no definition", zip(undefined))] {
            let label = format!("{label}, {kind}");
            let session = seeded(&bytes);
            assert_eq!(save(&session).unwrap().bytes, bytes, "{label}");
            type_at(&session, "Alpha", 0, "Beside ");
            assert_refused(&session, &label);
            assert_refused(&joined(&bytes, 12, &session.encode_state()), &label);
        }
    }
}

#[test]
fn a_marker_in_a_part_without_an_xml_extension_is_found() {
    let plain = uncommented(&source());
    let mut parts = parts(&plain);
    let header = parts.remove("word/header1.xml").unwrap();
    let marked = String::from_utf8(header).unwrap().replace(
        "</w:p>",
        r#"<w:r><w:commentReference w:id="0"/></w:r></w:p>"#,
    );
    parts.insert("word/header1.dat".to_owned(), marked.into_bytes());
    for name in [RELS, "[Content_Types].xml"] {
        let xml = String::from_utf8(parts[name].clone()).unwrap();
        let xml = xml.replace("header1.xml", "header1.dat");
        parts.insert(name.to_owned(), xml.into_bytes());
    }
    let session = seeded(&zip(parts));
    type_at(&session, "Alpha", 0, "Beside ");
    assert_refused(&session, "header1.dat");
}

#[test]
fn a_reference_without_a_range_stays_in_its_paragraph() {
    let gamma = para(3, &run("Gamma plain"));
    let referenced = para(
        3,
        &format!(
            r#"{}<w:r><w:commentReference w:id="1"/></w:r>"#,
            run("Gamma plain")
        ),
    );
    let bytes = replaced(&source(), DOCUMENT, &gamma, &referenced);
    let session = seeded(&bytes);
    type_at(&session, "Alpha", 0, "Beside ");
    let saved = String::from_utf8(parts(&save(&session).unwrap().bytes)[DOCUMENT].clone()).unwrap();
    assert!(saved.contains(&referenced), "{saved}");
    type_at(&session, "Gamma", 0, "X");
    let saved = save(&session).unwrap().bytes;
    assert_eq!(
        document(&saved)
            .matches(r#"<w:commentReference w:id="1"/>"#)
            .count(),
        1
    );
    assert_eq!(texts(&seeded(&saved)), texts(&session));
    assert_eq!(threads(&seeded(&saved)), threads(&session));
}
