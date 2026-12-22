//! Comment values, replies and Word ids in native saves, read back from the saved parts.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::session::{EditSessionCore, Host};
use fixture::{Package, para, run};
use serde_json::{Value, json};

const COMMENTS: &str = "word/comments.xml";
const EXTENDED: &str = "word/commentsExtended.xml";
const IDS: &str = "word/commentsIds.xml";
const DATE: &str = "2026-03-02T10:00:00Z";
/// An edit, with the value it writes, that a save refuses.
type Refusal = (&'static str, fn(&EditSessionCore, Value), Value);

/// A comment holding markup the model does not read.
const UNKNOWN: &str = r#"<w:comment w:id="3" w:author="Cy" bofx:keep="1"><w:p w14:paraId="61000003"><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>Other</w:t></w:r><w:proofErr w:type="spellStart"/><w14:extra w14:val="1"/></w:p></w:comment>"#;
const UNKNOWN_ROW: &str = r#"<w15:commentEx w15:paraId="6F000001" w15:done="0" w15:extra="x"/>"#;

fn commented(id: u32, text: &str) -> String {
    format!(
        r#"<w:commentRangeStart w:id="{id}"/>{}<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#,
        run(text)
    )
}

/// A resolved comment with a reply, and an unrelated one, with their companion parts.
fn source() -> Vec<u8> {
    let xml = [
        para("60000001", &run("Alpha plain")),
        para("60000002", &commented(1, "marked")),
        para("60000003", &commented(3, "Gamma")),
    ]
    .concat();
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann" w:date="2026-03-01T00:00:00Z" w:initials="A">{}</w:comment><w:comment w:id="2" w:author="Bo">{}</w:comment>{UNKNOWN}</w:comments>"#,
        fixture::namespaces(),
        para("61000001", &run("Remark")),
        para("61000002", &run("Reply")),
    );
    let extended = format!(
        r#"<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="61000001" w15:done="1"/><w15:commentEx w15:paraId="61000002" w15:paraIdParent="61000001" w15:done="0"/>{UNKNOWN_ROW}</w15:commentsEx>"#
    );
    let ids = r#"<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"><w16cid:commentId w16cid:paraId="61000001" w16cid:durableId="51000001"/><w16cid:commentId w16cid:paraId="61000002" w16cid:durableId="51000002"/></w16cid:commentsIds>"#;
    Package::new(&xml)
        .part("comments.xml", "rIdC", "comments", "comments", &comments)
        .part(
            "commentsExtended.xml",
            "rIdE",
            "commentsExtended",
            "commentsExtended",
            &extended,
        )
        .part("commentsIds.xml", "rIdI", "commentsIds", "commentsIds", ids)
        .bytes()
}

fn session(client: u64) -> EditSessionCore {
    EditSessionCore::new(
        client,
        Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0)),
    )
}

fn seeded(source: &[u8]) -> EditSessionCore {
    let session = session(11);
    session.open_docx(source, true, None, None).unwrap();
    session
}

fn joined(source: &[u8], client: u64, state: &[u8]) -> EditSessionCore {
    let session = session(client);
    session.open_docx(source, false, None, None).unwrap();
    session.load(state).unwrap();
    session
}

/// Comments on the first `length` units of the paragraph starting with `prefix`.
fn add(session: &EditSessionCore, prefix: &str, length: u32, body: Value) -> String {
    let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
    let mut paragraphs = paragraphs.as_array().unwrap().iter();
    let found = paragraphs.find(|entry| entry["text"].as_str().unwrap().starts_with(prefix));
    let key = found.unwrap()["paraId"].clone();
    let range = json!([{
        "story": "body", "startPara": key, "startOffset": 0, "endPara": key, "endOffset": length,
    }]);
    let created = session
        .add_comment(&range.to_string(), "Dee", DATE, &body.to_string())
        .unwrap();
    let created: Value = serde_json::from_str(&created).unwrap();
    created["commentId"].as_str().unwrap().to_owned()
}

fn patch(session: &EditSessionCore, id: &str, patch: Value) {
    session
        .update_comment_metadata_json(id, &patch.to_string())
        .unwrap();
}

fn reply(session: &EditSessionCore, parent: &str, text: &str) -> String {
    let id = add(session, "marked", 6, json!(text));
    patch(session, &id, json!({ "parentId": parent }));
    id
}

fn remove(session: &EditSessionCore, id: &str) {
    let ops = json!([{ "op": "removeComment", "id": id }]);
    session.apply_raw_ops("body", &ops.to_string()).unwrap();
}

fn save(session: &EditSessionCore) -> Vec<u8> {
    session
        .save_docx(&SessionSaveOptions::default())
        .unwrap()
        .bytes
}

fn parts(docx: &[u8]) -> BTreeMap<String, String> {
    ooxml_opc::unzip_parts(docx)
        .unwrap()
        .into_iter()
        .filter_map(|(part, bytes)| Some((part, String::from_utf8(bytes).ok()?)))
        .collect()
}

/// Id, author, date, resolution and parent of each comment of `docx` once reopened.
fn threads(docx: &[u8]) -> Vec<(String, String, String, bool, Option<String>)> {
    let comments: Value = serde_json::from_str(&seeded(docx).list_comments().unwrap()).unwrap();
    let text = |value: &Value| value.as_str().map(str::to_owned);
    comments
        .as_array()
        .unwrap()
        .iter()
        .map(|comment| {
            (
                text(&comment["id"]).unwrap(),
                text(&comment["author"]).unwrap(),
                text(&comment["date"]).unwrap(),
                comment["done"].as_bool().unwrap(),
                text(&comment["parentId"]),
            )
        })
        .collect()
}

fn thread(
    id: &str,
    author: &str,
    date: &str,
    done: bool,
    parent: Option<&str>,
) -> (String, String, String, bool, Option<String>) {
    let owned = str::to_owned;
    (
        owned(id),
        owned(author),
        owned(date),
        done,
        parent.map(owned),
    )
}

fn assert_refused(session: &EditSessionCore, label: &str) {
    let state = session.encode_state();
    match session.save_docx(&SessionSaveOptions::default()) {
        Err(SessionSaveError::Unsupported(Unsupported::Comments)) => {}
        Err(error) => panic!("{label}: {error:?}"),
        Ok(_) => panic!("{label}: saved"),
    }
    assert_eq!(session.encode_state(), state, "{label}");
}

#[test]
fn a_reopened_thread_with_a_new_reply_keeps_every_other_comment_byte() {
    let source = source();
    let session = seeded(&source);
    patch(&session, "1", json!({ "done": false }));
    reply(&session, "1", "Agreed & done");
    let saved = save(&session);
    assert_eq!(
        threads(&saved),
        [
            thread("1", "Ann", "2026-03-01T00:00:00Z", false, None),
            thread("2", "Bo", "", false, Some("1")),
            thread("3", "Cy", "", false, None),
            thread("4", "Dee", DATE, false, Some("1")),
        ]
    );
    let (before, after) = (parts(&source), parts(&saved));
    let kept = before[COMMENTS].strip_suffix("</w:comments>").unwrap();
    assert!(after[COMMENTS].starts_with(kept), "{}", after[COMMENTS]);
    assert!(after[COMMENTS].contains("Agreed &amp; done"));
    assert!(after[EXTENDED].contains(UNKNOWN_ROW));
    let ids = before[IDS].strip_suffix("</w16cid:commentsIds>").unwrap();
    assert!(after[IDS].starts_with(ids), "{}", after[IDS]);
}

#[test]
fn a_plain_new_comment_leaves_the_companion_rows_of_the_source() {
    let source = source();
    let session = seeded(&source);
    add(&session, "Alpha", 5, json!("New"));
    let saved = save(&session);
    let (before, after) = (parts(&source), parts(&saved));
    for (part, end) in [
        (EXTENDED, "</w15:commentsEx>"),
        (IDS, "</w16cid:commentsIds>"),
    ] {
        let kept = before[part].strip_suffix(end).unwrap();
        assert!(after[part].starts_with(kept), "{}", after[part]);
    }
    assert_eq!(
        threads(&saved).last(),
        Some(&thread("4", "Dee", DATE, false, None))
    );
}

#[test]
fn deleting_a_thread_leaves_no_record_of_it() {
    let source = source();
    let session = seeded(&source);
    remove(&session, "2");
    remove(&session, "1");
    let saved = save(&session);
    assert_eq!(threads(&saved), [thread("3", "Cy", "", false, None)]);
    let after = parts(&saved);
    assert!(after[COMMENTS].contains(UNKNOWN));
    for (part, xml) in &after {
        for gone in ["61000001", "61000002", "51000001", "51000002"] {
            assert!(!xml.contains(gone), "{part} holds {gone}");
        }
    }
    let body = &after["word/document.xml"];
    assert!(!body.contains(r#"w:id="1""#) && body.contains(r#"<w:commentReference w:id="3"/>"#));
    assert!(after[EXTENDED].contains(UNKNOWN_ROW));
}

#[test]
fn a_first_comment_creates_its_parts_and_the_last_one_leaves_them_empty() {
    let xml = para("60000001", &run("Alpha plain"));
    let source = Package::new(&xml).bytes();
    let session = seeded(&source);
    add(&session, "Alpha", 5, json!("First"));
    let saved = save(&session);
    assert_eq!(threads(&saved), [thread("1", "Dee", DATE, false, None)]);
    let written = parts(&saved);
    let types = &written["[Content_Types].xml"];
    let links = &written["word/_rels/document.xml.rels"];
    for name in [
        "comments.xml",
        "commentsExtended.xml",
        "commentsIds.xml",
        "commentsExtensible.xml",
    ] {
        assert!(written.contains_key(&format!("word/{name}")), "{name}");
        assert_eq!(types.matches(&format!("/word/{name}")).count(), 1, "{name}");
        assert_eq!(links.matches(&format!("\"{name}\"")).count(), 1, "{name}");
    }

    let reopened = seeded(&saved);
    remove(&reopened, "1");
    let emptied = save(&reopened);
    assert!(threads(&emptied).is_empty());
    let emptied = parts(&emptied);
    assert!(!emptied[COMMENTS].contains("<w:comment "));
    assert!(!emptied["word/document.xml"].contains("comment"));
}

#[test]
fn replicas_that_merged_the_same_replies_write_the_same_ids() {
    let source = source();
    let base = seeded(&source).encode_state();
    let (left, right) = (joined(&source, 21, &base), joined(&source, 22, &base));
    reply(&left, "1", "From left");
    reply(&right, "1", "From right");
    let (from_left, from_right) = (left.encode_state(), right.encode_state());
    left.apply_update(&from_right).unwrap();
    right.apply_update(&from_left).unwrap();
    let (left, right) = (parts(&save(&left)), parts(&save(&right)));
    assert!(left[COMMENTS].contains(r#"w:id="4""#) && left[COMMENTS].contains(r#"w:id="5""#));
    assert_eq!(left, right);
}

#[test]
fn an_edited_source_comment_changes_only_what_was_edited() {
    let source = source();
    let session = seeded(&source);
    patch(
        &session,
        "1",
        json!({ "author": "Eve", "date": "2026-03-05T08:00:00Z", "body": "Edited" }),
    );
    let saved = parts(&save(&session));
    let expected = parts(&source)[COMMENTS]
        .replace(r#"w:author="Ann""#, r#"w:author="Eve""#)
        .replace("2026-03-01T00:00:00Z", "2026-03-05T08:00:00Z")
        .replace("Remark", "Edited");
    assert_eq!(saved[COMMENTS], expected);
    assert_eq!(saved[EXTENDED], parts(&source)[EXTENDED]);
}

#[test]
fn a_reply_to_a_comment_without_a_paragraph_id_gives_it_one() {
    let xml = para("60000001", &commented(1, "marked"));
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann"><w:p>{}</w:p></w:comment></w:comments>"#,
        fixture::namespaces(),
        run("Remark"),
    );
    let source = Package::new(&xml)
        .part("comments.xml", "rIdC", "comments", "comments", &comments)
        .bytes();
    let session = seeded(&source);
    reply(&session, "1", "Reply");
    let saved = save(&session);
    assert_eq!(
        threads(&saved),
        [
            thread("1", "Ann", "", false, None),
            thread("2", "Dee", DATE, false, Some("1")),
        ]
    );
    assert_eq!(parts(&save(&session)), parts(&saved));
}

#[test]
fn a_foreign_element_in_another_comment_refuses_the_edit() {
    let mut parts = ooxml_opc::unzip_parts(&source()).unwrap();
    let (_, comments) = parts.iter_mut().find(|(part, _)| part == COMMENTS).unwrap();
    let xml = String::from_utf8(comments.clone()).unwrap();
    let foreign = xml.replace(r#"<w14:extra w14:val="1"/>"#, "<bofx:mark/>");
    assert_ne!(foreign, xml);
    *comments = foreign.into_bytes();
    let session = seeded(&ooxml_opc::rezip_parts(&parts).unwrap());
    patch(&session, "1", json!({ "done": false }));
    match session.save_docx(&SessionSaveOptions::default()) {
        Err(SessionSaveError::Unsupported(Unsupported::Part { part })) => {
            assert_eq!(part, COMMENTS);
        }
        Err(error) => panic!("{error:?}"),
        Ok(_) => panic!("the element could be read differently once spliced"),
    }
}

#[test]
fn values_a_save_could_not_keep_are_refused() {
    let source = source();
    let table = json!([{ "type": "table", "rows": [] }]);
    let struck = json!([{
        "type": "paragraph", "formatting": {},
        "content": [{
            "type": "run", "formatting": { "strike": true },
            "content": [{ "type": "text", "text": "x" }],
        }],
    }]);
    let cases: [Refusal; 6] = [
        (
            "dangling parent",
            |s, _| drop(reply(s, "99", "x")),
            Value::Null,
        ),
        ("orphaned reply", |s, _| remove(s, "1"), Value::Null),
        (
            "cycle",
            |s, _| {
                let id = reply(s, "1", "x");
                patch(s, "1", json!({ "parentId": id }));
            },
            Value::Null,
        ),
        (
            "local time zone",
            |s, date| {
                let id = add(s, "Alpha", 5, json!("x"));
                patch(s, &id, json!({ "date": date }));
            },
            json!("2026-03-02T10:00:00+02:00"),
        ),
        ("table", |s, body| drop(add(s, "Alpha", 5, body)), table),
        ("strike", |s, body| drop(add(s, "Alpha", 5, body)), struck),
    ];
    for (label, edit, value) in cases {
        let session = seeded(&source);
        edit(&session, value);
        assert_refused(&session, label);
    }
}
