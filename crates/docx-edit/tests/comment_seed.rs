//! Source comment metadata in the seeded state, on every replica that reads it.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use std::sync::Arc;

use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{
    EditCtx, EditingDoc, Position, RawOp, seed_from_docx, seed_from_docx_with_generation,
};
use fixture::{Package, para, run};
use serde_json::{Value, json};
use yrs::updates::decoder::Decode;
use yrs::{Any, Doc, Map, MapRef, Out, ReadTxn, Transact, Update};

const DATE: &str = "2026-03-01T00:00:00Z";

/// A resolved comment with a rich body, a reply without a range of its own, a comment that states
/// neither date nor status, and one no text refers to.
fn package() -> Vec<u8> {
    package_with(true)
}

fn package_with(comment_parts: bool) -> Vec<u8> {
    let anchored = |id: u32, text: &str| {
        format!(
            r#"<w:commentRangeStart w:id="{id}"/>{}<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#,
            run(text)
        )
    };
    let xml = [
        para("60000001", &anchored(1, "Annotated")),
        para("60000002", &anchored(3, "Plain")),
        para("60000003", &run("Elsewhere")),
    ]
    .concat();
    let themed = r#"<w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w:b/></w:rPr><w:t>Bold remark</w:t></w:r>"#;
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann" w:date="{DATE}">{}</w:comment><w:comment w:id="2" w:author="Bo" w:date="{DATE}">{}</w:comment><w:comment w:id="3" w:author="Cy">{}</w:comment><w:comment w:id="4" w:author="Di">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("61000001", themed),
        para("61000002", &run("Reply")),
        para("61000003", &run("Undated")),
        para("61000004", &run("Unreferenced")),
    );
    let extended = r#"<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="61000001" w15:done="1"/><w15:commentEx w15:paraId="61000002" w15:paraIdParent="61000001" w15:done="0"/></w15:commentsEx>"#;
    let package = Package::new(&xml);
    if !comment_parts {
        return package.bytes();
    }
    package
        .part(
            "comments.xml",
            "rIdComments",
            "comments",
            "comments",
            &comments,
        )
        .part(
            "commentsExtended.xml",
            "rIdExtended",
            "commentsExtended",
            "commentsExtended",
            extended,
        )
        .bytes()
}

fn core(client: u64) -> EditSessionCore {
    EditSessionCore::new(
        client,
        Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0)),
    )
}

fn seeded(bytes: &[u8], client: u64) -> EditSessionCore {
    let session = core(client);
    session.open_docx(bytes, true, None, None).unwrap();
    session
}

fn joined(bytes: &[u8], client: u64, state: &[u8]) -> EditSessionCore {
    let session = core(client);
    session.open_docx(bytes, false, None, None).unwrap();
    session.load(state).unwrap();
    session
}

fn listed(session: &EditSessionCore) -> Value {
    serde_json::from_str(&session.list_comments().unwrap()).unwrap()
}

/// The comment stories of the structured export: metadata, anchors and blocks.
fn exported(session: &EditSessionCore) -> Vec<Value> {
    let read: Value = serde_json::from_str(
        &session
            .export_structured_json(r#"{"revisionView":"accepted","stories":["comments"]}"#)
            .unwrap(),
    )
    .unwrap();
    assert_eq!(read["ok"], true, "{read}");
    read["content"]["stories"].as_array().unwrap().clone()
}

fn update(session: &EditSessionCore, id: &str, patch: Value) {
    session
        .update_comment_metadata_json(id, &patch.to_string())
        .unwrap();
}

#[test]
fn a_seed_holds_the_source_metadata_and_every_reader_agrees() {
    let bytes = package();
    let seed = seeded(&bytes, 11);
    let list = listed(&seed);
    let field = |at: usize, key: &str| list[at][key].clone();
    assert_eq!(list.as_array().unwrap().len(), 4);
    assert_eq!(
        [
            field(0, "author"),
            field(0, "date"),
            field(0, "done"),
            field(0, "parentId")
        ],
        [json!("Ann"), json!(DATE), json!(true), Value::Null]
    );
    assert_eq!(
        [field(1, "author"), field(1, "done"), field(1, "parentId")],
        [json!("Bo"), json!(false), json!("1")]
    );
    for unanchored in ["2", "4"] {
        assert_eq!(seed.resolve_comment(unanchored).unwrap(), "[]");
    }
    let text = &field(0, "body")[0]["content"][0]["content"][0]["text"];
    assert_eq!(text, "Bold remark");

    let state = seed.encode_state();
    let browser = joined(&bytes, 12, &state);
    let recovered = joined(&bytes, 13, &browser.encode_state());
    let by_update = core(14);
    by_update.open_docx(&bytes, false, None, None).unwrap();
    by_update.apply_update(&state).unwrap();
    for replica in [&browser, &recovered, &by_update] {
        assert_eq!(listed(replica), list);
        assert_eq!(exported(replica), exported(&seed));
        assert_eq!(replica.encode_state(), state, "joining writes nothing");
    }
}

fn stored_any<T: ReadTxn>(comment: &MapRef, txn: &T, key: &str) -> Option<Any> {
    match comment.get(txn, key)? {
        Out::Any(value) => Some(value),
        _ => None,
    }
}

#[test]
fn absent_fields_stay_apart_from_cleared_ones() {
    let bytes = package();
    let seed = seeded(&bytes, 21);
    let stored = |session: &EditSessionCore, id: &str, key: &str| -> Option<Any> {
        let doc = Doc::new();
        let comments = doc.get_or_insert_map("comments");
        let mut txn = doc.transact_mut();
        txn.apply_update(Update::decode_v1(&session.encode_state()).unwrap())
            .unwrap();
        let comment: MapRef = comments.get(&txn, id)?.cast().ok()?;
        stored_any(&comment, &txn, key)
    };
    for key in ["date", "done", "parentId"] {
        assert_eq!(stored(&seed, "3", key), None, "{key}");
    }
    let browser = joined(&bytes, 22, &seed.encode_state());
    update(&browser, "1", json!({ "done": false, "date": "" }));
    update(&browser, "2", json!({ "body": null }));
    update(&browser, "3", json!({ "done": false }));
    let recovered = joined(&bytes, 23, &browser.encode_state());
    for replica in [&browser, &recovered] {
        assert_eq!(stored(replica, "1", "done"), Some(Any::Bool(false)));
        assert_eq!(stored(replica, "1", "date"), Some(Any::String("".into())));
        assert_eq!(stored(replica, "3", "done"), Some(Any::Bool(false)));
        let exported = exported(replica);
        assert!(
            exported[0]["comment"]["resolved"] == false,
            "a reopened thread stays reopened"
        );
        assert!(
            exported[0]["comment"]["date"].is_null(),
            "a cleared date stays cleared"
        );
        assert_eq!(exported[0]["comment"]["author"], "Ann");
        assert_eq!(exported[1]["comment"]["author"], "Bo");
        assert_eq!(
            exported[1]["blocks"],
            json!([]),
            "a cleared body stays cleared"
        );
        assert_eq!(listed(replica)[1]["body"], json!([]));
    }
}

#[test]
fn concurrent_comment_edits_converge_through_a_restart() {
    let bytes = package();
    let state = seeded(&bytes, 31).encode_state();
    let (first, second) = (joined(&bytes, 32, &state), joined(&bytes, 33, &state));
    update(&first, "1", json!({ "done": false }));
    update(&second, "2", json!({ "author": "Bea" }));
    let exchange = |from: &EditSessionCore, to: &EditSessionCore| {
        to.apply_update(&from.encode_diff(&to.encode_state_vector()).unwrap())
            .unwrap();
    };
    exchange(&first, &second);
    exchange(&second, &first);
    let restarted = joined(&bytes, 34, &first.encode_state());
    for replica in [&first, &second, &restarted] {
        let list = listed(replica);
        assert_eq!(list[0]["done"], json!(false));
        assert_eq!(list[1]["author"], json!("Bea"));
        assert_eq!(list[1]["parentId"], json!("1"));
        assert_eq!(list, listed(&first));
        assert_eq!(exported(replica), exported(&first));
    }
}

#[test]
fn a_removed_reply_is_not_read_from_the_source_again() {
    let bytes = package();
    let doc = EditingDoc::new(41);
    seed_from_docx(&doc, &bytes).unwrap();
    doc.apply_raw_ops(
        "body",
        vec![RawOp::RemoveComment { id: "2".to_owned() }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    let recovered = joined(&bytes, 42, &doc.encode_state_as_update_v1());
    let ids: Vec<_> = exported(&recovered)
        .iter()
        .map(|story| story["comment"]["id"].as_str().unwrap().to_owned())
        .collect();
    assert_eq!(ids, ["1", "3", "4"]);
}

#[test]
fn equal_seeds_are_equal_bytes_and_text_edits_keep_comments() {
    let bytes = package();
    let seed = |client| {
        let doc = EditingDoc::new(client);
        seed_from_docx_with_generation(&doc, &bytes, "fixed").unwrap();
        doc
    };
    let first = seed(51);
    let state = first.encode_state_as_update_v1();
    assert_eq!(seed(51).encode_state_as_update_v1(), state);
    let browser = joined(&bytes, 52, &state);
    let before = listed(&browser);
    let peer = EditingDoc::new(53);
    peer.apply_update_v1(&state).unwrap();
    peer.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "New ",
        docx_edit::FormatPolicy::Inherit,
    )
    .unwrap();
    browser
        .apply_update(&peer.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(listed(&browser), before);
}

/// State as releases before real comment metadata seeded it: placeholders for the anchored
/// comments, nothing for the others and no marker.
fn placeholder_state() -> Vec<u8> {
    let doc = EditingDoc::new(61);
    seed_from_docx(&doc, &package_with(false)).unwrap();
    let placeholder = |id: &str, start, end| RawOp::SetComment {
        id: id.to_owned(),
        ranges: vec![(start, end)],
        author: String::new(),
        date: String::new(),
        body: Any::Null,
    };
    let ops = vec![placeholder("1", 0, 9), placeholder("3", 11, 16)];
    doc.apply_raw_ops("body", ops, &EditCtx::local("", ""))
        .unwrap();
    doc.encode_state_as_update_v1()
}

#[test]
fn placeholder_state_still_reads_the_source() {
    let bytes = package();
    let legacy = placeholder_state();
    let replica = joined(&bytes, 63, &legacy);
    assert_eq!(listed(&replica)[0]["author"], "");
    assert_eq!(listed(&replica)[0]["body"], Value::Null);
    assert_eq!(exported(&replica), exported(&seeded(&bytes, 62)));
    update(&replica, "1", json!({ "done": false }));
    let peer = joined(&bytes, 64, &legacy);
    update(&peer, "1", json!({ "author": "Bea" }));
    assert_eq!(exported(&peer)[0]["comment"]["author"], "Bea");
    assert_eq!(exported(&peer)[0]["comment"]["resolved"], true);
}

#[test]
fn the_marker_client_cannot_edit() {
    let reserved = (1 << 53) - (1 << 49);
    let bytes = package();
    let session = core(reserved);
    let refused = |error: String| assert!(error.contains("is reserved"), "{error}");
    refused(
        session
            .open_docx(&bytes, true, None, None)
            .unwrap_err()
            .to_string(),
    );
    let state = seeded(&bytes, 81).encode_state();
    refused(session.load(&state).unwrap_err().to_string());
    refused(session.apply_update(&state).unwrap_err().to_string());
}

#[test]
fn a_replica_refuses_any_other_change_to_the_seed_version() {
    let bytes = package();
    let state = seeded(&bytes, 71).encode_state();
    let replica = joined(&bytes, 72, &state);
    let unseeded = core(73);
    unseeded.open_docx(&bytes, false, None, None).unwrap();
    // The writer's clock is past zero, so its update names state an empty document lacks.
    let write = |edit: &dyn Fn(&MapRef, &mut yrs::TransactionMut)| {
        let peer = Doc::with_client_id(74);
        let session = peer.get_or_insert_map("session");
        let mut txn = peer.transact_mut();
        txn.apply_update(Update::decode_v1(&state).unwrap())
            .unwrap();
        session.insert(&mut txn, "other", true);
        let seen = txn.state_vector();
        edit(&session, &mut txn);
        let incremental = txn.encode_state_as_update_v1(&seen);
        (
            incremental,
            txn.encode_state_as_update_v1(&yrs::StateVector::default()),
        )
    };
    let refused = |update: &[u8], case: &str| {
        for session in [&replica, &unseeded] {
            let (state, vector) = (session.encode_state(), session.encode_state_vector());
            let error = session.apply_update(update).unwrap_err().to_string();
            assert!(error.contains("comment seed version"), "{case}: {error}");
            assert!(session.apply_update_chunks(&[update.to_vec()]).is_err());
            assert!(session.load(update).is_err(), "{case}");
            assert_eq!(session.encode_state(), state, "{case}");
            assert_eq!(session.encode_state_vector(), vector, "{case}");
            assert!(!session.has_pending_update(), "{case}");
        }
    };
    for key in [
        "commentSeed:2",
        "commentSeed:1x",
        "commentSeed:12",
        "commentSeed:",
    ] {
        let (incremental, full) = write(&|session, txn| {
            session.insert(txn, key, true);
        });
        refused(&incremental, key);
        refused(&full, key);
    }
    let (incremental, full) = write(&|session, txn| {
        session.insert(txn, "commentSeed:1", false);
    });
    refused(&incremental, "overwritten");
    refused(&full, "overwritten");
    let (incremental, full) = write(&|session, txn| {
        session.remove(txn, "commentSeed:1");
    });
    refused(&incremental, "removed");
    refused(&full, "removed");

    let (mention, _) = write(&|session, txn| {
        session.insert(txn, "note", "commentSeed:2");
    });
    let missing = write(&|_, _| {}).1;
    replica.apply_update(&missing).unwrap();
    replica.apply_update(&mention).unwrap();
    assert!(!replica.has_pending_update());
    unseeded.load(&state).unwrap();
    assert_eq!(listed(&unseeded), listed(&replica));
}
