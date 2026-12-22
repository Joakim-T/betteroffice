use docx_edit::save::session::{SessionSaveError, SessionSaveOptions};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, StoryRange, seed_from_docx};
use yrs::{ReadTxn, Transact};

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use fixture::{Package, para, run};

fn source() -> Vec<u8> {
    let first = para("1A000001", &run("Alpha"));
    Package::new(&format!("{first}{}", para("1A000002", &run("Beta")))).bytes()
}

fn open(client_id: u64, bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(client_id);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn ctx() -> EditCtx {
    EditCtx::local("Editor", "2026-01-01T00:00:00Z")
}

fn insert(doc: &EditingDoc, index: u32, text: &str) {
    let at = Position::new("body", index);
    doc.insert_text(&ctx(), at, text, FormatPolicy::Inherit)
        .unwrap();
}

fn texts(doc: &EditingDoc) -> Vec<String> {
    let paragraphs = doc.paragraphs("body").unwrap();
    paragraphs.into_iter().map(|p| p.text).collect()
}

fn peer_of(doc: &EditingDoc) -> EditingDoc {
    let peer = EditingDoc::new(7005);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    peer
}

/// Both save entrances refuse, with and without a stamp, and leave the session as it was.
fn assert_refused(doc: &EditingDoc) {
    assert!(doc.holds_pending_update());
    let state = doc.encode_state_as_update_v1();
    let version = doc.version();
    let stamped = SessionSaveOptions {
        modified_by: Some("Editor".to_owned()),
        ..Default::default()
    };
    for options in [SessionSaveOptions::default(), stamped] {
        let saved = doc.save_docx_with_options(&options).map(|_| ());
        let request = doc.save_docx_request(&options).map(|_| ());
        for result in [saved, request] {
            assert!(
                matches!(result, Err(SessionSaveError::PendingUpdate)),
                "{result:?}"
            );
        }
    }
    assert!(doc.holds_pending_update());
    assert_eq!(doc.version(), version);
    assert_eq!(doc.encode_state_as_update_v1(), state);
}

fn assert_saves(doc: &EditingDoc, expected: [&str; 2]) {
    assert!(!doc.holds_pending_update());
    assert_eq!(texts(doc), expected);
    assert!(
        doc.save_docx_request(&SessionSaveOptions::default())
            .unwrap()
            .is_some()
    );
    assert_eq!(texts(&open(9, &doc.save_docx().unwrap().bytes)), expected);
}

#[test]
fn edits_against_another_seed_are_not_saved_as_the_source() {
    let source = source();
    let old = open(7, &source);
    let seeded = old.encode_state_vector_v1();
    insert(&old, 5, " edited");
    let edits = old.encode_diff_v1(&seeded).unwrap();

    let reseeded = open(8, &source);
    assert_eq!(reseeded.save_docx().unwrap().bytes, source);
    reseeded.apply_update_v1(&edits).unwrap();
    assert_eq!(texts(&reseeded), ["Alpha", "Beta"]);
    assert_refused(&reseeded);
}

#[test]
fn a_missing_predecessor_refuses_saves_until_it_arrives() {
    for (edited, expected) in [(false, "Alpha"), (true, "Alpha!")] {
        let doc = open(7, &source());
        if edited {
            insert(&doc, 5, "!");
        }
        let peer = peer_of(&doc);
        let start = expected.len() as u32 + 1;
        let before = peer.encode_state_vector_v1();
        insert(&peer, start, "one ");
        let first = peer.encode_diff_v1(&before).unwrap();
        let known = peer.encode_state_vector_v1();
        insert(&peer, start + 4, "two ");

        doc.apply_update_v1(&peer.encode_diff_v1(&known).unwrap())
            .unwrap();
        assert!(doc.yrs_doc().transact().store().pending_update().is_some());
        assert_refused(&doc);

        doc.apply_update_v1(&first).unwrap();
        assert_saves(&doc, [expected, "one two Beta"]);
    }
}

#[test]
fn a_deletion_of_missing_text_refuses_saves_until_the_text_arrives() {
    for (edited, expected) in [(false, "Alpha"), (true, "Alpha!")] {
        let doc = open(7, &source());
        if edited {
            insert(&doc, 5, "!");
        }
        let peer = peer_of(&doc);
        let start = expected.len() as u32 + 1;
        let before = peer.encode_state_vector_v1();
        insert(&peer, start, "one two ");
        let first = peer.encode_diff_v1(&before).unwrap();
        let known = peer.encode_state_vector_v1();
        peer.delete_range(&ctx(), StoryRange::new("body", start + 4, start + 8))
            .unwrap();

        doc.apply_update_v1(&peer.encode_diff_v1(&known).unwrap())
            .unwrap();
        {
            let txn = doc.yrs_doc().transact();
            assert!(txn.store().pending_update().is_none());
            assert!(txn.store().pending_ds().is_some());
        }
        assert_refused(&doc);

        doc.apply_update_v1(&first).unwrap();
        assert_saves(&doc, [expected, "one Beta"]);
    }
}
