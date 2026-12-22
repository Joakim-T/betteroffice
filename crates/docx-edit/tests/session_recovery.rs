//! Restoring a session from its source, seed, checkpoint and committed batches.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use std::collections::BTreeMap;
use std::sync::Arc;

use docx_edit::save::session::SessionSaveOptions;
use docx_edit::session::recovery::{
    CommittedBatch, RecoveryError, RecoveryHead, RecoveryInput, RecoveryOpening, SavedSnapshot,
    SnapshotError,
};
use docx_edit::session::{EditSessionCore, Host};
use fixture::{Package, para, run};
use serde_json::Value;
use yrs::types::text::YChange;
use yrs::updates::decoder::Decode;
use yrs::{Any, ClientID, Doc, Map, Out, ReadTxn, StateVector, Text, Transact, Update};

const GENERATION: &str = "draft-1";
const OWNER: u64 = 1001;

fn source() -> Vec<u8> {
    let xml = [
        para("60000001", &run("Alpha plain")),
        para(
            "60000002",
            &format!(
                r#"{}<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
                run("Before "),
                run("marked")
            ),
        ),
        para("60000003", &run("Gamma plain")),
        para("60000004", &run("Delta plain")),
    ]
    .concat();
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann" w:date="2026-03-01T00:00:00Z">{}</w:comment><w:comment w:id="2" w:author="Bo">{}</w:comment></w:comments>"#,
        fixture::namespaces(),
        para("61000001", &run("Remark")),
        para("61000002", &run("Reply")),
    );
    let extended = r#"<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="61000001" w15:done="1"/><w15:commentEx w15:paraId="61000002" w15:paraIdParent="61000001" w15:done="0"/></w15:commentsEx>"#;
    Package::new(&xml)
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

fn host() -> Host {
    Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0))
}

fn browser(source: &[u8], seed: &[u8], client: u64) -> EditSessionCore {
    let session = EditSessionCore::new(client, host());
    session.open_docx(source, false, None, None).unwrap();
    session.load(seed).unwrap();
    session
}

fn drain(session: &EditSessionCore) -> Vec<(bool, Vec<u8>)> {
    std::iter::from_fn(|| {
        let event = session.drain_update_event();
        (!event.is_empty()).then(|| (event[0] == 1, event[1..].to_vec()))
    })
    .collect()
}

/// The host: durable storage and the current owner.
struct Server {
    source: Vec<u8>,
    opening: RecoveryOpening,
    owner: EditSessionCore,
    client: u64,
    log: Vec<CommittedBatch>,
    head: RecoveryHead,
    checkpoint: Option<(u64, Vec<u8>)>,
}

impl Server {
    fn open() -> Self {
        Self::over(source())
    }

    fn over(source: Vec<u8>) -> Self {
        let opening = EditSessionCore::prepare_recovery(&source, GENERATION).unwrap();
        let mut owner =
            EditSessionCore::restore(OWNER, host(), first_input(&source, &opening)).unwrap();
        owner.start_update_event_observation().unwrap();
        Self {
            head: opening.head,
            source,
            opening,
            owner,
            client: OWNER,
            log: Vec::new(),
            checkpoint: None,
        }
    }

    fn browser(&self, client: u64) -> EditSessionCore {
        browser(&self.source, &self.opening.seed, client)
    }

    /// Applies `input` and returns the batch to commit and whether each update was remote.
    fn apply(&self, input: &[Vec<u8>]) -> (CommittedBatch, Vec<bool>) {
        self.owner.check_remote_batch(input).unwrap();
        for update in input {
            self.owner.apply_update(update).unwrap();
        }
        let (remote, updates) = drain(&self.owner).into_iter().unzip();
        let batch = CommittedBatch {
            sequence: self.head.sequence + 1,
            owner_client_id: self.client,
            updates,
        };
        (batch, remote)
    }

    fn commit(&mut self, input: &[Vec<u8>]) -> Vec<bool> {
        let (batch, remote) = self.apply(input);
        self.head = self.head.advance(&batch).unwrap();
        assert_eq!(
            self.owner.record_committed_batch(&batch).unwrap(),
            self.head
        );
        self.log.push(batch);
        remote
    }

    fn save_checkpoint(&mut self) {
        let bytes = self.owner.encode_recovery_checkpoint().unwrap();
        self.checkpoint = Some((self.head.sequence, bytes));
    }

    fn input(&self) -> RecoveryInput<'_> {
        let after = self.checkpoint.as_ref().map_or(0, |(at, _)| *at as usize);
        RecoveryInput {
            checkpoint: self.checkpoint.as_ref().map(|(_, bytes)| bytes.as_slice()),
            tail: &self.log[after..],
            end: self.head,
            ..first_input(&self.source, &self.opening)
        }
    }

    fn restore(&self, client: u64) -> Result<EditSessionCore, RecoveryError> {
        EditSessionCore::restore(client, host(), self.input())
    }
}

fn first_input<'a>(source: &[u8], opening: &'a RecoveryOpening) -> RecoveryInput<'a> {
    RecoveryInput {
        generation: GENERATION,
        source: source.to_vec(),
        seed: &opening.seed,
        record: &opening.record,
        checkpoint: None,
        tail: &[],
        end: opening.head,
    }
}

fn refused(result: Result<EditSessionCore, RecoveryError>) -> &'static str {
    match result {
        Ok(_) => "restored",
        Err(error) => error.code(),
    }
}

fn paragraphs(session: &EditSessionCore) -> Value {
    serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap()
}

fn key(session: &EditSessionCore, prefix: &str) -> String {
    let paragraphs = paragraphs(session);
    let paragraph = paragraphs
        .as_array()
        .unwrap()
        .iter()
        .find(|paragraph| paragraph["text"].as_str().unwrap().starts_with(prefix));
    paragraph.unwrap()["paraId"].as_str().unwrap().to_owned()
}

/// Runs `edit` and returns the update it made.
fn edit(session: &EditSessionCore, edit: impl FnOnce(&EditSessionCore)) -> Vec<u8> {
    let before = session.encode_state_vector();
    edit(session);
    session.encode_diff(&before).unwrap()
}

fn typed(session: &EditSessionCore, prefix: &str, offset: u32, text: &str) -> Vec<u8> {
    edit(session, |session| {
        let key = key(session, prefix);
        session
            .insert_text("body", &key, offset, text, None, None)
            .unwrap();
    })
}

fn split(session: &EditSessionCore, prefix: &str, offset: u32) -> Vec<u8> {
    edit(session, |session| {
        let key = key(session, prefix);
        session
            .split_paragraph("body", &key, offset, None, None)
            .unwrap();
    })
}

fn deleted(session: &EditSessionCore, prefix: &str, from: u32, to: u32) -> Vec<u8> {
    edit(session, |session| {
        let key = key(session, prefix);
        session
            .delete_range("body", &key, from, &key, to, None, None)
            .unwrap();
    })
}

/// One browser formats text another deletes, leaving formatting around nothing, which the owner
/// removes.
fn orphaned_formatting(ada: &EditSessionCore, bo: &EditSessionCore) -> [Vec<u8>; 2] {
    let bold = edit(ada, |ada| {
        let key = key(ada, "Delta");
        let delta = r#"{"bold":true}"#;
        ada.format_range("body", &key, 6, &key, 9, delta, None, None)
            .unwrap();
    });
    [bold, deleted(bo, "Delta", 6, 9)]
}

fn saved_parts(session: &EditSessionCore) -> BTreeMap<String, Vec<u8>> {
    let saved = session.save_docx(&SessionSaveOptions::default()).unwrap();
    ooxml_opc::unzip_parts(&saved.bytes)
        .unwrap()
        .into_iter()
        .collect()
}

fn assert_same(restored: &EditSessionCore, live: &EditSessionCore) {
    assert_eq!(restored.encode_state(), live.encode_state());
    assert_eq!(
        restored.paragraph_identities().unwrap(),
        live.paragraph_identities().unwrap()
    );
    assert_eq!(
        restored.list_comments().unwrap(),
        live.list_comments().unwrap()
    );
    assert_eq!(
        restored.resolve_comment("1").unwrap(),
        live.resolve_comment("1").unwrap()
    );
}

fn clock(session: &EditSessionCore, client: u64) -> u32 {
    StateVector::decode_v1(&session.encode_state_vector())
        .unwrap()
        .get(&ClientID::new(client))
}

#[test]
fn a_restored_session_continues_the_committed_one_without_writing() {
    let mut server = Server::open();
    let saved = server.owner.save_docx(&SessionSaveOptions::default());
    assert_eq!(saved.unwrap().bytes, server.source, "nothing is edited yet");

    let (ada, bo) = (server.browser(21), server.browser(22));
    let splits = [split(&ada, "Gamma", 3), split(&bo, "Gamma", 5)];
    server.commit(&splits[..1]);
    let remote = server.commit(&splits[1..]);
    assert!(remote.contains(&false), "a duplicated identity is repaired");
    assert!(clock(&server.owner, OWNER) > 0);
    server.save_checkpoint();

    let formats = orphaned_formatting(&ada, &bo);
    server.commit(&formats[..1]);
    let remote = server.commit(&formats[1..]);
    assert!(remote.contains(&false), "redundant formatting is removed");
    let residual = Update::decode_v1(server.log.last().unwrap().updates.last().unwrap()).unwrap();
    assert!(residual.insertions(true).is_empty() && !residual.delete_set().is_empty());
    server.commit(&[typed(&ada, "Alpha", 5, " edited")]);

    let with_checkpoint = server.restore(1002).unwrap();
    let checkpoint = server.checkpoint.take();
    let from_seed = server.restore(1003).unwrap();
    for (restored, client) in [(&with_checkpoint, 1002), (&from_seed, 1003)] {
        assert_same(restored, &server.owner);
        assert_eq!(clock(restored, client), 0);
        assert!(!restored.has_pending_update());
        assert_eq!(restored.recovery_head(), Some(server.head));
        assert_eq!(saved_parts(restored), saved_parts(&server.owner));
    }

    server.checkpoint = checkpoint;
    server.owner = with_checkpoint;
    server.owner.start_update_event_observation().unwrap();
    server.client = 1002;
    assert!(drain(&server.owner).is_empty());
    server.commit(&[typed(&bo, "Alpha", 0, "New ")]);
    server.save_checkpoint();
    let again = server.restore(1004).unwrap();
    assert_same(&again, &server.owner);
    assert_eq!(refused(server.restore(OWNER)), "client-in-use");
    assert_eq!(refused(server.restore(1002)), "client-in-use");
}

#[test]
fn an_owners_own_edits_save_alike_after_a_restart() {
    let mut server = Server::open();
    let commit_own = |server: &mut Server| {
        let batch = CommittedBatch {
            sequence: server.head.sequence + 1,
            owner_client_id: server.client,
            updates: drain(&server.owner)
                .into_iter()
                .map(|(_, update)| update)
                .collect(),
        };
        server.head = server.owner.record_committed_batch(&batch).unwrap();
        server.log.push(batch);
    };
    typed(&server.owner, "Alpha", 5, " own");
    assert_eq!(
        server.owner.encode_recovery_checkpoint().unwrap_err(),
        RecoveryError::Uncommitted
    );
    commit_own(&mut server);
    server.save_checkpoint();
    let at_checkpoint = server.restore(1002).unwrap();
    assert_same(&at_checkpoint, &server.owner);
    assert_eq!(saved_parts(&at_checkpoint), saved_parts(&server.owner));

    typed(&server.owner, "Alpha", 0, "The ");
    commit_own(&mut server);
    let after_tail = server.restore(1003).unwrap();
    assert_same(&after_tail, &server.owner);
    assert_eq!(saved_parts(&after_tail), saved_parts(&server.owner));
}

#[test]
fn a_restored_session_saves_edits_beside_a_source_comment() {
    let mut server = Server::open();
    let ada = server.browser(21);
    server.commit(&[typed(&ada, "Alpha", 5, " edited")]);
    server.save_checkpoint();
    server.commit(&[typed(&ada, "Delta", 5, " too")]);
    let restored = server.restore(1002).unwrap();
    let saved = restored.save_docx(&SessionSaveOptions::default()).unwrap();
    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);

    let reopened = EditSessionCore::new(9, host());
    reopened.open_docx(&saved.bytes, true, None, None).unwrap();
    let texts: Vec<_> = paragraphs(&reopened)
        .as_array()
        .unwrap()
        .iter()
        .map(|paragraph| paragraph["text"].as_str().unwrap().to_owned())
        .collect();
    assert_eq!(texts[0], "Alpha edited plain");
    assert_eq!(texts[3], "Delta too plain");
    let comments: Value = serde_json::from_str(&reopened.list_comments().unwrap()).unwrap();
    assert_eq!(comments[0]["author"], "Ann");
    assert_eq!(comments[0]["done"], true);
    assert_eq!(comments[1]["parentId"], "1");
    let selected = |session: &EditSessionCore| {
        let anchors: Value = serde_json::from_str(&session.resolve_comment("1").unwrap()).unwrap();
        anchors[0]["end"].as_u64().unwrap() - anchors[0]["start"].as_u64().unwrap()
    };
    assert_eq!(selected(&reopened), 6, "the comment still selects one word");
}

#[test]
fn a_wrong_opening_is_refused() {
    let server = Server::open();
    let input = || server.input();
    let restore = |input| refused(EditSessionCore::restore(1002, host(), input));
    assert_eq!(restore(input()), "restored");

    let mut wrong = input();
    wrong.source.push(0);
    assert_eq!(restore(wrong), "source-mismatch");

    let other = EditSessionCore::prepare_recovery(&server.source, "draft-2").unwrap();
    let mut wrong = input();
    wrong.seed = &other.seed;
    assert_eq!(restore(wrong), "seed-mismatch");
    let mut wrong = input();
    wrong.generation = "draft-2";
    assert_eq!(restore(wrong), "generation-mismatch");

    let mut newer = server.opening.record.clone();
    newer[8] = 2;
    let mut wrong = input();
    wrong.record = &newer;
    assert_eq!(restore(wrong), "unsupported-version");
    for cut in [0, 20, server.opening.record.len() - 1] {
        let mut wrong = input();
        wrong.record = &server.opening.record[..cut];
        assert_eq!(restore(wrong), "malformed-record");
    }
    let mut corrupt = server.opening.record.clone();
    corrupt[100] ^= 1;
    let mut wrong = input();
    wrong.record = &corrupt;
    assert_eq!(restore(wrong), "malformed-record");
    for client in [0, 1, (1 << 53) - (1 << 49), (1 << 53) - 1] {
        assert_eq!(refused(server.restore(client)), "invalid-client-id");
    }
    let again = EditSessionCore::prepare_recovery(&server.source, GENERATION).unwrap();
    assert_eq!(again.seed, server.opening.seed);
    assert_eq!(again.head, server.opening.head);
}

#[test]
fn an_incomplete_log_is_refused() {
    let mut server = Server::open();
    let (ada, bo) = (server.browser(21), server.browser(22));
    server.commit(&[split(&ada, "Gamma", 3)]);
    server.commit(&[split(&bo, "Gamma", 5)]);
    server.commit(&[typed(&ada, "Alpha", 0, "One ")]);
    let log = server.log.clone();
    let restore = |tail: &[CommittedBatch]| {
        let mut input = server.input();
        input.tail = tail;
        refused(EditSessionCore::restore(1002, host(), input))
    };
    assert_eq!(restore(&log), "restored");
    assert_eq!(restore(&log[..2]), "end-mismatch");
    assert_eq!(restore(&log[1..]), "sequence-gap");
    assert_eq!(restore(&[log[0].clone(), log[2].clone()]), "sequence-gap");
    let repeated = [
        log[0].clone(),
        log[0].clone(),
        log[1].clone(),
        log[2].clone(),
    ];
    assert_eq!(restore(&repeated), "sequence-gap");

    let mut without_repair = log.clone();
    assert!(without_repair[1].updates.len() > 1);
    without_repair[1].updates.pop();
    assert_eq!(restore(&without_repair), "end-mismatch");
    let mut empty = log.clone();
    empty[1].updates.clear();
    assert_eq!(restore(&empty), "empty-batch");

    // A log that was committed without an update later ones need.
    let first = typed(&bo, "Alpha", 5, "a");
    let second = typed(&bo, "Alpha", 6, "b");
    let gap = CommittedBatch {
        sequence: 4,
        owner_client_id: OWNER,
        updates: vec![second],
    };
    let end = server.head.advance(&gap).unwrap();
    let mut tail = log.clone();
    tail.push(gap);
    let mut input = server.input();
    input.tail = &tail;
    input.end = end;
    assert_eq!(
        refused(EditSessionCore::restore(1002, host(), input)),
        "missing-dependencies"
    );
    drop(first);
}

#[test]
fn a_checkpoint_of_another_draft_or_a_damaged_one_is_refused() {
    let mut server = Server::open();
    let ada = server.browser(21);
    server.commit(&[typed(&ada, "Alpha", 0, "One ")]);
    server.save_checkpoint();
    let checkpoint = server.checkpoint.clone().unwrap().1;
    let restore = |checkpoint: &[u8], opening: &RecoveryOpening, generation: &str| {
        let mut input = server.input();
        input.checkpoint = Some(checkpoint);
        input.seed = &opening.seed;
        input.record = &opening.record;
        input.generation = generation;
        refused(EditSessionCore::restore(1002, host(), input))
    };
    assert_eq!(
        restore(&checkpoint, &server.opening, GENERATION),
        "restored"
    );
    let other = EditSessionCore::prepare_recovery(&server.source, "draft-2").unwrap();
    assert_eq!(
        restore(&checkpoint, &other, "draft-2"),
        "checkpoint-mismatch"
    );
    let cut = &checkpoint[..checkpoint.len() - 9];
    assert_eq!(
        restore(cut, &server.opening, GENERATION),
        "malformed-record"
    );
    assert_eq!(
        restore(&server.opening.record, &server.opening, GENERATION),
        "malformed-record"
    );
}

#[test]
fn only_the_exact_emitted_updates_are_recorded() {
    let server = Server::open();
    let ada = server.browser(21);
    let refused = |batch: &CommittedBatch| {
        let head = server.owner.recovery_head();
        let error = server.owner.record_committed_batch(batch).unwrap_err();
        assert_eq!(server.owner.recovery_head(), head);
        assert_eq!(
            server.owner.encode_recovery_checkpoint().unwrap_err(),
            RecoveryError::Uncommitted
        );
        error
    };

    let (first, second) = (typed(&ada, "Alpha", 5, "a"), typed(&ada, "Alpha", 6, "b"));
    let (batch, _) = server.apply(&[first, second]);
    assert_eq!(batch.updates.len(), 2);
    let mut later_only = batch.clone();
    later_only.updates.remove(0);
    assert_eq!(refused(&later_only), RecoveryError::Uncommitted);
    let mut same_clocks = batch.clone();
    let twin = server.browser(21);
    same_clocks.updates[0] = typed(&twin, "Alpha", 5, "x");
    assert_eq!(refused(&same_clocks), RecoveryError::Uncommitted);
    let mut other_owner = batch.clone();
    other_owner.owner_client_id = 5;
    assert_eq!(refused(&other_owner), RecoveryError::InvalidClientId(5));
    server.owner.record_committed_batch(&batch).unwrap();
    server.owner.encode_recovery_checkpoint().unwrap();

    // Never applied: a batch the session did not emit.
    let mut unapplied = batch.clone();
    unapplied.sequence = 2;
    assert_eq!(
        server.owner.record_committed_batch(&unapplied).unwrap_err(),
        RecoveryError::Uncommitted
    );

    let server = Server::open();
    let formats = orphaned_formatting(&server.browser(21), &server.browser(22));
    let (mut batch, remote) = server.apply(&formats);
    assert_eq!(remote.last(), Some(&false));
    batch.updates.pop();
    assert_eq!(
        server.owner.record_committed_batch(&batch).unwrap_err(),
        RecoveryError::Uncommitted,
        "a missing delete-only follow-up"
    );
    server.owner.encode_recovery_checkpoint().unwrap_err();
}

/// The update of `client` typing into the body, continuing at the clocks `state` holds.
fn forged(state: &[u8], client: u64) -> Vec<u8> {
    let doc = Doc::with_client_id(client);
    let stories = doc.get_or_insert_map("stories");
    let mut txn = doc.transact_mut();
    txn.apply_update(Update::decode_v1(state).unwrap()).unwrap();
    let before = txn.state_vector();
    let body = stories.get(&txn, "body").unwrap();
    body.cast::<yrs::TextRef>()
        .unwrap()
        .insert(&mut txn, 0, "z");
    txn.encode_diff_v1(&before)
}

#[test]
fn a_live_update_cannot_write_as_the_seed_or_any_owner() {
    let mut server = Server::open();
    let (ada, bo) = (server.browser(21), server.browser(22));
    server.commit(&[split(&ada, "Gamma", 3)]);
    server.commit(&[split(&bo, "Gamma", 5)]);
    assert!(clock(&server.owner, OWNER) > 0);
    let restored = server.restore(1002).unwrap();
    let state = restored.encode_state();
    let seeds: Vec<u64> = StateVector::decode_v1(
        &browser(&server.source, &server.opening.seed, 30).encode_state_vector(),
    )
    .unwrap()
    .iter()
    .map(|(client, _)| client.get())
    .collect();
    assert!(seeds.len() > 1, "the seed has marker clients: {seeds:?}");
    let marker = (1 << 53) - (1 << 49);
    assert!(seeds.contains(&marker));

    let foreign = marker + 12345;
    for client in seeds.into_iter().chain([OWNER, 1002, 1, foreign]) {
        let update = forged(&state, client);
        let error = restored.check_remote_batch(std::slice::from_ref(&update));
        let code = error.unwrap_err().code();
        assert!(
            ["reserved-client", "invalid-update"].contains(&code),
            "{code}"
        );
        assert!(restored.apply_update(&update).is_err(), "{client}");
        assert!(restored.apply_update_with_inference(&update).is_err());
        assert!(restored.apply_update_chunks(&[update]).is_err());
        assert_eq!(restored.encode_state(), state);
    }
    assert!(!restored.has_pending_update());
    restored.apply_update(&state).unwrap();
    assert_eq!(
        restored.encode_state(),
        state,
        "known seed content is accepted"
    );
    restored.apply_update(&forged(&state, 31)).unwrap();
}

#[test]
fn a_remote_batch_check_finds_gaps_and_changes_nothing() {
    let server = Server::open();
    let (ada, bo) = (server.browser(21), server.browser(22));
    let owner = &server.owner;
    let state = owner.encode_state();
    let (first, second) = (typed(&ada, "Alpha", 5, "a"), typed(&ada, "Alpha", 6, "b"));
    bo.apply_update(&first).unwrap();
    let upon_first = typed(&bo, "Alpha", 6, "c");
    let deletion = deleted(&bo, "Alpha", 5, 6);
    let code = |updates: &[&Vec<u8>]| {
        let updates: Vec<Vec<u8>> = updates.iter().map(|update| (*update).clone()).collect();
        owner
            .check_remote_batch(&updates)
            .map_or_else(|error| error.code(), |()| "ok")
    };
    assert_eq!(code(&[&first, &second, &upon_first, &deletion]), "ok");
    assert_eq!(code(&[&second]), "missing-dependencies");
    assert_eq!(code(&[&second, &first]), "missing-dependencies");
    assert_eq!(code(&[&upon_first]), "missing-dependencies");
    assert_eq!(code(&[&deletion]), "missing-dependencies");
    assert_eq!(
        code(&[&first[..first.len() - 1].to_vec()]),
        "invalid-update"
    );
    assert_eq!(code(&[]), "empty-batch");
    assert_eq!(owner.encode_state(), state);
    assert!(!owner.has_pending_update() && drain(owner).is_empty());
    let plain = EditSessionCore::new(5, host());
    assert_eq!(
        plain.check_remote_batch(&[first]).unwrap_err(),
        RecoveryError::NotRecoverable
    );
}

fn batch_of(server: &Server) -> CommittedBatch {
    CommittedBatch {
        sequence: server.head.sequence + 1,
        owner_client_id: server.client,
        updates: drain(&server.owner)
            .into_iter()
            .map(|(_, update)| update)
            .collect(),
    }
}

fn saved_snapshot(session: &EditSessionCore) -> SavedSnapshot {
    session
        .save_snapshot(&SessionSaveOptions::default())
        .unwrap()
}

/// The update of a peer that gives the paragraph `key` the published ID `id`.
fn rebound(state: &[u8], client: u64, key: &str, id: &str) -> Vec<u8> {
    let doc = Doc::with_client_id(client);
    let stories = doc.get_or_insert_map("stories");
    let claims = doc.get_or_insert_map("paragraphIds");
    let mut txn = doc.transact_mut();
    txn.apply_update(Update::decode_v1(state).unwrap()).unwrap();
    let before = txn.state_vector();
    let body = stories.get(&txn, "body").unwrap();
    let body = body.cast::<yrs::TextRef>().unwrap();
    let is_key = |map: &yrs::MapRef| matches!(map.get(&txn, "paraId"), Some(Out::Any(Any::String(found))) if &*found == key);
    let marks = body.diff(&txn, YChange::identity).into_iter();
    let mark = marks
        .filter_map(|diff| match diff.insert {
            Out::YMap(map) => Some(map),
            _ => None,
        })
        .find(is_key)
        .unwrap();
    mark.insert(&mut txn, "ooxmlParaId", id);
    let claim = std::collections::HashMap::from([
        ("origin".to_owned(), Any::from("authored")),
        ("published".to_owned(), Any::Bool(true)),
    ]);
    claims.insert(&mut txn, format!("{id}/{key}"), Any::Map(Arc::new(claim)));
    txn.encode_diff_v1(&before)
}

#[test]
fn a_snapshot_names_every_paragraph_its_bytes_hold() {
    let mut server = Server::open();
    server.commit(&[split(&server.browser(21), "Gamma", 3)]);
    let snapshot = saved_snapshot(&server.owner);
    let written =
        docx_parse::paragraph_identity::paragraph_ids_by_part(&snapshot.save.bytes).unwrap();
    let body = &written["/word/document.xml"];
    assert_eq!(body.len(), 5, "the split adds a paragraph");
    let second_half = key(&server.owner, "ma plain");
    let id_of = |owner: &str| {
        let mut pairs = snapshot.paragraph_ids.iter();
        let pair = pairs.find(|(found, _)| found == owner);
        pair.cloned().unwrap().1
    };
    assert_eq!(id_of(&second_half), body[3]);
    let named: Vec<_> = paragraphs(&server.owner)
        .as_array()
        .unwrap()
        .iter()
        .map(|paragraph| id_of(paragraph["paraId"].as_str().unwrap()))
        .collect();
    assert_eq!(named, *body);
}

#[test]
fn a_snapshot_is_published_over_later_edits_without_covering_them() {
    let mut server = Server::open();
    let (ada, bo) = (server.browser(21), server.browser(22));
    server.commit(&[split(&ada, "Gamma", 3)]);
    let snapshot = saved_snapshot(&server.restore(2001).unwrap());
    let remote = server.commit(&[split(&bo, "Gamma", 5)]);
    assert!(remote.contains(&false), "a duplicated identity is repaired");
    server.commit(&[deleted(&ada, "Alpha", 0, 5)]);

    let stale = server
        .owner
        .record_saved_snapshot(&snapshot.record)
        .unwrap();
    assert!(stale.is_empty(), "{stale:?}");
    let batch = batch_of(&server);
    assert_eq!(server.owner.content_sequence_after(&batch).unwrap(), 3);
    server.head = server.owner.record_committed_batch(&batch).unwrap();
    server.log.push(batch);
    assert_eq!(server.head.sequence, 4);
    assert_eq!(server.owner.content_sequence().unwrap(), 3);

    server
        .owner
        .record_saved_snapshot(&snapshot.record)
        .unwrap();
    assert!(
        drain(&server.owner).is_empty(),
        "nothing is left to publish"
    );
    let replayed = server.restore(1002).unwrap();
    server.save_checkpoint();
    for restored in [replayed, server.restore(1003).unwrap()] {
        assert_same(&restored, &server.owner);
        assert_eq!(restored.content_sequence().unwrap(), 3);
    }
    server.commit(&[typed(&bo, "Delta", 5, " too")]);
    assert_eq!(server.owner.content_sequence().unwrap(), 5);
    assert_eq!(server.restore(1004).unwrap().content_sequence().unwrap(), 5);
}

#[test]
fn a_moved_or_taken_id_refuses_the_whole_snapshot_before_any_write() {
    let mut server = Server::open();
    let ada = server.browser(21);
    server.commit(&[split(&ada, "Gamma", 3)]);
    let snapshot = saved_snapshot(&server.owner);
    let owner_of = |prefix: &str| key(&server.owner, prefix);
    let (second_half, delta) = (owner_of("ma plain"), owner_of("Delta"));
    let pair = |owner: &str| {
        let mut pairs = snapshot.paragraph_ids.iter();
        let pair = pairs.find(|(found, _)| found == owner);
        pair.cloned().unwrap()
    };
    let (moved, taker) = (pair(&second_half), pair(&delta));
    let taken = rebound(&server.owner.encode_state(), 31, &delta, &moved.1);
    server.commit(&[taken]);

    let state = server.owner.encode_state();
    let stale = server
        .owner
        .record_saved_snapshot(&snapshot.record)
        .unwrap();
    assert_eq!(stale, [moved, taker]);
    assert!(stale.len() < snapshot.paragraph_ids.len());
    assert!(drain(&server.owner).is_empty());
    assert_eq!(server.owner.encode_state(), state);
    server.owner.encode_recovery_checkpoint().unwrap();
    server.commit(&[typed(&ada, "Alpha", 5, " edited")]);
}

/// A reply by `browser` to the source's comment, and its id.
fn replied(browser: &EditSessionCore, text: &str) -> (String, Vec<u8>) {
    let before = browser.encode_state_vector();
    let key = key(browser, "Before");
    let range = serde_json::json!([{
        "story": "body", "startPara": key, "startOffset": 7, "endPara": key, "endOffset": 13,
    }]);
    let body = serde_json::json!(text).to_string();
    let created = browser
        .add_comment(&range.to_string(), "Dee", "2026-03-02T10:00:00Z", &body)
        .unwrap();
    let created: Value = serde_json::from_str(&created).unwrap();
    let id = created["commentId"].as_str().unwrap().to_owned();
    browser
        .update_comment_metadata_json(&id, r#"{"parentId":"1"}"#)
        .unwrap();
    (id, browser.encode_diff(&before).unwrap())
}

/// The Word id, paragraph ID, durable id and resolution of each comment `docx` holds, by text.
fn comment_ids(docx: &[u8]) -> BTreeMap<String, (u32, String, String, bool)> {
    let projection = docx_parse::parse_docx_s8_projection(docx).unwrap();
    let comments = projection.body.comments.unwrap();
    comments
        .into_iter()
        .map(|comment| {
            let texts = comment.content.iter().map(docx_parse::get_paragraph_text);
            (
                texts.collect(),
                (
                    comment.id as u32,
                    comment.para_id.unwrap_or_default(),
                    comment.durable_id.unwrap_or_default(),
                    comment.done == Some(true),
                ),
            )
        })
        .collect()
}

/// Records `snapshot` as published and commits what that wrote.
fn publish(server: &mut Server, snapshot: &SavedSnapshot) {
    let stale = server.owner.record_saved_snapshot(&snapshot.record);
    assert!(stale.unwrap().is_empty());
    let batch = batch_of(server);
    let content = server.owner.content_sequence().unwrap();
    assert_eq!(
        server.owner.content_sequence_after(&batch).unwrap(),
        content
    );
    server.head = server.owner.record_committed_batch(&batch).unwrap();
    server.log.push(batch);
}

#[test]
fn a_published_reply_keeps_its_ids_once_an_earlier_one_is_deleted() {
    let mut server = Server::open();
    let ada = server.browser(21);
    let (first, update) = replied(&ada, "First");
    server.commit(&[update]);
    let (second, update) = replied(&ada, "Second");
    server.commit(&[update]);
    let state = server.owner.encode_state();
    let snapshot = saved_snapshot(&server.owner);
    assert_eq!(server.owner.encode_state(), state, "a save writes nothing");
    let published = comment_ids(&snapshot.save.bytes);
    assert_eq!((published["First"].0, published["Second"].0), (3, 4));
    publish(&mut server, &snapshot);
    server
        .owner
        .record_saved_snapshot(&snapshot.record)
        .unwrap();
    assert!(drain(&server.owner).is_empty(), "already published");

    let from_log = server.restore(1002).unwrap();
    server.save_checkpoint();
    server.owner = server.restore(1003).unwrap();
    server.owner.start_update_event_observation().unwrap();
    server.client = 1003;
    assert_eq!(from_log.content_sequence().unwrap(), 2);
    assert_eq!(server.owner.content_sequence().unwrap(), 2);

    let bo = server.browser(22);
    bo.apply_update(&server.owner.encode_state()).unwrap();
    let remove = format!(r#"[{{"op":"removeComment","id":"{first}"}}]"#);
    let removed = edit(&bo, |bo| bo.apply_raw_ops("body", &remove).unwrap());
    let resolved = edit(&bo, |bo| {
        bo.update_comment_metadata_json(&second, r#"{"done":true}"#)
            .unwrap();
    });
    let (_, third) = replied(&bo, "Third");
    let input = [removed, resolved, third];
    server.commit(&input);
    for update in &input {
        from_log.apply_update(update).unwrap();
    }

    let snapshot = saved_snapshot(&server.owner);
    let saved = comment_ids(&snapshot.save.bytes);
    let (word_id, para_id, durable_id, _) = published["Second"].clone();
    assert_eq!(saved["Second"], (word_id, para_id, durable_id, true));
    let third = &saved["Third"];
    let gone = &published["First"];
    assert_eq!(third.0, 5);
    assert!(third.1 != gone.1 && third.2 != gone.2 && !saved.contains_key("First"));
    for (part, xml) in ooxml_opc::unzip_parts(&snapshot.save.bytes).unwrap() {
        let xml = String::from_utf8_lossy(&xml).into_owned();
        assert!(!xml.contains(&gone.1) && !xml.contains(&gone.2), "{part}");
        assert!(
            !part.starts_with("word/d") || !xml.contains(r#"w:id="3""#),
            "{part}"
        );
    }
    assert_eq!(saved_parts(&from_log), saved_parts(&server.owner));

    publish(&mut server, &snapshot);
    server.checkpoint = None;
    let replayed = server.restore(1004).unwrap();
    assert_eq!(saved_parts(&replayed), saved_parts(&server.owner));
}

#[test]
fn a_parent_the_source_gave_no_id_keeps_its_published_one_without_its_reply() {
    let body = format!(
        r#"{}<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
        run("Before "),
        run("marked")
    );
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="1" w:author="Ann"><w:p>{}</w:p></w:comment></w:comments>"#,
        fixture::namespaces(),
        run("Remark"),
    );
    let source = Package::new(&para("60000001", &body))
        .part("comments.xml", "rIdC", "comments", "comments", &comments)
        .bytes();
    let mut server = Server::over(source);
    let ada = server.browser(21);
    let (reply, update) = replied(&ada, "First");
    server.commit(&[update]);
    let snapshot = saved_snapshot(&server.owner);
    let first = comment_ids(&snapshot.save.bytes);
    let parent = first["Remark"].clone();
    assert_eq!(parent.1.len(), 8, "the reply names its parent by an ID");
    publish(&mut server, &snapshot);

    let remove = format!(r#"[{{"op":"removeComment","id":"{reply}"}}]"#);
    server.commit(&[edit(&ada, |ada| {
        ada.apply_raw_ops("body", &remove).unwrap()
    })]);
    server
        .owner
        .check_save(&SessionSaveOptions::default())
        .unwrap();
    let snapshot = saved_snapshot(&server.owner);
    let saved = comment_ids(&snapshot.save.bytes);
    assert_eq!(
        saved,
        BTreeMap::from([("Remark".to_owned(), parent.clone())])
    );
    let restored = server.restore(1002).unwrap();
    assert_eq!(saved_parts(&restored), saved_parts(&server.owner));
    let stale = server.owner.record_saved_snapshot(&snapshot.record);
    assert!(stale.unwrap().is_empty());
    assert!(drain(&server.owner).is_empty(), "already published");

    let (_, update) = replied(&ada, "Second");
    server.commit(&[update]);
    let saved = comment_ids(&saved_snapshot(&server.owner).save.bytes);
    assert_eq!(saved["Remark"], parent);
    let (second, gone) = (&saved["Second"], &first["First"]);
    assert!(second.0 != gone.0 && second.1 != gone.1 && second.2 != gone.2);
}

/// The update of a peer that runs `change` on the shared paragraph ID claims.
fn claiming(
    state: &[u8],
    client: u64,
    change: impl FnOnce(&yrs::MapRef, &mut yrs::TransactionMut<'_>),
) -> Vec<u8> {
    let doc = Doc::with_client_id(client);
    let claims = doc.get_or_insert_map("paragraphIds");
    let mut txn = doc.transact_mut();
    txn.apply_update(Update::decode_v1(state).unwrap()).unwrap();
    let before = txn.state_vector();
    change(&claims, &mut txn);
    txn.encode_diff_v1(&before)
}

#[test]
fn no_peer_can_add_replace_or_remove_a_published_comment_id() {
    let forged = || {
        Any::Map(Arc::new(std::collections::HashMap::from([
            ("origin".to_owned(), Any::from("persisted")),
            ("published".to_owned(), Any::Bool(true)),
            ("commentId".to_owned(), Any::Number(77.0)),
            ("durableId".to_owned(), Any::from("77777777")),
        ])))
    };
    for case in ["add", "replace", "remove"] {
        let mut server = Server::open();
        let (id, update) = replied(&server.browser(21), "First");
        server.commit(&[update]);
        let snapshot = saved_snapshot(&server.owner);
        publish(&mut server, &snapshot);
        let ids = comment_ids(&snapshot.save.bytes);
        let key = format!("{}/comment:{id}", ids["First"].1);
        let update = claiming(&server.owner.encode_state(), 31, |claims, txn| {
            assert!(claims.get(&*txn, &key).is_some());
            match case {
                "add" => {
                    claims.insert(txn, "00ABCDEF/comment:21:9999", forged());
                }
                "replace" => {
                    claims.insert(txn, key.as_str(), forged());
                }
                _ => {
                    claims.remove(txn, &key);
                }
            }
        });
        let (batch, _) = server.apply(&[update]);
        let refused = |error: RecoveryError| error.code();
        let after = server.owner.content_sequence_after(&batch);
        assert_eq!(after.map_err(refused), Err("invalid-update"), "{case}");
        let recorded = server.owner.record_committed_batch(&batch);
        assert_eq!(recorded.map_err(refused), Err("invalid-update"), "{case}");

        let saved = server.owner.save_docx(&SessionSaveOptions::default());
        assert_eq!(comment_ids(&saved.unwrap().bytes), ids, "{case}");
        let restored = server.restore(1002).unwrap();
        let saved = restored.save_docx(&SessionSaveOptions::default()).unwrap();
        assert_eq!(comment_ids(&saved.bytes), ids, "{case}");
    }
}

#[test]
fn text_that_looks_like_a_comment_claim_is_only_text() {
    let mut server = Server::open();
    let (_, update) = replied(&server.browser(21), "0BADF00D/comment:21:1");
    server.commit(&[update]);
    let snapshot = saved_snapshot(&server.owner);
    publish(&mut server, &snapshot);
    let typed = typed(
        &server.browser(22),
        "Alpha",
        5,
        " paragraphIds 0BADF00D/comment:21:1",
    );
    server.commit(&[typed]);
    assert_eq!(server.owner.content_sequence().unwrap(), 3);
    assert_eq!(server.restore(1002).unwrap().content_sequence().unwrap(), 3);
}

#[test]
fn a_comment_id_a_paragraph_took_refuses_the_whole_snapshot() {
    let mut server = Server::open();
    let ada = server.browser(21);
    let (id, update) = replied(&ada, "First");
    server.commit(&[update, split(&ada, "Gamma", 3)]);
    let snapshot = saved_snapshot(&server.owner);
    let taken = comment_ids(&snapshot.save.bytes)["First"].1.clone();
    let delta = key(&server.owner, "Delta");
    server.commit(&[rebound(&server.owner.encode_state(), 31, &delta, &taken)]);

    let state = server.owner.encode_state();
    let stale = server
        .owner
        .record_saved_snapshot(&snapshot.record)
        .unwrap();
    assert!(
        stale.contains(&(format!("comment:{id}"), taken)),
        "{stale:?}"
    );
    assert!(drain(&server.owner).is_empty());
    assert_eq!(server.owner.encode_state(), state);
}

#[test]
fn a_snapshot_of_a_divergent_branch_is_refused() {
    let (mut left, mut right) = (Server::open(), Server::open());
    let update = split(&left.browser(21), "Gamma", 3);
    left.commit(&[update]);
    let update = split(&right.browser(21), "Gamma", 4);
    right.commit(&[update]);
    assert_eq!(left.head.sequence, right.head.sequence);
    let snapshot = saved_snapshot(&right.owner);
    let state = left.owner.encode_state();
    assert_eq!(
        left.owner.record_saved_snapshot(&snapshot.record),
        Err(RecoveryError::UnknownSnapshot)
    );
    assert_eq!(left.owner.encode_state(), state);

    typed(&right.owner, "Alpha", 0, "Own ");
    assert!(matches!(
        right.owner.save_snapshot(&SessionSaveOptions::default()),
        Err(SnapshotError::Recovery(RecoveryError::Uncommitted))
    ));
    assert_eq!(
        right.owner.record_saved_snapshot(&snapshot.record),
        Err(RecoveryError::Uncommitted)
    );
}

const HEADER: &str = "word/header1.xml";
const FOOTNOTES: &str = "word/footnotes.xml";
const ENDNOTES: &str = "word/endnotes.xml";

/// A body with a header, two footnotes, of which the second holds source insertion 41, and an
/// endnote.
fn furnished() -> Vec<u8> {
    let body = [
        para("60000001", &run("Alpha plain")),
        para(
            "60000002",
            r#"<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>"#,
        ),
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>"#.to_owned(),
    ]
    .concat();
    let part = |root: &str, content: &str| {
        format!("<w:{root} {}>{content}</w:{root}>", fixture::namespaces())
    };
    let notes = |kind: &str, notes: &[String]| {
        let mut content = format!(
            r#"<w:{kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>"#
        );
        for (index, note) in notes.iter().enumerate() {
            let id = index + 1;
            content.push_str(&format!(r#"<w:{kind} w:id="{id}">{note}</w:{kind}>"#));
        }
        part(&format!("{kind}s"), &content)
    };
    let inserted = format!(
        r#"<w:ins w:id="41" w:author="Source" w:date="2025-01-01T00:00:00Z">{}</w:ins>"#,
        run("added")
    );
    let header = part("hdr", &para("62000001", &run("Header")));
    let footnotes = notes(
        "footnote",
        &[
            para("63000001", &run("Footnote")),
            para("63000002", &inserted),
        ],
    );
    let endnotes = notes("endnote", &[para("64000001", &run("Endnote"))]);
    Package::new(&body)
        .part("header1.xml", "rIdHeader", "header", "header", &header)
        .part(
            "footnotes.xml",
            "rIdFootnotes",
            "footnotes",
            "footnotes",
            &footnotes,
        )
        .part(
            "endnotes.xml",
            "rIdEndnotes",
            "endnotes",
            "endnotes",
            &endnotes,
        )
        .bytes()
}

/// The key of the first paragraph of `story`.
fn first_key(session: &EditSessionCore, story: &str) -> String {
    let paragraphs: Value = serde_json::from_str(&session.paragraphs(story).unwrap()).unwrap();
    paragraphs[0]["paraId"].as_str().unwrap().to_owned()
}

/// The tag and id of each tracked insertion and deletion of `part`.
fn revisions(parts: &BTreeMap<String, Vec<u8>>, part: &str) -> Vec<(String, u32)> {
    let xml = std::str::from_utf8(&parts[part]).unwrap();
    xml.split('<')
        .filter_map(|tag| {
            let (name, rest) = tag.split_once(r#" w:id=""#)?;
            let id = rest.split_once('"')?.0;
            matches!(name, "w:ins" | "w:del").then(|| (name.to_owned(), id.parse().unwrap()))
        })
        .collect()
}

#[test]
fn suggestions_across_parts_keep_their_ids_after_a_restart() {
    let mut server = Server::over(furnished());
    let ada = server.browser(21);
    let by = || {
        (
            Some("Ada".to_owned()),
            Some("2026-03-02T10:00:00Z".to_owned()),
        )
    };
    let suggested = edit(&ada, |ada| {
        let (author, date) = by();
        let key = first_key(ada, "body");
        ada.insert_text("body", &key, 5, " new", author, date)
            .unwrap();
        let (author, date) = by();
        let key = first_key(ada, "hf:rIdHeader");
        ada.delete_range("hf:rIdHeader", &key, 0, &key, 4, author, date)
            .unwrap();
        let (author, date) = by();
        let key = first_key(ada, "fn:1");
        ada.replace_range("fn:1", &key, 0, &key, 4, "Hand", author, date)
            .unwrap();
    });
    server.commit(&[suggested]);
    let first = saved_parts(&server.owner);
    server.save_checkpoint();

    let restored = server.restore(1002).unwrap();
    assert_eq!(saved_parts(&restored), first);
    server.owner = restored;
    server.owner.start_update_event_observation().unwrap();
    server.client = 1002;
    server.commit(&[edit(&ada, |ada| {
        let (author, date) = by();
        let key = first_key(ada, "en:1");
        ada.insert_text("en:1", &key, 3, "x", author, date).unwrap();
    })]);
    let second = saved_parts(&server.owner);
    for part in ["word/document.xml", HEADER, FOOTNOTES] {
        assert_eq!(second[part], first[part], "{part}");
    }
    assert_eq!(saved_parts(&server.restore(1003).unwrap()), second);

    let named = |part: &str| revisions(&second, part);
    let id = |part: &str| named(part)[0].1;
    let (body, header, note, last) = (
        id("word/document.xml"),
        id(HEADER),
        id(FOOTNOTES),
        id(ENDNOTES),
    );
    let tagged = |tag: &str, id: u32| (tag.to_owned(), id);
    assert_eq!(named("word/document.xml"), [tagged("w:ins", body)]);
    assert_eq!(named(HEADER), [tagged("w:del", header)]);
    assert_eq!(
        named(FOOTNOTES),
        [
            tagged("w:del", note),
            tagged("w:ins", note),
            tagged("w:ins", 41)
        ]
    );
    assert_eq!(named(ENDNOTES), [tagged("w:ins", last)]);
    let ids = std::collections::BTreeSet::from([body, header, note, last, 41]);
    assert_eq!(ids.len(), 5, "{ids:?}");
    assert!(ids.iter().all(|id| (1..1 << 31).contains(id)), "{ids:?}");
}

#[test]
fn paragraphs_split_in_a_header_and_a_note_keep_their_published_ids() {
    let mut server = Server::over(furnished());
    let ada = server.browser(21);
    let stories = ["hf:rIdHeader", "fn:1"];
    server.commit(&[edit(&ada, |ada| {
        for story in stories {
            let key = first_key(ada, story);
            ada.split_paragraph(story, &key, 3, None, None).unwrap();
        }
    })]);
    let snapshot = saved_snapshot(&server.owner);
    let written = |snapshot: &SavedSnapshot| {
        let mut ids =
            docx_parse::paragraph_identity::paragraph_ids_by_part(&snapshot.save.bytes).unwrap();
        ["/word/header1.xml", "/word/footnotes.xml"].map(|part| ids.remove(part).unwrap())
    };
    let [header, footnotes] = written(&snapshot);
    assert_eq!((header.len(), footnotes.len()), (2, 3));
    assert_eq!((&*header[0], &*footnotes[0]), ("62000001", "63000001"));
    for id in [&header[1], &footnotes[1]] {
        let named = snapshot.paragraph_ids.iter().any(|(_, saved)| saved == id);
        assert!(named, "{id} is in the snapshot");
    }

    publish(&mut server, &snapshot);
    server.save_checkpoint();
    server.owner = server.restore(1002).unwrap();
    server.owner.start_update_event_observation().unwrap();
    server.client = 1002;
    server.commit(&[edit(&ada, |ada| {
        for story in stories {
            let key = first_key(ada, story);
            ada.insert_text(story, &key, 1, "x", None, None).unwrap();
        }
    })]);
    assert_eq!(written(&saved_snapshot(&server.owner)), [header, footnotes]);
}
