import io
import json
import re
import subprocess
import sys
import threading
import zipfile
from base64 import b64decode
from pathlib import Path
from xml.etree import ElementTree

import pytest

import betteroffice_docx as bo

FIXTURE = Path(__file__).parent / "fixtures" / "edit_session.json"
OWNER = 1001


class Host:
    """The durable side: one opening, a committed log and an optional checkpoint."""

    def __init__(self):
        fixture = json.loads(FIXTURE.read_text())
        self.source = b64decode(fixture["source"])
        self.updates = {name: b64decode(data) for name, data in fixture["updates"].items()}
        self.opening = bo.SessionOpening(
            generation=fixture["generation"],
            seed=b64decode(fixture["seed"]),
            record=b64decode(fixture["record"]),
            head=bo.SessionHead(0, b64decode(fixture["digest"])),
        )
        self.head = self.opening.head
        self.log = []
        self.checkpoint = None

    def restore(self, client_id=None, **changed):
        start, checkpoint = self.checkpoint or (0, None)
        stored = {"head": self.head, "checkpoint": checkpoint, "batches": self.log[start:]}
        stored.update(changed)
        source = stored.pop("source", self.source)
        opening = stored.pop("opening", self.opening)
        return bo.EditSession.restore(source, opening, client_id=client_id, **stored)

    def store(self, session, staged):
        self.persist(staged)
        assert session.commit_batch() == self.head
        assert session.content_sequence == staged.content_sequence

    def persist(self, staged):
        self.log.append(
            bo.SessionBatch(
                sequence=staged.batch.sequence,
                owner_client_id=staged.batch.owner_client_id,
                updates=staged.batch.updates,
            )
        )
        self.head = bo.SessionHead(staged.head.sequence, staged.head.digest)

    def commit(self, session, *names):
        staged = session.apply_batch([self.updates[name] for name in names])
        self.store(session, staged)
        return staged

    def save_checkpoint(self, session):
        self.checkpoint = (self.head.sequence, session.checkpoint())


@pytest.fixture
def host():
    return Host()


def texts(data):
    return [paragraph.text for paragraph in bo.Document.open(data).paragraphs()]


def header_texts(data):
    return [header.text for header in bo.Document.open(data).headers()]


def parts(data):
    with zipfile.ZipFile(io.BytesIO(data)) as package:
        return {name: package.read(name) for name in package.namelist()}


def with_edited_header(xml):
    """The source header after the `header` update; changed text drops a needless `xml:space`."""
    source = b'<w:t xml:space="preserve">Header plain</w:t>'
    assert xml.count(source) == 1
    return xml.replace(source, b"<w:t>Header edited plain</w:t>")


def refusal(kind, action):
    with pytest.raises(kind) as caught:
        action()
    assert isinstance(caught.value, bo.SessionError)
    return caught.value


RECOVER = """
import json, sys
from base64 import b64decode
import betteroffice_docx as bo
data = json.load(sys.stdin)
raw = lambda name: b64decode(data[name])
opening = bo.SessionOpening(generation=data["generation"], seed=raw("seed"), record=raw("record"),
                            head=bo.SessionHead(0, raw("digest")))
batches = [bo.SessionBatch(sequence=s, owner_client_id=o, updates=[bytes.fromhex(u) for u in us])
           for s, o, us in data["tail"]]
head = bo.SessionHead(data["sequence"], bytes.fromhex(data["head"]))
checkpoint = data["checkpoint"] and bytes.fromhex(data["checkpoint"])
session = bo.EditSession.restore(raw("source"), opening, head=head, batches=batches,
                                 checkpoint=checkpoint)
for name in data["edits"]:
    session.apply_batch([b64decode(data["updates"][name])])
    session.commit_batch()
saved = session.save_snapshot()
try:
    session.apply_batch([b64decode(data["updates"][data["refuse"]])])
except bo.SessionSaveError as error:
    refused = [error.code, error.part, session.status]
print(json.dumps({"docx": saved.bytes.hex(), "changed": saved.report.changed_parts, "refused": refused}))
"""


def recover(host, refuse, edits=()):
    """Restores `host` in a process without a PATH, commits each of `edits` there and saves; then
    tries `refuse`. Returns the DOCX, its changed parts and the refusal."""
    start, checkpoint = host.checkpoint or (0, None)
    given = {
        **json.loads(FIXTURE.read_text()),
        "checkpoint": checkpoint and checkpoint.hex(),
        "tail": [
            [batch.sequence, batch.owner_client_id, [update.hex() for update in batch.updates]]
            for batch in host.log[start:]
        ],
        "sequence": host.head.sequence,
        "head": host.head.digest.hex(),
        "edits": list(edits),
        "refuse": refuse,
    }
    done = subprocess.run(
        [sys.executable, "-c", RECOVER],
        input=json.dumps(given), capture_output=True, text=True, env={"PATH": ""}, timeout=120,
    )
    assert done.returncode == 0, done.stderr or done.stdout
    recovered = json.loads(done.stdout)
    return bytes.fromhex(recovered["docx"]), recovered["changed"], recovered["refused"]


def test_a_fresh_process_saves_body_and_header_edits_and_refuses_a_header_comment(host):
    session = host.restore(OWNER)
    assert session.save_snapshot().bytes == host.source
    host.commit(session, "typed")
    host.save_checkpoint(session)
    host.commit(session, "typed_next")
    host.commit(session, "header")
    assert (host.checkpoint[0], len(host.log), host.head.sequence) == (1, 3, 3)
    docx, changed, refused = recover(host, refuse="header_comment", edits=["after_header"])
    assert texts(docx) == [
        "Alpha edited twice plain", "Gamma plain", "New Delta plain", "Keeps marked",
    ]
    assert header_texts(docx) == ["Header edited plain"]
    before, after = parts(host.source), parts(docx)
    assert {name for name in {*before, *after} if before.get(name) != after.get(name)} == {
        "word/document.xml", "word/header1.xml",
    }
    assert after["word/header1.xml"] == with_edited_header(before["word/header1.xml"])
    commented = re.compile(rb'<w:p w14:paraId="60000004">.*?</w:p>', re.S)
    [kept] = commented.findall(after["word/document.xml"])
    assert [kept] == commented.findall(before["word/document.xml"])
    assert kept.count(b"commentRange") == 2 and kept.count(b"commentReference") == 1
    exported = bo.Document.open(docx).export_structured(
        revision_view="accepted", stories=["comments"]
    )
    comments = {story["comment"]["id"]: story["comment"] for story in exported["stories"]}
    assert (comments["1"]["author"], comments["1"]["resolved"]) == ("Ann", True)
    assert len(comments["1"]["anchors"]) == 1
    assert (comments["2"]["author"], comments["2"]["parentId"]) == ("Bo", "1")
    assert changed == ["word/document.xml", "word/header1.xml"]
    assert refused == ["unsupported-comments", None, "retired"]
    host.commit(session, "after_header")
    assert session.save_snapshot().bytes == docx


def test_a_header_edit_alone_writes_only_the_header_and_reopens(host):
    session = host.restore(OWNER)
    host.commit(session, "header")
    live = session.save_snapshot()
    assert live.report.changed_parts == ["word/header1.xml"]
    before, after = parts(host.source), parts(live.bytes)
    header = with_edited_header(before["word/header1.xml"])
    assert after == {**before, "word/header1.xml": header}

    from_log = host.restore(1002)
    host.save_checkpoint(session)
    for restored in (from_log, host.restore(1003)):
        assert restored.save_snapshot().bytes == live.bytes

    assert header_texts(live.bytes) == ["Header edited plain"]
    assert texts(live.bytes) == texts(host.source)
    opening = bo.EditSession.prepare(live.bytes, generation="draft-2")
    reopened = bo.EditSession.restore(live.bytes, opening, head=opening.head)
    assert reopened.save_snapshot().bytes == live.bytes


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
W15 = "{http://schemas.microsoft.com/office/word/2012/wordml}"
CID = "{http://schemas.microsoft.com/office/word/2016/wordml/cid}"
CEX = "{http://schemas.microsoft.com/office/word/2018/wordml/cex}"


def threads(data):
    """Each comment by its text, read from the package's own XML, after checking that every marker
    and companion record belongs to a comment."""
    package = parts(data)
    root = lambda name: ElementTree.fromstring(package[f"word/{name}.xml"])
    text = lambda element: "".join(node.text or "" for node in element.iter(f"{W}t"))
    comments = {comment.get(f"{W}id"): comment for comment in root("comments")}
    assert len(comments) == len(root("comments"))
    para = {
        id: [each.get(f"{W14}paraId") for each in comment.iter(f"{W}p")][-1]
        for id, comment in comments.items()
    }

    extended = {row.get(f"{W15}paraId"): row for row in root("commentsExtended")}
    assert len(extended) == len(root("commentsExtended"))
    assert set(extended) == set(para.values())
    durable = {row.get(f"{CID}paraId"): row.get(f"{CID}durableId") for row in root("commentsIds")}
    assert len(durable) == len(set(durable.values())) == len(root("commentsIds"))
    assert set(durable) <= set(para.values())
    extensible = [row.get(f"{CEX}durableId") for row in root("commentsExtensible")]
    assert len(extensible) == len(set(extensible)) and set(extensible) <= set(durable.values())

    marks, selected, opened = {}, {}, set()
    for element in root("document").iter():
        kind = element.tag.removeprefix(f"{W}comment")
        if kind in ("RangeStart", "RangeEnd", "Reference"):
            id = element.get(f"{W}id")
            marks.setdefault(id, []).append(kind)
            if kind == "RangeStart":
                opened.add(id)
            elif kind == "RangeEnd":
                opened.remove(id)
        elif element.tag == f"{W}t":
            for id in opened:
                selected[id] = selected.get(id, "") + element.text
    assert set(marks) <= set(comments) and not opened

    by_para = {para[id]: text(comment) for id, comment in comments.items()}
    return {
        text(comment): {
            "id": id,
            "para_id": para[id],
            "durable_id": durable.get(para[id]),
            "extensible": durable.get(para[id]) in extensible,
            "author": comment.get(f"{W}author"),
            "date": comment.get(f"{W}date"),
            "done": extended[para[id]].get(f"{W15}done") == "1",
            "parent": by_para.get(extended[para[id]].get(f"{W15}paraIdParent")),
            "marks": marks.get(id, []),
            "selected": selected.get(id),
        }
        for id, comment in comments.items()
    }


def test_a_published_reply_keeps_its_ids_after_a_restart_deletes_the_one_before_it(host):
    source = parts(host.source)
    session = host.restore(OWNER)
    host.commit(session, "first_reply", "second_reply")
    host.commit(session, "reopen_thread")
    snapshot = export(host, 2001)
    published = threads(snapshot.bytes)
    assert set(published) == {"Remark", "Reply", "First answer", "Second answer"}
    placed = {"marks": ["RangeStart", "RangeEnd", "Reference"], "selected": "marked"}
    remark, reply = published["Remark"], published["Reply"]
    # The source holds no durable IDs, and a save gives its comments none.
    unlisted = {"durable_id": None, "extensible": False}
    assert remark == {
        **unlisted, **placed, "id": "1", "para_id": "61000001", "author": "Ann",
        "date": "2026-03-01T00:00:00Z", "done": False, "parent": None,
    }
    assert reply == {
        **unlisted, "id": "2", "para_id": "61000002", "author": "Bo", "date": "2026-03-01T00:00:00Z",
        "done": False, "parent": "Remark", "marks": [], "selected": None,
    }
    first, second = published["First answer"], published["Second answer"]
    for answer, id, author in [(first, "3", "Cy"), (second, "4", "Di")]:
        assert answer == {
            **answer, **placed, "id": id, "author": author, "date": "2026-04-01T09:00:00Z",
            "done": False, "parent": "Remark", "extensible": True,
        }
        for identity in (answer["para_id"], answer["durable_id"]):
            assert re.fullmatch("[0-9A-F]{8}", identity)

    # Without the publication, the second reply takes the ID its deleted neighbour had.
    unpublished = host.restore(2002)
    unpublished.apply_batch([host.updates["delete_first_reply"]])
    unpublished.commit_batch()
    assert threads(unpublished.save_snapshot().bytes)["Second answer"]["id"] == first["id"]

    staged = session.record_saved_snapshot(snapshot.identity_record)
    assert staged.follow_ups == staged.batch.updates != []
    assert staged.content_sequence == snapshot.content_sequence == 2
    host.store(session, staged)
    assert session.record_saved_snapshot(snapshot.identity_record) is None
    assert threads(export(host, 2003).bytes) == published

    edits = ["delete_first_reply", "resolve_second_reply"]
    docx, changed, refused = recover(host, refuse="header_comment", edits=edits)
    assert refused == ["unsupported-comments", None, "retired"]
    assert threads(docx) == {
        "Remark": remark, "Reply": reply, "Second answer": {**second, "done": True},
    }
    after = parts(docx)
    for identity in (first["para_id"], first["durable_id"]):
        assert not [name for name, part in after.items() if identity.encode() in part]
    kept = re.findall(rb"<w:comment .*?</w:comment>", source["word/comments.xml"], re.S)
    assert len(kept) == 2
    assert all(element in after["word/comments.xml"] for element in kept)
    companions = ["comments", "commentsExtended", "commentsIds", "commentsExtensible"]
    written = {f"word/{name}.xml" for name in companions}
    assert {name for name in {*source, *after} if source.get(name) != after.get(name)} == {
        "word/document.xml", "word/_rels/document.xml.rels", "[Content_Types].xml", *written,
    } == set(changed)
    for name in companions:
        assert after["[Content_Types].xml"].count(f'"/word/{name}.xml"'.encode()) == 1
        assert after["word/_rels/document.xml.rels"].count(f'"{name}.xml"'.encode()) == 1
    assert texts(docx) == ["Alpha plain", "Gamma plain", "Delta plain", "Keeps marked"]
    exported = bo.Document.open(docx).export_structured(
        revision_view="accepted", stories=["comments"]
    )
    comments = {story["comment"]["id"]: story["comment"] for story in exported["stories"]}
    assert {
        id: (comment["author"], comment["resolved"], comment.get("parentId"))
        for id, comment in comments.items()
    } == {"1": ("Ann", False, None), "2": ("Bo", False, "1"), "4": ("Di", True, "1")}

    for name in edits:
        host.commit(session, name)
    assert session.save_snapshot().bytes == docx


def test_a_restored_session_equals_the_uninterrupted_one(host):
    session = host.restore(OWNER)
    assert host.commit(session, "typed", "typed_next").follow_ups == []
    host.commit(session, "split_a")
    repaired = host.commit(session, "split_b")
    assert repaired.follow_ups and set(repaired.follow_ups) < set(repaired.batch.updates)
    host.save_checkpoint(session)
    host.commit(session, "bold_words")
    cleanup = host.commit(session, "delete_bold_words").follow_ups[-1]
    # A v1 update opens with its client count: this one inserts nothing and only deletes.
    assert cleanup[0] == 0 and cleanup[1] > 0
    host.commit(session, "deleted")

    live = session.save_snapshot()
    for client_id, changed in [(1002, {}), (1003, {"checkpoint": None, "batches": host.log})]:
        restored = host.restore(client_id, **changed)
        assert restored.head == host.head
        # The order of a state vector's entries is free, so compare what each one leaves out.
        for owner in (restored, session):
            assert owner.diff(restored.state_vector()) == owner.diff(session.state_vector())
        assert restored.state_as_update() == session.state_as_update()
        saved = restored.save_snapshot()
        assert (saved.bytes, saved.paragraph_ids) == (live.bytes, live.paragraph_ids)
    assert refusal(bo.RecoveryError, lambda: host.restore(OWNER)).code == "client-in-use"


def test_an_update_before_its_predecessor_changes_nothing(host):
    session = host.restore(OWNER)
    state = session.state_as_update()
    late = [host.updates["typed_next"]]
    error = refusal(bo.InvalidUpdateError, lambda: session.apply_batch(late))
    assert error.code == "missing-dependencies"
    assert (session.status, session.has_pending_update()) == ("ready", False)
    assert session.state_as_update() == state
    assert session.checkpoint()

    host.commit(session, "typed")
    host.save_checkpoint(session)
    for owner in (session, host.restore()):
        assert texts(owner.save_snapshot().bytes)[0] == "Alpha edited plain"
    host.commit(session, "typed_next")
    assert texts(session.save_snapshot().bytes)[0] == "Alpha edited twice plain"


def test_an_unsupported_edit_retires_the_session_and_leaves_no_trace(host):
    session = host.restore(OWNER)
    host.commit(session, "typed")
    host.save_checkpoint(session)
    host.commit(session, "split_a")
    state = session.state_as_update()

    error = refusal(
        bo.SessionSaveError, lambda: session.apply_batch([host.updates["header_comment"]])
    )
    assert (error.code, error.part) == ("unsupported-comments", None)
    assert (error.family, error.feature, error.paragraph) == (None, None, None)
    for use in (
        session.state_as_update, session.checkpoint, session.save_snapshot, session.commit_batch,
        lambda: session.apply_batch([host.updates["typed_next"]]),
    ):
        assert refusal(bo.SessionStateError, use).code == "retired"

    restored = host.restore()
    assert restored.state_as_update() == state
    after = refusal(
        bo.InvalidUpdateError,
        lambda: restored.apply_batch([host.updates["after_header_comment"]]),
    )
    assert after.code == "missing-dependencies"
    host.commit(restored, "typed_next")
    assert texts(restored.save_snapshot().bytes)[0] == "Alpha edited twice plain"


@pytest.mark.parametrize(
    ("update", "part"),
    [
        ("control_character", "word/document.xml"),
        # The same update also types valid text in the body.
        ("header_control_character", "word/header1.xml"),
    ],
)
def test_a_control_character_is_refused_with_its_part(host, update, part):
    session = host.restore(OWNER)
    error = refusal(bo.SessionSaveError, lambda: session.apply_batch([host.updates[update]]))
    assert (error.code, error.part) == ("invalid-xml", part)
    assert session.status == "retired"
    assert host.restore().save_snapshot().bytes == host.source


def test_a_session_whose_committed_state_cannot_be_saved_does_not_open(host):
    session = host.restore(OWNER)
    head = host.head
    batch = bo.SessionBatch(
        sequence=1, owner_client_id=OWNER, updates=[host.updates["header_comment"]]
    )
    # The engine only stages savable batches, so take the digest of a log it did not write.
    from hashlib import sha256

    little = lambda number: number.to_bytes(8, "little")
    update = batch.updates[0]
    digest = sha256(
        b"docx-edit.recovery-batch.v1" + head.digest + little(1) + little(OWNER) + little(1)
        + little(len(update)) + update
    ).digest()
    error = refusal(
        bo.SessionSaveError,
        lambda: host.restore(head=bo.SessionHead(1, digest), batches=[batch]),
    )
    assert error.code == "unsupported-comments"
    assert session.status == "ready"


def test_a_duplicate_delivery_needs_no_batch(host):
    session = host.restore(OWNER)
    host.commit(session, "typed", "typed_next")
    host.commit(session, "deleted")
    state, head = session.state_as_update(), session.head
    for name in ("typed", "deleted"):
        assert session.apply_batch([host.updates[name]]) is None
    assert (session.status, session.head) == ("ready", head)
    assert session.state_as_update() == state
    host.save_checkpoint(session)
    assert host.restore().state_as_update() == state


def test_malformed_and_oversized_updates_leave_the_session_ready(host):
    session = host.restore(OWNER)
    state = session.state_as_update()
    typed = host.updates["typed"]
    for updates, code in [
        ([b"\xff\xff\xff"], "invalid-update"),
        ([typed, typed[:-3]], "invalid-update"),
        ([b"\0" * (64 * 1024 * 1024 + 1)], "too-large"),
    ]:
        error = refusal(bo.InvalidUpdateError, lambda: session.apply_batch(updates))
        assert error.code == code
        assert (session.status, session.state_as_update()) == ("ready", state)
    with pytest.raises(ValueError):
        session.apply_batch([])
    assert refusal(bo.InvalidUpdateError, lambda: session.diff(b"\xff")).code == (
        "invalid-state-vector"
    )
    host.commit(session, "typed")


def test_nothing_runs_between_staging_and_the_commit(host):
    session = host.restore(OWNER)
    assert refusal(bo.SessionStateError, session.commit_batch).code == "no-batch"
    assert session.apply_batch([host.updates["typed"]]).head.sequence == 1
    for use in (
        session.state_as_update, session.checkpoint, session.save_snapshot, session.check_save,
        lambda: session.apply_batch([host.updates["typed_next"]]),
        lambda: session.record_saved_paragraph_ids([]),
    ):
        assert refusal(bo.SessionStateError, use).code == "batch-staged"
    assert session.head == host.head

    session.discard_batch()
    assert refusal(bo.SessionStateError, session.commit_batch).code == "retired"
    restored = host.restore()
    assert restored.save_snapshot().bytes == host.source
    restored.close()
    assert refusal(bo.SessionStateError, restored.checkpoint).code == "closed"


def test_storage_that_does_not_match_is_refused(host):
    session = host.restore(OWNER)
    host.commit(session, "typed")
    host.commit(session, "typed_next")
    host.save_checkpoint(session)
    checkpoint = host.checkpoint[1]
    host.checkpoint = None
    first, second = host.log
    opening = host.opening
    stored = {
        "generation": opening.generation, "seed": opening.seed,
        "record": opening.record, "head": opening.head,
    }
    other = lambda **changed: bo.SessionOpening(**{**stored, **changed})
    altered = bo.SessionBatch(sequence=2, owner_client_id=OWNER, updates=first.updates)
    for changed, code in [
        ({"source": host.source + b"\0"}, "source-mismatch"),
        ({"opening": other(generation="draft-2")}, "generation-mismatch"),
        ({"opening": other(seed=opening.seed[:-1])}, "seed-mismatch"),
        ({"opening": other(record=opening.record[:-1])}, "malformed-record"),
        ({"checkpoint": checkpoint[:-1], "batches": []}, "malformed-record"),
        ({"batches": [first]}, "end-mismatch"),
        ({"batches": [second]}, "sequence-gap"),
        ({"batches": [first, altered]}, "end-mismatch"),
        ({"client_id": 1}, "invalid-client-id"),
    ]:
        assert refusal(bo.RecoveryError, lambda: host.restore(**changed)).code == code
    assert host.restore().state_as_update() == session.state_as_update()


def test_saved_paragraph_ids_are_recorded_as_a_batch(host):
    session = host.restore(OWNER)
    host.commit(session, "split_a")
    first = session.save_snapshot()
    ids = dict(first.paragraph_ids)
    body = bo.Document.open(first.bytes).paragraph_ids
    assert len(body) == 5 and set(body) <= set(ids.values())
    assert len(ids) == len(set(ids.values()))

    staged = session.record_saved_paragraph_ids(first.paragraph_ids)
    assert staged.follow_ups == staged.batch.updates != []
    host.store(session, staged)
    assert session.record_saved_paragraph_ids(first.paragraph_ids) is None

    restored = host.restore()
    again = restored.save_snapshot()
    assert (again.bytes, again.paragraph_ids) == (first.bytes, first.paragraph_ids)
    host.commit(restored, "typed")
    later = restored.save_snapshot()
    assert later.paragraph_ids == first.paragraph_ids


def test_one_stale_paragraph_id_records_none(host):
    session = host.restore(OWNER)
    host.commit(session, "split_a")
    (owner, _), *rest = session.save_snapshot().paragraph_ids
    stale = (owner, "0BADF00D")

    alone = refusal(
        bo.StaleParagraphIdsError, lambda: session.record_saved_paragraph_ids([stale])
    )
    assert (alone.stale, session.status) == ([stale], "ready")

    state = session.state_as_update()
    mixed = refusal(
        bo.StaleParagraphIdsError, lambda: session.record_saved_paragraph_ids([stale, *rest])
    )
    assert (mixed.code, mixed.stale) == ("stale-paragraph-ids", [stale])
    assert session.status == "retired"
    assert host.restore().state_as_update() == state


def export(host, client_id):
    """What a worker that opens the committed state and never writes returns."""
    worker = host.restore(client_id)
    snapshot = worker.save_snapshot()
    assert (worker.head, worker.status) == (host.head, "ready")
    return snapshot


def test_an_edit_that_races_a_publication_stays_pending_in_either_order():
    files = []
    for edit_first in (True, False):
        host = Host()
        session = host.restore(OWNER)
        host.commit(session, "split_a")
        snapshot = export(host, 2001)
        assert (snapshot.head, snapshot.content_sequence) == (host.head, 1)

        if edit_first:
            host.commit(session, "typed", "split_b")
        staged = session.record_saved_snapshot(snapshot.identity_record)
        assert staged.follow_ups == staged.batch.updates and len(staged.follow_ups) == 1
        assert staged.content_sequence == (2 if edit_first else 1)
        late = lambda: session.apply_batch([host.updates["typed"], host.updates["split_b"]])
        assert refusal(bo.SessionStateError, late).code == "batch-staged"
        host.store(session, staged)
        if not edit_first:
            assert session.content_sequence == snapshot.content_sequence
            host.commit(session, "typed", "split_b")

        assert host.head.sequence == 3
        assert session.content_sequence == (2 if edit_first else 3) > snapshot.content_sequence
        assert texts(snapshot.bytes)[0] == "Alpha plain"
        assert session.record_saved_snapshot(snapshot.identity_record) is None
        published = dict(snapshot.paragraph_ids)
        for owner, para_id in export(host, 2002).paragraph_ids:
            assert published.get(owner, para_id) == para_id
        from_log = host.restore(2003)
        host.save_checkpoint(session)
        for restored in (from_log, host.restore(2004)):
            assert restored.content_sequence == session.content_sequence
            assert restored.state_as_update() == session.state_as_update()
        files.append(session.save_snapshot().bytes)
    assert [texts(data)[0] for data in files] == ["Alpha edited plain"] * 2
    assert texts(files[0]) == texts(files[1])


def test_a_crash_around_the_commit_of_a_publication_loses_and_repeats_nothing(host):
    session = host.restore(OWNER)
    host.commit(session, "split_a")
    snapshot = export(host, 2001)
    host.commit(session, "typed")
    session.record_saved_snapshot(snapshot.identity_record)
    session.discard_batch()

    second = host.restore(1002)
    assert (second.head.sequence, second.content_sequence) == (2, 2)
    host.persist(second.record_saved_snapshot(snapshot.identity_record))
    # The second owner stops after the host's commit and before it adopts the batch.
    third = host.restore(1003)
    assert (third.head.sequence, third.content_sequence) == (3, 2)
    assert third.content_sequence > snapshot.content_sequence
    assert third.record_saved_snapshot(snapshot.identity_record) is None
    host.save_checkpoint(third)
    fourth = host.restore(1004)
    assert (fourth.head.sequence, fourth.content_sequence) == (3, 2)
    final = fourth.save_snapshot()
    assert final.paragraph_ids == snapshot.paragraph_ids
    assert texts(final.bytes)[0] == "Alpha edited plain"
    # A later save covers the edit, and publishing it adds nothing to the log.
    assert final.content_sequence == fourth.content_sequence
    assert fourth.record_saved_snapshot(final.identity_record) is None


def test_a_snapshot_of_another_history_is_refused_and_changes_nothing(host):
    session = host.restore(OWNER)
    host.commit(session, "split_a")
    record = export(host, 2001).identity_record

    fork = Host()
    fork.commit(fork.restore(OWNER), "typed")
    assert fork.head.sequence == host.head.sequence
    foreign = bo.EditSession.prepare(host.source, generation="draft-2")
    other = bo.EditSession.restore(host.source, foreign, head=foreign.head)

    state = session.state_as_update()
    for refused, code in [
        (export(fork, 2002).identity_record, "unknown-snapshot"),
        (other.save_snapshot().identity_record, "unknown-snapshot"),
        (record[:-1], "malformed-record"),
        (record.replace(b"60000001", b"60000002"), "malformed-record"),
        (session.checkpoint(), "malformed-record"),
        (b"", "malformed-record"),
    ]:
        error = refusal(bo.RecoveryError, lambda: session.record_saved_snapshot(refused))
        assert (error.code, session.status) == (code, "ready")
        assert session.state_as_update() == state

    host.commit(session, "typed")
    host.save_checkpoint(session)
    # Its checkpoint is newer than the snapshot, so this owner cannot tell where that came from.
    late = host.restore(1002)
    error = refusal(bo.RecoveryError, lambda: late.record_saved_snapshot(record))
    assert (error.code, late.status) == ("unknown-snapshot", "ready")
    assert session.record_saved_snapshot(record).content_sequence == 2


def test_another_thread_cannot_use_the_session(host):
    session = host.restore(OWNER)
    failures = []

    def use():
        for action in (session.state_as_update, session.checkpoint, lambda: session.status):
            try:
                action()
            except BaseException as error:
                failures.append(str(error))

    worker = threading.Thread(target=use)
    worker.start()
    worker.join()
    assert len(failures) == 3
    assert all("unsendable" in failure for failure in failures)
    host.commit(session, "typed")
    assert texts(session.save_snapshot().bytes)[0] == "Alpha edited plain"
