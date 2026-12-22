//! Host-only recovery of a document session from its source, its original seed, a checkpoint and
//! the committed batches after it.
//!
//! The inputs are trusted storage, never a peer's bytes. Replay merges everything in one remote
//! transaction on an empty document, so nothing yrs or this crate repairs on a live update is
//! repaired again: the result is the logged state, and the recovering client writes nothing.

use std::cell::{Cell, RefCell};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet, VecDeque};
use std::fmt;
use std::rc::Rc;

use docx_parse::paragraph_identity::{paragraph_ids_by_part, parse_paragraph_id};
use serde::de::DeserializeOwned;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use yrs::updates::decoder::Decode;
use yrs::{
    Any, IdSet, Map, Observable, Out, ReadTxn, Snapshot, Subscription, Transact, TransactionMut,
    Update,
};

use super::{EditSessionCore, Host};
use crate::engine::RelayoutTrigger;
use crate::identity::{
    CommentClaims, GENERATION, PARAGRAPH_IDS, PublishedComments, PublishedRevisions,
    RevisionClaims, SESSION, SavedComment, SeenIds, SourcePackage, comment_claims, revision_claims,
};
use crate::media::MediaSources;
use crate::save::session::{SessionSave, SessionSaveError, SessionSaveOptions};
use crate::{
    EditError, EditResult, EditingDoc, MAX_UPDATE_BYTES, ParagraphRef, PeerMetadataError,
    SEED_CLIENT_START,
};

const MAGIC: [u8; 8] = *b"BORECOV\0";
const FORMAT_VERSION: u32 = 1;
/// Raised when an older engine can no longer continue what this one writes.
const WRITER_VERSION: u32 = 1;
/// What a generation may require of every engine that owns it.
const CAPABILITIES: [&str; 2] = ["comment-metadata-seed-1", "single-transaction-replay-1"];
const MAX_RECORD_BYTES: usize = 4 * MAX_UPDATE_BYTES;
/// Updates in one batch, bytes in one batch, and either over a whole tail.
const MAX_BATCH_UPDATES: usize = 1 << 14;
const MAX_BATCH_BYTES: usize = 2 * MAX_UPDATE_BYTES;
const MAX_TAIL_UPDATES: usize = 1 << 18;
const MAX_TAIL_BYTES: usize = MAX_RECORD_BYTES;
const MAX_GENERATION_BYTES: usize = 256;
/// Committed heads a session still accepts a saved snapshot of.
const MAX_SNAPSHOT_HEADS: usize = 1 << 12;
const CHECKSUM_BYTES: usize = 32;
const HEADER_BYTES: usize = 8 + 4 + 1 + 3 * 8;

#[derive(Clone, Debug, Eq, PartialEq)]
pub enum RecoveryError {
    /// A record that is truncated, corrupt or of another kind.
    Malformed(String),
    TooLarge,
    UnsupportedVersion(u32),
    /// The record needs a newer engine.
    UnsupportedWriter(u32),
    MissingCapability(String),
    InvalidGeneration,
    GenerationMismatch,
    SourceMismatch,
    SeedMismatch,
    /// The checkpoint belongs to another opening.
    CheckpointMismatch,
    InvalidClientId(u64),
    /// The history already names this client.
    ClientInUse(u64),
    SequenceGap {
        expected: u64,
        actual: u64,
    },
    EmptyBatch(u64),
    /// The log does not end at the expected sequence and digest.
    EndMismatch {
        expected: u64,
        actual: u64,
    },
    /// The history up to this sequence waits on updates it does not hold.
    MissingDependencies(u64),
    /// The history extends the seed or names a reserved client outside it.
    ReservedClient(u64),
    /// The recovered state is not the recorded one.
    StateMismatch,
    /// The session was not opened through [`EditSessionCore::restore`].
    NotRecoverable,
    /// The session holds changes no recorded batch carries, or lacks some a batch does.
    Uncommitted,
    /// The snapshot was saved from another generation, another branch of this one or a head this
    /// session no longer remembers.
    UnknownSnapshot,
    /// The snapshot names a paragraph ID no state of this generation held.
    InvalidSnapshot(String),
    /// A peer update this session refuses before applying it.
    InvalidUpdate(String),
    InvalidState(String),
    Metadata(String),
}

impl RecoveryError {
    pub fn code(&self) -> &'static str {
        match self {
            Self::Malformed(_) => "malformed-record",
            Self::TooLarge => "too-large",
            Self::UnsupportedVersion(_) => "unsupported-version",
            Self::UnsupportedWriter(_) => "unsupported-writer",
            Self::MissingCapability(_) => "missing-capability",
            Self::InvalidGeneration => "invalid-generation",
            Self::GenerationMismatch => "generation-mismatch",
            Self::SourceMismatch => "source-mismatch",
            Self::SeedMismatch => "seed-mismatch",
            Self::CheckpointMismatch => "checkpoint-mismatch",
            Self::InvalidClientId(_) => "invalid-client-id",
            Self::ClientInUse(_) => "client-in-use",
            Self::SequenceGap { .. } => "sequence-gap",
            Self::EmptyBatch(_) => "empty-batch",
            Self::EndMismatch { .. } => "end-mismatch",
            Self::MissingDependencies(_) => "missing-dependencies",
            Self::ReservedClient(_) => "reserved-client",
            Self::StateMismatch => "state-mismatch",
            Self::NotRecoverable => "not-recoverable",
            Self::Uncommitted => "uncommitted-changes",
            Self::UnknownSnapshot => "unknown-snapshot",
            Self::InvalidSnapshot(_) => "invalid-snapshot",
            Self::InvalidUpdate(_) => "invalid-update",
            Self::InvalidState(_) => "invalid-state",
            Self::Metadata(_) => "invalid-metadata",
        }
    }
}

impl fmt::Display for RecoveryError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Malformed(detail) => write!(f, "malformed recovery record: {detail}"),
            Self::TooLarge => f.write_str("recovery data exceeds its size limit"),
            Self::UnsupportedVersion(version) => {
                write!(f, "unsupported recovery record version {version}")
            }
            Self::UnsupportedWriter(version) => {
                write!(f, "the document needs engine recovery version {version}")
            }
            Self::MissingCapability(name) => {
                write!(f, "the document needs the engine capability {name:?}")
            }
            Self::InvalidGeneration => f.write_str("invalid document generation"),
            Self::GenerationMismatch => f.write_str("the record belongs to another generation"),
            Self::SourceMismatch => f.write_str("the source is not the recorded one"),
            Self::SeedMismatch => f.write_str("the seed is not the recorded one"),
            Self::CheckpointMismatch => f.write_str("the checkpoint belongs to another opening"),
            Self::InvalidClientId(client) => write!(f, "invalid owner client id {client}"),
            Self::ClientInUse(client) => {
                write!(f, "client id {client} is already in the document's history")
            }
            Self::SequenceGap { expected, actual } => {
                write!(f, "expected batch {expected}, got {actual}")
            }
            Self::EmptyBatch(sequence) => write!(f, "batch {sequence} carries no update"),
            Self::EndMismatch { expected, actual } => write!(
                f,
                "the log ends at batch {actual}, not at the expected batch {expected} or its content"
            ),
            Self::MissingDependencies(sequence) => {
                write!(f, "the history up to batch {sequence} misses updates")
            }
            Self::ReservedClient(client) => {
                write!(f, "the history writes as the reserved client {client}")
            }
            Self::StateMismatch => f.write_str("the recovered state is not the recorded one"),
            Self::NotRecoverable => f.write_str("the session has no recovery opening"),
            Self::Uncommitted => f.write_str("the session's state and its recorded batches differ"),
            Self::UnknownSnapshot => {
                f.write_str("the snapshot was not saved from this session's recent history")
            }
            Self::InvalidSnapshot(error) => write!(f, "invalid saved snapshot: {error}"),
            Self::InvalidUpdate(error) => write!(f, "invalid peer update: {error}"),
            Self::InvalidState(error) => write!(f, "invalid recovery state: {error}"),
            Self::Metadata(error) => write!(f, "invalid recovery metadata: {error}"),
        }
    }
}

impl std::error::Error for RecoveryError {}

fn invalid_state(error: impl fmt::Display) -> RecoveryError {
    RecoveryError::InvalidState(error.to_string())
}

/// What the host stores once per generation, unchanged until it closes.
#[derive(Clone, Debug)]
pub struct RecoveryOpening {
    /// The Yrs v1 update every replica of the generation loads first.
    pub seed: Vec<u8>,
    pub record: Vec<u8>,
    /// The head before the first batch.
    pub head: RecoveryHead,
}

/// A position in a generation's log: the last batch and a digest of the opening and every batch
/// up to it. Persist both in the transaction that commits the batch.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub struct RecoveryHead {
    pub sequence: u64,
    pub digest: [u8; 32],
}

/// One atomically committed batch.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct CommittedBatch {
    pub sequence: u64,
    /// The client id of the owner that committed it, whether or not it wrote a follow-up.
    pub owner_client_id: u64,
    /// Every update the owner's session emitted for the batch, in order and byte for byte: what
    /// [`EditSessionCore::drain_update_event`] returns without its first byte. An input that emits
    /// nothing changed nothing and is no batch.
    pub updates: Vec<Vec<u8>>,
}

impl RecoveryHead {
    /// The head after `batch`, which must be the next one.
    pub fn advance(&self, batch: &CommittedBatch) -> Result<Self, RecoveryError> {
        let expected = self
            .sequence
            .checked_add(1)
            .ok_or_else(|| RecoveryError::Malformed("sequence overflow".to_owned()))?;
        if batch.sequence != expected {
            return Err(RecoveryError::SequenceGap {
                expected,
                actual: batch.sequence,
            });
        }
        if batch.updates.is_empty() {
            return Err(RecoveryError::EmptyBatch(batch.sequence));
        }
        check_owner(batch.owner_client_id)?;
        check_updates_size(&batch.updates)?;
        let mut digest = Sha256::new();
        digest.update(b"docx-edit.recovery-batch.v1");
        digest.update(self.digest);
        digest.update(batch.sequence.to_le_bytes());
        digest.update(batch.owner_client_id.to_le_bytes());
        digest.update((batch.updates.len() as u64).to_le_bytes());
        for update in &batch.updates {
            digest.update((update.len() as u64).to_le_bytes());
            digest.update(update);
        }
        Ok(Self {
            sequence: batch.sequence,
            digest: digest.finalize().into(),
        })
    }
}

pub struct RecoveryInput<'a> {
    pub generation: &'a str,
    pub source: Vec<u8>,
    pub seed: &'a [u8],
    pub record: &'a [u8],
    pub checkpoint: Option<&'a [u8]>,
    /// Every batch after the checkpoint, or after the opening without one.
    pub tail: &'a [CommittedBatch],
    /// The committed head as the host stored it.
    pub end: RecoveryHead,
}

/// What a recoverable session knows of its log.
pub(super) struct RecoveryState {
    opening: [u8; 32],
    head: RecoveryHead,
    /// Digests of the updates the session has emitted since the last recorded batch.
    emitted: Rc<RefCell<Emitted>>,
    _updates: Subscription,
    /// Earlier owners of the generation.
    owners: BTreeSet<u64>,
    /// The last batch that did more than publish paragraph IDs.
    content_sequence: u64,
    /// The claims at `head`.
    claims: ClaimCounts,
    /// The comment and revision claims at `head`, and any
    /// [`EditSessionCore::record_saved_snapshot`] wrote since.
    word_claims: WordClaims,
    /// Whether any claim was written since `head`.
    claims_written: Rc<Cell<bool>>,
    _claims: Subscription,
    /// The latest committed heads this session has held, `head` included.
    heads: VecDeque<RecoveryHead>,
    /// The Word paragraph ID the source gave each seeded paragraph.
    seeded_ids: HashMap<String, u32>,
}

impl RecoveryState {
    /// The claims `doc` holds now, scanned only when one was written since `head`.
    fn current_claims(&self, doc: &EditingDoc) -> ClaimCounts {
        if self.claims_written.get() {
            ClaimCounts::read(&doc.yrs_doc().transact())
        } else {
            self.claims
        }
    }

    /// Refuses claims a peer added, replaced or removed for a comment or a revision. Only an owner
    /// publishes one, through [`EditSessionCore::record_saved_snapshot`].
    fn check_word_claims(&self, doc: &EditingDoc) -> Result<(), RecoveryError> {
        if self.claims_written.get()
            && WordClaims::read(&doc.yrs_doc().transact()) != self.word_claims
        {
            return Err(RecoveryError::InvalidUpdate(
                "an update changes the published ids of a comment or a revision".to_owned(),
            ));
        }
        Ok(())
    }

    /// The content sequence once `batch`, which leaves `claims`, is committed.
    fn content_sequence_after(
        &self,
        batch: &CommittedBatch,
        claims: ClaimCounts,
    ) -> Result<u64, RecoveryError> {
        let [update] = batch.updates.as_slice() else {
            return Ok(batch.sequence);
        };
        if claims == self.claims {
            return Ok(batch.sequence);
        }
        let update = Update::decode_v1(update).map_err(invalid_state)?;
        let publishes = ClaimWrites::of(&update, batch.owner_client_id)
            .is_some_and(|writes| claims == self.claims.publishing(writes));
        Ok(if publishes {
            self.content_sequence
        } else {
            batch.sequence
        })
    }
}

fn remember(heads: &mut VecDeque<RecoveryHead>, head: RecoveryHead) {
    if heads.len() == MAX_SNAPSHOT_HEADS {
        heads.pop_front();
    }
    heads.push_back(head);
}

/// How many paragraph ID claims a state holds, and how many of them are published.
#[derive(Clone, Copy, Debug, Default, Eq, PartialEq)]
struct ClaimCounts {
    all: usize,
    published: usize,
}

impl ClaimCounts {
    fn read<T: ReadTxn>(txn: &T) -> Self {
        let mut counts = Self::default();
        let Some(claims) = txn.get_map(PARAGRAPH_IDS) else {
            return counts;
        };
        for (_, claim) in claims.iter(txn) {
            counts.all += 1;
            if let Out::Any(Any::Map(claim)) = claim
                && matches!(claim.get("published"), Some(Any::Bool(true)))
            {
                counts.published += 1;
            }
        }
        counts
    }

    /// The counts after an update of `writes` that only publishes: each write replaces an
    /// unpublished claim or adds a published one. An update that reaches them did nothing else,
    /// since one write can publish at most one claim.
    fn publishing(self, writes: ClaimWrites) -> Self {
        Self {
            all: self.all + writes.added,
            published: self.published + writes.all,
        }
    }
}

/// The map entries an owner's update writes, if that is all it does.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
struct ClaimWrites {
    all: usize,
    /// Those that replace no entry.
    added: usize,
}

impl ClaimWrites {
    /// `None` when another client than `owner` writes too, or more is deleted than replaced.
    fn of(update: &Update, owner: u64) -> Option<Self> {
        let count = |ids: &IdSet| -> usize {
            ids.iter()
                .flat_map(|(_, ranges)| ranges.iter())
                .map(|range| (range.end - range.start) as usize)
                .sum()
        };
        let written = update.insertions(true);
        let all = count(&written);
        let added = all.checked_sub(count(update.delete_set()))?;
        (all > 0 && written.client_ids().all(|client| client.get() == owner))
            .then_some(Self { all, added })
    }
}

/// The claims that hold Word ids besides paragraph IDs.
#[derive(Debug, Eq, PartialEq)]
struct WordClaims {
    comments: CommentClaims,
    revisions: RevisionClaims,
}

impl WordClaims {
    fn read<T: ReadTxn>(txn: &T) -> Self {
        Self {
            comments: comment_claims(txn),
            revisions: revision_claims(txn),
        }
    }
}

struct Published {
    comments: PublishedComments,
    revisions: PublishedRevisions,
}

impl Published {
    /// Adds what the claims that differ between `before` and `after` hold, the claims around an
    /// update that only publishes.
    fn adopt(&mut self, before: &WordClaims, after: WordClaims) {
        for (key, claim) in after.comments {
            if before.comments.get(&key) != Some(&claim)
                && let Some(comment) = claim
            {
                self.comments.insert(comment.key.clone(), comment);
            }
        }
        for (revision, claim) in after.revisions {
            if before.revisions.get(&revision) != Some(&claim)
                && let Some(id) = claim
            {
                self.revisions.insert(id, revision);
            }
        }
    }
}

#[derive(Default)]
struct Emitted {
    digests: Vec<[u8; 32]>,
    /// More than any batch may carry, so no batch can account for them.
    overflowed: bool,
}

impl Emitted {
    fn push(&mut self, update: &[u8]) {
        if self.overflowed || self.digests.len() == MAX_BATCH_UPDATES {
            self.overflowed = true;
            self.digests = Vec::new();
        } else {
            self.digests.push(digest(update));
        }
    }

    fn is_empty(&self) -> bool {
        !self.overflowed && self.digests.is_empty()
    }

    fn matches(&self, updates: &[Vec<u8>]) -> bool {
        !self.overflowed
            && self.digests.len() == updates.len()
            && self
                .digests
                .iter()
                .zip(updates)
                .all(|(emitted, update)| *emitted == digest(update))
    }
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct OpeningWire {
    writer: u32,
    engine: String,
    capabilities: Vec<String>,
    generation: String,
    source_digest: String,
    seed_digest: [u8; 32],
    package_depth: usize,
    media_sources: String,
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct CheckpointWire {
    writer: u32,
    engine: String,
    opening: [u8; 32],
    sequence: u64,
    digest: [u8; 32],
    state: [u8; 32],
    owners: BTreeSet<u64>,
    seen: Option<(Vec<u32>, Vec<String>)>,
    saved_revision_ids: Option<BTreeMap<u32, String>>,
    /// Absent in earlier checkpoints, whose whole history then counts as content.
    #[serde(default)]
    content_sequence: Option<u64>,
    /// The comments owners published. Never read back from `state`, which peers write too.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    comments: Vec<SavedComment>,
    /// The Word revision ids owners published, likewise.
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    revisions: PublishedRevisions,
}

#[derive(Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct SnapshotWire {
    writer: u32,
    engine: String,
    sequence: u64,
    digest: [u8; 32],
    paragraph_ids: Vec<(String, String)>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    comments: Vec<SavedComment>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    revisions: PublishedRevisions,
}

/// A DOCX saved from a committed head and the paragraph IDs it holds.
#[derive(Clone, Debug)]
pub struct SavedSnapshot {
    pub save: SessionSave,
    /// The IDs bound to that head, those of comments and suggestions included, for
    /// [`EditSessionCore::record_saved_snapshot`]. Store it with the bytes of `save`: it does not
    /// name them.
    pub record: Vec<u8>,
    /// The `(owner, ID)` pairs of the paragraphs in `record`.
    pub paragraph_ids: Vec<(String, String)>,
}

/// Why [`EditSessionCore::save_snapshot`] saved nothing.
#[derive(Debug)]
pub enum SnapshotError {
    Save(SessionSaveError),
    Recovery(RecoveryError),
}

impl From<SessionSaveError> for SnapshotError {
    fn from(error: SessionSaveError) -> Self {
        Self::Save(error)
    }
}

impl From<RecoveryError> for SnapshotError {
    fn from(error: RecoveryError) -> Self {
        Self::Recovery(error)
    }
}

impl fmt::Display for SnapshotError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Save(error) => write!(f, "{error}"),
            Self::Recovery(error) => write!(f, "{error}"),
        }
    }
}

impl std::error::Error for SnapshotError {}

#[derive(Clone, Copy)]
enum Kind {
    Opening = 1,
    Checkpoint = 2,
    Snapshot = 3,
}

fn digest(bytes: &[u8]) -> [u8; 32] {
    Sha256::digest(bytes).into()
}

/// Magic, version, kind and three section lengths, the sections, then a SHA-256 of it all.
fn frame(
    kind: Kind,
    header: &impl Serialize,
    first: &[u8],
    second: &[u8],
) -> Result<Vec<u8>, RecoveryError> {
    let header =
        serde_json::to_vec(header).map_err(|error| RecoveryError::Malformed(error.to_string()))?;
    let sections = [header.as_slice(), first, second];
    let length = sections
        .iter()
        .fold(HEADER_BYTES + CHECKSUM_BYTES, |length, section| {
            length.saturating_add(section.len())
        });
    if length > MAX_RECORD_BYTES {
        return Err(RecoveryError::TooLarge);
    }
    let mut bytes = Vec::with_capacity(length);
    bytes.extend_from_slice(&MAGIC);
    bytes.extend_from_slice(&FORMAT_VERSION.to_le_bytes());
    bytes.push(kind as u8);
    for section in sections {
        bytes.extend_from_slice(&(section.len() as u64).to_le_bytes());
    }
    for section in sections {
        bytes.extend_from_slice(section);
    }
    let checksum = digest(&bytes);
    bytes.extend_from_slice(&checksum);
    Ok(bytes)
}

fn unframe<T: DeserializeOwned>(
    kind: Kind,
    bytes: &[u8],
) -> Result<(T, &[u8], &[u8]), RecoveryError> {
    let malformed = |detail: &str| RecoveryError::Malformed(detail.to_owned());
    if bytes.len() > MAX_RECORD_BYTES {
        return Err(RecoveryError::TooLarge);
    }
    if bytes.len() < HEADER_BYTES + CHECKSUM_BYTES {
        return Err(malformed("truncated"));
    }
    if bytes[..8] != MAGIC {
        return Err(malformed("unknown magic"));
    }
    let version = u32::from_le_bytes(bytes[8..12].try_into().expect("four bytes"));
    if version != FORMAT_VERSION {
        return Err(RecoveryError::UnsupportedVersion(version));
    }
    let (data, checksum) = bytes.split_at(bytes.len() - CHECKSUM_BYTES);
    if digest(data) != checksum {
        return Err(malformed("truncated or corrupt"));
    }
    if data[12] != kind as u8 {
        return Err(malformed("another kind of record"));
    }
    let mut rest = &data[HEADER_BYTES..];
    let mut sections = [&[][..]; 3];
    for (index, section) in sections.iter_mut().enumerate() {
        let at = 13 + index * 8;
        let length = u64::from_le_bytes(data[at..at + 8].try_into().expect("eight bytes"));
        let taken = usize::try_from(length)
            .ok()
            .and_then(|length| rest.split_at_checked(length))
            .ok_or_else(|| malformed("invalid section length"))?;
        (*section, rest) = taken;
    }
    if !rest.is_empty() {
        return Err(malformed("trailing bytes"));
    }
    let header = serde_json::from_slice(sections[0])
        .map_err(|error| RecoveryError::Malformed(error.to_string()))?;
    Ok((header, sections[1], sections[2]))
}

fn check_writer(writer: u32) -> Result<(), RecoveryError> {
    if writer == 0 || writer > WRITER_VERSION {
        return Err(RecoveryError::UnsupportedWriter(writer));
    }
    Ok(())
}

fn check_owner(client: u64) -> Result<(), RecoveryError> {
    if (2..SEED_CLIENT_START).contains(&client) {
        Ok(())
    } else {
        Err(RecoveryError::InvalidClientId(client))
    }
}

fn check_updates_size(updates: &[Vec<u8>]) -> Result<(), RecoveryError> {
    let bytes = updates
        .iter()
        .fold(0usize, |bytes, update| bytes.saturating_add(update.len()));
    if updates.len() > MAX_BATCH_UPDATES
        || bytes > MAX_BATCH_BYTES
        || updates.iter().any(|update| update.len() > MAX_UPDATE_BYTES)
    {
        return Err(RecoveryError::TooLarge);
    }
    Ok(())
}

/// A reserved client per source and generation, so that no two generations share clocks. The first
/// reserved client marks comment seeds and the last two sync browsers.
fn seed_client(source_digest: &str, generation: &str) -> u64 {
    let mut hash = Sha256::new();
    hash.update(b"docx-edit.recovery-seed.v1");
    hash.update(source_digest);
    hash.update(generation);
    let hash = hash.finalize();
    let hash = u64::from_le_bytes(hash[..8].try_into().expect("eight bytes"));
    SEED_CLIENT_START + 1 + hash % ((1 << 49) - 3)
}

fn clocks(snapshot: &Snapshot) -> BTreeMap<u64, u32> {
    snapshot
        .state_map
        .iter()
        .filter(|(_, clock)| **clock != 0)
        .map(|(client, clock)| (client.get(), *clock))
        .collect()
}

/// A digest of which structs a state holds and which of them are deleted. Unlike the encoded
/// state, it does not depend on how a replica merged or collected them.
fn state_fingerprint(snapshot: &Snapshot) -> [u8; 32] {
    let mut hash = Sha256::new();
    let clocks = clocks(snapshot);
    hash.update((clocks.len() as u64).to_le_bytes());
    for (client, clock) in clocks {
        hash.update(client.to_le_bytes());
        hash.update(clock.to_le_bytes());
    }
    for (client, ranges) in snapshot.delete_set.iter() {
        for range in ranges.iter() {
            hash.update(client.get().to_le_bytes());
            hash.update(range.start.to_le_bytes());
            hash.update(range.end.to_le_bytes());
        }
    }
    hash.finalize().into()
}

fn merge(txn: &mut TransactionMut<'_>, bytes: &[u8], sequence: u64) -> Result<(), RecoveryError> {
    let update = decode(txn, bytes)?;
    integrate(txn, update, sequence)
}

fn decode(txn: &TransactionMut<'_>, bytes: &[u8]) -> Result<Update, RecoveryError> {
    let client = txn.doc().client_id().get();
    crate::comment_seed::check_update(client, bytes).map_err(invalid_state)?;
    Update::decode_v1(bytes).map_err(invalid_state)
}

fn integrate(
    txn: &mut TransactionMut<'_>,
    update: Update,
    sequence: u64,
) -> Result<(), RecoveryError> {
    txn.apply_update(update).map_err(invalid_state)?;
    if txn.has_missing_updates() {
        return Err(RecoveryError::MissingDependencies(sequence));
    }
    Ok(())
}

struct Checkpoint<'a> {
    wire: CheckpointWire,
    state: &'a [u8],
    provenance: &'a [u8],
}

struct Replayed {
    seed_clocks: BTreeMap<u64, u32>,
    seed: [u8; 32],
    state: [u8; 32],
    clocks: BTreeMap<u64, u32>,
    content_sequence: u64,
    claims: ClaimCounts,
    word_claims: WordClaims,
    published: Published,
}

/// Merges the seed, the checkpoint and the tail into the empty `doc` in one transaction.
fn replay(
    doc: &EditingDoc,
    seed: &[u8],
    checkpoint: Option<&Checkpoint<'_>>,
    tail: &[CommittedBatch],
) -> Result<Replayed, RecoveryError> {
    let mut txn = doc.yrs_doc().transact_mut();
    let start = checkpoint.map_or(0, |checkpoint| checkpoint.wire.sequence);
    merge(&mut txn, seed, 0)?;
    let snapshot = txn.snapshot();
    let seed_clocks = clocks(&snapshot);
    let seed = state_fingerprint(&snapshot);
    if let Some(checkpoint) = checkpoint {
        merge(&mut txn, checkpoint.state, start)?;
        if state_fingerprint(&txn.snapshot()) != checkpoint.wire.state {
            return Err(RecoveryError::StateMismatch);
        }
    }
    let mut content_sequence = checkpoint.map_or(0, |checkpoint| {
        checkpoint.wire.content_sequence.unwrap_or(start)
    });
    if content_sequence > start {
        return Err(RecoveryError::Malformed(
            "the content sequence passes the checkpoint".to_owned(),
        ));
    }
    let mut published = Published {
        comments: checkpoint
            .iter()
            .flat_map(|checkpoint| &checkpoint.wire.comments)
            .map(|comment| (comment.key.clone(), comment.clone()))
            .collect(),
        revisions: checkpoint.map_or_else(PublishedRevisions::new, |checkpoint| {
            checkpoint.wire.revisions.clone()
        }),
    };
    for batch in tail {
        let mut only_publishes = batch.updates.len() == 1;
        for bytes in &batch.updates {
            let update = decode(&txn, bytes)?;
            let before = ClaimWrites::of(&update, batch.owner_client_id).map(|writes| {
                (
                    ClaimCounts::read(&txn).publishing(writes),
                    WordClaims::read(&txn),
                )
            });
            integrate(&mut txn, update, batch.sequence)?;
            match before {
                Some((expected, before)) if expected == ClaimCounts::read(&txn) => {
                    published.adopt(&before, WordClaims::read(&txn));
                }
                _ => only_publishes = false,
            }
        }
        if !only_publishes {
            content_sequence = batch.sequence;
        }
    }
    let claims = ClaimCounts::read(&txn);
    let word_claims = WordClaims::read(&txn);
    let snapshot = txn.snapshot();
    let clocks = clocks(&snapshot);
    for (client, clock) in &clocks {
        let extended = match seed_clocks.get(client) {
            Some(seeded) => seeded != clock,
            None => *client == 1 || *client >= SEED_CLIENT_START,
        };
        if extended {
            return Err(RecoveryError::ReservedClient(*client));
        }
    }
    Ok(Replayed {
        seed_clocks,
        seed,
        state: state_fingerprint(&snapshot),
        clocks,
        content_sequence,
        claims,
        word_claims,
        published,
    })
}

impl EditingDoc {
    /// Refuses remote updates that write as the seed, an earlier owner or this replica. Only a
    /// recovered document records those clocks.
    pub(crate) fn check_frozen_clocks(&self, updates: &[Update]) -> EditResult<()> {
        match updates
            .iter()
            .find_map(|update| self.extended_client(update))
        {
            Some(client) => Err(EditError::InvalidUpdate(format!(
                "update extends the reserved client {client}"
            ))),
            None => Ok(()),
        }
    }

    fn extended_client(&self, update: &Update) -> Option<u64> {
        let frozen = self.frozen_clocks.get()?;
        let own_clock = self.own_clock();
        let limit = |client: u64| {
            if client == self.client_id() {
                return Some(own_clock);
            }
            let reserved = client == 1 || client >= SEED_CLIENT_START;
            frozen.get(&client).copied().or(reserved.then_some(0))
        };
        [&update.insertions(true), update.delete_set()]
            .into_iter()
            .find_map(|ids| {
                ids.iter().find_map(|(client, ranges)| {
                    let limit = limit(client.get())?;
                    ranges
                        .iter()
                        .any(|range| range.end > limit)
                        .then_some(client.get())
                })
            })
    }

    /// Records what the source's stories give a save as `seed` wrote them, so that a later
    /// engine compares edits with that seed rather than with its own. Returns the Word paragraph
    /// ID of each seeded paragraph.
    fn pin_save_seed(&self, seed: &[u8]) -> EditResult<HashMap<String, u32>> {
        let Some(index) = self.source_index() else {
            return Ok(HashMap::new());
        };
        let seeded = Self::new(self.client_id());
        seeded.retain_source(SourcePackage::Ready(index));
        *seeded.metadata.lock().unwrap() = self.source_metadata();
        *seeded.media.lock().unwrap() = self.media_table();
        seeded.set_media_sources(self.media_sources());
        seeded.package_depth.set(self.package_depth.get());
        seeded.apply_verbatim_v1(seed)?;
        seeded.capture_comparison_save_seed();
        let paragraphs = seeded.paragraph_identities().paragraphs.into_iter();
        Ok(paragraphs
            .filter_map(|paragraph| match paragraph.paragraph {
                ParagraphRef::Session { para_id, .. } => {
                    Some((para_id, parse_paragraph_id(&paragraph.ooxml_para_id?)?))
                }
                ParagraphRef::Source(_) => None,
            })
            .collect())
    }
}

impl EditSessionCore {
    /// Seeds `source` for a new generation. The result depends on the source, the generation and
    /// the engine alone; the host stores it and never seeds the generation again.
    pub fn prepare_recovery(
        source: &[u8],
        generation: &str,
    ) -> Result<RecoveryOpening, RecoveryError> {
        if generation.is_empty() || generation.len() > MAX_GENERATION_BYTES {
            return Err(RecoveryError::InvalidGeneration);
        }
        let source_digest = crate::seed::package_digest(source);
        let doc = EditingDoc::new(seed_client(&source_digest, generation));
        crate::seed::seed_stories_with_limits(&doc, source, &docx_parse::ParseLimits::default())
            .map_err(RecoveryError::InvalidState)?;
        docx_parse::nesting::with_nesting_stack(doc.package_depth.get(), || {
            doc.begin_opening(Some(generation));
            let seed = doc.encode_state_as_update_v1();
            let metadata = doc.encode_peer_metadata().map_err(metadata_error)?;
            let sources = doc.media_sources();
            let record = frame(
                Kind::Opening,
                &OpeningWire {
                    writer: WRITER_VERSION,
                    engine: env!("CARGO_PKG_VERSION").to_owned(),
                    capabilities: CAPABILITIES.map(str::to_owned).to_vec(),
                    generation: generation.to_owned(),
                    source_digest,
                    seed_digest: digest(&seed),
                    package_depth: doc.package_depth.get(),
                    media_sources: if sources.is_empty() {
                        String::new()
                    } else {
                        sources.to_json()
                    },
                },
                &metadata,
                &[],
            )?;
            let head = RecoveryHead {
                sequence: 0,
                digest: digest(&record),
            };
            Ok(RecoveryOpening { seed, record, head })
        })
    }

    /// Opens a new session holding exactly the committed state `input` describes, or none.
    ///
    /// `client_id` must be new to the generation. The session writes nothing while it opens; its
    /// later remote updates may not extend the seed or any earlier owner.
    pub fn restore(
        client_id: u64,
        host: Host,
        input: RecoveryInput<'_>,
    ) -> Result<Self, RecoveryError> {
        check_owner(client_id)?;
        let (opening, metadata, _) = unframe::<OpeningWire>(Kind::Opening, input.record)?;
        check_writer(opening.writer)?;
        if let Some(missing) = opening
            .capabilities
            .iter()
            .find(|name| !CAPABILITIES.contains(&name.as_str()))
        {
            return Err(RecoveryError::MissingCapability(missing.clone()));
        }
        if opening.generation != input.generation {
            return Err(RecoveryError::GenerationMismatch);
        }
        if opening.source_digest != crate::seed::package_digest(&input.source) {
            return Err(RecoveryError::SourceMismatch);
        }
        if opening.seed_digest != digest(input.seed) {
            return Err(RecoveryError::SeedMismatch);
        }
        let opening_digest = digest(input.record);
        let checkpoint = input
            .checkpoint
            .map(|bytes| {
                let (wire, state, provenance) = unframe::<CheckpointWire>(Kind::Checkpoint, bytes)?;
                check_writer(wire.writer)?;
                if wire.opening != opening_digest {
                    return Err(RecoveryError::CheckpointMismatch);
                }
                Ok(Checkpoint {
                    wire,
                    state,
                    provenance,
                })
            })
            .transpose()?;
        let mut head = RecoveryHead {
            sequence: 0,
            digest: opening_digest,
        };
        let mut heads = VecDeque::from([head]);
        let mut owners = BTreeSet::new();
        if let Some(Checkpoint { wire, .. }) = &checkpoint {
            head = RecoveryHead {
                sequence: wire.sequence,
                digest: wire.digest,
            };
            remember(&mut heads, head);
            owners.extend(&wire.owners);
        }
        let (mut tail_updates, mut tail_bytes) = (0usize, 0usize);
        for batch in input.tail {
            tail_updates = tail_updates.saturating_add(batch.updates.len());
            tail_bytes = batch.updates.iter().fold(tail_bytes, |bytes, update| {
                bytes.saturating_add(update.len())
            });
            if tail_updates > MAX_TAIL_UPDATES || tail_bytes > MAX_TAIL_BYTES {
                return Err(RecoveryError::TooLarge);
            }
            head = head.advance(batch)?;
            remember(&mut heads, head);
            owners.insert(batch.owner_client_id);
        }
        if head != input.end {
            return Err(RecoveryError::EndMismatch {
                expected: input.end.sequence,
                actual: head.sequence,
            });
        }
        if owners.contains(&client_id) {
            return Err(RecoveryError::ClientInUse(client_id));
        }

        let core = Self::new(client_id, host);
        core.engine.depth.set(opening.package_depth);
        core.on_stack(|| {
            let doc = core.engine.doc();
            let bootstrap = doc
                .prepare_peer_bootstrap(input.seed, metadata, Some(input.source.into()))
                .map_err(metadata_error)?;
            let retained = doc
                .install_peer_bootstrap(bootstrap, core.host.entropy())
                .map_err(metadata_error)?;
            doc.package_depth.set(opening.package_depth);
            if !opening.media_sources.is_empty() {
                let sources = MediaSources::from_json(&opening.media_sources)
                    .map_err(|error| RecoveryError::Malformed(error.to_string()))?;
                doc.set_media_sources(sources);
            }
            let seeded_ids = doc.pin_save_seed(input.seed).map_err(invalid_state)?;
            let replayed = replay(doc, input.seed, checkpoint.as_ref(), input.tail)?;
            if replayed.clocks.contains_key(&client_id) {
                return Err(RecoveryError::ClientInUse(client_id));
            }
            core.install_recovered(&replayed, checkpoint.as_ref(), input.tail.is_empty())?;
            let txn = doc.yrs_doc().transact();
            let generation = txn
                .get_map(SESSION)
                .and_then(|session| crate::map_string(&session, &txn, GENERATION));
            if generation.as_deref() != Some(input.generation) {
                return Err(RecoveryError::GenerationMismatch);
            }
            if state_fingerprint(&txn.snapshot()) != replayed.state {
                return Err(RecoveryError::StateMismatch);
            }
            drop(txn);

            let mut frozen = replayed.seed_clocks.clone();
            for owner in &owners {
                frozen.insert(*owner, replayed.clocks.get(owner).copied().unwrap_or(0));
            }
            doc.joined_seed_clients
                .get_or_init(|| replayed.seed_clocks.keys().copied().collect());
            doc.frozen_clocks.get_or_init(|| frozen);
            doc.set_published_comments(replayed.published.comments);
            doc.set_published_revisions(replayed.published.revisions);
            core.docx_source.replace(Some(retained.source));
            core.docx_digest.replace(Some(retained.digest));
            core.engine.set_partial_document(false);
            core.engine.set_relayout_trigger(RelayoutTrigger::Open);
            doc.rotate_version(core.host.entropy());
            if let Some(ids) = checkpoint.and_then(|saved| saved.wire.saved_revision_ids) {
                *doc.saved_revision_ids.lock().unwrap() = Some((doc.version(), ids));
            }
            let emitted = Rc::new(RefCell::new(Emitted::default()));
            let observed = Rc::clone(&emitted);
            let updates = doc
                .observe_update_v1(move |update, _| observed.borrow_mut().push(update))
                .map_err(invalid_state)?;
            let claims_written = Rc::new(Cell::new(false));
            let written = Rc::clone(&claims_written);
            let claims = doc.yrs_doc().transact().get_map(PARAGRAPH_IDS);
            let claims = claims.ok_or_else(|| invalid_state("no paragraph ID claims"))?;
            let claims = claims.observe(move |_, _| written.set(true));
            core.recovery.replace(Some(RecoveryState {
                opening: opening_digest,
                head,
                emitted,
                _updates: updates,
                owners,
                content_sequence: replayed.content_sequence,
                claims: replayed.claims,
                word_claims: replayed.word_claims,
                claims_written,
                _claims: claims,
                heads,
                seeded_ids,
            }));
            Ok(())
        })?;
        Ok(core)
    }

    /// Restores the state replay does not carry: comment changes, edit provenance and identities.
    fn install_recovered(
        &self,
        replayed: &Replayed,
        checkpoint: Option<&Checkpoint<'_>>,
        at_checkpoint: bool,
    ) -> Result<(), RecoveryError> {
        let doc = self.engine.doc();
        doc.rebase_comment_writes(Default::default());
        if let Some(checkpoint) = checkpoint {
            if let Some((ids, keys)) = &checkpoint.wire.seen {
                doc.reserve_seen(&SeenIds::from_parts(ids, keys));
            }
            doc.install_bootstrap_provenance(checkpoint.state, checkpoint.provenance);
            if !at_checkpoint {
                // The tail may have touched any recorded paragraph.
                let mut provenance = doc.provenance_checkpoint();
                let recorded: Vec<_> = provenance
                    .equal_output_candidates()
                    .map(str::to_owned)
                    .collect();
                for key in recorded {
                    provenance.mark(key);
                }
                doc.restore_provenance(provenance);
            }
        }
        if replayed.state == replayed.seed {
            doc.mark_seeded();
        }
        Ok(())
    }

    /// Whether the peer updates `updates` could be applied in order: within the size limit, well
    /// formed, writing as no reserved client and waiting on nothing. Changes nothing. A passed
    /// check does not replace [`Self::has_pending_update`] after applying them.
    pub fn check_remote_batch(&self, updates: &[Vec<u8>]) -> Result<(), RecoveryError> {
        let recovery = self.recovery.borrow();
        let next = recovery
            .as_ref()
            .ok_or(RecoveryError::NotRecoverable)?
            .head
            .sequence
            .saturating_add(1);
        if updates.is_empty() {
            return Err(RecoveryError::EmptyBatch(next));
        }
        check_updates_size(updates)?;
        let missing = || RecoveryError::MissingDependencies(next);
        let doc = self.engine.doc();
        let mut known: BTreeMap<u64, u32> = {
            let txn = doc.yrs_doc().transact();
            if txn.has_missing_updates() {
                return Err(missing());
            }
            txn.state_vector()
                .iter()
                .map(|(client, clock)| (client.get(), *clock))
                .collect()
        };
        for bytes in updates {
            let update = doc
                .decode_remote_update_v1(bytes)
                .map_err(|error| RecoveryError::InvalidUpdate(error.to_string()))?;
            if let Some(client) = doc.extended_client(&update) {
                return Err(RecoveryError::ReservedClient(client));
            }
            for (client, ranges) in update.insertions(true).iter() {
                let clock = known.entry(client.get()).or_default();
                for range in ranges.iter() {
                    if range.start > *clock {
                        return Err(missing());
                    }
                    *clock = range.end.max(*clock);
                }
            }
            let holds =
                |client: u64, clock: u32| known.get(&client).is_some_and(|known| clock < *known);
            let deletes_known = update.delete_set().iter().all(|(client, ranges)| {
                ranges
                    .iter()
                    .all(|range| range.is_empty() || holds(client.get(), range.end - 1))
            });
            if !deletes_known
                || !crate::update_chunks::depends_only_on(bytes, holds).map_err(|error| {
                    RecoveryError::InvalidUpdate(format!("unreadable update: {error:?}"))
                })?
            {
                return Err(missing());
            }
        }
        Ok(())
    }

    /// Advances this session's head past `batch`, which the host has committed. Call it before
    /// applying anything further.
    ///
    /// The batch must carry exactly the updates the session emitted since the last one. Otherwise
    /// nothing is recorded, no checkpoint can be taken, and the host must restore a new session
    /// from its log.
    pub fn record_committed_batch(
        &self,
        batch: &CommittedBatch,
    ) -> Result<RecoveryHead, RecoveryError> {
        let mut state = self.recovery.borrow_mut();
        let state = state.as_mut().ok_or(RecoveryError::NotRecoverable)?;
        if batch.owner_client_id != self.engine.doc().client_id() {
            return Err(RecoveryError::InvalidClientId(batch.owner_client_id));
        }
        let head = state.head.advance(batch)?;
        if self.has_pending_update() {
            return Err(RecoveryError::MissingDependencies(batch.sequence));
        }
        if !state.emitted.borrow().matches(&batch.updates) {
            return Err(RecoveryError::Uncommitted);
        }
        state.check_word_claims(self.engine.doc())?;
        let claims = state.current_claims(self.engine.doc());
        state.content_sequence = state.content_sequence_after(batch, claims)?;
        state.claims = claims;
        state.claims_written.set(false);
        state.emitted.take();
        state.head = head;
        remember(&mut state.heads, head);
        Ok(head)
    }

    /// The last committed batch that changed the document. A later one only published the paragraph
    /// IDs of a save, so a DOCX saved from this batch or after it misses no edit.
    pub fn content_sequence(&self) -> Result<u64, RecoveryError> {
        let state = self.recovery.borrow();
        let state = state.as_ref().ok_or(RecoveryError::NotRecoverable)?;
        Ok(state.content_sequence)
    }

    /// [`Self::content_sequence`] once `batch`, which holds everything the session has emitted
    /// since the last recorded one, is committed. Call it before committing: it refuses a batch
    /// that changes the published ids of a comment or a suggestion, which no peer may do.
    pub fn content_sequence_after(&self, batch: &CommittedBatch) -> Result<u64, RecoveryError> {
        let state = self.recovery.borrow();
        let state = state.as_ref().ok_or(RecoveryError::NotRecoverable)?;
        state.check_word_claims(self.engine.doc())?;
        state.content_sequence_after(batch, state.current_claims(self.engine.doc()))
    }

    /// The committed head, or a refusal while the session holds anything no batch carries.
    fn settled_head(&self) -> Result<RecoveryHead, RecoveryError> {
        let state = self.recovery.borrow();
        let state = state.as_ref().ok_or(RecoveryError::NotRecoverable)?;
        if self.has_pending_update() || !state.emitted.borrow().is_empty() {
            return Err(RecoveryError::Uncommitted);
        }
        Ok(state.head)
    }

    /// [`Self::save_docx`] of the committed head, with the paragraph, comment and revision IDs
    /// those bytes really hold.
    /// Refused while the session holds any change no recorded batch carries.
    pub fn save_snapshot(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<SavedSnapshot, SnapshotError> {
        let head = self.settled_head()?;
        let (save, revisions) =
            self.on_stack(|| self.engine.doc().save_docx_with_revision_ids(options))?;
        let paragraph_ids = self.written_ids(&save.bytes)?;
        let comments = self
            .on_stack(|| self.engine.doc().written_comment_ids(&save.bytes))
            .map_err(RecoveryError::InvalidSnapshot)?;
        let wire = SnapshotWire {
            writer: WRITER_VERSION,
            engine: env!("CARGO_PKG_VERSION").to_owned(),
            sequence: head.sequence,
            digest: head.digest,
            paragraph_ids,
            comments,
            revisions,
        };
        Ok(SavedSnapshot {
            save,
            record: frame(Kind::Snapshot, &wire, &[], &[])?,
            paragraph_ids: wire.paragraph_ids,
        })
    }

    /// The `(owner, ID)` pairs of the current state that `docx`, just saved from it, holds.
    fn written_ids(&self, docx: &[u8]) -> Result<Vec<(String, String)>, RecoveryError> {
        let written: HashMap<String, HashSet<String>> = paragraph_ids_by_part(docx)
            .map_err(|error| RecoveryError::InvalidSnapshot(error.to_string()))?
            .into_iter()
            .map(|(part, ids)| (part, ids.into_iter().collect()))
            .collect();
        let is_written = |part: &str, id: &str| {
            written
                .get(part)
                .is_some_and(|ids| ids.contains(&id.to_uppercase()))
        };
        Ok(self.on_stack(|| {
            let doc = self.engine.doc();
            let mut saved = Vec::new();
            for paragraph in doc.paragraph_identities().paragraphs {
                if let (ParagraphRef::Session { para_id, .. }, Some(story), Some(id)) = (
                    paragraph.paragraph,
                    paragraph.source_story,
                    paragraph.ooxml_para_id,
                ) && is_written(&story.part_uri, &id)
                {
                    saved.push((para_id, id));
                }
            }
            for (part, ordinal, id) in doc.paragraph_save_plan().assignments {
                let part = format!("/{part}");
                if is_written(&part, &id) {
                    saved.push((format!("{part}#{ordinal}"), id));
                }
            }
            saved
        }))
    }

    /// Marks the paragraph, comment and revision IDs of a [`SavedSnapshot`] as published, over any
    /// edits committed since it was saved, and returns none. When a paragraph has since moved to another
    /// ID, or another one took its ID, it writes nothing and returns every such pair, a comment's
    /// owner being `comment:{id}` and a suggestion's `revision:{id}`. A published comment or
    /// suggestion keeps its IDs in every later save, and no other is given them once it is gone.
    ///
    /// The snapshot may come from any session of this generation, but only from a head this one
    /// has held: its opening, its checkpoint or one of its latest batches after that.
    pub fn record_saved_snapshot(
        &self,
        record: &[u8],
    ) -> Result<Vec<(String, String)>, RecoveryError> {
        let (wire, _, _) = unframe::<SnapshotWire>(Kind::Snapshot, record)?;
        check_writer(wire.writer)?;
        self.settled_head()?;
        self.on_stack(|| {
            let saved = &wire.paragraph_ids;
            let doc = self.engine.doc();
            let mut stale = {
                let state = self.recovery.borrow();
                let state = state.as_ref().ok_or(RecoveryError::NotRecoverable)?;
                let head = RecoveryHead {
                    sequence: wire.sequence,
                    digest: wire.digest,
                };
                if !state.heads.contains(&head) {
                    return Err(RecoveryError::UnknownSnapshot);
                }
                stale_paragraph_ids(doc, saved, &state.seeded_ids)?
            };
            check_saved_comments(&wire.comments)?;
            check_saved_revisions(&wire)?;
            stale.extend(doc.stale_saved_comments(&wire.comments));
            stale.extend(doc.stale_saved_revisions(&wire.revisions));
            if !stale.is_empty() {
                return Ok(stale);
            }
            if !doc
                .record_saved_ids(saved, &wire.comments, &wire.revisions)
                .is_empty()
            {
                return Err(invalid_state("a saved paragraph ID went stale unnoticed"));
            }
            if let Some(state) = self.recovery.borrow_mut().as_mut() {
                state.word_claims = WordClaims::read(&doc.yrs_doc().transact());
            }
            Ok(stale)
        })
    }

    /// The session at its recorded head, for [`RecoveryInput::checkpoint`]. Refused while the
    /// session holds any change no recorded batch carries.
    pub fn encode_recovery_checkpoint(&self) -> Result<Vec<u8>, RecoveryError> {
        self.on_stack(|| {
            let recovery = self.recovery.borrow();
            let recovery = recovery.as_ref().ok_or(RecoveryError::NotRecoverable)?;
            let doc = self.engine.doc();
            let snapshot = {
                let txn = doc.yrs_doc().transact();
                if txn.has_missing_updates() {
                    return Err(RecoveryError::MissingDependencies(recovery.head.sequence));
                }
                txn.snapshot()
            };
            if !recovery.emitted.borrow().is_empty() {
                return Err(RecoveryError::Uncommitted);
            }
            let state = doc.encode_state_as_update_v1();
            let provenance = doc.encode_edit_provenance_for_transfer(&state, None);
            if provenance.is_empty() {
                return Err(RecoveryError::Metadata(
                    "the edit provenance cannot be recorded".to_owned(),
                ));
            }
            let seen = doc
                .checkpoint_seen_ids(MAX_UPDATE_BYTES)
                .map_err(invalid_state)?;
            let mut owners = recovery.owners.clone();
            owners.insert(doc.client_id());
            let saved_revision_ids = doc
                .saved_revision_ids
                .lock()
                .unwrap()
                .as_ref()
                .filter(|(version, _)| *version == doc.version())
                .map(|(_, ids)| ids.clone());
            frame(
                Kind::Checkpoint,
                &CheckpointWire {
                    writer: WRITER_VERSION,
                    engine: env!("CARGO_PKG_VERSION").to_owned(),
                    opening: recovery.opening,
                    sequence: recovery.head.sequence,
                    digest: recovery.head.digest,
                    state: state_fingerprint(&snapshot),
                    owners,
                    seen: seen.as_ref().map(SeenIds::to_parts),
                    saved_revision_ids,
                    content_sequence: Some(recovery.content_sequence),
                    comments: doc.published_comments().into_values().collect(),
                    revisions: doc.published_revisions(),
                },
                &state,
                &provenance,
            )
        })
    }

    /// The last batch this session holds, for a session [`Self::restore`] opened.
    pub fn recovery_head(&self) -> Option<RecoveryHead> {
        self.recovery.borrow().as_ref().map(|state| state.head)
    }
}

/// Refuses comment identities no save writes: malformed, or two alike.
fn check_saved_comments(comments: &[SavedComment]) -> Result<(), RecoveryError> {
    let (mut keys, mut word_ids) = (HashSet::new(), HashSet::new());
    let (mut para_ids, mut durable_ids) = (HashSet::new(), HashSet::new());
    for comment in comments {
        let distinct = parse_paragraph_id(&comment.para_id).is_some_and(|id| para_ids.insert(id))
            && comment.durable_id.as_deref().is_none_or(|id| {
                u32::from_str_radix(id, 16).is_ok_and(|id| durable_ids.insert(id))
            })
            && word_ids.insert(comment.word_id)
            && keys.insert(comment.key.as_str());
        if !distinct {
            return Err(RecoveryError::InvalidSnapshot(format!(
                "malformed or repeated ids of comment {:?}",
                comment.key
            )));
        }
    }
    Ok(())
}

/// Refuses revision ids no save writes: out of range, or shared by two revisions or a comment.
fn check_saved_revisions(wire: &SnapshotWire) -> Result<(), RecoveryError> {
    if wire.revisions.is_empty() {
        return Ok(());
    }
    let comments: HashSet<u32> = wire
        .comments
        .iter()
        .map(|comment| comment.word_id)
        .collect();
    let mut revisions = HashSet::new();
    for (id, revision) in &wire.revisions {
        let distinct = (1..=i32::MAX as u32).contains(id)
            && !revision.is_empty()
            && revisions.insert(revision)
            && !comments.contains(id);
        if !distinct {
            return Err(RecoveryError::InvalidSnapshot(format!(
                "malformed or repeated id of revision {revision:?}"
            )));
        }
    }
    Ok(())
}

/// The pairs of `saved` that no longer hold in `doc`: at least those
/// [`EditingDoc::record_saved_paragraph_ids`] returns, found before anything is written. A pair
/// that never held is an error, which that method would skip.
fn stale_paragraph_ids(
    doc: &EditingDoc,
    saved: &[(String, String)],
    seeded: &HashMap<String, u32>,
) -> Result<Vec<(String, String)>, RecoveryError> {
    let identities = doc.paragraph_identities();
    let mut current = HashMap::new();
    for paragraph in &identities.paragraphs {
        let id = paragraph.ooxml_para_id.as_deref();
        if let Some(id) = id.and_then(parse_paragraph_id) {
            let owner = match &paragraph.paragraph {
                ParagraphRef::Session { para_id, .. } => para_id.clone(),
                ParagraphRef::Source(source) => {
                    format!("{}#{}", source.part_uri, source.paragraph_ordinal)
                }
            };
            current.insert(owner, (id, paragraph.source.as_ref()));
        }
    }
    let mut holders: HashMap<u32, Vec<&str>> = HashMap::new();
    for (owner, (id, _)) in &current {
        holders.entry(*id).or_default().push(owner);
    }
    let mut claims = HashSet::new();
    {
        let txn = doc.yrs_doc().transact();
        if let Some(map) = txn.get_map(PARAGRAPH_IDS) {
            for (key, _) in map.iter(&txn) {
                if let Some((id, owner)) = key.split_once('/')
                    && let Some(id) = parse_paragraph_id(id)
                {
                    claims.insert((id, owner.to_owned()));
                }
            }
        }
    }
    let mut captured = HashMap::new();
    for (owner, text) in saved {
        let refused = |reason: &str| {
            RecoveryError::InvalidSnapshot(format!("{reason}: {owner:?} with {text:?}"))
        };
        let id = parse_paragraph_id(text).ok_or_else(|| refused("malformed paragraph ID"))?;
        if !current.contains_key(owner)
            && seeded.get(owner) != Some(&id)
            && !claims.contains(&(id, owner.clone()))
        {
            return Err(refused("no paragraph saved this ID"));
        }
        if captured.insert(owner.as_str(), id).is_some() {
            return Err(refused("a paragraph is named twice"));
        }
    }
    let stale = saved.iter().filter(|(owner, _)| {
        let id = captured[owner.as_str()];
        let now = current.get(owner);
        let source = now.and_then(|(_, source)| *source);
        let taken = holders.get(&id).is_some_and(|holders| {
            holders.iter().any(|holder| {
                captured.get(holder) != Some(&id)
                    && (source.is_none() || current[*holder].1 != source)
            })
        });
        taken || now.is_some_and(|(now, _)| *now != id)
    });
    Ok(stale.cloned().collect())
}

fn metadata_error(error: PeerMetadataError) -> RecoveryError {
    match error {
        PeerMetadataError::SourceMismatch => RecoveryError::SourceMismatch,
        PeerMetadataError::InvalidState(error) => RecoveryError::InvalidState(error),
        error => RecoveryError::Metadata(error.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::seed::fixture;

    fn restore(
        source: &[u8],
        opening: &RecoveryOpening,
        record: &[u8],
        checkpoint: Option<&[u8]>,
        client: u64,
    ) -> Result<EditSessionCore, RecoveryError> {
        let end = RecoveryHead {
            sequence: 0,
            digest: digest(record),
        };
        let input = RecoveryInput {
            generation: "draft",
            source: source.to_vec(),
            seed: &opening.seed,
            record,
            checkpoint,
            tail: &[],
            end,
        };
        EditSessionCore::restore(client, Host::deterministic(), input)
    }

    fn opened() -> (Vec<u8>, RecoveryOpening) {
        let xml = fixture::para("60000001", &fixture::run("Alpha"));
        let source = fixture::Package::new(&xml).bytes();
        let opening = EditSessionCore::prepare_recovery(&source, "draft").unwrap();
        (source, opening)
    }

    #[test]
    fn replay_commits_one_remote_transaction() {
        let (source, opening) = opened();
        let owner = restore(&source, &opening, &opening.record, None, 7).unwrap();
        let checkpoint = owner.encode_recovery_checkpoint().unwrap();
        let (wire, state, provenance) =
            unframe::<CheckpointWire>(Kind::Checkpoint, &checkpoint).unwrap();
        let checkpoint = Checkpoint {
            wire,
            state,
            provenance,
        };
        let doc = EditingDoc::new(8);
        let origins = Rc::new(RefCell::new(Vec::new()));
        let seen = Rc::clone(&origins);
        let _updates = doc
            .observe_update_v1(move |_, remote| seen.borrow_mut().push(remote))
            .unwrap();
        replay(&doc, &opening.seed, Some(&checkpoint), &[]).unwrap();
        assert_eq!(*origins.borrow(), [true]);
        assert_eq!(doc.own_clock(), 0);
    }

    #[test]
    fn a_record_of_a_newer_engine_is_refused() {
        let (source, opening) = opened();
        let reframed = |change: fn(&mut OpeningWire)| {
            let (mut wire, metadata, _) =
                unframe::<OpeningWire>(Kind::Opening, &opening.record).unwrap();
            change(&mut wire);
            frame(Kind::Opening, &wire, metadata, &[]).unwrap()
        };
        let code = |record: Vec<u8>| {
            restore(&source, &opening, &record, None, 7)
                .err()
                .map(|error| error.code())
        };
        assert_eq!(
            code(reframed(|wire| wire.engine = "99.0.0".to_owned())),
            None
        );
        assert_eq!(
            code(reframed(|wire| wire.writer = WRITER_VERSION + 1)),
            Some("unsupported-writer")
        );
        assert_eq!(
            code(reframed(|wire| wire.capabilities.push("later".to_owned()))),
            Some("missing-capability")
        );
    }

    #[test]
    fn a_snapshot_naming_an_id_no_paragraph_saved_is_refused() {
        let (source, opening) = opened();
        let owner = restore(&source, &opening, &opening.record, None, 7).unwrap();
        let snapshot = owner.save_snapshot(&SessionSaveOptions::default()).unwrap();
        let [(key, id)] = snapshot.paragraph_ids.as_slice() else {
            panic!("one paragraph is saved");
        };
        let pair = |owner: &str, id: &str| (owner.to_owned(), id.to_owned());
        let record = |change: &dyn Fn(&mut SnapshotWire)| {
            let (mut wire, _, _) =
                unframe::<SnapshotWire>(Kind::Snapshot, &snapshot.record).unwrap();
            change(&mut wire);
            let record = frame(Kind::Snapshot, &wire, &[], &[]).unwrap();
            owner.record_saved_snapshot(&record)
        };
        let naming = |pairs: Vec<(String, String)>| {
            record(&|wire| wire.paragraph_ids.clone_from(&pairs)).map_err(|error| error.code())
        };
        let state = owner.encode_state();
        assert_eq!(naming(vec![pair(key, id)]), Ok(vec![]));
        for wrong in [pair("missing", id), pair(key, "nonsense"), pair(key, id)] {
            let pairs = vec![pair(key, id), wrong];
            assert_eq!(naming(pairs), Err("invalid-snapshot"));
        }
        let moved = vec![pair(key, "0BADF00D")];
        assert_eq!(naming(moved.clone()), Ok(moved));
        let comment = |number: u32, durable: &str| SavedComment {
            key: format!("7:{number}"),
            word_id: number,
            para_id: format!("0000A00{number}"),
            durable_id: Some(durable.to_owned()),
        };
        for durable in ["0000d001", "nonsense"] {
            let comments = vec![comment(1, "0000D001"), comment(2, durable)];
            let refused = record(&|wire| wire.comments.clone_from(&comments));
            let code = refused.map_err(|error| error.code());
            assert_eq!(code, Err("invalid-snapshot"), "{durable}");
        }
        assert_eq!(
            record(&|wire| wire.digest[0] ^= 1),
            Err(RecoveryError::UnknownSnapshot)
        );
        assert_eq!(
            record(&|wire| wire.writer = WRITER_VERSION + 1),
            Err(RecoveryError::UnsupportedWriter(WRITER_VERSION + 1))
        );
        assert_eq!(owner.encode_state(), state);
        assert_eq!(owner.settled_head(), Ok(opening.head));
    }

    const BRAVO: &str = "60000002";
    const HEAD: &str = "62000001";
    const HEADER: &str = "hf:rIdHeader";

    /// A generation whose owner makes every edit, over three paragraphs, the first marked by
    /// source comment 1, and a header.
    struct Draft {
        source: Vec<u8>,
        opening: RecoveryOpening,
        owner: EditSessionCore,
        log: Vec<CommittedBatch>,
        head: RecoveryHead,
    }

    impl Draft {
        fn open() -> Self {
            let anchored = format!(
                r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>"#,
                fixture::run("Alpha")
            );
            let comments = format!(
                r#"<w:comments {}><w:comment w:id="1" w:author="Ann">{}</w:comment></w:comments>"#,
                fixture::namespaces(),
                fixture::para("61000001", &fixture::run("Remark"))
            );
            let header = format!(
                r#"<w:hdr {}>{}</w:hdr>"#,
                fixture::namespaces(),
                fixture::para(HEAD, &fixture::run("Head"))
            );
            let section =
                r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>"#;
            let xml = [
                fixture::para("60000001", &anchored),
                fixture::para(BRAVO, &fixture::run("Bravo")),
                fixture::para("60000003", &fixture::run("Charlie")),
                section.to_owned(),
            ];
            let source = fixture::Package::new(&xml.concat())
                .part("comments.xml", "rIdC", "comments", "comments", &comments)
                .part("header1.xml", "rIdHeader", "header", "header", &header)
                .bytes();
            let opening = EditSessionCore::prepare_recovery(&source, "draft").unwrap();
            let mut owner = restore(&source, &opening, &opening.record, None, 7).unwrap();
            owner.start_update_event_observation().unwrap();
            Self {
                head: opening.head,
                source,
                opening,
                owner,
                log: Vec::new(),
            }
        }

        fn batch(&self) -> CommittedBatch {
            let updates = std::iter::from_fn(|| {
                let event = self.owner.drain_update_event();
                (!event.is_empty()).then(|| event[1..].to_vec())
            });
            CommittedBatch {
                sequence: self.head.sequence + 1,
                owner_client_id: self.owner.engine.doc().client_id(),
                updates: updates.collect(),
            }
        }

        fn commit(&mut self) {
            let batch = self.batch();
            self.head = self.owner.record_committed_batch(&batch).unwrap();
            self.log.push(batch);
        }

        /// Suggests `text` at `offset` in "Bravo".
        fn suggest(&mut self, offset: u32, text: &str) {
            self.suggest_in("body", BRAVO, offset, text);
        }

        fn suggest_in(&mut self, story: &str, key: &str, offset: u32, text: &str) {
            let (author, date) = reviewer();
            self.owner
                .insert_text(story, key, offset, text, author, date)
                .unwrap();
            self.commit();
        }

        fn suggest_deleting(&mut self, story: &str, key: &str, from: u32, to: u32) {
            let (author, date) = reviewer();
            self.owner
                .delete_range(story, key, from, key, to, author, date)
                .unwrap();
            self.commit();
        }

        /// A snapshot and the ids of its insertions in document order.
        fn snapshot(&self) -> (SavedSnapshot, Vec<u32>) {
            let state = self.owner.encode_state();
            let options = SessionSaveOptions::default();
            self.owner.check_save(&options).unwrap();
            let snapshot = self.owner.save_snapshot(&options).unwrap();
            assert_eq!(self.owner.encode_state(), state, "a save writes nothing");
            let ids = changes(&snapshot, "word/document.xml")
                .into_iter()
                .filter_map(|(tag, id)| (tag == "ins").then_some(id))
                .collect();
            (snapshot, ids)
        }

        fn publish(&mut self, snapshot: &SavedSnapshot) {
            let content = self.owner.content_sequence().unwrap();
            let stale = self.owner.record_saved_snapshot(&snapshot.record);
            assert_eq!(stale, Ok(vec![]));
            self.commit();
            assert_eq!(self.owner.content_sequence(), Ok(content));
        }

        fn restart(&mut self, client: u64, from_checkpoint: bool) {
            let checkpoint =
                from_checkpoint.then(|| self.owner.encode_recovery_checkpoint().unwrap());
            let content = self.owner.content_sequence();
            let input = RecoveryInput {
                generation: "draft",
                source: self.source.clone(),
                seed: &self.opening.seed,
                record: &self.opening.record,
                checkpoint: checkpoint.as_deref(),
                tail: if from_checkpoint { &[] } else { &self.log },
                end: self.head,
            };
            let mut owner = EditSessionCore::restore(client, Host::deterministic(), input).unwrap();
            owner.start_update_event_observation().unwrap();
            assert_eq!(owner.content_sequence(), content);
            self.owner = owner;
        }
    }

    fn reviewer() -> (Option<String>, Option<String>) {
        (
            Some("Ada".to_owned()),
            Some("2026-03-02T10:00:00Z".to_owned()),
        )
    }

    /// The insertions and deletions of `part` in order, by element and id.
    fn changes(snapshot: &SavedSnapshot, part: &str) -> Vec<(String, u32)> {
        let parts = ooxml_opc::unzip_parts(&snapshot.save.bytes).unwrap();
        let (_, xml) = parts.iter().find(|(name, _)| name == part).unwrap();
        std::str::from_utf8(xml)
            .unwrap()
            .split("<w:")
            .filter_map(|element| {
                let (tag, rest) = element.split_once(r#" w:id=""#)?;
                let id = rest.split_once('"')?.0.parse().ok()?;
                matches!(tag, "ins" | "del").then(|| (tag.to_owned(), id))
            })
            .collect()
    }

    #[test]
    fn published_insertions_and_deletions_keep_their_ids_across_stories() {
        const BODY_PART: &str = "word/document.xml";
        const HEADER_PART: &str = "word/header1.xml";
        for from_checkpoint in [false, true] {
            let mut draft = Draft::open();
            draft.suggest_deleting("body", BRAVO, 1, 2);
            draft.suggest(4, "X");
            draft.suggest_deleting(HEADER, HEAD, 2, 4);
            let (snapshot, _) = draft.snapshot();
            let body = changes(&snapshot, BODY_PART);
            let header = changes(&snapshot, HEADER_PART);
            let tags = |changes: &[(String, u32)]| -> Vec<String> {
                changes.iter().map(|(tag, _)| tag.clone()).collect()
            };
            assert_eq!(tags(&body), ["del", "ins"]);
            assert_eq!(tags(&header), ["del"]);
            draft.publish(&snapshot);

            draft.restart(8, from_checkpoint);
            let doc = draft.owner.engine.doc();
            let published = doc.published_revisions();
            let ids: BTreeSet<u32> = body.iter().chain(&header).map(|(_, id)| *id).collect();
            assert_eq!(ids.len(), 3);
            assert!(published.keys().eq(&ids));
            let fork = doc.fork(&doc.encode_state_as_update_v1()).unwrap();
            assert_eq!(fork.published_revisions(), published);

            draft.suggest(0, "Y");
            draft.suggest_in(HEADER, HEAD, 0, "Z");
            let (snapshot, _) = draft.snapshot();
            for (part, kept) in [(BODY_PART, &body), (HEADER_PART, &header)] {
                let now = changes(&snapshot, part);
                assert_eq!(now[1..], kept[..], "{part}");
                assert_eq!(now[0].0, "ins");
                assert!(ids.iter().all(|id| now[0].1 > *id), "{part}");
            }
        }
    }

    #[test]
    fn a_published_suggestion_keeps_its_id_beside_an_earlier_new_one() {
        for from_checkpoint in [false, true] {
            let mut draft = Draft::open();
            draft.suggest(3, "X");
            let (snapshot, ids) = draft.snapshot();
            let [x] = ids[..] else {
                panic!("one insertion is saved");
            };
            draft.publish(&snapshot);
            let again = draft.owner.record_saved_snapshot(&snapshot.record);
            assert_eq!(again, Ok(vec![]));
            assert!(draft.owner.drain_update_event().is_empty());

            draft.restart(8, from_checkpoint);
            draft.suggest(0, "Y");
            let (snapshot, ids) = draft.snapshot();
            let [y, kept] = ids[..] else {
                panic!("two insertions are saved");
            };
            assert_eq!(kept, x);
            assert!(y > x);
            draft.publish(&snapshot);

            draft
                .owner
                .delete_range("body", BRAVO, 0, BRAVO, 1, None, None)
                .unwrap();
            draft.commit();
            draft.restart(9, from_checkpoint);
            draft.suggest(1, "Z");
            let (_, ids) = draft.snapshot();
            assert_eq!(ids[1..], [x]);
            assert!(ids[0] > y, "the id of a removed suggestion stays taken");
        }
    }

    #[test]
    fn a_new_comment_leaves_a_published_revision_its_id() {
        let mut draft = Draft::open();
        draft.suggest(3, "X");
        let (snapshot, ids) = draft.snapshot();
        assert_eq!(ids, [2]);
        draft.publish(&snapshot);
        let range = serde_json::json!([{
            "story": "body",
            "startPara": "60000003", "startOffset": 0,
            "endPara": "60000003", "endOffset": 2,
        }]);
        draft
            .owner
            .add_comment(&range.to_string(), "Dee", "2026-03-02T10:00:00Z", "\"New\"")
            .unwrap();
        draft.commit();
        let (snapshot, ids) = draft.snapshot();
        assert_eq!(ids, [2]);
        draft.publish(&snapshot);
        let comments = draft.owner.engine.doc().published_comments();
        assert!(comments.values().all(|comment| comment.word_id != 2));
        assert_eq!(draft.snapshot().1, [2]);
    }

    #[test]
    fn a_snapshot_numbered_against_a_published_one_is_stale() {
        let mut draft = Draft::open();
        draft.suggest(3, "X");
        let (first, x) = draft.snapshot();
        draft.suggest(0, "Y");
        let (second, ids) = draft.snapshot();
        assert_ne!(ids[1..], x, "nothing is published yet");
        draft.publish(&first);

        let stale = draft.owner.record_saved_snapshot(&second.record).unwrap();
        assert!(!stale.is_empty());
        assert!(
            stale
                .iter()
                .all(|(owner, _)| owner.starts_with("revision:"))
        );
        assert!(draft.owner.drain_update_event().is_empty());
        let (third, ids) = draft.snapshot();
        assert_eq!(ids[1..], x);
        draft.publish(&third);

        let explicit = SessionSaveOptions {
            revision_ids: BTreeMap::from([("7:1".to_owned(), Default::default())]),
            ..SessionSaveOptions::default()
        };
        assert!(draft.owner.check_save(&explicit).is_err());
    }

    #[test]
    fn no_peer_can_add_replace_or_remove_a_published_revision_id() {
        for case in ["add", "replace", "remove"] {
            let mut draft = Draft::open();
            draft.suggest(3, "X");
            let (snapshot, ids) = draft.snapshot();
            draft.publish(&snapshot);
            let published = draft.owner.engine.doc().published_revisions();
            let key = format!("revision:{}", published[&ids[0]]);

            let peer = yrs::Doc::with_client_id(31);
            let claims = peer.get_or_insert_map(PARAGRAPH_IDS);
            let mut txn = peer.transact_mut();
            txn.apply_update(Update::decode_v1(&draft.owner.encode_state()).unwrap())
                .unwrap();
            let before = txn.state_vector();
            assert!(claims.get(&txn, &key).is_some(), "{key}");
            let forged = Any::from(HashMap::from([
                ("published".to_owned(), Any::Bool(true)),
                ("revisionId".to_owned(), Any::Number(77.0)),
            ]));
            match case {
                "add" => {
                    claims.insert(&mut txn, "revision:31:1", forged);
                }
                "replace" => {
                    claims.insert(&mut txn, key.as_str(), forged);
                }
                _ => {
                    claims.remove(&mut txn, &key);
                }
            }
            let update = txn.encode_diff_v1(&before);
            draft.owner.apply_update(&update).unwrap();
            let batch = draft.batch();
            let recorded = draft.owner.record_committed_batch(&batch);
            let code = recorded.map_err(|error| error.code());
            assert_eq!(code, Err("invalid-update"), "{case}");
            let doc = draft.owner.engine.doc();
            assert_eq!(doc.published_revisions(), published, "{case}");
        }
    }

    #[test]
    fn records_name_revision_ids_only_when_they_hold_some() {
        let mut draft = Draft::open();
        let holds = |draft: &Draft| {
            let checkpoint = draft.owner.encode_recovery_checkpoint().unwrap();
            let (wire, _, _) = unframe::<CheckpointWire>(Kind::Checkpoint, &checkpoint).unwrap();
            let checkpoint = serde_json::to_value(&wire).unwrap();
            let (snapshot, _) = draft.snapshot();
            let (wire, _, _) = unframe::<SnapshotWire>(Kind::Snapshot, &snapshot.record).unwrap();
            let snapshot = serde_json::to_value(&wire).unwrap();
            [checkpoint, snapshot].map(|wire| wire.get("revisions").is_some())
        };
        assert_eq!(holds(&draft), [false, false]);
        draft.suggest(3, "X");
        assert_eq!(holds(&draft), [false, true]);
        let (snapshot, _) = draft.snapshot();
        draft.publish(&snapshot);
        assert_eq!(holds(&draft), [true, true]);

        let record = |change: &dyn Fn(&mut SnapshotWire)| {
            let (mut wire, _, _) =
                unframe::<SnapshotWire>(Kind::Snapshot, &snapshot.record).unwrap();
            change(&mut wire);
            let record = frame(Kind::Snapshot, &wire, &[], &[]).unwrap();
            let recorded = draft.owner.record_saved_snapshot(&record);
            recorded.map_err(|error| error.code())
        };
        for id in [0, i32::MAX as u32 + 1] {
            let refused = record(&|wire| {
                wire.revisions.insert(id, "9:9".to_owned());
            });
            assert_eq!(refused, Err("invalid-snapshot"), "{id}");
        }
        let repeated = record(&|wire| {
            let revision = wire.revisions.values().next().unwrap().clone();
            wire.revisions.insert(99, revision);
        });
        assert_eq!(repeated, Err("invalid-snapshot"));
    }

    #[test]
    fn a_checkpoint_without_a_content_sequence_counts_all_of_it_as_content() {
        let (source, opening) = opened();
        let owner = restore(&source, &opening, &opening.record, None, 7).unwrap();
        let checkpoint = owner.encode_recovery_checkpoint().unwrap();
        let sequence = |recorded: Option<u64>| {
            let (mut wire, state, provenance) =
                unframe::<CheckpointWire>(Kind::Checkpoint, &checkpoint).unwrap();
            (wire.sequence, wire.content_sequence) = (5, recorded);
            let end = RecoveryHead {
                sequence: wire.sequence,
                digest: wire.digest,
            };
            let mut header = serde_json::to_value(&wire).unwrap();
            if recorded.is_none() {
                header.as_object_mut().unwrap().remove("content_sequence");
            }
            let checkpoint = frame(Kind::Checkpoint, &header, state, provenance).unwrap();
            let input = RecoveryInput {
                generation: "draft",
                source: source.clone(),
                seed: &opening.seed,
                record: &opening.record,
                checkpoint: Some(&checkpoint),
                tail: &[],
                end,
            };
            EditSessionCore::restore(8, Host::deterministic(), input)
                .and_then(|session| session.content_sequence())
                .map_err(|error| error.code())
        };
        assert_eq!(sequence(None), Ok(5));
        assert_eq!(sequence(Some(2)), Ok(2));
        assert_eq!(sequence(Some(6)), Err("malformed-record"));
    }

    #[test]
    fn saved_revision_ids_survive_every_restart() {
        let (source, opening) = opened();
        let owner = restore(&source, &opening, &opening.record, None, 7).unwrap();
        let ids = BTreeMap::from([(3, "9".to_owned())]);
        let doc = owner.engine.doc();
        *doc.saved_revision_ids.lock().unwrap() = Some((doc.version(), ids.clone()));
        let mut checkpoint = owner.encode_recovery_checkpoint().unwrap();
        for client in [8, 9] {
            let next = restore(
                &source,
                &opening,
                &opening.record,
                Some(&checkpoint),
                client,
            )
            .unwrap();
            let doc = next.engine.doc();
            let saved = doc.saved_revision_ids.lock().unwrap().clone();
            assert_eq!(saved, Some((doc.version(), ids.clone())));
            checkpoint = next.encode_recovery_checkpoint().unwrap();
        }
    }
}
