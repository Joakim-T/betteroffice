//! A thread-bound owner of one collaborative Word session, recovered from host storage.

use std::collections::BTreeMap;
use std::hash::{BuildHasher, Hasher, RandomState};
use std::sync::Arc;
use std::time::{Instant, SystemTime, UNIX_EPOCH};

use pyo3::create_exception;
use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use pyo3::pybacked::PyBackedBytes;
use pyo3::types::PyBytes;
use python_common::generated_client_id;

use docx_edit::MAX_UPDATE_BYTES;
use docx_edit::save::session::{
    SessionSaveError as CoreSaveError, SessionSaveOptions, SessionSaveReport, Unsupported,
};
use docx_edit::session::recovery::{
    CommittedBatch, RecoveryError as CoreRecoveryError, RecoveryHead, RecoveryInput, SnapshotError,
};
use docx_edit::session::{EditSessionCore, EngineError, Host};

use crate::{DocxError, PyDroppedStructure, PyKeptParagraph};

/// Keeps a generated client id below the engine's reserved seed clients.
const CLIENT_ID_MASK: u64 = (1 << 52) - 1;

create_exception!(
    _betteroffice_docx,
    SessionError,
    DocxError,
    "Base class for every edit-session refusal; `code` names the reason."
);
create_exception!(
    _betteroffice_docx,
    SessionStateError,
    SessionError,
    "The session cannot run the operation in its current status."
);
create_exception!(
    _betteroffice_docx,
    InvalidUpdateError,
    SessionError,
    "A peer update was refused."
);
create_exception!(
    _betteroffice_docx,
    SessionSaveError,
    SessionError,
    "The session holds something the native save does not write."
);
create_exception!(
    _betteroffice_docx,
    RecoveryError,
    SessionError,
    "The stored opening, checkpoint or log does not describe a session this engine can own."
);

create_exception!(
    _betteroffice_docx,
    StaleParagraphIdsError,
    SessionError,
    "Some saved paragraph, comment or revision IDs no longer apply, so the save was not recorded; `stale` holds each owner and paragraph ID, a comment's owner being `comment:{id}`, and each suggestion as `revision:{id}` with its Word revision ID."
);

/// A refusal that crosses `detach` before it becomes a Python exception.
enum Refusal {
    State(&'static str, String),
    Update(&'static str, String),
    Save(CoreSaveError),
    Recovery(CoreRecoveryError),
    Stale(Vec<(String, String)>),
    Engine(String),
}

impl From<EngineError> for Refusal {
    fn from(error: EngineError) -> Self {
        Self::Engine(error.to_string())
    }
}

impl From<CoreRecoveryError> for Refusal {
    fn from(error: CoreRecoveryError) -> Self {
        Self::Recovery(error)
    }
}

impl From<CoreSaveError> for Refusal {
    fn from(error: CoreSaveError) -> Self {
        Self::Save(error)
    }
}

impl From<SnapshotError> for Refusal {
    fn from(error: SnapshotError) -> Self {
        match error {
            SnapshotError::Save(error) => error.into(),
            SnapshotError::Recovery(error) => error.into(),
        }
    }
}

#[derive(Default)]
struct SaveRefusal {
    code: &'static str,
    part: Option<String>,
    family: Option<String>,
    feature: Option<String>,
    paragraph: Option<usize>,
}

fn save_refusal(error: &CoreSaveError) -> SaveRefusal {
    let code = |code| SaveRefusal {
        code,
        ..Default::default()
    };
    let unsupported = match error {
        CoreSaveError::NoSource => return code("no-source"),
        CoreSaveError::PendingUpdate => return code("missing-dependencies"),
        CoreSaveError::Projection(_) => return code("projection-failed"),
        CoreSaveError::RevisionIds(_) => return code("revision-ids"),
        CoreSaveError::Write(_) => return code("write-failed"),
        CoreSaveError::InvalidXml { part, .. } => {
            return SaveRefusal {
                part: Some(part.clone()),
                ..code("invalid-xml")
            };
        }
        CoreSaveError::Unsupported(unsupported) => unsupported,
        _ => return code("save-refused"),
    };
    match unsupported {
        Unsupported::Part { part } => SaveRefusal {
            part: Some(part.clone()),
            ..code("unsupported-part")
        },
        Unsupported::WholePart { part } => SaveRefusal {
            part: Some(part.clone()),
            ..code("unsupported-whole-part")
        },
        Unsupported::NestedParagraph => code("unsupported-nested-paragraph"),
        Unsupported::Paragraph {
            family,
            kind,
            paragraph,
        } => SaveRefusal {
            family: Some(format!("{family:?}")),
            feature: Some(kind.clone()),
            paragraph: Some(*paragraph),
            ..code("unsupported-paragraph")
        },
        Unsupported::Story { family, kind } => SaveRefusal {
            family: Some(format!("{family:?}")),
            feature: Some(kind.clone()),
            ..code("unsupported-story")
        },
        Unsupported::Comments => code("unsupported-comments"),
        Unsupported::PackageMetadata => code("unsupported-package-metadata"),
        Unsupported::Sections => code("unsupported-sections"),
        Unsupported::CreatedLists => code("unsupported-created-lists"),
        Unsupported::StyleLanguages => code("unsupported-style-languages"),
        _ => code("unsupported"),
    }
}

impl From<Refusal> for PyErr {
    fn from(refusal: Refusal) -> Self {
        let attach = |error: PyErr, code: &str| {
            Python::attach(|py| match error.value(py).setattr("code", code) {
                Ok(()) => error,
                Err(failed) => failed,
            })
        };
        match refusal {
            Refusal::State(code, message) => attach(SessionStateError::new_err(message), code),
            Refusal::Update(code, message) => attach(InvalidUpdateError::new_err(message), code),
            Refusal::Recovery(error) => {
                attach(RecoveryError::new_err(error.to_string()), error.code())
            }
            Refusal::Stale(stale) => {
                let message = format!(
                    "{} saved paragraph, comment or revision IDs no longer apply",
                    stale.len()
                );
                let error = StaleParagraphIdsError::new_err(message);
                let error = Python::attach(|py| match error.value(py).setattr("stale", stale) {
                    Ok(()) => error,
                    Err(failed) => failed,
                });
                attach(error, "stale-paragraph-ids")
            }
            Refusal::Engine(message) => attach(SessionError::new_err(message), "engine"),
            Refusal::Save(error) => {
                let refusal = save_refusal(&error);
                let exception = SessionSaveError::new_err(error.to_string());
                Python::attach(|py| {
                    let value = exception.value(py);
                    let set = value
                        .setattr("code", refusal.code)
                        .and_then(|()| value.setattr("part", refusal.part))
                        .and_then(|()| value.setattr("family", refusal.family))
                        .and_then(|()| value.setattr("feature", refusal.feature))
                        .and_then(|()| value.setattr("paragraph", refusal.paragraph));
                    match set {
                        Ok(()) => exception,
                        Err(failed) => failed,
                    }
                })
            }
        }
    }
}

/// Moves a session across `detach`, which demands `Send`.
///
/// # Safety
///
/// The core is `!Send`, but `PyEditSession` is `unsendable`, so pyo3 refuses any access from
/// another thread before reaching it, and `detach` runs its closure on the calling thread.
struct Detached<T>(T);

unsafe impl Send for Detached<EditSessionCore> {}
unsafe impl Send for Detached<&'_ mut EditSessionCore> {}

impl<T> Detached<T> {
    fn into_inner(self) -> T {
        self.0
    }
}

fn host() -> Host {
    let started = Instant::now();
    Host::new(
        Arc::new(|| {
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .map_or(0, |elapsed| elapsed.as_millis() as u64)
        }),
        Arc::new(|| RandomState::new().build_hasher().finish()),
        Arc::new(move || started.elapsed().as_secs_f64() * 1000.0),
    )
}

/// A position in a generation's committed log. Store it in the transaction that commits the batch.
#[pyclass(
    module = "betteroffice_docx",
    name = "SessionHead",
    frozen,
    eq,
    hash,
    from_py_object
)]
#[derive(Clone, PartialEq, Eq, Hash)]
pub struct PySessionHead {
    #[pyo3(get)]
    sequence: u64,
    digest: [u8; 32],
}

impl From<RecoveryHead> for PySessionHead {
    fn from(head: RecoveryHead) -> Self {
        Self {
            sequence: head.sequence,
            digest: head.digest,
        }
    }
}

impl From<&PySessionHead> for RecoveryHead {
    fn from(head: &PySessionHead) -> Self {
        Self {
            sequence: head.sequence,
            digest: head.digest,
        }
    }
}

#[pymethods]
impl PySessionHead {
    #[new]
    fn new(sequence: u64, digest: &[u8]) -> PyResult<Self> {
        let digest = digest
            .try_into()
            .map_err(|_| PyValueError::new_err("digest must be 32 bytes"))?;
        Ok(Self { sequence, digest })
    }

    #[getter]
    fn digest<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.digest)
    }

    fn __repr__(&self) -> String {
        format!("SessionHead(sequence={})", self.sequence)
    }
}

/// What the host stores once per generation, unchanged until it closes.
#[pyclass(module = "betteroffice_docx", name = "SessionOpening", frozen)]
pub struct PySessionOpening {
    #[pyo3(get)]
    generation: String,
    seed: Vec<u8>,
    record: Vec<u8>,
    #[pyo3(get)]
    head: PySessionHead,
}

#[pymethods]
impl PySessionOpening {
    #[new]
    #[pyo3(signature = (*, generation, seed, record, head))]
    fn new(
        generation: String,
        seed: PyBackedBytes,
        record: PyBackedBytes,
        head: PySessionHead,
    ) -> Self {
        Self {
            generation,
            seed: seed.to_vec(),
            record: record.to_vec(),
            head,
        }
    }

    #[getter]
    fn seed<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.seed)
    }

    #[getter]
    fn record<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.record)
    }

    fn __repr__(&self) -> String {
        format!(
            "SessionOpening(generation={:?}, seed={}, record={})",
            self.generation,
            self.seed.len(),
            self.record.len()
        )
    }
}

/// One atomically committed batch: every update the owner emitted for it, in order.
#[pyclass(
    module = "betteroffice_docx",
    name = "SessionBatch",
    frozen,
    from_py_object
)]
#[derive(Clone)]
pub struct PySessionBatch {
    inner: CommittedBatch,
}

#[pymethods]
impl PySessionBatch {
    #[new]
    #[pyo3(signature = (*, sequence, owner_client_id, updates))]
    fn new(sequence: u64, owner_client_id: u64, updates: Vec<PyBackedBytes>) -> Self {
        Self {
            inner: CommittedBatch {
                sequence,
                owner_client_id,
                updates: updates.iter().map(|update| update.to_vec()).collect(),
            },
        }
    }

    #[getter]
    fn sequence(&self) -> u64 {
        self.inner.sequence
    }

    #[getter]
    fn owner_client_id(&self) -> u64 {
        self.inner.owner_client_id
    }

    #[getter]
    fn updates<'py>(&self, py: Python<'py>) -> Vec<Bound<'py, PyBytes>> {
        let updates = self.inner.updates.iter();
        updates.map(|update| PyBytes::new(py, update)).collect()
    }

    fn __repr__(&self) -> String {
        format!(
            "SessionBatch(sequence={}, owner_client_id={}, updates={})",
            self.inner.sequence,
            self.inner.owner_client_id,
            self.inner.updates.len()
        )
    }
}

/// What a native session save changes, keeps as source bytes or drops.
#[pyclass(
    module = "betteroffice_docx",
    name = "SessionSaveReport",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PySessionSaveReport {
    #[pyo3(get)]
    changed_parts: Vec<String>,
    #[pyo3(get)]
    kept_unchanged: BTreeMap<String, u32>,
    #[pyo3(get)]
    kept_paragraphs: Vec<PyKeptParagraph>,
    #[pyo3(get)]
    structure_dropped: Vec<PyDroppedStructure>,
}

impl From<SessionSaveReport> for PySessionSaveReport {
    fn from(report: SessionSaveReport) -> Self {
        let kept = report.kept_paragraphs.into_iter();
        let dropped = report.structure_dropped.into_iter();
        Self {
            changed_parts: report.changed_parts,
            kept_unchanged: report.kept_unchanged,
            kept_paragraphs: kept.map(PyKeptParagraph::from_core).collect(),
            structure_dropped: dropped.map(PyDroppedStructure::from_core).collect(),
        }
    }
}

#[pymethods]
impl PySessionSaveReport {
    fn __repr__(&self) -> String {
        format!(
            "SessionSaveReport(changed_parts={}, kept_unchanged={}, structure_dropped={})",
            self.changed_parts.len(),
            self.kept_unchanged.values().sum::<u32>(),
            self.structure_dropped.len()
        )
    }
}

/// A batch the session holds and the host has not committed yet.
#[pyclass(
    module = "betteroffice_docx",
    name = "StagedBatch",
    frozen,
    skip_from_py_object
)]
#[derive(Clone)]
pub struct PyStagedBatch {
    #[pyo3(get)]
    batch: PySessionBatch,
    #[pyo3(get)]
    head: PySessionHead,
    /// The session's `content_sequence` once this batch is committed.
    #[pyo3(get)]
    content_sequence: u64,
    #[pyo3(get)]
    report: PySessionSaveReport,
    follow_ups: Vec<Vec<u8>>,
}

#[pymethods]
impl PyStagedBatch {
    /// The updates this session wrote itself, which every peer needs beside the input.
    #[getter]
    fn follow_ups<'py>(&self, py: Python<'py>) -> Vec<Bound<'py, PyBytes>> {
        let updates = self.follow_ups.iter();
        updates.map(|update| PyBytes::new(py, update)).collect()
    }

    fn __repr__(&self) -> String {
        format!(
            "StagedBatch(sequence={}, follow_ups={})",
            self.head.sequence,
            self.follow_ups.len()
        )
    }
}

/// The DOCX of one committed head, with what `record_saved_snapshot` needs once it is stored.
#[pyclass(module = "betteroffice_docx", name = "SessionSnapshot", frozen)]
pub struct PySessionSnapshot {
    data: Vec<u8>,
    #[pyo3(get)]
    head: PySessionHead,
    #[pyo3(get)]
    report: PySessionSaveReport,
    /// The last batch whose edits the bytes hold.
    #[pyo3(get)]
    content_sequence: u64,
    #[pyo3(get)]
    paragraph_ids: Vec<(String, String)>,
    identity_record: Vec<u8>,
}

#[pymethods]
impl PySessionSnapshot {
    #[getter]
    fn bytes<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.data)
    }

    /// `paragraph_ids` and the IDs of the comments the session added, bound to `head`, for
    /// `record_saved_snapshot`.
    #[getter]
    fn identity_record<'py>(&self, py: Python<'py>) -> Bound<'py, PyBytes> {
        PyBytes::new(py, &self.identity_record)
    }

    fn __repr__(&self) -> String {
        format!(
            "SessionSnapshot(sequence={}, bytes={})",
            self.head.sequence,
            self.data.len()
        )
    }
}

enum Owner {
    Ready(EditSessionCore),
    Staged {
        core: EditSessionCore,
        batch: CommittedBatch,
        head: RecoveryHead,
    },
    /// The engine is gone: a refusal or failure left it past the committed state.
    Retired(String),
    Closed,
}

impl Owner {
    fn status(&self) -> &'static str {
        match self {
            Self::Ready(_) => "ready",
            Self::Staged { .. } => "staged",
            Self::Retired(_) => "retired",
            Self::Closed => "closed",
        }
    }

    fn refusal(&self) -> Refusal {
        match self {
            Self::Ready(_) => Refusal::State("no-batch", "no batch is staged".to_owned()),
            Self::Staged { .. } => Refusal::State(
                "batch-staged",
                "a batch awaits commit_batch or discard_batch".to_owned(),
            ),
            Self::Retired(reason) => Refusal::State(
                "retired",
                format!("the session must be restored from its committed log: {reason}"),
            ),
            Self::Closed => Refusal::State("closed", "the session is closed".to_owned()),
        }
    }
}

/// A collaborative Word session bound to the thread that opened it.
#[pyclass(module = "betteroffice_docx", name = "EditSession", unsendable)]
pub struct PyEditSession {
    client_id: u64,
    head: RecoveryHead,
    content_sequence: u64,
    owner: Owner,
}

/// Whether an operation that failed left the session at its committed state.
struct Failed {
    refusal: Refusal,
    untouched: bool,
}

impl<E: Into<Refusal>> From<E> for Failed {
    fn from(error: E) -> Self {
        Self {
            refusal: error.into(),
            untouched: false,
        }
    }
}

/// The updates a session emitted since the last drain: all of them, and those it wrote itself.
#[derive(Default)]
struct Emitted {
    all: Vec<Vec<u8>>,
    local: Vec<Vec<u8>>,
}

fn drain(core: &EditSessionCore) -> Emitted {
    let mut emitted = Emitted::default();
    loop {
        let event = core.drain_update_event();
        let Some((&remote, update)) = event.split_first() else {
            return emitted;
        };
        if remote == 0 {
            emitted.local.push(update.to_vec());
        }
        emitted.all.push(update.to_vec());
    }
}

struct Staging {
    batch: CommittedBatch,
    head: RecoveryHead,
    content_sequence: u64,
    report: SessionSaveReport,
    follow_ups: Vec<Vec<u8>>,
}

/// Validates the uncommitted changes `core` holds as its next batch; `None` when it holds none.
fn stage(
    core: &EditSessionCore,
    client_id: u64,
    head: RecoveryHead,
) -> Result<Option<Staging>, Failed> {
    if core.has_pending_update() {
        return Err(Refusal::Update(
            "missing-dependencies",
            "the batch depends on updates the session does not hold".to_owned(),
        )
        .into());
    }
    let emitted = drain(core);
    if emitted.all.is_empty() {
        return Ok(None);
    }
    let batch = CommittedBatch {
        sequence: head.sequence.saturating_add(1),
        owner_client_id: client_id,
        updates: emitted.all,
    };
    let head = head.advance(&batch)?;
    let content_sequence = core.content_sequence_after(&batch)?;
    let report = core.check_save(&SessionSaveOptions::default())?;
    if !core.drain_update_event().is_empty() {
        return Err(Refusal::Engine("the save check changed the session".to_owned()).into());
    }
    Ok(Some(Staging {
        batch,
        head,
        content_sequence,
        report,
        follow_ups: emitted.local,
    }))
}

fn save_options(
    now: Option<String>,
    update_modified_date: bool,
    modified_by: Option<String>,
) -> SessionSaveOptions {
    let defaults = SessionSaveOptions::default();
    SessionSaveOptions {
        now: now.unwrap_or_else(|| defaults.now.clone()),
        update_modified_date,
        modified_by,
        ..defaults
    }
}

/// `refusal` of an operation that may have written before it refused.
fn refused(core: &EditSessionCore, refusal: Refusal) -> Failed {
    Failed {
        refusal,
        untouched: drain(core).all.is_empty(),
    }
}

impl PyEditSession {
    /// Runs `operation` on the committed session. The owner stays retired unless the operation
    /// leaves it at its committed state, so a panic never leaves a usable one.
    fn read<T: Send>(
        &mut self,
        py: Python<'_>,
        operation: impl FnOnce(&EditSessionCore) -> Result<T, Refusal> + Send,
    ) -> PyResult<T> {
        let mut core = self.take_ready()?;
        let detached = Detached(&mut core);
        let result = py.detach(move || operation(detached.into_inner()));
        if !core.drain_update_event().is_empty() || core.has_pending_update() {
            self.owner = Owner::Retired("a read changed the session".to_owned());
            result?;
            return Err(self.owner.refusal().into());
        }
        self.owner = Owner::Ready(core);
        Ok(result?)
    }

    /// Runs `operation`, which may write, and stages the batch it returns.
    fn write(
        &mut self,
        py: Python<'_>,
        operation: impl FnOnce(&EditSessionCore) -> Result<Option<Staging>, Failed> + Send,
    ) -> PyResult<Option<PyStagedBatch>> {
        let mut core = self.take_ready()?;
        let detached = Detached(&mut core);
        let staging = match py.detach(move || operation(detached.into_inner())) {
            Ok(done) => done,
            Err(failed) => {
                let error = PyErr::from(failed.refusal);
                self.owner = if failed.untouched {
                    Owner::Ready(core)
                } else {
                    Owner::Retired(error.value(py).to_string())
                };
                return Err(error);
            }
        };
        let Some(staging) = staging else {
            self.owner = Owner::Ready(core);
            return Ok(None);
        };
        let staged = PyStagedBatch {
            batch: PySessionBatch {
                inner: staging.batch.clone(),
            },
            head: staging.head.into(),
            content_sequence: staging.content_sequence,
            report: staging.report.into(),
            follow_ups: staging.follow_ups,
        };
        self.owner = Owner::Staged {
            core,
            batch: staging.batch,
            head: staging.head,
        };
        Ok(Some(staged))
    }

    fn take_ready(&mut self) -> PyResult<EditSessionCore> {
        let interrupted = Owner::Retired("an operation did not finish".to_owned());
        match std::mem::replace(&mut self.owner, interrupted) {
            Owner::Ready(core) => Ok(core),
            other => {
                self.owner = other;
                Err(self.owner.refusal().into())
            }
        }
    }
}

#[pymethods]
impl PyEditSession {
    /// Seeds a new generation of `source`. Store the result before opening a session on it.
    #[staticmethod]
    #[pyo3(signature = (source, *, generation))]
    fn prepare(
        py: Python<'_>,
        source: PyBackedBytes,
        generation: String,
    ) -> PyResult<PySessionOpening> {
        let opening = py
            .detach(|| EditSessionCore::prepare_recovery(&source, &generation))
            .map_err(Refusal::from)?;
        Ok(PySessionOpening {
            generation,
            seed: opening.seed,
            record: opening.record,
            head: opening.head.into(),
        })
    }

    /// Opens the committed state at `head`: the opening, `checkpoint` and every batch after it.
    /// Refused when the native save cannot write that state.
    /// `client_id` must be new to the generation; one is generated by default.
    #[staticmethod]
    #[pyo3(signature = (source, opening, *, head, checkpoint = None, batches = Vec::new(), client_id = None))]
    fn restore(
        py: Python<'_>,
        source: PyBackedBytes,
        opening: &PySessionOpening,
        head: &PySessionHead,
        checkpoint: Option<PyBackedBytes>,
        batches: Vec<PySessionBatch>,
        client_id: Option<u64>,
    ) -> PyResult<Self> {
        let client_id = match client_id {
            Some(client_id) => client_id,
            None => generated_client_id(CLIENT_ID_MASK)?.max(2),
        };
        let head = RecoveryHead::from(head);
        let (core, content_sequence) = py.detach(|| -> Result<_, Refusal> {
            let tail: Vec<_> = batches.into_iter().map(|batch| batch.inner).collect();
            let input = RecoveryInput {
                generation: &opening.generation,
                source: source.to_vec(),
                seed: &opening.seed,
                record: &opening.record,
                checkpoint: checkpoint.as_deref(),
                tail: &tail,
                end: head,
            };
            let mut core = EditSessionCore::restore(client_id, host(), input)?;
            core.start_update_event_observation()?;
            core.check_save(&SessionSaveOptions::default())?;
            if core.has_pending_update() || !core.drain_update_event().is_empty() {
                return Err(Refusal::Engine("restoring changed the session".to_owned()));
            }
            let content_sequence = core.content_sequence()?;
            Ok((Detached(core), content_sequence))
        })?;
        Ok(Self {
            client_id,
            head,
            content_sequence,
            owner: Owner::Ready(core.into_inner()),
        })
    }

    #[getter]
    fn client_id(&self) -> u64 {
        self.client_id
    }

    /// The last committed head this session recorded.
    #[getter]
    fn head(&self) -> PySessionHead {
        self.head.into()
    }

    /// The last committed batch that changed the document rather than only publishing the paragraph
    /// and comment IDs of a save. Edits are pending while it passes the `content_sequence` of the
    /// published snapshot.
    #[getter]
    fn content_sequence(&self) -> u64 {
        self.content_sequence
    }

    /// `ready`, `staged`, `retired` or `closed`.
    #[getter]
    fn status(&self) -> &'static str {
        self.owner.status()
    }

    fn state_as_update<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let state = self.read(py, |core| Ok(core.encode_state()))?;
        Ok(PyBytes::new(py, &state))
    }

    fn state_vector<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let vector = self.read(py, |core| Ok(core.encode_state_vector()))?;
        Ok(PyBytes::new(py, &vector))
    }

    /// The update a peer at `state_vector` is missing.
    fn diff<'py>(
        &mut self,
        py: Python<'py>,
        state_vector: PyBackedBytes,
    ) -> PyResult<Bound<'py, PyBytes>> {
        let update = self.read(py, move |core| {
            core.encode_diff(&state_vector)
                .map_err(|error| Refusal::Update("invalid-state-vector", error.to_string()))
        })?;
        Ok(PyBytes::new(py, &update))
    }

    /// Whether the session waits on updates it does not hold. A ready session never does.
    fn has_pending_update(&mut self, py: Python<'_>) -> PyResult<bool> {
        self.read(py, |core| Ok(core.has_pending_update()))
    }

    /// Stages a peer's ordered updates as one batch, or returns `None` when they change nothing
    /// and need no batch. A refusal after anything was applied retires the session.
    fn apply_batch(
        &mut self,
        py: Python<'_>,
        updates: Vec<PyBackedBytes>,
    ) -> PyResult<Option<PyStagedBatch>> {
        if updates.is_empty() {
            return Err(PyValueError::new_err("a batch needs at least one update"));
        }
        let size = updates
            .iter()
            .fold(0_usize, |size, update| size.saturating_add(update.len()));
        if size > MAX_UPDATE_BYTES {
            let message = format!("the batch exceeds {MAX_UPDATE_BYTES} bytes");
            return Err(Refusal::Update("too-large", message).into());
        }
        let (client_id, head) = (self.client_id, self.head);
        self.write(py, move |core| {
            let updates: Vec<_> = updates.iter().map(|update| update.to_vec()).collect();
            core.check_remote_batch(&updates).map_err(|error| Failed {
                refusal: Refusal::Update(error.code(), error.to_string()),
                untouched: true,
            })?;
            core.apply_update_chunks(&updates)
                .map_err(|error| Refusal::Update("invalid-update", error.to_string()))?;
            stage(core, client_id, head)
        })
    }

    /// Adopts the staged batch. Call only once the host has durably committed it; a refusal
    /// retires the session.
    fn commit_batch(&mut self) -> PyResult<PySessionHead> {
        let interrupted = Owner::Retired("a commit did not finish".to_owned());
        let (core, batch, head) = match std::mem::replace(&mut self.owner, interrupted) {
            Owner::Staged { core, batch, head } => (core, batch, head),
            other => {
                self.owner = other;
                return Err(self.owner.refusal().into());
            }
        };
        let recorded = core.record_committed_batch(&batch).map_err(Refusal::from)?;
        if recorded != head {
            return Err(self.owner.refusal().into());
        }
        self.content_sequence = core.content_sequence().map_err(Refusal::from)?;
        self.head = head;
        self.owner = Owner::Ready(core);
        Ok(head.into())
    }

    /// Retires the session after a staged batch was not committed.
    fn discard_batch(&mut self) -> PyResult<()> {
        if !matches!(self.owner, Owner::Staged { .. }) {
            return Err(self.owner.refusal().into());
        }
        self.owner = Owner::Retired("its staged batch was discarded".to_owned());
        Ok(())
    }

    /// What `save_snapshot` with the same options would report, or its refusal.
    #[pyo3(signature = (*, now = None, update_modified_date = false, modified_by = None))]
    fn check_save(
        &mut self,
        py: Python<'_>,
        now: Option<String>,
        update_modified_date: bool,
        modified_by: Option<String>,
    ) -> PyResult<PySessionSaveReport> {
        let options = save_options(now, update_modified_date, modified_by);
        let report = self.read(py, move |core| Ok(core.check_save(&options)?))?;
        Ok(report.into())
    }

    /// Saves the committed state over the source package.
    #[pyo3(signature = (*, now = None, update_modified_date = false, modified_by = None))]
    fn save_snapshot(
        &mut self,
        py: Python<'_>,
        now: Option<String>,
        update_modified_date: bool,
        modified_by: Option<String>,
    ) -> PyResult<PySessionSnapshot> {
        let options = save_options(now, update_modified_date, modified_by);
        let snapshot = self.read(py, move |core| Ok(core.save_snapshot(&options)?))?;
        Ok(PySessionSnapshot {
            data: snapshot.save.bytes,
            head: self.head.into(),
            report: snapshot.save.report.into(),
            content_sequence: self.content_sequence,
            paragraph_ids: snapshot.paragraph_ids,
            identity_record: snapshot.record,
        })
    }

    /// Stages the paragraph IDs a stored snapshot holds as published; `None` when all were.
    /// One stale pair refuses them all, and retires the session if any was written.
    fn record_saved_paragraph_ids(
        &mut self,
        py: Python<'_>,
        paragraph_ids: Vec<(String, String)>,
    ) -> PyResult<Option<PyStagedBatch>> {
        let saved = serde_json::to_string(&paragraph_ids)
            .map_err(|error| PyValueError::new_err(error.to_string()))?;
        let (client_id, head) = (self.client_id, self.head);
        self.write(py, move |core| {
            let stale = core.record_saved_paragraph_ids(&saved)?;
            let stale: Vec<(String, String)> = serde_json::from_str(&stale)
                .map_err(|error| Refusal::Engine(format!("malformed stale pairs: {error}")))?;
            if !stale.is_empty() {
                return Err(refused(core, Refusal::Stale(stale)));
            }
            stage(core, client_id, head)
        })
    }

    /// Stages the paragraph and comment IDs of a stored snapshot as published, over any batches
    /// committed since it was saved; `None` when all were. `record` is its `identity_record`, from
    /// any session of this generation. A refused record writes nothing and leaves the session ready.
    fn record_saved_snapshot(
        &mut self,
        py: Python<'_>,
        record: PyBackedBytes,
    ) -> PyResult<Option<PyStagedBatch>> {
        let (client_id, head, content_sequence) =
            (self.client_id, self.head, self.content_sequence);
        self.write(py, move |core| {
            let stale = core
                .record_saved_snapshot(&record)
                .map_err(|error| refused(core, error.into()))?;
            if !stale.is_empty() {
                return Err(refused(core, Refusal::Stale(stale)));
            }
            let staging = stage(core, client_id, head)?;
            if staging
                .as_ref()
                .is_some_and(|staging| staging.content_sequence != content_sequence)
            {
                let message = "recording saved paragraph and comment IDs changed the document";
                return Err(Refusal::Engine(message.to_owned()).into());
            }
            Ok(staging)
        })
    }

    /// The committed state, for `restore`.
    fn checkpoint<'py>(&mut self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let checkpoint = self.read(py, |core| Ok(core.encode_recovery_checkpoint()?))?;
        Ok(PyBytes::new(py, &checkpoint))
    }

    /// Frees the engine now, on the owning thread.
    fn close(&mut self) {
        self.owner = Owner::Closed;
    }

    fn __repr__(&self) -> String {
        format!(
            "EditSession(client_id={}, sequence={}, status={:?})",
            self.client_id,
            self.head.sequence,
            self.owner.status()
        )
    }
}

pub(crate) fn register(module: &Bound<'_, PyModule>) -> PyResult<()> {
    let py = module.py();
    module.add_class::<PyEditSession>()?;
    module.add_class::<PySessionBatch>()?;
    module.add_class::<PySessionHead>()?;
    module.add_class::<PySessionOpening>()?;
    module.add_class::<PySessionSaveReport>()?;
    module.add_class::<PySessionSnapshot>()?;
    module.add_class::<PyStagedBatch>()?;
    module.add("SessionError", py.get_type::<SessionError>())?;
    module.add("SessionStateError", py.get_type::<SessionStateError>())?;
    module.add("InvalidUpdateError", py.get_type::<InvalidUpdateError>())?;
    module.add("SessionSaveError", py.get_type::<SessionSaveError>())?;
    module.add("RecoveryError", py.get_type::<RecoveryError>())?;
    module.add(
        "StaleParagraphIdsError",
        py.get_type::<StaleParagraphIdsError>(),
    )?;
    Ok(())
}
