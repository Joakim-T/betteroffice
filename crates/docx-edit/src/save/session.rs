use std::borrow::Cow;
use std::cmp::Ordering::{Equal, Greater, Less};
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::fmt;
use std::sync::Arc;

use docx_parse::comments::Comment;
use docx_parse::document::{DocumentBody, Section, get_paragraph_text};
use docx_parse::inline::{InlineNode, RunContent};
use docx_parse::paragraph::{Paragraph, ParagraphContent};
use docx_parse::paragraph_identity::{
    ParagraphOccurrence, paragraph_occurrences, patch_paragraph_ids,
};
use docx_parse::paragraph_patch::{InsertedTextV1, PatchErrorCode, UnitV1};
use docx_parse::relationships::{
    RelationshipTarget, parse_relationships, resolve_relationship_target,
};
use docx_parse::s9::{S9DocumentBodyWire, S9PackageWire, S9SectionWire};
use docx_parse::serializer::paragraph_ids::{S13TouchedPart, S13WholePart};
use docx_parse::serializer::s13::{element_span, update_core_properties};
use docx_parse::serializer::{
    DroppedStructure, KeptParagraph, S13ParagraphId, S13ParagraphIds, S13PatchedPart,
    S13SaveOptions, S13SaveReport, S13SaveRequest, S13SelectiveSave, S13SourceParagraphs,
    S13SpliceAnchor, S13SplicedPart, SerializerDeterminism, check_written_xml,
    check_xml_characters, prepare_docx_s13_parts, read_written_body,
};
use docx_parse::styles::StyleDefinitions;
use docx_parse::xml::{ParseBudget, ParseLimits, XmlDocument, XmlElement, XmlNode, parse_xml};
use docx_parse::{BlockContent, S9DocumentWire, story_block_elements};
use ooxml_opc::{PackageBytes, RetainedPackage};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use yrs::{Map, ReadTxn, Transact};

use super::comments::{CommentCheck, CommentPlan, WrittenCommentIds, refuses_markers};
use super::definitions::Definitions;
use super::parse_source_part;
use super::revision_ids::{
    RevisionIdsError, SaveRevisionIds, assign_projected_revision_ids, retain_written_revision_ids,
};
use super::sections::json_equal;
use crate::compare::{Namespaces, is_revision, word_ids};
use crate::identity::{
    ParagraphIdOrigin, ParagraphIdentities, ParagraphOrigin, ParagraphRef, ParagraphSavePlan,
    SourceIndex, SpliceAnchor, SplicedPart,
};
use crate::ops::utf16_len;
use crate::projection::{
    ProjectionError, ProjectionFamily, ProjectionInput, ProjectionOutput, ProjectionRevisionIds,
    runs,
};
use crate::{EditingDoc, SegmentContent};

mod nested;
mod readback;
mod stories;

use nested::{NestedEdits, RootStory};
use readback::SavedStories;
use stories::WrittenStories;

const DEFAULT_NOW: &str = "1970-01-01T00:00:00.000Z";
const BODY_STORY: &str = "body";
const CONTENT_TYPES_PART: &str = "[Content_Types].xml";
const CORE_PROPERTIES_PART: &str = "docProps/core.xml";
const CORE_PROPERTIES_NS: &str =
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DCTERMS_NS: &str = "http://purl.org/dc/terms/";
const XSI_NS: &str = "http://www.w3.org/2001/XMLSchema-instance";
const STORY_DEFERRALS_KEPT: [&str; 3] = ["sectionRanges", "rawBlock", "bookmarks"];
const RETAINED_SOURCE_KINDS: [&str; 4] = ["field", "tab", "break", "noteRef"];
/// Blocks the projection keeps as source bytes, which a paragraph write leaves alone.
const SOURCE_CONTAINER_KINDS: [&str; 3] = ["table", "blockSdt", "rawBlock"];

/// How [`EditingDoc::save_docx_with_options`] stamps the package.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SessionSaveOptions {
    /// The UTC ISO-8601 millisecond time the save writes as now.
    pub now: String,
    pub update_modified_date: bool,
    pub modified_by: Option<String>,
    /// The serializer seed; `None` uses the SHA-256 of the source package.
    pub seed: Option<String>,
    /// Word ids for session revisions, by session revision id; others are numbered at save.
    pub revision_ids: BTreeMap<String, RevisionNumbers>,
    /// Writes only these main-document paragraphs, by source location, instead of the
    /// session's paragraph plan.
    pub source_paragraphs: Option<S13SourceParagraphs>,
}

impl Default for SessionSaveOptions {
    fn default() -> Self {
        Self {
            now: DEFAULT_NOW.to_owned(),
            update_modified_date: false,
            modified_by: None,
            seed: None,
            revision_ids: BTreeMap::new(),
            source_paragraphs: None,
        }
    }
}

/// The Word ids of one session revision's deletion and insertion.
#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RevisionNumbers {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub insertion: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub deletion: Option<u32>,
}

/// The package a session save wrote and what it changed, kept or dropped.
#[derive(Clone, Debug)]
pub struct SessionSave {
    pub bytes: Vec<u8>,
    pub report: SessionSaveReport,
}

/// What a session save changed, kept as source bytes or dropped.
#[derive(Clone, Debug, Default)]
pub struct SessionSaveReport {
    /// Parts whose bytes differ from the source, added or removed, sorted by path.
    pub changed_parts: Vec<String>,
    /// Paragraphs kept as their source bytes although they changed, counted per part.
    pub kept_unchanged: BTreeMap<String, u32>,
    pub kept_paragraphs: Vec<KeptParagraph>,
    /// Structure the save dropped from story parts it wrote whole; empty when none.
    pub structure_dropped: Vec<DroppedStructure>,
}

/// Why a session cannot be saved natively.
#[derive(Debug)]
#[non_exhaustive]
pub enum SessionSaveError {
    /// The session was not opened from DOCX bytes.
    NoSource,
    /// The session holds remote changes whose dependencies have not arrived.
    PendingUpdate,
    /// The session holds an edit the native save does not write yet.
    Unsupported(Unsupported),
    Projection(ProjectionError),
    RevisionIds(RevisionIdsError),
    /// A written part is not XML a conforming reader accepts, as after typing a control character.
    InvalidXml {
        part: String,
        reason: String,
    },
    Write(String),
}

/// An edit [`EditingDoc::save_docx`] refuses rather than regenerate markup for.
#[derive(Clone, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Unsupported {
    /// An edit to a part other than the main document body, such as a header or note, that the
    /// save cannot write or verify.
    Part {
        part: String,
    },
    /// A body part the save would have to write whole rather than splice.
    WholePart {
        part: String,
    },
    /// An edit inside a table cell or content control that the save cannot write or verify.
    NestedParagraph,
    /// An edited body paragraph holds content the native projection does not lower yet.
    Paragraph {
        family: ProjectionFamily,
        kind: String,
        paragraph: usize,
    },
    /// The body holds markers the native projection does not lower yet, such as move ranges.
    Story {
        family: ProjectionFamily,
        kind: String,
    },
    Comments,
    /// Metadata edits outside the stories or a stamp without a core properties part.
    PackageMetadata,
    Sections,
    CreatedLists,
    StyleLanguages,
}

impl fmt::Display for Unsupported {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Part { part } => write!(f, "an edit to {part}"),
            Self::WholePart { part } => write!(f, "a whole write of {part}"),
            Self::NestedParagraph => f.write_str("an edit inside a table cell or content control"),
            Self::Paragraph {
                family,
                kind,
                paragraph,
            } => write!(
                f,
                "body paragraph {paragraph} holding unprojected {family:?}/{kind}"
            ),
            Self::Story { family, kind } => write!(f, "body holding unprojected {family:?}/{kind}"),
            Self::Comments => f.write_str("comments"),
            Self::PackageMetadata => f.write_str("package metadata edits"),
            Self::Sections => f.write_str("a section edit"),
            Self::CreatedLists => f.write_str("a created list definition"),
            Self::StyleLanguages => f.write_str("a style language edit"),
        }
    }
}

impl fmt::Display for SessionSaveError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::NoSource => f.write_str("the session was not opened from DOCX bytes"),
            Self::PendingUpdate => {
                f.write_str("the session holds remote changes whose dependencies have not arrived")
            }
            Self::Unsupported(what) => write!(f, "the native session save does not write {what}"),
            Self::Projection(error) => write!(f, "{error}"),
            Self::RevisionIds(error) => write!(f, "{error}"),
            Self::InvalidXml { part, reason } => {
                write!(f, "the save would write invalid XML to {part}: {reason}")
            }
            Self::Write(error) => f.write_str(error),
        }
    }
}

impl std::error::Error for SessionSaveError {}

impl From<Unsupported> for SessionSaveError {
    fn from(what: Unsupported) -> Self {
        Self::Unsupported(what)
    }
}

impl From<ProjectionError> for SessionSaveError {
    fn from(error: ProjectionError) -> Self {
        Self::Projection(error)
    }
}

impl From<ParagraphSavePlan> for S13ParagraphIds {
    fn from(plan: ParagraphSavePlan) -> Self {
        let spliced = |part: SplicedPart| S13SplicedPart {
            part: part.part,
            sha256: part.sha256,
            paragraphs: part
                .paragraphs
                .into_iter()
                .map(|(ordinal, _)| ordinal)
                .collect(),
            changed: part.changed,
            inserted: part
                .inserted
                .into_iter()
                .map(|anchor| match anchor {
                    SpliceAnchor::Before(ordinal) => S13SpliceAnchor::Before(ordinal),
                    SpliceAnchor::After(ordinal) => S13SpliceAnchor::After(ordinal),
                })
                .collect(),
            removed: part.removed,
            paragraph_patches: part.paragraph_patches,
            legacy_paragraphs: part.legacy_paragraphs,
            table_patches: part.table_patches,
            format_only: part.format_only,
        };
        Self {
            removed_comment_ids: Vec::new(),
            section_edits: None,
            assignments: plan
                .assignments
                .into_iter()
                .map(|(part, ordinal, para_id)| S13ParagraphId {
                    part,
                    ordinal,
                    para_id,
                })
                .collect(),
            patched_parts: plan
                .patched_parts
                .into_iter()
                .map(|(part, para_ids)| S13PatchedPart { part, para_ids })
                .collect(),
            spliced_parts: plan.spliced_parts.into_iter().map(spliced).collect(),
            whole_parts: plan
                .whole_parts
                .into_iter()
                .map(|part| S13WholePart {
                    part: part.part,
                    sha256: part.sha256,
                    changed: part.changed,
                })
                .collect(),
            touched_parts: plan
                .touched_parts
                .into_iter()
                .map(|(part, touched)| S13TouchedPart { part, touched })
                .collect(),
        }
    }
}

/// A session save ready to write: its request, and what the written parts must hold.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub struct PreparedSave {
    pub request: S13SaveRequest,
    pub check: SaveCheck,
    session_revision_placeholders: BTreeSet<u64>,
    save_revision_ids: Arc<SaveRevisionIds>,
}

impl PreparedSave {
    fn assign_revision_ids(
        &mut self,
        original_parts: &[(String, Vec<u8>)],
        previous: Option<&BTreeMap<u32, String>>,
    ) -> Result<BTreeMap<u32, String>, SessionSaveError> {
        assign_projected_revision_ids(
            &mut self.request,
            &self.session_revision_placeholders,
            original_parts,
            &self.save_revision_ids,
            previous,
        )
        .map_err(SessionSaveError::RevisionIds)
    }
}

/// What [`EditingDoc::write_prepared_save`] verifies the parts it writes against.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub struct SaveCheck {
    pub(crate) body: Option<PartCheck>,
    /// Every header, footer and note part, edited or not.
    auxiliary: Vec<PartCheck>,
    comments: Option<CommentCheck>,
    /// The lists and style languages the save writes besides the stories.
    definitions: Definitions,
    /// The verified source patch of a bookmarked paragraph, which replaces the request's write.
    bookmark: Option<WrittenSave>,
    whole_body: WholeBody,
}

/// The verified parts of a session save, short only of the ZIP container.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub struct WrittenSave {
    /// Every part of the saved package.
    pub parts: Vec<(String, Vec<u8>)>,
    pub report: SessionSaveReport,
    /// The paragraph a source patch rewrote, read back; the request holds it without its markers.
    pub patched: Option<Arc<Paragraph>>,
    comment_ids: WrittenCommentIds,
    stories: WrittenStories,
    definitions: Definitions,
}

impl WrittenSave {
    /// The style definitions of the saved package.
    pub fn styles(&self) -> Option<Arc<StyleDefinitions>> {
        self.definitions.styles()
    }

    /// Puts the headers, footers and notes the save wrote into `request`, and the relationship of
    /// a numbering part it added, as the saved package reads them.
    pub fn adopt_stories(&self, request: &mut S13SaveRequest) {
        self.stories.adopt(request);
        self.definitions.adopt_relationship(request);
    }

    /// Gives `comments`, those of the request, the paragraph and durable ids the save wrote.
    pub fn adopt_comment_ids(&self, comments: &mut [Comment]) {
        self.comment_ids.adopt(comments);
    }
}

/// Which body written whole a save accepts once its unedited bytes compare equal.
#[derive(Clone, Copy, Eq, PartialEq)]
enum WholeBody {
    Refused,
    Lossless,
    /// Also one whose plain top-level edits dropped structure, which the report names.
    Reported,
}

/// What a save writes of one story part, and so which of its bytes must stay the source's.
pub(crate) struct PartCheck {
    pub(crate) part: String,
    /// The live root stories the save writes paragraphs of, in part order.
    stories: Vec<String>,
    /// Every root story those are read as; a shared header has one for each relationship.
    views: Vec<String>,
    written: WrittenParagraphs,
    identities: Arc<ParagraphIdentities>,
    /// Ids the request gives source paragraphs besides those `identities` holds.
    assigned: BTreeMap<u32, String>,
    /// Whether the save places comment references, which [`CommentCheck`] then verifies.
    places_references: bool,
}

impl PartCheck {
    fn body(
        part: String,
        written: WrittenParagraphs,
        identities: Arc<ParagraphIdentities>,
    ) -> Self {
        Self {
            part,
            stories: vec![BODY_STORY.to_owned()],
            views: vec![BODY_STORY.to_owned()],
            written,
            identities,
            assigned: BTreeMap::new(),
            places_references: false,
        }
    }

    fn is_body(&self) -> bool {
        self.stories
            .first()
            .is_some_and(|story| story == BODY_STORY)
    }

    fn is_edited(&self) -> bool {
        self.written.any()
    }

    pub(crate) fn verify(
        &self,
        parts: Option<(&[u8], &[u8])>,
        report: &S13SaveReport,
    ) -> Result<(), SessionSaveError> {
        if report.kept_unchanged.contains_key(&self.part)
            || parts.and_then(|(before, saved)| keeps_source(before, saved, self)) != Some(true)
        {
            return Err(self.refusal().into());
        }
        Ok(())
    }

    fn refusal(&self) -> Unsupported {
        let part = self.part.clone();
        if self.is_body() {
            Unsupported::WholePart { part }
        } else {
            Unsupported::Part { part }
        }
    }
}

/// The ids `plan` writes to paragraphs of `part`, by source ordinal.
fn assigned_ids(plan: Option<&S13ParagraphIds>, part: &str) -> BTreeMap<u32, String> {
    let Some(plan) = plan else {
        return BTreeMap::new();
    };
    let assigned = plan
        .assignments
        .iter()
        .filter(|id| id.part == part)
        .map(|id| (id.ordinal, id.para_id.clone()));
    let patched = plan
        .patched_parts
        .iter()
        .filter(|patched| patched.part == part)
        .flat_map(|patched| patched.para_ids.iter().cloned());
    assigned.chain(patched).collect()
}

type Parts = Vec<(String, Vec<u8>)>;

/// What a session save writes over its source, verified and short only of the ZIP container.
struct CheckedWrite {
    source: PackageBytes,
    /// Every part of the saved package; `None` when the save returns its source bytes.
    parts: Option<Parts>,
    report: SessionSaveReport,
    /// The version whose session revisions the write numbered.
    numbered: Option<crate::DocumentVersion>,
    /// The Word ids it gave them.
    revision_ids: BTreeMap<u32, String>,
}

/// Who writes a prepared save.
#[derive(Clone, Copy, Eq, PartialEq)]
enum SaveTarget {
    /// The caller, from the request alone, which cannot carry a source patch.
    Request,
    /// [`EditingDoc::write_prepared_save`], for betteroffice-docx.
    Document,
    /// [`EditingDoc::write_prepared_save`], for this session's own save.
    Native,
}

impl EditingDoc {
    /// Saves the session as DOCX bytes over its source package; see [`Self::save_docx_with_options`].
    pub fn save_docx(&self) -> Result<SessionSave, SessionSaveError> {
        self.save_docx_with_options(&SessionSaveOptions::default())
    }

    /// Saves the session over its source package: unchanged parts and paragraphs keep their
    /// source bytes, edited paragraphs are spliced in, and an unedited session returns them.
    pub fn save_docx_with_options(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<SessionSave, SessionSaveError> {
        let checked = self.checked_write(options)?;
        self.assemble_save(options, checked)
    }

    /// [`Self::save_docx_with_options`] with the Word ids its bytes hold for session revisions;
    /// none when `options` gave ids of its own.
    pub(crate) fn save_docx_with_revision_ids(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<(SessionSave, BTreeMap<u32, String>), SessionSaveError> {
        let mut checked = self.checked_write(options)?;
        let mut ids = std::mem::take(&mut checked.revision_ids);
        if options.revision_ids.is_empty() {
            retain_written_revision_ids(&mut ids, checked.parts.as_deref().unwrap_or_default());
        } else {
            ids.clear();
        }
        Ok((self.assemble_save(options, checked)?, ids))
    }

    fn assemble_save(
        &self,
        options: &SessionSaveOptions,
        checked: CheckedWrite,
    ) -> Result<SessionSave, SessionSaveError> {
        let bytes = match &checked.parts {
            Some(parts) => assemble(parts, &checked.source)?,
            None => checked.source.to_vec(),
        };
        if !options.revision_ids.is_empty() || checked.numbered == Some(self.version()) {
            *self.saved_revision_ids.lock().unwrap() = None;
        }
        Ok(SessionSave {
            bytes,
            report: checked.report,
        })
    }

    /// Whether [`Self::save_docx_with_options`] would save the session: the same preparation,
    /// write and verification with the same refusals, without the container or any change to
    /// the session.
    pub fn check_save(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<SessionSaveReport, SessionSaveError> {
        self.checked_write(options).map(|checked| checked.report)
    }

    fn checked_write(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<CheckedWrite, SessionSaveError> {
        self.refuse_explicit_ids_beside_saved_ids(options)?;
        let index = self.source_index().ok_or(SessionSaveError::NoSource)?;
        if self.holds_pending_update() {
            return Err(SessionSaveError::PendingUpdate);
        }
        let source = index.bytes();
        let unchanged = self.unchanged_since_seeded();
        let determinism = save_determinism(&index, options, unchanged);
        determinism
            .validate()
            .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        let stamping = options.update_modified_date || options.modified_by.is_some();
        let Some(mut prepared) =
            self.prepare_save(options, &index, unchanged, determinism, SaveTarget::Native)?
        else {
            if stamping {
                return stamped_write(source, options, &index.parse_limits);
            }
            return Ok(CheckedWrite {
                source,
                parts: None,
                report: SessionSaveReport::default(),
                numbered: None,
                revision_ids: BTreeMap::new(),
            });
        };
        let (written, numbered, revision_ids) = match prepared.check.bookmark.take() {
            Some(written) => (written, None, BTreeMap::new()),
            None => {
                let numbered = self.version();
                let parts = ooxml_opc::unzip_parts(&source).map_err(SessionSaveError::Write)?;
                let revision_ids =
                    prepared.assign_revision_ids(&parts, Some(&self.published_revisions()))?;
                let PreparedSave { request, check, .. } = prepared;
                let written =
                    self.write_prepared_save(request, check, parts, &index.parse_limits)?;
                (written, Some(numbered), revision_ids)
            }
        };
        if stamping {
            let core = &written.parts[core_properties_index(&written.parts)?].1;
            verify_core_stamp(core, options)?;
        }
        Ok(CheckedWrite {
            source,
            parts: Some(written.parts),
            report: written.report,
            numbered,
            revision_ids,
        })
    }

    /// Writes `request` over `parts`, those of the source package, and returns the saved ones
    /// only when they are well formed, keep the source's links, comments and unedited bytes, and
    /// read back as the session holds the edited paragraphs. The caller may have adjusted
    /// `request` since `check` was prepared with it; `limits` bound reading the written parts.
    /// Borrowed `parts` are copied only once the write itself has passed.
    // Used by betteroffice-docx; not part of the stable API.
    #[doc(hidden)]
    pub fn write_prepared_save<'a>(
        &self,
        mut request: S13SaveRequest,
        check: SaveCheck,
        parts: impl Into<Cow<'a, [(String, Vec<u8>)]>>,
        limits: &ParseLimits,
    ) -> Result<WrittenSave, SessionSaveError> {
        let SaveCheck {
            mut body,
            mut auxiliary,
            comments,
            mut definitions,
            bookmark,
            whole_body,
        } = check;
        if let Some(written) = bookmark {
            return Ok(written);
        }
        for check in body.iter_mut().chain(&mut auxiliary) {
            check.assigned = assigned_ids(request.paragraph_ids.as_ref(), &check.part);
        }
        let source = self
            .source_index()
            .ok_or(SessionSaveError::NoSource)?
            .bytes();
        let parts = parts.into();
        nested::drop_covered_paragraphs(&mut request);
        let mut write =
            prepare_docx_s13_parts(request, &parts, Some(&source)).map_err(|error| {
                if refuses_markers(&error) {
                    Unsupported::Comments.into()
                } else {
                    SessionSaveError::Write(error.to_string())
                }
            })?;
        definitions.write_styles(&mut write.written);
        #[cfg(test)]
        let write = tests::inject(write, &parts);
        for (part, bytes) in &write.written {
            let is_story = |check: &PartCheck| check.part == *part;
            if holds_xml(part, bytes) || body.iter().chain(&auxiliary).any(is_story) {
                verify_xml(part, bytes, limits)?;
            }
        }
        stories::refuse_unedited_links(&auxiliary, &write.written)?;
        refuse_lost_links(&parts, &write.written, limits)?;
        refuse_losses(
            &write.report,
            &write.whole,
            body.as_ref().map(|body| body.part.as_str()),
            whole_body,
        )?;
        auxiliary.retain(|check| {
            check.is_edited() || write.written.iter().any(|(part, _)| *part == check.part)
        });
        let checks: Vec<PartCheck> = body.into_iter().chain(auxiliary).collect();
        let before: Vec<Option<Vec<u8>>> = checks
            .iter()
            .map(|check| part_bytes(&parts, &check.part).map(<[u8]>::to_vec))
            .collect();
        let original = comments
            .as_ref()
            .is_some_and(CommentCheck::is_written)
            .then(|| markup_parts(&parts));
        let mut parts = parts.into_owned();
        let changed_parts = overlay(&mut parts, write.written)?;
        definitions.check_saved(&parts, limits)?;
        let auxiliary = checks
            .iter()
            .any(|check| !check.is_body() && check.is_edited());
        let saved = SavedStories::new(&parts, limits, auxiliary);
        let mut stories = WrittenStories::default();
        for (check, before) in checks.iter().zip(&before) {
            let compared = before.as_deref().zip(part_bytes(&parts, &check.part));
            check.verify(compared, &write.report)?;
            let read = compared.and_then(|(before, after)| {
                if !self.reads_back(check, before, after, &saved, &definitions)? {
                    return None;
                }
                stories.read(check, before, after, &saved)
            });
            if read.is_none() {
                return Err(check.refusal().into());
            }
        }
        let comment_ids = match &comments {
            Some(comments) => {
                comments.check_saved(original.as_deref().unwrap_or_default(), &parts, limits)?;
                WrittenCommentIds::read(comments, &parts, limits)?
            }
            None => WrittenCommentIds::default(),
        };
        Ok(WrittenSave {
            parts,
            report: SessionSaveReport {
                changed_parts,
                kept_unchanged: write.report.kept_unchanged,
                kept_paragraphs: write.report.kept_paragraphs,
                structure_dropped: write.report.structure_dropped,
            },
            patched: None,
            comment_ids,
            stories,
            definitions,
        })
    }

    /// The package write [`Self::save_docx_with_options`] makes over the source parts; `None`
    /// when it returns the source bytes.
    // Used by betteroffice-docx; not part of the stable API.
    #[doc(hidden)]
    pub fn save_docx_request(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<Option<S13SaveRequest>, SessionSaveError> {
        self.save_docx_request_with_body_check(options)
            .map(|prepared| prepared.map(|prepared| prepared.request))
    }

    /// [`Self::save_docx_request`] for a caller that writes it with
    /// [`Self::write_prepared_save`], which can also write a source patch.
    // Used by betteroffice-docx; not part of the stable API.
    #[doc(hidden)]
    pub fn prepare_document_save(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        self.prepare_request(options, SaveTarget::Document)
    }

    fn refuse_explicit_ids_beside_saved_ids(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<(), SessionSaveError> {
        if !options.revision_ids.is_empty()
            && (self.saved_revision_ids.lock().unwrap().is_some()
                || !self.published_revisions().is_empty())
        {
            return Err(SessionSaveError::Write(
                "explicit revision ids need a session that holds no saved revision ids".to_owned(),
            ));
        }
        Ok(())
    }

    pub(crate) fn save_docx_request_with_body_check(
        &self,
        options: &SessionSaveOptions,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        self.prepare_request(options, SaveTarget::Request)
    }

    fn prepare_request(
        &self,
        options: &SessionSaveOptions,
        target: SaveTarget,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        self.refuse_explicit_ids_beside_saved_ids(options)?;
        let retain_plain_text_edits = retains_plain_text_edits(options);
        let source = self.source_index().ok_or(SessionSaveError::NoSource)?;
        if self.holds_pending_update() {
            return Err(SessionSaveError::PendingUpdate);
        }
        let unchanged = self.unchanged_since_seeded();
        let determinism = save_determinism(&source, options, unchanged);
        let unchanged = unchanged && !options.update_modified_date && options.modified_by.is_none();
        if !retain_plain_text_edits || unchanged {
            determinism
                .validate()
                .map_err(|error| SessionSaveError::Write(error.to_string()))?;
        }
        if unchanged && retain_plain_text_edits {
            return Ok(None);
        }
        let version = self.version();
        let mut saved_ids = options.revision_ids.is_empty().then(|| {
            self.saved_revision_ids
                .lock()
                .unwrap()
                .as_ref()
                .map(|(_, ids)| ids.clone())
                .unwrap_or_default()
        });
        let mut prepared = self.prepare_save(options, &source, unchanged, determinism, target)?;
        if let Some(prepared) = &mut prepared
            && !prepared.session_revision_placeholders.is_empty()
        {
            let parts = ooxml_opc::unzip_parts(&source.bytes()).map_err(SessionSaveError::Write)?;
            let revision_ids = prepared.assign_revision_ids(&parts, saved_ids.as_ref())?;
            if let Some(ids) = &mut saved_ids {
                ids.extend(revision_ids);
            }
        }
        let mut saved = self.saved_revision_ids.lock().unwrap();
        if saved_ids.is_none() || (prepared.is_some() && self.version() == version) {
            *saved = saved_ids.map(|ids| (version, ids));
        }
        Ok(prepared)
    }

    /// Whether this replica joined state it shares, live or recovered from a log. A bookmark's
    /// source patch saves only on its own, so accepting one there would block every later edit.
    fn joined_shared_state(&self) -> bool {
        self.joined_seed_clients.get().is_some()
    }

    fn prepare_save(
        &self,
        options: &SessionSaveOptions,
        source: &SourceIndex,
        unchanged: bool,
        determinism: SerializerDeterminism,
        target: SaveTarget,
    ) -> Result<Option<PreparedSave>, SessionSaveError> {
        if options.source_paragraphs.is_some() || !options.revision_ids.is_empty() {
            let part = source.body_part_path().ok_or_else(|| {
                SessionSaveError::Write("the source package has no main document part".to_owned())
            })?;
            let package =
                RetainedPackage::from_bytes(source.bytes()).map_err(SessionSaveError::Write)?;
            let body = validate_source_options(&package, source, part, options)?;
            if let Some(sources) = &options.source_paragraphs {
                self.refuse_comment_edits()?;
                if unchanged {
                    return Ok(None);
                }
                return self
                    .source_paragraphs_request(options, sources, body, source, part, determinism)
                    .map(Some);
            }
        }
        if unchanged {
            return Ok(None);
        }
        let identities = Arc::new(self.paragraph_identities());
        let writable = target != SaveTarget::Request;
        let mut comments =
            self.comment_plan(source, &identities, target == SaveTarget::Native, writable)?;
        self.refuse_session_state(false, writable)?;
        let plan = self.paragraph_save_plan();
        let body_part = body_part(&identities);
        let mut written =
            written_body_paragraphs(&plan, &body_part, retains_plain_text_edits(options))?;
        let auxiliary = stories::edited_parts(&plan, &body_part);
        if !writable && let Some(part) = auxiliary.first() {
            return Err(Unsupported::Part {
                part: part.part.clone(),
            }
            .into());
        }
        if let Some(CommentPlan::Kept(placed)) = &comments
            && placed.covers(&written.edits(changed_ordinals(&plan, &body_part)))
        {
            if !writable {
                return Err(Unsupported::Comments.into());
            }
            comments = Some(CommentPlan::Written);
        }
        if let Some(kind) = self.first_unseeded_story() {
            return Err(Unsupported::Story {
                family: ProjectionFamily::StoriesAux,
                kind,
            }
            .into());
        }
        let (mut output, source_model, save_revision_ids) =
            self.project_document_for_native_save(&projection_input(options, None))?;
        let definitions = self.plan_definitions(&mut output, &source_model, source)?;
        let source_body = &source_model.document.package.document;
        if !written.removed.is_empty()
            && source_body.content.iter().any(|block| {
                let BlockContent::Paragraph(paragraph) = block else {
                    return false;
                };
                paragraph.section_properties.is_some()
                    && paragraph
                        .source_ordinal
                        .is_none_or(|ordinal| written.removed.contains(&ordinal))
            })
        {
            return Err(Unsupported::Sections.into());
        }
        let auxiliary = self.prepare_auxiliary(
            &mut output,
            source,
            &auxiliary,
            &identities,
            &body_part,
            &source_model.document.package,
        )?;
        let keys = self.story_keys(BODY_STORY)?;
        let comments = match comments {
            Some(CommentPlan::Written) => Some(self.write_comments(
                &mut output.document.package.document,
                &keys,
                |key| written.writes(key),
            )?),
            Some(CommentPlan::Kept(placed)) => Some(CommentCheck::Kept(placed)),
            None => None,
        };
        let bookmark = if let Err(refusal) = refuse_deferrals(
            &output,
            BODY_STORY,
            &keys,
            &written,
            false,
            comments.as_ref(),
        ) {
            let paragraph = match &refusal {
                Unsupported::Paragraph {
                    family: ProjectionFamily::Markers,
                    kind,
                    paragraph,
                } if target != SaveTarget::Request
                    && kind == "bookmarks"
                    && !self.joined_shared_state()
                    && !options.update_modified_date
                    && options.modified_by.is_none()
                    && options.revision_ids.is_empty()
                    && options.source_paragraphs.is_none()
                    && !self.holds_pending_update()
                    && !auxiliary.iter().any(PartCheck::is_edited)
                    && !definitions.is_changed()
                    && comments.is_none() =>
                {
                    *paragraph
                }
                _ => return Err(refusal.into()),
            };
            let key = &keys[paragraph];
            let ordinal = *written.seeded.get(key).ok_or_else(|| refusal.clone())?;
            let package = &output.document.package;
            let source_package = &source_model.document.package;
            if !bookmark_plan(&plan, &body_part, ordinal, key)
                || source.body_part_path() != Some(body_part.as_str())
                || !output.session_revision_placeholders.is_empty()
                || package.numbering != source_package.numbering
                || package.settings != source_package.settings
                || package.document.comments != source_body.comments
            {
                return Err(refusal.into());
            }
            let projected = package
                .document
                .content
                .iter()
                .filter_map(|block| match block {
                    BlockContent::Paragraph(p) => Some(p),
                    _ => None,
                })
                .nth(paragraph)
                .filter(|p| p.source_ordinal == Some(ordinal))
                .ok_or_else(|| refusal.clone())?;
            let original =
                source_paragraph(&source_body.content, ordinal).ok_or_else(|| refusal.clone())?;
            let allocated = bookmark_allocation(&identities, key).ok_or_else(|| refusal.clone())?;
            if projected.para_id.as_deref() != allocated.or(original.para_id.as_deref())
                || original.section_properties.is_some()
            {
                return Err(refusal.into());
            }
            output.deferred.retain(|entry| {
                entry.block
                    || entry.story_id != BODY_STORY
                    || entry.paragraph != Some(paragraph)
                    || entry.family != ProjectionFamily::Markers
                    || entry.kind != "bookmarks"
            });
            if refuse_deferrals(&output, BODY_STORY, &keys, &written, false, None).is_err() {
                return Err(refusal.into());
            }
            Some((refusal, key, original, allocated.map(str::to_owned)))
        } else {
            None
        };
        let refuse = |error: SessionSaveError| {
            bookmark
                .as_ref()
                .map_or(error, |(refusal, ..)| refusal.clone().into())
        };
        refuse_spanning_fields(&output.document.package.document.content, &keys, &written)
            .map_err(|error| refuse(error.into()))?;
        let nested = self
            .prepare_nested_body(
                &mut output,
                source,
                &source_body.content,
                &body_part,
                &keys,
                &identities,
                &mut written,
            )
            .map_err(refuse)?;
        if !writable && (!nested.written.is_subset(&written.retained) || !nested.removed.is_empty())
        {
            return Err(Unsupported::NestedParagraph.into());
        }
        let prepare = |output: ProjectionOutput| -> Result<_, SessionSaveError> {
            let synthetic = synthetic_keys(&identities, BODY_STORY);
            if let Some(part) = plan
                .spliced_parts
                .iter()
                .find(|part| part.part == body_part)
            {
                refuse_written_source_fields(
                    source,
                    &body_part,
                    &written,
                    &keys,
                    part.changed.iter().copied(),
                    true,
                )?;
                if target != SaveTarget::Request {
                    check_typed_characters(part)?;
                }
            }
            validate_core_stamp(source, options)?;
            let mut paragraph_ids = S13ParagraphIds::from(plan);
            if let Some(comments) = &comments {
                comments.plan_write(&mut paragraph_ids);
            }
            let request = save_request(
                output.document,
                &keys,
                &synthetic,
                &written,
                determinism,
                save_options(options),
                paragraph_ids,
            )?;
            Ok((request, output.session_revision_placeholders))
        };
        let (request, session_revision_placeholders) = prepare(output).map_err(refuse)?;
        let whole_body = if target == SaveTarget::Document
            && nested.inserted == 0
            && nested.removed.is_empty()
        {
            accepted_whole_body(&written, &source_body.content)
        } else {
            WholeBody::Refused
        };
        let mut body = PartCheck::body(body_part, written, identities);
        body.places_references = comments.as_ref().is_some_and(CommentCheck::is_written);
        let (body, bookmark) = match bookmark {
            Some((refusal, key, original, allocated)) => {
                let written = self
                    .save_bookmark(source, body, original, key, allocated.as_deref())
                    .ok_or(refusal)?;
                (None, Some(written))
            }
            None => (Some(body), None),
        };
        Ok(Some(PreparedSave {
            request,
            check: SaveCheck {
                body,
                auxiliary,
                comments,
                definitions,
                bookmark,
                whole_body,
            },
            session_revision_placeholders,
            save_revision_ids,
        }))
    }

    /// [`Self::prepare_nested`] for the body, skipped when every edit is to a paragraph directly in
    /// it, those of `keys`.
    #[allow(clippy::too_many_arguments)]
    fn prepare_nested_body(
        &self,
        output: &mut ProjectionOutput,
        source: &SourceIndex,
        original: &[BlockContent],
        part: &str,
        keys: &[String],
        identities: &ParagraphIdentities,
        written: &mut WrittenParagraphs,
    ) -> Result<NestedEdits, SessionSaveError> {
        let top_level: BTreeSet<&String> = keys.iter().collect();
        let synthetic = synthetic_keys(identities, BODY_STORY);
        let authored = keys
            .iter()
            .filter(|key| !written.seeded.contains_key(*key) && !synthetic.contains(*key))
            .count();
        let own = self.seeded_ordinals(BODY_STORY);
        if written.changed.iter().all(|key| top_level.contains(key))
            && written.removed.is_subset(&own)
            && written.inserted.len() <= authored
        {
            return Ok(NestedEdits::default());
        }
        let nested = self.prepare_nested(
            RootStory {
                story: BODY_STORY,
                part,
                content: &mut output.document.package.document.content,
                deferred: &output.deferred,
                original,
            },
            source,
            identities,
            written,
        )?;
        let settled = written
            .changed
            .iter()
            .all(|key| top_level.contains(key) || nested.written.contains(key))
            && written
                .removed
                .iter()
                .all(|ordinal| own.contains(ordinal) || nested.removed.contains(ordinal));
        if !settled {
            return Err(Unsupported::NestedParagraph.into());
        }
        Ok(nested)
    }

    /// A write of only the main-document paragraphs `sources` addresses, each from its body
    /// block in the projection; every other byte keeps the source.
    fn source_paragraphs_request(
        &self,
        options: &SessionSaveOptions,
        sources: &S13SourceParagraphs,
        body: SelectiveBody,
        source_index: &SourceIndex,
        part: &str,
        determinism: SerializerDeterminism,
    ) -> Result<PreparedSave, SessionSaveError> {
        let SelectiveBody {
            ordinals: source_ordinals,
            property_children,
        } = body;
        self.refuse_session_state(true, false)?;
        let keys = self.story_keys(BODY_STORY)?;
        let identities = Arc::new(self.paragraph_identities());
        let synthetic = synthetic_keys(&identities, BODY_STORY);
        let ordinals: BTreeMap<_, _> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| {
                let ParagraphRef::Session { story, para_id } = &identity.paragraph else {
                    return None;
                };
                let source = identity.source.as_ref()?;
                (story == BODY_STORY
                    && source
                        .part_uri
                        .trim_start_matches('/')
                        .eq_ignore_ascii_case(part))
                .then_some((para_id.as_str(), source.paragraph_ordinal))
            })
            .collect();
        let diverged = || {
            SessionSaveError::Write(
                "the live body paragraphs have moved from their source blocks".to_owned(),
            )
        };
        if !keys
            .iter()
            .filter(|key| !synthetic.contains(*key))
            .map(|key| ordinals.get(key.as_str()).copied())
            .eq(source_ordinals.iter().flatten().copied().map(Some))
        {
            return Err(diverged());
        }
        let selected: BTreeSet<_> = sources
            .paragraphs
            .iter()
            .map(|source| source_ordinals[source.block])
            .collect();
        let written = WrittenParagraphs {
            seeded: ordinals
                .iter()
                .map(|(&key, &ordinal)| (key.to_owned(), ordinal))
                .collect(),
            changed: keys
                .iter()
                .filter(|key| selected.contains(&ordinals.get(key.as_str()).copied()))
                .cloned()
                .collect(),
            property_children,
            ..WrittenParagraphs::default()
        };
        if !self.matches_selective_save_seed(source_index, &written.changed) {
            return Err(SessionSaveError::Write(
                "the live document has changes outside the selected paragraph runs".to_owned(),
            ));
        }
        let (output, source_model, save_revision_ids) = self.project_document_for_native_save(
            &projection_input(options, Some(BTreeSet::from([BODY_STORY.to_owned()]))),
        )?;
        let content = &output.document.package.document.content;
        self.refuse_paragraph_section_edits(content, &keys)?;
        if content
            .iter()
            .filter(|block| matches!(block, BlockContent::Paragraph(_)))
            .count()
            != keys.len()
        {
            return Err(diverged());
        }
        for source in &sources.paragraphs {
            let paragraph = content
                .get(..source.block)
                .filter(|_| matches!(content.get(source.block), Some(BlockContent::Paragraph(_))))
                .map(|before| {
                    before
                        .iter()
                        .filter(|block| matches!(block, BlockContent::Paragraph(_)))
                        .count()
                })
                .and_then(|index| keys.get(index))
                .ok_or_else(|| {
                    SessionSaveError::Write(format!(
                        "body block {} is not a session paragraph",
                        source.block
                    ))
                })?;
            if ordinals.get(paragraph.as_str()).copied() != source_ordinals[source.block] {
                return Err(diverged());
            }
        }
        refuse_deferrals(&output, BODY_STORY, &keys, &written, true, None)?;
        refuse_spanning_fields(&output.document.package.document.content, &keys, &written)?;
        if !output.created_list_sites.is_empty() {
            return Err(Unsupported::CreatedLists.into());
        }
        refuse_written_source_fields(
            source_index,
            part,
            &written,
            &keys,
            selected.into_iter().flatten(),
            false,
        )?;
        validate_core_stamp(source_index, options)?;
        let ProjectionOutput {
            document,
            session_revision_placeholders,
            ..
        } = output;
        let mut request = package_request(document.package, determinism, save_options(options));
        request.selective = Some(S13SelectiveSave {
            changed_para_ids: Vec::new(),
            source_paragraphs: Some(sources.clone()),
        });
        Ok(PreparedSave {
            request,
            check: SaveCheck {
                body: Some(PartCheck::body(part.to_owned(), written, identities)),
                auxiliary: Vec::new(),
                comments: None,
                definitions: Definitions::unchanged(source_model),
                bookmark: None,
                whole_body: WholeBody::Refused,
            },
            session_revision_placeholders,
            save_revision_ids,
        })
    }

    fn refuse_session_state(
        &self,
        selective: bool,
        writes_definitions: bool,
    ) -> Result<(), Unsupported> {
        if !selective {
            let source = self.source_metadata();
            let txn = self.doc.transact();
            if !source.as_ref().map_or_else(
                || {
                    txn.get_map(crate::RAW_INLINES)
                        .is_none_or(|marks| marks.len(&txn) == 0)
                },
                |source| source.raw_marks_match(&txn),
            ) {
                return Err(Unsupported::PackageMetadata);
            }
        }
        if self.section_margins_json() != "{}" {
            return Err(Unsupported::Sections);
        }
        if self.part_metadata_json() != "{}" || self.document_properties_json() != "{}" {
            return Err(Unsupported::PackageMetadata);
        }
        if writes_definitions {
            return Ok(());
        }
        if self.checked_style_languages_json().as_deref() != Some("{}") {
            return Err(Unsupported::StyleLanguages);
        }
        if !self.created_list_definitions().is_empty() {
            return Err(Unsupported::CreatedLists);
        }
        Ok(())
    }

    fn refuse_paragraph_section_edits(
        &self,
        content: &[BlockContent],
        keys: &[String],
    ) -> Result<(), Unsupported> {
        let mut source = content
            .iter()
            .filter_map(|block| match block {
                BlockContent::Paragraph(paragraph) => Some(paragraph),
                _ => None,
            })
            .zip(keys)
            .filter_map(|(paragraph, key)| {
                Some((key.as_str(), paragraph.section_properties.as_ref()?))
            });
        let sections = self.list_sections().map_err(|_| Unsupported::Sections)?;
        let same = sections
            .iter()
            .filter(|section| section.closing_paragraph_id != "final")
            .all(|section| {
                source.next().is_some_and(|(key, properties)| {
                    key == section.closing_paragraph_id
                        && serde_json::to_value(properties)
                            .is_ok_and(|value| json_equal(&value, &section.authored))
                })
            });
        if !same || source.next().is_some() {
            return Err(Unsupported::Sections);
        }
        Ok(())
    }

    /// Which breaks of each body paragraph, in order, seeding moved there from the end of an
    /// earlier paragraph, for the paragraphs holding one. The earlier paragraph's source bytes
    /// still hold such a break, so `None` when the session deleted it.
    fn moved_breaks(&self, written: &WrittenParagraphs) -> Option<HashMap<String, Vec<bool>>> {
        let mut moved = HashMap::new();
        let Some(metadata) = self.source_metadata() else {
            return Some(moved);
        };
        let provenance = &metadata.read().provenance;
        let relocated = match provenance.by_story.get(BODY_STORY) {
            Some((_, relocated)) if !relocated.is_empty() => relocated,
            _ => return Some(moved),
        };
        let txn = self.yrs_doc().transact();
        let segments = self.story_segments_in(&txn, BODY_STORY).ok()?;
        let live: BTreeSet<&str> = segments
            .iter()
            .filter_map(|segment| match &segment.content {
                SegmentContent::Pilcrow(properties) => Some(properties.para_id.as_str()),
                _ => None,
            })
            .collect();
        let mut resolved = HashMap::new();
        let mut owners = BTreeMap::new();
        for &index in relocated {
            let relocated = &provenance.relocated[index];
            let owner = relocated.para_id.as_str();
            if relocated.pin.position.is_none() || !live.contains(owner) || written.writes(owner) {
                continue;
            }
            let at = relocated.pin.resolve(&txn, &mut resolved)?;
            if owners.insert(at, owner).is_some() {
                return None;
            }
        }
        let mut earlier = BTreeSet::new();
        let mut breaks = Vec::new();
        let mut offset = 0;
        for segment in &segments {
            if is_flow_break(segment) {
                let owner = owners.remove(&offset);
                breaks.push(owner.is_some_and(|owner| earlier.contains(owner)));
            }
            match &segment.content {
                SegmentContent::Text(text) => offset += utf16_len(text),
                SegmentContent::OtherEmbed { .. } => offset += 1,
                SegmentContent::Pilcrow(properties) => {
                    offset += 1;
                    let breaks = std::mem::take(&mut breaks);
                    if breaks.contains(&true) {
                        moved.insert(properties.para_id.clone(), breaks);
                    }
                    earlier.insert(properties.para_id.as_str());
                }
            }
        }
        owners.is_empty().then_some(moved)
    }

    /// The keys of the paragraphs directly in `story`, in order.
    fn story_keys(&self, story: &str) -> Result<Vec<String>, SessionSaveError> {
        let segments = self
            .story_segments(story)
            .map_err(|error| ProjectionError::StoryRead {
                story_id: story.to_owned(),
                error,
            })?;
        Ok(segments
            .into_iter()
            .filter_map(|segment| match segment.content {
                SegmentContent::Pilcrow(properties) => Some(properties.para_id),
                _ => None,
            })
            .collect())
    }
}

#[derive(Default)]
struct SelectiveBody {
    ordinals: Vec<Option<u32>>,
    property_children: BTreeMap<u32, u32>,
}

fn validate_source_options(
    package: &RetainedPackage,
    source: &SourceIndex,
    part: &str,
    options: &SessionSaveOptions,
) -> Result<SelectiveBody, SessionSaveError> {
    let (bytes, document) = read_source_xml(package, part, &source.parse_limits)?;
    let root = document.root().ok_or_else(|| {
        SessionSaveError::Write("the main document part has no root element".to_owned())
    })?;
    let mut mapped = BTreeSet::new();
    for ids in options.revision_ids.values() {
        for id in [ids.insertion, ids.deletion].into_iter().flatten() {
            if id > i32::MAX as u32 {
                return Err(SessionSaveError::Write(format!(
                    "mapped revision id {id} exceeds the Word revision id range"
                )));
            }
            if !mapped.insert(id) {
                return Err(SessionSaveError::Write(format!(
                    "mapped revision id {id} is shared by multiple revisions"
                )));
            }
        }
    }
    if !mapped.is_empty() {
        refuse_mapped_id_collision(root, &mapped, false)?;
        for path in source
            .story_part_paths()
            .filter(|path| !path.eq_ignore_ascii_case(part))
        {
            let (_, document) = read_source_xml(package, path, &source.parse_limits)?;
            if let Some(root) = document.root() {
                refuse_mapped_id_collision(root, &mapped, true)?;
            }
        }
    }
    let Some(sources) = &options.source_paragraphs else {
        return Ok(SelectiveBody::default());
    };
    if !format!("{:x}", Sha256::digest(&bytes)).eq_ignore_ascii_case(&sources.part_sha256) {
        return Err(SessionSaveError::Write(
            "the main document part is not the one the source paragraphs address".to_owned(),
        ));
    }
    let (body_index, body) = root
        .child_elements()
        .enumerate()
        .find(|(_, element)| element.matches_name("w", "body"))
        .ok_or_else(|| SessionSaveError::Write("the main document part has no body".to_owned()))?;
    let body_index = body_index as u32;
    let blocks = story_block_elements(body);
    let mut selected = BTreeSet::new();
    let mut property_children = BTreeMap::new();
    for source in &sources.paragraphs {
        let block = blocks
            .get(source.block)
            .filter(|(path, _)| source.path.split_first() == Some((&body_index, path.as_slice())))
            .and_then(|(_, element)| Some((element.paragraph_ordinal?, *element)));
        let Some((ordinal, element)) = block.filter(|_| selected.insert(source.block)) else {
            return Err(SessionSaveError::Write(format!(
                "body block {} is not a unique paragraph at the addressed path",
                source.block
            )));
        };
        if let Some(child) = element
            .child_elements()
            .position(|child| child.matches_name("w", "pPr"))
        {
            property_children.insert(ordinal, child as u32);
        }
    }
    Ok(SelectiveBody {
        ordinals: blocks
            .iter()
            .map(|(_, element)| element.paragraph_ordinal)
            .collect(),
        property_children,
    })
}

fn read_source_xml(
    package: &RetainedPackage,
    part: &str,
    limits: &ParseLimits,
) -> Result<(Vec<u8>, XmlDocument), SessionSaveError> {
    let index = package
        .parts()
        .position(|(name, _)| name.eq_ignore_ascii_case(part))
        .ok_or_else(|| SessionSaveError::Write(format!("the source package has no {part}")))?;
    let bytes = package.read(index).map_err(SessionSaveError::Write)?;
    let document = parse_xml(&bytes, part, &mut ParseBudget::new(limits))
        .map_err(|error| SessionSaveError::Write(error.to_string()))?;
    Ok((bytes, document))
}

fn refuse_mapped_id_collision(
    root: &XmlElement,
    mapped: &BTreeSet<u32>,
    revisions_only: bool,
) -> Result<(), SessionSaveError> {
    let mut ns = Namespaces::default();
    let mut pending = vec![(root, None)];
    while let Some((element, scope)) = pending.pop() {
        if let Some(scope) = scope {
            ns.leave(scope);
            continue;
        }
        let scope = ns.enter(element);
        if (!revisions_only || ns.w_local(element).is_some_and(is_revision))
            && let Some(id) = word_ids(element, &ns).find(|id| mapped.contains(id))
        {
            return Err(SessionSaveError::Write(format!(
                "mapped revision id {id} already exists in the source document"
            )));
        }
        pending.push((element, Some(scope)));
        pending.extend(
            element
                .children
                .iter()
                .rev()
                .filter_map(|child| match child {
                    XmlNode::Element(child) => Some((child, None)),
                    _ => None,
                }),
        );
    }
    Ok(())
}

fn save_determinism(
    source: &SourceIndex,
    options: &SessionSaveOptions,
    unchanged: bool,
) -> SerializerDeterminism {
    SerializerDeterminism {
        seed: options.seed.clone().unwrap_or_else(|| {
            if unchanged {
                source.package_digest().to_owned()
            } else {
                crate::seed::package_digest(&source.bytes())
            }
        }),
        now: options.now.clone(),
    }
}

fn core_properties_index(parts: &[(String, Vec<u8>)]) -> Result<usize, Unsupported> {
    parts
        .iter()
        .position(|(name, _)| name == CORE_PROPERTIES_PART)
        .ok_or(Unsupported::PackageMetadata)
}

fn parse_core_properties(core: &[u8]) -> Result<XmlDocument, Unsupported> {
    let limits = ParseLimits::default();
    let document = parse_xml(core, CORE_PROPERTIES_PART, &mut ParseBudget::new(&limits))
        .map_err(|_| Unsupported::PackageMetadata)?;
    if document.roots.len() != 1 {
        return Err(Unsupported::PackageMetadata);
    }
    Ok(document)
}

fn core_stamp_source<'a>(
    core: &'a [u8],
    options: &SessionSaveOptions,
) -> Result<&'a str, Unsupported> {
    let xml = std::str::from_utf8(core).map_err(|_| Unsupported::PackageMetadata)?;
    let document = parse_core_properties(core)?;
    let root = document.root().ok_or(Unsupported::PackageMetadata)?;
    let closing = "</cp:coreProperties>";
    if root.name != "cp:coreProperties"
        || root.attribute_any(&["xmlns:cp"]) != Some(CORE_PROPERTIES_NS)
        || !element_span(xml, &[]).is_some_and(|span| xml[span].ends_with(closing))
        || xml.matches(closing).count() != 1
        || (options.update_modified_date
            && (root.attribute_any(&["xmlns:dcterms"]) != Some(DCTERMS_NS)
                || root.attribute_any(&["xmlns:xsi"]) != Some(XSI_NS)))
    {
        return Err(Unsupported::PackageMetadata);
    }
    for (name, local, requested) in [
        ("dcterms:modified", "modified", options.update_modified_date),
        (
            "cp:lastModifiedBy",
            "lastModifiedBy",
            options.modified_by.is_some(),
        ),
    ] {
        if requested {
            let direct = root.children_by_local_name(local).count();
            if direct > 1 || xml.matches(&format!("<{name}")).count() != direct {
                return Err(Unsupported::PackageMetadata);
            }
        }
    }
    Ok(xml)
}

fn verify_core_stamp(core: &[u8], options: &SessionSaveOptions) -> Result<(), Unsupported> {
    let document = parse_core_properties(core)?;
    let root = document.root().ok_or(Unsupported::PackageMetadata)?;
    for (name, value) in [
        (
            "dcterms:modified",
            options.update_modified_date.then_some(options.now.as_str()),
        ),
        ("cp:lastModifiedBy", options.modified_by.as_deref()),
    ] {
        let Some(value) = value else { continue };
        let mut children = root.child_elements().filter(|child| child.name == name);
        if !children.next().is_some_and(|child| {
            child.child_elements().next().is_none()
                && child.text_content() == value
                && (name != "dcterms:modified"
                    || child.attribute_any(&["xsi:type"]) == Some("dcterms:W3CDTF"))
        }) || children.next().is_some()
        {
            return Err(Unsupported::PackageMetadata);
        }
    }
    Ok(())
}

fn validate_core_stamp(
    source: &SourceIndex,
    options: &SessionSaveOptions,
) -> Result<(), SessionSaveError> {
    if options.update_modified_date || options.modified_by.is_some() {
        let parts = ooxml_opc::unzip_parts_where(
            &source.bytes(),
            ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES,
            |part| part == CORE_PROPERTIES_PART,
        )
        .map_err(SessionSaveError::Write)?;
        let core = &parts[core_properties_index(&parts)?].1;
        core_stamp_source(core, options)?;
    }
    Ok(())
}

/// The core properties part of `parts` stamped as `options` ask, verified to be well formed and
/// to hold the stamp.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub fn stamp_core_properties(
    parts: &[(String, Vec<u8>)],
    options: &SessionSaveOptions,
    limits: &ParseLimits,
) -> Result<(String, Vec<u8>), SessionSaveError> {
    let core = &parts[core_properties_index(parts)?].1;
    let stamped = update_core_properties(
        core_stamp_source(core, options)?,
        options.update_modified_date,
        options.modified_by.as_deref(),
        &options.now,
    )
    .into_bytes();
    verify_xml(CORE_PROPERTIES_PART, &stamped, limits)?;
    verify_core_stamp(&stamped, options)?;
    Ok((CORE_PROPERTIES_PART.to_owned(), stamped))
}

fn stamped_write(
    source: PackageBytes,
    options: &SessionSaveOptions,
    limits: &ParseLimits,
) -> Result<CheckedWrite, SessionSaveError> {
    let mut parts = ooxml_opc::unzip_parts(&source).map_err(SessionSaveError::Write)?;
    let stamped = stamp_core_properties(&parts, options, limits)?;
    let mut report = SessionSaveReport::default();
    let changed = !parts.contains(&stamped);
    if changed {
        report.changed_parts = overlay(&mut parts, vec![stamped])?;
    }
    Ok(CheckedWrite {
        source,
        parts: changed.then_some(parts),
        report,
        numbered: None,
        revision_ids: BTreeMap::new(),
    })
}

fn verify_xml(part: &str, bytes: &[u8], limits: &ParseLimits) -> Result<(), SessionSaveError> {
    check_written_xml(part, bytes, limits).map_err(|error| invalid_xml(part, &error))
}

fn invalid_xml(part: &str, error: &docx_parse::ParseError) -> SessionSaveError {
    SessionSaveError::InvalidXml {
        part: part.to_owned(),
        reason: error.to_string(),
    }
}

fn holds_xml(part: &str, bytes: &[u8]) -> bool {
    let name = part.to_ascii_lowercase();
    name.ends_with(".xml") || name.ends_with(".rels") || bytes.trim_ascii_start().starts_with(b"<")
}

/// `parts` to compare a save with, copied without media when the save takes them over.
fn markup_parts<'a>(parts: &Cow<'a, [(String, Vec<u8>)]>) -> Cow<'a, [(String, Vec<u8>)]> {
    match parts {
        Cow::Borrowed(parts) => Cow::Borrowed(parts),
        Cow::Owned(parts) => parts
            .iter()
            .filter(|(part, bytes)| holds_xml(part, bytes))
            .cloned()
            .collect(),
    }
}

/// Refuses a write whose relationships lose or retarget a source one, or add one to a part the
/// saved package lacks, and one adding a part without a content type.
fn refuse_lost_links(
    source: &[(String, Vec<u8>)],
    written: &Parts,
    limits: &ParseLimits,
) -> Result<(), SessionSaveError> {
    let holds = |path: &str| {
        let named = |(part, _): &&(String, Vec<u8>)| part.eq_ignore_ascii_case(path);
        source.iter().chain(written).find(named).is_some()
    };
    let write = |error: docx_parse::ParseError| SessionSaveError::Write(error.to_string());
    for (part, bytes) in written {
        let before = source.iter().find(|(path, _)| path == part);
        if before.is_none() {
            let types = written
                .iter()
                .chain(source)
                .find(|(path, _)| path == CONTENT_TYPES_PART)
                .cloned();
            let typed = ooxml_opc::parse_content_types(types.as_slice())
                .is_ok_and(|types| types.content_type_for(part).is_some());
            if !typed {
                return Err(Unsupported::Part { part: part.clone() }.into());
            }
        }
        let Some(owner) = relationship_owner(part) else {
            continue;
        };
        let read = |bytes: &[u8]| {
            parse_relationships(bytes, part, &mut ParseBudget::new(limits)).map_err(write)
        };
        let before = before.map(|(_, bytes)| read(bytes)).transpose()?;
        let after = read(bytes)?;
        let kept = before
            .iter()
            .flatten()
            .all(|(id, link)| after.get(id) == Some(link));
        let mut added = after
            .iter()
            .filter(|(id, _)| before.as_ref().is_none_or(|links| !links.contains_key(*id)));
        let resolves = added.all(
            |(_, link)| match resolve_relationship_target(&owner, link) {
                Ok(RelationshipTarget::Internal(target)) => holds(&target),
                Ok(RelationshipTarget::External(_)) => true,
                Err(_) => false,
            },
        );
        if !kept || !resolves {
            return Err(Unsupported::Part { part: part.clone() }.into());
        }
    }
    Ok(())
}

/// The part whose relationships `part` holds.
fn relationship_owner(part: &str) -> Option<String> {
    let owner = part.strip_suffix(".rels")?;
    let (directory, name) = owner.rsplit_once('/').unwrap_or(("", owner));
    let directory = directory.strip_suffix("_rels")?;
    Some(format!("{directory}{name}"))
}

/// Refuses a write that kept or dropped something the session did not ask it to, or that fell
/// back to serializing a story part whole, unless `whole_body` accepts that for the body.
fn refuse_losses(
    report: &S13SaveReport,
    whole: &[String],
    body: Option<&str>,
    whole_body: WholeBody,
) -> Result<(), Unsupported> {
    let is_body = |part: &str| body == Some(part);
    let kept = report.kept_paragraphs.iter().map(|kept| &kept.part);
    let dropped = report
        .structure_dropped
        .iter()
        .map(|dropped| &dropped.part)
        .filter(|part| whole_body != WholeBody::Reported || !is_body(part));
    let whole = whole
        .iter()
        .filter(|part| whole_body == WholeBody::Refused || !is_body(part));
    let lost = report
        .kept_unchanged
        .keys()
        .chain(kept)
        .chain(dropped)
        .chain(whole)
        .next();
    match lost.cloned() {
        None => Ok(()),
        Some(part) if body == Some(part.as_str()) => Err(Unsupported::WholePart { part }),
        Some(part) => Err(Unsupported::Part { part }),
    }
}

/// Lays `written` over `parts` and returns its paths, sorted; refuses a package the container
/// writer would.
fn overlay(parts: &mut Parts, written: Parts) -> Result<Vec<String>, SessionSaveError> {
    let mut paths = BTreeSet::new();
    for (path, bytes) in written {
        paths.insert(path.clone());
        match parts.iter_mut().find(|(part, _)| *part == path) {
            Some((_, part)) => *part = bytes,
            None => parts.push((path, bytes)),
        }
    }
    ooxml_opc::validate_parts(parts).map_err(SessionSaveError::Write)?;
    Ok(paths.into_iter().collect())
}

/// The container of `parts`, read back to hold exactly them.
fn assemble(parts: &Parts, source: &[u8]) -> Result<Vec<u8>, SessionSaveError> {
    let bytes =
        ooxml_opc::rezip_parts_preserving(parts, source).map_err(SessionSaveError::Write)?;
    if ooxml_opc::unzip_parts(&bytes).map_err(SessionSaveError::Write)? != *parts {
        return Err(SessionSaveError::Write(
            "the saved package does not hold the parts it was written from".to_owned(),
        ));
    }
    Ok(bytes)
}

fn part_bytes<'a>(parts: &'a [(String, Vec<u8>)], path: &str) -> Option<&'a [u8]> {
    let (_, bytes) = parts.iter().find(|(part, _)| part == path)?;
    Some(bytes)
}

/// Refuses text the edits of `part` typed that XML forbids.
fn check_typed_characters(part: &SplicedPart) -> Result<(), SessionSaveError> {
    for inserted in part
        .paragraph_patches
        .iter()
        .flat_map(|patch| &patch.text_edits)
        .flat_map(|edit| &edit.insert)
    {
        check_xml_characters(&part.part, &inserted.text)
            .map_err(|error| invalid_xml(&part.part, &error))?;
    }
    Ok(())
}

/// The paragraphs of a part a save writes from the projection rather than as source bytes.
#[derive(Default)]
pub(super) struct WrittenParagraphs {
    spliced: bool,
    seeded: BTreeMap<String, u32>,
    changed: BTreeSet<String>,
    property_children: BTreeMap<u32, u32>,
    plain_text: BTreeMap<String, (u32, bool)>,
    inserted: Vec<SpliceAnchor>,
    removed: BTreeSet<u32>,
    /// Whether any of these is in a table cell or content control.
    nested: bool,
    /// How many of the inserted ones are.
    nested_inserted: usize,
    /// The changed ones there that keep their one source run, retyped.
    retained: BTreeSet<String>,
}

impl WrittenParagraphs {
    fn any(&self) -> bool {
        !self.changed.is_empty() || !self.inserted.is_empty() || !self.removed.is_empty()
    }

    fn writes(&self, key: &str) -> bool {
        self.changed.contains(key) || (self.spliced && !self.seeded.contains_key(key))
    }

    /// The source paragraphs written or removed, `Equal`, and those an insertion lands right
    /// before, `Less`, or after, `Greater`.
    pub(super) fn edits(
        &self,
        changed: impl IntoIterator<Item = u32>,
    ) -> BTreeSet<(u32, std::cmp::Ordering)> {
        let mut edits: BTreeSet<_> = changed
            .into_iter()
            .chain(self.removed.iter().copied())
            .map(|ordinal| (ordinal, Equal))
            .collect();
        edits.extend(self.inserted.iter().map(|anchor| {
            let (ordinal, after) = anchor.position();
            (ordinal, if after { Greater } else { Less })
        }));
        edits
    }
}

/// The whole body write betteroffice-docx accepts: a reported loss only from edits to plain
/// top-level paragraphs of `source`.
fn accepted_whole_body(written: &WrittenParagraphs, source: &[BlockContent]) -> WholeBody {
    let plain: BTreeSet<u32> = source
        .iter()
        .filter_map(|block| match block {
            BlockContent::Paragraph(paragraph) if paragraph.section_properties.is_none() => {
                paragraph.source_ordinal
            }
            _ => None,
        })
        .collect();
    if written
        .changed
        .iter()
        .all(|key| plain.contains(&written.seeded[key]))
    {
        WholeBody::Reported
    } else {
        WholeBody::Lossless
    }
}

/// Whether a save writes plain text edits in table cells, content controls and section ends.
fn retains_plain_text_edits(options: &SessionSaveOptions) -> bool {
    options.seed.is_none() && options.source_paragraphs.is_none() && options.revision_ids.is_empty()
}

fn written_body_paragraphs(
    plan: &ParagraphSavePlan,
    body_part: &str,
    retain_plain_text_edits: bool,
) -> Result<WrittenParagraphs, Unsupported> {
    if let Some(part) = plan.whole_parts.first() {
        return Err(if part.part == body_part {
            Unsupported::WholePart {
                part: part.part.clone(),
            }
        } else {
            Unsupported::Part {
                part: part.part.clone(),
            }
        });
    }
    let spliced: BTreeSet<&str> = plan
        .spliced_parts
        .iter()
        .map(|part| part.part.as_str())
        .collect();
    if let Some((part, _)) = plan
        .touched_parts
        .iter()
        .find(|(part, _)| !spliced.contains(part.as_str()))
    {
        return Err(if part == body_part {
            Unsupported::WholePart { part: part.clone() }
        } else {
            Unsupported::Part { part: part.clone() }
        });
    }
    let mut written = WrittenParagraphs::default();
    let mut planned = plan.patched_parts.iter().any(|(part, _)| part == body_part);
    for part in plan
        .spliced_parts
        .iter()
        .filter(|part| part.part == body_part)
    {
        planned = true;
        written.spliced = true;
        if !part.section_only.is_empty() {
            return Err(Unsupported::Sections);
        }
        if !part.table_patches.is_empty() {
            return Err(Unsupported::NestedParagraph);
        }
        let changed: BTreeSet<u32> = part.changed.iter().copied().collect();
        if retain_plain_text_edits {
            for patch in &part.paragraph_patches {
                let attrs = patch.seed.units.first().and_then(|unit| match unit {
                    UnitV1::Text { attrs, .. } => Some(attrs),
                    UnitV1::Atom { .. } => None,
                });
                let mut inherited = false;
                if patch.run_edits.is_empty()
                    && patch.para_deltas.is_empty()
                    && !patch.text_edits.is_empty()
                    && (patch.seed.units.len() <= 1)
                    && (patch.seed.units.is_empty() || attrs.is_some())
                    && patch
                        .text_edits
                        .iter()
                        .flat_map(|edit| &edit.insert)
                        .all(|text| {
                            attrs.map_or_else(
                                || {
                                    inherited |= !text.attrs.is_empty();
                                    text.attrs.is_empty()
                                        || typed_as_inherited(
                                            text,
                                            patch.seed.properties.get("defaultTextFormatting"),
                                        )
                                },
                                |attrs| attrs == &text.attrs,
                            )
                        })
                {
                    written
                        .plain_text
                        .insert(patch.session_key.clone(), (patch.ordinal, inherited));
                }
            }
        }
        for (ordinal, key) in &part.paragraphs {
            written.seeded.insert(key.clone(), *ordinal);
            if changed.contains(ordinal) {
                written.changed.insert(key.clone());
            }
        }
        written.inserted.extend(&part.inserted);
        written.removed.extend(&part.removed);
    }
    if !planned {
        return Err(Unsupported::WholePart {
            part: body_part.to_owned(),
        });
    }
    Ok(written)
}

/// Whether typed text carries exactly the formatting it inherits, ignoring a complex-script twin
/// that only the style sets: neither the text nor its paragraph mark names it.
fn typed_as_inherited(text: &InsertedTextV1, mark: Option<&serde_json::Value>) -> bool {
    if let Some(mark) = mark.and_then(serde_json::Value::as_object)
        && mark.keys().any(|key| !text.attrs.contains_key(key))
    {
        return false;
    }
    let inherited = |key: &String| {
        matches!(key.as_str(), "boldCs" | "italicCs") && !text.attrs.contains_key(key)
    };
    text.inherit.keys().filter(|key| !inherited(key)).count() == text.attrs.len()
        && text
            .attrs
            .iter()
            .all(|(key, value)| text.inherit.get(key) == Some(value))
}

fn bookmark_plan(plan: &ParagraphSavePlan, body: &str, ordinal: u32, key: &str) -> bool {
    let [(path, touched)] = plan.touched_parts.as_slice() else {
        return false;
    };
    if path != body
        || touched.as_slice() != [ordinal]
        || !plan.assignments.is_empty()
        || !plan.whole_parts.is_empty()
        || !plan.section_spliced_parts.is_empty()
        || plan.patched_parts.iter().any(|(_, ids)| !ids.is_empty())
    {
        return false;
    }
    let Some(part) = plan.spliced_parts.iter().find(|part| part.part == body) else {
        return false;
    };
    if part.changed != [ordinal]
        || !part.inserted.is_empty()
        || !part.removed.is_empty()
        || !part.section_only.is_empty()
        || !part.format_only.is_empty()
        || !part.table_patches.is_empty()
    {
        return false;
    }
    match (
        part.paragraph_patches.as_slice(),
        part.legacy_paragraphs.as_slice(),
    ) {
        ([patch], []) => {
            patch.ordinal == ordinal
                && patch.session_key == key
                && patch.run_edits.is_empty()
                && patch.para_deltas.is_empty()
                && patch.text_edits.len() == 1
        }
        ([], [marker]) => {
            marker.ordinal == ordinal
                && marker.code == PatchErrorCode::UnsupportedStructure
                && marker.detail == "marker: mutation or touch"
        }
        _ => false,
    }
}

fn bookmark_allocation<'a>(
    identities: &'a ParagraphIdentities,
    key: &str,
) -> Option<Option<&'a str>> {
    let mut allocated = None;
    for identity in &identities.paragraphs {
        if matches!(identity.id_origin, None | Some(ParagraphIdOrigin::Source)) {
            continue;
        }
        if allocated.is_some()
            || identity.id_origin != Some(ParagraphIdOrigin::Persisted)
            || !matches!(&identity.paragraph, ParagraphRef::Session { story, para_id }
                if story == BODY_STORY && para_id == key)
        {
            return None;
        }
        allocated = Some(identity.ooxml_para_id.as_deref()?);
    }
    Some(allocated)
}

fn source_paragraph(blocks: &[BlockContent], ordinal: u32) -> Option<&Arc<Paragraph>> {
    blocks.iter().find_map(|block| match block {
        BlockContent::Paragraph(p) if p.source_ordinal == Some(ordinal) => Some(p),
        _ => None,
    })
}

fn paragraph_span(xml: &str, ordinal: u32) -> Option<std::ops::Range<usize>> {
    let start = paragraph_occurrences(xml)?.get(ordinal as usize)?.tag.start;
    Some(start..start + element_span(&xml[start..], &[])?.end)
}

fn bookmark_text_span(paragraph: &str, path: [u32; 2]) -> Option<std::ops::Range<usize>> {
    let target = element_span(paragraph, &path)?;
    let element = paragraph.get(target.clone())?;
    let mut quote = None;
    let from = element.find(|ch| match quote {
        Some(open) if ch == open => {
            quote = None;
            false
        }
        None if matches!(ch, '\'' | '"') => {
            quote = Some(ch);
            false
        }
        _ => quote.is_none() && ch == '>',
    })? + 1;
    let to = element.rfind("</w:t")?;
    if element.get(from..to)?.contains('<') {
        return None;
    }
    Some(target.start + from..target.start + to)
}

impl EditingDoc {
    fn save_bookmark(
        &self,
        source: &SourceIndex,
        check: PartCheck,
        retained: &Paragraph,
        key: &str,
        allocated: Option<&str>,
    ) -> Option<WrittenSave> {
        let part = check.part.as_str();
        let ordinal = retained.source_ordinal?;
        let mut parts = ooxml_opc::unzip_parts(&source.bytes()).ok()?;
        let (_, body) = parts.iter_mut().find(|(path, _)| path == part)?;
        let xml = std::str::from_utf8(body).ok()?;
        let mut budget = ParseBudget::new(&source.parse_limits);
        budget.record_source_ordinals();
        let root = parse_source_part(body, part, &mut budget).ok()??;
        let paragraph = root
            .child("w", "body")?
            .children_named("w", "p")
            .find(|p| p.paragraph_ordinal == Some(ordinal))?;
        let nodes: Vec<_> = paragraph.child_elements().collect();
        let props = usize::from(nodes.first()?.name == "w:pPr");
        let (start, rest) = nodes[props..].split_first()?;
        let collapsed = rest.first()?.name == "w:bookmarkEnd";
        let (end, runs) = if collapsed {
            rest.split_first()?
        } else {
            rest.split_last()?
        };
        let id = start.attributes.get("w:id")?;
        if start.name != "w:bookmarkStart"
            || end.name != "w:bookmarkEnd"
            || start.attributes.len() != 2
            || end.attributes.len() != 1
            || start.attributes.get("w:name")?.is_empty()
            || end.attributes.get("w:id")? != id
            || id.parse::<i32>().ok()?.to_string() != *id
            || id.starts_with('-')
            || !start.children.is_empty()
            || !end.children.is_empty()
        {
            return None;
        }
        let [first, tail @ ..] = runs else {
            return None;
        };
        let (index, target, suffix) = bookmark_run(first, collapsed)?;
        let trailing = match (tail, suffix) {
            ([], None) => String::new(),
            ([], Some(after_break)) => format!("\n{}", after_break.text_content()),
            ([second], None) if !collapsed => bookmark_run(second, false)?.1.text_content(),
            _ => return None,
        };
        let initial = target.text_content();
        let old = format!("{initial}{trailing}");
        if get_paragraph_text(retained) != old {
            return None;
        }
        let live = self.paragraph_segments(BODY_STORY, key).ok()??;
        let (text, at) = self.bookmark_edit(source, key, &old, &live, collapsed)?;
        if !trailing.is_empty() && (at == 0 || at >= utf16_len(&initial)) {
            return None;
        }
        let new = text.strip_suffix(&trailing)?;
        if (new.starts_with(' ') || new.ends_with(' ') || new.contains("  "))
            && target.attributes.get("xml:space").map(String::as_str) != Some("preserve")
        {
            return None;
        }
        if new.chars().any(
            |ch| matches!(ch, '\0'..='\u{1f}' | '\u{f000}'..='\u{f8ff}' | '\u{fffe}' | '\u{ffff}'),
        ) {
            return None;
        }
        if !new.is_empty() {
            let attrs = runs::attributes(&live.first()?.attributes).ok()?;
            if !matches!(
                runs::run_content(new, &runs::direct(&attrs)).as_slice(),
                [RunContent::Text { text, .. }] if text == new
            ) {
                return None;
            }
        }
        let span = paragraph_span(xml, ordinal)?;
        let path = [props as u32 + 1 + u32::from(collapsed), index];
        let range = bookmark_text_span(xml.get(span.clone())?, path)?;
        let mut edited = xml.to_owned();
        edited.replace_range(
            span.start + range.start..span.start + range.end,
            &docx_parse::serializer::escape_xml(new),
        );
        if let Some(id) = allocated {
            if retained.para_id.is_some() {
                return None;
            }
            let ids = BTreeMap::from([(ordinal, id.to_owned())]);
            edited = patch_paragraph_ids(&edited, &ids, true)?;
        }
        let changed = paragraph_span(&edited, ordinal)?;
        if xml[..span.start] != edited[..changed.start]
            || xml[span.end..] != edited[changed.end..]
            || edited == xml
        {
            return None;
        }
        check
            .verify(Some((body, edited.as_bytes())), &S13SaveReport::default())
            .ok()?;
        verify_xml(part, edited.as_bytes(), &source.parse_limits).ok()?;
        let part = part.to_owned();
        let written = vec![(part.clone(), edited.into_bytes())];
        let changed_parts = overlay(&mut parts, written).ok()?;
        let blocks = read_written_body(&parts, &source.parse_limits)?;
        let paragraph = source_paragraph(&blocks, ordinal)?;
        let offsets = paragraph.content.iter().filter_map(|item| match item {
            ParagraphContent::Inline(InlineNode::BookmarkStart(mark)) => {
                Some((true, mark.position.as_ref().and_then(|pos| pos.offset)))
            }
            ParagraphContent::Inline(InlineNode::BookmarkEnd(mark)) => {
                Some((false, mark.position.as_ref().and_then(|pos| pos.offset)))
            }
            _ => None,
        });
        let end = if collapsed { 0 } else { utf16_len(&text) };
        if paragraph.para_id.as_deref() != allocated.or(retained.para_id.as_deref())
            || get_paragraph_text(paragraph) != text
            || !offsets.eq([(true, Some(0.0)), (false, Some(f64::from(end)))])
        {
            return None;
        }
        let fresh = reopen_with(source, &parts, &part, paragraph)?;
        self.verify_bookmark_segments(&fresh, key, allocated, new)?;
        let patched = Some(Arc::clone(paragraph));
        Some(WrittenSave {
            parts,
            report: SessionSaveReport {
                changed_parts,
                ..Default::default()
            },
            patched,
            comment_ids: WrittenCommentIds::default(),
            stories: WrittenStories::default(),
            definitions: Definitions::unchanged(self.projected_source()?),
        })
    }

    fn verify_bookmark_segments(
        &self,
        fresh: &EditingDoc,
        key: &str,
        allocated: Option<&str>,
        new: &str,
    ) -> Option<()> {
        let mut expected = self.story_segments(BODY_STORY).ok()?;
        let props = expected
            .iter_mut()
            .find_map(|segment| match &mut segment.content {
                SegmentContent::Pilcrow(props) if props.para_id == key => Some(props),
                _ => None,
            })?;
        if let Some(id) = allocated {
            props.para_id = id.to_owned();
        }
        if let Some(yrs::Any::Array(runs)) = props.values.get_mut("_originalRunBoundaries") {
            let yrs::Any::Map(first) = Arc::make_mut(runs).first_mut()? else {
                return None;
            };
            let first = Arc::make_mut(first);
            first.insert("text".to_owned(), yrs::Any::String(Arc::from(new)));
            if new.is_empty() {
                first.remove("marksKey");
            }
        }
        if fresh.story_segments(BODY_STORY).ok()? != expected {
            return None;
        }
        let stories = |doc: &EditingDoc| {
            let txn = doc.yrs_doc().transact();
            let stories = txn.get_map(crate::STORIES)?;
            Some(
                crate::live_stories(&stories, &txn)
                    .map(|(id, _)| id.to_owned())
                    .collect::<BTreeSet<_>>(),
            )
        };
        let ids = stories(self)?;
        if ids != stories(fresh)? {
            return None;
        }
        for id in ids {
            if self.story_paragraph_ids(&id).ok()? != fresh.story_paragraph_ids(&id).ok()?
                || (id != BODY_STORY
                    && self.story_segments(&id).ok()? != fresh.story_segments(&id).ok()?)
            {
                return None;
            }
        }
        Some(())
    }

    fn bookmark_edit(
        &self,
        source: &SourceIndex,
        key: &str,
        old: &str,
        live: &[crate::StorySegment],
        collapsed: bool,
    ) -> Option<(String, u32)> {
        let mut text = String::new();
        for segment in live {
            match &segment.content {
                SegmentContent::Text(value) => text.push_str(value),
                SegmentContent::OtherEmbed { kind, .. } if kind == "break" => text.push('\n'),
                SegmentContent::Pilcrow(_) => {}
                _ => return None,
            }
        }
        let width = utf16_len(old);
        let length = utf16_len(&text);
        let at = self.bookmark_insert_offset(key, width, length)?;
        let seeded = EditingDoc::new(1);
        crate::seed::seed_stories_with_limits(&seeded, &source.bytes(), &source.parse_limits)
            .ok()?;
        let mut expected = seeded.paragraph_segments(BODY_STORY, key).ok()??;
        if text.is_empty() {
            if !matches!(&expected.first()?.content, SegmentContent::Text(value) if value == old) {
                return None;
            }
            expected.remove(0);
        } else {
            let from = crate::segments::utf16_byte_offset(old, at)?;
            let to = crate::segments::utf16_byte_offset(&text, at + (length - width))?;
            let SegmentContent::Text(first) = &mut expected.first_mut()?.content else {
                return None;
            };
            first.get(..from)?;
            first.insert_str(from, text.get(from..to)?);
        }
        let SegmentContent::Pilcrow(props) = &mut expected.last_mut()?.content else {
            return None;
        };
        let yrs::Any::Array(markers) = props.values.get_mut("bookmarks")? else {
            return None;
        };
        let [_, yrs::Any::Map(end)] = Arc::make_mut(markers) else {
            return None;
        };
        let end_offset = if collapsed { 0 } else { length };
        Arc::make_mut(end).insert("offset".to_owned(), yrs::Any::from(end_offset));
        (expected == live).then_some((text, at))
    }

    fn bookmark_insert_offset(&self, key: &str, width: u32, length: u32) -> Option<u32> {
        let txn = self.yrs_doc().transact();
        let story = crate::story_text(&txn, BODY_STORY)?;
        let bounds = crate::op::para_bounds(&story, &txn)
            .into_iter()
            .find(|bounds| bounds.para_id == key)?;
        let metadata = self.source_metadata()?;
        if width == 0
            || bounds.len() != length
            || !metadata.is_seeded_paragraph(&txn, &story, BODY_STORY, bounds.pilcrow)
        {
            return None;
        }
        let position =
            crate::sticky_positions::sticky_index(&story, &txn, bounds.pilcrow, yrs::Assoc::After)?;
        let mark = position.id()?;
        let (clock, _) = metadata.seed_identity(BODY_STORY)?;
        let first = clock.checked_add(bounds.start)?;
        if first.checked_add(width)? != mark.clock {
            return None;
        }
        if length == 0 {
            return Some(0);
        }
        if length <= width {
            return None;
        }
        let snapshot = txn.snapshot();
        if snapshot
            .delete_set
            .get(&mark.client)
            .is_some_and(|deleted| {
                deleted
                    .ranges()
                    .any(|range| range.start < mark.clock && first < range.end)
            })
        {
            return None;
        }
        let shift = |offset: u32| {
            let id = yrs::ID::new(mark.client, first + offset);
            let sticky = yrs::StickyIndex::from_id(id, yrs::Assoc::After);
            sticky
                .get_offset(&txn)?
                .index
                .checked_sub(bounds.start + offset)
        };
        let (mut low, mut high) = (0, width);
        while low < high {
            let mid = low + (high - low) / 2;
            if shift(mid)? == 0 {
                low = mid + 1;
            } else {
                high = mid;
            }
        }
        (low < width && shift(low)? == length - width).then_some(low)
    }
}

/// A fresh session over `parts`, which differ from the source package only in `written`, a
/// top-level paragraph of the body part at `part`.
fn reopen_with(
    source: &SourceIndex,
    parts: &Parts,
    part: &str,
    written: &Arc<Paragraph>,
) -> Option<EditingDoc> {
    let bytes = source.bytes();
    let (_, body) = parts.iter().find(|(path, _)| path == part)?;
    let digest = crate::seed::package_digest(body);
    let limits = &source.parse_limits;
    let (mut envelope, mut parsed, media, depth) =
        crate::seed::parse_docx_package_with_depth(bytes.clone(), digest.clone(), limits).ok()?;
    let slot = envelope
        .document
        .package
        .document
        .content
        .iter_mut()
        .find_map(|block| match block {
            BlockContent::Paragraph(p) if p.source_ordinal == written.source_ordinal => Some(p),
            _ => None,
        })?;
    *slot = Arc::clone(written);
    parsed.iter_mut().find(|(path, _)| path == part)?.1 = body.clone();
    let fresh = EditingDoc::new(1);
    docx_parse::nesting::with_nesting_stack(depth, || {
        crate::seed::seed_parsed_docx(
            &fresh,
            envelope,
            parsed,
            bytes,
            digest,
            crate::seed::SeedMedia::DataUrls {
                table: &media,
                layout_tokens: false,
            },
            depth,
            limits,
        )
    })
    .ok()?;
    fresh.install_media(media);
    Some(fresh)
}

fn bookmark_run(
    run: &XmlElement,
    collapsed: bool,
) -> Option<(u32, &XmlElement, Option<&XmlElement>)> {
    let children: Vec<_> = run.child_elements().collect();
    let index = usize::from(children.first()?.name == "w:rPr");
    let (text, tail) = children[index..].split_first()?;
    let plain = |node: &XmlElement| {
        node.name == "w:t"
            && !node.children.is_empty()
            && node
                .children
                .iter()
                .all(|node| matches!(node, XmlNode::Text(_)))
    };
    if run.name != "w:r" || !plain(text) {
        return None;
    }
    let suffix = match tail {
        [] => None,
        [br, suffix]
            if collapsed
                && br.name == "w:br"
                && br.attributes.is_empty()
                && br.children.is_empty()
                && plain(suffix) =>
        {
            Some(*suffix)
        }
        _ => return None,
    };
    Some((index as u32, *text, suffix))
}

fn refuse_deferrals(
    output: &ProjectionOutput,
    story: &str,
    keys: &[String],
    written: &WrittenParagraphs,
    selective: bool,
    comments: Option<&CommentCheck>,
) -> Result<(), Unsupported> {
    let comments_written = comments.is_some_and(CommentCheck::is_written);
    for deferral in &output.deferred {
        if deferral.story_id != story {
            continue;
        }
        if selective && !deferral.block && SOURCE_CONTAINER_KINDS.contains(&deferral.kind.as_str())
        {
            return Err(Unsupported::Story {
                family: deferral.family,
                kind: deferral.kind.clone(),
            });
        }
        match deferral.paragraph {
            None if STORY_DEFERRALS_KEPT.contains(&deferral.kind.as_str()) => {}
            None if comments.is_some() && deferral.kind == "commentRanges" => {}
            None => {
                return Err(Unsupported::Story {
                    family: deferral.family,
                    kind: deferral.kind.clone(),
                });
            }
            Some(_) if deferral.block => {}
            Some(_)
                if comments_written
                    && matches!(
                        deferral.kind.as_str(),
                        "commentRanges" | "unsourcedCommentReference"
                    ) => {}
            Some(_) if selective && deferral.kind == "sectionRanges" => {}
            Some(_)
                if deferral.family == ProjectionFamily::Fields
                    && RETAINED_SOURCE_KINDS.contains(&deferral.kind.as_str()) => {}
            Some(paragraph) => {
                let Some(key) = keys.get(paragraph) else {
                    continue;
                };
                if written.writes(key) {
                    if deferral.kind == "sectionRanges" && written.plain_text.contains_key(key) {
                        continue;
                    }
                    return Err(if deferral.kind == "sectionRanges" {
                        Unsupported::Sections
                    } else {
                        Unsupported::Paragraph {
                            family: deferral.family,
                            kind: deferral.kind.clone(),
                            paragraph,
                        }
                    });
                }
            }
        }
    }
    Ok(())
}

fn refuse_spanning_fields(
    content: &[BlockContent],
    keys: &[String],
    written: &WrittenParagraphs,
) -> Result<(), Unsupported> {
    let paragraphs = content.iter().filter_map(|block| match block {
        BlockContent::Paragraph(paragraph) => Some(paragraph),
        _ => None,
    });
    for (paragraph_index, (paragraph, key)) in paragraphs.zip(keys).enumerate() {
        if written.writes(key) && paragraph.content.iter().any(holds_spanning_field) {
            return Err(Unsupported::Paragraph {
                family: ProjectionFamily::Fields,
                kind: "spanningField".to_owned(),
                paragraph: paragraph_index,
            });
        }
    }
    Ok(())
}

fn holds_spanning_field(content: &ParagraphContent) -> bool {
    let loose = |node: &InlineNode| match node {
        InlineNode::Run(run) => run.content.iter().any(|content| {
            matches!(
                content,
                RunContent::FieldChar { .. } | RunContent::InstrText { .. }
            )
        }),
        InlineNode::ComplexField(field) => [&field.structured_code, &field.structured_result]
            .into_iter()
            .flatten()
            .any(|content| content.block_count.is_some()),
        _ => false,
    };
    match content {
        ParagraphContent::Inline(node) => loose(node),
        ParagraphContent::Tracked(change) => change.content.iter().any(loose),
        _ => false,
    }
}

fn refuse_written_source_fields(
    source: &SourceIndex,
    part: &str,
    written: &WrittenParagraphs,
    keys: &[String],
    changed: impl Iterator<Item = u32>,
    rewrites_paragraph_properties: bool,
) -> Result<(), SessionSaveError> {
    let changed: BTreeSet<u32> = changed.collect();
    if changed.is_empty() && written.removed.is_empty() && written.inserted.is_empty() {
        return Ok(());
    }
    let xml = read_source_part(&source.bytes(), part).map_err(SessionSaveError::Write)?;
    let spanning = memchr::memmem::find(&xml, b"<w:fldChar").is_some();
    let marked = rewrites_paragraph_properties
        && !changed.is_empty()
        && memchr::memmem::find(&xml, b"rPrChange").is_some();
    if spanning || marked {
        let mut budget = ParseBudget::new(&source.parse_limits);
        budget.record_source_ordinals();
        if let Some(body) = parse_source_part(&xml, part, &mut budget)
            .map_err(|error| SessionSaveError::Write(error.to_string()))?
        {
            if spanning {
                refuse_source_spanning_fields(written, &body, keys, changed.iter().copied())?;
            }
            if marked {
                refuse_source_mark_revisions(written, &body, keys, &changed)?;
            }
        }
    }
    Ok(())
}

/// Refuses a changed paragraph whose mark holds a tracked formatting change, which the paragraph
/// model does not keep.
fn refuse_source_mark_revisions(
    written: &WrittenParagraphs,
    source: &XmlElement,
    keys: &[String],
    changed: &BTreeSet<u32>,
) -> Result<(), Unsupported> {
    let body = source.child("w", "body").unwrap_or(source);
    let mut pending = vec![body];
    while let Some(node) = pending.pop() {
        if let Some(ordinal) = node
            .paragraph_ordinal
            .filter(|ordinal| changed.contains(ordinal))
            && node
                .child("w", "pPr")
                .and_then(|properties| properties.child("w", "rPr"))
                .is_some_and(|mark| mark.child("w", "rPrChange").is_some())
        {
            return Err(Unsupported::Paragraph {
                family: ProjectionFamily::Markers,
                kind: "rPrChange".to_owned(),
                paragraph: source_paragraph_index(written, body, keys, ordinal),
            });
        }
        pending.extend(node.child_elements());
    }
    Ok(())
}

fn source_paragraph_index(
    written: &WrittenParagraphs,
    body: &XmlElement,
    keys: &[String],
    ordinal: u32,
) -> usize {
    written
        .seeded
        .iter()
        .find(|&(_, at)| *at == ordinal)
        .and_then(|(key, _)| keys.iter().position(|live| live == key))
        .unwrap_or_else(|| {
            story_block_elements(body)
                .into_iter()
                .filter_map(|(_, block)| block.paragraph_ordinal)
                .take_while(|at| *at < ordinal)
                .count()
        })
}

fn refuse_source_spanning_fields(
    written: &WrittenParagraphs,
    source: &XmlElement,
    keys: &[String],
    changed: impl Iterator<Item = u32>,
) -> Result<(), Unsupported> {
    let body = source.child("w", "body").unwrap_or(source);
    let edits = written.edits(changed);
    let field_error = |ordinal| Unsupported::Paragraph {
        family: ProjectionFamily::Fields,
        kind: "spanningField".to_owned(),
        paragraph: source_paragraph_index(written, body, keys, ordinal),
    };
    let mut openings = Vec::new();
    let mut pending = vec![(body, None)];
    while let Some((node, ordinal)) = pending.pop() {
        if node.matches_name("w", "txbxContent") {
            continue;
        }
        let ordinal = node.paragraph_ordinal.or(ordinal);
        if node.matches_name("mc", "AlternateContent") {
            if let Some(branch) = node
                .child("mc", "Choice")
                .or_else(|| node.child("mc", "Fallback"))
            {
                pending.push((branch, ordinal));
            }
        } else {
            pending.extend(node.children.iter().rev().filter_map(|child| match child {
                XmlNode::Element(child) => Some((child, ordinal)),
                _ => None,
            }));
        }
        let Some(ordinal) = ordinal else { continue };
        if node.name != "w:fldChar" {
            continue;
        }
        match node.attribute(Some("w"), "fldCharType") {
            Some("begin") => openings.push(ordinal),
            Some("end") => {
                let affected = match openings.pop() {
                    Some(begin) if begin != ordinal => edits
                        .range((begin.min(ordinal), Equal)..=(begin.max(ordinal), Equal))
                        .next(),
                    None => edits.get(&(ordinal, Equal)),
                    _ => None,
                };
                if let Some(&(affected, _)) = affected {
                    return Err(field_error(affected));
                }
            }
            _ => {}
        }
    }
    if let Some(begin) = openings.into_iter().min()
        && let Some(&(affected, _)) = edits.range((begin, Equal)..).next()
    {
        return Err(field_error(affected));
    }
    Ok(())
}

fn changed_ordinals<'a>(
    plan: &'a ParagraphSavePlan,
    body_part: &'a str,
) -> impl Iterator<Item = u32> + 'a {
    plan.spliced_parts
        .iter()
        .filter(move |part| part.part == body_part)
        .flat_map(|part| part.changed.iter().copied())
}

fn body_part(identities: &ParagraphIdentities) -> String {
    identities
        .paragraphs
        .iter()
        .find_map(|identity| match (&identity.paragraph, &identity.source) {
            (ParagraphRef::Session { story, .. }, Some(source)) if story == BODY_STORY => {
                Some(source.part_uri.trim_start_matches('/').to_owned())
            }
            _ => None,
        })
        .unwrap_or_else(|| "word/document.xml".to_owned())
}

fn synthetic_keys(identities: &ParagraphIdentities, root: &str) -> BTreeSet<String> {
    identities
        .paragraphs
        .iter()
        .filter(|identity| identity.origin == ParagraphOrigin::Synthetic)
        .filter_map(|identity| match &identity.paragraph {
            ParagraphRef::Session { story, para_id } if story == root => Some(para_id.clone()),
            _ => None,
        })
        .collect()
}

fn retained_run_content(text: &str) -> Result<Vec<RunContent>, Unsupported> {
    let mut content = Vec::new();
    let mut start = 0;
    let xml_space = |ch: char| matches!(ch, ' ' | '\t' | '\n' | '\r');
    let plain = |text: &str| RunContent::Text {
        preserve_space: (text.starts_with(xml_space)
            || text.ends_with(xml_space)
            || text.contains("  "))
        .then_some(true),
        text: text.to_owned(),
    };
    for (index, ch) in text.char_indices() {
        let run = match ch {
            '\t' => RunContent::Tab,
            '\u{ad}' => RunContent::SoftHyphen,
            '\u{2011}' => RunContent::NoBreakHyphen,
            '\n' | '\u{b}' | '\u{c}' => return Err(Unsupported::NestedParagraph),
            _ => continue,
        };
        if start < index {
            content.push(plain(&text[start..index]));
        }
        content.push(run);
        start = index + ch.len_utf8();
    }
    if start < text.len() {
        content.push(plain(&text[start..]));
    }
    Ok(content)
}

fn is_flow_break(segment: &crate::StorySegment) -> bool {
    matches!(&segment.content, SegmentContent::OtherEmbed { kind, .. }
        if matches!(kind.as_str(), "pageBreak" | "columnBreak"))
}

/// Drops from the segments of one paragraph the breaks `moved` flags; see
/// [`EditingDoc::moved_breaks`].
fn drop_moved_breaks(live: &mut Vec<crate::StorySegment>, moved: Option<&Vec<bool>>) {
    let mut moved = moved.into_iter().flatten();
    live.retain(|segment| !is_flow_break(segment) || moved.next() != Some(&true));
}

fn only_breaks(paragraph: &Paragraph) -> bool {
    paragraph.content.iter().all(|node| match node {
        ParagraphContent::Inline(InlineNode::Run(run)) => run.content.iter().all(|content| {
            matches!(
                content,
                RunContent::Break { break_type: Some(kind), .. } if kind == "page" || kind == "column"
            )
        }),
        _ => false,
    })
}

fn projection_input(
    options: &SessionSaveOptions,
    root_stories: Option<BTreeSet<String>>,
) -> ProjectionInput {
    ProjectionInput {
        root_stories,
        revision_ids: options
            .revision_ids
            .iter()
            .map(|(id, numbers)| {
                let ids = ProjectionRevisionIds {
                    insertion: numbers.insertion.map(f64::from),
                    deletion: numbers.deletion.map(f64::from),
                };
                (id.clone(), ids)
            })
            .collect(),
        ..ProjectionInput::default()
    }
}

fn save_options(options: &SessionSaveOptions) -> S13SaveOptions {
    S13SaveOptions {
        update_modified_date: options.update_modified_date,
        modified_by: options.modified_by.clone(),
    }
}

fn package_request(
    package: S9PackageWire,
    determinism: SerializerDeterminism,
    options: S13SaveOptions,
) -> S13SaveRequest {
    S13SaveRequest {
        determinism,
        document: body_from_wire(package.document),
        header_entries: package.header_entries.unwrap_or_default(),
        footer_entries: package.footer_entries.unwrap_or_default(),
        footnotes: package.footnotes.unwrap_or_default(),
        endnotes: package.endnotes.unwrap_or_default(),
        footnote_separators: package.footnote_separators.unwrap_or_default(),
        endnote_separators: package.endnote_separators.unwrap_or_default(),
        relationship_entries: package.relationship_entries,
        numbering: Some(package.numbering),
        options,
        selective: None,
        paragraph_ids: None,
    }
}

/// Gives the projected paragraphs of a story, those of `keys`, their source ordinals and drops
/// the editor's own. Returns the indexes of the dropped blocks and how many paragraphs are new.
fn settle_paragraphs(
    content: &mut Vec<BlockContent>,
    keys: &[String],
    synthetic: &BTreeSet<String>,
    written: &WrittenParagraphs,
) -> Result<(Vec<usize>, usize), SessionSaveError> {
    let paragraphs = content
        .iter()
        .filter(|block| matches!(block, BlockContent::Paragraph(_)))
        .count();
    if paragraphs != keys.len() {
        return Err(SessionSaveError::Write(format!(
            "a story projection holds {paragraphs} paragraphs for {} session paragraphs",
            keys.len()
        )));
    }
    let mut keys = keys.iter();
    let mut removed = Vec::new();
    let mut block_index = 0;
    let mut inserted = 0;
    content.retain_mut(|block| {
        let index = block_index;
        block_index += 1;
        let BlockContent::Paragraph(paragraph) = block else {
            return true;
        };
        let key = keys.next().expect("one session key per story paragraph");
        if synthetic.contains(key) && only_breaks(paragraph) {
            removed.push(index);
            return false;
        }
        if let Some(&ordinal) = written.seeded.get(key) {
            if paragraph.source_ordinal != Some(ordinal) {
                Arc::make_mut(paragraph).source_ordinal = Some(ordinal);
            }
        } else {
            inserted += 1;
        }
        true
    });
    Ok((removed, inserted))
}

fn save_request(
    document: S9DocumentWire,
    keys: &[String],
    synthetic: &BTreeSet<String>,
    written: &WrittenParagraphs,
    determinism: SerializerDeterminism,
    options: S13SaveOptions,
    paragraph_ids: S13ParagraphIds,
) -> Result<S13SaveRequest, SessionSaveError> {
    let mut package = document.package;
    let wire = &mut package.document;
    let (removed, inserted) = settle_paragraphs(&mut wire.content, keys, synthetic, written)?;
    if written.inserted.len() > inserted + written.nested_inserted {
        return Err(Unsupported::NestedParagraph.into());
    }
    for section in wire.sections.iter_mut().flatten() {
        section.content_start -= removed.partition_point(|&index| index < section.content_start);
        section.content_end -= removed.partition_point(|&index| index < section.content_end);
    }
    let mut request = package_request(package, determinism, options);
    request.paragraph_ids = Some(paragraph_ids);
    Ok(request)
}

fn body_from_wire(wire: S9DocumentBodyWire) -> DocumentBody {
    let sections = wire.sections.map(|sections| {
        sections
            .into_iter()
            .map(|section| section_from_wire(section, &wire.content))
            .collect()
    });
    DocumentBody {
        content: wire.content,
        sections,
        final_section_properties: wire.final_section_properties,
        custom_root_bindings: wire.custom_root_bindings,
        comments: wire.comments,
    }
}

fn section_from_wire(section: S9SectionWire, content: &[BlockContent]) -> Section {
    Section {
        id: section.id,
        properties: section.properties,
        content: content
            .get(section.content_start..section.content_end)
            .unwrap_or_default()
            .to_vec(),
    }
}

fn keeps_source(original: &[u8], saved: &[u8], check: &PartCheck) -> Option<bool> {
    let PartCheck {
        part: story_part,
        written,
        identities,
        assigned,
        ..
    } = check;
    let original = std::str::from_utf8(original).ok()?;
    let saved = std::str::from_utf8(saved).ok()?;
    let original_paragraphs = paragraph_occurrences(original)?;
    let saved_paragraphs = paragraph_occurrences(saved)?;
    let mut anchors = written.inserted.iter().peekable();
    let mut saved_order = saved_paragraphs.iter();
    let edited_original: BTreeSet<u32> = written
        .changed
        .iter()
        .map(|key| written.seeded[key])
        .chain(written.removed.iter().copied())
        .collect();
    let mut edited_saved = BTreeSet::new();
    let mut ids = BTreeMap::new();
    for paragraph in &original_paragraphs {
        let ordinal = paragraph.ordinal;
        while anchors
            .next_if(|anchor| **anchor == SpliceAnchor::Before(ordinal))
            .is_some()
        {
            edited_saved.insert(saved_order.next()?.ordinal);
        }
        if !written.removed.contains(&ordinal) {
            let saved_paragraph = saved_order.next()?;
            if edited_original.contains(&ordinal) {
                edited_saved.insert(saved_paragraph.ordinal);
                if let Some(&child) = written.property_children.get(&ordinal) {
                    let before = &original[paragraph.tag.start..];
                    let after = &saved[saved_paragraph.tag.start..];
                    if before[element_span(before, &[child])?]
                        != after[element_span(after, &[child])?]
                    {
                        return Some(false);
                    }
                }
            } else if paragraph.para_id != saved_paragraph.para_id {
                ids.insert(ordinal, saved_paragraph.para_id.clone()?);
            }
        }
        while anchors
            .next_if(|anchor| **anchor == SpliceAnchor::After(ordinal))
            .is_some()
        {
            edited_saved.insert(saved_order.next()?.ordinal);
        }
    }
    if saved_order.next().is_some() || anchors.next().is_some() {
        return Some(false);
    }
    let patched;
    let (original, original_paragraphs) = if ids.is_empty() {
        (original, original_paragraphs)
    } else {
        let mut allowed: BTreeMap<_, _> = identities
            .paragraphs
            .iter()
            .filter_map(|identity| {
                let source = identity.source.as_ref()?;
                (source.part_uri.trim_start_matches('/') == story_part)
                    .then_some((source.paragraph_ordinal, identity.ooxml_para_id.as_ref()?))
            })
            .collect();
        allowed.extend(assigned.iter().map(|(ordinal, id)| (*ordinal, id)));
        if !ids
            .iter()
            .all(|(ordinal, id)| allowed.get(ordinal) == Some(&id))
        {
            return Some(false);
        }
        patched = patch_paragraph_ids(original, &ids, true)?;
        (patched.as_str(), paragraph_occurrences(&patched)?)
    };
    let mut original_slices = unedited_slices(original, &original_paragraphs, &edited_original)?;
    let mut saved_slices = unedited_slices(saved, &saved_paragraphs, &edited_saved)?;
    if original_slices
        .iter()
        .copied()
        .flat_map(str::bytes)
        .eq(saved_slices.iter().copied().flat_map(str::bytes))
    {
        return Some(true);
    }
    let Some(saved_id) = edited_saved
        .iter()
        .find_map(|&ordinal| saved_paragraphs[ordinal as usize].para_id.as_ref())
    else {
        return Some(false);
    };
    let original_child = element_span(original, &[0])?;
    let saved_child = element_span(saved, &[0])?;
    let root_sample = format!(
        "{}<w:p/>{}",
        &original[..original_child.start],
        &original[original_child.end..],
    );
    let root_sample =
        patch_paragraph_ids(&root_sample, &BTreeMap::from([(0, saved_id.clone())]), true)?;
    let sample_child = element_span(&root_sample, &[0])?;
    if root_sample[..sample_child.start] != saved[..saved_child.start] {
        return Some(false);
    }
    original_slices[0] = original_slices[0].get(original_child.start..)?;
    saved_slices[0] = saved_slices[0].get(saved_child.start..)?;
    Some(
        original_slices
            .into_iter()
            .flat_map(str::bytes)
            .eq(saved_slices.into_iter().flat_map(str::bytes)),
    )
}

fn unedited_slices<'a>(
    xml: &'a str,
    paragraphs: &[ParagraphOccurrence],
    edited: &BTreeSet<u32>,
) -> Option<Vec<&'a str>> {
    let mut slices = Vec::new();
    let mut end = 0;
    for &ordinal in edited {
        let start = paragraphs.get(ordinal as usize)?.tag.start;
        if start >= end {
            slices.push(&xml[end..start]);
            end = start + element_span(&xml[start..], &[])?.end;
        }
    }
    slices.push(&xml[end..]);
    Some(slices)
}

fn read_source_part(source: &[u8], part: &str) -> Result<Vec<u8>, String> {
    ooxml_opc::unzip_parts_where(source, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES, |name| {
        name == part
    })?
    .pop()
    .map(|(_, bytes)| bytes)
    .ok_or_else(|| format!("source part {part} is missing"))
}

#[cfg(test)]
mod tests;
