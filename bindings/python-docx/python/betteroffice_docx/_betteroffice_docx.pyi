import builtins
import os
from typing import TypedDict, Any, Literal, Mapping, Sequence, final

class PngTarget(TypedDict):
    page: int


__version__: str
MAX_PIXMAP_DIM: int
MAX_PIXMAP_PIXELS: int

def decode_font_face(
    data: bytes, codec: str, *, dict: bytes | None = None, max_output: int | None = None
) -> tuple[bytes, bytes | None]:
    """Decode a font pack face and return font bytes and an optional transformed payload."""
    ...

def font_substitute(family: str) -> tuple[str | None, str] | None:
    """The substitution table entry for an Office family name as (remote family, generic family)."""
    ...

class DocxError(Exception): ...
class ParseError(DocxError): ...
class EditError(DocxError): ...
class UnsupportedEditError(EditError): ...
class LayoutError(DocxError): ...
class RenderError(DocxError): ...
class ExportError(DocxError):
    failure: dict[str, Any]
class SessionError(DocxError):
    """Base class for every edit-session refusal."""
    code: str
class SessionStateError(SessionError):
    code: Literal["no-batch", "batch-staged", "retired", "closed"]
class InvalidUpdateError(SessionError): ...
class SessionSaveError(SessionError):
    """The session holds something the native save does not write."""
    part: str | None
    family: str | None
    feature: str | None
    paragraph: int | None
class RecoveryError(SessionError): ...
class StaleParagraphIdsError(SessionError):
    """Some saved paragraph, comment or revision IDs no longer apply, so the save was not recorded."""
    stale: list[tuple[str, str]]
    """Each owner and its paragraph ID; a comment's owner is `comment:{id}`. A suggestion,
    `revision:{id}`, has its Word revision ID."""

def render_docx_markdown(
    content: Mapping[str, Any], *, max_bytes: int = ...
) -> dict[str, Any]: ...

@final
class TextRun:
    @property
    def text(self) -> str: ...
    @property
    def bold(self) -> bool | None: ...
    @property
    def italic(self) -> bool | None: ...
    @property
    def underline(self) -> str | None: ...
    @property
    def strike(self) -> bool | None: ...
    @property
    def font_size(self) -> float | None:
        """Points, converted from the half-points `w:sz` carries."""
    @property
    def font_family(self) -> str | None: ...
    @property
    def color(self) -> str | None:
        """Explicit RGB. A theme colour reads as `None`."""
    @property
    def style_id(self) -> str | None: ...
    @property
    def highlight(self) -> str | None:
        """The `w:highlight` value as written, `"none"` included."""

@final
class Paragraph:
    @property
    def id(self) -> str | None: ...
    @property
    def style(self) -> str | None: ...
    @property
    def alignment(self) -> str | None: ...
    @property
    def runs(self) -> list[TextRun]: ...
    @property
    def text(self) -> str: ...

@final
class TableCell:
    @property
    def paragraphs(self) -> list[Paragraph]: ...
    @property
    def tables(self) -> list[Table]: ...
    @property
    def text(self) -> str: ...
    @property
    def grid_span(self) -> int | None:
        """Grid columns the cell spans when more than one, from `w:gridSpan`.

        A cell alone in its row of a wider table reads that table's column count."""
    @property
    def v_merge(self) -> str | None:
        """`"restart"` for the first cell of a vertical merge, `"continue"` for the cells below it."""

@final
class TableRow:
    @property
    def cells(self) -> list[TableCell]: ...
    @property
    def text(self) -> str: ...
    def __len__(self) -> int: ...

@final
class Table:
    @property
    def rows(self) -> list[TableRow]: ...
    @property
    def column_widths(self) -> list[float] | None: ...
    @property
    def text(self) -> str: ...
    def __len__(self) -> int: ...

@final
class Section:
    @property
    def id(self) -> str | None: ...
    @property
    def page_width(self) -> float | None: ...
    @property
    def page_height(self) -> float | None: ...
    @property
    def orientation(self) -> str | None: ...
    @property
    def margin_top(self) -> float | None: ...
    @property
    def margin_bottom(self) -> float | None: ...
    @property
    def margin_left(self) -> float | None: ...
    @property
    def margin_right(self) -> float | None: ...
    @property
    def paragraphs(self) -> list[Paragraph]: ...
    @property
    def text(self) -> str: ...

@final
class HeaderFooter:
    @property
    def rel_id(self) -> str: ...
    @property
    def kind(self) -> str:
        """One of default, first, or even."""
    @property
    def paragraphs(self) -> list[Paragraph]: ...
    @property
    def text(self) -> str: ...

@final
class Structure:
    @property
    def body_paragraphs(self) -> int: ...
    @property
    def body_tables(self) -> int: ...
    @property
    def sections(self) -> int: ...
    @property
    def headers(self) -> int: ...
    @property
    def footers(self) -> int: ...
    @property
    def footnotes(self) -> int: ...
    @property
    def endnotes(self) -> int: ...

@final
class Edit:
    @property
    def para_id(self) -> str | None: ...
    @property
    def index(self) -> int | None: ...
    @property
    def story(self) -> str | None: ...
    @property
    def start(self) -> int | None: ...
    @property
    def end(self) -> int | None: ...
    @property
    def new_para_ids(self) -> list[str]: ...
    @property
    def revision_ids(self) -> list[str]: ...

@final
class DisplayList:
    @staticmethod
    def from_json(text: str) -> DisplayList: ...
    @property
    def contract_version(self) -> int | None: ...
    @property
    def json(self) -> str: ...
    @property
    def primitives(self) -> int: ...
    def to_dict(self) -> dict[str, Any]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int:
        """Page count."""

@final
class Layout:
    @property
    def pages(self) -> int: ...
    @property
    def display_list(self) -> DisplayList: ...
    @property
    def json(self) -> str: ...
    def to_dict(self) -> dict[str, Any]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int: ...

@final
class Png:
    @property
    def bytes(self) -> bytes: ...
    @property
    def skipped_images(self) -> int: ...
    @property
    def skipped_effects(self) -> dict[str, int]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int: ...

@final
class PdfWarning:
    @property
    def page(self) -> int | None: ...
    @property
    def kind(self) -> Literal[
        "text_shadow_dropped",
        "effect_dropped",
        "picture_rasterized",
        "image_undecodable",
        "font_substituted",
        "font_collection_index_ignored",
        "font_variation_ignored",
        "font_embedded_whole",
        "link_scheme_rejected",
        "destination_missing",
        "vertical_text_unsupported",
        "op_unsupported",
        "text_unmapped",
        "other",
    ]: ...
    @property
    def name(self) -> str | None: ...

@final
class PdfExport:
    @property
    def bytes(self) -> bytes: ...
    @property
    def warnings(self) -> list[PdfWarning]: ...
    def write(self, path: str | os.PathLike[str]) -> None: ...
    def __len__(self) -> int: ...

@final
class KeptParagraph:
    @property
    def part(self) -> str: ...
    @property
    def ordinal(self) -> int: ...
    @property
    def para_id(self) -> str | None: ...
    @property
    def text(self) -> str: ...
    @property
    def scope(self) -> str: ...
    @property
    def dropped(self) -> list[str]: ...

@final
class KeptUnchanged:
    @property
    def structure(self) -> int: ...
    @property
    def paragraphs(self) -> list[KeptParagraph]: ...

@final
class DroppedParagraph:
    @property
    def ordinal(self) -> int: ...
    @property
    def para_id(self) -> str: ...
    @property
    def text(self) -> str: ...
    @property
    def dropped(self) -> list[str]: ...

@final
class DroppedStructure:
    @property
    def part(self) -> str: ...
    @property
    def dropped(self) -> list[str]: ...
    @property
    def paragraphs(self) -> list[DroppedParagraph]: ...

@final
class SaveReport:
    @property
    def bytes(self) -> bytes: ...
    @property
    def kept_unchanged(self) -> KeptUnchanged | None: ...
    @property
    def structure_dropped(self) -> list[DroppedStructure] | None:
        """Structure the save dropped from the body, header, footer and note parts it wrote whole,
        part by part; comment parts are not checked. `None` means none was found only when
        `whole_model_write` is false; when it is true, `None` means this was not computed."""
    @property
    def whole_model_write(self) -> bool:
        """The save had no session plan and wrote the document's stories from the model:
        structure the model does not carry may be gone and is not itemised in `structure_dropped`."""

@final
class Document:
    @staticmethod
    def open(data: bytes, *, limits: dict[str, int] | None = ...) -> Document: ...
    @staticmethod
    def open_path(
        path: str | os.PathLike[str], *, limits: dict[str, int] | None = ...
    ) -> Document: ...
    author: str
    origin: str
    timestamp: str
    @property
    def paragraph_ids(self) -> list[str | None]: ...
    @property
    def warnings(self) -> list[str]: ...
    @property
    def template_variables(self) -> list[str]: ...
    @property
    def text(self) -> str: ...
    def structure(self) -> Structure: ...
    def paragraphs(self) -> list[Paragraph]: ...
    def tables(self) -> list[Table]: ...
    def sections(self) -> list[Section]: ...
    def headers(self) -> list[HeaderFooter]: ...
    def footers(self) -> list[HeaderFooter]: ...
    def paragraph(self, paragraph: int | str) -> Paragraph: ...
    def replace_text(self, para_id: str, text: str) -> Edit: ...
    def replace_paragraph_text(self, para_id: str, text: str) -> Edit: ...
    def replace_text_at(self, index: int, text: str) -> Edit: ...
    def replace_paragraph_text_at(self, index: int, text: str) -> Edit: ...
    def export_structured(
        self,
        *,
        revision_view: str,
        stories: list[str] | None = ...,
        include_formatting: bool = ...,
        max_blocks: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def export_markdown(
        self,
        *,
        revision_view: str,
        stories: list[str] | None = ...,
        include_formatting: bool = ...,
        max_blocks: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def list_content_controls(
        self,
        *,
        stories: list[str] | None = ...,
        max_controls: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def find_content_controls(
        self,
        query: Mapping[str, Any],
        *,
        stories: list[str] | None = ...,
        max_controls: int = ...,
        max_bytes: int = ...,
    ) -> dict[str, Any]: ...
    def layout(self, input: str | Mapping[str, Any]) -> Layout: ...
    def register_font(
        self, family: str, data: bytes, *, bold: bool = ..., italic: bool = ...
    ) -> int: ...
    def register_image(
        self, rel_id: str, data: bytes, *, scope: str = ..., part: str | None = ...
    ) -> None: ...
    def render_png(self, target: PngTarget, *, scale: float = ...) -> Png: ...
    def export_pdf(
        self,
        *,
        pages: list[int] | None = ...,
        title: str | None = ...,
        author: str | None = ...,
        max_bytes: int | None = ...,
    ) -> PdfExport: ...
    def render_display_list_png(self, display_list: DisplayList, page: int = ...) -> Png: ...
    def save(
        self,
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> bytes: ...
    def save_report(
        self,
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> SaveReport: ...
    def save_path(
        self,
        path: str | os.PathLike[str],
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> None: ...
    def __len__(self) -> int: ...
    def __getitem__(self, paragraph: int | str) -> Paragraph: ...

@final
class SessionHead:
    """A position in a generation's committed log. Store it in the transaction that commits the batch."""
    def __new__(cls, sequence: int, digest: bytes) -> SessionHead: ...
    @property
    def sequence(self) -> int: ...
    @property
    def digest(self) -> bytes: ...
    def __eq__(self, other: object) -> bool: ...
    def __hash__(self) -> int: ...

@final
class SessionOpening:
    """What the host stores once per generation, unchanged until it closes."""
    def __new__(
        cls, *, generation: str, seed: bytes, record: bytes, head: SessionHead
    ) -> SessionOpening: ...
    @property
    def generation(self) -> str: ...
    @property
    def seed(self) -> bytes:
        """The Yrs v1 update every replica of the generation loads first."""
    @property
    def record(self) -> bytes: ...
    @property
    def head(self) -> SessionHead:
        """The head before the first batch."""

@final
class SessionBatch:
    def __new__(
        cls, *, sequence: int, owner_client_id: int, updates: Sequence[bytes]
    ) -> SessionBatch: ...
    @property
    def sequence(self) -> int: ...
    @property
    def owner_client_id(self) -> int: ...
    @property
    def updates(self) -> list[bytes]:
        """Every update the owner emitted for the batch, in order. Store them byte for byte."""

@final
class SessionSaveReport:
    @property
    def changed_parts(self) -> list[str]: ...
    @property
    def kept_unchanged(self) -> dict[str, int]:
        """Changed paragraphs kept as their source bytes, counted per part."""
    @property
    def kept_paragraphs(self) -> list[KeptParagraph]: ...
    @property
    def structure_dropped(self) -> list[DroppedStructure]: ...

@final
class StagedBatch:
    """A batch the session holds and the host has not committed yet."""
    @property
    def batch(self) -> SessionBatch: ...
    @property
    def head(self) -> SessionHead:
        """The head once `batch` is committed."""
    @property
    def content_sequence(self) -> int:
        """The session's `content_sequence` once `batch` is committed."""
    @property
    def follow_ups(self) -> list[bytes]:
        """The updates this session wrote itself, which every peer needs beside the input."""
    @property
    def report(self) -> SessionSaveReport: ...

@final
class SessionSnapshot:
    @property
    def bytes(self) -> bytes: ...
    @property
    def head(self) -> SessionHead: ...
    @property
    def report(self) -> SessionSaveReport: ...
    @property
    def content_sequence(self) -> int:
        """The last batch whose edits `bytes` holds."""
    @property
    def paragraph_ids(self) -> list[tuple[str, str]]:
        """Each paragraph's owner and the ID `bytes` holds for it."""
    @property
    def identity_record(self) -> builtins.bytes:
        """`paragraph_ids` and the IDs of the comments the session added, bound to `head`, to pass
        to `record_saved_snapshot`."""

@final
class EditSession:
    """One collaborative Word session, bound to the thread that opened it.

    `apply_batch` and both `record_saved_*` methods stage a batch. Commit it to storage, then call
    `commit_batch`; until then nothing else runs. A refusal that leaves uncommitted changes behind
    retires the session, and `restore` opens a new one from the committed log."""
    @staticmethod
    def prepare(source: bytes, *, generation: str) -> SessionOpening:
        """Seeds a new generation of `source`. Store the result before opening a session on it."""
    @staticmethod
    def restore(
        source: bytes,
        opening: SessionOpening,
        *,
        head: SessionHead,
        checkpoint: bytes | None = ...,
        batches: Sequence[SessionBatch] = ...,
        client_id: int | None = ...,
    ) -> EditSession:
        """Opens the committed state at `head`: the opening, `checkpoint` and every batch after it.
        Raises `SessionSaveError` when the native save cannot write that state.

        The arguments are trusted storage, never a peer's bytes. `client_id` must be new to the
        generation; one is generated by default."""
    @property
    def client_id(self) -> int: ...
    @property
    def head(self) -> SessionHead: ...
    @property
    def content_sequence(self) -> int:
        """The last committed batch that changed the document rather than only publishing the
        paragraph and comment IDs of a save. Edits are pending while it passes the
        `content_sequence` of the published snapshot."""
    @property
    def status(self) -> Literal["ready", "staged", "retired", "closed"]: ...
    def state_as_update(self) -> bytes: ...
    def state_vector(self) -> bytes: ...
    def diff(self, state_vector: bytes) -> bytes: ...
    def has_pending_update(self) -> bool: ...
    def apply_batch(self, updates: Sequence[bytes]) -> StagedBatch | None:
        """Stages a peer's ordered updates, or returns `None` when they change nothing.

        `InvalidUpdateError` from the check before applying leaves the session ready. A result
        the native save does not write raises `SessionSaveError` and retires the session."""
    def commit_batch(self) -> SessionHead:
        """Adopts the staged batch. Call only once the host has durably committed it."""
    def discard_batch(self) -> None:
        """Retires the session after a staged batch was not committed."""
    def check_save(
        self,
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> SessionSaveReport: ...
    def save_snapshot(
        self,
        *,
        now: str | None = ...,
        update_modified_date: bool = ...,
        modified_by: str | None = ...,
    ) -> SessionSnapshot: ...
    def record_saved_paragraph_ids(
        self, paragraph_ids: Sequence[tuple[str, str]]
    ) -> StagedBatch | None:
        """Stages these paragraph IDs as published, or returns `None` when all were. It cannot
        tell where the pairs come from; use `record_saved_snapshot` for a snapshot.

        One stale pair raises `StaleParagraphIdsError` for them all; check `status` afterwards,
        as it retires the session if any was written."""
    def record_saved_snapshot(self, record: bytes) -> StagedBatch | None:
        """Stages the paragraph and comment IDs of a stored snapshot as published, over any batches
        committed since it was saved, or returns `None` when all were. The batch leaves
        `content_sequence` as it is.

        `record` is the `identity_record` of a snapshot any session of this generation saved, at a
        head this session has held: its opening, its checkpoint or one of the last few thousand
        batches. Otherwise it raises `RecoveryError`, and `StaleParagraphIdsError` when an ID has
        since moved or been taken. Both leave the session ready and unchanged."""
    def checkpoint(self) -> bytes:
        """The committed state, for `restore`."""
    def close(self) -> None: ...
