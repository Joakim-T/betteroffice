//! The source comment metadata seeding writes into the shared state, and what differs from it since.
//!
//! State carrying [`METADATA_SEEDED`] holds every source comment's real metadata, a field the source
//! leaves out being absent. Older state holds placeholders a replica cannot tell from cleared fields.

use std::collections::{BTreeSet, HashMap, HashSet};
use std::sync::LazyLock;

use serde_json::Value;
use yrs::updates::decoder::Decode;
use yrs::{Any, Map, MapPrelim, MapRef, Out, ReadTxn, Transact, Update};

use crate::identity::SESSION;
use crate::structured::source::{ReadSource, SourceComment, text};
use crate::update_chunks::ReservedEntry;
use crate::{COMMENTS, EditCtx, EditError, EditResult, EditingDoc};

/// Every version of the marker starts with this; the rest of the key is the version.
const MARKER: &str = "commentSeed:";
const METADATA_SEEDED: &str = "commentSeed:1";
/// Writes the marker and nothing else, so the marker is the same struct in every seed. No replica
/// may edit under it; `requireUnreservedClientId` refuses it in the browser.
const MARKER_CLIENT: u64 = crate::SEED_CLIENT_START;

static MARKER_UPDATE: LazyLock<Vec<u8>> =
    LazyLock::new(|| crate::seed::seed_marker(MARKER_CLIENT, METADATA_SEEDED, Any::Bool(true)));
static MARKER_ENTRY: LazyLock<ReservedEntry> = LazyLock::new(|| {
    ReservedEntry::new(&MARKER_UPDATE, SESSION, MARKER).expect("the marker is one map entry")
});

const FIELDS: [&str; 5] = ["author", "date", "parentId", "done", "body"];

/// Comment fields written, by comment id; `None` marks the whole entry.
pub(crate) type WrittenFields = HashSet<(String, Option<String>)>;

/// The parsed blocks of a comment on the wire.
pub(crate) fn body_blocks(comment: &Value) -> &[Value] {
    let blocks = |key: &str| comment.get(key).and_then(Value::as_array);
    blocks("blockContent")
        .filter(|blocks| !blocks.is_empty())
        .or_else(|| blocks("content"))
        .map_or(&[], Vec::as_slice)
}

/// Writes the metadata of the parsed `comments`; seeding the stories anchors those in `anchored`.
pub(crate) fn seed(
    document: &EditingDoc,
    comments: &[Value],
    anchored: &HashSet<String>,
) -> Result<(), String> {
    check_client(document.client_id())?;
    if comments.is_empty() {
        return Ok(());
    }
    let mut order = Vec::new();
    let mut latest = HashMap::new();
    for comment in comments {
        let Some(id) = text(comment.get("id")) else {
            continue;
        };
        if latest.insert(id.clone(), comment).is_none() {
            order.push(id);
        }
    }
    let mut txn = document.transact_for(&EditCtx::system(""));
    if !metadata_seeded(&txn) {
        let update = Update::decode_v1(&MARKER_UPDATE).map_err(|error| error.to_string())?;
        txn.apply_update(update)
            .map_err(|error| error.to_string())?;
    }
    let stored = txn.get_map(COMMENTS).expect("comments root is declared");
    for id in order {
        let source = latest[&id];
        let comment = entry(&stored, &txn, &id)
            .unwrap_or_else(|| stored.insert(&mut txn, id.as_str(), MapPrelim::default()));
        for field in FIELDS {
            let value = match field {
                "body" => Some(Value::Array(body_blocks(source).to_vec())),
                "parentId" => text(source.get(field)).map(Value::String),
                _ => source.get(field).cloned(),
            };
            match value {
                Some(value) => {
                    let value = crate::seed::any_from_value(value)?;
                    comment.insert(&mut txn, field, value);
                }
                None if comment.contains_key(&txn, field) => {
                    comment.remove(&mut txn, field);
                }
                None => {}
            }
        }
        if !anchored.contains(&id) && !comment.contains_key(&txn, "anchors") {
            comment.insert(&mut txn, "anchors", Any::Array([].into()));
        }
    }
    Ok(())
}

fn entry<T: ReadTxn>(comments: &MapRef, txn: &T, id: &str) -> Option<MapRef> {
    comments.get(txn, id)?.cast().ok()
}

/// Whether the state was seeded with real comment metadata.
pub(crate) fn metadata_seeded<T: ReadTxn>(txn: &T) -> bool {
    txn.get_map(SESSION)
        .is_some_and(|session| session.get(txn, METADATA_SEEDED) == Some(Out::Any(Any::Bool(true))))
}

fn check_client(client: u64) -> Result<(), String> {
    if client == MARKER_CLIENT {
        return Err(format!("client id {client} is reserved"));
    }
    Ok(())
}

/// Refuses an update that brings a seed version this build cannot read, or that writes over or
/// removes the marker. Decided from the update alone, so nothing need be applied first. Refuses
/// every update on a replica whose own client is the marker's.
pub(crate) fn check_update(own_client: u64, update: &[u8]) -> EditResult<()> {
    check_client(own_client).map_err(EditError::InvalidUpdate)?;
    match MARKER_ENTRY.kept_by(update) {
        Ok(true) => Ok(()),
        _ => Err(EditError::InvalidUpdate(
            "unsupported comment seed version".to_owned(),
        )),
    }
}

/// Whether a stored field still has the effective value `source` gives it. A missing source stands
/// for the placeholders a range without a comment is seeded with.
pub(crate) fn unchanged(field: &str, stored: Option<&Any>, source: Option<&SourceComment>) -> bool {
    let same_text = |value: Option<&String>| match stored {
        Some(Any::String(stored)) => **stored == *value.map_or("", String::as_str),
        None | Some(Any::Null) => value.is_none_or(String::is_empty),
        _ => false,
    };
    match field {
        "author" => same_text(source.and_then(|source| source.author.as_ref())),
        "date" => same_text(source.and_then(|source| source.date.as_ref())),
        "parentId" => same_text(source.and_then(|source| source.parent_id.as_ref())),
        "done" => {
            let done = source.is_some_and(|source| source.done);
            match stored {
                Some(Any::Bool(stored)) => *stored == done,
                None | Some(Any::Null) => !done,
                _ => false,
            }
        }
        "body" => match (stored, source) {
            (Some(Any::Array(stored)), Some(source)) => {
                let body = source.seed_body.as_ref().unwrap_or(&source.body);
                stored.len() == body.len()
                    && stored
                        .iter()
                        .zip(body)
                        .all(|(stored, block)| same_json(stored, block))
            }
            (None | Some(Any::Null), None) => true,
            _ => false,
        },
        _ => false,
    }
}

fn same_json(stored: &Any, value: &Value) -> bool {
    let mut pending = vec![(stored, value)];
    while let Some(pair) = pending.pop() {
        let same = match pair {
            (Any::Null, Value::Null) => true,
            (Any::Bool(stored), Value::Bool(value)) => stored == value,
            (Any::Number(stored), Value::Number(value)) => value.as_f64() == Some(*stored),
            (Any::BigInt(stored), Value::Number(value)) => value.as_f64() == Some(*stored as f64),
            (Any::String(stored), Value::String(value)) => **stored == **value,
            (Any::Array(stored), Value::Array(value)) => {
                pending.extend(stored.iter().zip(value));
                stored.len() == value.len()
            }
            (Any::Map(stored), Value::Object(value)) => {
                stored.len() == value.len()
                    && value.iter().all(|(key, value)| {
                        stored
                            .get(key)
                            .map(|stored| pending.push((stored, value)))
                            .is_some()
                    })
            }
            _ => false,
        };
        if !same {
            return false;
        }
    }
    true
}

/// The comment fields that differ from `read`'s source, for state [`metadata_seeded`] accepts:
/// `None` in place of a field when a comment was added or removed. Anchors are not compared.
fn changed_fields<T: ReadTxn>(txn: &T, read: &ReadSource) -> WrittenFields {
    let sources: HashMap<&str, &SourceComment> = read
        .comments
        .iter()
        .map(|comment| (comment.id.as_str(), comment))
        .collect();
    let comments = txn.get_map(COMMENTS);
    let mut ids: BTreeSet<&str> = read.seeded_comments.iter().map(String::as_str).collect();
    ids.extend(sources.keys());
    if let Some(comments) = &comments {
        ids.extend(comments.keys(txn));
    }
    let mut changed = HashSet::new();
    for id in ids {
        let source = sources.get(id).copied();
        let stored = comments
            .as_ref()
            .and_then(|comments| entry(comments, txn, id))
            .filter(|_| source.is_some() || read.seeded_comments.contains(id));
        let Some(stored) = stored else {
            changed.insert((id.to_owned(), None));
            continue;
        };
        for field in FIELDS {
            let value = match stored.get(txn, field) {
                Some(Out::Any(value)) => Some(value),
                _ => None,
            };
            if !unchanged(field, value.as_ref(), source) {
                changed.insert((id.to_owned(), Some(field.to_owned())));
            }
        }
    }
    changed
}

impl EditingDoc {
    /// Whether seeding wrote a body for comment `id`, so a missing one was cleared.
    pub(crate) fn seeds_comment_body(&self, id: &str) -> bool {
        metadata_seeded(&self.yrs_doc().transact())
            && self.source_metadata().is_some_and(|source| {
                let mut comments = source.read().comments.iter();
                comments.any(|comment| comment.id == id)
            })
    }

    /// The comment metadata that differs from the retained source: `(comment id, field)`, or
    /// `(comment id, None)` for a comment added or removed. State seeded without real metadata
    /// reports the writes this replica recorded instead. Empty without a source.
    pub(crate) fn changed_comment_metadata(&self) -> WrittenFields {
        let Some(source) = self.source_metadata() else {
            return HashSet::new();
        };
        let txn = self.yrs_doc().transact();
        if metadata_seeded(&txn) {
            changed_fields(&txn, source.read())
        } else {
            source.read().comment_writes.snapshot()
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::seed::fixture;
    use crate::{RawOp, seed_from_docx};

    fn source() -> Vec<u8> {
        let xml = fixture::para(
            "60000001",
            &format!(
                r#"<w:commentRangeStart w:id="1"/>{}<w:commentRangeEnd w:id="1"/><w:commentRangeStart w:id="9"/>{}<w:commentRangeEnd w:id="9"/>"#,
                fixture::run("Annotated"),
                fixture::run("dangling")
            ),
        );
        let comments = format!(
            r#"<w:comments {}><w:comment w:id="1" w:author="Ann"><w:p><w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr><w:t>Themed</w:t></w:r></w:p></w:comment></w:comments>"#,
            fixture::namespaces()
        );
        let theme = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fontScheme name="F"><a:minorFont><a:latin typeface="Cambria"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;
        fixture::Package::new(&xml)
            .part(
                "comments.xml",
                "rIdComments",
                "comments",
                "comments",
                &comments,
            )
            .part("theme/theme1.xml", "rIdTheme", "theme", "theme", theme)
            .bytes()
    }

    #[test]
    fn only_edited_metadata_counts_as_changed() {
        let doc = EditingDoc::new(5);
        seed_from_docx(&doc, &source()).unwrap();
        let metadata = doc.source_metadata().unwrap();
        let read = metadata.read();
        assert!(
            read.comments[0].seed_body.is_some(),
            "the read body resolves the theme font the seed keeps"
        );
        assert_eq!(doc.changed_comment_metadata(), HashSet::new());

        let set = |field: &str, value: Any| {
            doc.update_comment_metadata("1", [(field.to_owned(), value)].into())
                .unwrap();
        };
        let changed = |field: &str| HashSet::from([("1".to_owned(), Some(field.to_owned()))]);
        set("done", Any::Bool(true));
        assert_eq!(doc.changed_comment_metadata(), changed("done"));
        set("done", Any::Bool(false));
        assert_eq!(doc.changed_comment_metadata(), HashSet::new());
        set("author", Any::String("".into()));
        assert_eq!(doc.changed_comment_metadata(), changed("author"));
        set("author", Any::String("Ann".into()));
        set("body", Any::String("Themed".into()));
        assert_eq!(doc.changed_comment_metadata(), changed("body"));

        let remove = vec![RawOp::RemoveComment { id: "1".to_owned() }];
        doc.apply_raw_ops("body", remove, &EditCtx::local("", ""))
            .unwrap();
        assert_eq!(
            doc.changed_comment_metadata(),
            HashSet::from([("1".to_owned(), None)])
        );
    }
}
