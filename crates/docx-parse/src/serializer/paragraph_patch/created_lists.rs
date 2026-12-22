//! Adds list definitions to a package, leaving every source byte of the parts they go into.

use std::collections::{BTreeMap, BTreeSet};

use memchr::memmem;

use super::lower::{Node, WORD, Xml};
use super::{Failure, apply_bytes, insert_into_root};
use crate::numbering::NumberingDefinitions;
use crate::paragraph_identity::{tags, unescaped};
use crate::relationships::{
    RelationshipMap, RelationshipTarget, office_document_path, package_part_path,
    parse_relationships, relationship_part_path, relationship_types, resolve_relationship_target,
    resolve_relative_path,
};
use crate::serializer::s13::{EMPTY_RELS_XML, NUMBERING_CONTENT_TYPE};
use crate::serializer::xml_writer::escape_xml;
use crate::xml::{
    ParseBudget, ParseError, ParseLimits, is_legal_xml_character, parse_javascript_integer_prefix,
};

/// Where the parser reads each part, whatever the relationships name.
const NUMBERING_PART: &str = "word/numbering.xml";
const STYLES_PART: &str = "word/styles.xml";
const STRICT_RELATIONSHIPS: &str = "http://purl.oclc.org/ooxml/";
const RELATIONSHIPS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const EMPTY_NUMBERING_XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"></w:numbering>";
/// The `w:name` prefix of a created `w:abstractNum`, before its key.
const CARRIER: &str = "betteroffice-list:";

/// A list definition to write, with the ids it gets.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct CreatedList {
    pub key: String,
    pub bullet: bool,
    /// The `w:numFmt` and `w:lvlText` of each level.
    pub levels: Vec<(String, String)>,
    pub num_id: u32,
    pub abstract_num_id: u32,
}

/// The created lists `numbering` holds, by the name their definitions carry.
pub(crate) fn created_lists(numbering: &NumberingDefinitions) -> Vec<CreatedList> {
    let whole = |id: f64| {
        (0.0..=f64::from(i32::MAX))
            .contains(&id)
            .then_some(id as u32)
    };
    numbering
        .abstract_nums
        .iter()
        .filter_map(|definition| {
            let key = definition.name.as_deref()?.strip_prefix(CARRIER)?;
            let id = definition.abstract_num_id;
            let num = numbering
                .nums
                .iter()
                .find(|num| num.abstract_num_id == id)?;
            Some(CreatedList {
                key: key.to_owned(),
                bullet: definition
                    .levels
                    .iter()
                    .all(|level| level.num_fmt == "bullet"),
                levels: definition
                    .levels
                    .iter()
                    .map(|level| (level.num_fmt.clone(), level.lvl_text.clone()))
                    .collect(),
                num_id: whole(num.num_id)?,
                abstract_num_id: whole(id)?,
            })
        })
        .collect()
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum DefinitionKind {
    Numbering,
    Styles,
}

/// The one numbering or styles part both the parser and the main document's relationships name.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct DefinitionPart {
    pub path: String,
    pub held: bool,
    pub related: bool,
    pub document: String,
    pub relationships: String,
}

/// Locates the part of `kind`, or where it goes. An error when the relationships name another part
/// than the parser reads, or leave out one the package holds.
pub fn definition_part(
    parts: &[(String, Vec<u8>)],
    kind: DefinitionKind,
    limits: &ParseLimits,
) -> Result<DefinitionPart, String> {
    let (usual, relationship_type) = match kind {
        DefinitionKind::Numbering => (NUMBERING_PART, relationship_types::NUMBERING),
        DefinitionKind::Styles => (STYLES_PART, relationship_types::STYLES),
    };
    let message = |error: ParseError| error.to_string();
    let mut budget = ParseBudget::new(limits);
    let document = office_document_path(parts, &mut budget).map_err(message)?;
    let usual_relationships = relationship_part_path(&document);
    let relationships = package_part_path(parts, &usual_relationships)
        .map_or_else(|| usual_relationships.clone(), str::to_owned);
    let links = match parts.iter().find(|(path, _)| *path == relationships) {
        Some((path, xml)) => parse_relationships(xml, path, &mut budget).map_err(message)?,
        None => RelationshipMap::new(),
    };
    let mut related = false;
    for link in links.values() {
        if link.relationship_type.starts_with(STRICT_RELATIONSHIPS) {
            return Err("strict packages are not supported".to_owned());
        }
        if link.relationship_type != relationship_type {
            continue;
        }
        match resolve_relationship_target(&document, link) {
            Ok(RelationshipTarget::Internal(target)) if target.eq_ignore_ascii_case(usual) => {
                related = true;
            }
            _ => return Err(format!("{document} does not name {usual}")),
        }
    }
    let held = package_part_path(parts, usual);
    if held.is_some() && !related {
        return Err(format!("no relationship of {document} names {usual}"));
    }
    Ok(DefinitionPart {
        path: held.unwrap_or(usual).to_owned(),
        held: held.is_some(),
        related,
        document,
        relationships,
    })
}

/// The first `w:numId` and `w:abstractNumId` above those of the numbering part `part`, those the
/// document's other parts name, and `named`. Its parts are the XML in `word/`, where the parser
/// looks, beside the main document and at the ends of its relationships, custom XML aside. An
/// error when a part naming one is unreadable.
pub fn free_list_ids(
    parts: &[(String, Vec<u8>)],
    part: &DefinitionPart,
    named: impl IntoIterator<Item = u64>,
    limits: &ParseLimits,
) -> Result<(u64, u64), String> {
    let folder = part.document.rsplit_once('/').map_or("", |(path, _)| path);
    let linked = linked_parts(parts, part, limits)?;
    let mut num_id = named.into_iter().max().unwrap_or(0);
    let mut abstract_num_id = None;
    for (path, xml) in parts {
        let numbering = *path == part.path;
        let read = path.to_ascii_lowercase().ends_with(".xml")
            && (within(path, folder) || within(path, "word"));
        let linked = linked.iter().any(|link| link.eq_ignore_ascii_case(path));
        if !(numbering || read || linked) || !names_ids(xml) {
            continue;
        }
        let unreadable = || format!("{path} names numbering that cannot be read");
        let xml = std::str::from_utf8(xml)
            .ok()
            .filter(|xml| !xml.contains('\0'))
            .ok_or_else(unreadable)?;
        let (nums, abstracts) = highest_ids(xml).ok_or_else(unreadable)?;
        num_id = num_id.max(nums.unwrap_or(0));
        if numbering {
            abstract_num_id = abstracts;
        }
    }
    Ok((
        num_id.saturating_add(1),
        abstract_num_id.map_or(0, |id| id.saturating_add(1)),
    ))
}

/// Whether `path` is under `folder`; part names match in any ASCII case.
fn within(path: &str, folder: &str) -> bool {
    folder.is_empty()
        || path
            .as_bytes()
            .get(..folder.len())
            .is_some_and(|start| start.eq_ignore_ascii_case(folder.as_bytes()))
            && path.as_bytes().get(folder.len()) == Some(&b'/')
}

/// The parts the main document's relationships name, except custom XML, which holds no lists.
fn linked_parts(
    parts: &[(String, Vec<u8>)],
    part: &DefinitionPart,
    limits: &ParseLimits,
) -> Result<Vec<String>, String> {
    let Some((path, xml)) = parts.iter().find(|(path, _)| *path == part.relationships) else {
        return Ok(Vec::new());
    };
    let links = parse_relationships(xml, path, &mut ParseBudget::new(limits))
        .map_err(|error| error.to_string())?;
    Ok(links
        .values()
        .filter(|link| link.relationship_type != relationship_types::CUSTOM_XML)
        .filter_map(
            |link| match resolve_relationship_target(&part.document, link) {
                Ok(RelationshipTarget::Internal(target)) => Some(target),
                _ => None,
            },
        )
        .collect())
}

/// Whether `xml` may name a list, in UTF-8 or UTF-16. Names cannot be escaped.
fn names_ids(xml: &[u8]) -> bool {
    memmem::find(xml, b"umId").is_some() || memmem::find(xml, b"u\0m\0I\0d").is_some()
}

/// The highest `numId` and `abstractNumId` the attributes and elements of `xml` hold, whatever
/// their prefix, read as the parser reads numbers. `None` when the markup or a value is malformed.
fn highest_ids(xml: &str) -> Option<(Option<u64>, Option<u64>)> {
    let mut highest = (None, None);
    fn local(name: &str) -> &str {
        name.rsplit_once(':').map_or(name, |(_, local)| local)
    }
    for tag in tags(xml)? {
        let element = local(tag.name);
        for (name, value) in tag.attributes {
            let named = match local(name) {
                "val" => element,
                attribute => attribute,
            };
            let slot = match named {
                "numId" => &mut highest.0,
                "abstractNumId" => &mut highest.1,
                _ => continue,
            };
            let value = unescaped(xml, value)?;
            if let Some(id) = parse_javascript_integer_prefix(&value).filter(|id| *id >= 0.0) {
                *slot = (*slot).max(Some(id as u64));
            }
        }
    }
    Some(highest)
}

/// The numbering part `source`, or a new one, with `lists` after its own definitions.
pub fn numbering_with_lists(source: Option<&str>, lists: &[CreatedList]) -> Result<String, String> {
    insert_lists(source.unwrap_or(EMPTY_NUMBERING_XML), lists).map_err(|error| error.detail)
}

fn insert_lists(source: &str, lists: &[CreatedList]) -> Result<String, Failure> {
    let xml = Xml::parse(source, &BTreeMap::new())?;
    let root = &xml.nodes[0];
    if !root.word("numbering") {
        return Err(Failure::structure("expected numbering root"));
    }
    let spelling = Spelling::of(&xml);
    let abstracts: String = lists
        .iter()
        .map(|list| spelling.abstract_num(list))
        .collect();
    let nums: String = lists.iter().map(|list| spelling.num(list)).collect();
    if root.empty {
        return insert_into_root(source, root, &format!("{abstracts}{nums}"), false);
    }
    let nodes = xml.nodes.as_slice();
    let children = |name: &'static str| {
        root.children
            .iter()
            .map(move |at| &nodes[*at])
            .filter(move |node| node.word(name))
    };
    let end = children("numIdMacAtCleanup")
        .next()
        .map_or(root.close.start, |node| node.span.start);
    let abstract_at = children("abstractNum")
        .next_back()
        .map(|node| node.span.end)
        .or_else(|| children("num").next().map(|node| node.span.start))
        .unwrap_or(end);
    let num_at = children("num")
        .next_back()
        .map_or(end, |node| node.span.end)
        .max(abstract_at);
    apply_bytes(
        source,
        vec![
            (abstract_at..abstract_at, abstracts),
            (num_at..num_at, nums),
        ],
    )
}

/// How a numbering part spells the names of its elements and attributes.
struct Spelling {
    element: String,
    attribute: String,
    declaration: String,
}

impl Spelling {
    fn of(xml: &Xml) -> Self {
        let element = prefix_of(&xml.nodes[0]);
        let bound = || {
            xml.root_namespaces
                .iter()
                .filter(|(prefix, namespace)| !prefix.is_empty() && *namespace == WORD)
                .min_by_key(|(prefix, _)| *prefix != "w")
                .map(|(prefix, _)| format!("{prefix}:"))
        };
        let attribute = if element.is_empty() {
            bound()
        } else {
            Some(element.clone())
        };
        Self {
            element,
            declaration: if attribute.is_some() {
                String::new()
            } else {
                format!(" xmlns:w=\"{WORD}\"")
            },
            attribute: attribute.unwrap_or_else(|| "w:".to_owned()),
        }
    }

    fn abstract_num(&self, list: &CreatedList) -> String {
        let Self {
            element: e,
            attribute: a,
            declaration,
        } = self;
        let levels: String = list
            .levels
            .iter()
            .enumerate()
            .map(|(level, (format, text))| {
                let (align, hanging) = if format == "lowerRoman" {
                    ("right", 180)
                } else {
                    ("left", 360)
                };
                let left = 720 * (level + 1);
                let font = bullet_font(text)
                    .filter(|_| list.bullet)
                    .map_or_else(String::new, |font| {
                        format!("<{e}rPr><{e}rFonts {a}ascii=\"{font}\" {a}hAnsi=\"{font}\" {a}hint=\"default\"/></{e}rPr>")
                    });
                format!(
                    "<{e}lvl {a}ilvl=\"{level}\"><{e}start {a}val=\"1\"/><{e}numFmt {a}val=\"{}\"/><{e}lvlText {a}val=\"{}\"/><{e}lvlJc {a}val=\"{align}\"/><{e}pPr><{e}ind {a}left=\"{left}\" {a}hanging=\"{hanging}\"/></{e}pPr>{font}</{e}lvl>",
                    attribute_value(format),
                    attribute_value(text),
                )
            })
            .collect();
        format!(
            "<{e}abstractNum{declaration} {a}abstractNumId=\"{}\"><{e}multiLevelType {a}val=\"hybridMultilevel\"/><{e}name {a}val=\"{CARRIER}{}\"/>{levels}</{e}abstractNum>",
            list.abstract_num_id,
            attribute_value(&list.key),
        )
    }

    fn num(&self, list: &CreatedList) -> String {
        let Self {
            element: e,
            attribute: a,
            declaration,
        } = self;
        format!(
            "<{e}num{declaration} {a}numId=\"{}\"><{e}abstractNumId {a}val=\"{}\"/></{e}num>",
            list.num_id, list.abstract_num_id,
        )
    }
}

fn prefix_of(node: &Node) -> String {
    node.name
        .split_once(':')
        .map_or_else(String::new, |(prefix, _)| format!("{prefix}:"))
}

/// The faces of the bullets of Word's default bullet list.
fn bullet_font(text: &str) -> Option<&'static str> {
    match text {
        "\u{f0b7}" => Some("Symbol"),
        "o" => Some("Courier New"),
        "\u{f0a7}" => Some("Wingdings"),
        _ => None,
    }
}

fn attribute_value(value: &str) -> String {
    let legal: String = value
        .chars()
        .filter(|character| is_legal_xml_character(*character))
        .collect();
    escape_xml(&legal)
}

/// The relationships part `source` of `document`, or a new one, naming the numbering part; `source`
/// itself when it does. An error when it names another one.
pub fn numbering_relationship(source: Option<&str>, document: &str) -> Result<String, String> {
    let source = source.unwrap_or(EMPTY_RELS_XML);
    append_child(source, RELATIONSHIPS, "Relationships", |root, children| {
        let mut links = children.iter().filter(|child| {
            child.attr(source, "Type").as_deref() == Some(relationship_types::NUMBERING)
        });
        if let Some(link) = links.next() {
            let named = link
                .attr(source, "Target")
                .and_then(|target| resolve_relative_path(document, &target).ok())
                .is_some_and(|target| target.eq_ignore_ascii_case(NUMBERING_PART));
            return if named && links.next().is_none() {
                Ok(None)
            } else {
                Err(Failure::structure(
                    "the document names another numbering part",
                ))
            };
        }
        let taken: BTreeSet<String> = children
            .iter()
            .filter_map(|child| child.attr(source, "Id"))
            .collect();
        let id = (1..=taken.len() + 1)
            .map(|number| format!("rId{number}"))
            .find(|id| !taken.contains(id))
            .ok_or_else(|| Failure::structure("no free relationship id"))?;
        let target = match document.rsplit_once('/') {
            Some(("word", _)) => "numbering.xml",
            _ => "/word/numbering.xml",
        };
        Ok(Some(format!(
            "<{root}Relationship Id=\"{id}\" Type=\"{}\" Target=\"{target}\"/>",
            relationship_types::NUMBERING
        )))
    })
}

/// The content types part `source` typing the numbering part; `source` itself when it does.
pub fn numbering_content_type(source: &str) -> Result<String, String> {
    append_child(source, CONTENT_TYPES, "Types", |root, children| {
        let named = children.iter().find(|child| {
            child.local == "Override"
                && child.attr(source, "PartName").is_some_and(|name| {
                    name.trim_start_matches('/')
                        .eq_ignore_ascii_case(NUMBERING_PART)
                })
        });
        match named.map(|child| child.attr(source, "ContentType")) {
            None => Ok(Some(format!(
                "<{root}Override PartName=\"/{NUMBERING_PART}\" ContentType=\"{NUMBERING_CONTENT_TYPE}\"/>"
            ))),
            Some(Some(held)) if held == NUMBERING_CONTENT_TYPE => Ok(None),
            Some(_) => Err(Failure::structure("the numbering part has another type")),
        }
    })
}

/// `source` with the element `child` writes, given the root's prefix and children, as the last
/// child of its root `name`.
fn append_child(
    source: &str,
    namespace: &str,
    name: &str,
    child: impl FnOnce(&str, &[&Node]) -> Result<Option<String>, Failure>,
) -> Result<String, String> {
    let append = || {
        let xml = Xml::parse(source, &BTreeMap::new())?;
        let root = &xml.nodes[0];
        if root.namespace != namespace || root.local != name {
            return Err(Failure::structure(format!("expected {name} root")));
        }
        let children: Vec<_> = root.children.iter().map(|at| &xml.nodes[*at]).collect();
        match child(&prefix_of(root), &children)? {
            Some(fragment) => insert_into_root(source, root, &fragment, false),
            None => Ok(source.to_owned()),
        }
    };
    append().map_err(|error: Failure| error.detail)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::numbering::parse_numbering;

    fn list(key: &str, num_id: u32, abstract_num_id: u32) -> CreatedList {
        CreatedList {
            key: key.to_owned(),
            bullet: true,
            levels: vec![
                ("bullet".to_owned(), "\u{f0b7}".to_owned()),
                ("bullet".to_owned(), "a\"&<\u{1}".to_owned()),
            ],
            num_id,
            abstract_num_id,
        }
    }

    fn read(xml: &str) -> crate::numbering::NumberingDefinitions {
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        parse_numbering(Some(xml.as_bytes()), NUMBERING_PART, &mut budget)
            .unwrap()
            .definitions
    }

    #[test]
    fn lists_go_after_the_definitions_of_their_kind_in_the_spelling_of_the_part() {
        for (open, close, e, a) in [
            (
                format!("<w:numbering xmlns:w='{WORD}'>"),
                "</w:numbering>",
                "w:",
                "w:",
            ),
            (
                format!("<x:numbering xmlns:x='{WORD}'>"),
                "</x:numbering>",
                "x:",
                "x:",
            ),
            (
                format!("<numbering xmlns='{WORD}' xmlns:q='{WORD}'>"),
                "</numbering>",
                "",
                "q:",
            ),
        ] {
            let old_abstract = format!("<{e}abstractNum {a}abstractNumId='4' {a}odd='&#x31;'/>");
            let old_num = format!("<{e}num {a}numId='9'><{e}abstractNumId {a}val='4'/></{e}num>");
            let tail = format!("<!-- kept --><{e}numIdMacAtCleanup {a}val='2'/>\n");
            let source = format!("{open}{old_abstract}{old_num}{tail}{close}");
            let saved = numbering_with_lists(Some(&source), &[list("7:1", 10, 5)]).unwrap();

            let new_abstract = saved
                .find(&format!("<{e}abstractNum {a}abstractNumId=\"5\""))
                .unwrap();
            let new_num = saved.find(&format!("<{e}num {a}numId=\"10\"")).unwrap();
            assert_eq!(new_abstract, open.len() + old_abstract.len(), "{saved}");
            assert!(
                saved.ends_with(&format!("</{e}num>{tail}{close}")),
                "{saved}"
            );
            let abstracts_end = saved.find(&old_num).unwrap();
            let restored = format!(
                "{}{}{}",
                &saved[..new_abstract],
                &saved[abstracts_end..new_num],
                &saved[saved.len() - tail.len() - close.len()..],
            );
            assert_eq!(restored, source);

            if a != "w:" {
                continue;
            }
            let read = read(&saved);
            let created = read.abstract_nums.last().unwrap();
            assert_eq!(created.name.as_deref(), Some("betteroffice-list:7:1"));
            assert_eq!(created.levels[1].lvl_text, "a\"&<");
            assert_eq!(read.nums.last().unwrap().abstract_num_id, 5.0);
        }
    }

    #[test]
    fn a_part_without_lists_or_children_takes_them() {
        let lists = [list("7:1", 1, 0), list("7:2", 2, 1)];
        for source in [
            None,
            Some(format!("<w:numbering xmlns:w=\"{WORD}\"/>")),
            Some(format!("<numbering xmlns=\"{WORD}\"></numbering>")),
            Some(format!(
                "<w:numbering xmlns:w=\"{WORD}\"><w:num w:numId=\"0\"/></w:numbering>"
            )),
        ] {
            let saved = numbering_with_lists(source.as_deref(), &lists).unwrap();
            let read = read(&saved);
            assert_eq!(read.abstract_nums.len(), 2, "{saved}");
            assert_eq!(read.nums.len(), 2, "{saved}");
            assert!(saved.rfind("abstractNum ") < saved.rfind("num ").map(|at| at + 1));
        }
        assert!(numbering_with_lists(Some("<w:numbering"), &lists).is_err());
        assert!(numbering_with_lists(Some("<w:styles xmlns:w='x'/>"), &lists).is_err());
    }

    #[test]
    fn ids_the_parser_reads_are_not_given_again_however_they_are_spelled() {
        let part = DefinitionPart {
            path: NUMBERING_PART.to_owned(),
            held: true,
            related: true,
            document: "word/document.xml".to_owned(),
            relationships: "word/_rels/document.xml.rels".to_owned(),
        };
        let free = |numbering: &str, header: &str, named: Option<u64>| {
            let parts = [
                (NUMBERING_PART, numbering),
                ("word/header1.xml", header),
                ("customXml/item1.xml", "<w:numId w:val=\"900\"/>"),
            ]
            .map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()));
            free_list_ids(&parts, &part, named, &ParseLimits::default())
        };
        assert_eq!(free("", "", None), Ok((1, 0)));
        assert_eq!(
            free("<w:abstractNum w:abstractNumId='0'/>", "", None),
            Ok((1, 1))
        );
        for id in ["12", "&#49;2", "&#x31;&#50;", " +12 ", "0012", "12\n"] {
            let num = format!(
                "<w:num w:val=\"3\" w:other='a>b' w:numId = '{id}'><w:abstractNumId w:interval=\"1\" w:val=\"{id}\"/></w:num>"
            );
            assert_eq!(free(&num, "", None), Ok((13, 13)), "{num}");
            let limits = ParseLimits::default();
            let xml = format!("<w:numbering xmlns:w=\"{WORD}\">{num}</w:numbering>");
            let read = parse_numbering(
                Some(xml.as_bytes()),
                NUMBERING_PART,
                &mut ParseBudget::new(&limits),
            )
            .unwrap()
            .definitions;
            assert_eq!(read.nums[0].num_id, 12.0, "{num}");
            assert_eq!(read.nums[0].abstract_num_id, 12.0, "{num}");
            let named = format!("<w:hdr><x:numId w:interval='9' x:val='{id}'/></w:hdr>");
            assert_eq!(free("", &named, Some(5)), Ok((13, 0)), "{named}");
        }
        assert_eq!(free("", "", Some(20)), Ok((21, 0)));
        for malformed in ["<w:numId w:val=\"&none;\"/>", "<w:numId w:val=\"4"] {
            assert!(free("", malformed, None).is_err(), "{malformed}");
        }
    }

    #[test]
    fn ids_are_reserved_wherever_the_document_keeps_its_parts() {
        let part = |document: &str| DefinitionPart {
            path: NUMBERING_PART.to_owned(),
            held: false,
            related: false,
            document: document.to_owned(),
            relationships: relationship_part_path(document),
        };
        let named = b"<w:numId w:val='40'/>".to_vec();
        let wide = |big: bool| -> Vec<u8> {
            "<w:numId w:val='40'/>"
                .encode_utf16()
                .flat_map(|unit| {
                    if big {
                        unit.to_be_bytes()
                    } else {
                        unit.to_le_bytes()
                    }
                })
                .collect()
        };
        let link = |kind: &str, target: &str| {
            format!(
                "<Relationships xmlns=\"{RELATIONSHIPS}\"><Relationship Id=\"rId1\" Type=\"{kind}\" Target=\"{target}\"/></Relationships>"
            )
        };
        let header = link(relationship_types::HEADER, "/stories/top.xml");
        let custom = link(relationship_types::CUSTOM_XML, "/stories/top.xml");
        for (document, path, xml, links, expected) in [
            (
                "word/document.xml",
                "Word/styles.xml",
                named.clone(),
                "",
                Some(41),
            ),
            (
                "Word/document.xml",
                "word/Comments.XML",
                named.clone(),
                "",
                Some(41),
            ),
            (
                "main/document.xml",
                "word/styles.xml",
                named.clone(),
                "",
                Some(41),
            ),
            (
                "main/document.xml",
                "main/header1.xml",
                named.clone(),
                "",
                Some(41),
            ),
            (
                "word/document.xml",
                "stories/top.xml",
                named.clone(),
                header.as_str(),
                Some(41),
            ),
            (
                "word/document.xml",
                "stories/top.xml",
                named.clone(),
                custom.as_str(),
                Some(1),
            ),
            (
                "word/document.xml",
                "wordy/item.xml",
                named.clone(),
                "",
                Some(1),
            ),
            (
                "word/document.xml",
                "word/header1.xml",
                wide(false),
                "",
                None,
            ),
            (
                "word/document.xml",
                "word/header1.xml",
                wide(true),
                "",
                None,
            ),
            (
                "word/document.xml",
                "word/item.xml",
                vec![0xff, 0xfe, b'<', 0],
                "",
                Some(1),
            ),
        ] {
            let part = part(document);
            let mut parts = vec![(path.to_owned(), xml)];
            if !links.is_empty() {
                parts.push((part.relationships.clone(), links.as_bytes().to_vec()));
            }
            let found = free_list_ids(&parts, &part, None, &ParseLimits::default());
            assert_eq!(
                found.ok().map(|(num, _)| num),
                expected,
                "{document} {path}"
            );
        }
    }

    #[test]
    fn a_new_part_is_named_and_typed_once() {
        let source = format!(
            "<Relationships xmlns=\"{RELATIONSHIPS}\"><Relationship Id='rId1' Type='x' Target='y'/><Relationship Id=\"rId3\" Type=\"x\" Target=\"z\"/></Relationships>"
        );
        let saved = numbering_relationship(Some(&source), "word/document.xml").unwrap();
        let added = format!(
            "<Relationship Id=\"rId2\" Type=\"{}\" Target=\"numbering.xml\"/>",
            relationship_types::NUMBERING
        );
        assert_eq!(saved.replace(&added, ""), source);
        assert_eq!(
            numbering_relationship(Some(&saved), "word/document.xml").unwrap(),
            saved
        );
        assert!(numbering_relationship(Some(&saved), "main/document.xml").is_err());
        let elsewhere = numbering_relationship(None, "main/document.xml").unwrap();
        assert!(elsewhere.contains("Id=\"rId1\"") && elsewhere.contains("\"/word/numbering.xml\""));

        let types = format!("<ct:Types xmlns:ct=\"{CONTENT_TYPES}\"></ct:Types>");
        let typed = numbering_content_type(&types).unwrap();
        assert!(typed.contains("<ct:Override PartName=\"/word/numbering.xml\""));
        assert_eq!(numbering_content_type(&typed).unwrap(), typed);
        let other = typed.replace("numbering+xml", "styles+xml");
        assert!(numbering_content_type(&other).is_err());
    }

    #[test]
    fn a_part_the_document_does_not_name_is_refused() {
        let limits = ParseLimits::default();
        let locate = |target: Option<&str>, held: bool| {
            let link = target.map_or_else(String::new, |target| {
                format!(
                    "<Relationship Id=\"rId1\" Type=\"{}\" Target=\"{target}\"/>",
                    relationship_types::NUMBERING
                )
            });
            let mut parts = vec![(
                "word/_rels/document.xml.rels".to_owned(),
                format!("<Relationships xmlns=\"{RELATIONSHIPS}\">{link}</Relationships>")
                    .into_bytes(),
            )];
            if held {
                parts.push((NUMBERING_PART.to_owned(), Vec::new()));
            }
            definition_part(&parts, DefinitionKind::Numbering, &limits)
                .map(|part| (part.held, part.related))
        };
        assert_eq!(locate(Some("numbering.xml"), true), Ok((true, true)));
        assert_eq!(
            locate(Some("/word/numbering.xml"), false),
            Ok((false, true))
        );
        assert_eq!(locate(None, false), Ok((false, false)));
        assert!(locate(None, true).is_err());
        assert!(locate(Some("lists.xml"), true).is_err());
        assert!(locate(Some("lists.xml"), false).is_err());

        let strict = format!(
            "<Relationships xmlns=\"{RELATIONSHIPS}\"><Relationship Id=\"rId1\" Type=\"{STRICT_RELATIONSHIPS}officeDocument/relationships/settings\" Target=\"settings.xml\"/></Relationships>"
        );
        let parts = [(
            "word/_rels/document.xml.rels".to_owned(),
            strict.into_bytes(),
        )];
        for kind in [DefinitionKind::Numbering, DefinitionKind::Styles] {
            assert!(definition_part(&parts, kind, &limits).is_err());
        }
    }
}
