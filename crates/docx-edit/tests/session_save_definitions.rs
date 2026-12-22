//! Created lists and style languages a session save writes into the numbering and styles parts.

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use std::collections::BTreeMap;

use docx_edit::save::session::{SessionSave, SessionSaveError, Unsupported};
use docx_edit::{
    EditCtx, EditingDoc, FormatPolicy, ListIdentity, ListKind, Position, StoryRange,
    resolve_list_identity, seed_from_docx, seed_from_docx_with_generation,
};
use docx_parse::numbering::{NumberingDefinitions, parse_numbering};
use docx_parse::xml::{ParseBudget, ParseLimits};
use fixture::{Package, namespaces, para, run};
use yrs::{Any, Map, ReadTxn, Transact};

const DOCUMENT: &str = "word/document.xml";
const NUMBERING: &str = "word/numbering.xml";
const STYLES: &str = "word/styles.xml";
const RELATIONSHIPS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const FIRST: &str = "30000001";
const SECOND: &str = "30000002";
const LISTED: &str = "30000003";

const DEFINITIONS: &str = concat!(
    "\n  <w:abstractNum w:abstractNumId='7' w15:restartNumberingAfterBreak='0'><w:nsid w:val='00AB00CD'/>",
    "<w:multiLevelType w:val='hybridMultilevel'/><w:lvl w:ilvl='0' w:tplc='04090001'><w:start w:val='3'/>",
    "<w:numFmt w:val='decimal'/><w:lvlText w:val='(%1)'/></w:lvl></w:abstractNum><!-- between -->",
    "<w:num w:numId='&#49;' w16cid:durableId='99'><w:abstractNumId w:val='7'/>",
    "<w:lvlOverride w:ilvl='0'><w:startOverride w:val='5'/></w:lvlOverride></w:num>",
    "<w:numIdMacAtCleanup w:val='1'/>\n",
);

fn numbering() -> String {
    format!(
        "<w:numbering {} xmlns:w15='http://schemas.microsoft.com/office/word/2012/wordml' xmlns:w16cid='http://schemas.microsoft.com/office/word/2016/wordml/cid'>{DEFINITIONS}</w:numbering>",
        namespaces()
    )
}

fn styles() -> String {
    format!(
        "<w:styles {}><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val='en-US' w:bidi='ar-SA'/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type='paragraph' w:default='1' w:styleId='Normal'><w:name w:val='Normal'/></w:style><!-- kept --></w:styles>",
        namespaces()
    )
}

fn body() -> String {
    let listed = r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>"#;
    [
        para(FIRST, &run("First")),
        para(SECOND, &run("Second")),
        para(LISTED, &format!("{listed}{}", run("Listed"))),
    ]
    .concat()
}

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

/// A replica `client` of the session `source` seeds.
fn joined(source: &[u8], client: u64) -> EditingDoc {
    let seeded = EditingDoc::new((1 << 53) - (1 << 49) + 1);
    seed_from_docx_with_generation(&seeded, source, "0123456789abcdef0123456789abcdef").unwrap();
    let doc = EditingDoc::new(client);
    doc.join_seeded(&seeded, source.to_vec().into(), client)
        .unwrap();
    doc
}

fn ctx() -> EditCtx {
    EditCtx::local("", "")
}

fn put_on_list(doc: &EditingDoc, story: &str, id: &str, kind: ListKind) {
    let attrs = doc.ensure_list_definition(&ctx(), story, id, kind).unwrap();
    for (key, value) in attrs {
        doc.set_paragraph_attr(id, key, value).unwrap();
    }
}

fn parts(bytes: &[u8]) -> BTreeMap<String, String> {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .filter(|(path, _)| !path.ends_with(".png"))
        .map(|(path, bytes)| (path, String::from_utf8(bytes).unwrap()))
        .collect()
}

fn read_numbering(xml: &str) -> NumberingDefinitions {
    let limits = ParseLimits::default();
    parse_numbering(
        Some(xml.as_bytes()),
        NUMBERING,
        &mut ParseBudget::new(&limits),
    )
    .unwrap()
    .definitions
}

/// The numId and level paragraph `id` of the reopened `saved` is on.
fn saved_list(saved: &SessionSave, story: &str, id: &str) -> Option<(f64, f64)> {
    let paragraphs = open(&saved.bytes).paragraphs(story).unwrap();
    let paragraph = paragraphs
        .into_iter()
        .find(|paragraph| paragraph.para_id == id)
        .unwrap();
    match resolve_list_identity(&paragraph.properties)? {
        ListIdentity::Source { num_id, level } => Some((num_id, level)),
        ListIdentity::Created { key, .. } => panic!("{key} survived the save"),
    }
}

/// `xml` without the elements from `open` up to `close`, which must occur `count` times.
fn without(xml: &str, open: &str, close: &str, count: usize) -> String {
    let mut rest = xml.to_owned();
    for _ in 0..count {
        let start = rest
            .find(open)
            .unwrap_or_else(|| panic!("no {open} in {rest}"));
        let end = start + rest[start..].find(close).unwrap() + close.len();
        rest.replace_range(start..end, "");
    }
    assert!(!rest.contains(open), "{rest}");
    rest
}

fn assert_refused(doc: &EditingDoc, expected: Unsupported, label: &str) {
    let refusals = [
        doc.check_save(&Default::default()).map(drop),
        doc.save_docx().map(drop),
    ];
    for refusal in refusals {
        match refusal {
            Err(SessionSaveError::Unsupported(refused)) => assert_eq!(refused, expected, "{label}"),
            other => panic!("{label}: {other:?}"),
        }
    }
}

#[test]
fn a_list_and_a_language_join_existing_parts_and_keep_their_bytes() {
    let source = Package::new(&body())
        .numbering(&numbering())
        .styles(&styles())
        .bytes();
    let doc = open(&source);
    // The marker a bullet list carries is the numId of the source list.
    put_on_list(&doc, "body", SECOND, ListKind::Bullet);
    put_on_list(&doc, "body", FIRST, ListKind::Numbered);
    doc.set_style_language(&ctx(), None, r#"{"lang":"sv-SE"}"#)
        .unwrap();
    doc.set_style_language(&ctx(), Some("Normal"), r#"{"eastAsia":"ja-JP"}"#)
        .unwrap();

    let saved = doc.save_docx().unwrap();
    assert_eq!(saved.report.changed_parts, [DOCUMENT, NUMBERING, STYLES]);
    let (before, after) = (parts(&source), parts(&saved.bytes));
    let kept = without(
        &after[NUMBERING],
        "<w:abstractNum w:abstractNumId=\"",
        "</w:abstractNum>",
        2,
    );
    assert_eq!(
        without(&kept, "<w:num w:numId=\"", "</w:num>", 2),
        before[NUMBERING]
    );
    let languages = after[STYLES]
        .replace("w:val='sv-SE'", "w:val='en-US'")
        .replace(r#"<w:rPr><w:lang w:eastAsia="ja-JP"/></w:rPr>"#, "");
    assert_eq!(languages, before[STYLES]);

    let read = read_numbering(&after[NUMBERING]);
    assert_eq!(read.nums.len(), 3);
    for (id, bullet) in [(FIRST, false), (SECOND, true)] {
        let (num_id, level) = saved_list(&saved, "body", id).unwrap();
        assert!(num_id > 1.0, "{id}");
        assert_eq!(level, 0.0, "{id}");
        let num = read.nums.iter().find(|num| num.num_id == num_id).unwrap();
        let mut held = read
            .abstract_nums
            .iter()
            .filter(|held| held.abstract_num_id == num.abstract_num_id);
        let definition = held.next().unwrap();
        assert!(held.next().is_none());
        assert_eq!(definition.levels.len(), 9);
        assert_eq!(definition.levels[0].num_fmt == "bullet", bullet, "{id}");
    }
    assert_eq!(saved_list(&saved, "body", LISTED), Some((1.0, 0.0)));

    let again = open(&saved.bytes);
    again
        .insert_text(&ctx(), Position::new("body", 0), "x", FormatPolicy::Inherit)
        .unwrap();
    let again = again.save_docx().unwrap();
    assert_eq!(again.report.changed_parts, [DOCUMENT]);
}

#[test]
fn a_paragraph_leaves_a_source_list_whose_id_the_new_list_is_marked_with() {
    let doc = open(&Package::new(&body()).numbering(&numbering()).bytes());
    put_on_list(&doc, "body", LISTED, ListKind::Bullet);

    let saved = doc.save_docx().unwrap();
    assert_eq!(saved_list(&saved, "body", LISTED), Some((2.0, 0.0)));
}

#[test]
fn a_first_list_adds_a_numbering_part_with_its_relationship_and_type() {
    let source = Package::new(&body()).styles(&styles()).bytes();
    let doc = open(&source);
    put_on_list(&doc, "body", FIRST, ListKind::Bullet);
    put_on_list(&doc, "body", SECOND, ListKind::Bullet);

    let saved = doc.save_docx().unwrap();
    assert_eq!(
        saved.report.changed_parts,
        [TYPES, RELATIONSHIPS, DOCUMENT, NUMBERING]
    );
    let (before, after) = (parts(&source), parts(&saved.bytes));
    for (part, added) in [
        (
            RELATIONSHIPS,
            r#"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>"#,
        ),
        (
            TYPES,
            r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>"#,
        ),
    ] {
        assert_eq!(after[part].matches(added).count(), 1, "{}", after[part]);
        assert_eq!(after[part].replace(added, ""), before[part]);
    }
    // The source already names numId 1, though nothing defines it.
    let read = read_numbering(&after[NUMBERING]);
    assert_eq!(read.nums.len(), 1);
    assert_eq!(saved_list(&saved, "body", FIRST), Some((2.0, 0.0)));
    assert_eq!(saved_list(&saved, "body", SECOND), Some((2.0, 0.0)));
    assert_eq!(read.nums[0].num_id, 2.0);
}

#[test]
fn a_header_and_the_body_share_a_numbering_part() {
    let header = format!(
        "<w:hdr {}>{}</w:hdr>",
        namespaces(),
        para("30000011", &run("Header"))
    );
    let section = r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr>"#;
    let source = Package::new(&format!("{}{section}", body()))
        .numbering(&numbering())
        .part("header1.xml", "rIdHeader", "header", "header", &header)
        .bytes();
    let doc = open(&source);
    let story = doc.header_footer_story("rIdHeader");
    let key = doc.paragraphs(&story).unwrap().remove(0).para_id;
    put_on_list(&doc, &story, &key, ListKind::Numbered);
    put_on_list(&doc, "body", FIRST, ListKind::Bullet);

    let saved = doc.save_docx().unwrap();
    assert_eq!(
        saved.report.changed_parts,
        [DOCUMENT, "word/header1.xml", NUMBERING]
    );
    let header = saved_list(&saved, &story, &key).unwrap();
    let body = saved_list(&saved, "body", FIRST).unwrap();
    assert_ne!(header, body);
}

#[test]
fn a_replica_replaying_the_log_saves_the_same_ids() {
    let source = Package::new(&body())
        .numbering(&numbering())
        .styles(&styles())
        .bytes();
    let live = joined(&source, 20);
    let before = live.encode_state_vector_v1();
    put_on_list(&live, "body", SECOND, ListKind::Bullet);
    put_on_list(&live, "body", FIRST, ListKind::Numbered);
    live.set_style_language(&ctx(), Some("Normal"), r#"{"lang":"sv-SE"}"#)
        .unwrap();
    let log = live.encode_diff_v1(&before).unwrap();

    let saved = parts(&live.save_docx().unwrap().bytes);
    assert_eq!(parts(&live.save_docx().unwrap().bytes), saved);
    let recovered = joined(&source, 30);
    recovered.apply_update_v1(&log).unwrap();
    assert_eq!(parts(&recovered.save_docx().unwrap().bytes), saved);
}

#[test]
fn a_list_the_numbering_part_cannot_take_is_refused() {
    let on_list = |source: Package| {
        let doc = open(&source.bytes());
        put_on_list(&doc, "body", FIRST, ListKind::Bullet);
        doc
    };
    let unnamed = Package::new(&body()).part("numbering.xml", "", "", "numbering", &numbering());
    let elsewhere = Package::new(&body()).part(
        "lists.xml",
        "rIdNumbering",
        "numbering",
        "numbering",
        &numbering(),
    );
    let full = numbering().replace("w:numId='&#49;'", "w:numId='2147483647'");
    let full_abstract = numbering().replace("'7'", "'2147483647'");
    for (label, doc) in [
        ("a part no relationship names", on_list(unnamed)),
        ("a part elsewhere", on_list(elsewhere)),
        (
            "no free id",
            on_list(Package::new(&body()).numbering(&full)),
        ),
        (
            "no free abstract id",
            on_list(Package::new(&body()).numbering(&full_abstract)),
        ),
    ] {
        assert_refused(&doc, Unsupported::CreatedLists, label);
    }

    let source = Package::new(&body()).numbering(&numbering()).bytes();
    let reference = |key: &str, level: f64| {
        let map = |entries: Vec<(&str, Any)>| {
            Any::from(
                entries
                    .into_iter()
                    .map(|(name, value)| (name.to_owned(), value))
                    .collect::<std::collections::HashMap<_, _>>(),
            )
        };
        let doc = open(&source);
        put_on_list(&doc, "body", SECOND, ListKind::Bullet);
        let key = match key {
            "" => doc.created_list_definitions()[0].key.clone(),
            key => key.to_owned(),
        };
        let numbered = map(vec![
            ("numId", Any::Number(1.0)),
            ("ilvl", Any::Number(level)),
        ]);
        let listed = map(vec![("key", Any::from(key)), ("numId", Any::Number(1.0))]);
        doc.set_paragraph_attr(FIRST, "numPr", numbered).unwrap();
        doc.set_paragraph_attr(FIRST, "listDef", listed).unwrap();
        doc
    };
    let absent = reference("9:9", 0.0);
    assert_refused(&absent, Unsupported::CreatedLists, "an absent definition");
    let deep = reference("", 9.0);
    assert!(deep.save_docx().is_err(), "a level Word does not have");
    reference("", 8.0).save_docx().unwrap();
}

#[test]
fn a_language_that_would_change_more_than_languages_is_refused() {
    let language = |styles: &str, style: Option<&str>| {
        let doc = open(&Package::new(&body()).styles(styles).bytes());
        doc.set_style_language(&ctx(), style, r#"{"lang":"sv-SE"}"#)
            .unwrap();
        doc
    };
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    // Writing document defaults here would end the spacing Word gives a part without any.
    let bare = format!("<styles xmlns='{word}'/>");
    for (label, doc) in [
        ("an unknown style", language(&styles(), Some("Missing"))),
        ("new defaults", language(&bare, None)),
    ] {
        assert_refused(&doc, Unsupported::StyleLanguages, label);
    }
    let same = open(&Package::new(&body()).styles(&styles()).bytes());
    same.set_style_language(&ctx(), None, r#"{"lang":"en-US"}"#)
        .unwrap();
    assert!(same.save_docx().unwrap().report.changed_parts.is_empty());
}

/// `package` with every part passed through `edit`, which renames or rewrites it, or drops it.
fn rebuilt(package: &Package, edit: impl Fn(&str, String) -> Option<(String, String)>) -> Vec<u8> {
    let parts: Vec<_> = package
        .parts()
        .into_iter()
        .filter_map(|(path, bytes)| match String::from_utf8(bytes) {
            Ok(xml) => edit(&path, xml).map(|(path, xml)| (path, xml.into_bytes())),
            Err(error) => Some((path, error.into_bytes())),
        })
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn a_style_part_whose_languages_would_not_read_back_is_refused() {
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let prefixed = styles()
        .replace("xmlns:w=", "xmlns:x=")
        .replace("<w:", "<x:")
        .replace("</w:", "</x:")
        .replace(" w:", " x:");
    let bound = format!(
        "<styles xmlns='{word}' xmlns:q='{word}'><docDefaults><rPrDefault><rPr><lang q:val='en-US'/></rPr></rPrDefault><pPrDefault/></docDefaults><style q:type='paragraph' q:styleId='Normal'><name q:val='Normal'/></style></styles>"
    );
    for styles in [&prefixed, &bound] {
        for style in [None, Some("Normal")] {
            for slots in [r#"{"lang":"sv-SE"}"#, r#"{"eastAsia":"ja-JP"}"#] {
                let doc = open(&Package::new(&body()).styles(styles).bytes());
                doc.set_style_language(&ctx(), style, slots).unwrap();
                let label = format!("{style:?} {slots} {styles}");
                assert_refused(&doc, Unsupported::StyleLanguages, &label);
            }
        }
    }
}

#[test]
fn a_language_entry_a_peer_malformed_is_refused() {
    let source = Package::new(&body()).styles(&styles()).bytes();
    let received = |key: &str, value: Any| {
        let peer = joined(&source, 20);
        let before = peer.encode_state_vector_v1();
        {
            let mut txn = peer.yrs_doc().transact_mut();
            let languages = txn.get_map("styleLanguages").unwrap();
            languages.insert(&mut txn, key, value);
        }
        let doc = joined(&source, 30);
        doc.apply_update_v1(&peer.encode_diff_v1(&before).unwrap())
            .unwrap();
        doc
    };
    for (key, value) in [
        ("\0lang", Any::from("\"sv-SE\"")),
        ("Normal", Any::from(r#"{"lang":"sv-SE"}"#)),
    ] {
        let saved = received(key, value).save_docx().unwrap();
        assert_eq!(saved.report.changed_parts, [STYLES], "{key:?}");
    }
    for (key, value) in [
        ("\0lang", Any::from("\"bad_tag\"")),
        ("\0lang", Any::from("\"\"")),
        ("\0lang", Any::from("7")),
        ("\0lang", Any::from("sv-SE")),
        ("\0lang", Any::Bool(true)),
        ("Normal\0script", Any::from("\"sv-SE\"")),
        ("Normal", Any::from("[]")),
        ("Normal", Any::from(r#"{"lang":"bad_tag"}"#)),
        ("Normal", Any::from(r#"{"script":"sv-SE"}"#)),
    ] {
        let label = format!("{key:?} {value:?}");
        let doc = received(key, value);
        assert_refused(&doc, Unsupported::StyleLanguages, &label);
    }
}

#[test]
fn set_and_cleared_languages_read_back_beside_inherited_ones() {
    let lang = "<w:rPr><w:lang w:val='en-GB' w:eastAsia='zh-CN' w:bidi='he-IL'/></w:rPr>";
    let style = |id: &str, base: &str, lang: &str| {
        format!(
            "<w:style w:type='paragraph' w:styleId='{id}'><w:name w:val='{id}'/>{base}{lang}</w:style>"
        )
    };
    let based = "<w:basedOn w:val='Base'/>";
    let source = styles().replace(
        "<!-- kept -->",
        &[style("Base", "", lang), style("Child", based, lang)].concat(),
    );
    let bytes = Package::new(&body()).styles(&source).bytes();
    let read = |bytes: &[u8]| {
        let parts = parts(bytes);
        let limits = ParseLimits::default();
        let mut budget = ParseBudget::new(&limits);
        docx_parse::styles::parse_style_definitions(
            parts[STYLES].as_bytes(),
            None,
            STYLES,
            &mut budget,
        )
        .unwrap()
    };
    let of = |definitions: &docx_parse::StyleDefinitions, id: &str| {
        let properties = if id.is_empty() {
            definitions.doc_defaults.as_ref().unwrap().r_pr.clone()
        } else {
            let mut styles = definitions.styles.iter();
            styles
                .find(|style| style.style_id == id)
                .unwrap()
                .r_pr
                .clone()
        };
        let language = properties.and_then(|properties| properties.language);
        let language = language.unwrap_or_default();
        [language.latin, language.east_asia, language.bidi]
    };
    let tags = |tags: [&str; 3]| tags.map(|tag| (!tag.is_empty()).then(|| tag.to_owned()));
    for (id, slots, expected) in [
        ("", r#"{"lang":null}"#, ["", "", "ar-SA"]),
        ("", r#"{"lang":null,"bidi":null}"#, ["", "", ""]),
        (
            "",
            r#"{"eastAsia":"ja-JP","bidi":"fa-IR"}"#,
            ["en-US", "ja-JP", "fa-IR"],
        ),
        (
            "Base",
            r#"{"lang":null,"eastAsia":null,"bidi":null}"#,
            ["", "", ""],
        ),
        ("Child", r#"{"lang":"sv-SE"}"#, ["sv-SE", "zh-CN", "he-IL"]),
        // Cleared slots take the base style's languages again.
        (
            "Child",
            r#"{"lang":null,"bidi":null}"#,
            ["en-GB", "zh-CN", "he-IL"],
        ),
        (
            "Child",
            r#"{"lang":null,"eastAsia":null,"bidi":null}"#,
            ["en-GB", "zh-CN", "he-IL"],
        ),
    ] {
        let doc = open(&bytes);
        doc.set_style_language(&ctx(), Some(id).filter(|id| !id.is_empty()), slots)
            .unwrap();
        let saved = doc
            .save_docx()
            .unwrap_or_else(|error| panic!("{id} {slots}: {error:?}"));
        assert_eq!(saved.report.changed_parts, [STYLES], "{id} {slots}");
        assert_eq!(of(&read(&saved.bytes), id), tags(expected), "{id} {slots}");
    }
}

#[test]
fn a_new_list_never_takes_an_id_another_part_names() {
    let listed = styles().replace(
        "<!-- kept -->",
        "<w:style w:type='paragraph' w:styleId='Listed'><w:name w:val='Listed'/><w:pPr><w:numPr><w:numId w:val='40'/></w:numPr></w:pPr></w:style>",
    );
    let package = Package::new(&body()).styles(&listed);
    let cased = rebuilt(&package, |path, xml| {
        Some((path.replace("word/styles", "Word/styles"), xml))
    });
    let relocated = rebuilt(&package, |path, xml| {
        let path = path
            .replace("word/document", "main/document")
            .replace("word/_rels", "main/_rels");
        let xml = xml
            .replace("word/document.xml", "main/document.xml")
            .replace(r#"Target="styles.xml""#, r#"Target="/word/styles.xml""#);
        Some((path, xml))
    });
    for (label, source) in [("mixed case", cased), ("relocated", relocated)] {
        let doc = open(&source);
        put_on_list(&doc, "body", FIRST, ListKind::Bullet);
        let saved = doc
            .save_docx()
            .unwrap_or_else(|error| panic!("{label}: {error:?}"));
        assert_eq!(
            saved_list(&saved, "body", FIRST),
            Some((41.0, 0.0)),
            "{label}"
        );
    }
}

#[test]
fn a_new_list_never_takes_an_id_a_comment_names() {
    let commented = para(
        "30000041",
        &format!(
            r#"<w:commentRangeStart w:id="0"/>{}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>"#,
            run("Remarked")
        ),
    );
    let listed = r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="60"/></w:numPr></w:pPr>"#;
    let comments = format!(
        r#"<w:comments {}><w:comment w:id="0" w:author="Ann">{}</w:comment></w:comments>"#,
        namespaces(),
        para("30000042", &format!("{listed}{}", run("Remark")))
    );
    let source = Package::new(&format!("{commented}{}", body()))
        .part(
            "comments.xml",
            "rIdComments",
            "comments",
            "comments",
            &comments,
        )
        .bytes();
    let doc = open(&source);
    put_on_list(&doc, "body", SECOND, ListKind::Bullet);
    let saved = doc.save_docx().unwrap();
    assert_eq!(saved_list(&saved, "body", SECOND), Some((61.0, 0.0)));
    assert_eq!(parts(&saved.bytes)["word/comments.xml"], comments);
}

#[test]
fn a_new_comment_naming_a_list_is_refused_beside_a_new_list() {
    let comment = |properties: &str| {
        let doc = open(&Package::new(&body()).bytes());
        let content = format!(
            r#"[{{"type":"paragraph","formatting":{properties},"content":[{{"type":"run","content":[{{"type":"text","text":"Note"}}]}}]}}]"#
        );
        doc.add_comment(
            &[StoryRange::new("body", 0, 1)],
            "Reviewer",
            "2026-01-01T00:00:00Z",
            Any::from_json(&content).unwrap(),
        )
        .unwrap();
        put_on_list(&doc, "body", SECOND, ListKind::Bullet);
        doc
    };
    let listed = comment(r#"{"numPr":{"numId":60,"ilvl":0}}"#);
    assert_refused(&listed, Unsupported::Comments, "a comment on a list");
    let saved = comment("{}").save_docx().unwrap();
    assert_eq!(saved_list(&saved, "body", SECOND), Some((2.0, 0.0)));
    let links = &parts(&saved.bytes)[RELATIONSHIPS];
    for target in ["numbering.xml", "comments.xml"] {
        let target = format!(r#"Target="{target}""#);
        assert_eq!(links.matches(&target).count(), 1, "{links}");
    }
}

#[test]
fn a_second_round_adds_a_list_beside_the_one_an_earlier_save_wrote() {
    let first = open(&Package::new(&body()).bytes());
    put_on_list(&first, "body", FIRST, ListKind::Bullet);
    let first = first.save_docx().unwrap();

    let second = open(&first.bytes);
    put_on_list(&second, "body", SECOND, ListKind::Numbered);
    let saved = second.save_docx().unwrap();
    assert_eq!(saved.report.changed_parts, [DOCUMENT, NUMBERING]);
    assert_eq!(saved_list(&saved, "body", FIRST), Some((2.0, 0.0)));
    assert_eq!(saved_list(&saved, "body", SECOND), Some((3.0, 0.0)));

    let (before, after) = (parts(&first.bytes), parts(&saved.bytes));
    let kept = after[NUMBERING].replace(
        r#"<w:num w:numId="3"><w:abstractNumId w:val="1"/></w:num>"#,
        "",
    );
    let start = kept.find(r#"<w:abstractNum w:abstractNumId="1">"#).unwrap();
    let close = "</w:abstractNum>";
    let end = start + kept[start..].find(close).unwrap() + close.len();
    assert_eq!(
        format!("{}{}", &kept[..start], &kept[end..]),
        before[NUMBERING]
    );
}

#[test]
fn a_list_in_a_note_and_a_cell_is_settled_wherever_it_is() {
    let cell = para("30000021", &run("Cell"));
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr></w:tbl>"#
    );
    let noted = para(
        "30000022",
        &format!(
            r#"{}<w:r><w:footnoteReference w:id="2"/></w:r>"#,
            run("Noted")
        ),
    );
    let mark = "<w:r><w:footnoteRef/></w:r>";
    let notes = format!(
        r#"<w:footnotes {}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="2">{}{}</w:footnote></w:footnotes>"#,
        namespaces(),
        para("30000023", &format!("{mark}{}", run("Opening"))),
        para("30000024", &run("Further")),
    );
    let source = Package::new(&format!("{table}{noted}{}", body()))
        .numbering(&numbering())
        .part(
            "footnotes.xml",
            "rIdNotes",
            "footnotes",
            "footnotes",
            &notes,
        )
        .bytes();
    let doc = open(&source);
    put_on_list(&doc, "fn:2", "30000024", ListKind::Numbered);
    put_on_list(&doc, "body:t0:r0c0", "30000021", ListKind::Bullet);

    let saved = doc.save_docx().unwrap();
    assert_eq!(
        saved.report.changed_parts,
        [DOCUMENT, "word/footnotes.xml", NUMBERING]
    );
    let note = saved_list(&saved, "fn:2", "30000024").unwrap();
    let cell = saved_list(&saved, "body:t0:r0c0", "30000021").unwrap();
    assert!(
        note.0 > 1.0 && cell.0 > 1.0 && note != cell,
        "{note:?} {cell:?}"
    );
}

#[test]
fn a_new_list_replaces_the_one_a_style_gives_under_the_id_it_is_marked_with() {
    let listed = styles().replace(
        "<!-- kept -->",
        "<w:style w:type='paragraph' w:styleId='Listed'><w:name w:val='Listed'/><w:pPr><w:numPr><w:numId w:val='1'/></w:numPr></w:pPr></w:style>",
    );
    let styled = para(
        "30000031",
        &format!(
            r#"<w:pPr><w:pStyle w:val="Listed"/></w:pPr>{}"#,
            run("Styled")
        ),
    );
    let source = Package::new(&styled)
        .numbering(&numbering())
        .styles(&listed)
        .bytes();
    let doc = open(&source);
    put_on_list(&doc, "body", "30000031", ListKind::Bullet);

    let saved = doc.save_docx().unwrap();
    assert_eq!(saved_list(&saved, "body", "30000031"), Some((2.0, 0.0)));
    assert!(parts(&saved.bytes)[DOCUMENT].contains(r#"<w:pStyle w:val="Listed"/>"#));
}

#[test]
fn a_first_list_writes_the_relationships_part_a_document_lacks() {
    let source = rebuilt(&Package::new(&body()), |path, xml| {
        (path != RELATIONSHIPS).then(|| (path.to_owned(), xml))
    });
    assert!(!parts(&source).contains_key(RELATIONSHIPS));
    let doc = open(&source);
    put_on_list(&doc, "body", FIRST, ListKind::Bullet);

    let saved = doc.save_docx().unwrap();
    assert_eq!(
        saved.report.changed_parts,
        [TYPES, RELATIONSHIPS, DOCUMENT, NUMBERING]
    );
    assert_eq!(saved_list(&saved, "body", FIRST), Some((2.0, 0.0)));
    let links = &parts(&saved.bytes)[RELATIONSHIPS];
    assert!(links.contains(r#"Id="rId1""#) && links.contains(r#"Target="numbering.xml""#));
}
