//! `Document` adopts the lists and style languages its session save writes.

use betteroffice_docx::{Document, ParseLimits, SaveOptions};
use docx_edit::{EditCtx, EditingDoc, ListKind, seed_from_docx_with_generation};
use sha2::{Digest, Sha256};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORD: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
const FIRST: &str = "1B000001";

fn source(numbering: bool) -> Vec<u8> {
    let mut parts = vec![
        (
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="{W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="{FIRST}"><w:r><w:t>First</w:t></w:r></w:p><w:p w14:paraId="1B000002"><w:r><w:t>Second</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
            ),
        ),
        (
            "word/styles.xml",
            format!(
                r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults></w:styles>"#
            ),
        ),
    ];
    if numbering {
        parts.push((
            "word/numbering.xml",
            format!(
                r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ),
        ));
    }
    let mut types = String::new();
    let mut links = String::new();
    for (path, _) in &parts {
        let name = path.trim_start_matches("word/").trim_end_matches(".xml");
        let kind = if name == "document" {
            "document.main"
        } else {
            links.push_str(&format!(
                r#"<Relationship Id="{name}" Type="{OFFICE}/{name}" Target="{name}.xml"/>"#
            ));
            name
        };
        types.push_str(&format!(
            r#"<Override PartName="/{path}" ContentType="{WORD}.{kind}+xml"/>"#
        ));
    }
    parts.extend([
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{types}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(r#"<Relationships xmlns="{PACKAGE}/relationships">{links}</Relationships>"#),
        ),
    ]);
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A session that joins `source` as `Document::open_collaborative` does.
fn session(source: &[u8], client: u64) -> EditingDoc {
    let generation = format!("{:x}", Sha256::digest(source));
    let hash = u64::from_str_radix(&generation[..16], 16).unwrap() & ((1 << 49) - 1);
    let seeded = EditingDoc::new(((1 << 53) - (1 << 49)) | hash.max(1));
    seed_from_docx_with_generation(&seeded, source, &generation[..32]).unwrap();
    let joined = EditingDoc::new(client);
    joined
        .join_seeded(&seeded, source.to_vec().into(), client)
        .unwrap();
    joined
}

fn update(source: &[u8], list: bool, language: bool) -> Vec<u8> {
    let peer = session(source, 9);
    let before = peer.encode_state_vector_v1();
    let ctx = EditCtx::local("", "");
    if list {
        let attrs = peer
            .ensure_list_definition(&ctx, "body", FIRST, ListKind::Bullet)
            .unwrap();
        for (key, value) in attrs {
            peer.set_paragraph_attr(FIRST, key, value).unwrap();
        }
    }
    if language {
        peer.set_style_language(&ctx, None, r#"{"lang":"sv-SE"}"#)
            .unwrap();
    }
    peer.encode_diff_v1(&before).unwrap()
}

#[test]
fn the_adopted_definitions_are_those_of_the_saved_bytes_on_both_paths() {
    for numbering in [false, true] {
        let source = source(numbering);
        let update = update(&source, true, true);
        let mut document = Document::open_collaborative(&source, 7).unwrap();
        assert!(document.apply_update_v1(&update).unwrap());
        let saved = document.save().unwrap();

        let direct = session(&source, 7);
        direct.apply_update_v1(&update).unwrap();
        let direct = direct.save_docx().unwrap().bytes;
        let parts = |bytes: &[u8]| ooxml_opc::unzip_parts(bytes).unwrap();
        assert_eq!(parts(&saved), parts(&direct), "{numbering}");

        let reopened = Document::open(&saved).unwrap();
        let (model, read) = (document.model(), reopened.model());
        assert_ne!(
            model.styles,
            Document::open(&source).unwrap().model().styles
        );
        assert_eq!(model.styles, read.styles, "{numbering}");
        assert_eq!(model.numbering, read.numbering, "{numbering}");
        assert_eq!(model.relationships, read.relationships, "{numbering}");
        assert_eq!(model.numbering.nums.len(), 1 + usize::from(numbering));
    }
}

#[test]
fn a_model_write_after_a_session_save_keeps_its_list_and_language() {
    for (numbering, list, language) in [
        (false, true, false),
        (true, true, false),
        (true, false, true),
        (true, true, true),
    ] {
        let source = source(numbering);
        let mut document = Document::open_collaborative(&source, 7).unwrap();
        document
            .apply_update_v1(&update(&source, list, language))
            .unwrap();
        let adopted = document.model().clone();
        document.model_mut();
        document.model_mut();

        let report = document
            .save_report_with_options(SaveOptions::default())
            .unwrap();
        assert!(report.whole_model_write);
        let reopened = Document::open(&report.bytes).unwrap();
        let label = format!("{numbering} {list} {language}");
        assert_eq!(reopened.model().numbering, adopted.numbering, "{label}");
        assert_eq!(reopened.model().styles, adopted.styles, "{label}");
    }
}

/// The update `peer` makes setting the default languages to `slots`.
fn language(peer: &EditingDoc, slots: &str) -> Vec<u8> {
    let before = peer.encode_state_vector_v1();
    peer.set_style_language(&EditCtx::local("", ""), None, slots)
        .unwrap();
    peer.encode_diff_v1(&before).unwrap()
}

#[test]
fn a_language_set_cleared_and_restored_is_saved_directly_and_after_a_model_write() {
    let source = source(true);
    let opened = Document::open(&source).unwrap();
    let peer = session(&source, 9);
    let mut updates = Vec::new();
    for (slots, latin) in [
        (r#"{"lang":"sv-SE"}"#, Some("sv-SE")),
        (r#"{"lang":null}"#, None),
        (r#"{"lang":"en-US"}"#, Some("en-US")),
    ] {
        updates.push(language(&peer, slots));
        let mut document = Document::open_collaborative(&source, 7).unwrap();
        for update in &updates {
            assert!(document.apply_update_v1(update).unwrap());
        }
        let direct = document.save().unwrap();
        let adopted = document.model().styles.clone();
        document.model_mut();
        let rewritten = document.save().unwrap();
        for bytes in [&direct, &rewritten] {
            let reopened = Document::open(bytes).unwrap();
            assert_eq!(reopened.model().styles, adopted, "{slots}");
        }
        let defaults = adopted.as_ref().unwrap().doc_defaults.as_ref().unwrap();
        let run = defaults.r_pr.as_ref();
        let language = run.and_then(|run| run.language.as_ref());
        let read = language.and_then(|language| language.latin.as_deref());
        assert_eq!(read, latin, "{slots}");
        if latin == Some("en-US") {
            assert_eq!(adopted, opened.model().styles);
            assert_eq!(
                ooxml_opc::unzip_parts(&direct).unwrap(),
                ooxml_opc::unzip_parts(&source).unwrap()
            );
        }
    }
}

#[test]
fn a_new_numbering_relationship_is_adopted_under_the_limits_the_document_opened_with() {
    let default = ParseLimits::default();
    let limits = ParseLimits {
        max_attribute_bytes: 2 * default.max_attribute_bytes,
        ..default.clone()
    };
    let link = format!(
        r#"<Relationship Id="far" Type="{OFFICE}/hyperlink" Target="https://example.test/{}" TargetMode="External"/></Relationships>"#,
        "x".repeat(default.max_attribute_bytes)
    );
    let parts: Vec<_> = ooxml_opc::unzip_parts(&source(false))
        .unwrap()
        .into_iter()
        .map(|(path, bytes)| {
            if path != "word/_rels/document.xml.rels" {
                return (path, bytes);
            }
            let xml = String::from_utf8(bytes).unwrap();
            (path, xml.replace("</Relationships>", &link).into_bytes())
        })
        .collect();
    let source = ooxml_opc::rezip_parts(&parts).unwrap();
    assert!(Document::open(&source).is_err());

    let mut document = Document::open_collaborative_with_limits(&source, 7, &limits).unwrap();
    let held = document.model().relationships.len();
    let shared = document.encode_state_as_update_v1().unwrap();
    let peer = EditingDoc::new(9);
    peer.apply_update_v1(&shared).unwrap();
    let before = peer.encode_state_vector_v1();
    let attrs = peer
        .ensure_list_definition(&EditCtx::local("", ""), "body", FIRST, ListKind::Bullet)
        .unwrap();
    for (key, value) in attrs {
        peer.set_paragraph_attr(FIRST, key, value).unwrap();
    }
    document
        .apply_update_v1(&peer.encode_diff_v1(&before).unwrap())
        .unwrap();
    assert_eq!(document.model().relationships.len(), held + 1);
    let saved = document.save().unwrap();
    let reopened = Document::open_collaborative_with_limits(&saved, 7, &limits).unwrap();
    assert_eq!(
        document.model().relationships,
        reopened.model().relationships
    );
}
