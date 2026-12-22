use docx_parse::serializer::{
    S13PreparedParts, S13SaveRequest, prepare_docx_s13_parts, read_written_package,
};
use docx_parse::{ParseError, ParseLimits, note_part_path, parse_docx_s9_wire};
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

type Parts = Vec<(String, Vec<u8>)>;

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DECOY: &str = "Decoy";

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let entries: String = entries
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
        })
        .collect();
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
    )
}

fn paragraph(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn notes(kind: &str, content: &str) -> String {
    format!("<w:{kind}s {W}>{content}</w:{kind}s>")
}

fn note(kind: &str, id: u32, content: &str) -> String {
    format!(r#"<w:{kind} w:id="{id}">{content}</w:{kind}>"#)
}

/// A package whose main document has the relationships `entries`, beside the parts `stories`.
fn package(entries: &[(&str, &str, &str)], stories: &[(&str, String)]) -> Parts {
    let overrides: String = stories
        .iter()
        .filter(|(path, _)| path.ends_with(".xml"))
        .map(|(path, _)| format!(r#"<Override PartName="/{path}" ContentType="application/xml"/>"#))
        .collect();
    let mut parts: Parts = [
        (
            "[Content_Types].xml",
            format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{overrides}</Types>"#),
        ),
        (
            "word/document.xml",
            format!("<w:document {W}><w:body>{}</w:body></w:document>", paragraph("Body")),
        ),
        ("word/_rels/document.xml.rels", relationships(entries)),
    ]
    .into_iter()
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
    .collect();
    parts.extend(
        stories
            .iter()
            .map(|(path, xml)| ((*path).to_owned(), xml.clone().into_bytes())),
    );
    parts
}

fn part<'a>(parts: &'a [(String, Vec<u8>)], path: &str) -> &'a str {
    let (_, xml) = parts.iter().find(|(part, _)| part == path).unwrap();
    std::str::from_utf8(xml).unwrap()
}

/// The save of `parts` as `edit` changes its model, the body kept as its source and `path`
/// spliced by `plan`.
fn save(
    parts: &[(String, Vec<u8>)],
    path: &str,
    mut plan: Value,
    edit: impl FnOnce(&mut Value),
) -> Result<S13PreparedParts, ParseError> {
    let model = read_written_package(parts, &ParseLimits::default()).unwrap();
    plan["part"] = json!(path);
    plan["sha256"] = json!(format!("{:x}", Sha256::digest(part(parts, path))));
    let mut request = json!({
        "determinism": { "seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z" },
        "document": { "content": model.document.content },
        "headerEntries": model.header_entries,
        "footnotes": model.footnotes,
        "endnotes": model.endnotes,
        "footnoteSeparators": model.footnote_separators,
        "endnoteSeparators": model.endnote_separators,
        "relationshipEntries": model.relationship_entries,
        "options": { "updateModifiedDate": false },
        "paragraphIds": {
            "patchedParts": [{ "part": "word/document.xml" }],
            "splicedParts": [plan]
        }
    });
    edit(&mut request);
    let request: S13SaveRequest = serde_json::from_value(request).unwrap();
    prepare_docx_s13_parts(request, parts, None)
}

fn replace_text(value: &mut Value, from: &str, to: &str) {
    match value {
        Value::Object(object) => {
            if object.get("text").and_then(Value::as_str) == Some(from) {
                object.insert("text".to_owned(), json!(to));
            }
            object
                .values_mut()
                .for_each(|child| replace_text(child, from, to));
        }
        Value::Array(items) => items
            .iter_mut()
            .for_each(|child| replace_text(child, from, to)),
        _ => {}
    }
}

/// Asserts that `saved` wrote only `path`, spliced and with nothing kept, and returns its XML.
fn only_part(saved: S13PreparedParts, path: &str) -> String {
    assert_eq!(saved.whole, Vec::<String>::new());
    assert!(saved.report.kept_unchanged.is_empty());
    let [(written, xml)] = <[_; 1]>::try_from(saved.written).unwrap();
    assert_eq!(written, path);
    String::from_utf8(xml).unwrap()
}

#[test]
fn edits_in_several_notes_keep_the_rest_of_their_related_part() {
    let source = notes(
        "footnote",
        &[
            r#"<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>"#,
            r#"<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>"#,
            &note("footnote", 7, &format!(r#"<w:bookmarkStart w:id="3" w:name="mark"/>{}<w:bookmarkEnd w:id="3"/>"#, paragraph("Seven"))),
            &note("footnote", 4, &format!("{}{}", paragraph("Four"), paragraph("Dropped"))),
            &note("footnote", 9, "<w:p w:rsidR='00ABCDEF'><w:r><w:rPr><w:noProof/></w:rPr><w:t>Nine</w:t></w:r></w:p>"),
        ]
        .concat(),
    );
    let parts = package(
        &[("rIdNotes", "footnotes", "notes/Foot.xml")],
        &[
            ("word/notes/foot.xml", source.clone()),
            (
                "word/footnotes.xml",
                notes("footnote", &note("footnote", 7, &paragraph(DECOY))),
            ),
        ],
    );
    let plan = json!({
        "paragraphs": [0, 1, 2, 3, 5], "changed": [2], "inserted": [{ "after": 3 }], "removed": [4]
    });

    let saved = save(&parts, "word/notes/foot.xml", plan, |request| {
        assert!(request["footnotes"][0]["verbatimXml"].is_string());
        replace_text(&mut request["footnotes"], "Seven", "Edited seven");
        request["footnotes"][1]["content"][1] = json!({
            "type": "paragraph",
            "content": [{ "type": "run", "content": [{ "type": "text", "text": "Added" }] }]
        });
    })
    .unwrap();

    assert_eq!(
        only_part(saved, "word/notes/foot.xml"),
        source
            .replace("Seven", "Edited seven")
            .replace("Dropped", "Added")
    );
}

#[test]
fn swapped_note_parts_are_each_read_and_written_at_their_own_path() {
    let footnotes = notes("footnote", &note("footnote", 1, &paragraph("Foot")));
    let parts = package(
        &[
            ("rIdFoot", "footnotes", "endnotes.xml"),
            ("rIdEnd", "endnotes", "footnotes.xml"),
        ],
        &[
            ("word/endnotes.xml", footnotes.clone()),
            (
                "word/footnotes.xml",
                notes("endnote", &note("endnote", 1, &paragraph("End"))),
            ),
        ],
    );
    let plan = json!({ "paragraphs": [0], "changed": [0] });

    let saved = save(&parts, "word/endnotes.xml", plan, |request| {
        replace_text(&mut request["footnotes"], "Foot", "Edited foot");
        request["paragraphIds"]["patchedParts"]
            .as_array_mut()
            .unwrap()
            .push(json!({ "part": "word/footnotes.xml" }));
    })
    .unwrap();

    assert_eq!(
        only_part(saved, "word/endnotes.xml"),
        footnotes.replace("Foot", "Edited foot")
    );
}

#[test]
fn notes_a_relationship_does_not_reach_are_neither_read_nor_written() {
    let decoy = notes("footnote", &note("footnote", 1, &paragraph(DECOY)));
    let malformed = format!("<w:footnotes {W}><w:p></w:footnotes>");
    let other = notes("footnote", &note("footnote", 1, &paragraph("Other")));
    let missing = ("rIdNotes", "footnotes", "missing.xml");
    let unsafe_target = ("rIdNotes", "footnotes", "../../footnotes.xml");
    let unreadable = ("rIdNotes", "footnotes", "other.xml");
    let usual = ("rIdUsual", "footnotes", "footnotes.xml");
    for (entries, other) in [
        (vec![missing], None),
        (vec![unsafe_target], None),
        (vec![unreadable], Some(malformed)),
        (vec![usual, unreadable], Some(other)),
    ] {
        let mut stories = vec![("word/footnotes.xml", decoy.clone())];
        stories.extend(other.map(|xml| ("word/other.xml", xml)));
        let parts = package(&entries, &stories);
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let package = parse_docx_s9_wire(&bytes, Default::default())
            .unwrap()
            .document
            .package;
        assert_eq!(package.footnotes, Some(Vec::new()), "{entries:?}");
        let related: Vec<_> = package
            .relationship_entries
            .iter()
            .map(|(_, relationship)| relationship)
            .collect();
        assert_ne!(
            note_part_path(&parts, "word/document.xml", related, true),
            Some("word/footnotes.xml"),
            "{entries:?}"
        );

        let plan = json!({ "paragraphs": [0], "changed": [0] });
        let saved = save(&parts, "word/document.xml", plan, |request| {
            request["paragraphIds"]["patchedParts"] = json!([]);
            replace_text(&mut request["document"], "Body", "Edited body");
        })
        .unwrap();
        assert!(only_part(saved, "word/document.xml").contains("Edited body"));
    }
}

#[test]
fn notes_without_a_single_related_part_refuse_to_save() {
    let decoy = notes("footnote", &note("footnote", 1, &paragraph(DECOY)));
    let parts = package(
        &[("rIdNotes", "footnotes", "../../footnotes.xml")],
        &[("word/footnotes.xml", decoy)],
    );
    let plan = json!({ "paragraphs": [0], "changed": [0] });

    let error = save(&parts, "word/footnotes.xml", plan, |request| {
        request["footnotes"] = json!([{
            "type": "footnote", "id": 1, "noteType": "normal", "content": []
        }]);
    })
    .unwrap_err();

    assert!(
        error.to_string().contains("no single footnotes part"),
        "{error}"
    );
}

#[test]
fn a_shared_header_part_is_written_once_from_its_only_edited_entry() {
    let kept = concat!(
        "<w:p w:rsidR='00ABCDEF'><w:fldSimple w:instr=\" PAGE \"><w:r><w:t>1</w:t></w:r></w:fldSimple>",
        "<w:hyperlink r:id=\"rIdLink\"><w:r><w:rPr><w:noProof/></w:rPr><w:t>Link</w:t></w:r></w:hyperlink></w:p>"
    );
    let source = format!("<w:hdr {W}>{}{kept}</w:hdr>", paragraph("Band"));
    let links = relationships(&[("rIdLink", "hyperlink", "https://example.com/")])
        .replace("/>", r#" TargetMode="External"/>"#);
    let parts = package(
        &[
            ("rIdA", "header", "bands/Header1.xml"),
            ("rIdB", "header", "/word/bands/header1.xml"),
        ],
        &[
            ("word/bands/header1.xml", source.clone()),
            ("word/bands/_rels/header1.xml.rels", links),
        ],
    );
    let save_bands = |bands: [&str; 2]| {
        let plan = json!({ "paragraphs": [0, 1], "changed": [0] });
        save(&parts, "word/bands/header1.xml", plan, |request| {
            for (entry, band) in bands.into_iter().enumerate() {
                replace_text(&mut request["headerEntries"][entry], "Band", band);
            }
        })
    };

    for bands in [
        ["Edited band", "Band"],
        ["Band", "Edited band"],
        ["Edited band", "Edited band"],
    ] {
        assert_eq!(
            only_part(save_bands(bands).unwrap(), "word/bands/header1.xml"),
            source.replace("Band", "Edited band"),
            "{bands:?}"
        );
    }
    let error = save_bands(["One band", "Another band"]).unwrap_err();
    assert!(error.to_string().contains("different stories"), "{error}");
}
