use docx_parse::paragraph::ParagraphContent;
use serde_json::{Value, json};

use super::*;

fn mark(kind: Kind, id: u32, at: u32) -> Mark {
    let place = Place { at, text_at: at };
    Mark { kind, id, place }
}

fn content(value: Value) -> Vec<ParagraphContent> {
    serde_json::from_value(value).unwrap()
}

fn text(text: &str) -> Value {
    json!({ "type": "run", "content": [{ "type": "text", "text": text }] })
}

#[test]
fn markers_cut_runs_and_tracked_changes_at_utf16_offsets() {
    let info = json!({ "id": 9.0, "author": "Ann" });
    let inserted =
        |content: Value| json!({ "type": "insertion", "info": info, "content": [content] });
    let source = json!([text("a𝒳b"), inserted(text("cde"))]);
    let marks = [mark(Kind::Start, 1, 3), mark(Kind::End, 1, 5)];
    let placed = with_markers(content(source.clone()), &marks, &BTreeMap::new()).unwrap();
    assert_eq!(
        serde_json::to_value(placed).unwrap(),
        json!([
            text("a𝒳"),
            { "type": "commentRangeStart", "id": 1.0 },
            text("b"),
            inserted(text("c")),
            { "type": "commentRangeEnd", "id": 1.0 },
            inserted(text("de"))
        ])
    );
    for at in [2, 8] {
        let marks = [mark(Kind::Start, 1, at)];
        assert!(
            with_markers(content(source.clone()), &marks, &BTreeMap::new()).is_none(),
            "{at}"
        );
    }
}

#[test]
fn ranges_at_one_offset_close_before_carets_and_new_ranges() {
    let marks = [
        mark(Kind::Start, 1, 4),
        mark(Kind::Start, 2, 4),
        mark(Kind::End, 2, 4),
        mark(Kind::End, 3, 4),
        mark(Kind::Reference, 3, 4),
    ];
    let order: Vec<_> = browser_order(&marks)
        .iter()
        .map(|mark| (mark.kind, mark.id))
        .collect();
    assert_eq!(
        order,
        [
            (Kind::End, 3),
            (Kind::Start, 2),
            (Kind::End, 2),
            (Kind::Start, 1)
        ]
    );
}
