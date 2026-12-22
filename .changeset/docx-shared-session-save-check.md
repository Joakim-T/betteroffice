---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Native session saves now write plain text edits in table cells, content controls and paragraphs that end a section. Standalone Rust `Document` edits now keep a bookmark around or before a plain paragraph's text; collaborative documents and recovered sessions refuse them.
