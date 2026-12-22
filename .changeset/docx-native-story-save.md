---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Native saves and collaborative sessions now write text and paragraph edits in existing headers, footers, footnotes and endnotes, tracked changes included. Conflicting edits to a shared header, and adding or removing a whole note, are still refused.
