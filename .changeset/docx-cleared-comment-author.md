---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Clearing a comment's author now saves as an empty author instead of reopening as "Unknown". Untouched source comments without an author keep their markup when another comment is added or removed.
