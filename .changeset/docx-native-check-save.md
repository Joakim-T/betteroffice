---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

Adds `check_save` to `EditingDoc` and `EditSessionCore`, which reports what a native save would change or why it would be refused, without saving. Native saves that would write invalid XML now fail with `SessionSaveError::InvalidXml`.
