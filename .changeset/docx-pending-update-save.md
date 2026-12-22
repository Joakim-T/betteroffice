---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

Native session saves now fail with `SessionSaveError::PendingUpdate` while remote changes wait for missing dependencies, instead of saving a document without them.
