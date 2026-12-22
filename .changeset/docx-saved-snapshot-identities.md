---
'@betteroffice/python-docx': minor
'@betteroffice/rust-crates': patch
---

Adds `EditSession.record_saved_snapshot`, which publishes a snapshot's paragraph, comment and revision IDs so later saves keep them, and refuses stale or foreign snapshots without changing the session. `content_sequence` tells unpublished edits from that bookkeeping.
