# Contributing to SheetToSearch

Thank you for helping make Google Drive & link search simpler for everyone!

## Principles
1. **Zero external backend:** Everything runs via Google Apps Script (`Code.gs` + `Index.html`) with a private Google Sheet (`SheetToSearch — data`) as the index.
2. **Shortform & dimension intelligence:** Keep search typo-tolerant and extensible through the Sheet's `Rules` tab (`shortform`, `group`, `size`, `tag`).
3. **One scan, dual value:** Keep Drive Search and Storage Analytics cleanly powered by the same incremental scan without altering or deleting user files in Drive.
4. **Google Apps Script HTML rule:** Never use `//` single-line comments or unescaped `'https://'` literals inside inline `<script>` tags in `Index.html` (`HtmlService` can fail or misparse). Always use `/* comments */` and `'https:' + '/' + '/'`.
5. **Sample data hygiene:** Use only fictional company/project names in `/templates/` and demo arrays.
