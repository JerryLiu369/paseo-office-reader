# Office Reader

Native PDF, Word (`.docx`/`.doc`), Excel (`.xlsx`/`.xls`), and PowerPoint (`.pptx`/`.ppt`) preview plugin for Paseo.

- **Full-fidelity Word/PPT/PDF**: Native LibreOffice + Poppler (`pdfinfo` / `pdftoppm` / `pdftotext`)
- **Persistent Disk Cache**: `~/.paseo/cache/office-reader/` (256 MB LRU)
- **Instant Page Flipping**: 64-page memory LRU + priority background pre-rendering (`N+1`, `N+2`, `N-1`)
- **Native Excel**: Fast zero-dependency `.xlsx` ZIP/XML parser with sheet tabs and row pagination
- **Graceful Fallback**: Automatic lightweight XML/text preview with explicit fallback banner if LibreOffice is unavailable or fails
