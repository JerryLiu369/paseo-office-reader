# Paseo Office Reader (`paseo-office-reader`)

A fast, clean-room, MIT-licensed document preview plugin for [Paseo](https://paseo.sh) supporting **PDF** (`.pdf`), **Word** (`.docx`, `.doc`), **Excel** (`.xlsx`, `.xls`), and **PowerPoint** (`.pptx`, `.ppt`).

## Requirements

Office Reader uses native system binaries on the Paseo daemon host for high-fidelity, zero-WASM rendering:

- **LibreOffice** (`soffice`) — required for full-fidelity rendering of `.docx`, `.doc`, `.pptx`, `.ppt`, and `.xls`
- **Poppler** (`pdfinfo`, `pdftoppm`, `pdftotext`) — required for fast C++ PDF page rendering and text search

> **Graceful Fallback:** If `soffice` is not installed, times out, or fails to convert a file, Office Reader displays a clear fallback badge (`已回退轻量预览 · LibreOffice 不可用/转换失败`) and automatically switches to a fast, lightweight XML/text structure preview. Native `.xlsx` parsing works without LibreOffice.

### Installing Dependencies (Ubuntu / Debian)

```bash
sudo apt-get update
sudo apt-get install -y libreoffice libreoffice-math poppler-utils fonts-noto-cjk
```

## Architecture

- **Word & PowerPoint (`.docx`, `.doc`, `.pptx`, `.ppt`)**:
  - Converts to PDF via `soffice --headless --convert-to pdf` with isolated per-invocation `-env:UserInstallation=file:///tmp/office-reader-lo-<uuid>` profiles to prevent lock contention under concurrency.
  - Persists converted PDFs in `~/.paseo/cache/office-reader/` indexed by `path + size + mtimeMs` with a 256 MB LRU disk cap — surviving daemon restarts for instant re-opening.
- **PDF Rendering (`.pdf` & converted PDFs)**:
  - Uses `pdfinfo` for page count/dimensions and `pdftoppm -jpeg` streaming to stdout.
  - Server-side 64-page in-memory LRU cache + priority render queue (interactive page flips preempt low-priority background pre-rendering of `N+1`, `N+2`, `N-1`).
  - Full-document search and single-page text copy via `pdftotext`.
- **Excel (`.xlsx`, `.xls`)**:
  - Zero-dependency native ZIP + XML parser for `.xlsx` (sheet tabs, shared strings, inline strings, column widths, merged cells, windowed row pagination).
  - `.xls` falls back to LibreOffice `.xlsx` conversion (disk-cached) or lightweight text preview.

## Installation

```bash
git clone https://github.com/<your-org>/paseo-office-reader.git
cd paseo-office-reader
npm install
paseo plugin install "$(pwd)"
```

## Development & Testing

```bash
npm run typecheck
npm test
```

## License

MIT
