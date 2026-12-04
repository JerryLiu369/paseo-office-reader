# Paseo Office Reader (`paseo-office-reader`)

[简体中文](./README_zh.md)

A fast, native Office & PDF reader plugin for [Paseo](https://paseo.sh) supporting **PDF** (`.pdf`), **Word** (`.docx`, `.doc`), **Excel** (`.xlsx`, `.xls`), and **PowerPoint** (`.pptx`, `.ppt`).

## Supported Formats

| Format | Extensions | Rendering / Parsing Engine |
| :--- | :--- | :--- |
| **PDF** | `.pdf` | Native Poppler (`pdfinfo`, `pdftoppm`, `pdftotext`) |
| **Word** | `.docx`, `.doc` | LibreOffice (`soffice`) -> PDF + Poppler (Windows MS Office COM fallback; lightweight XML/text fallback) |
| **Excel** | `.xlsx`, `.xls` | Native zero-dependency ZIP+XML parser for `.xlsx`; LibreOffice `.xlsx` conversion for `.xls` |
| **PowerPoint** | `.pptx`, `.ppt` | LibreOffice (`soffice`) -> PDF + Poppler (Windows MS Office COM fallback; lightweight XML/text fallback) |

## Architecture Highlights

- **Native LibreOffice + Poppler (Zero Heavy WASM)**: Uses native `soffice` and Poppler C++ binaries on the Paseo daemon host for accurate fonts, equations (OMML), tables, and slide layouts without bundling multi-megabyte WASM runtimes.
- **Persistent Disk PDF Cache**: Converted PDFs are cached in `~/.paseo/cache/office-reader/` (256 MB LRU cap, keyed by `path + size + mtimeMs`) so reopening documents across daemon restarts is instant.
- **Continuous Vertical Scroll + Lazy Viewport Loading + Adjacent Pre-Rendering**: Smooth continuous vertical page scrolling that renders visible pages on demand via `pdftoppm -jpeg` while pre-rendering adjacent pages (`N+1`, `N+2`, `N-1`) in the background using a 64-page in-memory LRU cache.
- **Transparent Selectable Text Layer (`pdftotext -bbox-layout`)**: Overlays word-level bounding boxes aligned with each rendered page so users can drag-select and copy text directly from PDF, Word, and PowerPoint previews.
- **Native High-Speed `.xlsx` Parser**: Zero-dependency ZIP + XML spreadsheet parser supporting sheet tabs, shared/inline strings, column widths, merged cells, and windowed row pagination without requiring LibreOffice.
- **Automatic Lightweight Fallback with Explicit Badge**: If LibreOffice (`soffice`) is missing, times out, or fails to convert a file, Office Reader automatically switches to a fast XML/text structure preview and displays an explicit fallback badge in the viewer.

## Requirements & Dependency Installation

### Linux (Ubuntu / Debian)

```bash
sudo apt update
sudo apt install -y libreoffice libreoffice-math poppler-utils fonts-noto-cjk
```

### macOS

```bash
brew install --cask libreoffice
brew install poppler
```

> Office Reader automatically probes `PATH` as well as `/Applications/LibreOffice.app/Contents/MacOS/soffice`, `/opt/homebrew/bin`, and `/usr/local/bin`.

### Windows

```powershell
winget install TheDocumentFoundation.LibreOffice
```

Install Poppler for Windows (for example via `winget` or a Poppler release archive) and ensure `pdfinfo.exe`, `pdftoppm.exe`, and `pdftotext.exe` are in `PATH` or configured via `OFFICE_READER_POPPLER_DIR`.

- Office Reader automatically probes `PATH`, `C:\Program Files\LibreOffice\program\soffice.exe`, and `C:\Program Files (x86)\LibreOffice\program\soffice.exe`.
- **MS Office COM Fallback (Windows)**: When `soffice` is unavailable on Windows, Office Reader automatically attempts to export `.docx`/`.doc` and `.pptx`/`.ppt` to PDF via PowerShell COM automation (`Word.Application` / `PowerPoint.Application`) with strict timeouts and `try/finally` COM object cleanup, falling back to the lightweight preview if Microsoft Office is not installed or fails.

> **Platform Testing Note:** Linux (`ubuntu` / `arm64` with LibreOffice + Poppler) is verified in production. The macOS and Windows path probing and Windows MS Office COM fallback paths are covered by unit tests on Linux, and have **not yet been tested on physical macOS or Windows machines**.

### Optional Environment Variables

| Variable | Description |
| :--- | :--- |
| `OFFICE_READER_SOFFICE` | Explicit path to the `soffice` binary |
| `OFFICE_READER_POPPLER_DIR` | Directory containing `pdfinfo`, `pdftoppm`, and `pdftotext` |
| `PASEO_OFFICE_READER_CACHE_DIR` | Custom disk cache directory (default: `~/.paseo/cache/office-reader`) |
| `PASEO_OFFICE_READER_MAX_CACHE_BYTES` | Max disk cache size in bytes (default: `268435456` / 256 MB) |

## Installing in Paseo

### Option 1: Install from Local Directory (Recommended for Development)

```bash
git clone https://github.com/JerryLiu369/paseo-office-reader.git
cd paseo-office-reader
npm install
paseo plugin install "$(pwd)"
```

### Option 2: Install via GitHub

```bash
paseo plugin add JerryLiu369/paseo-office-reader
```

Verify the plugin is running:

```bash
paseo plugin ls
```

## Development & Testing

```bash
npm run typecheck
npm test
```

## Comparison & FAQ

### Native LibreOffice + Poppler vs. Heavy WASM Viewers

| Aspect | Paseo Office Reader (Native) | Heavy Browser/WASM Viewers |
| :--- | :--- | :--- |
| **Inline Equations & Layout** | Native `soffice` + `libreoffice-math` preserves OMML formulas, complex tables, and slide layouts | Often drops or misaligns OMML equations and CJK fonts |
| **Bundle & Memory Footprint** | Lightweight plugin; delegates rendering to host C++ binaries | Bundles 10–40 MB WASM runtimes into the client |
| **Persistent Disk Cache** | Caches converted PDFs in `~/.paseo/cache/office-reader/` (256 MB LRU) across daemon restarts | Re-parses documents from scratch on reload |
| **Scroll & Text Selection** | Continuous vertical scroll with `pdftotext -bbox-layout` selectable text overlay | Often paginated-only or canvas-only without native drag-select |
| **Fallback Behavior** | Zero-dependency native `.xlsx` parser and automatic XML/text fallback with explicit badge | Fails completely if WASM initialization fails |

### FAQ

- **Does it work without LibreOffice?** Yes. `.pdf` files only need Poppler, `.xlsx` spreadsheets use a built-in zero-dependency ZIP+XML parser, and `.docx`/`.pptx` automatically fall back to a lightweight XML/text preview (or MS Office COM on Windows) when `soffice` is not installed.
- **Is any document data uploaded?** No. All conversion, rendering, and caching happen locally on your Paseo daemon host.

## License

[MIT](./LICENSE) © 2026 JerryLiu369
