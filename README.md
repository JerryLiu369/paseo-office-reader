# Paseo Office Reader (`paseo-office-reader`)

[简体中文](./README_zh.md)

A fast, native Office & PDF reader plugin for [Paseo](https://paseo.sh) supporting **PDF** (`.pdf`), **Word** (`.docx`, `.doc`), **Excel** (`.xlsx`, `.xls`), and **PowerPoint** (`.pptx`, `.ppt`).

## Zero-Dependency Out-of-the-Box vs. Optional System Dependencies

Office Reader works out of the box without any external binaries, and progressively unlocks higher-fidelity rendering and faster image compression when optional system tools are present:

- **Zero-Dependency Out-of-the-Box Capabilities**:
  - **`.xlsx` Spreadsheets**: Built-in pure JS ZIP+XML parser with sheet tabs, column widths, merged cells, and windowed pagination.
  - **`.docx` / `.pptx` / `.doc` / `.ppt`**: Automatic lightweight XML/text preview fallback when LibreOffice (`soffice`) is not installed.
  - **Native Vector PDF (`<= 5 MiB`)**: Renders directly via Paseo's native `<DocumentFrame>` (`file.url()`) on Web, Desktop, and iOS/iPadOS.
- **Optional System Dependencies (Never Blocks Startup)**:
  - **`LibreOffice` (`soffice`) + `poppler-utils` (`pdfinfo`, `pdftoppm`, `pdftotext`)**: Enables full-fidelity layout rendering (fonts, OMML equations, tables, slides), paged streaming, full-text search, and selectable text layers. If missing, the plugin automatically degrades to the pure JS/XML preview with an explicit fallback banner.
  - **`cwebp` (`webp` package)**: Purely optional WebP accelerator for paged image streaming (~47% smaller payloads than JPEG). If `cwebp` is missing or fails, it automatically and seamlessly falls back to `pdftoppm -jpeg`.

## Dual-Track Architecture (`v0.1.6`)

- **Track A — Native Vector `<DocumentFrame>` (`<= 5 MiB`)**:
  - Native `.pdf` files `<= 5 MiB` on Web, Desktop, and iOS/iPadOS (via `file.url()` or `blob:` RPC fallback on Web).
  - Converted Word/PowerPoint PDFs `<= 5 MiB` on Web (via `getDocumentPdf` RPC + `Blob` URL, automatically revoked on unmount/switch).
  - Includes a compact **Vector / Paged** toolbar toggle; clicking Search automatically switches smoothly to Paged mode.
- **Track B — Paged Streaming with 2-Stage Progressive Rendering**:
  - Used for PDFs `> 5 MiB`, Android, iOS/iPadOS Office documents, or when manually toggled to **Paged** mode.
  - **2-Stage Instant Preview**: Immediately fetches a lightweight `54 DPI` preview (~15–35 KB) while concurrently rendering the crisp target-DPI image, eliminating blank white flashes during scrolling or zooming.
  - **WebP + Automatic JPEG Fallback**: Pipes `pdftoppm` output directly into `cwebp` when available, and seamlessly falls back to `pdftoppm -jpeg` otherwise.

## Supported Formats

| Format | Extensions | Rendering / Parsing Engine |
| :--- | :--- | :--- |
| **PDF** | `.pdf` | Native Vector `<DocumentFrame>` (`<= 5 MiB`) or Poppler (`pdfinfo`, `pdftoppm`, `pdftotext`) |
| **Word** | `.docx`, `.doc` | LibreOffice (`soffice`) -> PDF + Vector/Poppler (Windows MS Office COM fallback; zero-dependency XML/text fallback) |
| **Excel** | `.xlsx`, `.xls` | Zero-dependency native ZIP+XML parser for `.xlsx`; LibreOffice `.xlsx` conversion for `.xls` |
| **PowerPoint** | `.pptx`, `.ppt` | LibreOffice (`soffice`) -> PDF + Vector/Poppler (Windows MS Office COM fallback; zero-dependency XML/text fallback) |

## Optional Dependency Installation

### Linux (Ubuntu / Debian)

```bash
sudo apt update && sudo apt install -y libreoffice libreoffice-math poppler-utils webp fonts-noto-cjk
```

### macOS (Homebrew)

```bash
brew install --cask libreoffice && brew install poppler webp
```

> Office Reader automatically probes `PATH` as well as `/Applications/LibreOffice.app/Contents/MacOS/soffice`, `/opt/homebrew/bin`, and `/usr/local/bin`.

### Windows

```powershell
winget install TheDocumentFoundation.LibreOffice
```

Install Poppler for Windows (and optionally `cwebp`) and ensure `pdfinfo.exe`, `pdftoppm.exe`, and `pdftotext.exe` are in `PATH` or configured via `OFFICE_READER_POPPLER_DIR`.

- Office Reader automatically probes `PATH`, `C:\Program Files\LibreOffice\program\soffice.exe`, and `C:\Program Files (x86)\LibreOffice\program\soffice.exe`.
- **MS Office COM Fallback (Windows)**: When `soffice` is unavailable on Windows, Office Reader automatically attempts to export `.docx`/`.doc` and `.pptx`/`.ppt` to PDF via PowerShell COM automation (`Word.Application` / `PowerPoint.Application`), falling back to the lightweight preview if Microsoft Office is not installed or fails.

### Optional Environment Variables

| Variable | Description |
| :--- | :--- |
| `OFFICE_READER_SOFFICE` | Explicit path to the `soffice` binary |
| `OFFICE_READER_POPPLER_DIR` | Directory containing `pdfinfo`, `pdftoppm`, and `pdftotext` |
| `PASEO_OFFICE_READER_CWEBP` | Explicit path to `cwebp` (set to `none` to force JPEG fallback) |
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

## License

[MIT](./LICENSE) © 2026 JerryLiu369
