# Paseo Office Reader（`paseo-office-reader`）

[English](./README.md)

适用于 [Paseo](https://paseo.sh) 的高速原生 Office 与 PDF 阅读器插件，支持 **PDF**（`.pdf`）、**Word**（`.docx`、`.doc`）、**Excel**（`.xlsx`、`.xls`）与 **PowerPoint**（`.pptx`、`.ppt`）。

## 零依赖开箱即用 vs. 可选系统依赖

Office Reader 无需任何外部二进制即可开箱运行；当宿主机安装可选系统依赖时，会自动解锁原版式高清渲染与更高压缩比的 WebP 传输：

- **零依赖开箱即用能力**：
  - **`.xlsx` 表格**：内置纯 JS ZIP+XML 原生解析器，支持多工作表切换、列宽、合并单元格与窗口化分页加载。
  - **`.docx` / `.pptx` / `.doc` / `.ppt`**：未安装 LibreOffice（`soffice`）时自动降级到纯 JS/XML 轻量预览，并展示明确的状态提示，绝不卡死。
  - **原生矢量 PDF（`<= 5 MiB`）**：在 Web / Desktop / iOS 端直接通过 Paseo 原生 `<DocumentFrame>`（`file.url()`）渲染。
- **可选系统依赖（缺失时自动无缝降级）**：
  - **`LibreOffice`（`soffice`）+ `poppler-utils`（`pdfinfo`、`pdftoppm`、`pdftotext`）**：用于原版式高保真渲染（字体、OMML 公式、复杂表格、幻灯片）、分页流式浏览、全文搜索与透明划词复制层；缺失时自动降级到纯 JS/XML 提取。
  - **`cwebp`（`webp` 包）**：纯可选的 WebP 图像编码加速件（分页图片体积较 JPEG 减小约 47%）；缺失或编码失败时自动无缝回退到 `pdftoppm -jpeg`。

## 双轨架构（`v0.1.6`）

- **轨道 A — 原生矢量 `<DocumentFrame>`（`<= 5 MiB`）**：
  - 原生 `.pdf` 文件 `<= 5 MiB` 时，在 Web / Desktop / iOS（iPad）端直接使用原生矢量视图（`file.url()`，Web 端不可用时退回 `blob:` RPC）。
  - Word / PPT 转出的 PDF `<= 5 MiB` 时，在 Web 端通过 `getDocumentPdf` RPC + `Blob` URL 渲染，并在卸载/切换文档/切回分页时彻底 `URL.revokeObjectURL` 释放内存。
  - 工具栏提供简洁的 **矢量 / 分页** 切换按钮；在矢量模式下点击搜索或输入搜索词时，自动平滑切换至分页模式。
- **轨道 B — 按页流式渲染（WebP + 54 DPI 两段式秒出）**：
  - 用于 `> 5 MiB` 巨型 PDF、Android 端、iPad 查看 Office 文档，或用户手动切到「分页」模式。
  - **两段式渐进渲染**：可视页面先以最高优先级拉取 `54 DPI` 极轻预览图（百毫秒出画面），同时并行请求目标 DPI 高清图；高清到达后原位无感替换，缩放或滚动绝不闪白。
  - **WebP 编码 + JPEG 无缝回退**：检测到 `cwebp` 时通过 `pdftoppm` 管道输出 WebP；未安装 `webp` 时自动无缝使用 `pdftoppm -jpeg`。

## 支持格式

| 格式 | 扩展名 | 渲染 / 解析引擎 |
| :--- | :--- | :--- |
| **PDF** | `.pdf` | 原生矢量 `<DocumentFrame>`（`<= 5 MiB`）或 Poppler（`pdfinfo`、`pdftoppm`、`pdftotext`） |
| **Word** | `.docx`、`.doc` | LibreOffice（`soffice`）转 PDF + 矢量/Poppler（Windows 支持 MS Office COM 自动兜底；缺失时零依赖 XML/文本轻量预览） |
| **Excel** | `.xlsx`、`.xls` | `.xlsx` 使用零依赖原生 ZIP+XML 解析器；`.xls` 通过 LibreOffice 转为 `.xlsx` 或降级轻量预览 |
| **PowerPoint** | `.pptx`、`.ppt` | LibreOffice（`soffice`）转 PDF + 矢量/Poppler（Windows 支持 MS Office COM 自动兜底；缺失时零依赖 XML/文本轻量预览） |

## 可选依赖一键安装指引

### Linux（Ubuntu / Debian）

```bash
sudo apt update && sudo apt install -y libreoffice libreoffice-math poppler-utils webp fonts-noto-cjk
```

### macOS（Homebrew）

```bash
brew install --cask libreoffice && brew install poppler webp
```

> 插件会自动探测 `PATH`，以及 `/Applications/LibreOffice.app/Contents/MacOS/soffice`、`/opt/homebrew/bin` 与 `/usr/local/bin`。

### Windows

```powershell
winget install TheDocumentFoundation.LibreOffice
```

请同时安装 Windows 版 Poppler（以及可选的 `cwebp`），并将包含 `pdfinfo.exe`、`pdftoppm.exe`、`pdftotext.exe` 的目录加入 `PATH`，或通过环境变量 `OFFICE_READER_POPPLER_DIR` 指定。

- 插件会自动探测 `PATH`、`C:\Program Files\LibreOffice\program\soffice.exe` 与 `C:\Program Files (x86)\LibreOffice\program\soffice.exe`。
- **Windows MS Office COM 自动兜底**：当 Windows 上未检测到 `soffice` 时，插件会自动尝试通过 PowerShell COM 自动化（`Word.Application` / `PowerPoint.Application`）将 `.docx`/`.doc` 与 `.pptx`/`.ppt` 导出为 PDF；若未安装 Microsoft Office 或导出失败，则自动切换至带状态标记的轻量预览。

### 可选环境变量

| 变量名 | 说明 |
| :--- | :--- |
| `OFFICE_READER_SOFFICE` | 手动指定 `soffice` 可执行文件路径 |
| `OFFICE_READER_POPPLER_DIR` | 手动指定包含 `pdfinfo`、`pdftoppm`、`pdftotext` 的目录 |
| `PASEO_OFFICE_READER_CWEBP` | 手动指定 `cwebp` 路径（设为 `none` 可强制回退 JPEG） |
| `PASEO_OFFICE_READER_CACHE_DIR` | 自定义磁盘缓存目录（默认 `~/.paseo/cache/office-reader`） |
| `PASEO_OFFICE_READER_MAX_CACHE_BYTES` | 磁盘缓存上限字节数（默认 `268435456`，即 256 MB） |

## Paseo 安装方法

### 方式一：本地目录安装（推荐用于开发与自部署）

```bash
git clone https://github.com/JerryLiu369/paseo-office-reader.git
cd paseo-office-reader
npm install
paseo plugin install "$(pwd)"
```

### 方式二：从 GitHub 安装

```bash
paseo plugin add JerryLiu369/paseo-office-reader
```

检查插件运行状态：

```bash
paseo plugin ls
```

## 开发与测试

```bash
npm run typecheck
npm test
```

## 开源协议

[MIT](./LICENSE) © 2026 JerryLiu369
