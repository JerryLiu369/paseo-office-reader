# Paseo Office Reader（`paseo-office-reader`）

[English](./README.md)

适用于 [Paseo](https://paseo.sh) 的高速原生 Office 与 PDF 阅读器插件，支持 **PDF**（`.pdf`）、**Word**（`.docx`、`.doc`）、**Excel**（`.xlsx`、`.xls`）与 **PowerPoint**（`.pptx`、`.ppt`）。

## 支持格式

| 格式 | 扩展名 | 渲染 / 解析引擎 |
| :--- | :--- | :--- |
| **PDF** | `.pdf` | 原生 Poppler（`pdfinfo`、`pdftoppm`、`pdftotext`） |
| **Word** | `.docx`、`.doc` | LibreOffice（`soffice`）转 PDF + Poppler（Windows 支持 MS Office COM 自动兜底；缺失时降级轻量预览） |
| **Excel** | `.xlsx`、`.xls` | `.xlsx` 使用零依赖原生 ZIP+XML 解析器；`.xls` 通过 LibreOffice 转为 `.xlsx` 或降级轻量预览 |
| **PowerPoint** | `.pptx`、`.ppt` | LibreOffice（`soffice`）转 PDF + Poppler（Windows 支持 MS Office COM 自动兜底；缺失时降级轻量预览） |

## 架构亮点

- **原生 LibreOffice + Poppler（零重型 WASM）**：直接在 Paseo daemon 宿主机调用原生 `soffice` 与 Poppler C++ 工具链，保证字体、OMML 数学公式、复杂表格与幻灯片版式高度还原，无需打包体积庞大的 WASM 运行时。
- **持久化磁盘 PDF 缓存**：转换后的 PDF 缓存于 `~/.paseo/cache/office-reader/`（默认 256 MB LRU 上限，按 `path + size + mtimeMs` 建索引），daemon 重启后再次打开即可秒开。
- **连续纵向滚动 + 视口懒加载 + 相邻页预渲染**：支持平滑连续纵向滚动，仅按需渲染当前视口可见页面，并在后台以低优先级预渲染相邻页面（`N+1`、`N+2`、`N-1`），配合服务端 64 页内存 LRU 缓存实现流畅翻页。
- **透明划词复制文字层（`pdftotext -bbox-layout`）**：基于词级坐标框在每页图像上方叠加透明可选文字层，支持直接在 PDF、Word 与 PowerPoint 预览界面中划词选中并复制文本。
- **原生极速 `.xlsx` 表格解析**：零依赖 ZIP + XML 解析器，不依赖 LibreOffice 即可直接解析工作表标签页、共享/内联字符串、列宽、合并单元格与窗口化分页加载。
- **缺失/失败自动带「回退标记」切换极速轻量预览**：当 LibreOffice 未安装、超时或转换失败时，界面会明确展示回退状态标记，并自动切换为快速的 XML/文本结构轻量预览。

## 依赖安装指引

### Linux（Ubuntu / Debian）

```bash
sudo apt update
sudo apt install -y libreoffice libreoffice-math poppler-utils fonts-noto-cjk
```

### macOS

```bash
brew install --cask libreoffice
brew install poppler
```

> 插件会自动探测 `PATH`，以及 `/Applications/LibreOffice.app/Contents/MacOS/soffice`、`/opt/homebrew/bin` 与 `/usr/local/bin`。

### Windows

```powershell
winget install TheDocumentFoundation.LibreOffice
```

请同时安装 Windows 版 Poppler（例如通过 `winget` 或官方压缩包），并将包含 `pdfinfo.exe`、`pdftoppm.exe`、`pdftotext.exe` 的目录加入 `PATH`，或通过环境变量 `OFFICE_READER_POPPLER_DIR` 指定。

- 插件会自动探测 `PATH`、`C:\Program Files\LibreOffice\program\soffice.exe` 与 `C:\Program Files (x86)\LibreOffice\program\soffice.exe`。
- **Windows MS Office COM 自动兜底**：当 Windows 上未检测到 `soffice` 时，插件会自动尝试通过 PowerShell COM 自动化（`Word.Application` / `PowerPoint.Application`）将 `.docx`/`.doc` 与 `.pptx`/`.ppt` 导出为 PDF（严格设置超时并通过 `try/finally` 释放 COM 对象防止僵尸进程）；若未安装 Microsoft Office 或导出失败，则自动切换至带回退标记的轻量预览。

> **跨平台实测说明**：Linux（Ubuntu / ARM64，LibreOffice + Poppler）已在生产环境完整实测验证；macOS 与 Windows 的路径探测及 Windows MS Office COM 兜底逻辑目前仅在 Linux 下通过单元测试覆盖，**尚未在 macOS / Windows 真机上实测**。

### 可选环境变量

| 变量名 | 说明 |
| :--- | :--- |
| `OFFICE_READER_SOFFICE` | 手动指定 `soffice` 可执行文件路径 |
| `OFFICE_READER_POPPLER_DIR` | 手动指定包含 `pdfinfo`、`pdftoppm`、`pdftotext` 的目录 |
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

## 对比与常见问题（FAQ）

### 原生 LibreOffice + Poppler vs. 重型 WASM 方案

| 对比维度 | Paseo Office Reader（原生方案） | 重型浏览器 / WASM 方案 |
| :--- | :--- | :--- |
| **行内公式与复杂版式** | 原生 `soffice` + `libreoffice-math` 完整还原 OMML 公式、复杂表格与幻灯片排版 | 常丢失或错位渲染 OMML 公式与中文字体 |
| **插件体积与内存** | 插件极轻量，渲染由宿主机 C++ 二进制工具链承担 | 需在前端打包 10–40 MB 的 WASM 运行时 |
| **持久化磁盘缓存** | 转换后的 PDF 缓存于 `~/.paseo/cache/office-reader/`（256 MB LRU），重启秒开 | 页面刷新或重启后通常需重新解析 |
| **连续滚动与划词复制** | 连续纵向滚动 + `pdftotext -bbox-layout` 透明文字层，支持直接拖选复制 | 常仅支持单页切换或纯 Canvas 渲染，无法划词 |
| **零依赖轻量回退** | `.xlsx` 内置零依赖解析器；缺失 `soffice` 时自动切换带状态标记的 XML/文本预览 | WASM 初始化失败即无法预览 |

### 常见问题（FAQ）

- **没有安装 LibreOffice 还能用吗？** 可以。`.pdf` 仅需 Poppler，`.xlsx` 使用内置零依赖 ZIP+XML 解析器；当未安装 `soffice` 时，`.docx`/`.pptx` 会自动回退为轻量 XML/文本预览（Windows 上还会先尝试 MS Office COM 导出）。
- **文档内容会上传到外部服务器吗？** 不会。所有格式转换、页面渲染、文本提取与磁盘缓存均在 Paseo daemon 宿主机本地完成。

## 开源协议

[MIT](./LICENSE) © 2026 JerryLiu369
