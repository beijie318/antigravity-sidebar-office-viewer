# 反重力侧边栏预览 Office 插件 | Antigravity Sidebar Office Viewer

**[简体中文](#简体中文) | [English](#english)**

[![Release](https://img.shields.io/github/v/release/beijie318/antigravity-sidebar-office-viewer)](https://github.com/beijie318/antigravity-sidebar-office-viewer/releases/latest)
[![Platform](https://img.shields.io/badge/platform-Windows-blue)]()
[![Node](https://img.shields.io/badge/node-%3E%3D18%20%28source%20only%29-brightgreen)]()
[![Antigravity](https://img.shields.io/badge/Antigravity-Plugin%20%2B%20Sidecar%20UI-purple)]()
[![License](https://img.shields.io/badge/license-MIT-green)]()

---

<a id="简体中文"></a>

## 简体中文

> 为 **Google Antigravity** 右侧辅助栏（Auxiliary Pane）打造的本地离线办公文档预览插件：支持 **Word** (`.docx`/`.doc`)、**PDF** (`.pdf`)、**Excel** (`.xlsx`/`.xls`/`.csv`) 与 **PPT** (`.pptx`/`.ppt`)，采用 **「纯前端秒开 + 本机 Office 临时缓存 PDF」双模混合引擎**，自带面板内多标签秒切、PDF 透明文字层划选复制与外部 `Ctrl+S` 自动热刷新。

### 这个插件解决什么问题

Antigravity 桌面端默认侧边栏无法直接预览 `.docx`、`.xlsx`、`.pptx` 等办公文档，且内置 PDF 查看器在遇到较大文件或特定中文路径 URL 编码时容易报 `Preview is not available for this file type.`。本插件把日常办公与简历调优踩过的坑一次性解决：

| 默认体验的痛点 | 本插件的做法 |
|---|---|
| 点击 `.docx` / `.xlsx` / `.pptx` 无法直接在右侧边栏预览 | **纯前端离线引擎 0.1s 秒开**（`docx-preview` / `SheetJS` 多表页 / `pptx-preview`） |
| 纯前端渲染复杂一页简历或答辩 PPT 时偶有行距/分页误差 | **双模混合**：顶部一键 **「转精准 PDF」**（且老版 `.doc` / `.ppt` 打开自动静默转），调用本机 Office/WPS 生成**临时缓存 PDF**，100% 像素级还原且**绝不弄脏原项目文件夹** |
| 大体积作品集 PDF 或中文路径报 `Preview is not available` | 本地二进制流直传 + `PDF.js` 高分屏渲染（内置 CMap 中文字体映射），**无体积拦截、无中文编码 Bug** |
| 纯画布预览无法复制简历或文档里的文字 | 叠加对齐官方 **`TextLayer` 透明文字选区层**，支持直接在预览画面上用鼠标划选、`Ctrl+C` 复制 |
| 中文 `.csv` 经常因无 BOM UTF-8 与 Windows GBK 混用而乱码 | 前后端双向智能识别 **UTF-8（含无 BOM）与 GB18030/GBK**，预览与导出 PDF 均无乱码 |
| 打开多个文件时要么互相顶替，要么把私人文件名刷满系统 `Plugins` 菜单 | 系统 `Plugins` 菜单永远**只占干净的 1 行 `文档预览`**；面板顶部内建**浏览器式多文档标签栏**（DOM 缓存 0ms 秒切、独立记忆滚动位置、支持 `?doc=` 胶囊精准定位跳转） |

### 核心功能一览

- **全格式覆盖**：
  - **Word**：`.docx` 纯前端自适应页宽秒开；`.doc`（97-2003 二进制）打开自动静默转临时缓存 PDF 出画面。
  - **PDF**：`.pdf` 高分屏抗锯齿连续分页 + `TextLayer` 鼠标划选复制文字。
  - **Excel / CSV**：`.xlsx`、`.xls`（97-2003 BIFF8）、`.csv`（UTF-8 / GBK 自动识别），支持底部多工作表（Sheet）标签切换与宽表横向滚动。
  - **PPT**：`.pptx` 纯前端幻灯片列表浏览；`.ppt`（97-2003 二进制）打开自动静默转临时缓存 PDF 出画面。
- **AI 对话无缝联动**：内置轻量 MCP 工具（`preview_office_document`）与触发规则（`rules/AGENTS.md`）。当 AI 新建/修改了办公文档或你要求查看时，回复自动附带 `[文件名—预览]` 胶囊按钮，点击即可打开或精准切换至对应文档标签页。
- **外部 `Ctrl+S` 保存自动热刷新**：在电脑上的 Word / Excel 里修改并按 `Ctrl+S` 保存后，右侧预览画面 **1.2 秒内自动热同步**并保持当前阅读滚动高度（只读副本转换机制，绝不与正在编辑的 Office 抢文件锁）。
- **任意文件拖拽 & 定稿导出 & 一键本机打开**：
  - 支持直接从桌面或任意文件夹把文档拖进右侧面板新开标签页预览（内置免鉴权拦截并发分片通道）；
  - 临时缓存 PDF 模式下顶部清晰标明 `⚡ 临时缓存 PDF 生成（未写入原目录）`，定稿时点 **「另存 PDF 到原目录」** 即可一键导出正式 PDF；
  - 点 **「本机打开」** 直接唤起系统默认 Office / WPS 编辑。

### 快速开始

#### 环境要求
- **操作系统**：Windows 10 / 11
- **Node.js**：绿色版**无需安装**；仅方式二（从源码构建安装）需要 `Node.js >= 18`（含 `npm`）。
- **可选（用于精准 PDF 转换与旧版 `.doc`/`.ppt` 解析）**：本机已安装 Microsoft Office 或 WPS Office（纯前端 `.docx`/`.pdf`/`.xlsx`/`.xls`/`.csv`/`.pptx` 预览不依赖本机 Office）。

#### 方式一：去 Releases 下载绿色版 `.zip` 双击一键安装（推荐，免 Node.js / 免 `npm install`）

1. 前往 [**GitHub Releases**](https://github.com/beijie318/antigravity-sidebar-office-viewer/releases/latest) 下载最新版本的 **`office-viewer-v*-portable.zip`**（当前最新：[`office-viewer-v1.3.1-portable.zip`](https://github.com/beijie318/antigravity-sidebar-office-viewer/releases/download/v1.3.1/office-viewer-v1.3.1-portable.zip)）；
2. 解压到本地任意文件夹，直接双击运行里面的 **`双击一键安装.bat`** 即可完成部署（已内置全部离线前端渲染组件，无需安装 Node.js 或联网执行 `npm install`）。

#### 方式二：从源码克隆安装（适合二次开发）

```powershell
git clone https://github.com/beijie318/antigravity-sidebar-office-viewer.git
cd antigravity-sidebar-office-viewer
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

脚本会自动将插件部署到 `%USERPROFILE%\.gemini\config\plugins\office-viewer`、执行 `npm install` 安装离线渲染依赖并打包前端组件。

#### 启用与使用
1. 在 Antigravity 左侧 **`Plugins`** 页面确认插件处于开启状态（若客户端正在运行，将开关关一下再打开即可热加载）；
2. 对 AI 说一句 *“预览工作区里的 xxx.docx”*，或从右侧 `+ -> Plugins -> 文档预览` 直接打开面板即可使用。

#### 暂停与彻底卸载
- **临时停用**：在 Antigravity 左侧 `Plugins` 页面关闭开关即可（后台进程、右侧栏入口与 AI 自动发胶囊规则会同步即时停用，免重启）。
- **彻底无痕卸载**：在插件详情页点击 `Uninstall`，或运行：
  ```powershell
  powershell -ExecutionPolicy Bypass -File .\install.ps1 -Uninstall
  ```
  所有代码、依赖与 `.runtime` 临时缓存均 100% 封装在 `%USERPROFILE%\.gemini\config\plugins\office-viewer` 单一文件夹内，不写注册表、不改环境变量、不污染项目目录。

### 参与开发与 Git 安全钩子

克隆仓库进行二次开发前，建议先安装内置的 `pre-commit` 钩子，防止误提交 `.runtime/` 个人浏览记录、含本机用户名的绝对路径、超过 1 MB 的构建包或语法错误：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\install-hooks.ps1
```

---

<a id="english"></a>

## English

> A local, offline-first Office & PDF preview plugin built for the **Google Antigravity** Auxiliary Side Pane. Supports **Word** (`.docx`/`.doc`), **PDF** (`.pdf`), **Excel** (`.xlsx`/`.xls`/`.csv`), and **PowerPoint** (`.pptx`/`.ppt`) via a **Hybrid Dual-Engine Architecture** (instant client-side rendering + on-demand local Office/WPS temporary cached PDF conversion), featuring an in-pane multi-tab bar, selectable PDF `TextLayer`, drag-and-drop preview, and live `Ctrl+S` hot-reload.

### What Problem It Solves

By default, Antigravity's built-in side pane file viewer cannot render `.docx`, `.xlsx`, or `.pptx` files directly, and large PDFs or non-ASCII file paths can occasionally trigger `Preview is not available for this file type.`. This plugin resolves these workflow bottlenecks in one cohesive bundle:

| Default Pain Point | How This Plugin Solves It |
|---|---|
| `.docx` / `.xlsx` / `.pptx` cannot be previewed in the right side pane | **Instant 0.1s offline client-side preview** (`docx-preview` / multi-sheet `SheetJS` / `pptx-preview`) |
| Pure JS rendering may slightly shift pagination on strict 1-page resumes or complex slides | **Hybrid Dual-Engine**: One-click **"Convert to Exact PDF"** (and automatic silent conversion for legacy `.doc`/`.ppt`) via local MS Office / WPS into a **temporary cache** — 100% pixel-accurate without polluting your project folder |
| Large portfolio PDFs or non-ASCII paths fail with `Preview is not available` | Direct local binary streaming + HiDPI `PDF.js` rendering with bundled CJK CMap fonts — **no size blocks or URL double-encoding bugs** |
| Pure `<canvas>` PDF rendering prevents copying text | Aligned **`PDF.js` transparent `TextLayer`** overlay so you can drag-select and `Ctrl+C` copy text directly from the preview |
| Chinese `.csv` files often garble due to mixed UTF-8 (no BOM) and Windows GBK | Smart dual-encoding detection (**strict UTF-8 with automatic fallback to GB18030/GBK**) on both frontend preview and backend PDF export |
| Opening multiple files either overwrites the current view or clutters the host `Plugins` menu | Host `Plugins` menu stays clean with **only 1 entry** (`文档预览`), while an **in-pane browser-style multi-tab bar** caches rendered DOMs for **0ms tab switching**, preserves scroll positions, and supports `?doc=` deep-linking from chat pills |

### Key Features

- **Comprehensive Format Support**:
  - **Word**: `.docx` instant fit-to-width preview; legacy binary `.doc` (97-2003) automatically converts silently to a cached PDF view.
  - **PDF**: `.pdf` HiDPI continuous pages + selectable `TextLayer` for direct text copying.
  - **Excel / CSV**: `.xlsx`, legacy `.xls` (BIFF8), and `.csv` (UTF-8 / GBK auto-detect) with bottom multi-sheet tabs and horizontal wide-table scrolling.
  - **PowerPoint**: `.pptx` client-side slide list preview; legacy binary `.ppt` (97-2003) automatically converts silently to a cached PDF view.
- **Seamless AI Chat Integration**: Ships a lightweight MCP tool (`preview_office_document`) and scoped rule (`rules/AGENTS.md`). Whenever the agent creates/edits an office document or you ask to preview one, it automatically pushes the tab and attaches a clickable `[filename—预览]` pill in chat that opens or jumps straight to that tab.
- **Live `Ctrl+S` Hot-Reload (Lock-Free)**: Saving edits in desktop Word or Excel automatically refreshes the side pane within **1.2 seconds** while preserving your current scroll position (conversions run against temporary read-only copies, never locking your active file).
- **Drag-and-Drop, Final PDF Export & Native Open**:
  - Drag any supported document from Explorer directly into the pane to open it in a new tab (backed by a concurrent chunked local upload fallback);
  - Clear `⚡ Temporary Cached PDF (not written to source folder)` indicator when viewing converted PDFs, plus a **"Save PDF to Source Folder"** button when you're ready to export a final copy;
  - One-click **"Open Locally"** button to launch your system's default Office / WPS editor.

### Quick Start

#### Requirements
- **OS**: Windows 10 / 11
- **Node.js**: **Not required** for the Portable `.zip` edition; `Node.js >= 18` (with `npm`) is only needed when building from source (Option 2).
- **Optional (for Exact PDF mode & legacy `.doc`/`.ppt`)**: Microsoft Office or WPS Office installed locally (client-side `.docx`/`.pdf`/`.xlsx`/`.xls`/`.csv`/`.pptx` preview works without local Office).

#### Option 1: Download Portable `.zip` from Releases (Recommended — No Node.js / No `npm install`)

1. Go to [**GitHub Releases**](https://github.com/beijie318/antigravity-sidebar-office-viewer/releases/latest) and download the latest **`office-viewer-v*-portable.zip`** (current latest: [`office-viewer-v1.3.1-portable.zip`](https://github.com/beijie318/antigravity-sidebar-office-viewer/releases/download/v1.3.1/office-viewer-v1.3.1-portable.zip));
2. Extract the archive and double-click **`双击一键安装.bat`** inside to deploy — all offline rendering libraries are pre-bundled, so no Node.js or `npm install` is required.

#### Option 2: Build & Install from Source (For Developers)

```powershell
git clone https://github.com/beijie318/antigravity-sidebar-office-viewer.git
cd antigravity-sidebar-office-viewer
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

The installer deploys the plugin into `%USERPROFILE%\.gemini\config\plugins\office-viewer`, runs `npm install` for offline rendering dependencies, and bundles the frontend assets automatically.

#### Enable & Use
1. Open the **`Plugins`** page in Antigravity's left sidebar to verify the plugin is enabled (toggle off and on once to hot-load if Antigravity was already running);
2. Ask the AI to *"preview xxx.docx in the workspace"*, or open the panel directly via `+ -> Plugins -> 文档预览` in the right pane.

#### Pause & Clean Uninstall
- **Disable temporarily**: Toggle the plugin off in the `Plugins` UI — the background sidecar, side pane entry, MCP tool, and chat pill rule all stop immediately without restarting.
- **Clean uninstall**: Click `Uninstall` on the plugin page, or run:
  ```powershell
  powershell -ExecutionPolicy Bypass -File .\install.ps1 -Uninstall
  ```
  All code, dependencies, and `.runtime` temporary caches live strictly inside `%USERPROFILE%\.gemini\config\plugins\office-viewer` — zero registry edits, zero environment variable mutations, and zero leftover files in your workspaces.

---

## Repository Structure | 仓库目录结构

```text
antigravity-sidebar-office-viewer/
├── plugin.json                 # Antigravity plugin manifest / 插件清单
├── mcp_config.json             # Scoped MCP server config (${PLUGIN_ROOT}) / 本地 MCP 配置
├── package.json                # Dependencies & build scripts / 依赖与自动构建脚本
├── install.ps1                 # One-click Windows installer & uninstaller / 一键安装卸载脚本
├── assets/
│   └── logo.svg                # Plugin icon / 插件图标
├── bin/
│   ├── mcp-server.mjs          # MCP tool server (?doc= deep-link pills) / MCP 推送服务端
│   └── convert-to-pdf.ps1      # Lock-free MS Office / WPS COM PDF exporter / 无锁静默转 PDF 脚本
├── rules/
│   └── AGENTS.md               # Scoped agent auto-preview rule / AI 自动联动与胶囊规则
├── sidecars/
│   └── viewer/
│       ├── sidecar.json        # Aux pane Web UI manifest / 右侧辅助栏视图声明
│       ├── main.mjs            # Sidecar backend (tabs, streams, CMap, chunks) / 预览后端服务
│       ├── index.html          # Preview pane layout / 面板视图结构
│       ├── styles.css          # Light/dark theme & PDF.js TextLayer CSS / 主题与文字层样式
│       └── app.js              # Renderers, DOM cache, race guards & hot-reload / 前端核心逻辑
└── scripts/
    ├── build-vendor.mjs        # Bundles offline PPT renderer via esbuild / 离线组件打包脚本
    ├── install-hooks.ps1       # Installs Git pre-commit safety hook / Git 钩子安装脚本
    └── hooks/
        ├── pre-commit          # Blocks secrets, local paths, >1MB files & syntax errors / 提交前检查钩子
        └── README.md           # Hook documentation / 钩子说明文档
```

## Development & Git Safety Hook

Before committing changes during development, install the included `pre-commit` hook to prevent accidentally committing `.runtime/` caches, hardcoded local username paths, `> 1 MB` build bundles, or JS/JSON/Python syntax errors:

```powershell
powershell -ExecutionPolicy Bypass -File scripts\install-hooks.ps1
```

## License

Released under the [MIT License](./LICENSE).
