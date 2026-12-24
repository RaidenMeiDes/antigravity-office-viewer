<div align="center">
  <img src="assets/logo.svg" width="72" height="72" alt="Office Viewer Logo" />
  <h1>Antigravity Office Viewer</h1>
  <p><strong>Antigravity Sidecar plugin for previewing, reading, and editing Office documents</strong></p>
  <p>Left-click sidecar:// links in chat · Instant Word / Excel / PowerPoint preview · Non-blocking native PDF with TextLayer · Surgical Excel editing · Zero-hang live reload</p>
  <p>
    <a href="https://github.com/RaidenMeiDes/antigravity-office-viewer/actions/workflows/ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/RaidenMeiDes/antigravity-office-viewer/ci.yml?label=CI" height="20" alt="CI" /></a>
    <a href="https://github.com/RaidenMeiDes/antigravity-office-viewer/releases"><img src="https://img.shields.io/github/v/release/RaidenMeiDes/antigravity-office-viewer?color=2563eb" height="20" alt="Release" /></a>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-16a34a" height="20" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Node.js-%3E%3D22-339933" height="20" alt="Node.js >= 22" />
    <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-475569" height="20" alt="Platform" />
  </p>
  <p><a href="README.md">简体中文</a> | <strong>English</strong></p>
  <p>
    <a href="#screenshots">Screenshots</a> |
    <a href="#features">Features</a> |
    <a href="#mcp-tools">MCP Tools</a> |
    <a href="#installation">Installation</a> |
    <a href="#architecture--development">Architecture &amp; Development</a> |
    <a href="#changelog">Changelog</a>
  </p>
</div>

> Runs locally via Antigravity's official MCP and Sidecar pane APIs. Only reads and writes local documents you specify—never modifies client installation files or uploads files to external servers.

---

## Screenshots

<table>
  <tr>
    <td align="center" width="50%">
      <img src="docs/screenshots/preview-word.png" alt="Word Sidecar Preview" width="100%" /><br />
      <sub><strong>Word Preview</strong>: Fast web layout &amp; native Word PDF fidelity toggle</sub>
    </td>
    <td align="center" width="50%">
      <img src="docs/screenshots/preview-excel.png" alt="Excel Sidecar Preview" width="100%" /><br />
      <sub><strong>Excel / CSV Preview</strong>: Multi-sheet switcher &amp; paginated table grid</sub>
    </td>
  </tr>
  <tr>
    <td align="center" colspan="2">
      <img src="docs/screenshots/preview-pptx.png" alt="PowerPoint Sidecar Preview" width="76%" /><br />
      <sub><strong>PowerPoint Preview</strong>: Slide canvas, thumbnail strip &amp; speaker notes</sub>
    </td>
  </tr>
</table>

---

## Features

- **One-click Sidecar preview from chat**: Emits clickable `sidecar://office-viewer/viewer/ui.html?path=...` pill links so left-clicking opens documents directly in Antigravity's right-hand pane instead of failing on `file:///`.
- **Multi-format viewing & extraction**: Visual rendering and structured Markdown / table / speaker-notes extraction for `.docx`, `.doc`, `.xlsx`, `.xls`, `.csv`, and `.pptx`.
- **Dual Word rendering engine & PDF TextLayer**:
  - **Fast web rendering**: Browser-side layout via `docx-preview` and `mammoth`, with a clean reading-mode toggle.
  - **Native Word PDF fidelity (non-blocking + auto-fallback)**: On Windows, a persistent Microsoft Word COM worker (with temp-copy lock isolation and macro/dialog suppression) converts documents to cached PDFs rendered via `pdfjs-dist` (bundled CJK cmaps, standard fonts, and selectable `TextLayer` for **copying and searching text**). When uncached, the fast web layout opens immediately while PDF conversion runs in the background and swaps in seamlessly—falling back cleanly to pure JS rendering on timeout or when Word is unavailable.
- **Upgraded Excel / CSV & native PowerPoint PDF views**:
  - **Excel / CSV**: Multi-sheet switching, server-side workbook LRU cache & full-sheet `q=` filtering, incremental row appending with cross-page merge stitching, freeze header row, numeric alignment, row copy, and one-click Markdown export.
  - **PowerPoint**: 3-way `Slide` / `Native PDF` / `Outline` toggle (powered on Windows by a persistent PowerPoint COM worker with selectable `TextLayer`; opens fast slide view immediately when PDF is uncached, swaps seamlessly once ready, and auto-falls back on failure) plus speaker notes.
- **Shortcuts & workspace productivity**: Global `Ctrl+F` search with prev/next match cycling, `Ctrl+Wheel` / `Ctrl+=/−/0` zoom shortcuts, `localStorage` mode preferences, **zero-socket short-polling live reload** (preventing Chromium's 6-connection-per-origin HTTP/1.1 starvation), AI active-file switch banner, **request timeouts with auto-retry & one-click retry recovery**, pinned/workspace folder drawer, recent files, drag-and-drop upload, and reliable OS open/reveal actions.
- **AI read/write & surgical edit tools**: Read paginated documents, generate styled `.docx` and `.xlsx` files, or surgically update `.docx` text and `.xlsx` cells/formulas while preserving existing formatting.

---

## MCP Tools

| Tool | Description |
| :--- | :--- |
| `office_link` | Validates a local Office file, sets it as the active preview target, and returns its clickable `sidecar://` link |
| `office_read` | Extracts structured Markdown, tables (`rowStart`/`rowLimit` pagination for large sheets), and speaker notes from `.docx`/`.doc`, `.xlsx`/`.xls`/`.csv`, or `.pptx`, plus its Sidecar preview link |
| `office_write_docx` | Generates a cleanly formatted `.docx` file from Markdown (headings, bold/italic, lists, tables) |
| `office_edit_docx` | Performs exact text replacements across `.docx` body paragraphs, tables, headers, and footers while preserving formatting |
| `office_write_xlsx` | Creates a multi-sheet `.xlsx` workbook from 2D row arrays |
| `office_edit_xlsx` | Surgically updates specific `.xlsx` cells/formulas or appends rows while preserving styles, borders, column widths, and untouched formulas |

---

## Installation

> Requirements: Node.js `>= 22` (or Antigravity installed and launched at least once; the installer auto-detects existing Node.js or Antigravity's bundled runtime). On Windows, Microsoft Office is optional and enables native-fidelity Word/PPT PDF conversion and `.doc` support.

> **Direct Download (Latest Release — v2.4.0)**: Download `antigravity-office-viewer.zip` from [GitHub Releases](https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/latest) (direct link: [antigravity-office-viewer.zip](https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/latest/download/antigravity-office-viewer.zip)). Re-running `install.ps1` / `install.sh` upgrades cleanly in place even while Sidecar is running and preserves existing user data.

### Option 1: Ask an Agent to Install (Recommended)

Send the following prompt to Antigravity or any Agent with local shell access:

> Please install Antigravity Office Viewer from https://github.com/RaidenMeiDes/antigravity-office-viewer. Read README.md and docs/INSTALL_AGENT.md first, and run the project's unified installer using existing Node.js or Antigravity's bundled runtime. Preserve all other plugins, account settings, and chat history, and do not force-close the client. Verify the installed version in `.office-viewer-install.json` and remind me if a restart is needed.

See [Agent Installation Guide](docs/INSTALL_AGENT.md) for details.

### Option 2: CLI Installation

Clone the repository (or extract a source archive) and run the unified installer in the project root. It automatically installs dependencies, builds `dist/`, and configures the Node executable path in `sidecars/viewer/sidecar.json`:

```powershell
# Windows (PowerShell)
powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
```

```sh
# macOS / Linux
sh ./install.sh
```

Re-running the installer preserves existing data and never closes Antigravity. Restart Antigravity after finishing your current tasks to load the plugin.

### Uninstall

```powershell
# Windows (PowerShell)
powershell -NoProfile -ExecutionPolicy Bypass -File .\uninstall.ps1
```

```sh
# macOS / Linux
sh ./uninstall.sh
```

Pass `--keep-data` to retain cached PDFs, recent files, and pinned folders. Uninstalling never touches chat history, accounts, or other plugins.

---

## Architecture & Development

```mermaid
flowchart LR
    CHAT["Antigravity Chat\nsidecar:// preview links"]
    MCP["MCP Server\noffice_read / link / write / edit"]
    SIDECAR["Sidecar HTTP Server\nShort-polling live reload · /preload.js bridge · Workspace scanner"]
    UI["Sidecar Web Viewer\ndocx-preview · SheetJS · PDF.js"]
    COM["Windows Word / PPT COM Worker\n(Optional · Native PDF / .doc)"]

    CHAT <--> MCP
    CHAT <--> UI
    MCP <--> SIDECAR
    UI <--> SIDECAR
    SIDECAR -.optional.-> COM
```

<details>
<summary><strong>Expand to view environment variables, paths, dev commands, and directory layout</strong></summary>

### Environment Variables & Paths

| Name / Path | Description |
| :--- | :--- |
| `OFFICE_VIEWER_DATA_DIR` | Overrides the shared data directory (recent files, pinned folders, PDF cache) |
| `SKIP_WORD_PDF_TEST=1` | Skips Microsoft Word COM PDF assertions during `npm test` (used in headless CI) |
| `OFFICE_VIEWER_DISABLE_UPDATE_CHECK=1` | Disables Sidecar background GitHub Releases update checks (set to `1` or `true`) |
| `~/.gemini/config/plugins/office-viewer/` | Plugin installation and built `dist/` directory |
| `~/.gemini/antigravity/plugin_data/office-viewer/` | Recent files, pinned workspace folders, and Word PDF cache |

### Local Development & Testing

```bash
# Install dependencies
npm install

# Build MCP Server, Sidecar HTTP Server, and browser assets
npm run build

# Run end-to-end tests
npm test
```

### Directory Structure

```text
office-viewer/
├── .github/workflows/ci.yml     # GitHub Actions cross-platform build & test workflow
├── assets/logo.svg              # Plugin icon
├── docs/INSTALL_AGENT.md        # Agent installation guide
├── install.ps1 / install.sh     # Unified installer entrypoints
├── uninstall.ps1 / uninstall.sh # Unified uninstaller entrypoints
├── mcp_config.json              # MCP Server configuration
├── plugin.json                  # Antigravity plugin manifest
├── rules/AGENTS.md              # Rules guiding Agents to use office_* & sidecar:// links
├── scripts/
│   ├── build.mjs                # esbuild bundler & asset pipeline
│   ├── install.mjs              # Cross-platform installer logic
│   ├── uninstall.mjs            # Cross-platform uninstaller logic
│   └── test-e2e.mjs             # Sidecar, MCP, and parser end-to-end test suite
├── sidecars/viewer/sidecar.json # Sidecar process & auxiliary pane entrypoint config
├── skills/office-viewer/        # Bundled Agent skill
└── src/
    ├── mcp-server.ts            # MCP Server (office_* tools)
    ├── sidecar-server.ts        # Sidecar HTTP server (/api/poll live reload + /preload.js bridge + SSE compat)
    ├── word-pdf-worker.ts       # Persistent Word COM -> PDF worker
    ├── ppt-pdf-worker.ts        # Persistent PowerPoint COM -> PDF worker
    ├── win-helpers.ts           # Path validation, stores, and OS dialog helpers
    ├── parsers/                 # docx / xlsx / pptx parsers & writers
    └── sidecar-ui/              # Sidecar web UI & PDF.js engine
```

</details>

---

## Changelog

### v2.4.0
- **Context-aware right-click menu with anti-conflict safeguards**: Strictly scoped to `#stage` in bubble phase, adapting menus to text selections (with 8px line-gap hit-testing), Excel cells/rows/columns (cell/row/col/Markdown copy, filter-by-value), PPT slides, and Word/PDF pages, plus 5 AI quick presets (Explain, Translate, Polish, Summarize, Proofread); respects `e.defaultPrevented`, editable inputs, and `Shift/Ctrl/Alt + Right-Click` pass-through for native or third-party context-menu plugins, with full keyboard navigation (`Arrow` / `Home` / `End` / `Tab` / `Shift+F10`).
- **Floating selection toolbar, official composer comments & tab-title sync**: Lightweight floating toolbar on text selection (Comment, Quote, Copy, Search; auto-hides on `Esc` or `selectionchange`); integrates official `window.sidecar.ui.addArtifactComment` (with inline `Ctrl+Enter` comment modal and clipboard safety-net fallback when unbound) and `setTabTitle`, plus Windows UNC `file://` URI support.
- **Collapsible Outline Drawer, Focus Mode & durable cross-restart UI state**: Added unified Outline/TOC drawer (`☰`, supporting Word headings, PDF bookmarks/pages, PPT slides, and Excel sheets with active-item auto-scroll), immersive Focus Mode (`Alt+Z` toggle, `Esc` exit), 60-document LRU reading progress memory, and 4 independent feature toggles in `⋯`; added token-protected disk persistence (`GET/POST /api/ui-state` with atomic batched `patch` writes) so settings, preferences, and reading progress survive dynamic Sidecar port changes across restarts.

### v2.3.0
- **Non-blocking GitHub release check & one-click upgrade prompt**: Added `GET /api/update-check` (with 24h disk cache, 2h failure backoff, 3.5s timeout, and selective `HTTPS_PROXY`/`HTTP_PROXY`/`NO_PROXY` CONNECT tunneling) plus allowlisted `POST /api/open-release`; added a dismissible top update banner (with one-click copy upgrade prompt & Release link) and manual "Check for Updates" menu entry in the Sidecar pane (disableable via `OFFICE_VIEWER_DISABLE_UPDATE_CHECK=1`).
- **PowerPoint slideMaster/slideLayout inheritance, media deduplication & title weight fidelity**: Parsed and inherited `slideLayout` / `slideMaster` backgrounds (including `<p:bgRef>`), placeholder boxes/default styles, and decorative shapes/images respecting `showMasterSp`; removed forced bold on titles in favor of explicit `b="0"`/`b="1"` and inherited defaults; introduced `payload.media` (`bgImageId`/`imageId`) so shared backgrounds and logos are encoded and transferred once.
- **Bounded native PDF canvas memory & robustness fixes**: Render at native DPR in wide/zoomed panes to prevent multi-page canvas memory spikes while preserving narrow-pane `1800px` supersampling clarity; hardened hyphenated prerelease semver sorting, offline cache fallback, URL normalization, and centralized `resolvePackageVersion()`.

### v2.2.2
- **True-scale PowerPoint `Slide` canvas & rich layout rendering**: Rebuilt slide rendering on a 1:1 logical pixel stage (`slideWidthPx × slideHeightPx`) scaled proportionally via CSS `transform: scale()`, fixing clipped text and broken proportions in narrow panes; added parsing and rendering for slide background colors/images (`<p:bg>`), theme colors (`ppt/theme/theme1.xml`), shapes/cards/rounded rectangles and lines (`p:sp` / `p:cxnSp`), bullets/italics/underline/super-subscript/spacing, table column widths and cell styles, plus large-font fallback slide titles.
- **Sharp unzoomed native PDF rendering (HiDPI supersampling)**: Fixed blurry text and diagrams in narrow unzoomed panes by supersampling `pdfjs-dist` backing canvases (`>= 1800px` effective width / `>= 2.25×` scale, capped at `4×`, `3840px` max side, and `10M` pixels) using exact PDF.js `transform` matrices, `alpha: false`, and `imageSmoothingQuality = 'high'`, while tuning `MAX_RENDERED_PDF_CANVASES` to `8` to keep memory bounded.

### v2.2.1
- **Eliminated recurring infinite loading spinners**: Replaced persistent frontend `EventSource` connections with zero-socket `GET /api/poll` short polling, preventing hidden/multiple panes from exhausting Chromium's 6-connection-per-origin HTTP/1.1 pool or leaking Windows `fs.watch` directory handles (while keeping `/api/events` capped for compatibility).
- **Non-blocking initial open & automatic PDF fallback**: When Word or PowerPoint `Native PDF` mode is preferred but uncached, the fast JS/slide view opens immediately while PDF generation runs in the background and swaps in seamlessly; COM workers now copy `<= 30 MB` files to a temp path to avoid Word/WPS file locks, disable macros/dialogs, enforce a `22s` timeout, and auto-fall back to pure JS rendering on failure.
- **Fetch timeouts, auto-retry & error recovery**: Added `AbortController` timeouts and automatic transient-error retries to `apiFetch` and `fetchBinary`, plus a one-click **Retry** button (`#btn-err-retry`) on the error screen.
- **Host protocol alignment & crash hardening**: Exposed `/preload.js` bridging Antigravity's `sidecar_sdk/preload.js` (with fallback stub), set `NODE_USE_ENV_PROXY=0` in `sidecar.json`, made `recent.json`/`active_file.json` writes non-fatal and deduplicated, deferred cache pruning until after `server.listen()`, added global `uncaughtException`/`unhandledRejection` guards and HTTP timeout tuning, and stopped unconditional `WINWORD.EXE` prewarming on `/api/meta`.

### v2.2.0
- **Selectable & searchable native PDF (`TextLayer`)**: Bundled `pdfjs-dist` `TextLayer` for text selection, copying, and search inside Word/PPT native PDF views, added per-page aspect-ratio shell sizing for mixed portrait/landscape layouts, and preserved scroll position across refreshes.
- **Native PowerPoint PDF mode**: Added persistent `PptPdfWorker` (`SaveAs(..., 32)` via PowerPoint COM without closing user-owned PowerPoint windows) and a 3-way `Slide / Native PDF / Outline` toggle.
- **Global `Ctrl+F` search & zoom shortcuts**: Added prev/next match navigation (`Enter`/`Shift+Enter` and `▲`/`▼`), `Ctrl+Wheel` and `Ctrl+=/−/0` zoom shortcuts, `localStorage` mode preferences, and a dual-SSE AI active-file switch banner.
- **Excel performance & editing tools**: Added server-side workbook LRU caching, full-sheet `q=` filtering, incremental row appending with cross-page merge stitching (`spanId`), freeze header row toggle, row copy, Markdown export, `office_read` `rowStart`/`rowLimit` pagination, and new style-preserving `office_edit_xlsx` MCP tool.
- **Bugfixes & reliability**: Fixed Windows external open & Explorer reveal (`ProcessStartInfo` with `-STA`, `WindowStyle=Normal`, and real error reporting + toast), fixed reading-mode blank state on dragged `.docx` files, prevented concurrent `.doc` Word COM lock races via debounced prewarm, and supported live in-place Windows upgrades (`install.mjs`).

### v2.1.0
- Added cross-platform unified installer & uninstaller (`install.ps1`, `install.sh`, `uninstall.ps1`, `uninstall.sh`), auto-detecting `Node.js >= 22` or Antigravity `agy-node`, building `dist/`, and configuring the Sidecar Node executable path automatically.
- Added bilingual documentation (`README.md`, `README_EN.md`) and `docs/INSTALL_AGENT.md`.
- Added GitHub Actions CI workflow covering Windows and Ubuntu builds, e2e tests, and installer smoke tests.

---

## License & Feedback

- **License**: [MIT License](LICENSE)
- **Issues**: [GitHub Issues](https://github.com/RaidenMeiDes/antigravity-office-viewer/issues)
