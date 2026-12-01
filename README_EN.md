<div align="center">
  <img src="assets/logo.svg" width="72" height="72" alt="Office Viewer Logo" />
  <h1>Antigravity Office Viewer</h1>
  <p><strong>Antigravity Sidecar plugin for previewing, reading, and editing Office documents</strong></p>
  <p>Left-click sidecar:// links in chat · Word / Excel / PowerPoint preview · Native Word PDF fidelity toggle · Project folder drawer · Live SSE reload</p>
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
- **Dual Word rendering engine**:
  - **Fast web rendering**: Browser-side layout via `docx-preview` and `mammoth`, with a clean reading-mode toggle.
  - **Native Word PDF fidelity**: On Windows, a persistent Microsoft Word COM worker converts documents to cached PDFs rendered via `pdfjs-dist` (with bundled CJK cmaps and standard fonts); automatically falls back to pure JS rendering when Word is unavailable.
- **Excel / CSV & PowerPoint views**: Multi-sheet switching and paginated tables for spreadsheets; slide navigation with speaker notes for presentations.
- **Workspace productivity**: Pinned/workspace folder drawer, recent files list, drag-and-drop parsing, native file picker, and SSE-powered live reload on file changes.
- **AI read/write MCP tools**: Read documents, generate styled `.docx` and `.xlsx` files, or apply formatting-preserving text replacements in `.docx` paragraphs, tables, headers, and footers.

---

## MCP Tools

| Tool | Description |
| :--- | :--- |
| `office_link` | Validates a local Office file, sets it as the active preview target, and returns its clickable `sidecar://` link |
| `office_read` | Extracts structured Markdown, tables, and speaker notes from `.docx`/`.doc`, `.xlsx`/`.xls`/`.csv`, or `.pptx`, plus its Sidecar preview link |
| `office_write_docx` | Generates a cleanly formatted `.docx` file from Markdown (headings, bold/italic, lists, tables) |
| `office_edit_docx` | Performs exact text replacements across `.docx` body paragraphs, tables, headers, and footers while preserving formatting |
| `office_write_xlsx` | Creates a multi-sheet `.xlsx` workbook from 2D row arrays |

---

## Installation

> Requirements: Node.js `>= 22` (or Antigravity installed and launched at least once; the installer auto-detects existing Node.js or Antigravity's bundled runtime). On Windows, Microsoft Word is optional and enables native-fidelity PDF conversion and `.doc` support.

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
    SIDECAR["Sidecar HTTP + SSE Server\nLive reload · Workspace scanner"]
    UI["Sidecar Web Viewer\ndocx-preview · SheetJS · PDF.js"]
    COM["Windows Word COM Worker\n(Optional · Native PDF / .doc)"]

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
| `~/.gemini/config/plugins/office-viewer/` | Plugin installation and built `dist/` directory |
| `~/.gemini/antigravity/plugin_data/office-viewer/` | Recent files, pinned workspace folders, and Word PDF cache |

### Local Development & Testing

```bash
# Install dependencies
npm install

# Build MCP Server, Sidecar HTTP/SSE Server, and browser assets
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
    ├── sidecar-server.ts        # Sidecar HTTP/SSE server
    ├── word-pdf-worker.ts       # Persistent Word COM -> PDF worker
    ├── win-helpers.ts           # Path validation, stores, and OS dialog helpers
    ├── parsers/                 # docx / xlsx / pptx parsers & writers
    └── sidecar-ui/              # Sidecar web UI & PDF.js engine
```

</details>

---

## Changelog

### v2.1.0
- Added cross-platform unified installer & uninstaller (`install.ps1`, `install.sh`, `uninstall.ps1`, `uninstall.sh`), auto-detecting `Node.js >= 22` or Antigravity `agy-node`, building `dist/`, and configuring the Sidecar Node executable path automatically.
- Added bilingual documentation (`README.md`, `README_EN.md`) and `docs/INSTALL_AGENT.md`.
- Added GitHub Actions CI workflow covering Windows and Ubuntu builds, e2e tests, and installer smoke tests.

---

## License & Feedback

- **License**: [MIT License](LICENSE)
- **Issues**: [GitHub Issues](https://github.com/RaidenMeiDes/antigravity-office-viewer/issues)
