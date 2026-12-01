<div align="center">
  <img src="assets/logo.svg" width="72" height="72" alt="Office Viewer Logo" />
  <h1>Antigravity Office Viewer</h1>
  <p><strong>Antigravity Sidecar 右侧面板 Office 文档预览与读写插件</strong></p>
  <p>聊天左键直开右侧面板 · Word / Excel / PowerPoint 预览 · Word 原版保真 PDF 切换 · 项目文件夹抽屉 · 实时热刷新</p>
  <p>
    <a href="https://github.com/RaidenMeiDes/antigravity-office-viewer/actions/workflows/ci.yml"><img src="https://img.shields.io/github/actions/workflow/status/RaidenMeiDes/antigravity-office-viewer/ci.yml?label=CI" height="20" alt="CI" /></a>
    <a href="https://github.com/RaidenMeiDes/antigravity-office-viewer/releases"><img src="https://img.shields.io/github/v/release/RaidenMeiDes/antigravity-office-viewer?color=2563eb" height="20" alt="Release" /></a>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-16a34a" height="20" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Node.js-%3E%3D22-339933" height="20" alt="Node.js >= 22" />
    <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-475569" height="20" alt="Platform" />
  </p>
  <p><strong>简体中文</strong> | <a href="README_EN.md">English</a></p>
  <p>
    <a href="#界面预览">界面预览</a> |
    <a href="#主要功能">主要功能</a> |
    <a href="#内置-mcp-工具">内置 MCP 工具</a> |
    <a href="#安装与卸载">安装与卸载</a> |
    <a href="#架构与开发">架构与开发</a> |
    <a href="#更新日志">更新日志</a>
  </p>
</div>

> 基于 Antigravity 官方 MCP 与 Sidecar 右侧面板协议本地运行，只读写你指定的本地文档，不修改客户端安装包，也不上传任何文件到外部服务器。

---

## 界面预览

<table>
  <tr>
    <td align="center" width="50%">
      <img src="docs/screenshots/preview-word.png" alt="Word 文档右侧面板预览" width="100%" /><br />
      <sub><strong>Word 预览</strong>：极速前端渲染与原版保真 PDF 双引擎一键切换</sub>
    </td>
    <td align="center" width="50%">
      <img src="docs/screenshots/preview-excel.png" alt="Excel 工作簿右侧面板预览" width="100%" /><br />
      <sub><strong>Excel / CSV 预览</strong>：多工作表切换、清晰网格与分页浏览</sub>
    </td>
  </tr>
  <tr>
    <td align="center" colspan="2">
      <img src="docs/screenshots/preview-pptx.png" alt="PowerPoint 幻灯片右侧面板预览" width="76%" /><br />
      <sub><strong>PowerPoint 预览</strong>：幻灯片画布、底部缩略图导航与演讲者备注</sub>
    </td>
  </tr>
</table>

---

## 主要功能

- **聊天左键直开右侧预览**：通过 `sidecar://office-viewer/viewer/ui.html?path=...` 专属链接直接在 Antigravity 右侧辅助面板打开文档，彻底替代无法渲染 Office 文件的 `file:///` 链接。
- **多格式预览与文本提取**：支持 `.docx`、`.doc`、`.xlsx`、`.xls`、`.csv`、`.pptx` 的可视化渲染与结构化 Markdown / 表格 / 演讲者备注提取。
- **Word 双渲染引擎**：
  - **极速前端渲染**：基于 `docx-preview` 与 `mammoth` 在浏览器侧毫秒级渲染，并支持纯阅读模式切换。
  - **原版保真 PDF 模式**：在 Windows 下通过常驻 Microsoft Word COM Worker 将文档转为缓存 PDF，配合 `pdfjs-dist`（内置 CJK 字符映射与标准字体）实现与桌面端一致的分页保真预览；未安装 Word 时自动回退至纯 JS 渲染。
- **Excel / CSV 与 PowerPoint 专属视图**：Excel 支持多工作表切换与分页浏览；PowerPoint 支持逐页幻灯片预览与演讲者备注查看。
- **工作区效率增强**：内置项目文件夹抽屉（自动扫描工作区与固定文件夹中的 Office 文件）、最近打开记录、拖拽上传、系统原生文件选择框，以及基于 SSE（Server-Sent Events）的文件修改实时热刷新。
- **AI 读写与生成工具**：模型可直接读取文档内容、生成排版整洁的 `.docx` / `.xlsx` 文件，或在保留原有格式的前提下精准替换 `.docx` 正文、表格及页眉页脚文本。

---

## 内置 MCP 工具

| 工具名称 | 功能说明 |
| :--- | :--- |
| `office_link` | 校验本地 Office 文件并设为当前预览目标，返回可左键直开的 `sidecar://` 链接 |
| `office_read` | 提取 `.docx`/`.doc`、`.xlsx`/`.xls`/`.csv`、`.pptx` 的结构化 Markdown 文本、表格与演讲者备注，并附带右侧预览链接 |
| `office_write_docx` | 将 Markdown 内容（标题、加粗/斜体、列表、表格）生成并保存为排版整洁的 `.docx` 文档 |
| `office_edit_docx` | 在现有 `.docx` 正文、表格、页眉页脚中执行精确文本替换并保留原有格式 |
| `office_write_xlsx` | 根据二维数组数据生成多工作表的 `.xlsx` 工作簿 |

---

## 安装与卸载

> 环境要求：Node.js `>= 22`（或已安装并启动过一次 Antigravity，安装器会自动探测客户端自带运行环境）。Windows 下如需使用 Word 原版保真 PDF 模式与 `.doc` 转换，需本机安装 Microsoft Word；未安装时会自动回退至纯 JS 渲染。

### 方式一：发给 Agent 自动安装（推荐）

把下面这段话直接发给 Antigravity 或其他可执行本地命令的 Agent：

> 请帮我安装 Antigravity Office Viewer：https://github.com/RaidenMeiDes/antigravity-office-viewer 。先阅读 README.md 和 docs/INSTALL_AGENT.md，使用项目提供的统一安装器，优先使用已有 Node.js 或 Antigravity 自带运行环境。保留其他插件、账户设置和聊天记录，不要强制退出当前客户端。安装后核对 `.office-viewer-install.json` 版本并告诉我结果；需要重启时最后提醒我。

详细步骤见 [Agent 安装指南](docs/INSTALL_AGENT.md)。

### 方式二：命令行安装

克隆仓库（或下载源码解压）后，在项目根目录运行对应平台的统一安装器，脚本会自动安装依赖、构建 `dist/` 产物并配置 `sidecars/viewer/sidecar.json` 中的 Node 路径：

```powershell
# Windows (PowerShell)
powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
```

```sh
# macOS / Linux
sh ./install.sh
```

覆盖安装会保留已有设置，不会强制关闭客户端。完成当前任务后重新打开 Antigravity 即可在插件管理与右侧面板中使用。

### 卸载

```powershell
# Windows (PowerShell)
powershell -NoProfile -ExecutionPolicy Bypass -File .\uninstall.ps1
```

```sh
# macOS / Linux
sh ./uninstall.sh
```

如需保留缓存及最近打开记录等插件数据，可追加 `--keep-data` 参数。卸载不会影响原有聊天记录、账户设置或其他插件。

---

## 架构与开发

```mermaid
flowchart LR
    CHAT["Antigravity 聊天区\nsidecar:// 专属预览链接"]
    MCP["MCP Server\noffice_read / link / write / edit"]
    SIDECAR["Sidecar HTTP + SSE 服务\n文件监听热刷新 · 工作区扫描"]
    UI["右侧 Web 预览面板\ndocx-preview · SheetJS · PDF.js"]
    COM["Windows Word COM Worker\n(可选 · 原版保真 PDF / .doc)"]

    CHAT <--> MCP
    CHAT <--> UI
    MCP <--> SIDECAR
    UI <--> SIDECAR
    SIDECAR -.可选按需.-> COM
```

<details>
<summary><strong>展开查看环境变量、数据目录、开发测试命令与目录结构</strong></summary>

### 环境变量与文件路径

| 名称 / 路径 | 说明 |
| :--- | :--- |
| `OFFICE_VIEWER_DATA_DIR` | 自定义共享数据目录（用于存储最近打开列表、固定文件夹与 PDF 缓存） |
| `SKIP_WORD_PDF_TEST=1` | 运行端到端测试时跳过依赖本机 Microsoft Word COM 的 PDF 转换用例（适用于无 Word 的 CI 环境） |
| `~/.gemini/config/plugins/office-viewer/` | 插件程序与构建产物安装目录 |
| `~/.gemini/antigravity/plugin_data/office-viewer/` | 最近打开记录、固定项目文件夹与 Word PDF 缓存目录 |

### 本地开发与测试

```bash
# 安装依赖
npm install

# 构建 MCP Server、Sidecar HTTP/SSE Server 与前端静态资源
npm run build

# 运行端到端测试（Windows 本机含 Word COM PDF 与 SSE 热刷新验证）
npm test
```

### 目录结构

```text
office-viewer/
├── .github/workflows/ci.yml     # GitHub Actions 跨平台构建与测试工作流
├── assets/logo.svg              # 插件图标
├── docs/INSTALL_AGENT.md        # Agent 自动安装指南
├── install.ps1 / install.sh     # 统一安装入口（Windows / macOS / Linux）
├── uninstall.ps1 / uninstall.sh # 统一卸载入口
├── mcp_config.json              # MCP Server 启动配置
├── plugin.json                  # Antigravity 插件清单
├── rules/AGENTS.md              # 引导 Agent 优先使用 office_* 与 sidecar:// 链接的规则
├── scripts/
│   ├── build.mjs                # esbuild 打包与静态资源构建脚本
│   ├── install.mjs              # 跨平台安装逻辑（自动配置 Node 路径与构建）
│   ├── uninstall.mjs            # 跨平台卸载逻辑
│   └── test-e2e.mjs             # Sidecar 服务、MCP 与解析逻辑端到端测试
├── sidecars/viewer/sidecar.json # Sidecar 进程与右侧面板入口配置
├── skills/office-viewer/        # 插件配套 Skill 说明
└── src/
    ├── mcp-server.ts            # MCP Server（office_* 工具实现）
    ├── sidecar-server.ts        # Sidecar HTTP/SSE 服务
    ├── word-pdf-worker.ts       # 常驻 Word COM -> PDF 转换 Worker
    ├── win-helpers.ts           # 路径校验、状态持久化与系统对话框辅助
    ├── parsers/                 # docx / xlsx / pptx 解析与生成
    └── sidecar-ui/              # 右侧预览面板前端源码与 PDF.js 引擎
```

</details>

---

## 更新日志

### v2.1.0
- 新增跨平台统一安装与卸载器（`install.ps1` / `install.sh` / `uninstall.ps1` / `uninstall.sh`），自动检测 `Node.js >= 22` 或 Antigravity `agy-node`、构建产物并配置 Sidecar Node 路径。
- 完善 `README.md`、`README_EN.md` 与 `docs/INSTALL_AGENT.md`，支持直接将仓库交给 Agent 自动安装。
- 新增 GitHub Actions CI 工作流（Windows + Ubuntu），覆盖构建、Sidecar/MCP 端到端测试与安装器冒烟测试。

---

## 协议与反馈

- **开源协议**：[MIT License](LICENSE)
- **问题反馈**：[GitHub Issues](https://github.com/RaidenMeiDes/antigravity-office-viewer/issues)
