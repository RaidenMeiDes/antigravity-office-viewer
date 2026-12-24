<div align="center">
  <img src="assets/logo.svg" width="72" height="72" alt="Office Viewer Logo" />
  <h1>Antigravity Office Viewer</h1>
  <p><strong>Antigravity Sidecar 右侧面板 Office 文档预览与读写插件</strong></p>
  <p>聊天左键直开右侧面板 · Word / Excel / PowerPoint 秒开预览 · 原版 PDF 保真与划词检索 · Excel 局部编辑 · 零连接阻塞热刷新</p>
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
- **Word 双渲染引擎 & 原版 PDF 文本层**：
  - **极速前端渲染**：基于 `docx-preview` 与 `mammoth` 在浏览器侧毫秒级渲染，支持纯净阅读模式切换。
  - **原版保真 PDF 模式（首屏零阻塞 + 自动回退）**：在 Windows 下通过常驻 Microsoft Word COM Worker（临时副本隔离 + 禁宏/弹窗）将文档转为缓存 PDF，配合 `pdfjs-dist`（内置 CJK 字符映射、标准字体与透明可选中 `TextLayer`）实现与桌面端一致的分页保真预览，支持**划词复制与原文搜索**；未命中缓存时先毫秒级展示极速网页排版，后台转换完成后无缝切换，超时或未安装 Word 时自动回退至纯 JS 渲染。
- **Excel / CSV 大表与 PowerPoint 原版模式**：
  - **Excel / CSV**：多工作表切换、服务端工作簿 LRU 缓存与全表 `q=` 筛选、增量行追加与跨分页合并单元格缝合、首行冻结、数值右对齐、整行复制与一键导出 Markdown。
  - **PowerPoint**：支持 `幻灯片` / `原版` / `大纲` 三态切换（Windows 下通过常驻 PowerPoint COM Worker 生成原版保真 PDF 并支持文本复制检索；未缓存时先秒开幻灯片，后台生成完毕再无缝切换，失败自动回退）以及演讲者备注查看。
- **快捷交互与工作区效率增强**：全局 `Ctrl+F` 搜索上下循环跳转、`Ctrl+滚轮` / `Ctrl+=/-/0` 缩放、`localStorage` 模式偏好记忆、**零长连接轻量短轮询热刷新**（彻底避免多页签耗尽浏览器同源 6 连接上限）与 AI 切换文档顶部提示横幅、**请求超时自动重试与一键重试恢复**、项目文件夹抽屉、拖拽上传与系统默认软件打开/资源管理器定位。
- **AI 读写与局部编辑工具**：模型可直接分页读取文档、生成 `.docx` / `.xlsx` 文件，或在保留原有样式、列宽、边框与格式的前提下精准替换 `.docx` 文本或局部修改 `.xlsx` 单元格与公式。

---

## 内置 MCP 工具

| 工具名称 | 功能说明 |
| :--- | :--- |
| `office_link` | 校验本地 Office 文件并设为当前预览目标，返回可左键直开的 `sidecar://` 链接 |
| `office_read` | 提取 `.docx`/`.doc`、`.xlsx`/`.xls`/`.csv`（支持 `rowStart`/`rowLimit` 分页）、`.pptx` 的结构化 Markdown 文本、表格与演讲者备注，并附带右侧预览链接 |
| `office_write_docx` | 将 Markdown 内容（标题、加粗/斜体、列表、表格）生成并保存为排版整洁的 `.docx` 文档 |
| `office_edit_docx` | 在现有 `.docx` 正文、表格、页眉页脚中执行精确文本替换并保留原有格式 |
| `office_write_xlsx` | 根据二维数组数据生成多工作表的 `.xlsx` 工作簿 |
| `office_edit_xlsx` | 在现有 `.xlsx` 工作簿中精准修改指定单元格（值或公式）或追加新行，完整保留原表样式、边框、列宽与未改动公式 |

---

## 安装与卸载

> 环境要求：Node.js `>= 22`（或已安装并启动过一次 Antigravity，安装器会自动探测客户端自带运行环境）。Windows 下如需使用 Word / PowerPoint 原版保真 PDF 模式与 `.doc` 转换，需本机安装 Microsoft Office；未安装时会自动回退至纯 JS 渲染。

> **直接下载最新安装包（v2.4.0）**：前往 [GitHub Releases 最新版本](https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/latest) 下载 `antigravity-office-viewer.zip`（直链：[antigravity-office-viewer.zip](https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/latest/download/antigravity-office-viewer.zip)）。覆盖升级时无需退出 Antigravity，直接重新运行对应平台的安装脚本即可安全就地替换并保留历史记录。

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
    SIDECAR["Sidecar HTTP 服务\n轻量短轮询热刷新 · /preload.js 桥接 · 工作区扫描"]
    UI["右侧 Web 预览面板\ndocx-preview · SheetJS · PDF.js"]
    COM["Windows Word / PPT COM Worker\n(可选 · 原版保真 PDF / .doc)"]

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
| `OFFICE_VIEWER_DISABLE_UPDATE_CHECK=1` | 禁用 Sidecar 后台自动检查 GitHub Releases 新版本（设为 `1` 或 `true` 时生效） |
| `~/.gemini/config/plugins/office-viewer/` | 插件程序与构建产物安装目录 |
| `~/.gemini/antigravity/plugin_data/office-viewer/` | 最近打开记录、固定项目文件夹与 Word PDF 缓存目录 |

### 本地开发与测试

```bash
# 安装依赖
npm install

# 构建 MCP Server、Sidecar HTTP 服务与前端静态资源
npm run build

# 运行端到端测试（Windows 本机含 Word COM PDF 与短轮询/SSE 回归验证）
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
    ├── sidecar-server.ts        # Sidecar HTTP 服务（轻量短轮询热刷新 + /preload.js 桥接 + 兼容 SSE）
    ├── word-pdf-worker.ts       # 常驻 Word COM -> PDF 转换 Worker
    ├── ppt-pdf-worker.ts        # 常驻 PowerPoint COM -> PDF 转换 Worker
    ├── win-helpers.ts           # 路径校验、状态持久化与系统对话框辅助
    ├── parsers/                 # docx / xlsx / pptx 解析与生成
    └── sidecar-ui/              # 右侧预览面板前端源码与 PDF.js 引擎
```

</details>

---

## 更新日志

### v2.4.0
- **智能情景右键菜单与零冲突兼容设计**：右侧预览区（仅限定 `#stage` 冒泡阶段）按选中文本、Excel 单元格/行/列、PPT 幻灯片与 Word/PDF 空白区智能呈现右键菜单，支持带出处复制、文档内搜索、按单元格值筛选、复制行列/Markdown 与 5 项 AI 快捷指令（解释、翻译、润色、总结、纠错）；自动避让 `e.defaultPrevented`、可编辑输入框，支持 `Shift/Ctrl/Alt + 右键` 直通原生或第三方右键插件，并完整支持方向键 / `Home` / `End` / `Tab` / `Shift+F10` 键盘操作。
- **划词悬浮工具条、官方批注直挂对话框与标签页标题同步**：划词自动浮现轻量工具条（批注、引用、复制、搜索，支持 `Esc` 与选区变化自动收起）；通过 Antigravity 官方 `window.sidecar.ui.addArtifactComment` 与 `setTabTitle` 将内联批注弹窗（`Ctrl+Enter` 提交）和 AI 快捷指令直挂主对话输入框并同步标签页文件名，无绑定会话或独立视图下自动附带剪贴板引用兜底；支持 Windows UNC 共享路径转 `file://` URI。
- **可折叠目录大纲、沉浸阅读与跨重启持久化阅读进度**：新增统一目录大纲抽屉（`☰`，自动识别 Word 标题、PDF 书签/页码、PPT 幻灯片与 Excel 工作表并自动滚动定位当前项）、沉浸阅读模式（`Alt+Z` 切换、`Esc` 退出）及 60 份文档 LRU 阅读进度记忆；服务端新增受 Token 保护的磁盘级 `GET/POST /api/ui-state`（支持单键与原子批量 `patch` 写入），使 4 项独立功能开关、视图偏好与阅读进度在动态端口重启后依然持久保留。

### v2.3.0
- **非阻塞 GitHub 新版本提醒与一键复制升级指令**：Sidecar 服务端新增带 24 小时磁盘缓存、2 小时失败退避、3.5 秒超时与专用 `HTTPS_PROXY`/`HTTP_PROXY`/`NO_PROXY` 代理隧道的版本检测接口（`GET /api/update-check`）及官方仓库外链白名单接口（`POST /api/open-release`）；右侧面板新增可忽略的顶部温和更新提示条（支持一键复制 Agent 升级指令与浏览器打开 Release）及右上角 `⋯` 菜单手动「检查插件更新」入口，可通过 `OFFICE_VIEWER_DISABLE_UPDATE_CHECK=1` 关闭。
- **PowerPoint 母版/版式继承、媒体去重与标题字重还原**：解析并继承 `slideLayout` / `slideMaster` 背景（含 `<p:bgRef>`）、占位框坐标与默认样式及遵循 `showMasterSp` 的装饰性形状/图片；移除标题强制加粗，按原稿 `b="0"`/`b="1"` 与母版样式还原字重；引入 `payload.media` 媒体去重表（`bgImageId`/`imageId`），跨页共用底图与 Logo 仅编码并传输一次。
- **原版 PDF 内存上限优化与工程健壮性加固**：宽窗或放大状态改为按原生 DPR 渲染，避免多页缓存时画布显存暴涨（保持窄窗 1800px 超采样清晰度）；修复带连字符预发布语义化版本比较、断网缓存回退与网址标准化校验，并通过 `resolvePackageVersion()` 统一读取包版本号。

### v2.2.2
- **PowerPoint「幻灯片」真比例画布与完整版式渲染**：重构为 1:1 逻辑像素舞台（`slideWidthPx × slideHeightPx`）配合 CSS `transform: scale()` 等比自适应缩放，修复窄侧栏下文字截断、行高溢出与元素错位；新增解析并渲染幻灯片背景色/背景图（`<p:bg>`）、主题配色（`ppt/theme/theme1.xml`）、形状卡片/圆角矩形与直线/分隔线（`p:sp` / `p:cxnSp`）、项目符号/斜体/下划线/上下标与段距、表格列宽与单元格样式，以及大字号兜底标题识别。
- **原版 PDF 低倍率超采样清晰度优化**：针对窄右侧面板未放大时文字与矢量图偏糊问题，将 `pdfjs-dist` 渲染底层画布升级为自适应 HiDPI 超采样（等效宽 `>= 1800px` / 最小 `2.25×`，上限 `4×`、`3840px` 单边与 `1000 万` 像素），改用精确 `transform` 矩阵、`alpha: false` 与 `imageSmoothingQuality = 'high'` 消除子像素拉伸模糊，并将页面画布缓存上限调为 `8` 页以平衡清晰度与内存占用。

### v2.2.1
- **彻底解决右侧面板偶发无限转圈 / 加载不出**：新增零常驻连接 `GET /api/poll` 轻量短轮询替代前端持久 `EventSource`，彻底消除多标签 / 隐藏页签占满 Chromium HTTP/1.1 同源 6 连接上限及 Windows `fs.watch` 目录句柄泄漏问题（服务端保留 `/api/events` 兼容并设连接上限）。
- **首屏永不阻塞与原版 PDF 自动回退**：Word / PowerPoint 偏好「原版 PDF」且未命中缓存时，先毫秒级渲染极速排版 / 幻灯片，后台异步转换 PDF 完成后无缝切入；COM 转换前对 `<= 30 MB` 文件拷贝临时副本隔离本地 Word / WPS 文件锁，禁用宏与弹窗并将单次超时缩至 `22s`，失败自动回退纯 JS 预览而非白屏报错。
- **前端请求超时重试与一键恢复**：为 `apiFetch` / `fetchBinary` 增加 `AbortController` 超时保护与瞬断 / 502 / 503 / 504 自动重试，错误页新增「↻ 重试加载」按钮。
- **Sidecar 宿主协议对齐与进程防崩加固**：新增 `/preload.js` 桥接 Antigravity 官方 `sidecar_sdk/preload.js`（带兜底实现），`sidecar.json` 配置 `NODE_USE_ENV_PROXY=0`；`recent.json` / `active_file.json` 并发写改为非致命容错与去重；延迟启动后异步清缓存、补充全局异常捕获与 HTTP 超时调优，并取消 `/api/meta` 无条件后台拉起 `WINWORD.EXE` 预热。

### v2.2.0
- **原版 PDF 可选中、可检索、刷新不丢进度**：为 `pdfjs-dist` 集成透明 `TextLayer` 支持划词复制与关键词检索，按单页比例预布局消除横竖混排页滚动抖动，刷新时保留当前滚动位置。
- **PowerPoint 原版保真 PDF 模式**：新增常驻 `PptPdfWorker`（通过 PowerPoint COM `SaveAs(..., 32)` 导出并缓存，不关闭用户自有演示窗口），顶部切换为 `幻灯片` / `原版` / `大纲` 三态。
- **全局 `Ctrl+F` 搜索与快捷缩放**：全模式支持 `Ctrl+F` 搜索与 `Enter`/`Shift+Enter`（及 `▲`/`▼`）循环跳转命中项；Word 与 PDF 模式支持 `Ctrl+滚轮` 与 `Ctrl+=/−/0` 缩放，记忆默认视图偏好，并在后台切换激活文件时通过双路 SSE 弹出顶部切换提示条。
- **Excel 大表性能与实用能力升级**：新增工作簿 LRU 缓存、服务端 `q=` 全表筛选、增量追加渲染与跨分页合并单元格缝合（`spanId`）、冻结首行、数值右对齐、整行复制及一键复制 Markdown。
- **MCP 工具扩展**：新增 `office_edit_xlsx`（无损样式的单元格/公式修改与追加行），并为 `office_read` 增加 `rowStart` / `rowLimit` 分页参数。
- **稳定性与 Bug 修复**：修复 Windows 下「系统默认软件打开」与「资源管理器定位」无响应问题（改用 `ProcessStartInfo` + `-STA` + `WindowStyle=Normal` 并返回明确 Toast 提示）；修复拖拽上传 `.docx` 切纯文空白、`.doc` 并发打开双 Word COM 抢锁，以及 Windows 运行时就地覆盖升级的目录锁问题。

### v2.1.0
- 新增跨平台统一安装与卸载器（`install.ps1` / `install.sh` / `uninstall.ps1` / `uninstall.sh`），自动检测 `Node.js >= 22` 或 Antigravity `agy-node`、构建产物并配置 Sidecar Node 路径。
- 完善 `README.md`、`README_EN.md` 与 `docs/INSTALL_AGENT.md`，支持直接将仓库交给 Agent 自动安装。
- 新增 GitHub Actions CI 工作流（Windows + Ubuntu），覆盖构建、Sidecar/MCP 端到端测试与安装器冒烟测试。

---

## 协议与反馈

- **开源协议**：[MIT License](LICENSE)
- **问题反馈**：[GitHub Issues](https://github.com/RaidenMeiDes/antigravity-office-viewer/issues)
