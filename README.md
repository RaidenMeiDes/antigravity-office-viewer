# Office Viewer (`office-viewer` v2.1.0)

基于 Antigravity Sidecar 右侧面板的 Office 文档预览与读写插件。在聊天中左键点击专属 `sidecar://` 链接，即可直接在右侧面板打开预览 Word（`.docx` / `.doc`）、Excel（`.xlsx` / `.xls` / `.csv`）与 PowerPoint（`.pptx`），替代无法渲染 Office 文件的 `file:///` 预览。

## 核心特性

- **聊天左键直开**：通过 `sidecar://office-viewer/viewer/ui.html?path=...` 链接直接在 Antigravity 右侧辅助面板加载文档，避免 `file:///` 无法预览的问题。
- **多格式支持**：支持 `.docx`、`.doc`、`.xlsx`、`.xls`、`.csv`、`.pptx` 的可视化预览与结构化内容提取。
- **Word 双渲染模式**：
  - **极速前端渲染**：基于 `docx-preview` 与 `mammoth` 在浏览器侧快速排版渲染。
  - **原版保真 PDF 模式**：在 Windows 下通过常驻 Microsoft Word COM Worker 将文档转为缓存 PDF，配合 `pdfjs-dist`（内置 CJK 字符映射与标准字体）实现与桌面端一致的高保真分页预览；未安装 Word 时自动回退至纯 JS 渲染。
- **工作区效率增强**：内置项目文件夹抽屉（固定目录扫描）、最近打开列表、拖拽上传、系统原生文件选择框，以及基于 SSE（Server-Sent Events）的文件修改实时热刷新。

## 内置 MCP 工具

| 工具名称 | 功能说明 |
| :--- | :--- |
| `office_link` | 校验本地 Office 文件并设为当前预览目标，返回可左键直开的 `sidecar://` 链接 |
| `office_read` | 提取 `.docx`/`.doc`、`.xlsx`/`.xls`/`.csv`、`.pptx` 的结构化 Markdown 文本、表格及演讲者备注，并附带右侧预览链接 |
| `office_write_docx` | 将 Markdown 内容（标题、加粗/斜体、列表、表格）生成并保存为 `.docx` 文档 |
| `office_edit_docx` | 在现有 `.docx` 正文、表格、页眉页脚中执行精确文本替换并保留原有格式 |
| `office_write_xlsx` | 根据二维数组数据生成多工作表的 `.xlsx` 工作簿 |

## 环境要求

- **Node.js**：v22 及以上版本
- **Antigravity Desktop**：支持 Sidecar 右侧面板与 MCP 插件机制
- **Microsoft Word（可选，仅 Windows）**：用于 Word 原版保真 PDF 模式及 `.doc` 旧格式转换；若本机未安装 Word，会自动回退至纯 JS 渲染模式

## 安装与构建

1. 将仓库克隆到 Antigravity 插件目录：

   ```bash
   git clone https://github.com/RaidenMeiDes/antigravity-office-viewer.git ~/.gemini/config/plugins/office-viewer
   cd ~/.gemini/config/plugins/office-viewer
   ```

2. 安装依赖并构建产物（生成 `dist/` 目录）：

   ```bash
   npm install
   npm run build
   ```

3. **Node 路径提示**：`sidecars/viewer/sidecar.json` 中的 `"command"` 默认配置为 `"C:/Program Files/nodejs/node.exe"` 以保障 Windows Sidecar 启动稳定性。如果你的 Node.js 安装在其他路径（或非 Windows 平台），请按需修改该字段。

4. 在 Antigravity 插件管理页面启用 `office-viewer` 即可使用。

## 开发与测试

```bash
# 构建 MCP Server、Sidecar HTTP Server 与前端资源
npm run build

# 运行端到端测试（scripts/test-e2e.mjs）
npm test
```

## 目录结构

```text
office-viewer/
├── assets/logo.svg              # 插件图标
├── mcp_config.json              # MCP Server 启动配置
├── plugin.json                  # Antigravity 插件清单
├── rules/AGENTS.md              # 引导 Agent 优先使用 office_* 与 sidecar:// 链接的规则
├── scripts/
│   ├── build.mjs                # esbuild 打包与静态资源构建脚本
│   └── test-e2e.mjs             # Sidecar 服务与解析逻辑端到端测试
├── sidecars/viewer/sidecar.json # Sidecar 进程与右侧面板入口配置
├── skills/office-viewer/        # 插件配套 Skill 说明
└── src/
    ├── mcp-server.ts            # MCP Server（office_* 工具实现）
    ├── sidecar-server.ts        # Sidecar HTTP/SSE 服务
    ├── word-pdf-worker.ts       # 常驻 Word COM -> PDF 转换 Worker
    ├── win-helpers.ts           # 路径校验、状态持久化与 Windows 对话框辅助
    ├── parsers/                 # docx / xlsx / pptx 解析与生成
    └── sidecar-ui/              # 右侧预览面板前端源码与 PDF.js 引擎
```

## 开源协议

基于 [MIT License](LICENSE) 开源。
