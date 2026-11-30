# Agent 安装指南

适用于 Antigravity、Codex 和其他可以执行本地命令的 Agent。安装过程不发送模型请求，不修改客户端安装文件，也不会关闭正在运行的客户端。

## 已下载项目

1. 确认目录内存在 `plugin.json`，且 `name` 为 `office-viewer`。读取 `package.json` 获取版本号。
2. Windows 在项目目录执行 `powershell -NoProfile -ExecutionPolicy Bypass -File ./install.ps1`；macOS、Linux 执行 `sh ./install.sh`。
3. 安装器会自动优先使用本机 `Node.js >= 22`，若未安装则尝试使用 Antigravity 自带的 `agy-node`；安装过程中会自动安装依赖（若缺少 `node_modules`）、构建 `dist/` 产物，并将 `sidecars/viewer/sidecar.json` 中的 `command` 配置为当前 Node 可执行文件路径。
4. 确认命令以退出码 `0` 结束，并读取 `~/.gemini/config/plugins/office-viewer/.office-viewer-install.json` 核对 `version` 字段。
5. 向用户汇报安装版本与结果；如当前客户端尚未识别新插件，提醒用户完成手头任务后重新打开 Antigravity，**不要**强制关闭正在承载当前对话的客户端。

## 从 GitHub 安装

使用用户提供的仓库地址（`https://github.com/RaidenMeiDes/antigravity-office-viewer`）。先阅读 `README.md` 和本文件，克隆仓库（或下载源码压缩包并解压到临时工作目录），再执行上面的统一安装入口。

仅安装用户指定的项目：不修改其他插件、账户配置或聊天文件，不在当前对话发送测试提示，不要求管理员权限。

## 可以直接复制的提示词

> 请帮我安装 Antigravity Office Viewer：https://github.com/RaidenMeiDes/antigravity-office-viewer 。先阅读 README.md 和 docs/INSTALL_AGENT.md，使用项目提供的统一安装器，优先使用已有 Node.js 或 Antigravity 自带运行环境。保留其他插件、账户设置和聊天记录，不要强制退出当前客户端。安装后核对 `.office-viewer-install.json` 版本并告诉我结果；需要重启时最后提醒我。

若已下载到本地目录，将提示词中的链接替换为本地目录路径即可。

## 卸载

Windows 执行 `powershell -NoProfile -ExecutionPolicy Bypass -File ./uninstall.ps1`；macOS、Linux 执行 `sh ./uninstall.sh`（也可以从其他目录执行 `node scripts/uninstall.mjs`）。默认会移除插件目录与插件数据目录，传入 `--keep-data` 可保留最近打开列表、固定文件夹与 PDF 缓存。

卸载不会删除原生聊天记录、工作区文件、用户下载的源码或其他插件。
