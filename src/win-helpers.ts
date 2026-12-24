import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawn, execFile } from 'node:child_process';
import { fileURLToPath } from 'node:url';

export interface RecentFileEntry {
  path: string;
  name: string;
  ext: string;
  openedAt: string;
}

export interface ResolvedFile {
  path: string;
  name: string;
  ext: string;
  size: number;
  mtimeMs: number;
}

export const SUPPORTED_EXTENSIONS = new Set([
  '.docx',
  '.doc',
  '.xlsx',
  '.xls',
  '.csv',
  '.pptx',
]);

export const MAX_OFFICE_FILE_BYTES = 100 * 1024 * 1024;

/**
 * Checks whether a raw or resolved path targets a UNC network share (\\host\share or //host/share).
 */
export function isUncPath(inputPath: string): boolean {
  let raw = inputPath.trim();
  if (
    (raw.startsWith('"') && raw.endsWith('"')) ||
    (raw.startsWith("'") && raw.endsWith("'"))
  ) {
    raw = raw.slice(1, -1).trim();
  }
  if (/^file:\/\/[^/]/i.test(raw)) {
    const rest = raw.slice('file://'.length);
    if (!rest.toLowerCase().startsWith('localhost/')) {
      return true;
    }
  }
  return raw.startsWith('\\\\') || raw.startsWith('//');
}

/**
 * Verifies a file does not exceed the configured byte size limit before loading into memory.
 */
export function assertFileSizeLimit(
  filePath: string,
  maxBytes = MAX_OFFICE_FILE_BYTES,
): number {
  const stat = fs.statSync(filePath);
  if (stat.size > maxBytes) {
    const mb = (stat.size / (1024 * 1024)).toFixed(1);
    const limitMb = Math.round(maxBytes / (1024 * 1024));
    throw new Error(`文件过大 (${mb} MB)，超过 ${limitMb} MB 安全上限`);
  }
  return stat.size;
}

/**
 * Atomically writes a file via a unique temporary sibling file and rename,
 * with Windows EPERM/EBUSY retry and safe fallback when overwriting an existing file.
 */
export function atomicWriteFileSync(
  targetPath: string,
  data: string | Buffer,
): void {
  const dir = path.dirname(targetPath);
  fs.mkdirSync(dir, { recursive: true });
  const tmpPath = path.join(
    dir,
    `.${path.basename(targetPath)}.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}.tmp`,
  );
  try {
    if (typeof data === 'string') {
      fs.writeFileSync(tmpPath, data, 'utf-8');
    } else {
      fs.writeFileSync(tmpPath, data);
    }
    let renamed = false;
    let lastErr: any = null;
    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        fs.renameSync(tmpPath, targetPath);
        renamed = true;
        break;
      } catch (err: any) {
        lastErr = err;
        const code = err?.code;
        if (code !== 'EPERM' && code !== 'EBUSY' && code !== 'EACCES') {
          throw err;
        }
        // Brief busy-wait before retry on transient Windows file-lock / AV scan
        const until = Date.now() + 25 * (attempt + 1);
        while (Date.now() < until) {
          // spin
        }
      }
    }
    if (!renamed) {
      if (process.platform === 'win32') {
        fs.copyFileSync(tmpPath, targetPath);
      } else {
        throw lastErr;
      }
    }
  } finally {
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {}
  }
}

/**
 * Enforces an LRU cap on a cache directory by file count and cumulative byte size,
 * while cleaning up stale temporary files.
 */
export function pruneCacheDir(
  dir: string,
  maxFiles = 100,
  maxBytes = 500 * 1024 * 1024,
): void {
  try {
    if (!fs.existsSync(dir)) return;
    const entries = fs.readdirSync(dir, { withFileTypes: true });
    const now = Date.now();
    const files: Array<{ fullPath: string; size: number; lastUsedMs: number }> = [];
    let totalBytes = 0;

    for (const entry of entries) {
      if (!entry.isFile()) continue;
      const fullPath = path.join(dir, entry.name);
      try {
        const st = fs.statSync(fullPath);
        if (entry.name.endsWith('.tmp')) {
          if (now - st.mtimeMs > 10 * 60 * 1000) {
            fs.rmSync(fullPath, { force: true });
          }
          continue;
        }
        const lastUsedMs = Math.max(st.atimeMs || 0, st.mtimeMs || 0);
        files.push({ fullPath, size: st.size, lastUsedMs });
        totalBytes += st.size;
      } catch {}
    }

    if (files.length <= maxFiles && totalBytes <= maxBytes) return;

    files.sort((a, b) => a.lastUsedMs - b.lastUsedMs);
    let remainingCount = files.length;
    for (const item of files) {
      if (remainingCount <= maxFiles && totalBytes <= maxBytes) break;
      try {
        fs.rmSync(item.fullPath, { force: true });
        remainingCount--;
        totalBytes -= item.size;
      } catch {}
    }
  } catch {}
}

/**
 * Removes leftover temporary upload files on startup.
 */
export function cleanupStaleUploads(
  tmpDir: string,
  maxAgeMs = 30 * 60 * 1000,
): void {
  try {
    if (!fs.existsSync(tmpDir)) return;
    const now = Date.now();
    for (const entry of fs.readdirSync(tmpDir, { withFileTypes: true })) {
      if (!entry.isFile()) continue;
      const fullPath = path.join(tmpDir, entry.name);
      try {
        const st = fs.statSync(fullPath);
        if (now - st.mtimeMs >= maxAgeMs) {
          fs.rmSync(fullPath, { force: true });
        }
      } catch {}
    }
  } catch {}
}

function hasMagicHeader(filePath: string, expected: Buffer): boolean {
  let fd: number | null = null;
  try {
    const st = fs.statSync(filePath);
    if (!st.isFile() || st.size < expected.length) return false;
    fd = fs.openSync(filePath, 'r');
    const head = Buffer.alloc(expected.length);
    const bytesRead = fs.readSync(fd, head, 0, expected.length, 0);
    return bytesRead === expected.length && head.equals(expected);
  } catch {
    return false;
  } finally {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {}
    }
  }
}

/**
 * Normalizes a local file path or file:// URI and verifies that the target file exists.
 */
export function resolveLocalPath(inputPath: string): ResolvedFile {
  let raw = inputPath.trim();
  if (
    (raw.startsWith('"') && raw.endsWith('"')) ||
    (raw.startsWith("'") && raw.endsWith("'"))
  ) {
    raw = raw.slice(1, -1).trim();
  }
  if (/^file:\/\//i.test(raw)) {
    raw = fileURLToPath(raw);
  }
  const normalized = path.resolve(raw);
  if (!fs.existsSync(normalized)) {
    throw new Error(`找不到文件: ${normalized}`);
  }
  const stat = fs.statSync(normalized);
  if (!stat.isFile()) {
    throw new Error(`目标路径不是文件: ${normalized}`);
  }
  return {
    path: normalized,
    name: path.basename(normalized),
    ext: path.extname(normalized).toLowerCase(),
    size: stat.size,
    mtimeMs: stat.mtimeMs,
  };
}

/**
 * Ensures the parent directory for a target output path exists.
 */
export function ensureParentDir(targetPath: string): string {
  let raw = targetPath.trim();
  if (/^file:\/\//i.test(raw)) {
    raw = fileURLToPath(raw);
  }
  const normalized = path.resolve(raw);
  fs.mkdirSync(path.dirname(normalized), { recursive: true });
  return normalized;
}

/**
 * Persistent store for recently opened Office files.
 */
export class RecentFilesStore {
  private readonly filePath: string;

  constructor(dataDir: string) {
    fs.mkdirSync(dataDir, { recursive: true });
    this.filePath = path.join(dataDir, 'recent.json');
  }

  list(): RecentFileEntry[] {
    try {
      if (!fs.existsSync(this.filePath)) return [];
      const raw = fs.readFileSync(this.filePath, 'utf-8');
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  record(file: ResolvedFile): RecentFileEntry[] {
    const items = this.list().filter(
      (item) => item.path.toLowerCase() !== file.path.toLowerCase(),
    );
    items.unshift({
      path: file.path,
      name: file.name,
      ext: file.ext,
      openedAt: new Date().toISOString(),
    });
    const trimmed = items.slice(0, 20);
    atomicWriteFileSync(this.filePath, JSON.stringify(trimmed, null, 2));
    return trimmed;
  }
}

export interface ScannedOfficeFile {
  path: string;
  name: string;
  relPath: string;
  ext: string;
  size: number;
  mtimeMs: number;
}

export interface FolderScanResult {
  folder: string;
  folderName: string;
  exists: boolean;
  files: ScannedOfficeFile[];
}

const IGNORED_SCAN_DIRS = new Set([
  '.git',
  'node_modules',
  '.venv',
  'venv',
  '__pycache__',
  'dist',
  '.next',
]);

/**
 * Persistent store for pinned project folders.
 */
export class PinnedFoldersStore {
  private readonly filePath: string;

  constructor(dataDir: string) {
    fs.mkdirSync(dataDir, { recursive: true });
    this.filePath = path.join(dataDir, 'folders.json');
  }

  list(): string[] {
    try {
      if (!fs.existsSync(this.filePath)) return [];
      const parsed = JSON.parse(fs.readFileSync(this.filePath, 'utf-8'));
      return Array.isArray(parsed)
        ? parsed.filter((item) => typeof item === 'string' && item.trim().length > 0)
        : [];
    } catch {
      return [];
    }
  }

  add(folderPath: string): string[] {
    const resolved = path.resolve(folderPath.trim());
    if (!fs.existsSync(resolved) || !fs.statSync(resolved).isDirectory()) {
      throw new Error(`找不到有效文件夹: ${resolved}`);
    }
    const items = this.list().filter(
      (item) => item.toLowerCase() !== resolved.toLowerCase(),
    );
    items.unshift(resolved);
    const trimmed = items.slice(0, 12);
    atomicWriteFileSync(this.filePath, JSON.stringify(trimmed, null, 2));
    return trimmed;
  }

  remove(folderPath: string): string[] {
    const resolved = path.resolve(folderPath.trim());
    const items = this.list().filter(
      (item) => item.toLowerCase() !== resolved.toLowerCase(),
    );
    atomicWriteFileSync(this.filePath, JSON.stringify(items, null, 2));
    return items;
  }
}

/**
 * Non-blocking async recursive scanner for Office files across folders.
 */
export async function scanOfficeFilesInFoldersAsync(
  folders: string[],
  maxDepth = 3,
  maxFilesPerFolder = 60,
): Promise<FolderScanResult[]> {
  return Promise.all(
    folders.map(async (folder): Promise<FolderScanResult> => {
      const resolvedFolder = path.resolve(folder);
      const folderName = path.basename(resolvedFolder) || resolvedFolder;
      try {
        const rootStat = await fs.promises.stat(resolvedFolder);
        if (!rootStat.isDirectory()) {
          return { folder: resolvedFolder, folderName, exists: false, files: [] };
        }
      } catch {
        return { folder: resolvedFolder, folderName, exists: false, files: [] };
      }

      const collected: ScannedOfficeFile[] = [];
      const walk = async (dir: string, depth: number): Promise<void> => {
        if (depth > maxDepth) return;
        let entries: fs.Dirent[];
        try {
          entries = await fs.promises.readdir(dir, { withFileTypes: true });
        } catch {
          return;
        }
        const subDirs: string[] = [];
        for (const entry of entries) {
          if (entry.name.startsWith('~$')) continue;
          const fullPath = path.join(dir, entry.name);
          if (entry.isDirectory()) {
            if (!IGNORED_SCAN_DIRS.has(entry.name)) subDirs.push(fullPath);
          } else if (entry.isFile()) {
            const ext = path.extname(entry.name).toLowerCase();
            if (!SUPPORTED_EXTENSIONS.has(ext)) continue;
            try {
              const st = await fs.promises.stat(fullPath);
              collected.push({
                path: fullPath,
                name: entry.name,
                relPath: path.relative(resolvedFolder, fullPath),
                ext,
                size: st.size,
                mtimeMs: st.mtimeMs,
              });
            } catch {
              // skip unreadable files
            }
          }
        }
        for (const sub of subDirs) {
          await walk(sub, depth + 1);
        }
      };

      await walk(resolvedFolder, 0);
      collected.sort((a, b) => b.mtimeMs - a.mtimeMs);
      return {
        folder: resolvedFolder,
        folderName,
        exists: true,
        files: collected.slice(0, maxFilesPerFolder),
      };
    }),
  );
}

/**
 * Opens a native folder browser dialog (Windows PowerShell / macOS osascript).
 */
export function openFolderDialog(): Promise<string | null> {
  if (process.platform === 'darwin') {
    return new Promise((resolve, reject) => {
      execFile(
        'osascript',
        ['-e', 'POSIX path of (choose folder with prompt "选择包含 Office 文档的项目文件夹")'],
        { encoding: 'utf8', timeout: 120000 },
        (err, stdout, stderr) => {
          if (err) {
            if (/User canceled|\(-128\)/i.test(`${stderr || ''} ${err.message}`)) {
              resolve(null);
              return;
            }
            reject(new Error(`打开文件夹选择框失败: ${stderr || err.message}`));
            return;
          }
          const selected = (stdout || '').trim();
          resolve(selected.length > 0 ? selected : null);
        },
      );
    });
  }

  if (process.platform !== 'win32') {
    return Promise.reject(
      new Error('当前系统不支持原生文件夹选择框，请直接输入文件夹路径'),
    );
  }

  return new Promise((resolve, reject) => {
    const script = `
      [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
      Add-Type -AssemblyName System.Windows.Forms
      $owner = New-Object System.Windows.Forms.Form
      $owner.TopMost = $true
      $owner.ShowInTaskbar = $false
      $owner.Opacity = 0
      $owner.WindowState = [System.Windows.Forms.FormWindowState]::Minimized
      $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
      $dialog.Description = "选择包含 Office 文档的项目文件夹"
      $dialog.ShowNewFolderButton = $false
      try {
        if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) {
          [Console]::Out.Write($dialog.SelectedPath)
        }
      } finally {
        $dialog.Dispose()
        $owner.Dispose()
      }
    `;
    execFile(
      'powershell.exe',
      ['-NoProfile', '-STA', '-Command', script],
      { encoding: 'utf8', timeout: 120000, windowsHide: false },
      (err, stdout, stderr) => {
        if (err) {
          reject(new Error(`打开文件夹选择框失败: ${stderr || err.message}`));
          return;
        }
        const selected = (stdout || '').trim();
        resolve(selected.length > 0 ? selected : null);
      },
    );
  });
}

/**
 * Opens a native file picker dialog for Office documents (Windows PowerShell / macOS osascript).
 */
export function openFileDialog(): Promise<string | null> {
  if (process.platform === 'darwin') {
    return new Promise((resolve, reject) => {
      execFile(
        'osascript',
        [
          '-e',
          'POSIX path of (choose file with prompt "选择要预览的 Office 文档" of type {"docx", "doc", "xlsx", "xls", "csv", "pptx"})',
        ],
        { encoding: 'utf8', timeout: 120000 },
        (err, stdout, stderr) => {
          if (err) {
            if (/User canceled|\(-128\)/i.test(`${stderr || ''} ${err.message}`)) {
              resolve(null);
              return;
            }
            reject(new Error(`打开文件选择框失败: ${stderr || err.message}`));
            return;
          }
          const selected = (stdout || '').trim();
          resolve(selected.length > 0 ? selected : null);
        },
      );
    });
  }

  if (process.platform !== 'win32') {
    return Promise.reject(
      new Error('当前系统不支持原生文件选择框，请直接输入路径或拖入文件'),
    );
  }

  return new Promise((resolve, reject) => {
    const script = `
      [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
      Add-Type -AssemblyName System.Windows.Forms
      $owner = New-Object System.Windows.Forms.Form
      $owner.TopMost = $true
      $owner.ShowInTaskbar = $false
      $owner.Opacity = 0
      $owner.WindowState = [System.Windows.Forms.FormWindowState]::Minimized
      $dialog = New-Object System.Windows.Forms.OpenFileDialog
      $dialog.Title = "选择要预览的 Office 文档"
      $dialog.Filter = "Office 文档 (*.docx;*.doc;*.xlsx;*.xls;*.csv;*.pptx)|*.docx;*.doc;*.xlsx;*.xls;*.csv;*.pptx|Word 文档 (*.docx;*.doc)|*.docx;*.doc|Excel 表格 (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|PowerPoint 演示 (*.pptx)|*.pptx|所有文件 (*.*)|*.*"
      $dialog.CheckFileExists = $true
      $dialog.Multiselect = $false
      try {
        if ($dialog.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) {
          [Console]::Out.Write($dialog.FileName)
        }
      } finally {
        $dialog.Dispose()
        $owner.Dispose()
      }
    `;
    execFile(
      'powershell.exe',
      ['-NoProfile', '-STA', '-Command', script],
      { encoding: 'utf8', timeout: 120000, windowsHide: false },
      (err, stdout, stderr) => {
        if (err) {
          reject(new Error(`打开文件选择框失败: ${stderr || err.message}`));
          return;
        }
        const selected = (stdout || '').trim();
        resolve(selected.length > 0 ? selected : null);
      },
    );
  });
}

/**
 * Official GitHub repository & Release allowlist constants for update notifications.
 */
export const GITHUB_REPO = 'RaidenMeiDes/antigravity-office-viewer';
export const DEFAULT_RELEASES_PAGE_URL = `https://github.com/${GITHUB_REPO}/releases/latest`;

/**
 * Returns the WHATWG-normalized href when a URL points strictly to the official
 * GitHub repository or its sub-pages; otherwise null.
 */
export function normalizeAllowedReleaseUrl(rawUrl: string): string | null {
  try {
    const u = new URL(String(rawUrl || '').trim());
    if (u.protocol !== 'https:') return null;
    if (u.hostname.toLowerCase() !== 'github.com') return null;
    if (u.port || u.username || u.password) return null;
    const repoPrefix = `/${GITHUB_REPO.toLowerCase()}`;
    const pathnameLower = u.pathname.toLowerCase();
    if (pathnameLower !== repoPrefix && !pathnameLower.startsWith(`${repoPrefix}/`)) {
      return null;
    }
    return u.href;
  } catch {
    return null;
  }
}

/**
 * Validates that a URL points strictly to the official GitHub repository or release pages.
 */
export function isAllowedReleaseUrl(rawUrl: string): boolean {
  return normalizeAllowedReleaseUrl(rawUrl) !== null;
}

function runWinPowerShellAction(
  script: string,
  extraEnv: Record<string, string>,
  errorPrefix: string,
): Promise<void> {
  const sysRoot = process.env.SystemRoot || 'C:\\Windows';
  const candidatePs = path.join(
    sysRoot,
    'System32',
    'WindowsPowerShell',
    'v1.0',
    'powershell.exe',
  );
  const psExe = fs.existsSync(candidatePs) ? candidatePs : 'powershell.exe';

  return new Promise<void>((resolve, reject) => {
    execFile(
      psExe,
      ['-NoProfile', '-STA', '-Command', script],
      {
        env: { ...process.env, ...extraEnv },
        encoding: 'utf8',
        timeout: 10000,
        windowsHide: true,
      },
      (err, _stdout, stderr) => {
        if (err) {
          const detail = (stderr || '').trim() || err.message;
          reject(new Error(`${errorPrefix}: ${detail}`));
          return;
        }
        resolve();
      },
    );
  });
}

function spawnDetachedOpen(cmd: string, args: string[]): Promise<void> {
  return new Promise<void>((resolve, reject) => {
    const child = spawn(cmd, args, {
      detached: true,
      stdio: 'ignore',
    });
    let settled = false;
    child.on('error', (err) => {
      if (!settled) {
        settled = true;
        reject(err);
      }
    });
    child.unref();
    setTimeout(() => {
      if (!settled) {
        settled = true;
        resolve();
      }
    }, 150);
  });
}

/**
 * Opens a file in the system default application or reveals it in the system file manager.
 */
export function openExternal(
  filePath: string,
  action: 'open' | 'reveal' = 'open',
): Promise<void> {
  if (process.platform === 'win32') {
    const script =
      action === 'reveal'
        ? `
          $ErrorActionPreference = 'Stop'
          $target = $env:OFFICE_TARGET_PATH
          if (-not $target -or -not (Test-Path -LiteralPath $target)) { throw "文件不存在: $target" }
          $sr = if ($env:SystemRoot) { $env:SystemRoot } else { 'C:\\Windows' }
          $exp = Join-Path $sr 'explorer.exe'
          $psi = New-Object System.Diagnostics.ProcessStartInfo
          $psi.FileName = $exp
          $psi.Arguments = '/select,"' + $target.Replace('"', '') + '"'
          $psi.UseShellExecute = $true
          $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal
          [void][System.Diagnostics.Process]::Start($psi)
        `
        : `
          $ErrorActionPreference = 'Stop'
          $target = $env:OFFICE_TARGET_PATH
          if (-not $target -or -not (Test-Path -LiteralPath $target)) { throw "文件不存在: $target" }
          $psi = New-Object System.Diagnostics.ProcessStartInfo
          $psi.FileName = $target
          $psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($target)
          $psi.UseShellExecute = $true
          $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal
          [void][System.Diagnostics.Process]::Start($psi)
        `;

    return runWinPowerShellAction(
      script,
      { OFFICE_TARGET_PATH: filePath },
      action === 'reveal' ? '定位文件失败' : '系统默认软件打开失败',
    );
  }

  const cmd = process.platform === 'darwin' ? 'open' : 'xdg-open';
  const args =
    process.platform === 'darwin'
      ? action === 'reveal'
        ? ['-R', filePath]
        : [filePath]
      : [action === 'reveal' ? path.dirname(filePath) : filePath];
  return spawnDetachedOpen(cmd, args);
}

/**
 * Opens an allowlisted GitHub repository or Release URL in the user's default browser.
 */
export function openExternalUrl(rawUrl: string): Promise<void> {
  const cleaned = normalizeAllowedReleaseUrl(rawUrl);
  if (!cleaned) {
    return Promise.reject(new Error('仅允许打开官方 GitHub 仓库与 Release 页面'));
  }

  if (process.platform === 'win32') {
    const script = `
      $ErrorActionPreference = 'Stop'
      $target = $env:OFFICE_TARGET_URL
      if (-not $target) { throw "URL 为空" }
      $psi = New-Object System.Diagnostics.ProcessStartInfo
      $psi.FileName = $target
      $psi.UseShellExecute = $true
      $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal
      [void][System.Diagnostics.Process]::Start($psi)
    `;
    return runWinPowerShellAction(
      script,
      { OFFICE_TARGET_URL: cleaned },
      '打开更新页面失败',
    );
  }

  const cmd = process.platform === 'darwin' ? 'open' : 'xdg-open';
  return spawnDetachedOpen(cmd, [cleaned]);
}

const DOCX_MAGIC = Buffer.from([0x50, 0x4b]);
const docToDocxInFlight = new Map<string, Promise<string>>();

/**
 * Converts a legacy binary .doc file to .docx using local Microsoft Word COM automation,
 * caching the result atomically by file path, size, and mtime with in-flight deduplication.
 */
export function convertDocToDocx(
  docPath: string,
  cacheDir: string,
): Promise<string> {
  if (process.platform !== 'win32') {
    return Promise.reject(
      new Error('旧版 .doc 转换仅支持 Windows（需要本机安装 Microsoft Word）'),
    );
  }

  fs.mkdirSync(cacheDir, { recursive: true });
  const stat = fs.statSync(docPath);
  const hash = crypto
    .createHash('sha256')
    .update(`${docPath}|${stat.size}|${stat.mtimeMs}`)
    .digest('hex')
    .slice(0, 24);
  const cachedPath = path.join(cacheDir, `${hash}.docx`);
  if (fs.existsSync(cachedPath)) {
    if (hasMagicHeader(cachedPath, DOCX_MAGIC)) {
      return Promise.resolve(cachedPath);
    }
    try {
      fs.rmSync(cachedPath, { force: true });
    } catch {}
  }

  const existing = docToDocxInFlight.get(cachedPath);
  if (existing) return existing;

  const tmpPath = `${cachedPath}.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}.tmp`;

  const promise = new Promise<string>((resolve, reject) => {
    const script = `
      [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
      $src = $env:OFFICE_DOC_SRC
      $dst = $env:OFFICE_DOC_DST
      $word = $null
      $doc = $null
      try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Open($src, $false, $true)
        $doc.SaveAs2($dst, 16)
      } finally {
        if ($doc -ne $null) {
          try { $doc.Close($false) } catch {}
          [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
        }
        if ($word -ne $null) {
          try { $word.Quit($false) } catch {}
          [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
        }
      }
    `;
    execFile(
      'powershell.exe',
      ['-NoProfile', '-STA', '-Command', script],
      {
        env: { ...process.env, OFFICE_DOC_SRC: docPath, OFFICE_DOC_DST: tmpPath },
        encoding: 'utf8',
        timeout: 25000,
        windowsHide: true,
      },
      (err, _stdout, stderr) => {
        try {
          if (err || !hasMagicHeader(tmpPath, DOCX_MAGIC)) {
            reject(
              new Error(
                `无法转换旧版 .doc 文件（需要本机安装 Microsoft Word）: ${stderr || err?.message || '生成的 .docx 文件无效'}`,
              ),
            );
            return;
          }
          fs.renameSync(tmpPath, cachedPath);
          pruneCacheDir(cacheDir);
          resolve(cachedPath);
        } catch (renameErr: any) {
          if (hasMagicHeader(cachedPath, DOCX_MAGIC)) {
            resolve(cachedPath);
            return;
          }
          reject(
            new Error(
              `保存转换后的 .docx 缓存失败: ${renameErr?.message || String(renameErr)}`,
            ),
          );
        } finally {
          try {
            if (fs.existsSync(tmpPath)) fs.rmSync(tmpPath, { force: true });
          } catch {}
        }
      },
    );
  }).finally(() => {
    docToDocxInFlight.delete(cachedPath);
  });

  docToDocxInFlight.set(cachedPath, promise);
  return promise;
}

/**
 * Resolves the shared plugin data directory used by both the MCP server and Sidecar server.
 */
export function resolveSharedDataDir(): string {
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith('--data-dir=')) {
      const val = arg.slice('--data-dir='.length).trim();
      if (val) return val;
    }
  }
  const envDir = process.env.OFFICE_VIEWER_DATA_DIR?.trim();
  if (envDir) return envDir;
  return path.join(
    os.homedir(),
    '.gemini',
    'antigravity',
    'plugin_data',
    'office-viewer',
  );
}

/**
 * Builds an Antigravity Sidecar pill link targeting a specific local Office file.
 */
export function buildSidecarLink(filePath: string): {
  url: string;
  markdown: string;
} {
  const normalized = path.resolve(filePath);
  const name = path.basename(normalized);
  const url = `sidecar://office-viewer/viewer/ui.html?path=${encodeURIComponent(normalized)}`;
  return {
    url,
    markdown: `[📄 ${name}](${url})`,
  };
}

export interface ActiveFileInfo {
  path: string;
  name: string;
  ext: string;
  updatedAt: string;
}

/**
 * Persists Sidecar UI state (feature toggles, view prefs, reading progress) on disk.
 * The host assigns a dynamic Sidecar port, so origin-scoped localStorage alone is
 * wiped whenever Antigravity restarts; this store makes that state durable.
 */
export const UI_STATE_KEYS = ['features', 'progress', 'prefs'] as const;
const MAX_UI_STATE_VALUE_BYTES = 256 * 1024;

export class UiStateStore {
  readonly filePath: string;

  constructor(dataDir: string) {
    fs.mkdirSync(dataDir, { recursive: true });
    this.filePath = path.join(dataDir, 'ui_state.json');
  }

  getAll(): Record<string, unknown> {
    try {
      if (!fs.existsSync(this.filePath)) return {};
      const parsed = JSON.parse(fs.readFileSync(this.filePath, 'utf-8'));
      if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return {};
      const out: Record<string, unknown> = {};
      for (const key of UI_STATE_KEYS) {
        const v = parsed[key];
        if (v && typeof v === 'object' && !Array.isArray(v)) out[key] = v;
      }
      return out;
    } catch {
      return {};
    }
  }

  set(key: string, value: unknown): boolean {
    return this.setPatch({ [key]: value });
  }

  setPatch(patch: unknown): boolean {
    if (!patch || typeof patch !== 'object' || Array.isArray(patch)) return false;
    const entries = Object.entries(patch as Record<string, unknown>);
    if (entries.length === 0) return false;
    const validated: Array<[string, Record<string, unknown>]> = [];
    for (const [key, value] of entries) {
      if (!(UI_STATE_KEYS as readonly string[]).includes(key)) return false;
      if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
      let serialized: string;
      try {
        serialized = JSON.stringify(value);
      } catch {
        return false;
      }
      if (Buffer.byteLength(serialized, 'utf-8') > MAX_UI_STATE_VALUE_BYTES) return false;
      validated.push([key, JSON.parse(serialized)]);
    }
    const all = this.getAll();
    for (const [key, val] of validated) {
      all[key] = val;
    }
    atomicWriteFileSync(this.filePath, JSON.stringify(all));
    return true;
  }
}

/**
 * Persists the most recently referenced Office file so query-less Sidecar opens still know what to show.
 */
export class ActiveFileStore {
  readonly filePath: string;

  constructor(dataDir: string) {
    fs.mkdirSync(dataDir, { recursive: true });
    this.filePath = path.join(dataDir, 'active_file.json');
  }

  get(): ActiveFileInfo | null {
    try {
      if (!fs.existsSync(this.filePath)) return null;
      const parsed = JSON.parse(fs.readFileSync(this.filePath, 'utf-8'));
      if (parsed && typeof parsed.path === 'string' && fs.existsSync(parsed.path)) {
        return parsed as ActiveFileInfo;
      }
      return null;
    } catch {
      return null;
    }
  }

  set(file: ResolvedFile): ActiveFileInfo {
    const info: ActiveFileInfo = {
      path: file.path,
      name: file.name,
      ext: file.ext,
      updatedAt: new Date().toISOString(),
    };
    atomicWriteFileSync(this.filePath, JSON.stringify(info, null, 2));
    return info;
  }
}

/**
 * Resolves package version from esbuild-injected constant or nearby package.json without hardcoding.
 */
export function resolvePackageVersion(injected?: string): string {
  if (typeof injected === 'string' && injected.trim()) {
    return injected.trim();
  }
  try {
    const here = path.dirname(fileURLToPath(import.meta.url));
    for (const rel of ['../package.json', '../../package.json']) {
      const candidate = path.resolve(here, rel);
      if (!fs.existsSync(candidate)) continue;
      const pkg = JSON.parse(fs.readFileSync(candidate, 'utf-8'));
      const ver = typeof pkg?.version === 'string' ? pkg.version.trim() : '';
      if (ver) return ver;
    }
  } catch {}
  return '0.0.0-dev';
}
