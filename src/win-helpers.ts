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
    fs.writeFileSync(this.filePath, JSON.stringify(trimmed, null, 2), 'utf-8');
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
    fs.writeFileSync(this.filePath, JSON.stringify(trimmed, null, 2), 'utf-8');
    return trimmed;
  }

  remove(folderPath: string): string[] {
    const resolved = path.resolve(folderPath.trim());
    const items = this.list().filter(
      (item) => item.toLowerCase() !== resolved.toLowerCase(),
    );
    fs.writeFileSync(this.filePath, JSON.stringify(items, null, 2), 'utf-8');
    return items;
  }
}

/**
 * Recursively scans pinned folders for supported Office documents, sorted by mtimeMs descending.
 */
export function scanOfficeFilesInFolders(
  folders: string[],
  maxDepth = 3,
  maxFilesPerFolder = 60,
): FolderScanResult[] {
  return folders.map((folder) => {
    const resolvedFolder = path.resolve(folder);
    const folderName = path.basename(resolvedFolder) || resolvedFolder;
    if (!fs.existsSync(resolvedFolder)) {
      return { folder: resolvedFolder, folderName, exists: false, files: [] };
    }
    let rootStat: fs.Stats;
    try {
      rootStat = fs.statSync(resolvedFolder);
    } catch {
      return { folder: resolvedFolder, folderName, exists: false, files: [] };
    }
    if (!rootStat.isDirectory()) {
      return { folder: resolvedFolder, folderName, exists: false, files: [] };
    }

    const collected: ScannedOfficeFile[] = [];
    const walk = (dir: string, depth: number) => {
      if (depth > maxDepth) return;
      let entries: fs.Dirent[];
      try {
        entries = fs.readdirSync(dir, { withFileTypes: true });
      } catch {
        return;
      }
      for (const entry of entries) {
        if (entry.name.startsWith('~$')) continue;
        const fullPath = path.join(dir, entry.name);
        if (entry.isDirectory()) {
          if (IGNORED_SCAN_DIRS.has(entry.name)) continue;
          walk(fullPath, depth + 1);
        } else if (entry.isFile()) {
          const ext = path.extname(entry.name).toLowerCase();
          if (!SUPPORTED_EXTENSIONS.has(ext)) continue;
          try {
            const st = fs.statSync(fullPath);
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
    };

    walk(resolvedFolder, 0);
    collected.sort((a, b) => b.mtimeMs - a.mtimeMs);
    return {
      folder: resolvedFolder,
      folderName,
      exists: true,
      files: collected.slice(0, maxFilesPerFolder),
    };
  });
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
 * Opens a native Windows folder browser dialog.
 */
export function openFolderDialog(): Promise<string | null> {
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
 * Opens a native Windows file picker dialog for Office documents.
 */
export function openFileDialog(): Promise<string | null> {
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
 * Opens a file in the system default application or reveals it in Windows Explorer.
 */
export function openExternal(
  filePath: string,
  action: 'open' | 'reveal' = 'open',
): void {
  if (action === 'reveal') {
    const child = spawn('explorer.exe', [`/select,${filePath}`], {
      detached: true,
      stdio: 'ignore',
    });
    child.unref();
    return;
  }
  const child = spawn(
    'powershell.exe',
    ['-NoProfile', '-Command', 'Start-Process -LiteralPath $env:OFFICE_TARGET_PATH'],
    {
      env: { ...process.env, OFFICE_TARGET_PATH: filePath },
      detached: true,
      stdio: 'ignore',
      windowsHide: true,
    },
  );
  child.unref();
}

/**
 * Converts a legacy binary .doc file to .docx using local Microsoft Word COM automation,
 * caching the result by file path, size, and mtime.
 */
export function convertDocToDocx(
  docPath: string,
  cacheDir: string,
): Promise<string> {
  fs.mkdirSync(cacheDir, { recursive: true });
  const stat = fs.statSync(docPath);
  const hash = crypto
    .createHash('sha256')
    .update(`${docPath}|${stat.size}|${stat.mtimeMs}`)
    .digest('hex')
    .slice(0, 24);
  const cachedPath = path.join(cacheDir, `${hash}.docx`);
  if (fs.existsSync(cachedPath)) {
    return Promise.resolve(cachedPath);
  }

  return new Promise((resolve, reject) => {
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
        env: { ...process.env, OFFICE_DOC_SRC: docPath, OFFICE_DOC_DST: cachedPath },
        encoding: 'utf8',
        timeout: 25000,
        windowsHide: true,
      },
      (err, _stdout, stderr) => {
        if (err || !fs.existsSync(cachedPath)) {
          reject(
            new Error(
              `无法转换旧版 .doc 文件（需要本机安装 Microsoft Word）: ${stderr || err?.message || '未知错误'}`,
            ),
          );
          return;
        }
        resolve(cachedPath);
      },
    );
  });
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
    fs.writeFileSync(this.filePath, JSON.stringify(info, null, 2), 'utf-8');
    return info;
  }
}

/**
 * Converts a .docx or .doc file to PDF via headless Microsoft Word COM automation,
 * caching the output by file path, size, and mtimeMs.
 */
export function convertWordToPdf(
  wordPath: string,
  cacheDir: string,
): Promise<string> {
  fs.mkdirSync(cacheDir, { recursive: true });
  const stat = fs.statSync(wordPath);
  const hash = crypto
    .createHash('sha256')
    .update(`${wordPath}|${stat.size}|${stat.mtimeMs}|pdf`)
    .digest('hex')
    .slice(0, 24);
  const cachedPdf = path.join(cacheDir, `${hash}.pdf`);
  if (fs.existsSync(cachedPdf)) {
    return Promise.resolve(cachedPdf);
  }

  return new Promise((resolve, reject) => {
    const script = `
      [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
      $src = $env:OFFICE_PDF_SRC
      $dst = $env:OFFICE_PDF_DST
      $word = $null
      $doc = $null
      try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $doc = $word.Documents.Open($src, $false, $true)
        $doc.ExportAsFixedFormat($dst, 17)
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
        env: { ...process.env, OFFICE_PDF_SRC: wordPath, OFFICE_PDF_DST: cachedPdf },
        encoding: 'utf8',
        timeout: 35000,
        windowsHide: true,
      },
      (err, _stdout, stderr) => {
        if (err || !fs.existsSync(cachedPdf)) {
          reject(
            new Error(
              `Word 原版 PDF 转换失败（需要本机安装 Microsoft Word）: ${stderr || err?.message || '未知错误'}`,
            ),
          );
          return;
        }
        resolve(cachedPdf);
      },
    );
  });
}
