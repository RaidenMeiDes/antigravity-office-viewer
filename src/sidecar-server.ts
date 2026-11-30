import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import mammoth from 'mammoth';
import {
  ActiveFileStore,
  PinnedFoldersStore,
  RecentFilesStore,
  SUPPORTED_EXTENSIONS,
  convertDocToDocx,
  openExternal,
  openFileDialog,
  openFolderDialog,
  resolveLocalPath,
  resolveSharedDataDir,
  scanOfficeFilesInFoldersAsync,
} from './win-helpers.js';
import { WordPdfWorker } from './word-pdf-worker.js';
import { loadDocxForViewer } from './parsers/docx.js';
import { loadSheetPage } from './parsers/xlsx.js';
import { loadPptxForViewer } from './parsers/pptx.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const BIND_HOST = '127.0.0.1';
const DEFAULT_PORT = 18392;

function getCliArg(prefix: string): string | undefined {
  for (const arg of process.argv.slice(2)) {
    if (arg.startsWith(prefix)) {
      return arg.slice(prefix.length).trim();
    }
  }
  return undefined;
}

function resolvePort(): number {
  const cli = getCliArg('--port=');
  if (cli !== undefined) {
    const n = Number(cli);
    if (Number.isFinite(n) && n >= 0) return n;
  }
  const envPort = Number(process.env.ANTIGRAVITY_SIDECAR_WEB_PORT || '');
  if (Number.isFinite(envPort) && envPort > 0) return envPort;
  return DEFAULT_PORT;
}

function resolveAuthToken(): string {
  const cli = getCliArg('--token=');
  if (cli !== undefined) return cli;
  return (
    process.env.ANTIGRAVITY_SIDECAR_UI_TOKEN ??
    process.env.ANTIGRAVITY_SIDECAR_AUTH_TOKEN ??
    process.env.ANTIGRAVITY_SIDECAR_WEB_TOKEN ??
    ''
  ).trim();
}

function getKindForExt(ext: string): 'word' | 'excel' | 'ppt' {
  if (ext === '.docx' || ext === '.doc') return 'word';
  if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') return 'excel';
  return 'ppt';
}

function sendJson(
  res: http.ServerResponse,
  status: number,
  payload: unknown,
): void {
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  });
  res.end(body);
}

function readJsonBody(req: http.IncomingMessage): Promise<any> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let total = 0;
    const maxBytes = 64 * 1024 * 1024;
    req.on('data', (chunk: Buffer) => {
      total += chunk.length;
      if (total > maxBytes) {
        reject(new Error('请求体超过 64 MB 限制'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      if (chunks.length === 0) {
        resolve({});
        return;
      }
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString('utf-8')));
      } catch {
        reject(new Error('无效的 JSON 请求体'));
      }
    });
    req.on('error', reject);
  });
}

function uriToLocalDir(uriOrPath: string): string | null {
  let val = uriOrPath.trim();
  if (!val) return null;
  if (/^file:\/\//i.test(val)) {
    try {
      val = fileURLToPath(val);
    } catch {
      return null;
    }
  }
  const resolved = path.resolve(val);
  try {
    if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
      return resolved;
    }
  } catch {
    return null;
  }
  return null;
}

function rewriteUiHtmlAssetUrls(html: string, reqToken: string): string {
  if (!reqToken) return html;
  const tokenParam = `token=${encodeURIComponent(reqToken)}`;
  return html.replace(
    /\b(href|src)=(["'])(\/[^"'\s>]*)\2/g,
    (match, attr, quote, urlPath) => {
      if (urlPath.startsWith('//')) return match;
      const [base, ...hashParts] = urlPath.split('#');
      if (/[?&]token=/.test(base)) return match;
      const hash = hashParts.length > 0 ? `#${hashParts.join('#')}` : '';
      const sep = base.includes('?') ? '&' : '?';
      return `${attr}=${quote}${base}${sep}${tokenParam}${hash}${quote}`;
    },
  );
}

async function main(): Promise<void> {
  const port = resolvePort();
  const token = resolveAuthToken();
  const dataDir = resolveSharedDataDir();
  const cacheDir = path.join(dataDir, 'doc-cache');
  const recentStore = new RecentFilesStore(dataDir);
  const folderStore = new PinnedFoldersStore(dataDir);
  const activeStore = new ActiveFileStore(dataDir);
  const pdfWorker = new WordPdfWorker();

  const cleanup = () => {
    pdfWorker.dispose();
  };
  process.on('SIGINT', () => {
    cleanup();
    process.exit(0);
  });
  process.on('SIGTERM', () => {
    cleanup();
    process.exit(0);
  });
  process.on('exit', cleanup);

  const bootScriptPath = fileURLToPath(import.meta.url);
  let bootMtimeMs = 0;
  try {
    bootMtimeMs = fs.statSync(bootScriptPath).mtimeMs;
  } catch {}
  let restartScheduled = false;
  function checkBootScriptUpdated(): void {
    if (restartScheduled || !bootMtimeMs) return;
    try {
      const currentMtime = fs.statSync(bootScriptPath).mtimeMs;
      if (currentMtime !== bootMtimeMs) {
        restartScheduled = true;
        setTimeout(() => {
          cleanup();
          process.exit(0);
        }, 150);
      }
    } catch {}
  }

  // In-memory asset cache (for instant HTML/JS/CSS serving, invalidated on mtime change)
  const assetCache = new Map<string, { mtimeMs: number; buf: Buffer }>();
  function readAssetCached(relPath: string): Buffer {
    const full = path.join(__dirname, relPath);
    const stat = fs.statSync(full);
    const hit = assetCache.get(relPath);
    if (hit && hit.mtimeMs === stat.mtimeMs && !process.env.OFFICE_VIEWER_UI_HTML) {
      return hit.buf;
    }
    const buf = fs.readFileSync(full);
    assetCache.set(relPath, { mtimeMs: stat.mtimeMs, buf });
    return buf;
  }

  function readUiHtml(): string {
    const overridePath = process.env.OFFICE_VIEWER_UI_HTML;
    if (overridePath && fs.existsSync(overridePath)) {
      return fs.readFileSync(overridePath, 'utf-8');
    }
    return readAssetCached('sidecar-ui.html').toString('utf-8');
  }

  // Small LRU cache for lazy Mammoth reading mode
  const readingCache = new Map<
    string,
    { html: string; charCount: number; paragraphCount: number }
  >();
  function getReadingCache(key: string) {
    const hit = readingCache.get(key);
    if (hit) {
      readingCache.delete(key);
      readingCache.set(key, hit);
    }
    return hit;
  }
  function setReadingCache(
    key: string,
    val: { html: string; charCount: number; paragraphCount: number },
  ) {
    readingCache.set(key, val);
    if (readingCache.size > 16) {
      const oldest = readingCache.keys().next().value;
      if (oldest !== undefined) readingCache.delete(oldest);
    }
  }

  function isAuthorized(req: http.IncomingMessage, urlObj: URL): boolean {
    if (!token) return true;
    const hdr =
      typeof req.headers['x-sidecar-token'] === 'string'
        ? req.headers['x-sidecar-token'].trim()
        : '';
    const qry = (urlObj.searchParams.get('token') || '').trim();
    return hdr === token || qry === token;
  }

  async function loadOfficePayload(
    filePath: string,
    sheet?: string,
    offset = 0,
    limit = 300,
  ) {
    const file = resolveLocalPath(filePath);
    if (!SUPPORTED_EXTENSIONS.has(file.ext)) {
      throw new Error(
        `不支持的文件格式: ${file.ext}（支持 ${Array.from(SUPPORTED_EXTENSIONS).join(', ')}）`,
      );
    }
    const recent = recentStore.record(file);
    activeStore.set(file);

    if (file.ext === '.docx' || file.ext === '.doc') {
      const payload = await loadDocxForViewer(file.path, cacheDir);
      return {
        path: file.path,
        name: file.name,
        ext: file.ext,
        size: file.size,
        mtimeMs: file.mtimeMs,
        recent,
        ...payload,
      };
    }
    if (file.ext === '.xlsx' || file.ext === '.xls' || file.ext === '.csv') {
      const payload = loadSheetPage(file.path, sheet, offset, limit);
      return {
        path: file.path,
        name: file.name,
        ext: file.ext,
        size: file.size,
        mtimeMs: file.mtimeMs,
        recent,
        ...payload,
      };
    }
    const payload = await loadPptxForViewer(file.path);
    return {
      path: file.path,
      name: file.name,
      ext: file.ext,
      size: file.size,
      mtimeMs: file.mtimeMs,
      recent,
      ...payload,
    };
  }

  const server = http.createServer(async (req, res) => {
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Sidecar-Token');

    if (req.method === 'OPTIONS') {
      res.writeHead(204);
      res.end();
      return;
    }

    const urlObj = new URL(
      req.url || '/',
      `http://${BIND_HOST}:${port || DEFAULT_PORT}`,
    );
    const pathname = urlObj.pathname;

    try {
      if (req.method === 'GET' && pathname === '/healthz') {
        sendJson(res, 200, { ok: true });
        return;
      }

      // Static cached assets
      if (req.method === 'GET' && pathname === '/assets/app.js') {
        const buf = readAssetCached(path.join('assets', 'app.js'));
        res.writeHead(200, {
          'Content-Type': 'application/javascript; charset=utf-8',
          'Content-Length': String(buf.byteLength),
          'Cache-Control': 'public, max-age=86400',
        });
        res.end(buf);
        return;
      }

      if (req.method === 'GET' && pathname === '/assets/styles.css') {
        const buf = readAssetCached(path.join('assets', 'styles.css'));
        res.writeHead(200, {
          'Content-Type': 'text/css; charset=utf-8',
          'Content-Length': String(buf.byteLength),
          'Cache-Control': 'public, max-age=86400',
        });
        res.end(buf);
        return;
      }

      if (req.method === 'GET' && pathname === '/assets/pdf-engine.js') {
        const buf = readAssetCached(path.join('assets', 'pdf-engine.js'));
        res.writeHead(200, {
          'Content-Type': 'application/javascript; charset=utf-8',
          'Content-Length': String(buf.byteLength),
          'Cache-Control': 'public, max-age=86400',
        });
        res.end(buf);
        return;
      }

      if (
        req.method === 'GET' &&
        (pathname.startsWith('/assets/cmaps/') ||
          pathname.startsWith('/assets/standard_fonts/'))
      ) {
        const subFolder = pathname.startsWith('/assets/cmaps/')
          ? 'cmaps'
          : 'standard_fonts';
        const fileName = path.basename(decodeURIComponent(pathname));
        const target = path.join(__dirname, 'assets', subFolder, fileName);
        if (!fileName || !fs.existsSync(target) || !fs.statSync(target).isFile()) {
          res.writeHead(404);
          res.end('Not Found');
          return;
        }
        const buf = readAssetCached(path.join('assets', subFolder, fileName));
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(buf.byteLength),
          'Cache-Control': 'public, max-age=86400',
        });
        res.end(buf);
        return;
      }

      // Main Sidecar HTML shell
      if (req.method === 'GET' && (pathname === '/' || pathname === '/ui.html')) {
        const rawHtml = readUiHtml();
        const reqToken =
          (urlObj.searchParams.get('token') || '').trim() ||
          (typeof req.headers['x-sidecar-token'] === 'string'
            ? req.headers['x-sidecar-token'].trim()
            : '') ||
          token;
        const initialPath = (
          urlObj.searchParams.get('path') ||
          urlObj.searchParams.get('file') ||
          ''
        ).trim();
        const initialSheet = (urlObj.searchParams.get('sheet') || '').trim();
        const initialSlideRaw = Number(urlObj.searchParams.get('slide') || '');
        const initialSlide =
          Number.isFinite(initialSlideRaw) && initialSlideRaw > 0
            ? initialSlideRaw
            : null;

        const bootScript = `window.__OFFICE_BOOT__ = ${JSON.stringify({
          token: reqToken,
          initialPath,
          initialSheet,
          initialSlide,
        }).replace(/</g, '\\u003c')};`;

        const htmlWithBoot = rawHtml.includes('/*__BOOT_SCRIPT__*/')
          ? rawHtml.replace('/*__BOOT_SCRIPT__*/', () => bootScript)
          : rawHtml.replace(
              '</head>',
              () => `<script>${bootScript}</script></head>`,
            );
        const html = rewriteUiHtmlAssetUrls(htmlWithBoot, reqToken);

        res.writeHead(200, {
          'Content-Type': 'text/html; charset=utf-8',
          'Cache-Control': 'no-store',
        });
        res.end(html);
        checkBootScriptUpdated();
        return;
      }

      // All /api/* routes require Sidecar token when configured
      if (pathname.startsWith('/api/') && !isAuthorized(req, urlObj)) {
        sendJson(res, 401, { error: 'unauthorized' });
        return;
      }

      if (req.method === 'GET' && pathname === '/api/state') {
        sendJson(res, 200, {
          activeFile: activeStore.get(),
          recent: recentStore.list(),
          pinnedFolders: folderStore.list(),
        });
        return;
      }

      // Ultra-fast metadata check + background Word PDF pre-warming
      if (req.method === 'GET' && pathname === '/api/meta') {
        const targetPath = urlObj.searchParams.get('path') || '';
        if (!targetPath.trim()) {
          sendJson(res, 400, { error: '缺少 path 参数' });
          return;
        }
        const file = resolveLocalPath(targetPath);
        if (!SUPPORTED_EXTENSIONS.has(file.ext)) {
          sendJson(res, 400, { error: `不支持的文件格式: ${file.ext}` });
          return;
        }
        recentStore.record(file);
        activeStore.set(file);
        const kind = getKindForExt(file.ext);
        const pdfCached =
          kind === 'word' ? pdfWorker.hasCache(file.path, cacheDir) : false;

        sendJson(res, 200, {
          path: file.path,
          name: file.name,
          ext: file.ext,
          kind,
          size: file.size,
          mtimeMs: file.mtimeMs,
          pdfCached,
        });

        if (kind === 'word' && !pdfCached) {
          setImmediate(() => pdfWorker.prewarm(file.path, cacheDir));
        }
        return;
      }

      // Raw binary .docx streaming (no base64, no JSON, no mammoth)
      if (req.method === 'GET' && pathname === '/api/raw') {
        const targetPath = urlObj.searchParams.get('path') || '';
        if (!targetPath.trim()) {
          sendJson(res, 400, { error: '缺少 path 参数' });
          return;
        }
        const file = resolveLocalPath(targetPath);
        if (file.ext !== '.docx' && file.ext !== '.doc') {
          sendJson(res, 400, { error: '仅 Word (.docx/.doc) 支持原始流传输' });
          return;
        }
        const effectivePath =
          file.ext === '.doc'
            ? await convertDocToDocx(file.path, cacheDir)
            : file.path;
        const stat = await fs.promises.stat(effectivePath);
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(stat.size),
          'Cache-Control': 'no-store',
        });
        fs.createReadStream(effectivePath).pipe(res);
        return;
      }

      // Lazy reading-mode HTML extraction with LRU cache
      if (req.method === 'GET' && pathname === '/api/reading') {
        const targetPath = urlObj.searchParams.get('path') || '';
        if (!targetPath.trim()) {
          sendJson(res, 400, { error: '缺少 path 参数' });
          return;
        }
        const file = resolveLocalPath(targetPath);
        if (file.ext !== '.docx' && file.ext !== '.doc') {
          sendJson(res, 400, { error: '仅 Word (.docx/.doc) 支持阅读模式' });
          return;
        }
        const cacheKey = `${file.path}|${file.size}|${file.mtimeMs}`;
        const cached = getReadingCache(cacheKey);
        if (cached) {
          sendJson(res, 200, cached);
          return;
        }
        const effectivePath =
          file.ext === '.doc'
            ? await convertDocToDocx(file.path, cacheDir)
            : file.path;
        const buffer = await fs.promises.readFile(effectivePath);
        const [htmlRes, rawRes] = await Promise.all([
          mammoth.convertToHtml({ buffer }),
          mammoth.extractRawText({ buffer }),
        ]);
        const rawText = rawRes.value || '';
        const payload = {
          html: htmlRes.value || '<p>(文档内容为空)</p>',
          charCount: rawText.replace(/\s+/g, '').length,
          paragraphCount: rawText
            .split(/\r?\n/)
            .filter((line) => line.trim().length > 0).length,
        };
        setReadingCache(cacheKey, payload);
        sendJson(res, 200, payload);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/load') {
        const targetPath = urlObj.searchParams.get('path') || '';
        if (!targetPath.trim()) {
          sendJson(res, 400, { error: '缺少 path 参数' });
          return;
        }
        const sheet = urlObj.searchParams.get('sheet') || undefined;
        const offset = Math.max(0, Number(urlObj.searchParams.get('offset') || 0) || 0);
        const limit = Math.min(
          1000,
          Math.max(1, Number(urlObj.searchParams.get('limit') || 300) || 300),
        );
        const payload = await loadOfficePayload(targetPath, sheet, offset, limit);
        sendJson(res, 200, payload);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/pdf') {
        const targetPath = urlObj.searchParams.get('path') || '';
        if (!targetPath.trim()) {
          sendJson(res, 400, { error: '缺少 path 参数' });
          return;
        }
        const file = resolveLocalPath(targetPath);
        if (file.ext !== '.docx' && file.ext !== '.doc') {
          sendJson(res, 400, { error: '仅 Word (.docx/.doc) 支持原版 PDF 转换' });
          return;
        }
        const pdfPath = await pdfWorker.convert(file.path, cacheDir);
        const stat = await fs.promises.stat(pdfPath);
        res.writeHead(200, {
          'Content-Type': 'application/pdf',
          'Content-Disposition': 'inline',
          'Content-Length': String(stat.size),
          'Cache-Control': 'no-store',
        });
        fs.createReadStream(pdfPath).pipe(res);
        return;
      }

      if (req.method === 'POST' && pathname === '/api/upload') {
        const body = await readJsonBody(req);
        const name = String(body?.name || '');
        const base64 = String(body?.base64 || '');
        const sheet = body?.sheet ? String(body.sheet) : undefined;
        if (!name || !base64) {
          sendJson(res, 400, { error: '缺少文件名或文件内容' });
          return;
        }
        const ext = path.extname(name).toLowerCase();
        if (!SUPPORTED_EXTENSIONS.has(ext)) {
          sendJson(res, 400, { error: `不支持拖入格式: ${ext}` });
          return;
        }
        const tmpDir = path.join(dataDir, 'tmp-uploads');
        fs.mkdirSync(tmpDir, { recursive: true });
        const tmpFile = path.join(
          tmpDir,
          `${Date.now()}-${path.basename(name).replace(/[^\w.\-\u4e00-\u9fa5]/g, '_')}`,
        );
        fs.writeFileSync(tmpFile, Buffer.from(base64, 'base64'));
        try {
          if (ext === '.docx' || ext === '.doc') {
            const payload = await loadDocxForViewer(tmpFile, cacheDir);
            sendJson(res, 200, { path: null, name, ext, ...payload });
          } else if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') {
            const payload = loadSheetPage(tmpFile, sheet, 0, 300);
            sendJson(res, 200, { path: null, name, ext, ...payload });
          } else {
            const payload = await loadPptxForViewer(tmpFile);
            sendJson(res, 200, { path: null, name, ext, ...payload });
          }
        } finally {
          try {
            fs.unlinkSync(tmpFile);
          } catch {}
        }
        return;
      }

      if (req.method === 'POST' && pathname === '/api/workspace-files') {
        const body = await readJsonBody(req);
        const workspaceUris = Array.isArray(body?.workspaceUris)
          ? (body.workspaceUris as string[])
          : [];
        const wsDirs = workspaceUris
          .map(uriToLocalDir)
          .filter((d): d is string => Boolean(d));
        const seenLower = new Set(wsDirs.map((d) => d.toLowerCase()));

        const pinnedDirs: string[] = [];
        for (const d of folderStore.list()) {
          const resolved = path.resolve(d);
          if (!seenLower.has(resolved.toLowerCase())) {
            seenLower.add(resolved.toLowerCase());
            pinnedDirs.push(resolved);
          }
        }

        // Auto-discover existing parent dirs from recent files
        const recent = recentStore.list();
        const autoDirs: string[] = [];
        for (const item of recent) {
          if (!item?.path) continue;
          const dir = path.dirname(path.resolve(item.path));
          if (seenLower.has(dir.toLowerCase())) continue;
          try {
            if (fs.existsSync(dir) && fs.statSync(dir).isDirectory()) {
              seenLower.add(dir.toLowerCase());
              autoDirs.push(dir);
            }
          } catch {}
          if (autoDirs.length >= 4) break;
        }

        const [wsResults, pinnedResults, autoResults] = await Promise.all([
          scanOfficeFilesInFoldersAsync(wsDirs),
          scanOfficeFilesInFoldersAsync(pinnedDirs),
          scanOfficeFilesInFoldersAsync(autoDirs, 1, 25),
        ]);

        sendJson(res, 200, {
          folders: [
            ...wsResults.map((r) => ({ ...r, isWorkspace: true, isAuto: false })),
            ...pinnedResults.map((r) => ({ ...r, isWorkspace: false, isAuto: false })),
            ...autoResults.map((r) => ({ ...r, isWorkspace: false, isAuto: true })),
          ],
          recent,
        });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/browse-file') {
        const selected = await openFileDialog();
        sendJson(res, 200, { cancelled: !selected, path: selected });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/add-folder') {
        const body = await readJsonBody(req);
        const target = body?.path?.trim()
          ? String(body.path).trim()
          : await openFolderDialog();
        if (!target) {
          sendJson(res, 200, { cancelled: true });
          return;
        }
        const updated = folderStore.add(target);
        sendJson(res, 200, {
          cancelled: false,
          addedPath: path.resolve(target),
          pinnedFolders: updated,
        });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/remove-folder') {
        const body = await readJsonBody(req);
        const target = String(body?.path || '');
        const updated = folderStore.remove(target);
        sendJson(res, 200, { pinnedFolders: updated });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/open-external') {
        const body = await readJsonBody(req);
        const file = resolveLocalPath(String(body?.path || ''));
        const action = body?.action === 'reveal' ? 'reveal' : 'open';
        openExternal(file.path, action);
        sendJson(res, 200, { ok: true });
        return;
      }

      // SSE real-time file-change & active-file watcher
      if (req.method === 'GET' && pathname === '/api/events') {
        const targetParam = (urlObj.searchParams.get('path') || '').trim();
        res.writeHead(200, {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Cache-Control': 'no-cache, no-transform',
          Connection: 'keep-alive',
        });
        res.write('event: ready\ndata: {"ok":true}\n\n');

        let closed = false;
        const watchers: fs.FSWatcher[] = [];
        let debounceTimer: NodeJS.Timeout | null = null;
        let pollTimer: NodeJS.Timeout | null = null;
        let keepaliveTimer: NodeJS.Timeout | null = null;

        if (targetParam) {
          let resolvedTarget: string | null = null;
          let lastMtime = 0;
          let lastSize = 0;
          try {
            const info = resolveLocalPath(targetParam);
            resolvedTarget = info.path;
            lastMtime = info.mtimeMs;
            lastSize = info.size;
          } catch {
            resolvedTarget = path.resolve(targetParam);
          }

          const targetDir = path.dirname(resolvedTarget);
          const targetBaseLower = path.basename(resolvedTarget).toLowerCase();

          const checkAndEmit = () => {
            if (closed || !resolvedTarget) return;
            try {
              const st = fs.statSync(resolvedTarget);
              if (st.mtimeMs !== lastMtime || st.size !== lastSize) {
                lastMtime = st.mtimeMs;
                lastSize = st.size;
                res.write(
                  `event: file-changed\ndata: ${JSON.stringify({
                    path: resolvedTarget,
                    mtimeMs: st.mtimeMs,
                    size: st.size,
                  })}\n\n`,
                );
              }
            } catch {}
          };

          const scheduleCheck = () => {
            if (debounceTimer) clearTimeout(debounceTimer);
            debounceTimer = setTimeout(checkAndEmit, 300);
          };

          try {
            if (fs.existsSync(targetDir)) {
              const w = fs.watch(targetDir, (_eventType, filename) => {
                if (
                  !filename ||
                  filename.toString().toLowerCase() === targetBaseLower
                ) {
                  scheduleCheck();
                }
              });
              w.on('error', () => {});
              watchers.push(w);
            }
          } catch {}
          pollTimer = setInterval(checkAndEmit, 2500);
        } else {
          let lastActiveMtime = 0;
          try {
            if (fs.existsSync(activeStore.filePath)) {
              lastActiveMtime = fs.statSync(activeStore.filePath).mtimeMs;
            }
          } catch {}

          const checkActive = () => {
            if (closed) return;
            try {
              if (!fs.existsSync(activeStore.filePath)) return;
              const st = fs.statSync(activeStore.filePath);
              if (st.mtimeMs !== lastActiveMtime) {
                lastActiveMtime = st.mtimeMs;
                const active = activeStore.get();
                if (active) {
                  res.write(
                    `event: active-changed\ndata: ${JSON.stringify(active)}\n\n`,
                  );
                }
              }
            } catch {}
          };

          try {
            const w = fs.watch(dataDir, (_ev, filename) => {
              if (!filename || filename.toString() === 'active_file.json') {
                if (debounceTimer) clearTimeout(debounceTimer);
                debounceTimer = setTimeout(checkActive, 200);
              }
            });
            w.on('error', () => {});
            watchers.push(w);
          } catch {}
          pollTimer = setInterval(checkActive, 2500);
        }

        keepaliveTimer = setInterval(() => {
          if (!closed) res.write(': ping\n\n');
        }, 20000);

        req.on('close', () => {
          closed = true;
          if (debounceTimer) clearTimeout(debounceTimer);
          if (pollTimer) clearInterval(pollTimer);
          if (keepaliveTimer) clearInterval(keepaliveTimer);
          for (const w of watchers) {
            try {
              w.close();
            } catch {}
          }
        });
        return;
      }

      sendJson(res, 404, { error: 'Not Found' });
    } catch (err: any) {
      if (!res.headersSent) {
        sendJson(res, 500, { error: err?.message || String(err) });
      }
    }
  });

  server.listen(port, BIND_HOST, () => {
    const addr = server.address();
    const actualPort = typeof addr === 'object' && addr ? addr.port : port;
    console.log(
      `[office-viewer-sidecar] listening on http://${BIND_HOST}:${actualPort} (dataDir=${dataDir})`,
    );
  });
}

main().catch((err) => {
  console.error('[office-viewer-sidecar] fatal error:', err);
  process.exit(1);
});
