import fs from 'node:fs';
import os from 'node:os';
import http from 'node:http';
import path from 'node:path';
import crypto from 'node:crypto';
import { pipeline } from 'node:stream';
import { fileURLToPath } from 'node:url';
import mammoth from 'mammoth';
import {
  ActiveFileStore,
  PinnedFoldersStore,
  RecentFilesStore,
  SUPPORTED_EXTENSIONS,
  UiStateStore,
  assertFileSizeLimit,
  cleanupStaleUploads,
  convertDocToDocx,
  isAllowedReleaseUrl,
  isUncPath,
  openExternal,
  openExternalUrl,
  openFileDialog,
  openFolderDialog,
  pruneCacheDir,
  resolveLocalPath,
  resolvePackageVersion,
  resolveSharedDataDir,
  scanOfficeFilesInFoldersAsync,
} from './win-helpers.js';
import { UpdateChecker } from './update-checker.js';
import { WordPdfWorker } from './word-pdf-worker.js';
import { PptPdfWorker } from './ppt-pdf-worker.js';
import { loadDocxForViewer } from './parsers/docx.js';
import { loadSheetPage } from './parsers/xlsx.js';
import { loadPptxForViewer } from './parsers/pptx.js';

declare const PACKAGE_VERSION: string;
const SERVER_VERSION = resolvePackageVersion(
  typeof PACKAGE_VERSION !== 'undefined' ? PACKAGE_VERSION : undefined,
);

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const BIND_HOST = '127.0.0.1';
const DEFAULT_PORT = 18392;
const MAX_SSE_CLIENTS = 2;
const UI_CSP = [
  "default-src 'self'",
  "script-src 'self'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data: blob:",
  "connect-src 'self' http://127.0.0.1:* http://localhost:*",
  "worker-src 'self' blob:",
  "object-src 'none'",
  "base-uri 'none'",
].join('; ');

const FALLBACK_PRELOAD_JS = `(function() {
  let currentWorkspaceUris = [];
  let hasInitialWorkspace = false;
  const workspaceListeners = new Set();
  let resolveInitialWorkspace;
  const initialWorkspacePromise = new Promise((r) => { resolveInitialWorkspace = r; });

  window.addEventListener('message', (event) => {
    if (event.source !== window.parent && event.source !== window) return;
    const msg = event.data;
    if (!msg || typeof msg !== 'object') return;
    if (msg.type === 'workspace-change') {
      const payload = msg.payload || {};
      currentWorkspaceUris = Array.isArray(payload.workspaceUris) ? [...payload.workspaceUris] : [];
      hasInitialWorkspace = true;
      resolveInitialWorkspace();
      for (const fn of workspaceListeners) {
        try { fn([...currentWorkspaceUris]); } catch {}
      }
    }
  });

  window.sidecar = window.sidecar || {
    async getWorkspaceUris() {
      if (window.parent === window) return [];
      await Promise.race([initialWorkspacePromise, new Promise((r) => setTimeout(r, 400))]);
      return [...currentWorkspaceUris];
    },
    onWorkspaceChange(listener) {
      if (typeof listener !== 'function') return () => {};
      workspaceListeners.add(listener);
      if (hasInitialWorkspace) {
        queueMicrotask(() => { if (workspaceListeners.has(listener)) listener([...currentWorkspaceUris]); });
      }
      return () => { workspaceListeners.delete(listener); };
    }
  };
})();`;

let cachedPreloadJs: string | null = null;
function loadPreloadJs(): string {
  if (cachedPreloadJs !== null) return cachedPreloadJs;
  const candidates = [
    process.env.ANTIGRAVITY_APP_DATA_DIR?.trim()
      ? path.join(
          process.env.ANTIGRAVITY_APP_DATA_DIR.trim(),
          'lib',
          'node_modules',
          'sidecar_sdk',
          'preload.js',
        )
      : '',
    path.join(
      os.homedir(),
      '.gemini',
      'antigravity',
      'lib',
      'node_modules',
      'sidecar_sdk',
      'preload.js',
    ),
  ].filter(Boolean);
  for (const candidate of candidates) {
    try {
      if (fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
        const content = fs.readFileSync(candidate, 'utf-8');
        if (content.trim()) {
          cachedPreloadJs = content;
          return cachedPreloadJs;
        }
      }
    } catch {}
  }
  cachedPreloadJs = FALLBACK_PRELOAD_JS;
  return cachedPreloadJs;
}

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

function safeTokenEquals(a: string, b: string): boolean {
  if (!a || !b) return false;
  const bufA = Buffer.from(a, 'utf-8');
  const bufB = Buffer.from(b, 'utf-8');
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

function isAllowedHostHeader(
  hostHeader: string | undefined,
  _activePort: number,
): boolean {
  if (!hostHeader) return false;
  return /^(127\.0\.0\.1|localhost|\[::1\])(:\d+)?$/i.test(hostHeader.trim());
}

function isAllowedLoopbackOrigin(
  originHeader: string,
  _activePort: number,
): boolean {
  return /^https?:\/\/(127\.0\.0\.1|localhost|\[::1\])(:\d+)?$/i.test(
    originHeader.trim(),
  );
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
    'X-Content-Type-Options': 'nosniff',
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

function escapeJsonForHtmlScript(value: unknown): string {
  return JSON.stringify(value)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

function extractPresentedToken(
  req: http.IncomingMessage,
  urlObj: URL,
): string {
  const hdr =
    typeof req.headers['x-sidecar-token'] === 'string'
      ? req.headers['x-sidecar-token'].trim()
      : '';
  if (hdr) return hdr;

  const auth =
    typeof req.headers.authorization === 'string'
      ? req.headers.authorization.trim()
      : '';
  if (auth.toLowerCase().startsWith('bearer ')) {
    const bearer = auth.slice(7).trim();
    if (bearer) return bearer;
  }

  return (urlObj.searchParams.get('token') || '').trim();
}

async function main(): Promise<void> {
  const port = resolvePort();
  let listeningPort = port || DEFAULT_PORT;
  const token = resolveAuthToken();
  const dataDir = resolveSharedDataDir();
  const cacheDir = path.join(dataDir, 'doc-cache');
  const tmpUploadsDir = path.join(dataDir, 'tmp-uploads');
  const recentStore = new RecentFilesStore(dataDir);
  const folderStore = new PinnedFoldersStore(dataDir);
  const activeStore = new ActiveFileStore(dataDir);
  const uiStateStore = new UiStateStore(dataDir);
  const updateChecker = new UpdateChecker(dataDir, SERVER_VERSION);
  const pdfWorker = new WordPdfWorker();
  const pptPdfWorker = new PptPdfWorker();
  let pendingPrewarmTimer: NodeJS.Timeout | null = null;
  const activeSseClients = new Set<{
    res: http.ServerResponse;
    cleanup: () => void;
  }>();

  // Global crash guards so transient async errors cannot bring down the Sidecar
  process.on('uncaughtException', (err) => {
    console.error('[office-viewer-sidecar] uncaughtException:', err);
  });
  process.on('unhandledRejection', (reason) => {
    console.error('[office-viewer-sidecar] unhandledRejection:', reason);
  });

  let shuttingDown = false;
  const scheduleWordPrewarm = (wordPath: string, delayMs = 1500) => {
    if (process.platform !== 'win32' || shuttingDown) return;
    if (pendingPrewarmTimer) {
      clearTimeout(pendingPrewarmTimer);
      pendingPrewarmTimer = null;
    }
    pendingPrewarmTimer = setTimeout(() => {
      pendingPrewarmTimer = null;
      if (!shuttingDown) {
        pdfWorker.prewarm(wordPath, cacheDir);
      }
    }, delayMs);
    pendingPrewarmTimer.unref?.();
  };

  const gracefulShutdown = () => {
    if (shuttingDown) return;
    shuttingDown = true;
    if (pendingPrewarmTimer) {
      clearTimeout(pendingPrewarmTimer);
      pendingPrewarmTimer = null;
    }
    for (const client of Array.from(activeSseClients)) {
      client.cleanup();
      try {
        if (!client.res.writableEnded && !client.res.destroyed) {
          client.res.end();
        }
      } catch {}
    }
    try {
      server.close();
      (server as any).closeAllConnections?.();
    } catch {}
    void Promise.allSettled([
      pdfWorker.disposeAsync(1500),
      pptPdfWorker.disposeAsync(1500),
    ]).finally(() => process.exit(0));
  };
  process.on('SIGINT', gracefulShutdown);
  process.on('SIGTERM', gracefulShutdown);
  process.on('exit', () => {
    pdfWorker.dispose();
    pptPdfWorker.dispose();
  });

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
          gracefulShutdown();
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
    const presented = extractPresentedToken(req, urlObj);
    return safeTokenEquals(presented, token);
  }

  function safeRecordFile(file: ReturnType<typeof resolveLocalPath>) {
    let recent = recentStore.list();
    try {
      recent = recentStore.record(file);
    } catch (err) {
      console.warn('[office-viewer-sidecar] recentStore.record failed:', err);
    }
    try {
      const prev = activeStore.get();
      const prevUpdatedMs = prev?.updatedAt ? Date.parse(prev.updatedAt) : 0;
      const sameRecentActive =
        prev &&
        prev.path.toLowerCase() === file.path.toLowerCase() &&
        Number.isFinite(prevUpdatedMs) &&
        Date.now() - prevUpdatedMs < 1500;
      if (!sameRecentActive) {
        activeStore.set(file);
      }
    } catch (err) {
      console.warn('[office-viewer-sidecar] activeStore.set failed:', err);
    }
    return recent;
  }

  async function loadOfficePayload(
    filePath: string,
    sheet?: string,
    offset = 0,
    limit = 300,
    q?: string,
  ) {
    const file = resolveLocalPath(filePath);
    if (!SUPPORTED_EXTENSIONS.has(file.ext)) {
      throw new Error(
        `不支持的文件格式: ${file.ext}（支持 ${Array.from(SUPPORTED_EXTENSIONS).join(', ')}）`,
      );
    }
    const recent = safeRecordFile(file);

    if (file.ext === '.docx' || file.ext === '.doc') {
      const payload = await loadDocxForViewer(file.path, cacheDir);
      return {
        ...payload,
        path: file.path,
        name: file.name,
        mtimeMs: file.mtimeMs,
        recent,
      };
    }
    if (file.ext === '.xlsx' || file.ext === '.xls' || file.ext === '.csv') {
      const payload = loadSheetPage(file.path, sheet, offset, limit, q);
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
    // DNS rebinding protection: only allow loopback Host headers
    if (!isAllowedHostHeader(req.headers.host, listeningPort)) {
      sendJson(res, 403, { error: 'forbidden_host' });
      return;
    }

    // Strict loopback-only CORS (omit for same-origin requests)
    const origin =
      typeof req.headers.origin === 'string' ? req.headers.origin.trim() : '';
    if (origin) {
      if (isAllowedLoopbackOrigin(origin, listeningPort)) {
        res.setHeader('Access-Control-Allow-Origin', origin);
        res.setHeader('Vary', 'Origin');
        res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
        res.setHeader(
          'Access-Control-Allow-Headers',
          'Content-Type, X-Sidecar-Token, Authorization',
        );
      } else if (req.method === 'OPTIONS') {
        sendJson(res, 403, { error: 'forbidden_origin' });
        return;
      }
    }

    if (req.method === 'OPTIONS') {
      res.writeHead(204);
      res.end();
      return;
    }

    const urlObj = new URL(
      req.url || '/',
      `http://${BIND_HOST}:${listeningPort}`,
    );
    const pathname = urlObj.pathname;

    try {
      if (req.method === 'GET' && pathname === '/healthz') {
        sendJson(res, 200, { ok: true });
        return;
      }

      if (req.method === 'GET' && pathname === '/preload.js') {
        const script = loadPreloadJs();
        res.writeHead(200, {
          'Content-Type': 'application/javascript; charset=utf-8',
          'Cache-Control': 'no-store',
          'X-Content-Type-Options': 'nosniff',
        });
        res.end(script);
        return;
      }

      // Static cached assets
      if (req.method === 'GET' && pathname === '/assets/app.js') {
        const buf = readAssetCached(path.join('assets', 'app.js'));
        res.writeHead(200, {
          'Content-Type': 'application/javascript; charset=utf-8',
          'Content-Length': String(buf.byteLength),
          'Cache-Control': 'public, max-age=86400',
          'X-Content-Type-Options': 'nosniff',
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
          'X-Content-Type-Options': 'nosniff',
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
          'X-Content-Type-Options': 'nosniff',
        });
        res.end(buf);
        return;
      }

      if (
        req.method === 'GET' &&
        (pathname.startsWith('/assets/cmaps/') ||
          pathname.startsWith('/assets/standard_fonts/'))
      ) {
        let decodedPath: string;
        try {
          decodedPath = decodeURIComponent(pathname);
        } catch {
          res.writeHead(400, { 'Content-Type': 'text/plain; charset=utf-8' });
          res.end('Bad Request');
          return;
        }
        const subFolder = pathname.startsWith('/assets/cmaps/')
          ? 'cmaps'
          : 'standard_fonts';
        const fileName = path.basename(decodedPath);
        const baseDir = path.resolve(__dirname, 'assets', subFolder);
        const target = path.resolve(baseDir, fileName);
        if (
          !fileName ||
          !target.startsWith(`${baseDir}${path.sep}`) ||
          !fs.existsSync(target) ||
          !fs.statSync(target).isFile()
        ) {
          res.writeHead(404);
          res.end('Not Found');
          return;
        }
        const buf = readAssetCached(path.join('assets', subFolder, fileName));
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(buf.byteLength),
          'Cache-Control': 'public, max-age=86400',
          'X-Content-Type-Options': 'nosniff',
        });
        res.end(buf);
        return;
      }

      // Main Sidecar HTML shell (Antigravity host opens /ui.html without token query/header; /api/* stays strictly token-gated)
      if (req.method === 'GET' && (pathname === '/' || pathname === '/ui.html')) {
        const rawHtml = readUiHtml();
        const reqToken = extractPresentedToken(req, urlObj) || token;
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

        const bootPayload = {
          token: reqToken,
          initialPath,
          initialSheet,
          initialSlide,
        };
        const bootJson = escapeJsonForHtmlScript(bootPayload);

        let htmlWithBoot: string;
        if (rawHtml.includes('/*__BOOT_JSON__*/')) {
          htmlWithBoot = rawHtml.replace('/*__BOOT_JSON__*/', () => bootJson);
        } else if (rawHtml.includes('/*__BOOT_SCRIPT__*/')) {
          htmlWithBoot = rawHtml.replace(
            '/*__BOOT_SCRIPT__*/',
            () => `window.__OFFICE_BOOT__ = ${bootJson};`,
          );
        } else {
          htmlWithBoot = rawHtml.replace(
            '</head>',
            () =>
              `<script id="office-boot" type="application/json">${bootJson}</script></head>`,
          );
        }
        const html = rewriteUiHtmlAssetUrls(htmlWithBoot, reqToken);

        res.writeHead(200, {
          'Content-Type': 'text/html; charset=utf-8',
          'Cache-Control': 'no-store',
          'Content-Security-Policy': UI_CSP,
          'X-Content-Type-Options': 'nosniff',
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

      if (req.method === 'GET' && pathname === '/api/ui-state') {
        sendJson(res, 200, { state: uiStateStore.getAll() });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/ui-state') {
        const body = await readJsonBody(req);
        const ok =
          body && typeof body === 'object' && 'patch' in body
            ? uiStateStore.setPatch(body.patch)
            : uiStateStore.set(String(body?.key || ''), body?.value);
        if (!ok) {
          sendJson(res, 400, { error: 'invalid_ui_state' });
          return;
        }
        sendJson(res, 200, { ok: true });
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
        safeRecordFile(file);
        const kind = getKindForExt(file.ext);
        const pdfCached =
          kind === 'word'
            ? pdfWorker.hasCache(file.path, cacheDir)
            : kind === 'ppt'
              ? pptPdfWorker.hasCache(file.path, cacheDir)
              : false;

        sendJson(res, 200, {
          path: file.path,
          name: file.name,
          ext: file.ext,
          kind,
          size: file.size,
          mtimeMs: file.mtimeMs,
          pdfCached,
        });

        // Prewarm only when explicitly requested (e.g. user is actively in PDF mode)
        if (
          urlObj.searchParams.get('prewarm') === '1' &&
          kind === 'word' &&
          file.ext === '.docx' &&
          !pdfCached &&
          process.platform === 'win32'
        ) {
          scheduleWordPrewarm(file.path, 2000);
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
        if (
          file.ext === '.doc' &&
          process.platform === 'win32' &&
          !pdfWorker.hasCache(file.path, cacheDir)
        ) {
          scheduleWordPrewarm(file.path, 1500);
        }
        assertFileSizeLimit(effectivePath);
        const stat = await fs.promises.stat(effectivePath);
        res.writeHead(200, {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(stat.size),
          'Cache-Control': 'no-store',
        });
        pipeline(fs.createReadStream(effectivePath), res, (err) => {
          if (err && !res.destroyed) {
            res.destroy();
          }
        });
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
        assertFileSizeLimit(effectivePath);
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
        const q = urlObj.searchParams.get('q') || undefined;
        const offset = Math.max(0, Number(urlObj.searchParams.get('offset') || 0) || 0);
        const limit = Math.min(
          1000,
          Math.max(1, Number(urlObj.searchParams.get('limit') || 300) || 300),
        );
        const payload = await loadOfficePayload(targetPath, sheet, offset, limit, q);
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
        if (file.ext !== '.docx' && file.ext !== '.doc' && file.ext !== '.pptx') {
          sendJson(res, 400, { error: '仅 Word (.docx/.doc) 与 PowerPoint (.pptx) 支持原版 PDF 转换' });
          return;
        }
        const pdfPath =
          file.ext === '.pptx'
            ? await pptPdfWorker.convert(file.path, cacheDir)
            : await pdfWorker.convert(file.path, cacheDir);
        const stat = await fs.promises.stat(pdfPath);
        res.writeHead(200, {
          'Content-Type': 'application/pdf',
          'Content-Disposition': 'inline',
          'Content-Length': String(stat.size),
          'Cache-Control': 'no-store',
        });
        pipeline(fs.createReadStream(pdfPath), res, (err) => {
          if (err && !res.destroyed) {
            res.destroy();
          }
        });
        return;
      }

      if (req.method === 'POST' && pathname === '/api/upload') {
        const body = await readJsonBody(req);
        const name = String(body?.name || '');
        const base64 = String(body?.base64 || '');
        const sheet = body?.sheet ? String(body.sheet) : undefined;
        const q = body?.q ? String(body.q) : undefined;
        const offset = Math.max(0, Number(body?.offset || 0) || 0);
        const limit = Math.min(
          1000,
          Math.max(1, Number(body?.limit || 300) || 300),
        );
        if (!name || !base64) {
          sendJson(res, 400, { error: '缺少文件名或文件内容' });
          return;
        }
        const ext = path.extname(name).toLowerCase();
        if (!SUPPORTED_EXTENSIONS.has(ext)) {
          sendJson(res, 400, { error: `不支持拖入格式: ${ext}` });
          return;
        }
        fs.mkdirSync(tmpUploadsDir, { recursive: true });
        const tmpFile = path.join(
          tmpUploadsDir,
          `${Date.now()}-${crypto.randomBytes(6).toString('hex')}-${path.basename(name).replace(/[^\w.\-\u4e00-\u9fa5]/g, '_')}`,
        );
        fs.writeFileSync(tmpFile, Buffer.from(base64, 'base64'));
        try {
          if (ext === '.docx' || ext === '.doc') {
            const payload = await loadDocxForViewer(tmpFile, cacheDir);
            sendJson(res, 200, { ...payload, path: null, name, ext });
          } else if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') {
            const payload = loadSheetPage(tmpFile, sheet, offset, limit, q);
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
        const rawPath = String(body?.path || '').trim();
        if (!rawPath) {
          sendJson(res, 400, { error: '缺少 path 参数' });
          return;
        }
        if (isUncPath(rawPath)) {
          sendJson(res, 400, { error: '出于安全原因，禁止外部打开网络共享 (UNC) 路径' });
          return;
        }
        const file = resolveLocalPath(rawPath);
        if (isUncPath(file.path)) {
          sendJson(res, 400, { error: '出于安全原因，禁止外部打开网络共享 (UNC) 路径' });
          return;
        }
        if (!SUPPORTED_EXTENSIONS.has(file.ext)) {
          sendJson(res, 400, {
            error: `禁止外部打开非 Office 文件格式: ${file.ext || '(无扩展名)'}`,
          });
          return;
        }
        const action = body?.action === 'reveal' ? 'reveal' : 'open';
        await openExternal(file.path, action);
        sendJson(res, 200, { ok: true });
        return;
      }

      if (req.method === 'GET' && pathname === '/api/update-check') {
        const force =
          urlObj.searchParams.get('force') === '1' ||
          urlObj.searchParams.get('force') === 'true';
        const status = await updateChecker.check({ force });
        sendJson(res, 200, status);
        return;
      }

      if (req.method === 'POST' && pathname === '/api/open-release') {
        const body = await readJsonBody(req);
        const rawUrl = String(body?.url || '').trim();
        if (!rawUrl || !isAllowedReleaseUrl(rawUrl)) {
          sendJson(res, 400, {
            error: '仅允许打开官方 GitHub 仓库或 Release 页面链接',
          });
          return;
        }
        await openExternalUrl(rawUrl);
        sendJson(res, 200, { ok: true });
        return;
      }

      // Lightweight zero-socket conditional polling endpoint (replaces persistent SSE in UI)
      if (req.method === 'GET' && pathname === '/api/poll') {
        const targetParam = (urlObj.searchParams.get('path') || '').trim();
        let fileInfo: {
          path: string;
          exists: boolean;
          mtimeMs: number;
          size: number;
        } | null = null;

        if (targetParam) {
          let cleaned = targetParam;
          if (
            (cleaned.startsWith('"') && cleaned.endsWith('"')) ||
            (cleaned.startsWith("'") && cleaned.endsWith("'"))
          ) {
            cleaned = cleaned.slice(1, -1).trim();
          }
          if (/^file:\/\//i.test(cleaned)) {
            try {
              cleaned = fileURLToPath(cleaned);
            } catch {}
          }
          const resolvedPath = path.resolve(cleaned);
          const ext = path.extname(resolvedPath).toLowerCase();
          if (!SUPPORTED_EXTENSIONS.has(ext)) {
            sendJson(res, 400, {
              error: `不支持监听该文件格式: ${ext || '(无扩展名)'}`,
            });
            return;
          }
          try {
            const st = await fs.promises.stat(resolvedPath);
            if (st.isFile()) {
              fileInfo = {
                path: resolvedPath,
                exists: true,
                mtimeMs: st.mtimeMs,
                size: st.size,
              };
            } else {
              fileInfo = {
                path: resolvedPath,
                exists: false,
                mtimeMs: 0,
                size: 0,
              };
            }
          } catch {
            fileInfo = {
              path: resolvedPath,
              exists: false,
              mtimeMs: 0,
              size: 0,
            };
          }
        }

        let active = null;
        try {
          active = activeStore.get();
        } catch {}

        sendJson(res, 200, {
          ok: true,
          file: fileInfo,
          active,
          serverTime: Date.now(),
        });
        checkBootScriptUpdated();
        return;
      }

      // SSE real-time file-change & active-file watcher
      if (req.method === 'GET' && pathname === '/api/events') {
        const targetParam = (urlObj.searchParams.get('path') || '').trim();
        let resolvedTarget: string | null = null;
        let lastMtime = 0;
        let lastSize = 0;

        if (targetParam) {
          try {
            const info = resolveLocalPath(targetParam);
            if (!SUPPORTED_EXTENSIONS.has(info.ext)) {
              sendJson(res, 400, { error: `不支持监听该文件格式: ${info.ext}` });
              return;
            }
            resolvedTarget = info.path;
            lastMtime = info.mtimeMs;
            lastSize = info.size;
          } catch {
            let cleaned = targetParam;
            if (
              (cleaned.startsWith('"') && cleaned.endsWith('"')) ||
              (cleaned.startsWith("'") && cleaned.endsWith("'"))
            ) {
              cleaned = cleaned.slice(1, -1).trim();
            }
            const ext = path.extname(cleaned).toLowerCase();
            if (!SUPPORTED_EXTENSIONS.has(ext)) {
              sendJson(res, 400, {
                error: `不支持监听该文件格式: ${ext || '(无扩展名)'}`,
              });
              return;
            }
            resolvedTarget = path.resolve(cleaned);
          }
        }

        while (activeSseClients.size >= MAX_SSE_CLIENTS) {
          const oldest = activeSseClients.values().next().value;
          if (!oldest) break;
          activeSseClients.delete(oldest);
          try {
            if (!oldest.res.writableEnded && !oldest.res.destroyed) {
              oldest.res.write('event: displaced\ndata: {"reason":"superseded"}\n\n');
              oldest.res.end();
            }
          } catch {}
          oldest.cleanup();
        }

        res.writeHead(200, {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Cache-Control': 'no-cache, no-transform',
          Connection: 'keep-alive',
        });

        let closed = false;
        const watchers: fs.FSWatcher[] = [];
        let fileDebounceTimer: NodeJS.Timeout | null = null;
        let activeDebounceTimer: NodeJS.Timeout | null = null;
        let pollTimer: NodeJS.Timeout | null = null;
        let keepaliveTimer: NodeJS.Timeout | null = null;
        let clientHandle: { res: http.ServerResponse; cleanup: () => void } | null = null;

        const cleanupSse = () => {
          if (closed) return;
          closed = true;
          if (clientHandle) {
            activeSseClients.delete(clientHandle);
          }
          if (fileDebounceTimer) clearTimeout(fileDebounceTimer);
          if (activeDebounceTimer) clearTimeout(activeDebounceTimer);
          if (pollTimer) clearInterval(pollTimer);
          if (keepaliveTimer) clearInterval(keepaliveTimer);
          for (const w of watchers) {
            try {
              w.close();
            } catch {}
          }
        };

        clientHandle = { res, cleanup: cleanupSse };
        activeSseClients.add(clientHandle);

        const safeWrite = (chunk: string): boolean => {
          if (closed || res.writableEnded || res.destroyed) {
            cleanupSse();
            return false;
          }
          try {
            res.write(chunk);
            return true;
          } catch {
            cleanupSse();
            return false;
          }
        };

        res.on('error', cleanupSse);
        res.on('close', cleanupSse);
        req.on('close', cleanupSse);

        safeWrite('event: ready\ndata: {"ok":true}\n\n');

        let checkFileAndEmit: (() => void) | null = null;
        if (resolvedTarget) {
          const targetDir = path.dirname(resolvedTarget);
          const targetBaseLower = path.basename(resolvedTarget).toLowerCase();

          checkFileAndEmit = () => {
            if (closed || !resolvedTarget) return;
            try {
              const st = fs.statSync(resolvedTarget);
              if (st.mtimeMs !== lastMtime || st.size !== lastSize) {
                lastMtime = st.mtimeMs;
                lastSize = st.size;
                safeWrite(
                  `event: file-changed\ndata: ${JSON.stringify({
                    path: resolvedTarget,
                    mtimeMs: st.mtimeMs,
                    size: st.size,
                  })}\n\n`,
                );
              }
            } catch {}
          };

          const scheduleFileCheck = () => {
            if (fileDebounceTimer) clearTimeout(fileDebounceTimer);
            fileDebounceTimer = setTimeout(() => {
              checkFileAndEmit?.();
            }, 300);
          };

          try {
            if (fs.existsSync(targetDir)) {
              const w = fs.watch(targetDir, (_eventType, filename) => {
                if (
                  !filename ||
                  filename.toString().toLowerCase() === targetBaseLower
                ) {
                  scheduleFileCheck();
                }
              });
              w.on('error', () => {});
              watchers.push(w);
            }
          } catch {}
        }

        // Always watch active_file.json so open viewers also get switch notifications
        let lastActiveMtime = 0;
        let lastActiveUpdatedAt = '';
        try {
          if (fs.existsSync(activeStore.filePath)) {
            lastActiveMtime = fs.statSync(activeStore.filePath).mtimeMs;
            lastActiveUpdatedAt = activeStore.get()?.updatedAt || '';
          }
        } catch {}

        const checkActive = () => {
          if (closed) return;
          try {
            if (!fs.existsSync(activeStore.filePath)) return;
            const st = fs.statSync(activeStore.filePath);
            const active = activeStore.get();
            const updatedAt = active?.updatedAt || '';
            if (st.mtimeMs !== lastActiveMtime || updatedAt !== lastActiveUpdatedAt) {
              lastActiveMtime = st.mtimeMs;
              lastActiveUpdatedAt = updatedAt;
              if (
                active &&
                (!resolvedTarget ||
                  active.path.toLowerCase() !== resolvedTarget.toLowerCase())
              ) {
                safeWrite(
                  `event: active-changed\ndata: ${JSON.stringify(active)}\n\n`,
                );
              }
            }
          } catch {}
        };

        try {
          const w = fs.watch(dataDir, (_ev, filename) => {
            if (!filename || filename.toString() === 'active_file.json') {
              if (activeDebounceTimer) clearTimeout(activeDebounceTimer);
              activeDebounceTimer = setTimeout(checkActive, 200);
            }
          });
          w.on('error', () => {});
          watchers.push(w);
        } catch {}

        pollTimer = setInterval(() => {
          checkFileAndEmit?.();
          checkActive();
          checkBootScriptUpdated();
        }, 2500);

        keepaliveTimer = setInterval(() => {
          safeWrite(': ping\n\n');
        }, 20000);
        return;
      }

      sendJson(res, 404, { error: 'Not Found' });
    } catch (err: any) {
      if (!res.headersSent) {
        sendJson(res, 500, { error: err?.message || String(err) });
      }
    }
  });

  server.keepAliveTimeout = 5000;
  server.headersTimeout = 15000;

  server.on('error', (err) => {
    console.error('[office-viewer-sidecar] server error:', err);
    process.exit(1);
  });

  server.listen(port, BIND_HOST, () => {
    const addr = server.address();
    const actualPort = typeof addr === 'object' && addr ? addr.port : port;
    listeningPort = actualPort;
    console.log(
      `[office-viewer-sidecar] listening on http://${BIND_HOST}:${actualPort} (dataDir=${dataDir})`,
    );
    setTimeout(() => {
      if (shuttingDown) return;
      try {
        pruneCacheDir(cacheDir);
        cleanupStaleUploads(tmpUploadsDir);
      } catch {}
    }, 2000).unref?.();
    setTimeout(() => {
      if (shuttingDown) return;
      void updateChecker.check().catch(() => {});
    }, 3500).unref?.();
  });
}

main().catch((err) => {
  console.error('[office-viewer-sidecar] fatal error:', err);
  process.exit(1);
});
