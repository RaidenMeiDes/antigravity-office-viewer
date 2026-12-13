import fs from 'node:fs';
import http from 'node:http';
import https from 'node:https';
import path from 'node:path';
import tls from 'node:tls';
import {
  DEFAULT_RELEASES_PAGE_URL,
  GITHUB_REPO,
  atomicWriteFileSync,
  normalizeAllowedReleaseUrl,
} from './win-helpers.js';

export const DEFAULT_RELEASES_API_URL = `https://api.github.com/repos/${GITHUB_REPO}/releases/latest`;
const SUCCESS_TTL_MS = 24 * 60 * 60 * 1000;
const FAILURE_BACKOFF_MS = 2 * 60 * 60 * 1000;
const FETCH_TIMEOUT_MS = 3500;
const MAX_UPDATE_RESPONSE_BYTES = 512 * 1024;

export interface UpdateStatus {
  enabled: boolean;
  currentVersion: string;
  latestVersion: string | null;
  hasUpdate: boolean;
  releaseUrl: string;
  releaseName: string;
  publishedAt: string | null;
  checkedAt: string | null;
  upgradePrompt: string;
  source: 'disabled' | 'cache' | 'network' | 'fallback';
  error?: string;
}

interface UpdateCacheRecord {
  latestVersion: string | null;
  releaseUrl: string;
  releaseName: string;
  publishedAt: string | null;
  checkedAt: number;
  ok: boolean;
}

/**
 * Normalizes a tag/version string into `major.minor.patch[-prerelease]`, or null if invalid.
 */
export function normalizeSemver(raw: string): string | null {
  const cleaned = String(raw || '')
    .trim()
    .replace(/^[vV]+/, '')
    .split('+')[0]
    .trim();
  const match = cleaned.match(
    /^(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?$/,
  );
  if (!match) return null;
  const core = `${Number(match[1])}.${Number(match[2])}.${Number(match[3])}`;
  return match[4] ? `${core}-${match[4]}` : core;
}

/**
 * Compares two semver strings, returning 1 if a > b, -1 if a < b, and 0 if equal.
 */
export function compareSemver(a: string, b: string): number {
  const normA = normalizeSemver(a);
  const normB = normalizeSemver(b);
  if (!normA || !normB) {
    if (normA === normB) return 0;
    return normA ? 1 : -1;
  }

  const splitPre = (v: string): [string, string] => {
    const idx = v.indexOf('-');
    return idx < 0 ? [v, ''] : [v.slice(0, idx), v.slice(idx + 1)];
  };
  const [coreA, preA] = splitPre(normA);
  const [coreB, preB] = splitPre(normB);
  const numsA = coreA.split('.').map(Number);
  const numsB = coreB.split('.').map(Number);
  for (let i = 0; i < 3; i++) {
    if (numsA[i] !== numsB[i]) {
      return numsA[i] > numsB[i] ? 1 : -1;
    }
  }

  if (!preA && !preB) return 0;
  if (!preA) return 1;
  if (!preB) return -1;

  const idsA = preA.split('.');
  const idsB = preB.split('.');
  const len = Math.max(idsA.length, idsB.length);
  for (let i = 0; i < len; i++) {
    const idA = idsA[i];
    const idB = idsB[i];
    if (idA === undefined) return -1;
    if (idB === undefined) return 1;
    const isNumA = /^\d+$/.test(idA);
    const isNumB = /^\d+$/.test(idB);
    if (isNumA && isNumB) {
      const nA = Number(idA);
      const nB = Number(idB);
      if (nA !== nB) return nA > nB ? 1 : -1;
    } else if (isNumA !== isNumB) {
      return isNumA ? -1 : 1;
    } else if (idA !== idB) {
      return idA > idB ? 1 : -1;
    }
  }
  return 0;
}

/**
 * Ensures any release URL points only to the official GitHub repo or release pages.
 */
export function sanitizeReleaseUrl(rawUrl: unknown): string {
  if (typeof rawUrl !== 'string') return DEFAULT_RELEASES_PAGE_URL;
  return normalizeAllowedReleaseUrl(rawUrl) || DEFAULT_RELEASES_PAGE_URL;
}

/**
 * Generates a one-click Agent upgrade prompt referencing the official GitHub repository.
 */
export function buildUpgradePrompt(targetVersion: string | null): string {
  const versionPart = targetVersion ? `v${targetVersion}，` : '';
  return `请帮我升级已安装的 Antigravity Office Viewer 插件到最新版本（${versionPart}仓库：https://github.com/${GITHUB_REPO} ）。请先阅读 README.md 和 docs/INSTALL_AGENT.md，下载最新源码或 Release 包并运行统一安装脚本完成就地覆盖升级，保留已有数据、最近记录和其他插件，不要强制关闭当前客户端；完成后核对 .office-viewer-install.json 版本号并告诉我结果。`;
}

function stripPortFromHostPattern(entry: string): string {
  const trimmed = entry.trim().toLowerCase();
  if (trimmed.startsWith('[')) {
    const closeIdx = trimmed.indexOf(']');
    if (closeIdx > 0) return trimmed.slice(1, closeIdx);
  }
  const colonIdx = trimmed.indexOf(':');
  return colonIdx > 0 ? trimmed.slice(0, colonIdx) : trimmed;
}

/**
 * Checks whether a hostname matches a NO_PROXY list.
 */
export function isNoProxyMatch(
  hostname: string,
  noProxyRaw: string | undefined,
): boolean {
  if (!noProxyRaw) return false;
  const host = hostname.replace(/^\[|\]$/g, '').toLowerCase();
  for (const rawEntry of noProxyRaw.split(',')) {
    const entry = rawEntry.trim();
    if (!entry) continue;
    if (entry === '*') return true;
    const pattern = stripPortFromHostPattern(entry).replace(/^\.+/, '');
    if (!pattern) continue;
    if (host === pattern || host.endsWith(`.${pattern}`)) {
      return true;
    }
  }
  return false;
}

/**
 * Resolves an HTTP/HTTPS proxy URL exclusively for outbound update-check requests.
 */
export function resolveProxyUrl(
  targetUrl: URL,
  env: NodeJS.ProcessEnv = process.env,
): URL | null {
  const host = targetUrl.hostname.replace(/^\[|\]$/g, '').toLowerCase();
  if (host === '127.0.0.1' || host === 'localhost' || host === '::1') {
    return null;
  }
  if (isNoProxyMatch(targetUrl.hostname, env.NO_PROXY || env.no_proxy)) {
    return null;
  }

  const rawProxy =
    targetUrl.protocol === 'https:'
      ? env.HTTPS_PROXY ||
        env.https_proxy ||
        env.ALL_PROXY ||
        env.all_proxy ||
        env.HTTP_PROXY ||
        env.http_proxy
      : env.HTTP_PROXY || env.http_proxy || env.ALL_PROXY || env.all_proxy;

  const trimmed = (rawProxy || '').trim();
  if (!trimmed) return null;
  const normalized = /^[a-z][a-z0-9+.-]*:\/\//i.test(trimmed)
    ? trimmed
    : `http://${trimmed}`;
  try {
    const parsed = new URL(normalized);
    if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
      return null;
    }
    return parsed;
  } catch {
    return null;
  }
}

function createAbortError(message = '请求超时'): Error {
  const err = new Error(message);
  err.name = 'AbortError';
  return err;
}

function buildProxyAuthHeader(proxyUrl: URL): string | undefined {
  if (!proxyUrl.username && !proxyUrl.password) return undefined;
  const user = decodeURIComponent(proxyUrl.username);
  const pass = decodeURIComponent(proxyUrl.password);
  return `Basic ${Buffer.from(`${user}:${pass}`, 'utf-8').toString('base64')}`;
}

function readJsonIncomingMessage(
  res: http.IncomingMessage,
  maxBytes: number,
): Promise<any> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let total = 0;
    let settled = false;
    res.on('data', (chunk: Buffer) => {
      total += chunk.byteLength;
      if (total > maxBytes) {
        settled = true;
        res.destroy();
        reject(new Error('更新检查响应体积超出限制'));
        return;
      }
      chunks.push(chunk);
    });
    res.on('end', () => {
      if (settled) return;
      try {
        const text = Buffer.concat(chunks).toString('utf-8');
        resolve(JSON.parse(text));
      } catch (err) {
        reject(err);
      }
    });
    res.on('error', (err) => {
      if (!settled) {
        settled = true;
        reject(err);
      }
    });
  });
}

async function fetchJsonDirect(
  targetUrl: URL,
  headers: Record<string, string>,
  timeoutMs: number,
): Promise<any> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const res = await fetch(targetUrl.href, {
      method: 'GET',
      headers,
      signal: controller.signal,
    });
    if (!res.ok) {
      throw new Error(`HTTP ${res.status}`);
    }
    const text = await res.text();
    if (Buffer.byteLength(text, 'utf-8') > MAX_UPDATE_RESPONSE_BYTES) {
      throw new Error('更新检查响应体积超出限制');
    }
    return JSON.parse(text);
  } finally {
    clearTimeout(timer);
  }
}

async function fetchJsonWithOptionalProxy(
  targetUrl: URL,
  headers: Record<string, string>,
  timeoutMs: number,
  redirectDepth = 0,
): Promise<any> {
  const proxyUrl = resolveProxyUrl(targetUrl);
  if (!proxyUrl) {
    return fetchJsonDirect(targetUrl, headers, timeoutMs);
  }

  const deadline = Date.now() + timeoutMs;
  const proxyPort =
    Number(proxyUrl.port) || (proxyUrl.protocol === 'https:' ? 443 : 80);
  const proxyAuth = buildProxyAuthHeader(proxyUrl);
  const proxyTransport = proxyUrl.protocol === 'https:' ? https : http;

  type ProxyResponse = {
    statusCode: number;
    location?: string;
    jsonPromise?: Promise<any>;
  };

  const result = await new Promise<ProxyResponse>((resolve, reject) => {
    let settled = false;
    let proxyReq: http.ClientRequest | null = null;
    let targetReq: http.ClientRequest | null = null;
    let rawSocket: import('node:net').Socket | null = null;
    let tlsSocket: tls.TLSSocket | null = null;

    const remainingMs = Math.max(1, deadline - Date.now());
    const cleanupSockets = () => {
      try {
        proxyReq?.destroy();
      } catch {}
      try {
        targetReq?.destroy();
      } catch {}
      try {
        tlsSocket?.destroy();
      } catch {}
      try {
        rawSocket?.destroy();
      } catch {}
    };

    const fail = (err: Error) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      cleanupSockets();
      reject(err);
    };

    const timer = setTimeout(() => {
      fail(createAbortError());
    }, remainingMs);

    const handleIncoming = (res: http.IncomingMessage) => {
      if (settled) {
        res.destroy();
        return;
      }
      const status = res.statusCode || 0;
      const loc =
        typeof res.headers.location === 'string'
          ? res.headers.location
          : undefined;
      if (
        (status === 301 || status === 302 || status === 307 || status === 308) &&
        loc
      ) {
        res.resume();
        settled = true;
        clearTimeout(timer);
        resolve({ statusCode: status, location: loc });
        return;
      }
      if (status < 200 || status >= 300) {
        res.resume();
        fail(new Error(`HTTP ${status}`));
        return;
      }
      settled = true;
      const jsonPromise = readJsonIncomingMessage(res, MAX_UPDATE_RESPONSE_BYTES)
        .finally(() => {
          clearTimeout(timer);
        });
      resolve({ statusCode: status, jsonPromise });
    };

    if (targetUrl.protocol === 'https:') {
      const targetPort = Number(targetUrl.port) || 443;
      const authority = `${targetUrl.hostname}:${targetPort}`;
      const connectHeaders: Record<string, string> = { Host: authority };
      if (proxyAuth) connectHeaders['Proxy-Authorization'] = proxyAuth;

      proxyReq = proxyTransport.request({
        hostname: proxyUrl.hostname.replace(/^\[|\]$/g, ''),
        port: proxyPort,
        method: 'CONNECT',
        path: authority,
        headers: connectHeaders,
      });
      proxyReq.on('error', (err) => fail(err));
      proxyReq.on('connect', (proxyRes, socket) => {
        rawSocket = socket;
        socket.on('error', (err) => fail(err));
        if (proxyRes.statusCode !== 200) {
          proxyRes.resume();
          fail(new Error(`Proxy CONNECT failed: HTTP ${proxyRes.statusCode || 0}`));
          return;
        }
        tlsSocket = tls.connect({
          socket,
          servername: targetUrl.hostname.replace(/^\[|\]$/g, ''),
        });
        tlsSocket.on('error', (err) => fail(err));

        targetReq = https.request(
          {
            hostname: targetUrl.hostname.replace(/^\[|\]$/g, ''),
            port: targetPort,
            path: `${targetUrl.pathname}${targetUrl.search}`,
            method: 'GET',
            headers,
            createConnection: () => tlsSocket!,
          },
          handleIncoming,
        );
        targetReq.on('error', (err) => fail(err));
        targetReq.end();
      });
      proxyReq.end();
    } else {
      const proxyReqHeaders: Record<string, string> = {
        ...headers,
        Host: targetUrl.host,
      };
      if (proxyAuth) proxyReqHeaders['Proxy-Authorization'] = proxyAuth;

      targetReq = proxyTransport.request(
        {
          hostname: proxyUrl.hostname.replace(/^\[|\]$/g, ''),
          port: proxyPort,
          method: 'GET',
          path: targetUrl.href,
          headers: proxyReqHeaders,
        },
        handleIncoming,
      );
      targetReq.on('error', (err) => fail(err));
      targetReq.end();
    }
  });

  if (result.location) {
    if (redirectDepth >= 2) {
      throw new Error('更新检查重定向次数过多');
    }
    const nextUrl = new URL(result.location, targetUrl);
    if (nextUrl.protocol !== 'https:') {
      throw new Error('拒绝非 HTTPS 的更新检查重定向');
    }
    const remaining = deadline - Date.now();
    if (remaining <= 0) {
      throw createAbortError();
    }
    return fetchJsonWithOptionalProxy(nextUrl, headers, remaining, redirectDepth + 1);
  }

  return await result.jsonPromise;
}

/**
 * Checks GitHub Releases non-blockingly with disk caching and timeout/backoff guards.
 */
export class UpdateChecker {
  readonly cacheFilePath: string;
  readonly currentVersion: string;
  private inFlight: Promise<UpdateStatus> | null = null;

  constructor(dataDir: string, currentVersion: string) {
    try {
      fs.mkdirSync(dataDir, { recursive: true });
    } catch {}
    this.cacheFilePath = path.join(dataDir, 'update_check.json');
    this.currentVersion = normalizeSemver(currentVersion) || currentVersion;
  }

  isDisabled(): boolean {
    const raw = (process.env.OFFICE_VIEWER_DISABLE_UPDATE_CHECK || '')
      .trim()
      .toLowerCase();
    return raw === '1' || raw === 'true' || raw === 'yes';
  }

  resolveApiUrl(): string {
    const override = (process.env.OFFICE_VIEWER_UPDATE_API_URL || '').trim();
    if (!override) return DEFAULT_RELEASES_API_URL;
    try {
      const u = new URL(override);
      const host = u.hostname.toLowerCase();
      if (u.protocol === 'https:') return override;
      if (
        u.protocol === 'http:' &&
        (host === '127.0.0.1' || host === 'localhost' || host === '::1')
      ) {
        return override;
      }
    } catch {}
    return DEFAULT_RELEASES_API_URL;
  }

  private readCache(): UpdateCacheRecord | null {
    try {
      if (!fs.existsSync(this.cacheFilePath)) return null;
      const parsed = JSON.parse(fs.readFileSync(this.cacheFilePath, 'utf-8'));
      if (!parsed || typeof parsed !== 'object') return null;
      if (typeof parsed.checkedAt !== 'number' || !Number.isFinite(parsed.checkedAt)) {
        return null;
      }
      return {
        latestVersion:
          typeof parsed.latestVersion === 'string'
            ? normalizeSemver(parsed.latestVersion)
            : null,
        releaseUrl: sanitizeReleaseUrl(parsed.releaseUrl),
        releaseName:
          typeof parsed.releaseName === 'string' ? parsed.releaseName : '',
        publishedAt:
          typeof parsed.publishedAt === 'string' ? parsed.publishedAt : null,
        checkedAt: parsed.checkedAt,
        ok: parsed.ok === true,
      };
    } catch {
      return null;
    }
  }

  private writeCache(record: UpdateCacheRecord): void {
    try {
      atomicWriteFileSync(this.cacheFilePath, JSON.stringify(record, null, 2));
    } catch {}
  }

  private toStatus(
    latestVersion: string | null,
    releaseUrl: string,
    releaseName: string,
    publishedAt: string | null,
    checkedAtMs: number | null,
    source: UpdateStatus['source'],
    enabled = true,
    error?: string,
  ): UpdateStatus {
    const hasUpdate =
      enabled &&
      !!latestVersion &&
      compareSemver(latestVersion, this.currentVersion) > 0;
    return {
      enabled,
      currentVersion: this.currentVersion,
      latestVersion,
      hasUpdate,
      releaseUrl,
      releaseName,
      publishedAt,
      checkedAt: checkedAtMs !== null ? new Date(checkedAtMs).toISOString() : null,
      upgradePrompt: buildUpgradePrompt(hasUpdate ? latestVersion : null),
      source,
      ...(error ? { error } : {}),
    };
  }

  async check(options?: { force?: boolean }): Promise<UpdateStatus> {
    if (this.isDisabled()) {
      return this.toStatus(
        null,
        DEFAULT_RELEASES_PAGE_URL,
        '',
        null,
        null,
        'disabled',
        false,
      );
    }

    const force = options?.force === true;
    const prevCache = this.readCache();
    if (!force && prevCache) {
      const age = Date.now() - prevCache.checkedAt;
      const ttl = prevCache.ok ? SUCCESS_TTL_MS : FAILURE_BACKOFF_MS;
      if (age >= 0 && age < ttl) {
        return this.toStatus(
          prevCache.latestVersion,
          prevCache.releaseUrl,
          prevCache.releaseName,
          prevCache.publishedAt,
          prevCache.checkedAt,
          'cache',
        );
      }
    }

    if (this.inFlight) {
      return this.inFlight;
    }

    const promise = (async (): Promise<UpdateStatus> => {
      const apiUrl = this.resolveApiUrl();
      const checkedAtMs = Date.now();

      try {
        const data: any = await fetchJsonWithOptionalProxy(
          new URL(apiUrl),
          {
            Accept: 'application/vnd.github+json',
            'User-Agent': `antigravity-office-viewer/${this.currentVersion}`,
          },
          FETCH_TIMEOUT_MS,
        );
        const ignored = data?.draft === true || data?.prerelease === true;
        const latestVersion = ignored
          ? null
          : normalizeSemver(String(data?.tag_name || ''));
        const releaseUrl = ignored
          ? DEFAULT_RELEASES_PAGE_URL
          : sanitizeReleaseUrl(data?.html_url);
        const releaseName = ignored
          ? ''
          : String(data?.name || data?.tag_name || '').trim();
        const publishedAt =
          !ignored && typeof data?.published_at === 'string'
            ? data.published_at
            : null;

        this.writeCache({
          latestVersion,
          releaseUrl,
          releaseName,
          publishedAt,
          checkedAt: checkedAtMs,
          ok: true,
        });

        return this.toStatus(
          latestVersion,
          releaseUrl,
          releaseName,
          publishedAt,
          checkedAtMs,
          'network',
        );
      } catch (err: any) {
        const errMsg =
          err?.name === 'AbortError'
            ? '请求超时'
            : err?.message || String(err);
        this.writeCache({
          latestVersion: prevCache?.latestVersion ?? null,
          releaseUrl: prevCache?.releaseUrl || DEFAULT_RELEASES_PAGE_URL,
          releaseName: prevCache?.releaseName || '',
          publishedAt: prevCache?.publishedAt || null,
          checkedAt: checkedAtMs,
          ok: false,
        });
        // Keep surfacing a previously discovered release while offline
        if (prevCache?.latestVersion) {
          return this.toStatus(
            prevCache.latestVersion,
            prevCache.releaseUrl,
            prevCache.releaseName,
            prevCache.publishedAt,
            prevCache.checkedAt,
            'cache',
            true,
            errMsg,
          );
        }
        return this.toStatus(
          null,
          DEFAULT_RELEASES_PAGE_URL,
          '',
          null,
          checkedAtMs,
          'fallback',
          true,
          errMsg,
        );
      }
    })().finally(() => {
      if (this.inFlight === promise) {
        this.inFlight = null;
      }
    });

    this.inFlight = promise;
    return promise;
  }
}
