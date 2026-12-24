import { renderAsync } from 'docx-preview';
import {
  AI_QUICK_PRESETS,
  ContextMenuItem,
  FeatureSettings,
  OutlineItem,
  buildSidecarViewLink,
  extractWordOutlineItems,
  formatCitationText,
  isPointInsideSelection,
  loadFeatureSettings,
  loadReadingProgress,
  mergeServerUiState,
  notifyRemoteState,
  readLocalUiState,
  renderContextMenu,
  saveFeatureSettings,
  saveReadingProgress,
  setRemoteStateSaver,
  submitArtifactComment,
  syncHostTabTitle,
  UiStateKey,
} from './enhancements.js';

interface PdfEngine {
  getDocument: (src: any) => { promise: Promise<any>; destroy?: () => void };
  TextLayer?: any;
}

interface OfficeBootConfig {
  token?: string;
  initialPath?: string;
  initialSheet?: string;
  initialSlide?: number | null;
  pdfEngineSrc?: string;
}

interface ViewerPrefs {
  wordEngine?: WordEngine;
  pptEngine?: PptEngine;
  excelFreezeHeader?: boolean;
  dismissedUpdateVersion?: string;
}

interface UpdateCheckResponse {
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

interface PdfMatchEntry {
  pageNum: number;
  indexInPage: number;
}

declare global {
  interface Window {
    __OFFICE_BOOT__?: OfficeBootConfig;
    __OFFICE_PDF_ENGINE__?: PdfEngine;
    __OFFICE_PDF_ENGINE_SRC__?: string;
    sidecar?: {
      conversationId?: string | null;
      getWorkspaceUris?: () => Promise<string[]>;
      onWorkspaceChange?: (cb: (uris: string[]) => void) => () => void;
      ui?: {
        addArtifactComment?: (payload: Record<string, unknown>) => void;
        setTabTitle?: (title: string | null) => void;
      };
    };
  }
}

const PREFS_STORAGE_KEY = 'office-viewer:prefs';

function loadPrefs(): ViewerPrefs {
  try {
    const raw = window.localStorage.getItem(PREFS_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? (parsed as ViewerPrefs) : {};
  } catch {
    return {};
  }
}

function savePrefs(patch: Partial<ViewerPrefs>): void {
  const merged = { ...loadPrefs(), ...patch };
  try {
    window.localStorage.setItem(PREFS_STORAGE_KEY, JSON.stringify(merged));
  } catch {}
  notifyRemoteState('prefs', { ...merged });
}

function readBootConfig(): OfficeBootConfig {
  if (window.__OFFICE_BOOT__) return window.__OFFICE_BOOT__;
  const el = document.getElementById('office-boot');
  if (el) {
    try {
      const parsed = JSON.parse(el.textContent || '{}') as OfficeBootConfig;
      const attrSrc = el.getAttribute('data-pdf-engine-src') || undefined;
      const cfg: OfficeBootConfig = {
        ...parsed,
        pdfEngineSrc: parsed.pdfEngineSrc || attrSrc,
      };
      window.__OFFICE_BOOT__ = cfg;
      if (cfg.pdfEngineSrc) {
        window.__OFFICE_PDF_ENGINE_SRC__ = cfg.pdfEngineSrc;
      }
      return cfg;
    } catch {}
  }
  return {};
}

let pdfEnginePromise: Promise<PdfEngine> | null = null;
function loadPdfEngine(): Promise<PdfEngine> {
  if (window.__OFFICE_PDF_ENGINE__) {
    return Promise.resolve(window.__OFFICE_PDF_ENGINE__);
  }
  if (pdfEnginePromise) return pdfEnginePromise;
  pdfEnginePromise = new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = withToken(window.__OFFICE_PDF_ENGINE_SRC__ || '/assets/pdf-engine.js');
    script.onload = () => {
      if (window.__OFFICE_PDF_ENGINE__) {
        resolve(window.__OFFICE_PDF_ENGINE__);
      } else {
        pdfEnginePromise = null;
        reject(new Error('PDF 渲染引擎未正确初始化'));
      }
    };
    script.onerror = () => {
      pdfEnginePromise = null;
      reject(new Error('无法加载 PDF 渲染引擎脚本'));
    };
    document.head.appendChild(script);
  });
  return pdfEnginePromise;
}

interface RecentEntry {
  path: string;
  name: string;
  ext: string;
  openedAt: string;
}

interface FolderFileEntry {
  path: string;
  name: string;
  relPath: string;
  ext: string;
  size: number;
  mtimeMs: number;
}

interface FolderScanEntry {
  folder: string;
  folderName: string;
  exists: boolean;
  isWorkspace?: boolean;
  isAuto?: boolean;
  files: FolderFileEntry[];
}

type WordEngine = 'docx' | 'pdf' | 'reading';
type PptEngine = 'slide' | 'pdf' | 'outline';

interface ViewerState {
  token: string;
  currentPath: string | null;
  currentName: string;
  currentExt: string;
  currentKind: 'word' | 'excel' | 'ppt' | null;
  currentMtimeMs: number | null;
  currentSize: number | null;
  uploadedFile: { name: string; base64: string } | null;
  autoWatch: boolean;
  isLoading: boolean;
  workspaceUris: string[];
  folders: FolderScanEntry[];
  recent: RecentEntry[];
  drawerFilter: string;
  wordEngine: WordEngine;
  pptEngine: PptEngine;
  wordZoom: number;
  readingZoom: number;
  wordZoomAuto: boolean;
  wordBuffer: ArrayBuffer | null;
  readingCache: Map<string, { html: string; charCount: number }>;
  excelPayload: any | null;
  excelFilter: string;
  excelFreezeHeader: boolean;
  pptPayload: any | null;
  pptSlideIdx: number;
  pptShowNotes: boolean;
  searchQuery: string;
  domMatches: HTMLElement[];
  pdfMatches: PdfMatchEntry[];
  pptMatchedSlides: number[];
  searchActiveIdx: number;
  pendingActivePath: string | null;
}

const MAX_READING_CACHE_ENTRIES = 8;
const MAX_RENDERED_PDF_CANVASES = 8;

const urlParams = new URLSearchParams(window.location.search);
const boot = readBootConfig();
const initialPrefs = loadPrefs();

const state: ViewerState = {
  token: boot.token || urlParams.get('token') || '',
  currentPath: null,
  currentName: '',
  currentExt: '',
  currentKind: null,
  currentMtimeMs: null,
  currentSize: null,
  uploadedFile: null,
  autoWatch: true,
  isLoading: false,
  workspaceUris: [],
  folders: [],
  recent: [],
  drawerFilter: '',
  wordEngine: initialPrefs.wordEngine || 'docx',
  pptEngine: initialPrefs.pptEngine || 'slide',
  wordZoom: 1,
  readingZoom: 1,
  wordZoomAuto: true,
  wordBuffer: null,
  readingCache: new Map(),
  excelPayload: null,
  excelFilter: '',
  excelFreezeHeader: initialPrefs.excelFreezeHeader !== false,
  pptPayload: null,
  pptSlideIdx: 0,
  pptShowNotes: false,
  searchQuery: '',
  domMatches: [],
  pdfMatches: [],
  pptMatchedSlides: [],
  searchActiveIdx: -1,
  pendingActivePath: null,
};

const nativeFetch = window.fetch.bind(window);
window.fetch = (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
  if (state.token) {
    const rawUrl =
      typeof input === 'string'
        ? input
        : input instanceof URL
          ? input.href
          : '';
    const originPrefix = window.location.origin;
    const isLocalAsset =
      rawUrl.startsWith('/assets/') ||
      (originPrefix && rawUrl.startsWith(`${originPrefix}/assets/`));
    if (isLocalAsset) {
      const authedUrl = withToken(rawUrl);
      const headers = new Headers(init?.headers || {});
      if (!headers.has('X-Sidecar-Token')) {
        headers.set('X-Sidecar-Token', state.token);
      }
      return nativeFetch(authedUrl, { ...init, headers });
    }
  }
  return nativeFetch(input, init);
};

let loadSeq = 0;
let pollTimer: number | null = null;
let pollInFlight = false;
let pollFailCount = 0;
let pollTargetPath: string | null = null;
let lastKnownActivePath: string | null = null;
let lastKnownActiveUpdatedAt: string | null = null;
let hasActiveBaseline = false;
let activePdfDoc: any = null;
let activePdfTask: any = null;
let activePdfPath: string | null = null;
let pdfPageObserver: IntersectionObserver | null = null;
let pdfResizeTimer: number | null = null;
let pptResizeTimer: number | null = null;
let toastTimer: number | null = null;
let featureSettings: FeatureSettings = loadFeatureSettings();
let focusMode = false;
let pendingCommentCtx: {
  selection: string;
  locationLabel?: string;
  sheet?: string;
  slide?: number;
} | null = null;
let selToolbarTimer: number | null = null;
let progressSaveTimer: number | null = null;
let searchDebounceTimer: number | null = null;
let drawerSearchTimer: number | null = null;
const activePdfRenderTasks = new Map<number, any>();
const activePdfTextLayers = new Map<number, any>();
const renderedPdfCanvasPages = new Map<number, HTMLElement>();
const pdfPageTextCache = new Map<number, string>();
const excelActiveMergeTds = new Map<string, HTMLTableCellElement>();

window.addEventListener('error', (ev) => {
  const msg = ev?.message || '页面脚本运行错误';
  const el = document.getElementById('toast');
  if (el) {
    el.textContent = msg;
    el.classList.remove('hidden');
  }
});

const $ = <T extends HTMLElement>(id: string): T =>
  document.getElementById(id) as T;

const elRoot = $('root');
const elStage = $('stage');
const elHomeView = $('home-view');
const elLoadingView = $('loading-view');
const elLoadingText = $('loading-text');
const elErrorView = $('error-view');
const elErrorMsg = $('error-msg');
const elWordView = $('word-view');
const elWordDocxContainer = $('word-docx-container');
const elWordReading = $('word-reading-container');
const elPdfView = $('pdf-view');
const elPdfLoading = $('pdf-loading');
const elPdfLoadingText = $('pdf-loading-text');
const elPdfPages = $('pdf-pages');
const elExcelView = $('excel-view');
const elExcelTable = $('excel-table');
const elExcelTabs = $('excel-tabs');
const elPptView = $('ppt-view');
const elPptSlideMode = $('ppt-slide-mode');
const elPptOutlineMode = $('ppt-outline-mode');
const elPptCanvas = $('ppt-canvas');
const elPptNotesPanel = $('ppt-notes-panel');
const elPptNotesText = $('ppt-notes-text');
const elPptThumbs = $('ppt-thumbs');

const elFileBadge = $('file-badge');
const elExtPill = $('ext-pill');
const elWatchDot = $('watch-dot');
const elWordSeg = $('word-seg');
const elExcelControls = $('excel-controls');
const elPptControls = $('ppt-controls');
const elPptNavControls = $('ppt-nav-controls');
const elSearchToggle = $('btn-search-toggle');
const elBtnOutlineToggle = $('btn-outline-toggle');
const elSearchBar = $('search-bar');
const elSearchInput = $<HTMLInputElement>('doc-search-input');
const elSearchHint = $('search-hint');
const elSearchPrev = $('btn-search-prev');
const elSearchNext = $('btn-search-next');
const elActiveBanner = $('active-banner');
const elActiveBannerText = $('active-banner-text');
const elUpdateBanner = $('update-banner');
const elUpdateBannerText = $('update-banner-text');
const elMoreMenu = $('more-menu');
const elBtnMore = $('btn-more');
const elMenuFocusMode = $('menu-focus-mode');
const elMenuCheckUpdate = $('menu-check-update');
const elToggleCtxMenu = $('toggle-ctx-menu');
const elToggleSelToolbar = $('toggle-sel-toolbar');
const elToggleSyncTitle = $('toggle-sync-title');
const elToggleRememberProgress = $('toggle-remember-progress');
const elOutlineBackdrop = $('outline-backdrop');
const elOutlineDrawer = $('outline-drawer');
const elOutlineTitle = $('outline-title');
const elOutlineBody = $('outline-body');
const elBtnExitFocus = $('btn-exit-focus');
const elSelToolbar = $('sel-toolbar');
const elCtxMenu = $('ctx-menu');
const elCommentBackdrop = $('comment-backdrop');
const elCommentModal = $('comment-modal');
const elCommentLoc = $('comment-modal-loc');
const elCommentQuotePreview = $('comment-quote-preview');
const elCommentInput = $<HTMLTextAreaElement>('comment-input');
const elMenuZoomRow = $('menu-zoom-row');
const elMenuReveal = $('menu-reveal');
const elMenuWatch = $('menu-watch');
const elBtnRefresh = $('btn-refresh');
const elBtnOpenExt = $('btn-open-ext');
const elBtnErrExt = $('btn-err-external');
const elDrawerBackdrop = $('drawer-backdrop');
const elDrawer = $('files-drawer');

function withToken(rawUrl: string): string {
  if (!state.token || /[?&]token=/.test(rawUrl)) return rawUrl;
  const sep = rawUrl.includes('?') ? '&' : '?';
  return `${rawUrl}${sep}token=${encodeURIComponent(state.token)}`;
}

interface ApiFetchOptions extends RequestInit {
  timeoutMs?: number;
  retries?: number;
}

async function fetchWithTimeout(
  url: string,
  init: RequestInit,
  timeoutMs: number,
): Promise<Response> {
  const controller = new AbortController();
  const timer = window.setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await fetch(url, { ...init, signal: controller.signal });
  } finally {
    window.clearTimeout(timer);
  }
}

function isTransientHttpStatus(status: number): boolean {
  return status === 502 || status === 503 || status === 504;
}

async function apiFetch(url: string, options: ApiFetchOptions = {}): Promise<any> {
  const { timeoutMs = 15000, retries, ...fetchInit } = options;
  const method = (fetchInit.method || 'GET').toUpperCase();
  const maxRetries = retries ?? (method === 'GET' ? 2 : 0);
  const headers = new Headers(fetchInit.headers || {});
  if (state.token) headers.set('X-Sidecar-Token', state.token);
  if (fetchInit.body && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }
  const targetUrl = withToken(url);

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      const res = await fetchWithTimeout(
        targetUrl,
        { ...fetchInit, headers },
        timeoutMs,
      );
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        if (attempt < maxRetries && isTransientHttpStatus(res.status)) {
          await new Promise((r) => window.setTimeout(r, 350 * (attempt + 1)));
          continue;
        }
        throw new Error(data?.error || `请求失败 (${res.status})`);
      }
      return data;
    } catch (err: any) {
      if (err?.name === 'AbortError') {
        throw new Error(
          `请求超时 (${Math.round(timeoutMs / 1000)}s)，请点击重试或检查插件状态`,
        );
      }
      if (attempt < maxRetries && err instanceof TypeError) {
        await new Promise((r) => window.setTimeout(r, 350 * (attempt + 1)));
        continue;
      }
      throw err;
    }
  }
  throw new Error('请求失败');
}

async function fetchBinary(
  url: string,
  opts: { timeoutMs?: number; retries?: number } = {},
): Promise<ArrayBuffer> {
  const timeoutMs = opts.timeoutMs ?? 25000;
  const maxRetries = opts.retries ?? 1;
  const headers = new Headers();
  if (state.token) headers.set('X-Sidecar-Token', state.token);
  const targetUrl = withToken(url);

  for (let attempt = 0; attempt <= maxRetries; attempt++) {
    try {
      const res = await fetchWithTimeout(targetUrl, { headers }, timeoutMs);
      if (!res.ok) {
        if (attempt < maxRetries && isTransientHttpStatus(res.status)) {
          await new Promise((r) => window.setTimeout(r, 350 * (attempt + 1)));
          continue;
        }
        const data = await res.json().catch(() => ({}));
        throw new Error(data?.error || `下载文件失败 (${res.status})`);
      }
      return await res.arrayBuffer();
    } catch (err: any) {
      if (err?.name === 'AbortError') {
        throw new Error(`加载文件超时 (${Math.round(timeoutMs / 1000)}s)`);
      }
      if (attempt < maxRetries && err instanceof TypeError) {
        await new Promise((r) => window.setTimeout(r, 350 * (attempt + 1)));
        continue;
      }
      throw err;
    }
  }
  throw new Error('下载文件失败');
}

function showToast(msg: string): void {
  const toast = $('toast');
  if (toastTimer !== null) {
    window.clearTimeout(toastTimer);
    toastTimer = null;
  }
  toast.textContent = msg;
  toast.classList.remove('hidden');
  toastTimer = window.setTimeout(() => {
    toast.classList.add('hidden');
    toastTimer = null;
  }, 2200);
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  if (!text) return false;
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {}
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', 'true');
    ta.style.position = 'fixed';
    ta.style.left = '-9999px';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}

let latestUpdateInfo: UpdateCheckResponse | null = null;
let updateCheckInFlight = false;
let lastUpdateCheckAt = 0;
const UPDATE_RECHECK_INTERVAL_MS = 6 * 60 * 60 * 1000;

function renderUpdateIndicator(info: UpdateCheckResponse, manual: boolean): void {
  latestUpdateInfo = info;
  if (info.hasUpdate && info.latestVersion) {
    elBtnMore.classList.add('has-update');
    elMenuCheckUpdate.textContent = `🔄 发现新版本 v${info.latestVersion}`;
    const dismissed = loadPrefs().dismissedUpdateVersion;
    if (manual && dismissed === info.latestVersion) {
      savePrefs({ dismissedUpdateVersion: undefined });
    }
    if (manual || dismissed !== info.latestVersion) {
      elUpdateBannerText.textContent = `发现新版本 v${info.latestVersion}（当前 v${info.currentVersion}）`;
      elUpdateBannerText.title = info.releaseName || `v${info.latestVersion}`;
      elUpdateBanner.classList.remove('hidden');
    }
    if (manual) {
      showToast(`发现新版本 v${info.latestVersion}`);
    }
    return;
  }

  elBtnMore.classList.remove('has-update');
  elUpdateBanner.classList.add('hidden');
  elMenuCheckUpdate.textContent = `🔄 检查插件更新 (v${info.currentVersion})`;
  if (manual) {
    if (!info.enabled) {
      showToast(`已关闭自动检查更新 (当前 v${info.currentVersion})`);
    } else if (info.error) {
      showToast('检查更新失败（无法连接 GitHub）');
    } else {
      showToast(`当前已是最新版本 (v${info.currentVersion})`);
    }
  }
}

async function runUpdateCheck(manual: boolean): Promise<void> {
  if (updateCheckInFlight) return;
  updateCheckInFlight = true;
  try {
    const url = manual ? '/api/update-check?force=1' : '/api/update-check';
    const res = (await apiFetch(url, {
      timeoutMs: 6000,
      retries: 0,
    })) as UpdateCheckResponse;
    if (res && typeof res.currentVersion === 'string') {
      lastUpdateCheckAt = Date.now();
      renderUpdateIndicator(res, manual);
    }
  } catch {
    if (manual) {
      showToast('检查更新失败，请稍后重试');
    }
  } finally {
    updateCheckInFlight = false;
  }
}

function applyThemeVars(vars: Record<string, string>): void {
  for (const [k, v] of Object.entries(vars)) {
    if (!k.startsWith('--') || typeof v !== 'string') continue;
    document.documentElement.style.setProperty(k, v);
  }
  const bg = vars['--color-background-primary'] || '';
  const m = bg.match(/^#?([0-9a-f]{6})$/i);
  if (m) {
    const hex = m[1];
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    document.documentElement.setAttribute('data-theme', lum < 0.5 ? 'dark' : 'light');
  }
}

function setReadingCacheEntry(
  key: string,
  val: { html: string; charCount: number },
): void {
  if (state.readingCache.has(key)) {
    state.readingCache.delete(key);
  }
  state.readingCache.set(key, val);
  while (state.readingCache.size > MAX_READING_CACHE_ENTRIES) {
    const oldest = state.readingCache.keys().next().value;
    if (oldest !== undefined) state.readingCache.delete(oldest);
    else break;
  }
}

function getReadingCacheEntry(
  key: string,
): { html: string; charCount: number } | undefined {
  const hit = state.readingCache.get(key);
  if (hit) {
    state.readingCache.delete(key);
    state.readingCache.set(key, hit);
  }
  return hit;
}

function sanitizeHtml(dirtyHtml: string): string {
  const parser = new DOMParser();
  const doc = parser.parseFromString(dirtyHtml, 'text/html');
  const blockedTags =
    'script,iframe,object,embed,style,link,meta,base,form,input,button,textarea,select,svg,math,template,noscript,audio,video';
  doc.body.querySelectorAll(blockedTags).forEach((el) => el.remove());

  const urlAttrs = new Set(['href', 'src', 'action', 'poster', 'cite', 'xlink:href']);
  const isSafeUrl = (rawVal: string, attrName: string): boolean => {
    const cleaned = rawVal.replace(/[\u0000-\u0020]+/g, '').toLowerCase();
    if (!cleaned) return false;
    if (
      cleaned.startsWith('http://') ||
      cleaned.startsWith('https://') ||
      cleaned.startsWith('mailto:') ||
      cleaned.startsWith('#') ||
      cleaned.startsWith('/')
    ) {
      return true;
    }
    if (
      attrName === 'src' &&
      /^data:image\/(png|jpeg|jpg|gif|webp|bmp);base64,/i.test(cleaned)
    ) {
      return true;
    }
    return false;
  };

  doc.body.querySelectorAll('*').forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase();
      if (name.startsWith('on') || name === 'srcdoc' || name === 'formaction') {
        el.removeAttribute(attr.name);
        continue;
      }
      if (urlAttrs.has(name) && !isSafeUrl(attr.value, name)) {
        el.removeAttribute(attr.name);
      }
    }
    if (el.tagName === 'A' && el.hasAttribute('href')) {
      el.setAttribute('target', '_blank');
      el.setAttribute('rel', 'noopener noreferrer');
    }
  });

  return doc.body.innerHTML;
}

function arrayBufferToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  let binary = '';
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return btoa(binary);
}

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const binary = atob(b64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

function stripWrappingQuotes(input: string): string {
  let raw = input.trim();
  if (
    (raw.startsWith('"') && raw.endsWith('"')) ||
    (raw.startsWith("'") && raw.endsWith("'"))
  ) {
    raw = raw.slice(1, -1).trim();
  }
  return raw;
}

function isActivePdfMode(): boolean {
  return (
    (state.currentKind === 'word' && state.wordEngine === 'pdf') ||
    (state.currentKind === 'ppt' && state.pptEngine === 'pdf')
  );
}

function hideActiveBanner(): void {
  state.pendingActivePath = null;
  elActiveBanner.classList.add('hidden');
}

function showView(
  view: 'home' | 'loading' | 'error' | 'word' | 'excel' | 'ppt' | 'pdf',
): void {
  elHomeView.classList.toggle('hidden', view !== 'home');
  elLoadingView.classList.toggle('hidden', view !== 'loading');
  elErrorView.classList.toggle('hidden', view !== 'error');
  elWordView.classList.toggle('hidden', view !== 'word');
  elExcelView.classList.toggle('hidden', view !== 'excel');
  elPptView.classList.toggle('hidden', view !== 'ppt');
  elPdfView.classList.toggle('hidden', view !== 'pdf');

  const isDoc =
    view === 'word' || view === 'excel' || view === 'ppt' || view === 'pdf';
  elWordSeg.classList.toggle(
    'hidden',
    !(isDoc && state.currentKind === 'word'),
  );
  elExcelControls.classList.toggle(
    'hidden',
    !(isDoc && state.currentKind === 'excel'),
  );
  elPptControls.classList.toggle(
    'hidden',
    !(isDoc && state.currentKind === 'ppt'),
  );

  const hasPath = Boolean(state.currentPath) && isDoc;
  elBtnRefresh.classList.toggle('hidden', !hasPath);
  elBtnOpenExt.classList.toggle('hidden', !hasPath);
  elWatchDot.classList.toggle('hidden', !hasPath);
  elMenuReveal.classList.toggle('hidden', !hasPath);
  elMenuWatch.classList.toggle('hidden', !hasPath);
  elMenuZoomRow.classList.toggle(
    'hidden',
    !(isDoc && (state.currentKind === 'word' || isActivePdfMode())),
  );
  elSearchToggle.classList.toggle('hidden', !isDoc);
  elBtnOutlineToggle.classList.toggle('hidden', !isDoc);
  elMenuFocusMode.classList.toggle('hidden', !isDoc);

  if (!isDoc) {
    elSearchBar.classList.add('hidden');
    hideContextMenu();
    hideSelectionToolbar();
    toggleOutlineDrawer(false);
  }
  updateSearchNavButtons();
}

function updateSearchNavButtons(): void {
  const isExcel = state.currentKind === 'excel';
  elSearchPrev.classList.toggle('hidden', isExcel);
  elSearchNext.classList.toggle('hidden', isExcel);
}

function updateWatchStatus(): void {
  elWatchDot.classList.toggle('paused', !state.autoWatch);
  elMenuWatch.textContent = state.autoWatch
    ? '● 实时监听：开'
    : '○ 实时监听：关';
}

function updateHeader(name?: string, ext?: string): void {
  if (!name) {
    elFileBadge.textContent = 'Office 预览';
    elFileBadge.title = '';
    elExtPill.classList.add('hidden');
    syncHostTabTitle(null, featureSettings.syncTabTitle);
    return;
  }
  elFileBadge.textContent = name;
  elFileBadge.title = state.currentPath || name;
  syncHostTabTitle(name, featureSettings.syncTabTitle);
  if (ext) {
    elExtPill.textContent = ext.replace('.', '').toUpperCase();
    elExtPill.classList.remove('hidden');
  } else {
    elExtPill.classList.add('hidden');
  }
}

function toggleDrawer(open?: boolean): void {
  elMoreMenu.classList.add('hidden');
  const shouldOpen = open ?? elDrawer.classList.contains('hidden');
  elDrawer.classList.toggle('hidden', !shouldOpen);
  elDrawerBackdrop.classList.toggle('hidden', !shouldOpen);
  if (shouldOpen) {
    void refreshWorkspaceFiles();
    setTimeout(() => ($('drawer-search') as HTMLInputElement).focus(), 50);
  }
}

function returnHome(): void {
  saveCurrentReadingProgress();
  cancelPendingProgressSave();
  loadSeq++;
  destroyPdfViewer();
  hideActiveBanner();
  hideContextMenu();
  hideSelectionToolbar();
  closeCommentModal();
  toggleOutlineDrawer(false);
  if (focusMode) setFocusMode(false);
  elMoreMenu.classList.add('hidden');
  elSearchBar.classList.add('hidden');
  elSearchInput.value = '';
  elSearchHint.textContent = '';
  elWordDocxContainer.innerHTML = '';
  elWordReading.innerHTML = '';
  state.currentPath = null;
  state.currentName = '';
  state.currentExt = '';
  state.currentKind = null;
  state.currentMtimeMs = null;
  state.currentSize = null;
  state.uploadedFile = null;
  state.wordBuffer = null;
  state.excelPayload = null;
  state.pptPayload = null;
  state.searchQuery = '';
  state.domMatches = [];
  state.pdfMatches = [];
  state.pptMatchedSlides = [];
  state.searchActiveIdx = -1;
  state.isLoading = false;
  updateHeader();
  showView('home');
  startPolling(null);
  void refreshWorkspaceFiles();
}

function formatRelativeTime(mtimeMs: number): string {
  const diffSec = Math.max(0, Math.floor((Date.now() - mtimeMs) / 1000));
  if (diffSec < 60) return '刚刚';
  if (diffSec < 3600) return `${Math.floor(diffSec / 60)}分钟前`;
  const d = new Date(mtimeMs);
  const now = new Date();
  if (
    d.getFullYear() === now.getFullYear() &&
    d.getMonth() === now.getMonth() &&
    d.getDate() === now.getDate()
  ) {
    return `今天 ${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  }
  return `${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function renderFolderCollection(targetEl: HTMLElement, filterQuery = ''): void {
  targetEl.innerHTML = '';
  const q = filterQuery.trim().toLowerCase();
  const hasFolders = state.folders && state.folders.length > 0;
  const hasRecent = state.recent && state.recent.length > 0;

  if (!hasFolders && !hasRecent) {
    targetEl.innerHTML =
      '<div class="empty-hint">未检测到项目 Office 文档，点上方「+ 文件夹」固定常用目录或直接拖入文件。</div>';
    return;
  }

  let renderedCount = 0;

  for (const folder of state.folders) {
    const matchedFiles = q
      ? folder.files.filter(
          (f) =>
            f.name.toLowerCase().includes(q) ||
            f.relPath.toLowerCase().includes(q),
        )
      : folder.files;

    if (q && matchedFiles.length === 0) continue;
    renderedCount++;

    const card = document.createElement('div');
    card.className = 'folder-card';

    const head = document.createElement('div');
    head.className = 'folder-card-head';

    const titleWrap = document.createElement('div');
    titleWrap.className = 'folder-card-title';

    const nameRow = document.createElement('div');
    nameRow.className = 'folder-name-row';

    const nameEl = document.createElement('span');
    nameEl.className = 'folder-name';
    nameEl.textContent = `${folder.folderName} (${matchedFiles.length})`;
    nameRow.appendChild(nameEl);

    if (folder.isWorkspace) {
      const wsBadge = document.createElement('span');
      wsBadge.className = 'ws-badge';
      wsBadge.textContent = '当前项目';
      nameRow.appendChild(wsBadge);
    } else if (folder.isAuto) {
      const autoBadge = document.createElement('span');
      autoBadge.className = 'ws-badge';
      autoBadge.textContent = '最近目录';
      nameRow.appendChild(autoBadge);
    }

    const pathEl = document.createElement('div');
    pathEl.className = 'folder-path';
    pathEl.textContent = folder.folder;

    titleWrap.appendChild(nameRow);
    titleWrap.appendChild(pathEl);
    head.appendChild(titleWrap);

    if (!folder.isWorkspace && !folder.isAuto) {
      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'btn btn-sm';
      removeBtn.title = '移除';
      removeBtn.textContent = '×';
      removeBtn.addEventListener('click', () => {
        void apiFetch('/api/remove-folder', {
          method: 'POST',
          body: JSON.stringify({ path: folder.folder }),
        }).then(() => refreshWorkspaceFiles());
      });
      head.appendChild(removeBtn);
    }

    card.appendChild(head);

    const filesWrap = document.createElement('div');
    filesWrap.className = 'folder-files';
    if (!folder.exists) {
      filesWrap.innerHTML = '<div class="empty-hint">目录不存在</div>';
    } else if (matchedFiles.length === 0) {
      filesWrap.innerHTML = '<div class="empty-hint">该目录下暂无 Office 文档</div>';
    } else {
      for (const file of matchedFiles) {
        const row = document.createElement('button');
        row.type = 'button';
        const isCurrent =
          state.currentPath &&
          state.currentPath.toLowerCase() === file.path.toLowerCase();
        row.className = `file-row${isCurrent ? ' active' : ''}`;

        const main = document.createElement('div');
        main.className = 'file-row-main';
        const fName = document.createElement('div');
        fName.className = 'file-row-name';
        fName.textContent = file.name;
        main.appendChild(fName);
        if (file.relPath && file.relPath !== file.name) {
          const fRel = document.createElement('div');
          fRel.className = 'file-row-rel';
          fRel.textContent = file.relPath;
          main.appendChild(fRel);
        }

        const meta = document.createElement('div');
        meta.className = 'file-row-meta';
        const mtimeEl = document.createElement('span');
        mtimeEl.className = 'file-mtime';
        mtimeEl.textContent = formatRelativeTime(file.mtimeMs);
        const pill = document.createElement('span');
        pill.className = 'ext-pill';
        pill.textContent = file.ext.replace('.', '');
        meta.appendChild(mtimeEl);
        meta.appendChild(pill);

        row.appendChild(main);
        row.appendChild(meta);
        row.addEventListener('click', () => {
          toggleDrawer(false);
          void loadLocalFile(file.path);
        });
        filesWrap.appendChild(row);
      }
    }
    card.appendChild(filesWrap);
    targetEl.appendChild(card);
  }

  const matchedRecent = q
    ? state.recent.filter(
        (r) =>
          r.name.toLowerCase().includes(q) || r.path.toLowerCase().includes(q),
      )
    : state.recent;

  if (matchedRecent.length > 0) {
    renderedCount++;
    const recentCard = document.createElement('div');
    recentCard.className = 'folder-card';
    recentCard.innerHTML =
      '<div class="folder-card-head"><div class="folder-card-title"><div class="folder-name">最近打开</div></div></div>';
    const recentWrap = document.createElement('div');
    recentWrap.className = 'folder-files';
    for (const item of matchedRecent.slice(0, 8)) {
      const row = document.createElement('button');
      row.type = 'button';
      row.className = 'file-row';
      row.innerHTML = `<div class="file-row-main"><div class="file-row-name">${escapeHtml(item.name)}</div><div class="file-row-rel">${escapeHtml(item.path)}</div></div><div class="file-row-meta"><span class="ext-pill">${escapeHtml(item.ext.replace('.', ''))}</span></div>`;
      row.addEventListener('click', () => {
        toggleDrawer(false);
        void loadLocalFile(item.path);
      });
      recentWrap.appendChild(row);
    }
    recentCard.appendChild(recentWrap);
    targetEl.appendChild(recentCard);
  }

  if (renderedCount === 0 && q) {
    targetEl.innerHTML = '<div class="empty-hint">没有匹配的文档</div>';
  }
}

async function refreshWorkspaceFiles(): Promise<void> {
  try {
    if (
      state.workspaceUris.length === 0 &&
      window.sidecar?.getWorkspaceUris
    ) {
      const uris = await window.sidecar.getWorkspaceUris().catch(() => []);
      if (Array.isArray(uris) && uris.length > 0) {
        state.workspaceUris = uris;
      }
    }
    const data = await apiFetch('/api/workspace-files', {
      method: 'POST',
      body: JSON.stringify({ workspaceUris: state.workspaceUris }),
    });
    state.folders = data.folders || [];
    state.recent = data.recent || [];
    renderFolderCollection($('drawer-body'), state.drawerFilter);
    renderFolderCollection($('home-files-list'));
  } catch {}
}

const POLL_INTERVAL_MS = 2500;

function stopPolling(): void {
  if (pollTimer !== null) {
    window.clearTimeout(pollTimer);
    pollTimer = null;
  }
}

function scheduleNextPoll(): void {
  stopPolling();
  if (document.hidden) return;
  const delay =
    pollFailCount > 0
      ? Math.min(10000, POLL_INTERVAL_MS * Math.pow(2, pollFailCount - 1))
      : POLL_INTERVAL_MS;
  pollTimer = window.setTimeout(() => {
    pollTimer = null;
    void runPollOnce();
  }, delay);
}

async function runPollOnce(): Promise<void> {
  if (document.hidden || pollInFlight) {
    if (!document.hidden) scheduleNextPoll();
    return;
  }
  pollInFlight = true;
  try {
    const target = pollTargetPath;
    const pollUrl = target
      ? `/api/poll?path=${encodeURIComponent(target)}`
      : '/api/poll';
    const data = await apiFetch(pollUrl, { timeoutMs: 5000, retries: 0 });
    pollFailCount = 0;

    if (
      state.autoWatch &&
      state.currentPath &&
      !state.isLoading &&
      data?.file?.exists &&
      typeof data.file.path === 'string' &&
      data.file.path.toLowerCase() === state.currentPath.toLowerCase()
    ) {
      if (state.currentMtimeMs === null) {
        state.currentMtimeMs = data.file.mtimeMs;
        state.currentSize = data.file.size;
      } else {
        const mtimeChanged = data.file.mtimeMs !== state.currentMtimeMs;
        const sizeChanged =
          state.currentSize !== null && data.file.size !== state.currentSize;
        if (state.currentSize === null) {
          state.currentSize = data.file.size;
        }
        if (mtimeChanged || sizeChanged) {
          state.currentMtimeMs = data.file.mtimeMs;
          state.currentSize = data.file.size;
          void refreshCurrentDocument(true);
          showToast('文档已更新，已自动刷新');
        }
      }
    }

    const active = data?.active;
    if (active?.path) {
      const activeUpdatedAt = String(active.updatedAt || '');
      if (!hasActiveBaseline) {
        lastKnownActivePath = active.path;
        lastKnownActiveUpdatedAt = activeUpdatedAt;
        hasActiveBaseline = true;
      } else if (
        activeUpdatedAt !== lastKnownActiveUpdatedAt ||
        active.path.toLowerCase() !== (lastKnownActivePath || '').toLowerCase()
      ) {
        lastKnownActivePath = active.path;
        lastKnownActiveUpdatedAt = activeUpdatedAt;
        if (state.autoWatch) {
          if (!state.currentPath) {
            void loadLocalFile(active.path);
          } else if (
            active.path.toLowerCase() !== state.currentPath.toLowerCase()
          ) {
            state.pendingActivePath = active.path;
            const labelName =
              active.name || active.path.split(/[/\\]/).pop() || active.path;
            elActiveBannerText.textContent = `AI 刚打开/更新：${labelName}`;
            elActiveBannerText.title = active.path;
            elActiveBanner.classList.remove('hidden');
          }
        }
      }
    }
  } catch {
    pollFailCount = Math.min(pollFailCount + 1, 4);
  } finally {
    pollInFlight = false;
    if (!document.hidden) {
      scheduleNextPoll();
    }
  }
}

function startPolling(filePath: string | null): void {
  pollTargetPath = filePath;
  pollFailCount = 0;
  stopPolling();
  scheduleNextPoll();
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

const SKIP_HIGHLIGHT_TAGS = new Set(['STYLE', 'SCRIPT', 'NOSCRIPT', 'TEXTAREA']);

function highlightTextInElement(
  root: HTMLElement,
  query: string,
  scrollFirst = false,
): HTMLElement[] {
  root.querySelectorAll('mark.doc-hit').forEach((mark) => {
    const parent = mark.parentNode;
    if (parent) {
      parent.replaceChild(document.createTextNode(mark.textContent || ''), mark);
      parent.normalize();
    }
  });
  const q = query.trim();
  if (!q) return [];

  const qLower = q.toLowerCase();
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode(node) {
      let cur = node.parentElement;
      while (cur && cur !== root) {
        if (SKIP_HIGHLIGHT_TAGS.has(cur.tagName)) {
          return NodeFilter.FILTER_REJECT;
        }
        cur = cur.parentElement;
      }
      return NodeFilter.FILTER_ACCEPT;
    },
  });
  const nodes: Text[] = [];
  let node: Node | null;
  while ((node = walker.nextNode())) {
    if (node.nodeValue && node.nodeValue.toLowerCase().includes(qLower)) {
      nodes.push(node as Text);
    }
  }

  const marks: HTMLElement[] = [];
  for (const textNode of nodes) {
    const val = textNode.nodeValue || '';
    const lower = val.toLowerCase();
    const frag = document.createDocumentFragment();
    let idx = 0;
    let pos = lower.indexOf(qLower, idx);
    while (pos !== -1) {
      if (pos > idx) frag.appendChild(document.createTextNode(val.slice(idx, pos)));
      const mark = document.createElement('mark');
      mark.className = 'doc-hit';
      mark.textContent = val.slice(pos, pos + q.length);
      frag.appendChild(mark);
      marks.push(mark);
      idx = pos + q.length;
      pos = lower.indexOf(qLower, idx);
    }
    if (idx < val.length) frag.appendChild(document.createTextNode(val.slice(idx)));
    textNode.parentNode?.replaceChild(frag, textNode);
  }
  if (scrollFirst && marks.length > 0) {
    marks[0].classList.add('doc-hit-active');
    marks[0].scrollIntoView({ behavior: 'smooth', block: 'center' });
  }
  return marks;
}

function focusDomSearchMatch(index: number): void {
  const total = state.domMatches.length;
  if (total === 0) {
    state.searchActiveIdx = -1;
    elSearchHint.textContent = state.searchQuery.trim() ? '0 处' : '';
    return;
  }
  const normalized = ((index % total) + total) % total;
  state.domMatches.forEach((m, i) => {
    m.classList.toggle('doc-hit-active', i === normalized);
  });
  state.searchActiveIdx = normalized;
  const target = state.domMatches[normalized];
  target.scrollIntoView({ behavior: 'smooth', block: 'center' });
  elSearchHint.textContent = `${normalized + 1}/${total}`;
}

function applyActiveZoom(): void {
  if (isActivePdfMode() && activePdfDoc) {
    if (pdfResizeTimer !== null) window.clearTimeout(pdfResizeTimer);
    pdfResizeTimer = window.setTimeout(() => {
      pdfResizeTimer = null;
      void layoutAndRenderPdfPages(elPdfView.scrollTop);
    }, 100);
    $('zoom-label').textContent = `${Math.round(state.wordZoom * 100)}%`;
    return;
  }

  if (state.currentKind === 'word') {
    if (state.wordEngine === 'docx') {
      if (state.wordZoomAuto) {
        const pageEl = elWordDocxContainer.querySelector('section.docx') as HTMLElement | null;
        const availWidth = Math.max(240, elWordView.clientWidth - 28);
        if (pageEl && pageEl.offsetWidth > 0) {
          state.wordZoom = Math.max(
            0.4,
            Math.min(1, availWidth / pageEl.offsetWidth),
          );
        } else {
          state.wordZoom = 1;
        }
      }
      (elWordDocxContainer.style as any).zoom = String(state.wordZoom);
      $('zoom-label').textContent = `${Math.round(state.wordZoom * 100)}%`;
    } else if (state.wordEngine === 'reading') {
      elWordReading.style.fontSize = `${Math.round(14 * state.readingZoom)}px`;
      $('zoom-label').textContent = `${Math.round(state.readingZoom * 100)}%`;
    }
  }
}

function adjustZoom(direction: 'in' | 'out' | 'fit'): void {
  if (isActivePdfMode()) {
    if (direction === 'fit') {
      state.wordZoomAuto = true;
    } else {
      state.wordZoomAuto = false;
      const delta = direction === 'in' ? 0.1 : -0.1;
      state.wordZoom = Math.max(0.4, Math.min(2, +(state.wordZoom + delta).toFixed(2)));
    }
    applyActiveZoom();
    return;
  }
  if (state.currentKind === 'word') {
    if (state.wordEngine === 'reading') {
      if (direction === 'fit') {
        state.readingZoom = 1;
      } else {
        const delta = direction === 'in' ? 0.1 : -0.1;
        state.readingZoom = Math.max(0.7, Math.min(2, +(state.readingZoom + delta).toFixed(2)));
      }
    } else {
      if (direction === 'fit') {
        state.wordZoomAuto = true;
      } else {
        state.wordZoomAuto = false;
        const delta = direction === 'in' ? 0.1 : -0.1;
        state.wordZoom = Math.max(0.4, Math.min(2, +(state.wordZoom + delta).toFixed(2)));
      }
    }
    applyActiveZoom();
  }
}

const stageResizeObserver = new ResizeObserver(() => {
  if (!elWordView.classList.contains('hidden')) {
    if (state.wordEngine === 'docx' && state.wordZoomAuto) {
      applyActiveZoom();
    }
  } else if (!elPdfView.classList.contains('hidden')) {
    if (state.wordZoomAuto && activePdfDoc) {
      applyActiveZoom();
    }
  } else if (!elPptView.classList.contains('hidden')) {
    if (state.pptEngine === 'slide' && state.pptPayload) {
      if (pptResizeTimer !== null) window.clearTimeout(pptResizeTimer);
      pptResizeTimer = window.setTimeout(() => {
        pptResizeTimer = null;
        rescalePptStage();
      }, 40);
    }
  }
});
stageResizeObserver.observe(elStage);

function updateWordEngineButtons(): void {
  $('mode-docx').classList.toggle('active', state.wordEngine === 'docx');
  $('mode-pdf').classList.toggle('active', state.wordEngine === 'pdf');
  $('mode-reading').classList.toggle('active', state.wordEngine === 'reading');

  const canPdf = Boolean(state.currentPath);
  ($('mode-pdf') as HTMLButtonElement).disabled = !canPdf;
  updateSearchNavButtons();
}

function updatePptEngineButtons(): void {
  $('ppt-mode-slide').classList.toggle('active', state.pptEngine === 'slide');
  $('ppt-mode-pdf').classList.toggle('active', state.pptEngine === 'pdf');
  $('ppt-mode-outline').classList.toggle('active', state.pptEngine === 'outline');

  const canPdf = Boolean(state.currentPath);
  ($('ppt-mode-pdf') as HTMLButtonElement).disabled = !canPdf;
  elPptNavControls.classList.toggle('hidden', state.pptEngine !== 'slide');
  updateSearchNavButtons();
}

function cancelPdfTextLayer(pageNum: number): void {
  const tl = activePdfTextLayers.get(pageNum);
  if (tl) {
    try {
      tl.cancel?.();
    } catch {}
    activePdfTextLayers.delete(pageNum);
  }
}

function evictPdfCanvas(pageNum: number, shell: HTMLElement): void {
  const running = activePdfRenderTasks.get(pageNum);
  if (running) {
    try {
      running.cancel?.();
    } catch {}
    activePdfRenderTasks.delete(pageNum);
  }
  cancelPdfTextLayer(pageNum);
  const tlEl = shell.querySelector('.textLayer');
  if (tlEl) tlEl.remove();

  const canvas = shell.querySelector('canvas') as HTMLCanvasElement | null;
  if (canvas) {
    canvas.width = 0;
    canvas.height = 0;
    canvas.remove();
  }
  delete shell.dataset.renderedWidth;
  renderedPdfCanvasPages.delete(pageNum);
}

function evictFarPdfCanvases(anchorPage: number): void {
  if (renderedPdfCanvasPages.size <= MAX_RENDERED_PDF_CANVASES) return;
  const entries = Array.from(renderedPdfCanvasPages.entries()).sort(
    (a, b) => Math.abs(b[0] - anchorPage) - Math.abs(a[0] - anchorPage),
  );
  for (const [pageNum, shell] of entries) {
    if (renderedPdfCanvasPages.size <= MAX_RENDERED_PDF_CANVASES) break;
    if (Math.abs(pageNum - anchorPage) <= 3) continue;
    evictPdfCanvas(pageNum, shell);
  }
}

function destroyPdfViewer(): void {
  if (pdfResizeTimer !== null) {
    window.clearTimeout(pdfResizeTimer);
    pdfResizeTimer = null;
  }
  for (const task of activePdfRenderTasks.values()) {
    try {
      task.cancel?.();
    } catch {}
  }
  activePdfRenderTasks.clear();
  for (const tl of activePdfTextLayers.values()) {
    try {
      tl.cancel?.();
    } catch {}
  }
  activePdfTextLayers.clear();
  renderedPdfCanvasPages.clear();
  pdfPageTextCache.clear();
  activePdfPath = null;

  if (pdfPageObserver) {
    pdfPageObserver.disconnect();
    pdfPageObserver = null;
  }
  if (activePdfDoc) {
    try {
      activePdfDoc.cleanup?.();
      activePdfDoc.destroy?.();
    } catch {}
    activePdfDoc = null;
  }
  if (activePdfTask) {
    try {
      activePdfTask.destroy?.();
    } catch {}
    activePdfTask = null;
  }
  elPdfPages.querySelectorAll('canvas').forEach((c) => {
    (c as HTMLCanvasElement).width = 0;
    (c as HTMLCanvasElement).height = 0;
  });
  elPdfPages.innerHTML = '';
}

function highlightPdfShellMatches(shell: HTMLElement, pageNum: number): void {
  const tlDiv = shell.querySelector('.textLayer') as HTMLElement | null;
  if (!tlDiv) return;
  const q = state.searchQuery.trim();
  const marks = highlightTextInElement(tlDiv, q, false);
  const activeEntry =
    state.searchActiveIdx >= 0 ? state.pdfMatches[state.searchActiveIdx] : undefined;
  if (activeEntry && activeEntry.pageNum === pageNum && marks.length > 0) {
    const idx = Math.min(activeEntry.indexInPage, marks.length - 1);
    marks[idx].classList.add('doc-hit-active');
  }
}

async function renderPdfPageShell(
  pdfDoc: any,
  pageNum: number,
  shell: HTMLElement,
  targetCssWidth: number,
): Promise<void> {
  const rawDpr = window.devicePixelRatio || 1;
  const widthKey = `${Math.round(targetCssWidth)}@${Math.round(rawDpr * 100)}`;
  if (shell.dataset.renderedWidth === widthKey && shell.querySelector('canvas')) {
    return;
  }

  const prevTask = activePdfRenderTasks.get(pageNum);
  if (prevTask) {
    try {
      prevTask.cancel?.();
    } catch {}
    activePdfRenderTasks.delete(pageNum);
  }
  cancelPdfTextLayer(pageNum);

  shell.dataset.renderedWidth = widthKey;

  const page = await pdfDoc.getPage(pageNum);
  if (activePdfDoc !== pdfDoc || shell.dataset.renderedWidth !== widthKey) return;

  const baseVp = page.getViewport({ scale: 1 });
  const cssScale = targetCssWidth / baseVp.width;
  const cssViewport = page.getViewport({ scale: cssScale });
  const cssWidth = Math.round(cssViewport.width);
  const cssHeight = Math.round(cssViewport.height);

  const prevHeight = parseFloat(shell.style.height || '0') || 0;
  if (prevHeight > 0 && Math.abs(prevHeight - cssHeight) > 2) {
    if (shell.offsetTop + prevHeight < elPdfView.scrollTop) {
      elPdfView.scrollTop += cssHeight - prevHeight;
    }
  }
  shell.style.width = `${cssWidth}px`;
  shell.style.height = `${cssHeight}px`;

  // Supersample only when the pane is narrow (>=1800 backing px); at wide/zoomed widths
  // render near native DPR to avoid multi-hundred-MB canvas memory.
  const minWidthScale = cssWidth > 0 ? 1800 / cssWidth : 2;
  let outputScale = Math.max(rawDpr, minWidthScale);
  outputScale = Math.min(outputScale, Math.max(rawDpr, 4));

  const maxDim = Math.max(cssWidth, cssHeight);
  if (maxDim * outputScale > 3840) {
    outputScale = 3840 / maxDim;
  }
  const maxPixels = 10_000_000;
  if (cssWidth * cssHeight * outputScale * outputScale > maxPixels) {
    outputScale = Math.sqrt(maxPixels / (cssWidth * cssHeight));
  }
  outputScale = Math.max(1, outputScale);

  const backingWidth = Math.max(1, Math.round(cssWidth * outputScale));
  const backingHeight = Math.max(1, Math.round(cssHeight * outputScale));

  let canvas = shell.querySelector('canvas') as HTMLCanvasElement | null;
  if (!canvas) {
    canvas = document.createElement('canvas');
    canvas.className = 'pdf-page-canvas';
    shell.prepend(canvas);
  }
  canvas.width = backingWidth;
  canvas.height = backingHeight;

  const ctx = canvas.getContext('2d', { alpha: false });
  if (!ctx) return;
  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, backingWidth, backingHeight);

  const transform = [
    backingWidth / cssViewport.width,
    0,
    0,
    backingHeight / cssViewport.height,
    0,
    0,
  ];
  const renderTask = page.render({
    canvasContext: ctx,
    canvas,
    viewport: cssViewport,
    transform,
    background: '#ffffff',
  });
  activePdfRenderTasks.set(pageNum, renderTask);
  try {
    await renderTask.promise;
    if (activePdfDoc !== pdfDoc || shell.dataset.renderedWidth !== widthKey) {
      return;
    }
    renderedPdfCanvasPages.set(pageNum, shell);
    evictFarPdfCanvases(pageNum);

    const pdfEngine = window.__OFFICE_PDF_ENGINE__;
    if (pdfEngine?.TextLayer) {
      let tlDiv = shell.querySelector('.textLayer') as HTMLElement | null;
      if (tlDiv) tlDiv.remove();
      tlDiv = document.createElement('div');
      tlDiv.className = 'textLayer';
      tlDiv.style.setProperty('--total-scale-factor', String(cssScale));
      tlDiv.style.setProperty('--scale-round-x', '1px');
      tlDiv.style.setProperty('--scale-round-y', '1px');

      const textLayer = new pdfEngine.TextLayer({
        textContentSource: page.streamTextContent(),
        container: tlDiv,
        viewport: cssViewport,
      });
      // Explicit pixel fallback for Electron / Chrome versions without CSS round()
      tlDiv.style.width = `${cssWidth}px`;
      tlDiv.style.height = `${cssHeight}px`;
      shell.appendChild(tlDiv);
      activePdfTextLayers.set(pageNum, textLayer);

      try {
        await textLayer.render();
        if (activePdfDoc === pdfDoc && shell.dataset.renderedWidth === widthKey) {
          if (state.searchQuery.trim()) {
            highlightPdfShellMatches(shell, pageNum);
          }
        }
      } catch {}
      finally {
        if (activePdfTextLayers.get(pageNum) === textLayer) {
          activePdfTextLayers.delete(pageNum);
        }
      }
    }
  } catch (err: any) {
    if (err?.name !== 'RenderingCancelledException') {
      delete shell.dataset.renderedWidth;
    }
  } finally {
    if (activePdfRenderTasks.get(pageNum) === renderTask) {
      activePdfRenderTasks.delete(pageNum);
    }
  }
}

async function layoutAndRenderPdfPages(preserveScrollTop?: number): Promise<void> {
  const pdfDoc = activePdfDoc;
  if (!pdfDoc) return;

  const baseAvail = Math.max(240, elPdfView.clientWidth - 28);
  const firstPage = await pdfDoc.getPage(1);
  if (activePdfDoc !== pdfDoc) return;
  const firstVp = firstPage.getViewport({ scale: 1 });

  if (state.wordZoomAuto) {
    state.wordZoom = Math.max(0.4, Math.min(2, baseAvail / firstVp.width));
    $('zoom-label').textContent = `${Math.round(state.wordZoom * 100)}%`;
  }

  if (pdfPageObserver) {
    pdfPageObserver.disconnect();
    pdfPageObserver = null;
  }

  for (const task of activePdfRenderTasks.values()) {
    try {
      task.cancel?.();
    } catch {}
  }
  activePdfRenderTasks.clear();
  for (const tl of activePdfTextLayers.values()) {
    try {
      tl.cancel?.();
    } catch {}
  }
  activePdfTextLayers.clear();

  let shells = Array.from(elPdfPages.querySelectorAll('.pdf-page-shell')) as HTMLElement[];
  if (shells.length === 0) {
    let ratios: number[] = [];
    if (pdfDoc.numPages <= 40) {
      const pages = await Promise.all(
        Array.from({ length: pdfDoc.numPages }, (_, idx) => pdfDoc.getPage(idx + 1)),
      );
      if (activePdfDoc !== pdfDoc) return;
      ratios = pages.map((p) => {
        const vp = p.getViewport({ scale: 1 });
        return vp.width > 0 ? vp.height / vp.width : firstVp.height / firstVp.width;
      });
    } else {
      const defRatio = firstVp.height / firstVp.width;
      ratios = Array.from({ length: pdfDoc.numPages }, () => defRatio);
    }

    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const shell = document.createElement('div');
      shell.className = 'pdf-page-shell';
      shell.dataset.pageNum = String(i);
      const ratio = ratios[i - 1] || firstVp.height / firstVp.width;
      shell.dataset.aspectRatio = String(ratio);

      const badge = document.createElement('div');
      badge.className = 'pdf-page-badge';
      badge.textContent = `${i} / ${pdfDoc.numPages}`;
      shell.appendChild(badge);
      elPdfPages.appendChild(shell);
      shells.push(shell);
    }
  }

  const targetWidth = Math.max(220, Math.round(firstVp.width * state.wordZoom));
  for (const shell of shells) {
    delete shell.dataset.renderedWidth;
    const ratio = Number(shell.dataset.aspectRatio || firstVp.height / firstVp.width);
    shell.style.width = `${targetWidth}px`;
    shell.style.height = `${Math.round(targetWidth * ratio)}px`;
  }

  if (typeof preserveScrollTop === 'number' && preserveScrollTop > 0) {
    elPdfView.scrollTop = preserveScrollTop;
  }

  pdfPageObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const shell = entry.target as HTMLElement;
        const pNum = Number(shell.dataset.pageNum || 0);
        if (pNum > 0 && activePdfDoc === pdfDoc) {
          void renderPdfPageShell(pdfDoc, pNum, shell, targetWidth);
        }
      }
    },
    { root: elPdfView, rootMargin: '400px 0px' },
  );

  for (const shell of shells) {
    pdfPageObserver.observe(shell);
  }

  // Eagerly render pages near the current (or restored) scroll position
  const scrollTop = elPdfView.scrollTop;
  let firstVisibleIdx = 0;
  for (let i = 0; i < shells.length; i++) {
    if (shells[i].offsetTop + shells[i].offsetHeight >= scrollTop) {
      firstVisibleIdx = i;
      break;
    }
  }
  const endEager = Math.min(shells.length, firstVisibleIdx + 2);
  for (let i = firstVisibleIdx; i < endEager; i++) {
    if (activePdfDoc !== pdfDoc) return;
    await renderPdfPageShell(pdfDoc, i + 1, shells[i], targetWidth);
  }
  if (!elOutlineDrawer.classList.contains('hidden')) {
    void populateOutlineDrawer();
  }
}

async function loadPdfDocument(
  targetPath: string,
  kind: 'word' | 'ppt',
  preserveScrollTop?: number,
  preloadedBuf?: ArrayBuffer,
): Promise<void> {
  const seq = loadSeq;
  showView('pdf');
  if (kind === 'word') {
    updateWordEngineButtons();
    elPdfLoadingText.textContent =
      '正在用本机 Word 生成原版 PDF（首次约 1-2 秒，之后缓存秒开）…';
  } else {
    updatePptEngineButtons();
    elPdfLoadingText.textContent =
      '正在用本机 PowerPoint 生成原版 PDF（首次约 1-3 秒，之后缓存秒开）…';
  }
  elPdfLoading.classList.remove('hidden');
  destroyPdfViewer();

  try {
    const [pdfEngine, buf] = await Promise.all([
      loadPdfEngine(),
      preloadedBuf
        ? Promise.resolve(preloadedBuf)
        : fetchBinary(
            `/api/pdf?path=${encodeURIComponent(targetPath)}&v=${state.currentMtimeMs || Date.now()}`,
            { timeoutMs: 25000, retries: 0 },
          ),
    ]);
    if (
      seq !== loadSeq ||
      state.currentPath !== targetPath ||
      !isActivePdfMode()
    ) {
      return;
    }

    const loadingTask = pdfEngine.getDocument({
      data: new Uint8Array(buf),
      cMapUrl: '/assets/cmaps/',
      cMapPacked: true,
      standardFontDataUrl: '/assets/standard_fonts/',
      isEvalSupported: false,
      httpHeaders: state.token ? { 'X-Sidecar-Token': state.token } : undefined,
    });
    activePdfTask = loadingTask;
    const pdfDoc = await loadingTask.promise;
    if (
      seq !== loadSeq ||
      state.currentPath !== targetPath ||
      !isActivePdfMode()
    ) {
      try {
        loadingTask.destroy?.();
      } catch {}
      return;
    }
    activePdfDoc = pdfDoc;
    activePdfPath = targetPath;
    await layoutAndRenderPdfPages(preserveScrollTop);
    if (state.searchQuery.trim()) {
      void runPdfSearch(state.searchQuery, true);
    }
  } catch (err: any) {
    if (seq === loadSeq && isActivePdfMode()) {
      if (kind === 'word') {
        state.wordEngine = 'docx';
        showToast('原版 PDF 加载失败，已自动切换为极速排版预览');
        await renderWordView();
      } else {
        state.pptEngine = 'slide';
        showToast('PPT 原版 PDF 加载失败，已自动切换为幻灯片预览');
        await renderPptView();
      }
    }
  } finally {
    if (seq === loadSeq) {
      elPdfLoading.classList.add('hidden');
    }
  }
}

async function getPdfPageText(pdfDoc: any, pageNum: number): Promise<string> {
  const cached = pdfPageTextCache.get(pageNum);
  if (cached !== undefined) return cached;
  const page = await pdfDoc.getPage(pageNum);
  const content = await page.getTextContent();
  const joined = (content.items || [])
    .map((it: any) => (typeof it?.str === 'string' ? it.str : ''))
    .join('');
  pdfPageTextCache.set(pageNum, joined);
  return joined;
}

async function runPdfSearch(query: string, preserveIdx = false): Promise<void> {
  const pdfDoc = activePdfDoc;
  state.searchQuery = query;
  if (!pdfDoc || !query.trim()) {
    state.pdfMatches = [];
    state.searchActiveIdx = -1;
    elSearchHint.textContent = '';
    elPdfPages.querySelectorAll('.pdf-page-shell').forEach((shell) => {
      const tlDiv = shell.querySelector('.textLayer') as HTMLElement | null;
      if (tlDiv) highlightTextInElement(tlDiv, '', false);
    });
    return;
  }

  const qLower = query.trim().toLowerCase();
  const docSnapshot = pdfDoc;
  const matches: PdfMatchEntry[] = [];
  for (let p = 1; p <= pdfDoc.numPages; p++) {
    if (activePdfDoc !== docSnapshot) return;
    const text = (await getPdfPageText(pdfDoc, p)).toLowerCase();
    let idx = 0;
    let occ = 0;
    while ((idx = text.indexOf(qLower, idx)) !== -1) {
      matches.push({ pageNum: p, indexInPage: occ });
      occ++;
      idx += qLower.length;
    }
  }
  if (activePdfDoc !== docSnapshot) return;

  state.pdfMatches = matches;
  if (matches.length === 0) {
    state.searchActiveIdx = -1;
    elSearchHint.textContent = '0 处';
    elPdfPages.querySelectorAll('.pdf-page-shell').forEach((shell) => {
      const tlDiv = shell.querySelector('.textLayer') as HTMLElement | null;
      if (tlDiv) highlightTextInElement(tlDiv, '', false);
    });
    return;
  }

  const targetIdx =
    preserveIdx && state.searchActiveIdx >= 0
      ? Math.min(state.searchActiveIdx, matches.length - 1)
      : 0;
  await focusPdfSearchMatch(targetIdx);
}

async function focusPdfSearchMatch(index: number): Promise<void> {
  const pdfDoc = activePdfDoc;
  const total = state.pdfMatches.length;
  if (!pdfDoc || total === 0) return;

  const normalized = ((index % total) + total) % total;
  state.searchActiveIdx = normalized;
  const hit = state.pdfMatches[normalized];
  elSearchHint.textContent = `${normalized + 1}/${total} (P${hit.pageNum})`;

  const shell = elPdfPages.querySelector(
    `.pdf-page-shell[data-page-num="${hit.pageNum}"]`,
  ) as HTMLElement | null;
  if (!shell) return;

  shell.scrollIntoView({ behavior: 'smooth', block: 'center' });
  const targetWidth = parseFloat(shell.style.width || '0') || 600;
  await renderPdfPageShell(pdfDoc, hit.pageNum, shell, targetWidth);
  if (activePdfDoc !== pdfDoc) return;

  elPdfPages.querySelectorAll('.pdf-page-shell').forEach((s) => {
    const p = Number((s as HTMLElement).dataset.pageNum || 0);
    highlightPdfShellMatches(s as HTMLElement, p);
  });

  const activeMark = shell.querySelector(
    '.textLayer mark.doc-hit-active',
  ) as HTMLElement | null;
  activeMark?.scrollIntoView({ behavior: 'smooth', block: 'center' });
}

async function renderWordView(): Promise<void> {
  const seq = loadSeq;
  if (state.wordEngine === 'pdf') {
    if (!state.currentPath) {
      state.wordEngine = 'docx';
    } else {
      await loadPdfDocument(state.currentPath, 'word');
      return;
    }
  }

  destroyPdfViewer();
  showView('word');
  updateWordEngineButtons();

  elWordDocxContainer.parentElement!.classList.toggle(
    'hidden',
    state.wordEngine !== 'docx',
  );
  elWordReading.classList.toggle('hidden', state.wordEngine !== 'reading');

  if (state.wordEngine === 'reading') {
    elWordReading.innerHTML = '';
    if (state.currentPath) {
      const cacheKey = `${state.currentPath}|${state.currentMtimeMs || 0}`;
      let cached = getReadingCacheEntry(cacheKey);
      if (!cached) {
        elWordReading.innerHTML = '<div class="empty-hint">正在提取纯净阅读文本…</div>';
        try {
          const res = await apiFetch(
            `/api/reading?path=${encodeURIComponent(state.currentPath)}`,
          );
          if (seq !== loadSeq || state.wordEngine !== 'reading') return;
          cached = { html: res.html, charCount: res.charCount };
          setReadingCacheEntry(cacheKey, cached);
        } catch (err: any) {
          if (seq === loadSeq) {
            elWordReading.innerHTML = `<div class="empty-hint">${escapeHtml(err?.message || '提取失败')}</div>`;
          }
          return;
        }
      }
      elWordReading.innerHTML = sanitizeHtml(cached.html);
    } else if (state.wordBuffer) {
      const cacheKey = `upload|${state.currentName}|${state.wordBuffer.byteLength}`;
      let cached = getReadingCacheEntry(cacheKey);
      if (!cached) {
        elWordReading.innerHTML = '<div class="empty-hint">正在提取纯净阅读文本…</div>';
        try {
          if (!state.uploadedFile) {
            state.uploadedFile = {
              name: state.currentName || 'upload.docx',
              base64: arrayBufferToBase64(state.wordBuffer),
            };
          }
          const res = await apiFetch('/api/upload', {
            method: 'POST',
            body: JSON.stringify({
              name: state.uploadedFile.name,
              base64: state.uploadedFile.base64,
            }),
          });
          if (seq !== loadSeq || state.wordEngine !== 'reading') return;
          cached = {
            html: res.fallbackHtml || '<p>(文档内容为空)</p>',
            charCount: res.charCount || 0,
          };
          setReadingCacheEntry(cacheKey, cached);
        } catch (err: any) {
          if (seq === loadSeq) {
            elWordReading.innerHTML = `<div class="empty-hint">${escapeHtml(err?.message || '提取失败')}</div>`;
          }
          return;
        }
      }
      elWordReading.innerHTML = sanitizeHtml(cached.html);
    } else {
      elWordReading.innerHTML = '<div class="empty-hint">(没有可提取的纯文本内容)</div>';
    }
    applyActiveZoom();
    if (state.searchQuery.trim()) {
      state.domMatches = highlightTextInElement(elWordReading, state.searchQuery, false);
      focusDomSearchMatch(0);
    }
    if (!elOutlineDrawer.classList.contains('hidden')) {
      void populateOutlineDrawer();
    }
    return;
  }

  if (state.wordEngine === 'docx') {
    if (!state.wordBuffer && state.currentPath) {
      elWordDocxContainer.innerHTML = '<div class="empty-hint">正在加载最新文档内容…</div>';
      try {
        const rawBuf = await fetchBinary(
          `/api/raw?path=${encodeURIComponent(state.currentPath)}`,
        );
        if (seq !== loadSeq || state.wordEngine !== 'docx') return;
        state.wordBuffer = rawBuf;
      } catch (err: any) {
        if (seq === loadSeq) {
          elWordDocxContainer.innerHTML = `<div class="empty-hint">${escapeHtml(err?.message || '加载失败')}</div>`;
        }
        return;
      }
    }

    if (state.wordBuffer) {
      elWordDocxContainer.innerHTML = '';
      try {
        await renderAsync(state.wordBuffer, elWordDocxContainer, undefined, {
          className: 'docx',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          breakPages: true,
          useBase64URL: true,
        });
        if (seq !== loadSeq) return;
        applyActiveZoom();
        if (state.searchQuery.trim()) {
          state.domMatches = highlightTextInElement(
            elWordDocxContainer,
            state.searchQuery,
            false,
          );
          focusDomSearchMatch(0);
        }
        if (!elOutlineDrawer.classList.contains('hidden')) {
          void populateOutlineDrawer();
        }
      } catch {
        if (seq !== loadSeq) return;
        state.wordEngine = 'reading';
        await renderWordView();
      }
    }
  }
}

function colIndexToLetter(index: number): string {
  let col = index + 1;
  let res = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    res = String.fromCharCode(65 + rem) + res;
    col = Math.floor((col - 1) / 26);
  }
  return res;
}

// Single delegated click listener for copying Excel cell values or entire row
elExcelTable.addEventListener('click', (e) => {
  if (window.getSelection()?.toString().trim()) return;
  const rowNumTd = (e.target as HTMLElement | null)?.closest('td.row-num');
  if (rowNumTd && elExcelTable.contains(rowNumTd)) {
    const tr = rowNumTd.parentElement as HTMLTableRowElement | null;
    const rowIdx = Number(tr?.dataset.rowIdx ?? -1);
    const rowData = state.excelPayload?.rows?.[rowIdx];
    if (Array.isArray(rowData)) {
      const line = rowData.join('\t');
      void copyTextToClipboard(line).then((ok) => {
        showToast(ok ? `已复制第 ${rowNumTd.textContent || ''} 行` : '复制失败');
      });
    }
    return;
  }

  const td = (e.target as HTMLElement | null)?.closest('td:not(.row-num)');
  if (!td || !elExcelTable.contains(td)) return;
  const val = td.textContent || '';
  if (val) {
    void copyTextToClipboard(val).then((ok) => {
      showToast(ok ? `已复制: ${val.slice(0, 40)}` : '复制失败');
    });
  }
});

const NUMERIC_CELL_RE = /^-?\d[\d,]*(\.\d+)?%?$/;

function appendExcelRowsToTbody(
  tbody: HTMLElement,
  rows: string[][],
  rowNumbers: number[] | undefined,
  startGlobalRowIdx: number,
  cols: number,
  merges: any[],
  useMerges: boolean,
): void {
  const mergeStart = new Map<string, { colspan: number; rowspan: number; spanId?: string }>();
  const skipCells = new Set<string>();

  if (useMerges) {
    for (const m of merges || []) {
      const spanId = m.spanId ? String(m.spanId) : '';
      const globalStartR = startGlobalRowIdx + m.s.r;
      const globalEndR = startGlobalRowIdx + m.e.r;
      const addedRowSpan = m.e.r - m.s.r + 1;

      if (spanId && excelActiveMergeTds.has(spanId)) {
        const existingTd = excelActiveMergeTds.get(spanId)!;
        existingTd.rowSpan = (existingTd.rowSpan || 1) + addedRowSpan;
        for (let r = globalStartR; r <= globalEndR; r++) {
          for (let c = m.s.c; c <= m.e.c; c++) {
            skipCells.add(`${r}:${c}`);
          }
        }
        continue;
      }

      mergeStart.set(`${globalStartR}:${m.s.c}`, {
        colspan: m.e.c - m.s.c + 1,
        rowspan: addedRowSpan,
        spanId,
      });
      for (let r = globalStartR; r <= globalEndR; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r !== globalStartR || c !== m.s.c) {
            skipCells.add(`${r}:${c}`);
          }
        }
      }
    }
  }

  for (let localR = 0; localR < rows.length; localR++) {
    const globalR = startGlobalRowIdx + localR;
    const rowData: string[] = rows[localR];
    const tr = document.createElement('tr');
    tr.dataset.rowIdx = String(globalR);

    const rowNum = document.createElement('td');
    rowNum.className = 'row-num';
    rowNum.title = '点击复制整行';
    const displayNum =
      Array.isArray(rowNumbers) && typeof rowNumbers[localR] === 'number'
        ? rowNumbers[localR]
        : globalR + 1;
    tr.dataset.displayRow = String(displayNum);
    rowNum.textContent = String(displayNum);
    tr.appendChild(rowNum);

    for (let c = 0; c < cols; c++) {
      const key = `${globalR}:${c}`;
      if (useMerges && skipCells.has(key)) continue;
      const td = document.createElement('td');
      td.dataset.colIdx = String(c);
      const val = rowData[c] ?? '';
      td.textContent = val;
      td.title = val;
      if (val && NUMERIC_CELL_RE.test(val.trim())) {
        td.classList.add('num-cell');
      }
      if (useMerges) {
        const merge = mergeStart.get(key);
        if (merge) {
          if (merge.colspan > 1) td.colSpan = merge.colspan;
          if (merge.rowspan > 1) td.rowSpan = merge.rowspan;
          if (merge.spanId) {
            excelActiveMergeTds.set(merge.spanId, td);
          }
        }
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
}

function updateExcelStatsAndMore(): void {
  const p = state.excelPayload;
  if (!p) return;
  const loadedCount = p.rows.length;
  const totalForPagination = p.filtered ? p.matchedRows ?? loadedCount : p.totalRows;
  const loadedEnd = (p.offset || 0) + loadedCount;

  if (p.filtered) {
    $('excel-stats').textContent = `${p.activeSheet || ''} · 匹配 ${totalForPagination} 行 (显示 ${loadedCount})`;
    if (elSearchBar && !elSearchBar.classList.contains('hidden')) {
      elSearchHint.textContent = `${totalForPagination} 行`;
    }
  } else {
    $('excel-stats').textContent = `${p.activeSheet || ''} · ${loadedCount}/${p.totalRows}`;
    if (elSearchBar && !elSearchBar.classList.contains('hidden')) {
      elSearchHint.textContent = '';
    }
  }

  $('btn-excel-more').classList.toggle('hidden', loadedEnd >= totalForPagination);
  elExcelTable.classList.toggle(
    'freeze-header',
    state.excelFreezeHeader && !p.filtered,
  );
  $('btn-excel-freeze').classList.toggle('active', state.excelFreezeHeader);
}

function renderExcelPayload(payload: any): void {
  state.excelPayload = {
    ...payload,
    rows: payload.rows || [],
    rowNumbers: payload.rowNumbers || undefined,
  };
  excelActiveMergeTds.clear();
  showView('excel');

  const useMerges = !payload.filtered;
  const cols = Math.max(1, payload.totalCols || 0);

  elExcelTable.innerHTML = '';
  const thead = document.createElement('thead');
  const headRow = document.createElement('tr');
  const corner = document.createElement('th');
  corner.className = 'corner';
  corner.textContent = '#';
  headRow.appendChild(corner);

  for (let c = 0; c < cols; c++) {
    const th = document.createElement('th');
    th.dataset.colIdx = String(c);
    th.textContent = colIndexToLetter(c);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  elExcelTable.appendChild(thead);

  const tbody = document.createElement('tbody');
  appendExcelRowsToTbody(
    tbody,
    state.excelPayload.rows,
    state.excelPayload.rowNumbers,
    0,
    cols,
    payload.merges || [],
    useMerges,
  );
  elExcelTable.appendChild(tbody);

  updateExcelStatsAndMore();
  if (
    featureSettings.rememberProgress &&
    state.currentPath &&
    !payload.filtered &&
    payload.activeSheet
  ) {
    saveReadingProgress(state.currentPath, { excelSheet: payload.activeSheet });
  }
  if (!elOutlineDrawer.classList.contains('hidden')) {
    void populateOutlineDrawer();
  }

  elExcelTabs.innerHTML = '';
  for (const name of payload.sheetNames || []) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `sheet-tab${name === payload.activeSheet ? ' active' : ''}`;
    btn.textContent = name;
    btn.addEventListener('click', () => {
      state.excelFilter = '';
      elSearchInput.value = '';
      elSearchHint.textContent = '';
      if (state.currentPath) {
        void loadLocalFile(state.currentPath, name);
      } else if (state.uploadedFile) {
        void loadUploadedExcelSheet(name, 0, false);
      }
    });
    elExcelTabs.appendChild(btn);
  }
}

async function fetchFilteredExcelPage(q: string): Promise<void> {
  if (!state.excelPayload) return;
  const sheet = state.excelPayload.activeSheet;
  const seq = ++loadSeq;
  try {
    let data: any;
    if (state.currentPath) {
      const query = new URLSearchParams({
        path: state.currentPath,
        offset: '0',
        limit: '300',
      });
      if (sheet) query.set('sheet', sheet);
      if (q.trim()) query.set('q', q.trim());
      data = await apiFetch(`/api/load?${query.toString()}`);
    } else if (state.uploadedFile) {
      data = await apiFetch('/api/upload', {
        method: 'POST',
        body: JSON.stringify({
          name: state.uploadedFile.name,
          base64: state.uploadedFile.base64,
          sheet,
          offset: 0,
          limit: 300,
          q: q.trim() || undefined,
        }),
      });
    } else {
      return;
    }
    if (seq !== loadSeq) return;
    renderExcelPayload(data);
  } catch (err: any) {
    if (seq === loadSeq) showToast(err?.message || '筛选工作表失败');
  }
}

async function loadMoreExcelRows(): Promise<void> {
  const prev = state.excelPayload;
  if (!prev || state.isLoading) return;
  const nextOffset = (prev.offset || 0) + prev.rows.length;
  const maxTotal = prev.filtered ? prev.matchedRows ?? prev.rows.length : prev.totalRows;
  if (nextOffset >= maxTotal) return;

  const btnMore = $('btn-excel-more') as HTMLButtonElement;
  btnMore.disabled = true;
  try {
    let nextData: any;
    if (state.currentPath) {
      const query = new URLSearchParams({
        path: state.currentPath,
        offset: String(nextOffset),
        limit: '300',
      });
      if (prev.activeSheet) query.set('sheet', prev.activeSheet);
      if (state.excelFilter.trim()) query.set('q', state.excelFilter.trim());
      nextData = await apiFetch(`/api/load?${query.toString()}`);
    } else if (state.uploadedFile) {
      nextData = await apiFetch('/api/upload', {
        method: 'POST',
        body: JSON.stringify({
          name: state.uploadedFile.name,
          base64: state.uploadedFile.base64,
          sheet: prev.activeSheet,
          offset: nextOffset,
          limit: 300,
          q: state.excelFilter.trim() || undefined,
        }),
      });
    } else {
      return;
    }

    if (
      state.excelPayload !== prev ||
      nextData.activeSheet !== prev.activeSheet
    ) {
      return;
    }

    const rowBase = prev.rows.length;
    const newRows: string[][] = nextData.rows || [];
    const mergedRows = [...prev.rows, ...newRows];
    const mergedRowNumbers =
      Array.isArray(prev.rowNumbers) || Array.isArray(nextData.rowNumbers)
        ? [...(prev.rowNumbers || []), ...(nextData.rowNumbers || [])]
        : undefined;

    const cols = Math.max(prev.totalCols || 0, nextData.totalCols || 0);
    const tbody = elExcelTable.querySelector('tbody');
    if (tbody) {
      appendExcelRowsToTbody(
        tbody,
        newRows,
        nextData.rowNumbers,
        rowBase,
        cols,
        nextData.merges || [],
        !prev.filtered,
      );
    }

    state.excelPayload = {
      ...prev,
      totalRows: nextData.totalRows,
      matchedRows: nextData.matchedRows ?? prev.matchedRows,
      totalCols: cols,
      rows: mergedRows,
      rowNumbers: mergedRowNumbers,
    };
    updateExcelStatsAndMore();
  } catch (err: any) {
    showToast(err?.message || '加载更多行失败');
  } finally {
    btnMore.disabled = false;
  }
}

async function loadUploadedExcelSheet(
  sheetName: string,
  offset = 0,
  preserveFilter = false,
): Promise<void> {
  if (!state.uploadedFile) return;
  const seq = ++loadSeq;
  state.isLoading = true;
  if (!preserveFilter) {
    state.excelFilter = '';
    elSearchInput.value = '';
    elSearchHint.textContent = '';
  }
  try {
    const data = await apiFetch('/api/upload', {
      method: 'POST',
      body: JSON.stringify({
        name: state.uploadedFile.name,
        base64: state.uploadedFile.base64,
        sheet: sheetName,
        offset,
        limit: 300,
        q: preserveFilter ? state.excelFilter.trim() || undefined : undefined,
      }),
    });
    if (seq !== loadSeq) return;
    renderExcelPayload(data);
  } catch (err: any) {
    if (seq === loadSeq) {
      showToast(err?.message || '切换工作表失败');
    }
  } finally {
    if (seq === loadSeq) state.isLoading = false;
  }
}

function rescalePptStage(): void {
  const payload = state.pptPayload;
  if (!payload) return;
  const wrap = elPptCanvas.parentElement;
  const availW = Math.max(200, wrap?.clientWidth || elPptView.clientWidth - 20);
  const availH = Math.max(120, wrap?.clientHeight || elPptView.clientHeight - 70);
  const ratio = payload.aspectRatio || 16 / 9;

  let dispW = availW;
  let dispH = dispW / ratio;
  if (dispH > availH) {
    dispH = availH;
    dispW = dispH * ratio;
  }

  elPptCanvas.style.width = `${Math.round(dispW)}px`;
  elPptCanvas.style.height = `${Math.round(dispH)}px`;

  const stageEl = elPptCanvas.querySelector('.ppt-stage') as HTMLElement | null;
  if (stageEl) {
    const logicalW = payload.slideWidthPx || 960;
    stageEl.style.transform = `scale(${dispW / logicalW})`;
  }
}

function renderCurrentSlide(): void {
  const payload = state.pptPayload;
  if (!payload || !payload.slides || payload.slides.length === 0) return;

  const isOutline = state.pptEngine === 'outline';
  const total = payload.slides.length;
  state.pptSlideIdx = Math.max(0, Math.min(state.pptSlideIdx, total - 1));
  const slide = payload.slides[state.pptSlideIdx];

  $('ppt-counter').textContent = `${slide.index}/${total}`;
  $('btn-ppt-notes').classList.toggle('active', state.pptShowNotes);
  elPptSlideMode.classList.toggle('hidden', isOutline);
  elPptOutlineMode.classList.toggle('hidden', !isOutline);
  updatePptEngineButtons();

  elPptCanvas.innerHTML = '';
  const logicalW = payload.slideWidthPx || 960;
  const logicalH =
    payload.slideHeightPx || Math.round(logicalW / (payload.aspectRatio || 16 / 9));

  const resolveMediaUri = (id?: string, legacyUri?: string): string | undefined =>
    (id && payload.media?.[id]) || legacyUri;

  const stageEl = document.createElement('div');
  stageEl.className = 'ppt-stage';
  stageEl.style.width = `${logicalW}px`;
  stageEl.style.height = `${logicalH}px`;
  if (slide.bgColor) {
    stageEl.style.backgroundColor = slide.bgColor;
  }
  const bgUri = resolveMediaUri(slide.bgImageId, slide.bgImageDataUri);
  if (bgUri) {
    stageEl.style.backgroundImage = `url("${bgUri}")`;
  }

  for (const el of slide.elements) {
    const box = document.createElement('div');
    box.style.left = `${el.x}%`;
    box.style.top = `${el.y}%`;
    box.style.width = `${el.w}%`;
    box.style.height = `${el.h}%`;

    if (el.type === 'shape') {
      box.className = 'ppt-el ppt-el-shape';
      if (el.prstGeom === 'line') {
        const strokeW = Math.max(1, el.strokeWidthPx || 1);
        const strokeClr = el.strokeColor || '#94a3b8';
        const borderStyle =
          el.strokeDash === 'dash' || el.strokeDash === 'lgDash'
            ? 'dashed'
            : el.strokeDash === 'dot'
              ? 'dotted'
              : 'solid';
        if (el.h < 0.35) {
          box.style.top = `calc(${el.y}% - ${strokeW / 2}px)`;
          box.style.height = '0px';
          box.style.borderTop = `${strokeW}px ${borderStyle} ${strokeClr}`;
        } else if (el.w < 0.35) {
          box.style.left = `calc(${el.x}% - ${strokeW / 2}px)`;
          box.style.width = '0px';
          box.style.borderLeft = `${strokeW}px ${borderStyle} ${strokeClr}`;
        } else {
          const x1 = el.flipH ? '100' : '0';
          const y1 = el.flipV ? '100' : '0';
          const x2 = el.flipH ? '0' : '100';
          const y2 = el.flipV ? '0' : '100';
          const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
          svg.setAttribute('viewBox', '0 0 100 100');
          svg.setAttribute('preserveAspectRatio', 'none');
          svg.style.width = '100%';
          svg.style.height = '100%';
          svg.style.display = 'block';
          svg.style.overflow = 'visible';
          const line = document.createElementNS('http://www.w3.org/2000/svg', 'line');
          line.setAttribute('x1', x1);
          line.setAttribute('y1', y1);
          line.setAttribute('x2', x2);
          line.setAttribute('y2', y2);
          line.setAttribute('stroke', strokeClr);
          line.setAttribute('stroke-width', String(strokeW));
          line.setAttribute('vector-effect', 'non-scaling-stroke');
          svg.appendChild(line);
          box.appendChild(svg);
        }
      } else {
        if (el.fillColor) box.style.backgroundColor = el.fillColor;
        if (el.strokeColor) {
          const borderStyle =
            el.strokeDash === 'dash' || el.strokeDash === 'lgDash' ? 'dashed' : 'solid';
          box.style.border = `${Math.max(1, el.strokeWidthPx || 1)}px ${borderStyle} ${el.strokeColor}`;
        }
        if (el.prstGeom === 'roundRect') box.style.borderRadius = '8px';
        else if (el.prstGeom === 'ellipse') box.style.borderRadius = '50%';
      }
    } else if (el.type === 'image') {
      const imgUri = resolveMediaUri(el.imageId, el.dataUri);
      if (!imgUri) continue;
      box.className = 'ppt-el ppt-el-img';
      const img = document.createElement('img');
      img.src = imgUri;
      img.style.width = '100%';
      img.style.height = '100%';
      img.style.objectFit = 'fill';
      img.style.display = 'block';
      box.appendChild(img);
    } else if (el.type === 'table') {
      box.className = 'ppt-el ppt-el-table';
      const table = document.createElement('table');
      if (Array.isArray(el.colWidthsPct) && el.colWidthsPct.length > 0) {
        const colgroup = document.createElement('colgroup');
        for (const pct of el.colWidthsPct) {
          const col = document.createElement('col');
          col.style.width = `${pct}%`;
          colgroup.appendChild(col);
        }
        table.appendChild(colgroup);
      }
      el.rows.forEach((row: string[], rIdx: number) => {
        const tr = document.createElement('tr');
        row.forEach((cell: string, cIdx: number) => {
          const cellEl = document.createElement(rIdx === 0 ? 'th' : 'td');
          cellEl.textContent = cell;
          cellEl.style.whiteSpace = 'pre-wrap';
          const cs = el.cellStyles?.[rIdx]?.[cIdx];
          if (cs) {
            if (cs.bg) cellEl.style.backgroundColor = cs.bg;
            if (cs.color) cellEl.style.color = cs.color;
            if (cs.bold) cellEl.style.fontWeight = '700';
            if (cs.italic) cellEl.style.fontStyle = 'italic';
            if (cs.fontSizePt) cellEl.style.fontSize = `${cs.fontSizePt}pt`;
            if (cs.align === 'ctr') cellEl.style.textAlign = 'center';
            else if (cs.align === 'r') cellEl.style.textAlign = 'right';
            else if (cs.align === 'l') cellEl.style.textAlign = 'left';
            if (cs.borderColor) cellEl.style.borderColor = cs.borderColor;
          }
          tr.appendChild(cellEl);
        });
        table.appendChild(tr);
      });
      box.appendChild(table);
    } else if (el.type === 'text') {
      box.className = `ppt-el ppt-el-text${el.isTitle ? ' ppt-el-title' : ''}`;
      if (el.fillColor) box.style.backgroundColor = el.fillColor;
      if (el.strokeColor) {
        box.style.border = `${Math.max(1, el.strokeWidthPx || 1)}px solid ${el.strokeColor}`;
      }
      if (el.prstGeom === 'roundRect') box.style.borderRadius = '8px';
      else if (el.prstGeom === 'ellipse') box.style.borderRadius = '50%';

      if (el.insetsPx) {
        box.style.padding = `${el.insetsPx.top}px ${el.insetsPx.right}px ${el.insetsPx.bottom}px ${el.insetsPx.left}px`;
      }
      if (el.valign === 'ctr') box.style.justifyContent = 'center';
      else if (el.valign === 'b') box.style.justifyContent = 'flex-end';
      else box.style.justifyContent = 'flex-start';

      for (const p of el.paragraphs) {
        const pEl = document.createElement('div');
        if (p.align === 'ctr') pEl.style.textAlign = 'center';
        else if (p.align === 'r') pEl.style.textAlign = 'right';
        else if (p.align === 'just') pEl.style.textAlign = 'justify';
        if (p.spaceBeforePt) pEl.style.marginTop = `${p.spaceBeforePt}pt`;
        if (p.spaceAfterPt) pEl.style.marginBottom = `${p.spaceAfterPt}pt`;
        if (p.lineSpacingPt) pEl.style.lineHeight = `${p.lineSpacingPt}pt`;
        else if (p.lineSpacingPct) pEl.style.lineHeight = String(p.lineSpacingPct);
        if (p.marginLeftPx) pEl.style.paddingLeft = `${p.marginLeftPx}px`;
        if (p.indentPx) pEl.style.textIndent = `${p.indentPx}px`;

        if (p.bullet) {
          const bulletSpan = document.createElement('span');
          bulletSpan.textContent = `${p.bullet} `;
          const firstRun = p.runs.find((r: any) => r.text !== '\n');
          if (firstRun?.color) bulletSpan.style.color = firstRun.color;
          const pt = firstRun?.fontSizePt || (el.isTitle ? 24 : 14);
          bulletSpan.style.fontSize = `${pt}pt`;
          pEl.appendChild(bulletSpan);
        }

        for (const run of p.runs) {
          if (run.text === '\n') {
            pEl.appendChild(document.createElement('br'));
            continue;
          }
          const span = document.createElement('span');
          span.textContent = run.text;
          if (run.bold === true) span.style.fontWeight = '700';
          else if (run.bold === false) span.style.fontWeight = '400';
          if (run.italic) span.style.fontStyle = 'italic';
          if (run.underline) span.style.textDecoration = 'underline';
          if (run.color) span.style.color = run.color;
          const basePt = run.fontSizePt || (el.isTitle ? 24 : 14);
          if (run.baseline) {
            span.style.fontSize = `${+(basePt * 0.68).toFixed(2)}pt`;
            span.style.verticalAlign = run.baseline > 0 ? 'super' : 'sub';
            span.style.lineHeight = '0';
          } else {
            span.style.fontSize = `${basePt}pt`;
          }
          pEl.appendChild(span);
        }
        box.appendChild(pEl);
      }
    }
    stageEl.appendChild(box);
  }

  elPptCanvas.appendChild(stageEl);
  rescalePptStage();
  requestAnimationFrame(() => rescalePptStage());

  elPptNotesText.textContent = slide.notes || '(本页无演讲者备注)';
  elPptNotesPanel.classList.toggle('hidden', !state.pptShowNotes);

  elPptThumbs.querySelectorAll('.ppt-thumb').forEach((btn, idx) => {
    btn.classList.toggle('active', idx === state.pptSlideIdx);
  });

  if (state.currentPath && state.currentKind === 'ppt' && featureSettings.rememberProgress) {
    saveReadingProgress(state.currentPath, { pptSlideIdx: state.pptSlideIdx });
  }
  if (!elOutlineDrawer.classList.contains('hidden')) {
    void populateOutlineDrawer();
  }

  if (!isOutline && state.searchQuery.trim()) {
    highlightTextInElement(stageEl, state.searchQuery, false);
    if (state.pptShowNotes) {
      highlightTextInElement(elPptNotesText, state.searchQuery, false);
    }
  }
}

function renderPptPayload(payload: any, initialSlide?: number | null): void {
  state.pptPayload = payload;
  if (typeof initialSlide === 'number' && initialSlide > 0) {
    state.pptSlideIdx = initialSlide - 1;
  } else if (state.pptSlideIdx >= (payload.slides?.length || 0)) {
    state.pptSlideIdx = 0;
  }

  elPptThumbs.innerHTML = '';
  elPptOutlineMode.innerHTML = '';
  for (let i = 0; i < (payload.slides || []).length; i++) {
    const slide = payload.slides[i];
    const thumb = document.createElement('button');
    thumb.type = 'button';
    thumb.className = 'ppt-thumb';
    thumb.textContent = `${slide.index}. ${slide.title}`;
    thumb.addEventListener('click', () => {
      state.pptSlideIdx = i;
      renderCurrentSlide();
    });
    elPptThumbs.appendChild(thumb);

    const card = document.createElement('div');
    card.className = 'ppt-outline-card';
    card.innerHTML = `<h3>${slide.index}. ${escapeHtml(slide.title)}</h3><pre>${escapeHtml(slide.plainText || '(空白页)')}</pre>`;
    elPptOutlineMode.appendChild(card);
  }

  showView('ppt');
  renderCurrentSlide();
}

async function renderPptView(): Promise<void> {
  const seq = loadSeq;
  if (state.pptEngine === 'pdf') {
    if (!state.currentPath) {
      state.pptEngine = 'slide';
    } else {
      await loadPdfDocument(state.currentPath, 'ppt');
      return;
    }
  }

  destroyPdfViewer();
  if (!state.pptPayload && state.currentPath) {
    elLoadingText.textContent = `正在解析幻灯片…`;
    showView('loading');
    try {
      const data = await apiFetch(
        `/api/load?path=${encodeURIComponent(state.currentPath)}`,
      );
      if (seq !== loadSeq) return;
      renderPptPayload(data);
    } catch (err: any) {
      if (seq === loadSeq) {
        elErrorMsg.textContent = err?.message || String(err);
        elBtnErrExt.classList.toggle('hidden', !state.currentPath);
        showView('error');
      }
      return;
    }
  } else if (state.pptPayload) {
    showView('ppt');
    renderCurrentSlide();
  }

  if (state.pptEngine === 'outline' && state.searchQuery.trim()) {
    state.domMatches = highlightTextInElement(elPptOutlineMode, state.searchQuery, false);
    focusDomSearchMatch(0);
  } else if (state.pptEngine === 'slide' && state.searchQuery.trim()) {
    applyPptSlideSearch(state.searchQuery);
  }
}

function applyPptSlideSearch(query: string): void {
  const q = query.trim().toLowerCase();
  const slides = state.pptPayload?.slides || [];
  if (!q || slides.length === 0) {
    state.pptMatchedSlides = [];
    state.searchActiveIdx = -1;
    elSearchHint.textContent = '';
    renderCurrentSlide();
    return;
  }
  const hits: number[] = [];
  for (let i = 0; i < slides.length; i++) {
    const s = slides[i];
    const hay = `${s.title || ''}\n${s.plainText || ''}\n${s.notes || ''}`.toLowerCase();
    if (hay.includes(q)) hits.push(i);
  }
  state.pptMatchedSlides = hits;
  if (hits.length === 0) {
    state.searchActiveIdx = -1;
    elSearchHint.textContent = '0 页';
    renderCurrentSlide();
    return;
  }
  state.searchActiveIdx = 0;
  state.pptSlideIdx = hits[0];
  renderCurrentSlide();
  elSearchHint.textContent = `1/${hits.length} (第${hits[0] + 1}页)`;
}

function focusPptSlideMatch(index: number): void {
  const total = state.pptMatchedSlides.length;
  if (total === 0) return;
  const normalized = ((index % total) + total) % total;
  state.searchActiveIdx = normalized;
  state.pptSlideIdx = state.pptMatchedSlides[normalized];
  renderCurrentSlide();
  elSearchHint.textContent = `${normalized + 1}/${total} (第${state.pptSlideIdx + 1}页)`;
}

async function loadLocalFile(
  filePath: string,
  sheet?: string,
  offset = 0,
  initialSlide?: number | null,
  options?: { preserveScroll?: boolean; silent?: boolean },
): Promise<void> {
  const cleanedPath = stripWrappingQuotes(filePath);
  if (!cleanedPath) return;

  const seq = ++loadSeq;
  const sameFile =
    state.currentPath &&
    state.currentPath.toLowerCase() === cleanedPath.toLowerCase();
  if (!sameFile && state.currentPath) {
    saveCurrentReadingProgress();
    cancelPendingProgressSave();
  }
  const savedProgress =
    !sameFile && !options?.preserveScroll && featureSettings.rememberProgress
      ? loadReadingProgress(cleanedPath)
      : null;
  const effectiveSheet = sheet || savedProgress?.excelSheet;
  const effectiveSlide =
    initialSlide ??
    (typeof savedProgress?.pptSlideIdx === 'number'
      ? savedProgress.pptSlideIdx + 1
      : null);
  const wordScrollTop = options?.preserveScroll ? elWordView.scrollTop : 0;
  const excelScrollWrap = $('excel-grid-wrap');
  const excelScrollTop = options?.preserveScroll ? excelScrollWrap.scrollTop : 0;
  const pdfScrollTop = options?.preserveScroll
    ? elPdfView.scrollTop
    : savedProgress?.pdfScrollTop;

  state.uploadedFile = null;
  hideActiveBanner();
  hideContextMenu();
  hideSelectionToolbar();

  if (!sameFile) {
    closeCommentModal();
    destroyPdfViewer();
    const latestPrefs = loadPrefs();
    state.wordEngine = latestPrefs.wordEngine || 'docx';
    state.pptEngine = latestPrefs.pptEngine || 'slide';
    state.excelFreezeHeader = latestPrefs.excelFreezeHeader !== false;
    state.wordZoomAuto = true;
    state.wordBuffer = null;
    state.pptPayload = null;
    state.pptSlideIdx = 0;
    state.excelFilter = '';
    state.searchQuery = '';
    state.domMatches = [];
    state.pdfMatches = [];
    state.pptMatchedSlides = [];
    state.searchActiveIdx = -1;
    elWordDocxContainer.innerHTML = '';
    elWordReading.innerHTML = '';
    elSearchInput.value = '';
    elSearchHint.textContent = '';
  }

  state.currentPath = cleanedPath;
  state.isLoading = true;
  if (!options?.silent) {
    elLoadingText.textContent = `正在打开 ${cleanedPath.split(/[/\\]/).pop() || '文档'}…`;
    showView('loading');
  }

  try {
    const extMatch = cleanedPath.match(/(\.[^./\\]+)$/);
    const extLower = extMatch ? extMatch[1].toLowerCase() : '';
    const isLikelyWord = extLower === '.docx' || extLower === '.doc';
    const isPptPdfPreferred = extLower === '.pptx' && state.pptEngine === 'pdf';

    if (isLikelyWord) {
      const encoded = encodeURIComponent(cleanedPath);
      const wantPdf = state.wordEngine === 'pdf';
      const shouldPreloadRaw =
        state.wordEngine === 'docx' || (wantPdf && extLower === '.docx');
      const [meta, rawBuf] = await Promise.all([
        apiFetch(`/api/meta?path=${encoded}${wantPdf ? '&prewarm=1' : ''}`),
        shouldPreloadRaw ? fetchBinary(`/api/raw?path=${encoded}`) : Promise.resolve(null),
      ]);
      if (seq !== loadSeq) return;

      state.currentPath = meta.path;
      state.currentName = meta.name;
      state.currentExt = meta.ext;
      state.currentKind = 'word';
      state.currentMtimeMs = meta.mtimeMs;
      state.currentSize = typeof meta.size === 'number' ? meta.size : null;
      if (hasActiveBaseline) {
        lastKnownActivePath = meta.path;
      }
      if (rawBuf) state.wordBuffer = rawBuf;
      else if (sameFile && options?.preserveScroll) state.wordBuffer = null;

      updateHeader(meta.name, meta.ext);
      updateWatchStatus();
      if (wantPdf) {
        if (meta.pdfCached) {
          await loadPdfDocument(
            meta.path,
            'word',
            typeof pdfScrollTop === 'number' && pdfScrollTop > 0
              ? pdfScrollTop
              : undefined,
          );
        } else if (meta.ext === '.docx' && rawBuf) {
          state.wordEngine = 'docx';
          await renderWordView();
          if (seq !== loadSeq) return;
          showToast('已先以极速排版打开，正在后台生成原版 PDF…');
          void fetchBinary(
            `/api/pdf?path=${encoded}&v=${meta.mtimeMs || Date.now()}`,
            { timeoutMs: 25000, retries: 0 },
          )
            .then(async (pdfBuf) => {
              if (
                seq !== loadSeq ||
                state.currentPath !== meta.path ||
                state.wordEngine !== 'docx'
              ) {
                return;
              }
              state.wordEngine = 'pdf';
              await loadPdfDocument(
                meta.path,
                'word',
                typeof savedProgress?.pdfScrollTop === 'number' &&
                  savedProgress.pdfScrollTop > 0 &&
                  elWordView.scrollTop === 0
                  ? savedProgress.pdfScrollTop
                  : undefined,
                pdfBuf,
              );
            })
            .catch(() => {
              if (seq === loadSeq && state.currentPath === meta.path) {
                showToast('原版 PDF 转换失败，已保持极速排版预览');
              }
            });
        } else {
          await loadPdfDocument(
            meta.path,
            'word',
            typeof pdfScrollTop === 'number' && pdfScrollTop > 0
              ? pdfScrollTop
              : undefined,
          );
        }
      } else {
        await renderWordView();
      }
    } else if (isPptPdfPreferred) {
      const meta = await apiFetch(
        `/api/meta?path=${encodeURIComponent(cleanedPath)}`,
      );
      if (seq !== loadSeq) return;
      state.currentPath = meta.path;
      state.currentName = meta.name;
      state.currentExt = meta.ext;
      state.currentKind = 'ppt';
      state.currentMtimeMs = meta.mtimeMs;
      state.currentSize = typeof meta.size === 'number' ? meta.size : null;
      if (hasActiveBaseline) {
        lastKnownActivePath = meta.path;
      }
      state.pptPayload = null;
      updateHeader(meta.name, meta.ext);
      updateWatchStatus();
      if (meta.pdfCached) {
        await loadPdfDocument(
          meta.path,
          'ppt',
          typeof pdfScrollTop === 'number' && pdfScrollTop > 0
            ? pdfScrollTop
            : undefined,
        );
      } else {
        const data = await apiFetch(
          `/api/load?path=${encodeURIComponent(meta.path)}`,
        );
        if (seq !== loadSeq) return;
        state.pptEngine = 'slide';
        renderPptPayload(data, effectiveSlide);
        await renderPptView();
        if (seq !== loadSeq) return;
        showToast('已先以幻灯片模式打开，正在后台生成原版 PDF…');
        void fetchBinary(
          `/api/pdf?path=${encodeURIComponent(meta.path)}&v=${meta.mtimeMs || Date.now()}`,
          { timeoutMs: 25000, retries: 0 },
        )
          .then(async (pdfBuf) => {
            if (
              seq !== loadSeq ||
              state.currentPath !== meta.path ||
              state.pptEngine !== 'slide'
            ) {
              return;
            }
            state.pptEngine = 'pdf';
            await loadPdfDocument(
              meta.path,
              'ppt',
              typeof savedProgress?.pdfScrollTop === 'number' &&
                savedProgress.pdfScrollTop > 0
                ? savedProgress.pdfScrollTop
                : undefined,
              pdfBuf,
            );
          })
          .catch(() => {
            if (seq === loadSeq && state.currentPath === meta.path) {
              showToast('PPT 原版 PDF 转换失败，已保持幻灯片预览');
            }
          });
      }
    } else {
      const query = new URLSearchParams({
        path: cleanedPath,
        offset: String(offset),
        limit: '300',
      });
      if (effectiveSheet) query.set('sheet', effectiveSheet);
      if (state.excelFilter.trim()) query.set('q', state.excelFilter.trim());
      const data = await apiFetch(`/api/load?${query.toString()}`);
      if (seq !== loadSeq) return;

      state.currentPath = data.path;
      state.currentName = data.name;
      state.currentExt = data.ext;
      state.currentKind = data.kind;
      state.currentMtimeMs = typeof data.mtimeMs === 'number' ? data.mtimeMs : null;
      state.currentSize = typeof data.size === 'number' ? data.size : null;
      if (hasActiveBaseline) {
        lastKnownActivePath = data.path;
      }
      if (Array.isArray(data.recent)) state.recent = data.recent;

      updateHeader(data.name, data.ext);
      updateWatchStatus();
      if (data.kind === 'word') {
        if (data.base64) {
          state.wordBuffer = base64ToArrayBuffer(data.base64);
        } else {
          state.wordBuffer = null;
          state.wordEngine = 'reading';
        }
        if (data.fallbackHtml && state.currentPath) {
          setReadingCacheEntry(
            `${state.currentPath}|${state.currentMtimeMs || 0}`,
            { html: data.fallbackHtml, charCount: data.charCount || 0 },
          );
        }
        await renderWordView();
      } else if (data.kind === 'excel') {
        destroyPdfViewer();
        renderExcelPayload(data);
      } else if (data.kind === 'ppt') {
        destroyPdfViewer();
        renderPptPayload(data, effectiveSlide);
        await renderPptView();
      } else {
        throw new Error(`无法识别的文档类型: ${String(data.kind || 'unknown')}`);
      }
    }

    if (seq !== loadSeq) return;

    if (!options?.silent) {
      startPolling(state.currentPath);
    }
    if (options?.preserveScroll) {
      requestAnimationFrame(() => {
        elWordView.scrollTop = wordScrollTop;
        excelScrollWrap.scrollTop = excelScrollTop;
      });
    } else if (savedProgress) {
      requestAnimationFrame(() => {
        if (
          state.currentKind === 'word' &&
          !isActivePdfMode() &&
          typeof savedProgress.wordScrollTop === 'number' &&
          savedProgress.wordScrollTop > 0
        ) {
          elWordView.scrollTop = savedProgress.wordScrollTop;
        } else if (
          state.currentKind === 'excel' &&
          typeof savedProgress.excelScrollTop === 'number' &&
          savedProgress.excelScrollTop > 0
        ) {
          excelScrollWrap.scrollTop = savedProgress.excelScrollTop;
        }
      });
    }
    if (!elOutlineDrawer.classList.contains('hidden')) {
      void populateOutlineDrawer();
    }
  } catch (err: any) {
    if (seq === loadSeq && !options?.silent) {
      elErrorMsg.textContent = err?.message || String(err);
      elBtnErrExt.classList.toggle('hidden', !state.currentPath);
      showView('error');
    }
  } finally {
    if (seq === loadSeq) {
      state.isLoading = false;
    }
  }
}

async function refreshCurrentDocument(silent = false): Promise<void> {
  if (!state.currentPath || state.isLoading) return;
  if (isActivePdfMode()) {
    const savedScroll = elPdfView.scrollTop;
    state.wordBuffer = null;
    state.pptPayload = null;
    const prefix = `${state.currentPath}|`;
    for (const key of Array.from(state.readingCache.keys())) {
      if (key.startsWith(prefix)) state.readingCache.delete(key);
    }
    state.currentMtimeMs = Date.now();
    await loadPdfDocument(
      state.currentPath,
      state.currentKind === 'ppt' ? 'ppt' : 'word',
      savedScroll,
    );
    if (!silent) showToast('已刷新原版 PDF');
    return;
  }
  const sheet =
    state.currentKind === 'excel' ? state.excelPayload?.activeSheet : undefined;
  const slide = state.currentKind === 'ppt' ? state.pptSlideIdx + 1 : null;
  await loadLocalFile(state.currentPath, sheet, 0, slide, {
    preserveScroll: true,
    silent,
  });
  if (!silent) showToast('已刷新');
}

async function handleUploadedFile(file: File): Promise<void> {
  saveCurrentReadingProgress();
  cancelPendingProgressSave();
  const seq = ++loadSeq;
  destroyPdfViewer();
  hideActiveBanner();
  hideContextMenu();
  hideSelectionToolbar();
  closeCommentModal();
  elLoadingText.textContent = `正在读取 ${file.name}…`;
  showView('loading');
  elWordDocxContainer.innerHTML = '';
  elWordReading.innerHTML = '';
  state.currentPath = null;
  state.currentName = file.name;
  state.currentExt = `.${file.name.split('.').pop()?.toLowerCase() || ''}`;
  state.wordEngine = 'docx';
  state.pptEngine = 'slide';
  state.wordZoomAuto = true;
  state.wordBuffer = null;
  state.uploadedFile = null;
  state.pptPayload = null;
  state.excelFilter = '';
  state.searchQuery = '';
  state.domMatches = [];
  state.pdfMatches = [];
  state.pptMatchedSlides = [];
  state.searchActiveIdx = -1;
  elSearchInput.value = '';
  elSearchHint.textContent = '';
  state.isLoading = true;

  try {
    const buf = await file.arrayBuffer();
    if (seq !== loadSeq) return;

    if (state.currentExt === '.docx') {
      state.currentKind = 'word';
      state.wordBuffer = buf;
      updateHeader(file.name, state.currentExt);
      await renderWordView();
      return;
    }

    const base64 = arrayBufferToBase64(buf);
    const data = await apiFetch('/api/upload', {
      method: 'POST',
      body: JSON.stringify({ name: file.name, base64 }),
    });
    if (seq !== loadSeq) return;

    state.currentKind = data.kind;
    updateHeader(data.name, data.ext);
    if (data.kind === 'word') {
      if (data.base64) {
        state.wordBuffer = base64ToArrayBuffer(data.base64);
      } else {
        state.wordEngine = 'reading';
      }
      if (data.fallbackHtml) {
        setReadingCacheEntry(
          `upload|${file.name}|${buf.byteLength}`,
          { html: data.fallbackHtml, charCount: data.charCount || 0 },
        );
      }
      await renderWordView();
    } else if (data.kind === 'excel') {
      state.uploadedFile = { name: file.name, base64 };
      renderExcelPayload(data);
    } else if (data.kind === 'ppt') {
      renderPptPayload(data);
      await renderPptView();
    }
  } catch (err: any) {
    if (seq === loadSeq) {
      elErrorMsg.textContent = err?.message || String(err);
      elBtnErrExt.classList.add('hidden');
      showView('error');
    }
  } finally {
    if (seq === loadSeq) {
      state.isLoading = false;
    }
  }
}

async function triggerNativeBrowse(): Promise<void> {
  elMoreMenu.classList.add('hidden');
  try {
    const res = await apiFetch('/api/browse-file', { method: 'POST', body: '{}' });
    if (!res.cancelled && res.path) {
      toggleDrawer(false);
      await loadLocalFile(res.path);
    }
  } catch (err: any) {
    showToast(err?.message || '打开文件选择框失败');
  }
}

async function triggerAddFolder(): Promise<void> {
  try {
    const res = await apiFetch('/api/add-folder', { method: 'POST', body: '{}' });
    if (!res.cancelled) {
      await refreshWorkspaceFiles();
      showToast('已固定项目文件夹');
    }
  } catch (err: any) {
    showToast(err?.message || '添加文件夹失败');
  }
}

// Host theme & workspace messages (strictly validate sender window)
window.addEventListener('message', (event) => {
  if (event.source !== window.parent && event.source !== window) return;
  const msg = event.data;
  if (!msg || typeof msg !== 'object') return;
  if (msg.type === 'theme-change' && msg.payload?.cssVariables) {
    applyThemeVars(msg.payload.cssVariables);
  } else if (msg.type === 'workspace-change') {
    const uris = Array.isArray(msg.payload?.workspaceUris)
      ? msg.payload.workspaceUris
      : [];
    state.workspaceUris = uris;
    if (!elDrawer.classList.contains('hidden') || !elHomeView.classList.contains('hidden')) {
      void refreshWorkspaceFiles();
    }
  }
});

if (window.sidecar?.onWorkspaceChange) {
  window.sidecar.onWorkspaceChange((uris) => {
    state.workspaceUris = uris;
    if (!elDrawer.classList.contains('hidden') || !elHomeView.classList.contains('hidden')) {
      void refreshWorkspaceFiles();
    }
  });
}

// Wire topbar & drawer events
$('btn-switcher').addEventListener('click', () => toggleDrawer());
$('btn-drawer-close').addEventListener('click', () => toggleDrawer(false));
elDrawerBackdrop.addEventListener('click', () => toggleDrawer(false));
$('btn-drawer-browse').addEventListener('click', () => void triggerNativeBrowse());
$('btn-drawer-add').addEventListener('click', () => void triggerAddFolder());
$('btn-drawer-refresh').addEventListener('click', () => void refreshWorkspaceFiles());
$('drawer-search').addEventListener('input', (e) => {
  const val = (e.target as HTMLInputElement).value;
  if (drawerSearchTimer !== null) window.clearTimeout(drawerSearchTimer);
  drawerSearchTimer = window.setTimeout(() => {
    drawerSearchTimer = null;
    state.drawerFilter = val;
    renderFolderCollection($('drawer-body'), state.drawerFilter);
  }, 100);
});

$('btn-more').addEventListener('click', (e) => {
  e.stopPropagation();
  elMoreMenu.classList.toggle('hidden');
});
document.addEventListener('click', (e) => {
  if (!elMoreMenu.contains(e.target as Node) && e.target !== $('btn-more')) {
    elMoreMenu.classList.add('hidden');
  }
});

async function triggerOpenExternal(action: 'open' | 'reveal'): Promise<void> {
  if (!state.currentPath) {
    showToast('临时上传文件不支持外部打开/定位');
    return;
  }
  try {
    await apiFetch('/api/open-external', {
      method: 'POST',
      body: JSON.stringify({ path: state.currentPath, action }),
    });
    showToast(
      action === 'reveal' ? '已在资源管理器中定位' : '正在用系统默认软件打开…',
    );
  } catch (err: any) {
    showToast(
      err?.message || (action === 'reveal' ? '定位文件失败' : '外部打开失败'),
    );
  }
}

$('menu-browse').addEventListener('click', () => void triggerNativeBrowse());
$('menu-reveal').addEventListener('click', () => {
  elMoreMenu.classList.add('hidden');
  void triggerOpenExternal('reveal');
});
$('menu-watch').addEventListener('click', () => {
  state.autoWatch = !state.autoWatch;
  updateWatchStatus();
  showToast(state.autoWatch ? '已开启实时监听' : '已暂停实时监听');
});
$('menu-home').addEventListener('click', () => returnHome());

elBtnRefresh.addEventListener('click', () => void refreshCurrentDocument(false));
elBtnOpenExt.addEventListener('click', () => void triggerOpenExternal('open'));

// Active-file switch banner
$('btn-active-switch').addEventListener('click', () => {
  const target = state.pendingActivePath;
  hideActiveBanner();
  if (target) {
    void loadLocalFile(target);
  }
});
$('btn-active-dismiss').addEventListener('click', () => {
  hideActiveBanner();
});

// Plugin update reminder controls
$('btn-update-copy').addEventListener('click', () => {
  const prompt = latestUpdateInfo?.upgradePrompt || '';
  void copyTextToClipboard(prompt).then((ok) => {
    showToast(
      ok
        ? '已复制升级指令，发送给 Antigravity 即可自动覆盖升级'
        : '复制失败，请手动复制或点击「查看更新」',
    );
  });
});

$('btn-update-open').addEventListener('click', () => {
  const targetUrl =
    latestUpdateInfo?.releaseUrl ||
    'https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/latest';
  void apiFetch('/api/open-release', {
    method: 'POST',
    body: JSON.stringify({ url: targetUrl }),
    timeoutMs: 8000,
    retries: 0,
  })
    .then(() => {
      showToast('已在浏览器中打开更新页面');
    })
    .catch(() => {
      window.open(targetUrl, '_blank', 'noopener,noreferrer');
    });
});

$('btn-update-dismiss').addEventListener('click', () => {
  elUpdateBanner.classList.add('hidden');
  if (latestUpdateInfo?.latestVersion) {
    savePrefs({ dismissedUpdateVersion: latestUpdateInfo.latestVersion });
  }
});

elMenuCheckUpdate.addEventListener('click', () => {
  elMoreMenu.classList.add('hidden');
  showToast('正在检查更新…');
  void runUpdateCheck(true);
});

function executeSearchQuery(q: string): void {
  state.searchQuery = q;
  if (state.currentKind === 'excel') {
    state.excelFilter = q;
    void fetchFilteredExcelPage(q);
    return;
  }
  if (isActivePdfMode()) {
    void runPdfSearch(q);
    return;
  }
  if (state.currentKind === 'word') {
    const target =
      state.wordEngine === 'reading' ? elWordReading : elWordDocxContainer;
    state.domMatches = highlightTextInElement(target, q, false);
    focusDomSearchMatch(0);
    return;
  }
  if (state.currentKind === 'ppt') {
    if (state.pptEngine === 'outline') {
      state.domMatches = highlightTextInElement(elPptOutlineMode, q, false);
      focusDomSearchMatch(0);
    } else {
      applyPptSlideSearch(q);
    }
  }
}

function stepSearchMatch(delta: number): void {
  if (isActivePdfMode()) {
    if (state.pdfMatches.length > 0) {
      void focusPdfSearchMatch(state.searchActiveIdx + delta);
    }
    return;
  }
  if (state.currentKind === 'ppt' && state.pptEngine === 'slide') {
    focusPptSlideMatch(state.searchActiveIdx + delta);
    return;
  }
  focusDomSearchMatch(state.searchActiveIdx + delta);
}

function openSearchBar(): void {
  if (!state.currentKind) return;
  elSearchBar.classList.remove('hidden');
  updateSearchNavButtons();
  elSearchInput.focus();
  elSearchInput.select();
}

function closeSearchBar(): void {
  if (searchDebounceTimer !== null) {
    window.clearTimeout(searchDebounceTimer);
    searchDebounceTimer = null;
  }
  elSearchBar.classList.add('hidden');
  elSearchInput.value = '';
  elSearchHint.textContent = '';
  state.searchQuery = '';
  state.domMatches = [];
  state.pdfMatches = [];
  state.pptMatchedSlides = [];
  state.searchActiveIdx = -1;

  if (state.currentKind === 'excel') {
    const hadFilter = state.excelFilter.trim().length > 0;
    state.excelFilter = '';
    if (hadFilter) void fetchFilteredExcelPage('');
  } else if (isActivePdfMode()) {
    void runPdfSearch('');
  } else if (state.currentKind === 'word') {
    highlightTextInElement(
      state.wordEngine === 'reading' ? elWordReading : elWordDocxContainer,
      '',
    );
  } else if (state.currentKind === 'ppt') {
    highlightTextInElement(elPptOutlineMode, '');
    renderCurrentSlide();
  }
}

// Floating search bar
elSearchToggle.addEventListener('click', () => {
  if (elSearchBar.classList.contains('hidden')) {
    openSearchBar();
  } else {
    closeSearchBar();
  }
});
$('btn-search-close').addEventListener('click', () => closeSearchBar());
elSearchPrev.addEventListener('click', () => stepSearchMatch(-1));
elSearchNext.addEventListener('click', () => stepSearchMatch(1));

elSearchInput.addEventListener('input', (e) => {
  const q = (e.target as HTMLInputElement).value;
  if (searchDebounceTimer !== null) window.clearTimeout(searchDebounceTimer);
  const delay = state.currentKind === 'excel' ? 250 : 160;
  searchDebounceTimer = window.setTimeout(() => {
    searchDebounceTimer = null;
    executeSearchQuery(q);
  }, delay);
});

elSearchInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') {
    e.preventDefault();
    if (searchDebounceTimer !== null) {
      window.clearTimeout(searchDebounceTimer);
      searchDebounceTimer = null;
      executeSearchQuery(elSearchInput.value);
      return;
    }
    stepSearchMatch(e.shiftKey ? -1 : 1);
  }
});

// Home controls
$('btn-home-browse').addEventListener('click', () => void triggerNativeBrowse());
$('btn-home-switcher').addEventListener('click', () => toggleDrawer(true));
$('btn-home-upload').addEventListener('click', () => $('file-input').click());
$('btn-home-add-folder').addEventListener('click', () => void triggerAddFolder());
$('file-input').addEventListener('change', (e) => {
  const input = e.target as HTMLInputElement;
  const file = input.files?.[0];
  input.value = '';
  if (file) void handleUploadedFile(file);
});
$('path-form').addEventListener('submit', (e) => {
  e.preventDefault();
  const val = ($('path-input') as HTMLInputElement).value.trim();
  if (val) void loadLocalFile(val);
});

const dropzone = $('dropzone');
['dragenter', 'dragover'].forEach((ev) => {
  document.addEventListener(ev, (e) => {
    e.preventDefault();
    dropzone.classList.add('drag-over');
  });
});
['dragleave', 'drop'].forEach((ev) => {
  document.addEventListener(ev, (e) => {
    e.preventDefault();
    dropzone.classList.remove('drag-over');
  });
});
document.addEventListener('drop', (e) => {
  const file = e.dataTransfer?.files?.[0];
  if (file) void handleUploadedFile(file);
});

$('btn-err-retry').addEventListener('click', () => {
  if (state.currentPath) {
    void loadLocalFile(state.currentPath);
  } else {
    void bootstrap();
  }
});
elBtnErrExt.addEventListener('click', () => void triggerOpenExternal('open'));
$('btn-err-home').addEventListener('click', () => returnHome());

// Word modes & zoom
$('mode-docx').addEventListener('click', () => {
  state.wordEngine = 'docx';
  savePrefs({ wordEngine: 'docx' });
  void renderWordView();
});
$('mode-pdf').addEventListener('click', () => {
  state.wordEngine = 'pdf';
  savePrefs({ wordEngine: 'pdf' });
  void renderWordView();
});
$('mode-reading').addEventListener('click', () => {
  state.wordEngine = 'reading';
  savePrefs({ wordEngine: 'reading' });
  void renderWordView();
});

$('btn-zoom-out').addEventListener('click', () => adjustZoom('out'));
$('btn-zoom-fit').addEventListener('click', () => adjustZoom('fit'));
$('btn-zoom-in').addEventListener('click', () => adjustZoom('in'));

// Ctrl + Wheel zoom in Word & PDF modes
elStage.addEventListener(
  'wheel',
  (e) => {
    if (!e.ctrlKey) return;
    if (state.currentKind !== 'word' && !isActivePdfMode()) return;
    e.preventDefault();
    adjustZoom(e.deltaY < 0 ? 'in' : 'out');
  },
  { passive: false },
);

// Excel controls
$('btn-excel-more').addEventListener('click', () => {
  void loadMoreExcelRows();
});
$('btn-excel-freeze').addEventListener('click', () => {
  state.excelFreezeHeader = !state.excelFreezeHeader;
  savePrefs({ excelFreezeHeader: state.excelFreezeHeader });
  updateExcelStatsAndMore();
});
$('btn-excel-copy-md').addEventListener('click', () => {
  const rows: string[][] = state.excelPayload?.rows || [];
  if (rows.length === 0) {
    showToast('当前工作表没有可复制数据');
    return;
  }
  const maxRows = Math.min(rows.length, 500);
  const cols = Math.max(1, state.excelPayload?.totalCols || rows[0].length || 1);
  const fmt = (r: string[]) =>
    `| ${Array.from({ length: cols }, (_, c) =>
      String(r[c] ?? '')
        .replace(/\|/g, '\\|')
        .replace(/\r?\n/g, ' '),
    ).join(' | ')} |`;
  const lines: string[] = [
    fmt(rows[0]),
    `| ${Array.from({ length: cols }, () => '---').join(' | ')} |`,
  ];
  for (let i = 1; i < maxRows; i++) {
    lines.push(fmt(rows[i]));
  }
  void navigator.clipboard?.writeText(lines.join('\n')).catch(() => {});
  showToast(
    rows.length > 500
      ? `已复制前 500 行 Markdown 表格`
      : `已复制 ${maxRows} 行 Markdown 表格`,
  );
});

// PPT controls
$('ppt-mode-slide').addEventListener('click', () => {
  state.pptEngine = 'slide';
  savePrefs({ pptEngine: 'slide' });
  void renderPptView();
});
$('ppt-mode-pdf').addEventListener('click', () => {
  state.pptEngine = 'pdf';
  savePrefs({ pptEngine: 'pdf' });
  void renderPptView();
});
$('ppt-mode-outline').addEventListener('click', () => {
  state.pptEngine = 'outline';
  savePrefs({ pptEngine: 'outline' });
  void renderPptView();
});
$('btn-ppt-prev').addEventListener('click', () => {
  state.pptSlideIdx--;
  renderCurrentSlide();
});
$('btn-ppt-next').addEventListener('click', () => {
  state.pptSlideIdx++;
  renderCurrentSlide();
});
$('btn-ppt-notes').addEventListener('click', () => {
  state.pptShowNotes = !state.pptShowNotes;
  renderCurrentSlide();
});

// Global keyboard shortcuts (Ctrl+F, Ctrl+Zoom, Alt+Z Focus Mode, Esc, Left/Right PPT nav)
document.addEventListener('keydown', (e) => {
  if (e.defaultPrevented) return;

  if (e.key === 'Escape') {
    if (!elCtxMenu.classList.contains('hidden')) {
      hideContextMenu();
      return;
    }
    if (!elCommentModal.classList.contains('hidden')) {
      closeCommentModal();
      return;
    }
    if (!elSelToolbar.classList.contains('hidden')) {
      hideSelectionToolbar();
      return;
    }
    if (!elOutlineDrawer.classList.contains('hidden')) {
      toggleOutlineDrawer(false);
      return;
    }
    if (!elDrawer.classList.contains('hidden')) {
      toggleDrawer(false);
      return;
    }
    if (!elMoreMenu.classList.contains('hidden')) {
      elMoreMenu.classList.add('hidden');
      return;
    }
    if (!elSearchBar.classList.contains('hidden')) {
      closeSearchBar();
      return;
    }
    if (focusMode) {
      setFocusMode(false);
      return;
    }
  }

  const keyTarget = e.target as HTMLElement | null;
  // Arrow / Home / End keys belong to the open context menu (keyboard navigation)
  if (!elCtxMenu.classList.contains('hidden')) return;
  const isEditable = Boolean(
    keyTarget &&
      (keyTarget.tagName === 'INPUT' ||
        keyTarget.tagName === 'TEXTAREA' ||
        keyTarget.tagName === 'SELECT' ||
        keyTarget.isContentEditable),
  );

  if (e.altKey && !e.ctrlKey && !e.metaKey && e.key.toLowerCase() === 'z') {
    if (!isEditable && state.currentKind) {
      e.preventDefault();
      setFocusMode(!focusMode);
    }
    return;
  }

  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    if (state.currentKind) {
      e.preventDefault();
      openSearchBar();
    }
    return;
  }

  if (
    (e.ctrlKey || e.metaKey) &&
    (state.currentKind === 'word' || isActivePdfMode())
  ) {
    if (e.key === '=' || e.key === '+') {
      e.preventDefault();
      adjustZoom('in');
      return;
    }
    if (e.key === '-') {
      e.preventDefault();
      adjustZoom('out');
      return;
    }
    if (e.key === '0') {
      e.preventDefault();
      adjustZoom('fit');
      return;
    }
  }

  if (elPptView.classList.contains('hidden') || state.pptEngine !== 'slide') return;
  if (isEditable) return;
  if (e.key === 'ArrowLeft') {
    state.pptSlideIdx--;
    renderCurrentSlide();
  } else if (e.key === 'ArrowRight') {
    state.pptSlideIdx++;
    renderCurrentSlide();
  }
});

// ==================== Enhancements: Feature Toggles, Focus Mode, Comments, Selection Toolbar, Smart Context Menu, Outline Drawer & Progress Memory ====================

function setTogglePill(btn: HTMLElement, enabled: boolean): void {
  const pill = btn.querySelector('.toggle-pill');
  if (!pill) return;
  pill.textContent = enabled ? '开' : '关';
  pill.classList.toggle('on', enabled);
  pill.classList.toggle('off', !enabled);
}

function syncFeatureToggleButtons(): void {
  setTogglePill(elToggleCtxMenu, featureSettings.customContextMenu);
  setTogglePill(elToggleSelToolbar, featureSettings.selectionToolbar);
  setTogglePill(elToggleSyncTitle, featureSettings.syncTabTitle);
  setTogglePill(elToggleRememberProgress, featureSettings.rememberProgress);
}

function wireFeatureToggle(
  btn: HTMLElement,
  key: keyof FeatureSettings,
  label: string,
  onChanged?: (enabled: boolean) => void,
): void {
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    const next = !featureSettings[key];
    featureSettings = saveFeatureSettings({ [key]: next });
    syncFeatureToggleButtons();
    onChanged?.(next);
    showToast(`${label}：${next ? '已开启' : '已关闭'}`);
  });
}

syncFeatureToggleButtons();
wireFeatureToggle(elToggleCtxMenu, 'customContextMenu', '自定义右键菜单', (on) => {
  if (!on) hideContextMenu();
});
wireFeatureToggle(elToggleSelToolbar, 'selectionToolbar', '划词悬浮工具条', (on) => {
  if (!on) hideSelectionToolbar();
});
wireFeatureToggle(elToggleSyncTitle, 'syncTabTitle', '标签页同步文件名', (on) => {
  syncHostTabTitle(state.currentName || null, on);
});
wireFeatureToggle(elToggleRememberProgress, 'rememberProgress', '记住上次阅读进度', (on) => {
  if (on) saveCurrentReadingProgress();
});

function setFocusMode(enabled: boolean): void {
  focusMode = enabled && Boolean(state.currentKind);
  elRoot.classList.toggle('focus-mode', focusMode);
  elBtnExitFocus.classList.toggle('hidden', !focusMode);
  elMenuFocusMode.textContent = focusMode
    ? '🖥 退出沉浸阅读 (Esc)'
    : '🖥 沉浸阅读模式 (Alt+Z)';
  elMoreMenu.classList.add('hidden');
  hideContextMenu();
  hideSelectionToolbar();
  requestAnimationFrame(() => {
    applyActiveZoom();
    rescalePptStage();
  });
}

elMenuFocusMode.addEventListener('click', () => setFocusMode(!focusMode));
elBtnExitFocus.addEventListener('click', () => setFocusMode(false));

function hideContextMenu(): void {
  elCtxMenu.classList.add('hidden');
}

function hideSelectionToolbar(): void {
  elSelToolbar.classList.add('hidden');
}

function getCurrentPdfPage(target?: EventTarget | null): number {
  const fromTarget = (target as HTMLElement | null)?.closest?.(
    '.pdf-page-shell',
  ) as HTMLElement | null;
  const targetPage = Number(fromTarget?.dataset?.pageNum || 0);
  if (targetPage > 0) return targetPage;

  const shells = Array.from(
    elPdfPages.querySelectorAll('.pdf-page-shell'),
  ) as HTMLElement[];
  if (shells.length === 0) return 1;
  const probeY = elPdfView.scrollTop + elPdfView.clientHeight * 0.25;
  let bestPage = 1;
  for (const s of shells) {
    const pNum = Number(s.dataset.pageNum || 0);
    if (s.offsetTop <= probeY) bestPage = pNum || bestPage;
    else break;
  }
  return bestPage;
}

function getLocationContext(target?: EventTarget | null): {
  locationLabel?: string;
  sheet?: string;
  slide?: number;
} {
  if (isActivePdfMode()) {
    const p = getCurrentPdfPage(target);
    if (state.currentKind === 'ppt') {
      return { locationLabel: `第 ${p} 页`, slide: p };
    }
    return { locationLabel: `第 ${p} 页` };
  }
  if (state.currentKind === 'ppt') {
    const s = state.pptSlideIdx + 1;
    const total = state.pptPayload?.slides?.length || 0;
    return {
      locationLabel: total > 0 ? `Slide ${s}/${total}` : `Slide ${s}`,
      slide: s,
    };
  }
  if (state.currentKind === 'excel') {
    const sheet = state.excelPayload?.activeSheet || undefined;
    return { locationLabel: sheet ? `工作表 ${sheet}` : undefined, sheet };
  }
  return {
    locationLabel: state.wordEngine === 'reading' ? '纯文阅读' : 'Word 文档',
  };
}

function openCommentModal(ctx: {
  selection: string;
  locationLabel?: string;
  sheet?: string;
  slide?: number;
}): void {
  hideContextMenu();
  hideSelectionToolbar();
  pendingCommentCtx = ctx;
  elCommentLoc.textContent = ctx.locationLabel
    ? `${state.currentName || '当前文档'} · ${ctx.locationLabel}`
    : state.currentName || '当前文档';
  elCommentQuotePreview.textContent = ctx.selection;
  elCommentInput.value = '';
  elCommentBackdrop.classList.remove('hidden');
  elCommentModal.classList.remove('hidden');
  window.setTimeout(() => elCommentInput.focus(), 20);
}

function closeCommentModal(): void {
  pendingCommentCtx = null;
  elCommentBackdrop.classList.add('hidden');
  elCommentModal.classList.add('hidden');
}

async function sendCommentToHost(
  ctx: {
    selection: string;
    locationLabel?: string;
    sheet?: string;
    slide?: number;
  },
  commentText: string,
): Promise<void> {
  const result = await submitArtifactComment({
    filePath: state.currentPath,
    fileName: state.currentName || '未命名文档',
    locationLabel: ctx.locationLabel,
    selection: ctx.selection,
    comment: commentText,
    sheet: ctx.sheet,
    slide: ctx.slide,
    copyFn: copyTextToClipboard,
  });
  if (result === 'host') {
    showToast('已挂入反重力对话输入框');
  } else if (result === 'host+clipboard') {
    showToast('已发送到对话；若输入框未出现，可直接粘贴（已复制）');
  } else if (result === 'clipboard') {
    showToast('已复制批注引用，粘贴到对话即可使用');
  } else {
    showToast('操作失败，请重试');
  }
}

$('btn-comment-close').addEventListener('click', closeCommentModal);
$('btn-comment-cancel').addEventListener('click', closeCommentModal);
elCommentBackdrop.addEventListener('click', closeCommentModal);

$('btn-comment-submit').addEventListener('click', () => {
  if (!pendingCommentCtx) return;
  const ctx = pendingCommentCtx;
  const note = elCommentInput.value.trim() || '请查看并处理以下文档内容：';
  closeCommentModal();
  void sendCommentToHost(ctx, note);
});

$('btn-comment-copy').addEventListener('click', () => {
  if (!pendingCommentCtx) return;
  const note = elCommentInput.value.trim();
  const source = pendingCommentCtx.locationLabel
    ? `${state.currentName || '当前文档'} · ${pendingCommentCtx.locationLabel}`
    : state.currentName || '当前文档';
  const citation = formatCitationText(
    pendingCommentCtx.selection,
    source,
    state.currentPath,
  );
  const full = note ? `${note}\n\n${citation}` : citation;
  void copyTextToClipboard(full).then((ok) => {
    showToast(ok ? '已复制带出处的引用' : '复制失败');
  });
});

elCommentInput.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
    e.preventDefault();
    $('btn-comment-submit').click();
  }
});

// Lightweight Selection Floating Toolbar
function getActiveSelectionContext(): {
  text: string;
  rect: DOMRect;
  locationLabel?: string;
  sheet?: string;
  slide?: number;
} | null {
  if (!state.currentKind) return null;
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || sel.rangeCount === 0) return null;
  const text = sel.toString().trim();
  if (!text) return null;
  const anchorEl =
    sel.anchorNode instanceof HTMLElement
      ? sel.anchorNode
      : sel.anchorNode?.parentElement;
  if (!anchorEl || !elStage.contains(anchorEl)) return null;
  if (
    anchorEl.closest(
      'input, textarea, select, [contenteditable="true"], .ctx-menu, .comment-modal, .sel-toolbar',
    )
  ) {
    return null;
  }
  const rect = sel.getRangeAt(0).getBoundingClientRect();
  if (rect.width === 0 && rect.height === 0) return null;
  return { text, rect, ...getLocationContext(anchorEl) };
}

function updateSelectionToolbar(): void {
  if (!featureSettings.selectionToolbar || !elCtxMenu.classList.contains('hidden')) {
    hideSelectionToolbar();
    return;
  }
  const ctx = getActiveSelectionContext();
  if (!ctx) {
    hideSelectionToolbar();
    return;
  }
  elSelToolbar.classList.remove('hidden');
  elSelToolbar.style.left = '0px';
  elSelToolbar.style.top = '0px';
  const tbRect = elSelToolbar.getBoundingClientRect();
  const idealLeft = ctx.rect.left + ctx.rect.width / 2 - tbRect.width / 2;
  const left = Math.max(8, Math.min(idealLeft, window.innerWidth - tbRect.width - 8));
  const minTop = focusMode ? 8 : 44;
  const maxTop = Math.max(minTop, window.innerHeight - tbRect.height - 8);
  const top =
    ctx.rect.top >= minTop + tbRect.height + 8
      ? ctx.rect.top - tbRect.height - 8
      : Math.min(maxTop, Math.max(minTop, ctx.rect.bottom + 8));
  elSelToolbar.style.left = `${Math.round(left)}px`;
  elSelToolbar.style.top = `${Math.round(Math.max(minTop, Math.min(top, maxTop)))}px`;
}

function scheduleSelectionToolbarUpdate(): void {
  if (selToolbarTimer !== null) window.clearTimeout(selToolbarTimer);
  selToolbarTimer = window.setTimeout(() => {
    selToolbarTimer = null;
    updateSelectionToolbar();
  }, 60);
}

document.addEventListener('mouseup', (e) => {
  if (e.button !== 0) return;
  const target = e.target as HTMLElement | null;
  if (elSelToolbar.contains(target)) return;
  scheduleSelectionToolbarUpdate();
});
document.addEventListener('keyup', (e) => {
  if (e.key === 'Shift' || e.key.startsWith('Arrow')) {
    scheduleSelectionToolbarUpdate();
  }
});
document.addEventListener('mousedown', (e) => {
  const target = e.target as Node | null;
  if (target && !elCtxMenu.contains(target)) hideContextMenu();
  if (target && !elSelToolbar.contains(target)) hideSelectionToolbar();
});

elSelToolbar.addEventListener('mousedown', (e) => {
  // Keep browser text selection alive when clicking toolbar buttons
  e.preventDefault();
});

document.addEventListener('selectionchange', () => {
  if (elSelToolbar.classList.contains('hidden')) return;
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || !sel.toString().trim()) hideSelectionToolbar();
});

$('btn-sel-comment').addEventListener('click', () => {
  const ctx = getActiveSelectionContext();
  if (!ctx) return;
  openCommentModal({
    selection: ctx.text,
    locationLabel: ctx.locationLabel,
    sheet: ctx.sheet,
    slide: ctx.slide,
  });
});

$('btn-sel-quote').addEventListener('click', () => {
  const ctx = getActiveSelectionContext();
  if (!ctx) return;
  hideSelectionToolbar();
  void sendCommentToHost(
    {
      selection: ctx.text,
      locationLabel: ctx.locationLabel,
      sheet: ctx.sheet,
      slide: ctx.slide,
    },
    '请查看以下文档摘录：',
  );
});

$('btn-sel-copy').addEventListener('click', () => {
  const ctx = getActiveSelectionContext();
  if (!ctx) return;
  hideSelectionToolbar();
  void copyTextToClipboard(ctx.text).then((ok) => {
    showToast(ok ? '已复制选中文本' : '复制失败');
  });
});

$('btn-sel-search').addEventListener('click', () => {
  const ctx = getActiveSelectionContext();
  if (!ctx) return;
  hideSelectionToolbar();
  const q = ctx.text.replace(/\s+/g, ' ').trim().slice(0, 80);
  openSearchBar();
  elSearchInput.value = q;
  executeSearchQuery(q);
});

// Shared doc-level context menu actions
function buildCommonDocMenuItems(): ContextMenuItem[] {
  const items: ContextMenuItem[] = [];
  if (state.currentPath) {
    items.push(
      {
        icon: '📋',
        label: '复制文件路径',
        onClick: () => {
          void copyTextToClipboard(state.currentPath || '').then((ok) => {
            showToast(ok ? '已复制文件路径' : '复制失败');
          });
        },
      },
      {
        icon: '🔗',
        label: '复制 sidecar:// 预览链接',
        onClick: () => {
          const link = buildSidecarViewLink(state.currentPath || '', {
            sheet:
              state.currentKind === 'excel'
                ? state.excelPayload?.activeSheet
                : undefined,
            slide:
              state.currentKind === 'ppt' && !isActivePdfMode()
                ? state.pptSlideIdx + 1
                : undefined,
          });
          void copyTextToClipboard(link).then((ok) => {
            showToast(ok ? '已复制 sidecar:// 链接' : '复制失败');
          });
        },
      },
      {
        icon: '↗',
        label: '用系统默认软件打开',
        onClick: () => void triggerOpenExternal('open'),
      },
      {
        icon: '📁',
        label: '在资源管理器中定位',
        onClick: () => void triggerOpenExternal('reveal'),
      },
    );
  }
  return items;
}

function buildCopyExcelColumnItems(colIdx: number): string {
  const rows: string[][] = state.excelPayload?.rows || [];
  return rows.map((r) => String(r[colIdx] ?? '')).join('\n');
}

function copyExcelMarkdownView(): void {
  ($('btn-excel-copy-md') as HTMLButtonElement).click();
}

// Context-aware custom right-click menu — strictly scoped to #stage in bubble phase
// so native menus and third-party right-click plugins are never overridden outside #stage
elStage.addEventListener('contextmenu', (e) => {
  if (
    e.defaultPrevented ||
    !featureSettings.customContextMenu ||
    e.shiftKey ||
    e.ctrlKey ||
    e.altKey ||
    !state.currentKind
  ) {
    return;
  }
  const target = e.target as HTMLElement | null;
  if (
    target &&
    target.closest('input, textarea, select, [contenteditable="true"]')
  ) {
    return;
  }

  e.preventDefault();
  elMoreMenu.classList.add('hidden');
  hideSelectionToolbar();

  const items: ContextMenuItem[] = [];
  const isKeyboardCtx = e.clientX === 0 && e.clientY === 0;
  // Only treat as a selection menu when the click lands on the selection itself
  // (or via Shift+F10 / Menu key), so a stale selection elsewhere never hijacks
  // Excel cell / PPT / PDF menus.
  const selCtx =
    isKeyboardCtx || isPointInsideSelection(e.clientX, e.clientY)
      ? getActiveSelectionContext()
      : null;
  let menuX = e.clientX;
  let menuY = e.clientY;
  if (isKeyboardCtx) {
    if (selCtx) {
      menuX = selCtx.rect.left;
      menuY = selCtx.rect.bottom + 4;
    } else if (target) {
      const r = target.getBoundingClientRect();
      menuX = r.left + 12;
      menuY = r.top + 12;
    }
  }

  // Case A: Non-empty text selection
  if (selCtx) {
    const sourceLabel = selCtx.locationLabel
      ? `${state.currentName || '当前文档'} · ${selCtx.locationLabel}`
      : state.currentName || '当前文档';
    items.push(
      {
        icon: '💬',
        label: '添加批注到对话',
        onClick: () =>
          openCommentModal({
            selection: selCtx.text,
            locationLabel: selCtx.locationLabel,
            sheet: selCtx.sheet,
            slide: selCtx.slide,
          }),
      },
      {
        icon: '📌',
        label: '直接引用到对话',
        onClick: () =>
          void sendCommentToHost(
            {
              selection: selCtx.text,
              locationLabel: selCtx.locationLabel,
              sheet: selCtx.sheet,
              slide: selCtx.slide,
            },
            '请查看以下文档摘录：',
          ),
      },
      {
        type: 'submenu',
        icon: '✨',
        label: 'AI 快捷指令',
        children: AI_QUICK_PRESETS.map((preset) => ({
          icon: preset.icon,
          label: preset.label,
          onClick: () =>
            void sendCommentToHost(
              {
                selection: selCtx.text,
                locationLabel: selCtx.locationLabel,
                sheet: selCtx.sheet,
                slide: selCtx.slide,
              },
              preset.prompt,
            ),
        })),
      },
      { type: 'divider' },
      {
        icon: '📋',
        label: '复制',
        hint: 'Ctrl+C',
        onClick: () => {
          void copyTextToClipboard(selCtx.text).then((ok) => {
            showToast(ok ? '已复制选中文本' : '复制失败');
          });
        },
      },
      {
        icon: '📋',
        label: '带出处复制',
        onClick: () => {
          const cited = formatCitationText(
            selCtx.text,
            sourceLabel,
            state.currentPath,
          );
          void copyTextToClipboard(cited).then((ok) => {
            showToast(ok ? '已复制带出处的引用' : '复制失败');
          });
        },
      },
      {
        icon: '🔍',
        label: '在文档内搜索',
        onClick: () => {
          const q = selCtx.text.replace(/\s+/g, ' ').trim().slice(0, 80);
          openSearchBar();
          elSearchInput.value = q;
          executeSearchQuery(q);
        },
      },
    );
    renderContextMenu(elCtxMenu, items, menuX, menuY, hideContextMenu);
    return;
  }

  // Case B: Excel cell / header / row number
  if (state.currentKind === 'excel') {
    const sheetName = state.excelPayload?.activeSheet || 'Sheet';
    const td = target?.closest('td') as HTMLTableCellElement | null;
    const th = target?.closest('th') as HTMLTableCellElement | null;
    const tr = td?.parentElement as HTMLTableRowElement | null;
    const rows: string[][] = state.excelPayload?.rows || [];
    const loadedCount = rows.length;

    if (td && !td.classList.contains('row-num') && elExcelTable.contains(td)) {
      const rowIdx = Number(tr?.dataset.rowIdx ?? -1);
      const colIdx = Number(td.dataset.colIdx ?? -1);
      const displayRow = tr?.dataset.displayRow || String(rowIdx + 1);
      const colLetter = colIdx >= 0 ? colIndexToLetter(colIdx) : '?';
      const cellVal = td.textContent || '';
      const coord = `${sheetName}!${colLetter}${displayRow}`;
      const rowData = rows[rowIdx] || [];

      items.push(
        {
          icon: '💬',
          label: `批注此单元格 (${coord})`,
          onClick: () =>
            openCommentModal({
              selection: `${coord}: ${cellVal || '(空)'}`,
              locationLabel: coord,
              sheet: sheetName,
            }),
        },
        {
          icon: '💬',
          label: `批注第 ${displayRow} 行到对话`,
          onClick: () =>
            openCommentModal({
              selection: rowData.join(' | '),
              locationLabel: `${sheetName} 第 ${displayRow} 行`,
              sheet: sheetName,
            }),
        },
        { type: 'divider' },
        {
          icon: '📋',
          label: '复制单元格',
          onClick: () => {
            void copyTextToClipboard(cellVal).then((ok) => {
              showToast(ok ? `已复制: ${cellVal.slice(0, 40)}` : '复制失败');
            });
          },
        },
        {
          icon: '📋',
          label: `复制第 ${displayRow} 行`,
          onClick: () => {
            void copyTextToClipboard(rowData.join('\t')).then((ok) => {
              showToast(ok ? `已复制第 ${displayRow} 行` : '复制失败');
            });
          },
        },
      );
      if (colIdx >= 0) {
        items.push({
          icon: '📋',
          label: `复制 ${colLetter} 列（已加载 ${loadedCount} 行）`,
          onClick: () => {
            void copyTextToClipboard(buildCopyExcelColumnItems(colIdx)).then((ok) => {
              showToast(ok ? `已复制 ${colLetter} 列` : '复制失败');
            });
          },
        });
      }
      items.push({
        icon: '📝',
        label: '复制当前视图为 Markdown',
        onClick: copyExcelMarkdownView,
      });
      if (cellVal.trim()) {
        items.push({
          icon: '🔍',
          label: '按此值筛选本表',
          onClick: () => {
            const q = cellVal.trim();
            openSearchBar();
            elSearchInput.value = q;
            executeSearchQuery(q);
          },
        });
      }
    } else if (td && td.classList.contains('row-num') && elExcelTable.contains(td)) {
      const rowIdx = Number(tr?.dataset.rowIdx ?? -1);
      const displayRow = tr?.dataset.displayRow || String(rowIdx + 1);
      const rowData = rows[rowIdx] || [];
      items.push(
        {
          icon: '💬',
          label: `批注第 ${displayRow} 行到对话`,
          onClick: () =>
            openCommentModal({
              selection: rowData.join(' | '),
              locationLabel: `${sheetName} 第 ${displayRow} 行`,
              sheet: sheetName,
            }),
        },
        {
          icon: '📋',
          label: `复制第 ${displayRow} 行`,
          onClick: () => {
            void copyTextToClipboard(rowData.join('\t')).then((ok) => {
              showToast(ok ? `已复制第 ${displayRow} 行` : '复制失败');
            });
          },
        },
      );
    } else if (th && elExcelTable.contains(th) && th.dataset.colIdx !== undefined) {
      const colIdx = Number(th.dataset.colIdx);
      const colLetter = colIndexToLetter(colIdx);
      items.push({
        icon: '📋',
        label: `复制 ${colLetter} 列（已加载 ${loadedCount} 行）`,
        onClick: () => {
          void copyTextToClipboard(buildCopyExcelColumnItems(colIdx)).then((ok) => {
            showToast(ok ? `已复制 ${colLetter} 列` : '复制失败');
          });
        },
      });
    } else {
      items.push(
        {
          icon: '📝',
          label: '复制当前视图为 Markdown',
          onClick: copyExcelMarkdownView,
        },
        {
          icon: '📑',
          label: '打开工作表目录',
          onClick: () => toggleOutlineDrawer(true),
        },
      );
    }

    const common = buildCommonDocMenuItems();
    if (common.length > 0) items.push({ type: 'divider' }, ...common);
    renderContextMenu(elCtxMenu, items, menuX, menuY, hideContextMenu);
    return;
  }

  // Case C: PPT slide / outline mode (non-PDF)
  if (state.currentKind === 'ppt' && !isActivePdfMode()) {
    const slides = state.pptPayload?.slides || [];
    const total = slides.length;
    const slide = slides[state.pptSlideIdx];
    const slideNum = state.pptSlideIdx + 1;
    const loc = total > 0 ? `Slide ${slideNum}/${total}` : `Slide ${slideNum}`;
    const excerpt = slide
      ? `${slide.title || ''}\n${slide.plainText || ''}`.trim()
      : loc;
    const hasNotes = Boolean(slide?.notes && slide.notes.trim());

    items.push(
      {
        icon: '💬',
        label: `批注当前页 (${loc}) 到对话`,
        onClick: () =>
          openCommentModal({
            selection: excerpt || loc,
            locationLabel: loc,
            slide: slideNum,
          }),
      },
      {
        icon: '📋',
        label: '复制当前页文本',
        onClick: () => {
          void copyTextToClipboard(excerpt).then((ok) => {
            showToast(ok ? '已复制当前页文本' : '复制失败');
          });
        },
      },
      {
        icon: '📋',
        label: '复制演讲者备注',
        disabled: !hasNotes,
        onClick: () => {
          void copyTextToClipboard(slide?.notes || '').then((ok) => {
            showToast(ok ? '已复制演讲者备注' : '复制失败');
          });
        },
      },
      { type: 'divider' },
      {
        icon: '🗒',
        label: state.pptShowNotes ? '隐藏演讲者备注' : '显示演讲者备注',
        onClick: () => {
          state.pptShowNotes = !state.pptShowNotes;
          renderCurrentSlide();
        },
      },
      {
        icon: '◀',
        label: '上一页',
        disabled: state.pptSlideIdx <= 0,
        onClick: () => {
          state.pptSlideIdx--;
          renderCurrentSlide();
        },
      },
      {
        icon: '▶',
        label: '下一页',
        disabled: total === 0 || state.pptSlideIdx >= total - 1,
        onClick: () => {
          state.pptSlideIdx++;
          renderCurrentSlide();
        },
      },
      {
        icon: '📑',
        label: '打开目录大纲',
        onClick: () => toggleOutlineDrawer(true),
      },
      {
        icon: '🖥',
        label: focusMode ? '退出沉浸阅读' : '沉浸阅读模式',
        hint: 'Alt+Z',
        onClick: () => setFocusMode(!focusMode),
      },
    );
    const common = buildCommonDocMenuItems();
    if (common.length > 0) items.push({ type: 'divider' }, ...common);
    renderContextMenu(elCtxMenu, items, menuX, menuY, hideContextMenu);
    return;
  }

  // Case D: Word / PDF / blank area
  const locCtx = getLocationContext(e.target);
  if (isActivePdfMode()) {
    const pNum = getCurrentPdfPage(e.target);
    const shell = elPdfPages.querySelector(
      `.pdf-page-shell[data-page-num="${pNum}"]`,
    ) as HTMLElement | null;
    const pageText = (shell?.querySelector('.textLayer')?.textContent || '')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 600);
    items.push({
      icon: '💬',
      label: `批注第 ${pNum} 页到对话`,
      onClick: () =>
        openCommentModal({
          selection: pageText || `第 ${pNum} 页`,
          locationLabel: `第 ${pNum} 页`,
          slide: state.currentKind === 'ppt' ? pNum : undefined,
        }),
    });
  } else {
    items.push({
      icon: '💬',
      label: '批注当前文档到对话',
      onClick: () =>
        openCommentModal({
          selection: state.currentName || '当前文档',
          locationLabel: locCtx.locationLabel,
        }),
    });
  }

  items.push(
    {
      icon: '📑',
      label: '打开目录大纲',
      onClick: () => toggleOutlineDrawer(true),
    },
    {
      icon: '🖥',
      label: focusMode ? '退出沉浸阅读' : '沉浸阅读模式',
      hint: 'Alt+Z',
      onClick: () => setFocusMode(!focusMode),
    },
    {
      icon: '🔍',
      label: '搜索文档',
      hint: 'Ctrl+F',
      onClick: () => openSearchBar(),
    },
  );
  if (state.currentPath) {
    items.push({
      icon: '↻',
      label: '刷新文档',
      onClick: () => void refreshCurrentDocument(false),
    });
  }
  const common = buildCommonDocMenuItems();
  if (common.length > 0) items.push({ type: 'divider' }, ...common);
  renderContextMenu(elCtxMenu, items, menuX, menuY, hideContextMenu);
});

// Collapsible Outline / TOC Drawer
function toggleOutlineDrawer(open?: boolean): void {
  elMoreMenu.classList.add('hidden');
  const shouldOpen = open ?? elOutlineDrawer.classList.contains('hidden');
  if (shouldOpen) {
    toggleDrawer(false);
    elOutlineDrawer.classList.remove('hidden');
    elOutlineBackdrop.classList.remove('hidden');
    void populateOutlineDrawer();
  } else {
    elOutlineDrawer.classList.add('hidden');
    elOutlineBackdrop.classList.add('hidden');
  }
}

elBtnOutlineToggle.addEventListener('click', () => toggleOutlineDrawer());
$('btn-outline-close').addEventListener('click', () => toggleOutlineDrawer(false));
elOutlineBackdrop.addEventListener('click', () => toggleOutlineDrawer(false));
$('btn-outline-refresh').addEventListener('click', () => void populateOutlineDrawer());

function renderOutlineItemsList(items: OutlineItem[], emptyMsg: string): void {
  elOutlineBody.innerHTML = '';
  if (items.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'outline-empty';
    empty.textContent = emptyMsg;
    elOutlineBody.appendChild(empty);
    return;
  }
  for (const item of items) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `outline-item level-${Math.max(1, Math.min(4, item.level))}${item.active ? ' active' : ''}`;
    btn.title = item.title;

    const titleSpan = document.createElement('span');
    titleSpan.className = 'outline-item-title';
    titleSpan.textContent = item.title;
    btn.appendChild(titleSpan);

    if (item.meta) {
      const metaSpan = document.createElement('span');
      metaSpan.className = 'outline-item-meta';
      metaSpan.textContent = item.meta;
      btn.appendChild(metaSpan);
    }

    btn.addEventListener('click', () => {
      item.onSelect();
      if (window.innerWidth < 720) {
        toggleOutlineDrawer(false);
      }
    });
    elOutlineBody.appendChild(btn);
  }
  (elOutlineBody.querySelector('.outline-item.active') as HTMLElement | null)?.scrollIntoView({
    block: 'nearest',
  });
}

async function resolvePdfBookmarkPage(pdfDoc: any, dest: any): Promise<number | null> {
  try {
    let resolved = dest;
    if (typeof resolved === 'string') {
      resolved = await pdfDoc.getDestination(resolved);
    }
    if (Array.isArray(resolved) && resolved[0]) {
      const idx = await pdfDoc.getPageIndex(resolved[0]);
      if (typeof idx === 'number' && idx >= 0) return idx + 1;
    }
  } catch {}
  return null;
}

function scrollToPdfPage(pageNum: number): void {
  const shell = elPdfPages.querySelector(
    `.pdf-page-shell[data-page-num="${pageNum}"]`,
  ) as HTMLElement | null;
  shell?.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

async function populateOutlineDrawer(): Promise<void> {
  if (!state.currentKind) {
    elOutlineTitle.textContent = '文档目录';
    renderOutlineItemsList([], '请先打开一个文档');
    return;
  }

  if (isActivePdfMode() && activePdfDoc) {
    elOutlineTitle.textContent =
      state.currentKind === 'ppt' ? 'PDF 页面导航' : 'PDF 目录 / 页码';
    const pdfDoc = activePdfDoc;
    const items: OutlineItem[] = [];
    try {
      const outline = await pdfDoc.getOutline();
      const walk = async (nodes: any[], level: number) => {
        if (!Array.isArray(nodes) || level > 3 || items.length >= 200) return;
        for (const node of nodes) {
          if (items.length >= 200) break;
          const title = String(node?.title || '').trim();
          const pNum = node?.dest ? await resolvePdfBookmarkPage(pdfDoc, node.dest) : null;
          if (title && pNum) {
            items.push({
              title,
              level,
              meta: `P${pNum}`,
              onSelect: () => scrollToPdfPage(pNum),
            });
          }
          if (Array.isArray(node?.items) && node.items.length > 0) {
            await walk(node.items, level + 1);
          }
        }
      };
      if (Array.isArray(outline) && outline.length > 0) {
        await walk(outline, 1);
      }
    } catch {}
    if (activePdfDoc !== pdfDoc) return;

    if (items.length === 0) {
      const activePage = getCurrentPdfPage();
      const total = Number(pdfDoc.numPages || 0);
      const slides = state.currentKind === 'ppt' ? state.pptPayload?.slides || [] : [];
      for (let i = 1; i <= total; i++) {
        const sTitle = slides[i - 1]?.title;
        items.push({
          title: sTitle ? `${i}. ${sTitle}` : `第 ${i} 页`,
          level: 1,
          meta: sTitle ? `P${i}` : undefined,
          active: i === activePage,
          onSelect: () => scrollToPdfPage(i),
        });
      }
    }
    renderOutlineItemsList(items, '暂无可识别目录');
    return;
  }

  if (state.currentKind === 'ppt') {
    elOutlineTitle.textContent = '幻灯片目录';
    const slides = state.pptPayload?.slides || [];
    const items: OutlineItem[] = slides.map((s: any, idx: number) => ({
      title: `${s.index}. ${s.title}`,
      level: 1,
      active: idx === state.pptSlideIdx,
      onSelect: () => {
        state.pptSlideIdx = idx;
        renderCurrentSlide();
        if (state.pptEngine === 'outline') {
          const cards = elPptOutlineMode.querySelectorAll('.ppt-outline-card');
          (cards[idx] as HTMLElement | undefined)?.scrollIntoView({
            behavior: 'smooth',
            block: 'start',
          });
        }
      },
    }));
    renderOutlineItemsList(items, '暂无幻灯片');
    return;
  }

  if (state.currentKind === 'excel') {
    elOutlineTitle.textContent = '工作表列表';
    const active = state.excelPayload?.activeSheet || '';
    const sheets: string[] = state.excelPayload?.sheetNames || [];
    const items: OutlineItem[] = sheets.map((name) => ({
      title: name,
      level: 1,
      active: name === active,
      onSelect: () => {
        state.excelFilter = '';
        elSearchInput.value = '';
        elSearchHint.textContent = '';
        if (state.currentPath) {
          void loadLocalFile(state.currentPath, name);
        } else if (state.uploadedFile) {
          void loadUploadedExcelSheet(name, 0, false);
        }
        toggleOutlineDrawer(false);
      },
    }));
    renderOutlineItemsList(items, '暂无工作表');
    return;
  }

  elOutlineTitle.textContent = '文档目录';
  const container =
    state.wordEngine === 'reading' ? elWordReading : elWordDocxContainer;
  const items = extractWordOutlineItems(container, state.wordEngine === 'reading' ? 'reading' : 'docx');
  renderOutlineItemsList(items, '未检测到标题结构');
}

// Reading Progress Persistence
function saveCurrentReadingProgress(): void {
  if (!featureSettings.rememberProgress || !state.currentPath || !state.currentKind) {
    return;
  }
  if (isActivePdfMode()) {
    saveReadingProgress(state.currentPath, {
      pdfScrollTop: Math.round(elPdfView.scrollTop),
      pdfPage: getCurrentPdfPage(),
    });
  } else if (state.currentKind === 'word') {
    saveReadingProgress(state.currentPath, {
      wordScrollTop: Math.round(elWordView.scrollTop),
    });
  } else if (state.currentKind === 'ppt') {
    saveReadingProgress(state.currentPath, {
      pptSlideIdx: state.pptSlideIdx,
    });
  } else if (state.currentKind === 'excel') {
    const excelScrollWrap = $('excel-grid-wrap');
    saveReadingProgress(state.currentPath, {
      excelSheet: state.excelPayload?.activeSheet || undefined,
      excelScrollTop: Math.round(excelScrollWrap.scrollTop),
    });
  }
}

function cancelPendingProgressSave(): void {
  if (progressSaveTimer !== null) {
    window.clearTimeout(progressSaveTimer);
    progressSaveTimer = null;
  }
}

function scheduleProgressSave(): void {
  if (!featureSettings.rememberProgress || !state.currentPath || state.isLoading) {
    return;
  }
  if (progressSaveTimer !== null) return;
  progressSaveTimer = window.setTimeout(() => {
    progressSaveTimer = null;
    saveCurrentReadingProgress();
  }, 400);
}

elWordView.addEventListener('scroll', scheduleProgressSave, { passive: true });
elPdfView.addEventListener('scroll', scheduleProgressSave, { passive: true });
$('excel-grid-wrap').addEventListener('scroll', scheduleProgressSave, { passive: true });
elStage.addEventListener(
  'scroll',
  () => {
    hideSelectionToolbar();
    hideContextMenu();
  },
  { capture: true, passive: true },
);
window.addEventListener('resize', () => {
  hideContextMenu();
  hideSelectionToolbar();
});
window.addEventListener('blur', () => {
  hideContextMenu();
});

// Durable UI state: write-through to the Sidecar server because the host assigns a
// dynamic port, and origin-scoped localStorage is lost on every Antigravity restart.
const pendingRemoteState = new Map<UiStateKey, Record<string, unknown>>();
let remoteStateTimer: number | null = null;

function flushRemoteState(keepalive = false): void {
  if (remoteStateTimer !== null) {
    window.clearTimeout(remoteStateTimer);
    remoteStateTimer = null;
  }
  if (pendingRemoteState.size === 0) return;
  const headers: Record<string, string> = { 'Content-Type': 'application/json' };
  if (state.token) headers['X-Sidecar-Token'] = state.token;
  const patch: Record<string, Record<string, unknown>> = {};
  for (const [key, value] of pendingRemoteState) {
    patch[key] = value;
  }
  pendingRemoteState.clear();
  void fetch(withToken('/api/ui-state'), {
    method: 'POST',
    headers,
    body: JSON.stringify({ patch }),
    keepalive,
  }).catch(() => {});
}

function queueRemoteState(key: UiStateKey, value: Record<string, unknown>): void {
  pendingRemoteState.set(key, value);
  if (remoteStateTimer === null) {
    remoteStateTimer = window.setTimeout(() => flushRemoteState(false), 600);
  }
}

async function hydrateUiStateFromServer(): Promise<void> {
  try {
    const data = await apiFetch('/api/ui-state', { timeoutMs: 2500, retries: 0 });
    const toPush = mergeServerUiState(data?.state, PREFS_STORAGE_KEY);
    featureSettings = loadFeatureSettings();
    syncFeatureToggleButtons();
    if (!state.currentKind) {
      const prefs = loadPrefs();
      state.wordEngine = prefs.wordEngine || state.wordEngine;
      state.pptEngine = prefs.pptEngine || state.pptEngine;
      state.excelFreezeHeader = prefs.excelFreezeHeader !== false;
      updateWordEngineButtons();
      updatePptEngineButtons();
    }
    // Only enable write-through after a successful read, so a partial local
    // copy can never clobber the full server-side state.
    setRemoteStateSaver(queueRemoteState);
    for (const key of toPush) {
      queueRemoteState(key, readLocalUiState(key, PREFS_STORAGE_KEY));
    }
  } catch {}
}

async function bootstrap(): Promise<void> {
  await hydrateUiStateFromServer();
  window.setTimeout(() => {
    void runUpdateCheck(false);
  }, 1500);

  const requestedPath =
    boot.initialPath || urlParams.get('path') || urlParams.get('file') || '';
  const requestedSheet = boot.initialSheet || urlParams.get('sheet') || undefined;
  const requestedSlide =
    boot.initialSlide ?? (Number(urlParams.get('slide') || '') || null);

  if (requestedPath) {
    await loadLocalFile(requestedPath, requestedSheet, 0, requestedSlide);
    return;
  }

  try {
    const st = await apiFetch('/api/state');
    if (st?.activeFile?.path) {
      await loadLocalFile(st.activeFile.path);
      return;
    }
  } catch {}

  updateHeader();
  showView('home');
  startPolling(null);
  void refreshWorkspaceFiles();
}

window.addEventListener('pagehide', () => {
  saveCurrentReadingProgress();
  flushRemoteState(true);
  stopPolling();
});
window.addEventListener('beforeunload', () => {
  saveCurrentReadingProgress();
  flushRemoteState(true);
  stopPolling();
});
document.addEventListener('visibilitychange', () => {
  if (document.hidden) {
    saveCurrentReadingProgress();
    flushRemoteState(true);
    stopPolling();
  } else {
    stopPolling();
    void runPollOnce();
    if (Date.now() - lastUpdateCheckAt > UPDATE_RECHECK_INTERVAL_MS) {
      void runUpdateCheck(false);
    }
  }
});
window.addEventListener('focus', () => {
  if (!document.hidden && !pollInFlight) {
    stopPolling();
    void runPollOnce();
  }
});

void bootstrap();
