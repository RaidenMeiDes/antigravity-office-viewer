import { renderAsync } from 'docx-preview';

interface PdfEngine {
  getDocument: (src: any) => { promise: Promise<any> };
}

declare global {
  interface Window {
    __OFFICE_BOOT__?: {
      token?: string;
      initialPath?: string;
      initialSheet?: string;
      initialSlide?: number | null;
    };
    __OFFICE_PDF_ENGINE__?: PdfEngine;
    __OFFICE_PDF_ENGINE_SRC__?: string;
    sidecar?: {
      getWorkspaceUris?: () => Promise<string[]>;
      onWorkspaceChange?: (cb: (uris: string[]) => void) => () => void;
    };
  }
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

interface ViewerState {
  token: string;
  currentPath: string | null;
  currentName: string;
  currentExt: string;
  currentKind: 'word' | 'excel' | 'ppt' | null;
  currentMtimeMs: number | null;
  autoWatch: boolean;
  isLoading: boolean;
  workspaceUris: string[];
  folders: FolderScanEntry[];
  recent: RecentEntry[];
  drawerFilter: string;
  wordEngine: WordEngine;
  wordZoom: number;
  wordZoomAuto: boolean;
  wordBuffer: ArrayBuffer | null;
  readingCache: Map<string, { html: string; charCount: number }>;
  excelPayload: any | null;
  excelFilter: string;
  pptPayload: any | null;
  pptSlideIdx: number;
  pptShowNotes: boolean;
  pptOutlineMode: boolean;
}

const urlParams = new URLSearchParams(window.location.search);
const boot = window.__OFFICE_BOOT__ || {};

const state: ViewerState = {
  token: boot.token || urlParams.get('token') || '',
  currentPath: null,
  currentName: '',
  currentExt: '',
  currentKind: null,
  currentMtimeMs: null,
  autoWatch: true,
  isLoading: false,
  workspaceUris: [],
  folders: [],
  recent: [],
  drawerFilter: '',
  wordEngine: 'docx',
  wordZoom: 1,
  wordZoomAuto: true,
  wordBuffer: null,
  readingCache: new Map(),
  excelPayload: null,
  excelFilter: '',
  pptPayload: null,
  pptSlideIdx: 0,
  pptShowNotes: false,
  pptOutlineMode: false,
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

let eventSource: EventSource | null = null;
let activePdfDoc: any = null;
let activePdfTask: any = null;
let pdfPageObserver: IntersectionObserver | null = null;
let pdfResizeTimer: number | null = null;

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

const elHomeView = $('home-view');
const elLoadingView = $('loading-view');
const elLoadingText = $('loading-text');
const elErrorView = $('error-view');
const elErrorMsg = $('error-msg');
const elWordView = $('word-view');
const elWordDocxWrap = $('word-docx-wrap');
const elWordDocxContainer = $('word-docx-container');
const elWordReading = $('word-reading-container');
const elWordPdfWrap = $('word-pdf-wrap');
const elWordPdfLoading = $('word-pdf-loading');
const elWordPdfPages = $('word-pdf-pages');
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
const elSearchToggle = $('btn-search-toggle');
const elSearchBar = $('search-bar');
const elSearchInput = $<HTMLInputElement>('doc-search-input');
const elSearchHint = $('search-hint');
const elMoreMenu = $('more-menu');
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

async function apiFetch(url: string, options: RequestInit = {}): Promise<any> {
  const headers = new Headers(options.headers || {});
  if (state.token) headers.set('X-Sidecar-Token', state.token);
  if (options.body && !headers.has('Content-Type')) {
    headers.set('Content-Type', 'application/json');
  }
  const res = await fetch(withToken(url), { ...options, headers });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    throw new Error(data?.error || `请求失败 (${res.status})`);
  }
  return data;
}

async function fetchBinary(url: string): Promise<ArrayBuffer> {
  const headers = new Headers();
  if (state.token) headers.set('X-Sidecar-Token', state.token);
  const res = await fetch(withToken(url), { headers });
  if (!res.ok) {
    const data = await res.json().catch(() => ({}));
    throw new Error(data?.error || `下载文件失败 (${res.status})`);
  }
  return res.arrayBuffer();
}

function showToast(msg: string): void {
  const toast = $('toast');
  toast.textContent = msg;
  toast.classList.remove('hidden');
  setTimeout(() => toast.classList.add('hidden'), 2200);
}

function applyThemeVars(vars: Record<string, string>): void {
  for (const [k, v] of Object.entries(vars)) {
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

function showView(
  view: 'home' | 'loading' | 'error' | 'word' | 'excel' | 'ppt',
): void {
  elHomeView.classList.toggle('hidden', view !== 'home');
  elLoadingView.classList.toggle('hidden', view !== 'loading');
  elErrorView.classList.toggle('hidden', view !== 'error');
  elWordView.classList.toggle('hidden', view !== 'word');
  elExcelView.classList.toggle('hidden', view !== 'excel');
  elPptView.classList.toggle('hidden', view !== 'ppt');

  const isDoc = view === 'word' || view === 'excel' || view === 'ppt';
  elWordSeg.classList.toggle('hidden', view !== 'word');
  elExcelControls.classList.toggle('hidden', view !== 'excel');
  elPptControls.classList.toggle('hidden', view !== 'ppt');

  const hasPath = Boolean(state.currentPath) && isDoc;
  elBtnRefresh.classList.toggle('hidden', !hasPath);
  elBtnOpenExt.classList.toggle('hidden', !hasPath);
  elWatchDot.classList.toggle('hidden', !hasPath);
  elMenuReveal.classList.toggle('hidden', !hasPath);
  elMenuWatch.classList.toggle('hidden', !hasPath);
  elMenuZoomRow.classList.toggle('hidden', view !== 'word');
  elSearchToggle.classList.toggle(
    'hidden',
    !(view === 'excel' || (view === 'word' && state.wordEngine !== 'pdf')),
  );

  if (!isDoc) {
    elSearchBar.classList.add('hidden');
  }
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
    return;
  }
  elFileBadge.textContent = name;
  elFileBadge.title = state.currentPath || name;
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

function connectEventStream(filePath: string | null): void {
  if (eventSource) {
    eventSource.close();
    eventSource = null;
  }
  const url = filePath
    ? withToken(`/api/events?path=${encodeURIComponent(filePath)}`)
    : withToken('/api/events');
  const es = new EventSource(url);
  eventSource = es;

  es.addEventListener('file-changed', (ev: MessageEvent) => {
    if (!state.autoWatch || !state.currentPath || state.isLoading) return;
    let payload: any = {};
    try {
      payload = JSON.parse(ev.data || '{}');
    } catch {}
    if (
      payload.path &&
      payload.path.toLowerCase() !== state.currentPath.toLowerCase()
    ) {
      return;
    }
    void refreshCurrentDocument(true);
    showToast('文档已更新，已自动刷新');
  });

  es.addEventListener('active-changed', (ev: MessageEvent) => {
    if (!state.autoWatch || state.currentPath) return;
    try {
      const active = JSON.parse(ev.data || '{}');
      if (active?.path) {
        void loadLocalFile(active.path);
      }
    } catch {}
  });
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function highlightTextInElement(root: HTMLElement, query: string): number {
  root.querySelectorAll('mark.doc-hit').forEach((mark) => {
    const parent = mark.parentNode;
    if (parent) {
      parent.replaceChild(document.createTextNode(mark.textContent || ''), mark);
      parent.normalize();
    }
  });
  const q = query.trim();
  if (!q) return 0;

  const qLower = q.toLowerCase();
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  let node: Node | null;
  while ((node = walker.nextNode())) {
    if (node.nodeValue && node.nodeValue.toLowerCase().includes(qLower)) {
      nodes.push(node as Text);
    }
  }

  let hits = 0;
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
      hits++;
      idx = pos + q.length;
      pos = lower.indexOf(qLower, idx);
    }
    if (idx < val.length) frag.appendChild(document.createTextNode(val.slice(idx)));
    textNode.parentNode?.replaceChild(frag, textNode);
  }
  const firstHit = root.querySelector('mark.doc-hit');
  firstHit?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  return hits;
}

function applyWordZoom(): void {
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
  } else if (state.wordEngine === 'reading') {
    elWordReading.style.fontSize = `${Math.round(14 * state.wordZoom)}px`;
  } else if (state.wordEngine === 'pdf' && activePdfDoc) {
    if (pdfResizeTimer) window.clearTimeout(pdfResizeTimer);
    pdfResizeTimer = window.setTimeout(() => {
      void layoutAndRenderPdfPages();
    }, 120);
  }
  $('zoom-label').textContent = `${Math.round(state.wordZoom * 100)}%`;
}

const wordResizeObserver = new ResizeObserver(() => {
  if (elWordView.classList.contains('hidden')) return;
  if (state.wordEngine === 'docx' && state.wordZoomAuto) {
    applyWordZoom();
  } else if (state.wordEngine === 'pdf' && state.wordZoomAuto && activePdfDoc) {
    applyWordZoom();
  }
});
wordResizeObserver.observe(elWordView);

function updateWordEngineButtons(): void {
  $('mode-docx').classList.toggle('active', state.wordEngine === 'docx');
  $('mode-pdf').classList.toggle('active', state.wordEngine === 'pdf');
  $('mode-reading').classList.toggle('active', state.wordEngine === 'reading');

  const canPdf = Boolean(state.currentPath);
  ($('mode-pdf') as HTMLButtonElement).disabled = !canPdf;
  elMenuZoomRow.classList.remove('hidden');
  elSearchToggle.classList.toggle('hidden', state.wordEngine === 'pdf');
  if (state.wordEngine === 'pdf') {
    elSearchBar.classList.add('hidden');
  }
}

function destroyPdfViewer(): void {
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
  elWordPdfPages.innerHTML = '';
}

async function renderPdfPageShell(
  pdfDoc: any,
  pageNum: number,
  shell: HTMLElement,
  targetCssWidth: number,
): Promise<void> {
  if (shell.dataset.renderedWidth === String(Math.round(targetCssWidth))) return;
  shell.dataset.renderedWidth = String(Math.round(targetCssWidth));

  const page = await pdfDoc.getPage(pageNum);
  const baseVp = page.getViewport({ scale: 1 });
  const cssScale = targetCssWidth / baseVp.width;
  const cssWidth = Math.round(baseVp.width * cssScale);
  const cssHeight = Math.round(baseVp.height * cssScale);

  shell.style.width = `${cssWidth}px`;
  shell.style.height = `${cssHeight}px`;

  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const viewport = page.getViewport({ scale: cssScale * dpr });

  let canvas = shell.querySelector('canvas') as HTMLCanvasElement | null;
  if (!canvas) {
    canvas = document.createElement('canvas');
    canvas.className = 'pdf-page-canvas';
    shell.prepend(canvas);
  }
  canvas.width = Math.max(1, Math.floor(viewport.width));
  canvas.height = Math.max(1, Math.floor(viewport.height));

  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  await page.render({ canvasContext: ctx, canvas, viewport }).promise;
}

async function layoutAndRenderPdfPages(): Promise<void> {
  const pdfDoc = activePdfDoc;
  if (!pdfDoc) return;

  const baseAvail = Math.max(240, elWordView.clientWidth - 28);
  const firstPage = await pdfDoc.getPage(1);
  const firstVp = firstPage.getViewport({ scale: 1 });

  if (state.wordZoomAuto) {
    state.wordZoom = Math.max(0.4, Math.min(1.5, baseAvail / firstVp.width));
    $('zoom-label').textContent = `${Math.round(state.wordZoom * 100)}%`;
  }
  const targetWidth = Math.max(220, Math.round(firstVp.width * state.wordZoom));

  if (pdfPageObserver) {
    pdfPageObserver.disconnect();
    pdfPageObserver = null;
  }

  const shells = Array.from(elWordPdfPages.querySelectorAll('.pdf-page-shell')) as HTMLElement[];
  if (shells.length === 0) {
    for (let i = 1; i <= pdfDoc.numPages; i++) {
      const shell = document.createElement('div');
      shell.className = 'pdf-page-shell';
      shell.dataset.pageNum = String(i);
      const ratio = firstVp.height / firstVp.width;
      shell.style.width = `${targetWidth}px`;
      shell.style.height = `${Math.round(targetWidth * ratio)}px`;

      const badge = document.createElement('div');
      badge.className = 'pdf-page-badge';
      badge.textContent = `${i} / ${pdfDoc.numPages}`;
      shell.appendChild(badge);
      elWordPdfPages.appendChild(shell);
      shells.push(shell);
    }
  } else {
    for (const shell of shells) {
      delete shell.dataset.renderedWidth;
      const ratio = firstVp.height / firstVp.width;
      shell.style.width = `${targetWidth}px`;
      shell.style.height = `${Math.round(targetWidth * ratio)}px`;
    }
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
    { root: elWordPdfWrap, rootMargin: '400px 0px' },
  );

  for (const shell of shells) {
    pdfPageObserver.observe(shell);
  }

  // Render first 2 pages eagerly
  for (let i = 0; i < Math.min(2, shells.length); i++) {
    await renderPdfPageShell(pdfDoc, i + 1, shells[i], targetWidth);
  }
}

async function loadWordPdf(): Promise<void> {
  if (!state.currentPath) return;
  const targetPath = state.currentPath;
  elWordPdfLoading.classList.remove('hidden');
  destroyPdfViewer();

  try {
    const [pdfEngine, buf] = await Promise.all([
      loadPdfEngine(),
      fetchBinary(
        `/api/pdf?path=${encodeURIComponent(targetPath)}&v=${state.currentMtimeMs || Date.now()}`,
      ),
    ]);
    if (state.currentPath !== targetPath || state.wordEngine !== 'pdf') return;

    const loadingTask = pdfEngine.getDocument({
      data: new Uint8Array(buf),
      cMapUrl: '/assets/cmaps/',
      cMapPacked: true,
      standardFontDataUrl: '/assets/standard_fonts/',
      httpHeaders: state.token ? { 'X-Sidecar-Token': state.token } : undefined,
    });
    activePdfTask = loadingTask;
    const pdfDoc = await loadingTask.promise;
    if (state.currentPath !== targetPath || state.wordEngine !== 'pdf') {
      try {
        loadingTask.destroy?.();
      } catch {}
      return;
    }
    activePdfDoc = pdfDoc;
    await layoutAndRenderPdfPages();
  } catch (err: any) {
    elWordPdfPages.innerHTML = `<div class="error-box" style="margin:24px auto;"><div class="error-title">Word 原版 PDF 渲染失败</div><div class="error-msg">${escapeHtml(err?.message || String(err))}</div></div>`;
  } finally {
    elWordPdfLoading.classList.add('hidden');
  }
}

async function renderWordView(): Promise<void> {
  showView('word');
  updateWordEngineButtons();

  elWordView.classList.toggle('pdf-active', state.wordEngine === 'pdf');
  elWordDocxWrap.classList.toggle('hidden', state.wordEngine !== 'docx');
  elWordReading.classList.toggle('hidden', state.wordEngine !== 'reading');
  elWordPdfWrap.classList.toggle('hidden', state.wordEngine !== 'pdf');

  if (state.wordEngine === 'pdf') {
    await loadWordPdf();
    return;
  }

  if (state.wordEngine === 'reading') {
    if (state.currentPath) {
      const cacheKey = `${state.currentPath}|${state.currentMtimeMs || 0}`;
      let cached = state.readingCache.get(cacheKey);
      if (!cached) {
        elWordReading.innerHTML = '<div class="empty-hint">正在提取纯净阅读文本…</div>';
        try {
          const res = await apiFetch(
            `/api/reading?path=${encodeURIComponent(state.currentPath)}`,
          );
          cached = { html: res.html, charCount: res.charCount };
          state.readingCache.set(cacheKey, cached);
        } catch (err: any) {
          elWordReading.innerHTML = `<div class="empty-hint">${escapeHtml(err?.message || '提取失败')}</div>`;
          return;
        }
      }
      elWordReading.innerHTML = cached.html;
    }
    applyWordZoom();
    return;
  }

  if (state.wordEngine === 'docx' && state.wordBuffer) {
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
      applyWordZoom();
    } catch {
      state.wordEngine = 'reading';
      await renderWordView();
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

function renderExcelPayload(payload: any): void {
  state.excelPayload = payload;
  showView('excel');

  $('excel-stats').textContent = `${payload.activeSheet || ''} · ${payload.rows.length}/${payload.totalRows}`;
  $('btn-excel-more').classList.toggle(
    'hidden',
    payload.offset + payload.rows.length >= payload.totalRows,
  );

  const mergeStart = new Map<string, { colspan: number; rowspan: number }>();
  const skipCells = new Set<string>();
  for (const m of payload.merges || []) {
    const key = `${m.s.r}:${m.s.c}`;
    mergeStart.set(key, {
      colspan: m.e.c - m.s.c + 1,
      rowspan: m.e.r - m.s.r + 1,
    });
    for (let r = m.s.r; r <= m.e.r; r++) {
      for (let c = m.s.c; c <= m.e.c; c++) {
        if (r !== m.s.r || c !== m.s.c) skipCells.add(`${r}:${c}`);
      }
    }
  }

  const filter = state.excelFilter.trim().toLowerCase();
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
    th.textContent = colIndexToLetter(c);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  elExcelTable.appendChild(thead);

  const tbody = document.createElement('tbody');
  for (let r = 0; r < payload.rows.length; r++) {
    const rowData: string[] = payload.rows[r];
    if (filter && !rowData.some((cell) => (cell || '').toLowerCase().includes(filter))) {
      continue;
    }
    const tr = document.createElement('tr');
    const rowNum = document.createElement('td');
    rowNum.className = 'row-num';
    rowNum.textContent = String((payload.offset || 0) + r + 1);
    tr.appendChild(rowNum);

    for (let c = 0; c < cols; c++) {
      const key = `${r}:${c}`;
      if (skipCells.has(key)) continue;
      const td = document.createElement('td');
      const val = rowData[c] ?? '';
      td.textContent = val;
      td.title = val;
      const merge = mergeStart.get(key);
      if (merge) {
        if (merge.colspan > 1) td.colSpan = merge.colspan;
        if (merge.rowspan > 1) td.rowSpan = merge.rowspan;
      }
      td.addEventListener('click', () => {
        if (val) {
          void navigator.clipboard?.writeText(val).catch(() => {});
          showToast(`已复制: ${val.slice(0, 40)}`);
        }
      });
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  elExcelTable.appendChild(tbody);

  elExcelTabs.innerHTML = '';
  for (const name of payload.sheetNames || []) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `sheet-tab${name === payload.activeSheet ? ' active' : ''}`;
    btn.textContent = name;
    btn.addEventListener('click', () => {
      if (state.currentPath) void loadLocalFile(state.currentPath, name);
    });
    elExcelTabs.appendChild(btn);
  }
}

function renderCurrentSlide(): void {
  const payload = state.pptPayload;
  if (!payload || !payload.slides || payload.slides.length === 0) return;

  const total = payload.slides.length;
  state.pptSlideIdx = Math.max(0, Math.min(state.pptSlideIdx, total - 1));
  const slide = payload.slides[state.pptSlideIdx];

  $('ppt-counter').textContent = `${slide.index}/${total}`;
  $('btn-ppt-view').textContent = state.pptOutlineMode ? '幻灯片' : '大纲';
  elPptSlideMode.classList.toggle('hidden', state.pptOutlineMode);
  elPptOutlineMode.classList.toggle('hidden', !state.pptOutlineMode);

  elPptCanvas.style.aspectRatio = String(payload.aspectRatio || 16 / 9);
  elPptCanvas.innerHTML = '';

  const baseScale = Math.max(0.55, Math.min(1.1, elPptCanvas.clientWidth / 760));

  for (const el of slide.elements) {
    const box = document.createElement('div');
    box.className = `ppt-el${el.isTitle ? ' ppt-el-title' : ''}`;
    box.style.left = `${el.x}%`;
    box.style.top = `${el.y}%`;
    box.style.width = `${el.w}%`;
    box.style.height = `${el.h}%`;

    if (el.type === 'image') {
      const img = document.createElement('img');
      img.src = el.dataUri;
      img.style.width = '100%';
      img.style.height = '100%';
      img.style.objectFit = 'contain';
      box.appendChild(img);
    } else if (el.type === 'table') {
      const table = document.createElement('table');
      el.rows.forEach((row: string[], idx: number) => {
        const tr = document.createElement('tr');
        row.forEach((cell: string) => {
          const cellEl = document.createElement(idx === 0 ? 'th' : 'td');
          cellEl.textContent = cell;
          tr.appendChild(cellEl);
        });
        table.appendChild(tr);
      });
      box.appendChild(table);
    } else if (el.type === 'text') {
      for (const p of el.paragraphs) {
        const pEl = document.createElement('div');
        if (p.align === 'ctr') pEl.style.textAlign = 'center';
        else if (p.align === 'r') pEl.style.textAlign = 'right';
        for (const run of p.runs) {
          const span = document.createElement('span');
          span.textContent = run.text;
          if (run.bold || el.isTitle) span.style.fontWeight = '700';
          if (run.color) span.style.color = run.color;
          const pt = run.fontSizePt || (el.isTitle ? 24 : 14);
          span.style.fontSize = `${Math.max(10, Math.round(pt * baseScale))}px`;
          pEl.appendChild(span);
        }
        box.appendChild(pEl);
      }
    }
    elPptCanvas.appendChild(box);
  }

  elPptNotesText.textContent = slide.notes || '(本页无演讲者备注)';
  elPptNotesPanel.classList.toggle('hidden', !state.pptShowNotes);

  elPptThumbs.querySelectorAll('.ppt-thumb').forEach((btn, idx) => {
    btn.classList.toggle('active', idx === state.pptSlideIdx);
  });
}

function renderPptPayload(payload: any, initialSlide?: number | null): void {
  state.pptPayload = payload;
  state.pptSlideIdx = initialSlide ? Math.max(0, initialSlide - 1) : 0;
  showView('ppt');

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

  renderCurrentSlide();
}

async function loadLocalFile(
  filePath: string,
  sheet?: string,
  offset = 0,
  initialSlide?: number | null,
  options?: { preserveScroll?: boolean; silent?: boolean },
): Promise<void> {
  const sameFile =
    state.currentPath &&
    state.currentPath.toLowerCase() === filePath.toLowerCase();
  const wordScrollTop = options?.preserveScroll ? elWordView.scrollTop : 0;
  const excelScrollWrap = $('excel-grid-wrap');
  const excelScrollTop = options?.preserveScroll ? excelScrollWrap.scrollTop : 0;

  if (!sameFile) {
    state.wordEngine = 'docx';
    state.wordZoomAuto = true;
    state.excelFilter = '';
    elSearchInput.value = '';
    elSearchHint.textContent = '';
  }

  state.currentPath = filePath;
  state.isLoading = true;
  if (!options?.silent) {
    elLoadingText.textContent = `正在打开 ${filePath.split(/[/\\]/).pop() || '文档'}…`;
    showView('loading');
  }

  try {
    const extLower = `.${filePath.split('.').pop()?.toLowerCase() || ''}`;
    const isLikelyWord = extLower === '.docx' || extLower === '.doc';

    if (isLikelyWord) {
      // Fast parallel binary streaming for Word (.docx/.doc) — zero base64, zero upfront mammoth!
      const encoded = encodeURIComponent(filePath);
      const [meta, rawBuf] = await Promise.all([
        apiFetch(`/api/meta?path=${encoded}`),
        fetchBinary(`/api/raw?path=${encoded}`),
      ]);
      state.currentPath = meta.path;
      state.currentName = meta.name;
      state.currentExt = meta.ext;
      state.currentKind = 'word';
      state.currentMtimeMs = meta.mtimeMs;
      state.wordBuffer = rawBuf;

      updateHeader(meta.name, meta.ext);
      updateWatchStatus();
      await renderWordView();
    } else {
      const query = new URLSearchParams({
        path: filePath,
        offset: String(offset),
        limit: '300',
      });
      if (sheet) query.set('sheet', sheet);
      const data = await apiFetch(`/api/load?${query.toString()}`);

      state.currentPath = data.path;
      state.currentName = data.name;
      state.currentExt = data.ext;
      state.currentKind = data.kind;
      state.currentMtimeMs = typeof data.mtimeMs === 'number' ? data.mtimeMs : null;
      if (Array.isArray(data.recent)) state.recent = data.recent;

      updateHeader(data.name, data.ext);
      updateWatchStatus();
      if (data.kind === 'excel') renderExcelPayload(data);
      else if (data.kind === 'ppt') renderPptPayload(data, initialSlide);
    }

    if (!options?.silent) {
      connectEventStream(state.currentPath);
    }
    if (options?.preserveScroll) {
      requestAnimationFrame(() => {
        elWordView.scrollTop = wordScrollTop;
        excelScrollWrap.scrollTop = excelScrollTop;
      });
    }
  } catch (err: any) {
    if (!options?.silent) {
      elErrorMsg.textContent = err?.message || String(err);
      elBtnErrExt.classList.toggle('hidden', !state.currentPath);
      showView('error');
    }
  } finally {
    state.isLoading = false;
  }
}

async function refreshCurrentDocument(silent = false): Promise<void> {
  if (!state.currentPath || state.isLoading) return;
  if (state.currentKind === 'word' && state.wordEngine === 'pdf') {
    state.currentMtimeMs = Date.now();
    await loadWordPdf();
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
  elLoadingText.textContent = `正在读取 ${file.name}…`;
  showView('loading');
  state.currentPath = null;
  state.currentName = file.name;
  state.currentExt = `.${file.name.split('.').pop()?.toLowerCase() || ''}`;
  state.wordEngine = 'docx';
  state.wordZoomAuto = true;

  try {
    const buf = await file.arrayBuffer();
    if (state.currentExt === '.docx') {
      state.currentKind = 'word';
      state.wordBuffer = buf;
      updateHeader(file.name, state.currentExt);
      await renderWordView();
      return;
    }

    const bytes = new Uint8Array(buf);
    let binary = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
    }
    const data = await apiFetch('/api/upload', {
      method: 'POST',
      body: JSON.stringify({ name: file.name, base64: btoa(binary) }),
    });
    state.currentKind = data.kind;
    updateHeader(data.name, data.ext);
    if (data.kind === 'excel') renderExcelPayload(data);
    else if (data.kind === 'ppt') renderPptPayload(data);
  } catch (err: any) {
    elErrorMsg.textContent = err?.message || String(err);
    elBtnErrExt.classList.add('hidden');
    showView('error');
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

// Host theme & workspace messages
window.addEventListener('message', (event) => {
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
  state.drawerFilter = (e.target as HTMLInputElement).value;
  renderFolderCollection($('drawer-body'), state.drawerFilter);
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

$('menu-browse').addEventListener('click', () => void triggerNativeBrowse());
$('menu-reveal').addEventListener('click', () => {
  elMoreMenu.classList.add('hidden');
  if (state.currentPath) {
    void apiFetch('/api/open-external', {
      method: 'POST',
      body: JSON.stringify({ path: state.currentPath, action: 'reveal' }),
    });
  }
});
$('menu-watch').addEventListener('click', () => {
  state.autoWatch = !state.autoWatch;
  updateWatchStatus();
  showToast(state.autoWatch ? '已开启实时监听' : '已暂停实时监听');
});
$('menu-home').addEventListener('click', () => {
  elMoreMenu.classList.add('hidden');
  state.currentPath = null;
  state.currentKind = null;
  updateHeader();
  showView('home');
  void refreshWorkspaceFiles();
});

elBtnRefresh.addEventListener('click', () => void refreshCurrentDocument(false));
elBtnOpenExt.addEventListener('click', () => {
  if (state.currentPath) {
    void apiFetch('/api/open-external', {
      method: 'POST',
      body: JSON.stringify({ path: state.currentPath, action: 'open' }),
    });
  }
});

// Floating search bar
elSearchToggle.addEventListener('click', () => {
  const willShow = elSearchBar.classList.contains('hidden');
  elSearchBar.classList.toggle('hidden', !willShow);
  if (willShow) elSearchInput.focus();
});
$('btn-search-close').addEventListener('click', () => {
  elSearchBar.classList.add('hidden');
  elSearchInput.value = '';
  elSearchHint.textContent = '';
  if (state.currentKind === 'excel') {
    state.excelFilter = '';
    if (state.excelPayload) renderExcelPayload(state.excelPayload);
  } else if (state.currentKind === 'word') {
    highlightTextInElement(
      state.wordEngine === 'reading' ? elWordReading : elWordDocxContainer,
      '',
    );
  }
});
elSearchInput.addEventListener('input', (e) => {
  const q = (e.target as HTMLInputElement).value;
  if (state.currentKind === 'excel') {
    state.excelFilter = q;
    if (state.excelPayload) renderExcelPayload(state.excelPayload);
    return;
  }
  const target =
    state.wordEngine === 'reading' ? elWordReading : elWordDocxContainer;
  const hits = highlightTextInElement(target, q);
  elSearchHint.textContent = q.trim() ? `${hits} 处` : '';
});

// Home controls
$('btn-home-browse').addEventListener('click', () => void triggerNativeBrowse());
$('btn-home-switcher').addEventListener('click', () => toggleDrawer(true));
$('btn-home-upload').addEventListener('click', () => $('file-input').click());
$('btn-home-add-folder').addEventListener('click', () => void triggerAddFolder());
$('file-input').addEventListener('change', (e) => {
  const file = (e.target as HTMLInputElement).files?.[0];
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

elBtnErrExt.addEventListener('click', () => {
  if (state.currentPath) {
    void apiFetch('/api/open-external', {
      method: 'POST',
      body: JSON.stringify({ path: state.currentPath, action: 'open' }),
    });
  }
});
$('btn-err-home').addEventListener('click', () => {
  state.currentPath = null;
  state.currentKind = null;
  updateHeader();
  showView('home');
  void refreshWorkspaceFiles();
});

// Word modes & zoom
$('mode-docx').addEventListener('click', () => {
  state.wordEngine = 'docx';
  void renderWordView();
});
$('mode-pdf').addEventListener('click', () => {
  state.wordEngine = 'pdf';
  void renderWordView();
});
$('mode-reading').addEventListener('click', () => {
  state.wordEngine = 'reading';
  void renderWordView();
});

$('btn-zoom-out').addEventListener('click', () => {
  state.wordZoomAuto = false;
  state.wordZoom = Math.max(0.4, +(state.wordZoom - 0.1).toFixed(2));
  applyWordZoom();
});
$('btn-zoom-fit').addEventListener('click', () => {
  state.wordZoomAuto = true;
  applyWordZoom();
});
$('btn-zoom-in').addEventListener('click', () => {
  state.wordZoomAuto = false;
  state.wordZoom = Math.min(2, +(state.wordZoom + 0.1).toFixed(2));
  applyWordZoom();
});

// Excel pagination
$('btn-excel-more').addEventListener('click', () => {
  if (state.currentPath && state.excelPayload) {
    const nextOffset = state.excelPayload.offset + state.excelPayload.rows.length;
    void loadLocalFile(
      state.currentPath,
      state.excelPayload.activeSheet,
      nextOffset,
    );
  }
});

// PPT controls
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
$('btn-ppt-view').addEventListener('click', () => {
  state.pptOutlineMode = !state.pptOutlineMode;
  renderCurrentSlide();
});
document.addEventListener('keydown', (e) => {
  if (elPptView.classList.contains('hidden')) return;
  const target = e.target as HTMLElement | null;
  if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA' || target.isContentEditable)) {
    return;
  }
  if (e.key === 'ArrowLeft') {
    state.pptSlideIdx--;
    renderCurrentSlide();
  } else if (e.key === 'ArrowRight') {
    state.pptSlideIdx++;
    renderCurrentSlide();
  }
});

async function bootstrap(): Promise<void> {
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
  connectEventStream(null);
  void refreshWorkspaceFiles();
}

void bootstrap();
