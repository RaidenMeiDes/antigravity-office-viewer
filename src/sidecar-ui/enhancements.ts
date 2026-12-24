export interface FeatureSettings {
  customContextMenu: boolean;
  selectionToolbar: boolean;
  syncTabTitle: boolean;
  rememberProgress: boolean;
}

export interface ReadingProgressEntry {
  wordScrollTop?: number;
  pdfScrollTop?: number;
  pdfPage?: number;
  pptSlideIdx?: number;
  excelSheet?: string;
  excelScrollTop?: number;
  updatedAt: number;
}

export interface ContextMenuItem {
  type?: 'item' | 'divider' | 'submenu';
  label?: string;
  icon?: string;
  hint?: string;
  disabled?: boolean;
  onClick?: () => void;
  children?: ContextMenuItem[];
}

export interface OutlineItem {
  id?: string;
  title: string;
  level: number;
  meta?: string;
  active?: boolean;
  onSelect: () => void;
}

export const FEATURES_STORAGE_KEY = 'office-viewer:features';
export const PROGRESS_STORAGE_KEY = 'office-viewer:progress';
export const MAX_PROGRESS_ENTRIES = 60;
const MAX_SELECTION_COMMENT_CHARS = 2000;

export const DEFAULT_FEATURE_SETTINGS: FeatureSettings = {
  customContextMenu: true,
  selectionToolbar: true,
  syncTabTitle: true,
  rememberProgress: true,
};

export const AI_QUICK_PRESETS = [
  {
    id: 'explain',
    icon: '💡',
    label: '解释含义',
    prompt: '请结合上下文通俗准确地解释这段内容：',
  },
  {
    id: 'translate',
    icon: '🌐',
    label: '翻译为中文',
    prompt: '请将这段内容准确、自然地翻译为中文：',
  },
  {
    id: 'polish',
    icon: '✍️',
    label: '润色改写',
    prompt: '请优化润色这段文字，使其表达更流畅清晰、专业得体：',
  },
  {
    id: 'summarize',
    icon: '📝',
    label: '精简总结',
    prompt: '请提炼这段内容的核心要点并精简总结：',
  },
  {
    id: 'proofread',
    icon: '🩺',
    label: '检查纠错并给出修改建议',
    prompt: '请检查这段内容是否存在事实、逻辑、语法或表达问题，并给出具体修改建议：',
  },
] as const;

export type UiStateKey = 'features' | 'progress' | 'prefs';
type RemoteStateSaver = (key: UiStateKey, value: Record<string, unknown>) => void;
let remoteStateSaver: RemoteStateSaver | null = null;

/** Registers a write-through saver so state survives Sidecar port / origin changes. */
export function setRemoteStateSaver(fn: RemoteStateSaver | null): void {
  remoteStateSaver = fn;
}

export function notifyRemoteState(
  key: UiStateKey,
  value: Record<string, unknown>,
): void {
  if (!remoteStateSaver) return;
  try {
    remoteStateSaver(key, value);
  } catch {}
}

function isPlainObject(v: unknown): v is Record<string, any> {
  return Boolean(v) && typeof v === 'object' && !Array.isArray(v);
}

function readLocalJsonObject(storageKey: string): Record<string, any> {
  try {
    const raw = window.localStorage.getItem(storageKey);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return isPlainObject(parsed) ? parsed : {};
  } catch {
    return {};
  }
}

function writeLocalJson(storageKey: string, value: unknown): void {
  try {
    window.localStorage.setItem(storageKey, JSON.stringify(value));
  } catch {}
}

function trimProgressMap(map: Record<string, ReadingProgressEntry>): void {
  const keys = Object.keys(map);
  if (keys.length <= MAX_PROGRESS_ENTRIES) return;
  keys.sort((a, b) => (map[b]?.updatedAt || 0) - (map[a]?.updatedAt || 0));
  for (const staleKey of keys.slice(MAX_PROGRESS_ENTRIES)) {
    delete map[staleKey];
  }
}

/**
 * Merges server-persisted UI state into localStorage (server wins for settings,
 * newest-entry wins for reading progress). Returns keys whose merged value
 * differs from the server copy and should be pushed back.
 */
export function mergeServerUiState(
  remote: unknown,
  prefsStorageKey: string,
): UiStateKey[] {
  const server = isPlainObject(remote) ? remote : {};
  const toPush: UiStateKey[] = [];
  const pairs: Array<[UiStateKey, string]> = [
    ['features', FEATURES_STORAGE_KEY],
    ['prefs', prefsStorageKey],
  ];
  for (const [key, storageKey] of pairs) {
    const srv = isPlainObject(server[key]) ? server[key] : {};
    const merged = { ...readLocalJsonObject(storageKey), ...srv };
    writeLocalJson(storageKey, merged);
    if (JSON.stringify(merged) !== JSON.stringify(srv)) toPush.push(key);
  }

  const srvProgress = isPlainObject(server.progress) ? server.progress : {};
  const mergedProgress: Record<string, ReadingProgressEntry> = {};
  for (const [k, v] of Object.entries(srvProgress)) {
    if (isPlainObject(v)) mergedProgress[k] = v as ReadingProgressEntry;
  }
  for (const [k, v] of Object.entries(readLocalJsonObject(PROGRESS_STORAGE_KEY))) {
    if (!isPlainObject(v)) continue;
    const prev = mergedProgress[k];
    if (!prev || (Number(v.updatedAt) || 0) > (Number(prev.updatedAt) || 0)) {
      mergedProgress[k] = v as ReadingProgressEntry;
    }
  }
  trimProgressMap(mergedProgress);
  writeLocalJson(PROGRESS_STORAGE_KEY, mergedProgress);
  if (JSON.stringify(mergedProgress) !== JSON.stringify(srvProgress)) {
    toPush.push('progress');
  }
  return toPush;
}

export function readLocalUiState(
  key: UiStateKey,
  prefsStorageKey: string,
): Record<string, unknown> {
  const storageKey =
    key === 'features'
      ? FEATURES_STORAGE_KEY
      : key === 'progress'
        ? PROGRESS_STORAGE_KEY
        : prefsStorageKey;
  return readLocalJsonObject(storageKey);
}

export function loadFeatureSettings(): FeatureSettings {
  try {
    const raw = window.localStorage.getItem(FEATURES_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_FEATURE_SETTINGS };
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') {
      return { ...DEFAULT_FEATURE_SETTINGS };
    }
    return {
      customContextMenu: parsed.customContextMenu !== false,
      selectionToolbar: parsed.selectionToolbar !== false,
      syncTabTitle: parsed.syncTabTitle !== false,
      rememberProgress: parsed.rememberProgress !== false,
    };
  } catch {
    return { ...DEFAULT_FEATURE_SETTINGS };
  }
}

export function saveFeatureSettings(
  patch: Partial<FeatureSettings>,
): FeatureSettings {
  const merged: FeatureSettings = { ...loadFeatureSettings(), ...patch };
  writeLocalJson(FEATURES_STORAGE_KEY, merged);
  notifyRemoteState('features', { ...merged });
  return merged;
}

export function normalizeProgressKey(filePath: string): string {
  const trimmed = String(filePath || '').trim();
  if (/^[a-zA-Z]:[\\/]/.test(trimmed)) {
    return trimmed.replace(/\//g, '\\').toLowerCase();
  }
  return trimmed;
}

function readProgressMap(): Record<string, ReadingProgressEntry> {
  try {
    const raw = window.localStorage.getItem(PROGRESS_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object'
      ? (parsed as Record<string, ReadingProgressEntry>)
      : {};
  } catch {
    return {};
  }
}

export function loadReadingProgress(
  filePath: string,
): ReadingProgressEntry | null {
  const key = normalizeProgressKey(filePath);
  if (!key) return null;
  const map = readProgressMap();
  const entry = map[key];
  return entry && typeof entry === 'object' ? entry : null;
}

export function saveReadingProgress(
  filePath: string,
  patch: Partial<ReadingProgressEntry>,
): void {
  const key = normalizeProgressKey(filePath);
  if (!key) return;
  try {
    const map = readProgressMap();
    const prev = map[key] && typeof map[key] === 'object' ? map[key] : undefined;
    map[key] = {
      ...prev,
      ...patch,
      updatedAt: Date.now(),
    };
    trimProgressMap(map);
    writeLocalJson(PROGRESS_STORAGE_KEY, map);
    notifyRemoteState('progress', map as Record<string, unknown>);
  } catch {}
}

export function pathToFileUri(filePath: string): string {
  const slashPath = String(filePath || '').trim().replace(/\\/g, '/');
  if (!slashPath) return 'file:///';
  // UNC share: \\server\share\a.docx -> file://server/share/a.docx
  const uncM = slashPath.match(/^\/\/([^/]+)\/(.*)$/);
  if (uncM) {
    return `file://${uncM[1]}/${uncM[2].split('/').map(encodeURIComponent).join('/')}`;
  }
  const parts = slashPath.split('/');
  const encodedParts = parts.map((seg, idx) => {
    if (idx === 0 && /^[a-zA-Z]:$/.test(seg)) return seg;
    return encodeURIComponent(seg);
  });
  const joined = encodedParts.join('/');
  return joined.startsWith('/') ? `file://${joined}` : `file:///${joined}`;
}

export function buildSidecarViewLink(
  filePath: string,
  opts?: { sheet?: string; slide?: number },
): string {
  let url = `sidecar://office-viewer/viewer/ui.html?path=${encodeURIComponent(filePath)}`;
  if (opts?.sheet) {
    url += `&sheet=${encodeURIComponent(opts.sheet)}`;
  }
  if (typeof opts?.slide === 'number' && Number.isInteger(opts.slide) && opts.slide > 0) {
    url += `&slide=${opts.slide}`;
  }
  return url;
}

export function syncHostTabTitle(
  fileName: string | null,
  enabled: boolean,
): void {
  try {
    const fn = (window as any)?.sidecar?.ui?.setTabTitle;
    if (typeof fn === 'function') {
      fn(enabled && fileName ? fileName : null);
    }
  } catch {}
}

export function formatCitationText(
  selection: string,
  sourceLabel: string,
  filePath?: string | null,
): string {
  const quoted = String(selection || '')
    .trim()
    .replace(/\r?\n/g, '\n> ');
  const pathSuffix = filePath ? ` (${filePath})` : '';
  return `> ${quoted}\n\n— 来源：${sourceLabel}${pathSuffix}`;
}

export async function submitArtifactComment(params: {
  filePath?: string | null;
  fileName: string;
  locationLabel?: string;
  selection: string;
  comment: string;
  sheet?: string;
  slide?: number;
  copyFn: (text: string) => Promise<boolean>;
}): Promise<'host' | 'host+clipboard' | 'clipboard' | 'failed'> {
  const rawSel = String(params.selection || '').trim();
  const trimmedSel =
    rawSel.length > MAX_SELECTION_COMMENT_CHARS
      ? `${rawSel.slice(0, MAX_SELECTION_COMMENT_CHARS)}…`
      : rawSel;
  const pageTitle = params.locationLabel
    ? `${params.fileName} · ${params.locationLabel}`
    : params.fileName;
  const uri = params.filePath
    ? pathToFileUri(params.filePath)
    : `untitled://${encodeURIComponent(params.fileName || 'document')}`;
  const sidecarViewLink = params.filePath
    ? buildSidecarViewLink(params.filePath, {
        sheet: params.sheet,
        slide: params.slide,
      })
    : undefined;

  const sidecarApi = (window as any)?.sidecar;
  const sidecarUi = sidecarApi?.ui;
  const fallbackText = `${params.comment}\n\n${formatCitationText(trimmedSel, pageTitle, params.filePath)}`;
  if (
    typeof window !== 'undefined' &&
    window.parent !== window &&
    typeof sidecarUi?.addArtifactComment === 'function'
  ) {
    let posted = false;
    try {
      sidecarUi.addArtifactComment({
        id: `ov-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        uri,
        pageTitle,
        selection: trimmedSel,
        comment: params.comment,
        ...(sidecarViewLink ? { sidecarViewLink } : {}),
      });
      posted = true;
    } catch {}
    if (posted) {
      // Fire-and-forget postMessage: without a bound conversation (e.g. full-page
      // sidebar view) the host may silently drop it, so also copy as a safety net.
      if (sidecarApi?.conversationId) return 'host';
      const copied = await params.copyFn(fallbackText);
      return copied ? 'host+clipboard' : 'host';
    }
  }

  const copied = await params.copyFn(fallbackText);
  return copied ? 'clipboard' : 'failed';
}

const submenuOpeners = new WeakMap<HTMLElement, () => void>();

function focusableMenuItems(container: Element): HTMLButtonElement[] {
  return Array.from(container.children).flatMap((child) => {
    if (child.matches('button.ctx-item')) return [child as HTMLButtonElement];
    if (child.classList.contains('ctx-submenu-wrap')) {
      const b = child.querySelector(':scope > button.ctx-item');
      return b ? [b as HTMLButtonElement] : [];
    }
    return [];
  }).filter((b) => !b.disabled);
}

function handleMenuKeydown(
  menuEl: HTMLElement,
  e: KeyboardEvent,
  onClose: () => void,
): void {
  if (e.key === 'Tab') {
    e.preventDefault();
    onClose();
    return;
  }
  const active = document.activeElement as HTMLElement | null;
  if (!active || !menuEl.contains(active)) return;
  const container = (active.closest('.ctx-submenu') as HTMLElement | null) || menuEl;
  const items = focusableMenuItems(container);
  const idx = items.indexOf(active as HTMLButtonElement);
  const focusAt = (i: number) => {
    if (items.length === 0) return;
    items[(i + items.length) % items.length].focus({ preventScroll: false });
  };
  if (e.key === 'ArrowDown') {
    e.preventDefault();
    focusAt(idx + 1);
  } else if (e.key === 'ArrowUp') {
    e.preventDefault();
    focusAt(idx < 0 ? items.length - 1 : idx - 1);
  } else if (e.key === 'Home') {
    e.preventDefault();
    focusAt(0);
  } else if (e.key === 'End') {
    e.preventDefault();
    focusAt(items.length - 1);
  } else if (e.key === 'ArrowRight' && active.getAttribute('aria-haspopup')) {
    e.preventDefault();
    submenuOpeners.get(active)?.();
    const sub = active.parentElement?.querySelector('.ctx-submenu');
    if (sub) focusableMenuItems(sub)[0]?.focus();
  } else if (e.key === 'ArrowLeft' && container !== menuEl) {
    e.preventDefault();
    container.classList.add('hidden');
    (container.parentElement?.querySelector(':scope > button.ctx-item') as HTMLElement | null)?.focus();
  }
}

/** True when (x, y) lies on the current text selection, so right-clicks elsewhere ignore stale selections. */
export function isPointInsideSelection(x: number, y: number, pad = 8): boolean {
  const sel = window.getSelection();
  if (!sel || sel.isCollapsed || sel.rangeCount === 0) return false;
  for (let i = 0; i < sel.rangeCount; i++) {
    const rects = sel.getRangeAt(i).getClientRects();
    for (let j = 0; j < rects.length; j++) {
      const r = rects[j];
      if (
        x >= r.left - pad &&
        x <= r.right + pad &&
        y >= r.top - pad &&
        y <= r.bottom + pad
      ) {
        return true;
      }
    }
  }
  return false;
}

function buildMenuItemsDom(
  container: HTMLElement,
  items: ContextMenuItem[],
  onClose: () => void,
  rootMenuEl: HTMLElement,
): void {
  const clearOtherFocus = (selfBtn: HTMLElement) => {
    const active = document.activeElement as HTMLElement | null;
    if (
      active &&
      active !== selfBtn &&
      active.matches('button.ctx-item') &&
      rootMenuEl.contains(active)
    ) {
      rootMenuEl.focus({ preventScroll: true });
    }
  };

  for (const item of items) {
    if (item.type === 'divider') {
      const div = document.createElement('div');
      div.className = 'ctx-divider';
      container.appendChild(div);
      continue;
    }

    if (item.type === 'submenu') {
      const wrap = document.createElement('div');
      wrap.className = 'ctx-submenu-wrap';

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'ctx-item';
      btn.setAttribute('role', 'menuitem');
      btn.setAttribute('aria-haspopup', 'menu');

      const labelSpan = document.createElement('span');
      labelSpan.className = 'ctx-item-label';
      labelSpan.textContent = `${item.icon ? `${item.icon} ` : ''}${item.label || ''}`;
      btn.appendChild(labelSpan);

      const arrow = document.createElement('span');
      arrow.className = 'ctx-item-hint';
      arrow.textContent = '▸';
      btn.appendChild(arrow);

      const sub = document.createElement('div');
      sub.className = 'ctx-submenu hidden';
      sub.setAttribute('role', 'menu');
      buildMenuItemsDom(sub, item.children || [], onClose, rootMenuEl);

      let hideTimer: number | null = null;
      const openSub = () => {
        if (hideTimer !== null) {
          window.clearTimeout(hideTimer);
          hideTimer = null;
        }
        // Close sibling submenus first
        container.querySelectorAll('.ctx-submenu').forEach((other) => {
          if (other !== sub) other.classList.add('hidden');
        });
        sub.classList.remove('hidden');
        sub.style.left = '0px';
        sub.style.top = '0px';
        const btnRect = btn.getBoundingClientRect();
        const subRect = sub.getBoundingClientRect();
        let left = btnRect.right + 4;
        if (left + subRect.width + 8 > window.innerWidth) {
          const leftCandidate = btnRect.left - subRect.width - 4;
          left =
            leftCandidate >= 8
              ? leftCandidate
              : Math.max(8, window.innerWidth - subRect.width - 8);
        }
        const maxTop = Math.max(8, window.innerHeight - subRect.height - 8);
        const top = Math.max(8, Math.min(btnRect.top - 4, maxTop));
        sub.style.left = `${Math.round(left)}px`;
        sub.style.top = `${Math.round(top)}px`;
      };
      const scheduleHide = () => {
        if (hideTimer !== null) window.clearTimeout(hideTimer);
        hideTimer = window.setTimeout(() => {
          sub.classList.add('hidden');
          hideTimer = null;
        }, 140);
      };

      wrap.addEventListener('mouseenter', () => {
        clearOtherFocus(btn);
        openSub();
      });
      wrap.addEventListener('mouseleave', scheduleHide);
      submenuOpeners.set(btn, openSub);
      btn.addEventListener('click', (e) => {
        e.preventDefault();
        if (sub.classList.contains('hidden')) openSub();
        else sub.classList.add('hidden');
      });

      wrap.appendChild(btn);
      wrap.appendChild(sub);
      container.appendChild(wrap);
      continue;
    }

    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = `ctx-item${item.disabled ? ' disabled' : ''}`;
    btn.setAttribute('role', 'menuitem');
    btn.disabled = Boolean(item.disabled);

    const labelSpan = document.createElement('span');
    labelSpan.className = 'ctx-item-label';
    labelSpan.textContent = `${item.icon ? `${item.icon} ` : ''}${item.label || ''}`;
    btn.appendChild(labelSpan);

    if (item.hint) {
      const hintSpan = document.createElement('span');
      hintSpan.className = 'ctx-item-hint';
      hintSpan.textContent = item.hint;
      btn.appendChild(hintSpan);
    }

    if (!item.disabled && item.onClick) {
      btn.addEventListener('mouseenter', () => clearOtherFocus(btn));
      btn.addEventListener('click', () => {
        onClose();
        item.onClick?.();
      });
    }
    container.appendChild(btn);
  }
}

export function renderContextMenu(
  menuEl: HTMLElement,
  items: ContextMenuItem[],
  clientX: number,
  clientY: number,
  onClose: () => void,
): void {
  menuEl.innerHTML = '';
  buildMenuItemsDom(menuEl, items, onClose, menuEl);

  const footer = document.createElement('div');
  footer.className = 'ctx-footer-hint';
  footer.textContent = 'Shift + 右键：呼出原生 / 第三方右键菜单';
  menuEl.appendChild(footer);

  menuEl.onscroll = () => {
    menuEl.querySelectorAll('.ctx-submenu').forEach((s) => s.classList.add('hidden'));
  };

  menuEl.classList.remove('hidden');
  menuEl.style.left = '0px';
  menuEl.style.top = '0px';

  const rect = menuEl.getBoundingClientRect();
  const maxX = Math.max(8, window.innerWidth - rect.width - 8);
  const maxY = Math.max(8, window.innerHeight - rect.height - 8);
  const left = Math.max(8, Math.min(clientX, maxX));
  const top = Math.max(8, Math.min(clientY, maxY));
  menuEl.style.left = `${Math.round(left)}px`;
  menuEl.style.top = `${Math.round(top)}px`;

  menuEl.tabIndex = -1;
  menuEl.onkeydown = (e) => handleMenuKeydown(menuEl, e, onClose);
  menuEl.focus({ preventScroll: true });
}

const HEADING_NUM_RE =
  /^([一二三四五六七八九十]+[、.]\s*\S|\d+(\.\d+){0,2}\s+\S|第[一二三四五六七八九十\d]+[章节部分])/;

function flashJumpTarget(el: HTMLElement): void {
  el.scrollIntoView({ behavior: 'smooth', block: 'start' });
  el.classList.remove('outline-jump-flash');
  void el.offsetWidth;
  el.classList.add('outline-jump-flash');
  window.setTimeout(() => {
    el.classList.remove('outline-jump-flash');
  }, 950);
}

export function extractWordOutlineItems(
  container: HTMLElement,
  mode: 'docx' | 'reading',
): OutlineItem[] {
  const items: OutlineItem[] = [];
  const seen = new Set<HTMLElement>();

  const pushEl = (el: HTMLElement, title: string, level: number) => {
    if (seen.has(el) || items.length >= 200) return;
    for (const prev of seen) {
      if (prev.contains(el)) return;
    }
    seen.add(el);
    items.push({
      title,
      level: Math.max(1, Math.min(4, level)),
      onSelect: () => flashJumpTarget(el),
    });
  };

  if (mode === 'reading') {
    container.querySelectorAll('h1, h2, h3, h4').forEach((node) => {
      const el = node as HTMLElement;
      const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
      if (!text || text.length > 140) return;
      const level = Number(el.tagName.slice(1)) || 1;
      pushEl(el, text, level);
    });
    return items;
  }

  container
    .querySelectorAll('h1, h2, h3, h4, p[class*="heading" i], p[class*="title" i]')
    .forEach((node) => {
      const el = node as HTMLElement;
      if (el.closest('table')) return;
      if (/\btoc\b|docx_toc/i.test(String(el.className || ''))) return;
      const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
      if (!text || text.length > 120) return;
      let level = 1;
      const tagM = el.tagName.match(/^H([1-4])$/i);
      const clsM = String(el.className || '').match(/heading[-_\s]?([1-4])/i);
      if (tagM) level = Number(tagM[1]);
      else if (clsM) level = Number(clsM[1]);
      pushEl(el, text, level);
    });

  if (items.length >= 2) return items;

  container.querySelectorAll('p').forEach((node) => {
    const el = node as HTMLElement;
    if (el.closest('table')) return;
    const text = (el.textContent || '').replace(/\s+/g, ' ').trim();
    if (text.length < 2 || text.length > 80) return;

    const firstSpan = Array.from(el.querySelectorAll('span')).find(
      (s) => (s.textContent || '').trim().length > 0,
    ) as HTMLElement | undefined;
    let isStyledHeading = false;
    let level = 2;
    if (firstSpan) {
      const cs = window.getComputedStyle(firstSpan);
      const fontSize = parseFloat(cs.fontSize || '0') || 0;
      const weight = parseInt(cs.fontWeight || '400', 10) || 400;
      if (fontSize >= 18 && weight >= 600) {
        isStyledHeading = true;
        level = fontSize >= 22 ? 1 : 2;
      }
    }
    if (isStyledHeading || HEADING_NUM_RE.test(text)) {
      if (!isStyledHeading) {
        const dotCount = (text.match(/^\d+(\.\d+)*/)?.[0] || '').split('.').length;
        level = /^第/.test(text) ? 1 : Math.min(3, Math.max(1, dotCount));
      }
      pushEl(el, text, level);
    }
  });

  return items;
}
