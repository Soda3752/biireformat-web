import {icon, type IconName} from './icons';
import {BANK_COLLECT_TAB_ID, hiddenRecordIds, isHiddenByRecord, viewOfHash} from './tab-views';

export interface TabDefinition {
  id: string;
  label: string;
  icon: IconName;
  hash: string;
  hidden?: boolean;
}

export const TABS: readonly TabDefinition[] = [
  { id: 'bill', label: '帳單', icon: 'receipt', hash: '#bill' },
  { id: 'overview', label: '明細', icon: 'list', hash: '#overview' },
    {id: BANK_COLLECT_TAB_ID, label: '對帳催款', icon: 'bank', hash: '#bank-v2'},
    {id: 'daily', label: '單日數量', icon: 'clipboard-list', hash: '#daily'},
    {id: 'cash-stores', label: '現金店家統計', icon: 'cash', hash: '#cash-stores'},
    {id: 'handfill', label: '生成手填本', icon: 'document', hash: '#handfill'},
    {id: 'handfill-transfer', label: '手填本搬移', icon: 'transfer', hash: '#handfill-transfer'},
    {id: 'sf-shipping', label: '順豐託運單', icon: 'truck', hash: '#sf-shipping'},
    {id: 'invoice', label: '二聯發票', icon: 'document', hash: '#invoice'},
  {id: 'analytics', label: '數據分析', icon: 'chart', hash: '#analytics', hidden: true},
    {
        id: 'cross-month-analytics',
        label: '跨月數據分析',
        icon: 'calendar',
        hash: '#cross-month-analytics',
        hidden: true
    },
    {id: 'expense', label: '支出', icon: 'receipt', hash: '#expense', hidden: true},
    {id: 'settings', label: '設定', icon: 'settings', hash: '#settings'},
] as const;

const DEFAULT_TAB_ID = 'bill';

/** 已移除分頁的舊網址 → 現在的分頁（代送費已併入帳單頁；舊「對帳」改用「對帳催款」的對帳那一邊）。 */
const LEGACY_HASH_TAB: Readonly<Record<string, string>> = {'#delivery': 'bill', '#bank': BANK_COLLECT_TAB_ID};

const REVEALED_STORAGE_KEY = 'revealed-hidden-tabs';

const revealedHiddenTabs = loadRevealedFromStorage();

function loadRevealedFromStorage(): Set<string> {
  try {
    const raw = localStorage.getItem(REVEALED_STORAGE_KEY);
    const arr = raw ? JSON.parse(raw) : [];
    const validIds = new Set(TABS.filter((t) => t.hidden).map((t) => t.id));
    return new Set(
      Array.isArray(arr) ? arr.filter((x) => typeof x === 'string' && validIds.has(x)) : []
    );
  } catch {
    return new Set();
  }
}

function persistRevealed(): void {
  try {
    localStorage.setItem(REVEALED_STORAGE_KEY, JSON.stringify([...revealedHiddenTabs]));
  } catch (err) {
    console.warn('[tabs] persist revealed hidden tabs failed', err);
  }
}

function isTabVisible(tab: TabDefinition): boolean {
  return !tab.hidden || revealedHiddenTabs.has(tab.id);
}

// ============================================================================
// 使用者自訂「左側選單顯示」：存「隱藏清單」，新加的分頁預設顯示。
// 只影響側邊欄是否列出，網址 hash 直接指向被隱藏的分頁仍可正常開啟。
// ============================================================================

const SIDEBAR_HIDDEN_STORAGE_KEY = 'bii.sidebar.hidden';
/** 固定顯示、不能隱藏的分頁（避免藏掉後找不到設定）。 */
const ALWAYS_VISIBLE_TAB_IDS: ReadonlySet<string> = new Set(['settings']);

const userHiddenTabs = loadUserHiddenFromStorage();
const sidebarListeners = new Set<() => void>();

function loadUserHiddenFromStorage(): Set<string> {
  try {
    const raw = localStorage.getItem(SIDEBAR_HIDDEN_STORAGE_KEY);
    const arr = raw ? JSON.parse(raw) : [];
    return new Set(
      Array.isArray(arr)
        ? arr.filter((x) => typeof x === 'string' && !ALWAYS_VISIBLE_TAB_IDS.has(x))
        : [],
    );
  } catch {
    return new Set();
  }
}

function persistUserHidden(): void {
  try {
    localStorage.setItem(SIDEBAR_HIDDEN_STORAGE_KEY, JSON.stringify([...userHiddenTabs]));
  } catch (err) {
    console.warn('[tabs] persist sidebar hidden tabs failed', err);
  }
}

function notifySidebarChange(): void {
  for (const cb of sidebarListeners) {
    try {
      cb();
    } catch (err) {
      console.error('[tabs] sidebar listener failed', err);
    }
  }
}

/** 側邊欄內容有變動（使用者勾選、隱藏功能解鎖/收起）時通知。回傳取消訂閱函式。 */
export function onSidebarChange(cb: () => void): () => void {
  sidebarListeners.add(cb);
  return () => {
    sidebarListeners.delete(cb);
  };
}

export function isTabLockedVisible(tabId: string): boolean {
  return ALWAYS_VISIBLE_TAB_IDS.has(tabId);
}

export function isTabUserHidden(tabId: string): boolean {
  return !ALWAYS_VISIBLE_TAB_IDS.has(tabId) && isHiddenByRecord(tabId, userHiddenTabs);
}

export function setTabUserHidden(tabId: string, hidden: boolean): void {
  if (ALWAYS_VISIBLE_TAB_IDS.has(tabId)) return;
  if (hidden === isTabUserHidden(tabId)) return;
  for (const id of hiddenRecordIds(tabId)) {
    if (hidden) userHiddenTabs.add(id);
    else userHiddenTabs.delete(id);
  }
  persistUserHidden();
  notifySidebarChange();
}

/** 設定頁「左側選單顯示」要列出的分頁：依側邊欄順序，未解鎖的隱藏功能不列。 */
export function listConfigurableTabs(): TabDefinition[] {
  return TABS.filter((t) => isTabVisible(t));
}

export function revealHiddenTab(tabId: string): boolean {
  const tab = TABS.find((t) => t.id === tabId);
  if (!tab || !tab.hidden || revealedHiddenTabs.has(tabId)) return false;
  revealedHiddenTabs.add(tabId);
  persistRevealed();
  notifySidebarChange();
  return true;
}

export function hideHiddenTab(tabId: string): boolean {
  const tab = TABS.find((t) => t.id === tabId);
  if (!tab || !tab.hidden || !revealedHiddenTabs.has(tabId)) return false;
  revealedHiddenTabs.delete(tabId);
  persistRevealed();
  notifySidebarChange();
  return true;
}

export function isHiddenTabRevealed(tabId: string): boolean {
  return revealedHiddenTabs.has(tabId);
}

export function renderSideNav(host: HTMLElement, onSelect: (tabId: string) => void): void {
  host.innerHTML = '';
  for (const tab of TABS) {
    if (!isTabVisible(tab) || isTabUserHidden(tab.id)) continue;
    const item = document.createElement('button');
    item.type = 'button';
    item.className = 'sidenav-item';
    item.setAttribute('role', 'tab');
    item.setAttribute('aria-selected', 'false');
    item.dataset.tabId = tab.id;
    item.innerHTML = `
      <span class="sidenav-item-icon">${icon(tab.icon, 18)}</span>
      <span>${tab.label}</span>
    `;
    item.addEventListener('click', () => onSelect(tab.id));
    host.appendChild(item);
  }
}

export function setActiveTab(navHost: HTMLElement, panelHost: HTMLElement, tabId: string): void {
  navHost.querySelectorAll<HTMLElement>('.sidenav-item').forEach((el) => {
    el.setAttribute('aria-selected', el.dataset.tabId === tabId ? 'true' : 'false');
  });
  panelHost.querySelectorAll<HTMLElement>('.tab-panel').forEach((el) => {
    el.classList.toggle('is-active', el.dataset.tabId === tabId);
  });
}

export function resolveInitialTab(): string {
  const hash = window.location.hash;
  const found = TABS.find((t) => t.hash === hash || (t.id === BANK_COLLECT_TAB_ID && viewOfHash(hash) !== null));
  if (found && isTabVisible(found)) return found.id;
  if (LEGACY_HASH_TAB[hash]) return LEGACY_HASH_TAB[hash];
  return DEFAULT_TAB_ID;
}

/** 目前是已移除分頁的舊網址時，直接換成現在分頁的網址（不留上一頁紀錄）。 */
export function redirectLegacyHash(): void {
  const tabId = LEGACY_HASH_TAB[window.location.hash];
  const hash = tabId && TABS.find((t) => t.id === tabId)?.hash;
  if (hash) window.history.replaceState(null, '', hash);
}

/** 一個分頁有好幾個網址時（對帳催款），記住目前是哪一個，從選單點回來才會停在同一邊。 */
const currentHashes = new Map<string, string>();

export function rememberTabHash(tabId: string, hash: string): void {
  currentHashes.set(tabId, hash);
}

export function tabHash(tabId: string): string {
  return currentHashes.get(tabId) ?? TABS.find((t) => t.id === tabId)?.hash ?? `#${DEFAULT_TAB_ID}`;
}

/**
 * 切到「設定」分頁並開啟指定子分頁（如 'cargo' / 'daily'）。
 * 設定面板於啟動時已渲染並常駐 DOM，故設好 hash 後直接點擊對應子分頁按鈕即可。
 */
export function jumpToSettingsSubtab(subtab: string): void {
  window.location.hash = '#settings';
  const btn = document.querySelector<HTMLButtonElement>(
    `.settings-subnav-item[data-subtab="${subtab}"]`,
  );
  btn?.click();
}

/** 產生「前往設定」跳轉按鈕 HTML；點擊由 main.ts 的全域委派統一處理。 */
export function settingsJumpButtonHtml(subtab: string, label: string): string {
  return `<button type="button" class="btn btn-secondary btn-sm settings-jump-btn" data-settings-jump="${subtab}">
      <span class="btn-icon">${icon('settings', 14)}</span>前往設定：${label}
    </button>`;
}
