/**
 * 設定分頁：管理 cargo_sort.csv 與 daily_report_list.csv 的本地覆寫。
 *
 * - 內部子分頁：「帳單排序」 / 「單日數量」
 * - 每個子分頁支援：表格內編輯、新增列、刪除列、匯入 CSV、匯出 CSV
 * - 編輯 / 匯入後立即寫入 localStorage 並 invalidate 對應的 loader 快取
 * - 匯出格式與內建 CSV 相同
 */

import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import {saveAs} from 'file-saver';

import {
    exportAllSettings,
    importAllSettings,
    localSettings,
    parseSettingsExportPayload,
    type SettingsExportPayload,
    SettingsImportError,
    summarizeImportPayload,
} from '@/infra/local-settings-store';
import {invalidateSortingList, loadSortingList,} from '@/domain/sorting-list';
import {invalidateDailyReportTemplate, onDailyReportChanged} from '@/domain/daily-report-loader';
import {invalidateCostMap} from '@/analytics/cost-loader';
import {
    BANK_INFO_HEADER,
    invalidateBankInfos,
    parseBankInfoCsv,
    serializeBankInfoCsv,
} from '@/domain/bank-info-loader';
import {
    collectCustomerEntries,
    CUSTOMER_ORDER_CHANGED_EVENT,
    getOrderSkip,
    ORDER_SKIP_CHANGED_EVENT,
    removeOrderSkip,
    CUSTOMER_ORDER_HEADER,
    type CustomerOrderEntry,
    invalidateCustomerOrderBill,
    invalidateCustomerOrderOverview,
    parseCustomerOrderCsv,
    serializeCustomerOrderCsv,
} from '@/domain/customer-order-loader';
import {
    collectDefaultExcludedEntries,
    DEFAULT_EXCLUDED_CUSTOMERS_HEADER,
    type DefaultExcludedCustomerEntry,
    invalidateDefaultExcludedCustomers,
    parseDefaultExcludedCustomersCsv,
    serializeDefaultExcludedCustomersCsv,
} from '@/domain/default-excluded-customers-loader';
import type {BankInfo} from '@/domain/models/bank-info';
import {equalsBankInfo} from '@/domain/models/bank-info';
import {autoLastFiveOf, LASTFIVE_CHANGED_EVENT, loadAutoLastFive, saveAutoLastFive} from '@/domain/reconcile-lastfive-sync';
import {parseBankInfo as parseBankInfoXlsx} from '@/readers/bank-info-reader';
import {readXlsxAsRows} from '@/infra/excel-codec';
import {openFullBackupDialog} from '@/ui/full-backup-dialog';
import {icon} from '@/ui/icons';
import {showToast} from '@/ui/toast';
import type {TabDefinition} from '@/ui/tabs';
import {isTabLockedVisible, isTabUserHidden, listConfigurableTabs, onSidebarChange, setTabUserHidden,} from '@/ui/tabs';

interface CargoRow {
    id: string;
    name: string;
    fee: string;
    cost: string;
}

interface DailyRow {
    group: string;
    code: string;
    name: string;
    cost: string;
}

interface LastFiveRow {
    customerName: string;
    storeCode: string;
    customerLine: string;
    lastFiveDigit: string;
}

const CARGO_HEADER_FULL = ['貨品編號', '貨品名稱', '代送費', '成本'];
const CARGO_HEADER_BASE = ['貨品編號', '貨品名稱', '代送費'];
// daily 的成本欄已搬移到 cargo（帳單排序），單日數量不再顯示成本；
// 但內部持久化仍寫回成本欄以「封存」舊資料，故保留 FULL 表頭供序列化使用。
const DAILY_HEADER_FULL = ['分類', '貨品編號', '貨品名稱', '成本'];
const DAILY_HEADER_BASE = ['分類', '貨品編號', '貨品名稱'];
const LAST_FIVE_HEADER = Array.from(BANK_INFO_HEADER);
/** 對應 LAST_FIVE_HEADER 的欄位順序，供搜尋與排序使用 */
const LAST_FIVE_FIELDS: (keyof LastFiveRow)[] = [
    'customerName',
    'storeCode',
    'customerLine',
    'lastFiveDigit',
];
const CUSTOMER_HEADER = Array.from(CUSTOMER_ORDER_HEADER);
const DEFAULT_EXCLUDED_HEADER = Array.from(DEFAULT_EXCLUDED_CUSTOMERS_HEADER);

// 「成本」為隱藏欄位，預設不顯示；經連點 brand icon 解鎖後生效，狀態以 localStorage 持久化。
// 資料層永遠保留 cost 欄位（解析 / 序列化 / 匯入匯出皆完整），僅 UI 表格依此旗標顯示或隱藏。
const COST_COLUMN_STORAGE_KEY = 'cost-column-revealed';

const loadCostColumnRevealed = (): boolean => {
    try {
        return localStorage.getItem(COST_COLUMN_STORAGE_KEY) === '1';
    } catch {
        return false;
    }
};

const persistCostColumnRevealed = (value: boolean): void => {
    try {
        if (value) localStorage.setItem(COST_COLUMN_STORAGE_KEY, '1');
        else localStorage.removeItem(COST_COLUMN_STORAGE_KEY);
    } catch (err) {
        console.warn('[settings] persist costColumn state failed', err);
    }
};

let costColumnRevealed = loadCostColumnRevealed();
const costColumnListeners = new Set<() => void>();

const notifyCostColumnListeners = (): void => {
    for (const cb of costColumnListeners) {
        try {
            cb();
        } catch (err) {
            console.error('[settings] costColumn listener error', err);
        }
    }
};

export const isCostColumnRevealed = (): boolean => costColumnRevealed;

export const revealCostColumn = (): boolean => {
    if (costColumnRevealed) return false;
    costColumnRevealed = true;
    persistCostColumnRevealed(true);
    notifyCostColumnListeners();
    return true;
};

export const hideCostColumn = (): boolean => {
    if (!costColumnRevealed) return false;
    costColumnRevealed = false;
    persistCostColumnRevealed(false);
    notifyCostColumnListeners();
    return true;
};

export const onCostColumnRevealed = (cb: () => void): (() => void) => {
    costColumnListeners.add(cb);
    return () => {
        costColumnListeners.delete(cb);
    };
};

const CARGO_ASSET_URL = `${import.meta.env.BASE_URL}assets/cargo_sort.csv`;
const DAILY_ASSET_URL = `${import.meta.env.BASE_URL}assets/daily_report_list.csv`;

export function renderSettingsPanel(tab: TabDefinition): HTMLElement {
    const panel = document.createElement('section');
    panel.className = 'tab-panel';
    panel.dataset.tabId = tab.id;
    panel.setAttribute('role', 'tabpanel');

    panel.innerHTML = `
    <div class="card">
      <header class="card-header settings-card-header">
        <div class="settings-card-header-titles">
          <h1 class="card-title">設定</h1>
          <p class="card-subtitle">
            管理「帳單排序（cargo_sort）」與「單日數量（daily_report_list）」兩份資料。
          </p>
        </div>
        <div class="settings-global-actions">
          <button type="button" class="btn btn-secondary" data-role="settings-export-all">
            <span class="btn-icon">${icon('download', 16)}</span>匯出全部設定
          </button>
          <button type="button" class="btn btn-secondary" data-role="settings-import-all">
            <span class="btn-icon">${icon('upload', 16)}</span>匯入全部設定
          </button>
          <button type="button" class="btn btn-secondary" data-role="settings-full-backup">
            <span class="btn-icon">${icon('download', 16)}</span>完整備份
          </button>
          <input type="file" accept="application/json,.json" data-role="settings-import-all-file" hidden />
        </div>
      </header>

      <nav class="settings-subnav" role="tablist" aria-label="設定子分頁">
        <button type="button" class="settings-subnav-item is-active" data-subtab="cargo" role="tab" aria-selected="true">帳單排序</button>
        <button type="button" class="settings-subnav-item" data-subtab="daily" role="tab" aria-selected="false">單日數量</button>
        <button type="button" class="settings-subnav-item" data-subtab="bill-customer" role="tab" aria-selected="false">帳單客戶</button>
        <button type="button" class="settings-subnav-item" data-subtab="overview-customer" role="tab" aria-selected="false">明細客戶</button>
        <button type="button" class="settings-subnav-item" data-subtab="lastfive" role="tab" aria-selected="false">末五碼</button>
        <button type="button" class="settings-subnav-item" data-subtab="default-excluded" role="tab" aria-selected="false">預設排除店家</button>
        <button type="button" class="settings-subnav-item" data-subtab="sidebar" role="tab" aria-selected="false">左側選單顯示</button>
      </nav>

      <section class="settings-pane is-active" data-pane="cargo" role="tabpanel">
        <p class="settings-pane-hint">
          這份清單同時決定商品的「排列順序」與「代送費」，會影響：<br>
          ① <strong>帳單、代送費、生成手填本</strong>：商品的排列順序（清單裡沒有的商品會排到最後）。<br>
          ② <strong>帳單分頁的代送費區塊與代送費報表</strong>：每項商品的代送費金額（取自下方「代送費」欄位）。<br>
          ③ <strong>代送費未設定提醒</strong>：清單裡沒有、或代送費欄位空白的商品，會被標出來提醒補登。
        </p>
        <div class="settings-toolbar">
          <div class="settings-toolbar-info" data-role="cargo-status">載入中…</div>
          <div class="settings-toolbar-actions">
            <button type="button" class="btn btn-secondary" data-role="cargo-import">
              <span class="btn-icon">${icon('upload', 16)}</span>匯入（CSV / XLSX）
            </button>
            <button type="button" class="btn btn-secondary" data-role="cargo-export-csv">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 CSV
            </button>
            <button type="button" class="btn btn-secondary" data-role="cargo-export-xlsx">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 XLSX
            </button>
            <button type="button" class="btn btn-secondary" data-role="cargo-add">
              <span class="btn-icon">${icon('plus', 16)}</span>新增一列
            </button>
          </div>
          <input type="file" accept=".csv,.xlsx,.xls,text/csv" data-role="cargo-file" hidden />
        </div>
        ${searchBarHtml('cargo', '搜尋貨品編號／貨品名稱...', true)}
        <div class="settings-table-wrap" data-role="cargo-table-wrap"></div>
      </section>

      <section class="settings-pane" data-pane="daily" role="tabpanel" hidden>
        <p class="settings-pane-hint">
          這份清單是商品的「分類底稿」，會影響：<br>
          ① <strong>單日數量分頁</strong>：開啟時依這份清單列出全部商品（依分類分組）讓您填當日數量。<br>
          ② <strong>數據分析的商品分類</strong>：每項商品歸到哪個分類依這份清單，找不到的會歸到「其他」。
        </p>
        <div class="settings-toolbar">
          <div class="settings-toolbar-info" data-role="daily-status">載入中…</div>
          <div class="settings-toolbar-actions">
            <button type="button" class="btn btn-secondary" data-role="daily-import">
              <span class="btn-icon">${icon('upload', 16)}</span>匯入（CSV / XLSX）
            </button>
            <button type="button" class="btn btn-secondary" data-role="daily-export-csv">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 CSV
            </button>
            <button type="button" class="btn btn-secondary" data-role="daily-export-xlsx">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 XLSX
            </button>
            <button type="button" class="btn btn-secondary" data-role="daily-add">
              <span class="btn-icon">${icon('plus', 16)}</span>新增一列
            </button>
          </div>
          <input type="file" accept=".csv,.xlsx,.xls,text/csv" data-role="daily-file" hidden />
        </div>
        ${searchBarHtml('daily', '搜尋分類／貨品編號／貨品名稱...', true)}
        <div class="settings-table-wrap" data-role="daily-table-wrap"></div>
      </section>

      ${customerPaneHtml('bill-customer', '帳單客戶排序', orderSkipHtml('bill'))}
      ${customerPaneHtml('overview-customer', '明細客戶排序', orderSkipHtml('overview'))}

      <section class="settings-pane" data-pane="lastfive" role="tabpanel" hidden>
        <div class="settings-toolbar">
          <div class="settings-toolbar-info" data-role="lastfive-status">載入中…</div>
          <div class="settings-toolbar-actions">
            <button type="button" class="btn btn-secondary" data-role="lastfive-import">
              <span class="btn-icon">${icon('upload', 16)}</span>匯入（CSV / XLSX）
            </button>
            <button type="button" class="btn btn-secondary" data-role="lastfive-export-csv">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 CSV
            </button>
            <button type="button" class="btn btn-secondary" data-role="lastfive-export-xlsx">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 XLSX
            </button>
            <button type="button" class="btn btn-secondary" data-role="lastfive-add">
              <span class="btn-icon">${icon('plus', 16)}</span>新增一列
            </button>
          </div>
          <input type="file" accept=".csv,.xlsx,.xls,text/csv" data-role="lastfive-file" hidden />
        </div>
        ${searchBarHtml('lastfive', '搜尋客戶名稱／店家編號／線別／末五碼...')}
        <div class="settings-table-wrap" data-role="lastfive-table-wrap"></div>
      </section>

      <section class="settings-pane" data-pane="default-excluded" role="tabpanel" hidden>
        <p class="settings-pane-hint">
          設定後，每次開啟「數據分析」分頁時會自動把這些客戶編號預先勾入「排除客戶」篩選器；按下篩選器的「重置」按鈕後仍會回到此預設狀態。<br>
          備註欄位僅供辨識用，不影響排除邏輯。
        </p>
        <div class="settings-toolbar">
          <div class="settings-toolbar-info" data-role="default-excluded-status">載入中…</div>
          <div class="settings-toolbar-actions">
            <button type="button" class="btn btn-secondary" data-role="default-excluded-import">
              <span class="btn-icon">${icon('upload', 16)}</span>匯入（CSV / XLSX）
            </button>
            <button type="button" class="btn btn-secondary" data-role="default-excluded-export-csv">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 CSV
            </button>
            <button type="button" class="btn btn-secondary" data-role="default-excluded-export-xlsx">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 XLSX
            </button>
            <button type="button" class="btn btn-secondary" data-role="default-excluded-add">
              <span class="btn-icon">${icon('plus', 16)}</span>新增一列
            </button>
          </div>
          <input type="file" accept=".csv,.xlsx,.xls,text/csv" data-role="default-excluded-file" hidden />
        </div>
        ${searchBarHtml('default-excluded', '搜尋客戶編號／備註...', true)}
        <div class="settings-table-wrap" data-role="default-excluded-table-wrap"></div>
      </section>

      <section class="settings-pane" data-pane="sidebar" role="tabpanel" hidden>
        <p class="settings-pane-hint">
          打勾＝在左側選單顯示，取消＝隱藏。勾選後立即生效，只存在這台電腦的瀏覽器。<br>
          隱藏只是不列在選單，分頁功能與資料都不受影響；「設定」固定顯示、不能隱藏。
        </p>
        <ul class="settings-import-list settings-sidebar-list" data-role="sidebar-list"></ul>
      </section>
    </div>
  `;

    bindSubnav(panel);
    bindGlobalIO(panel);
    bindCargoPane(panel);
    bindDailyPane(panel);
    bindCustomerOrderPane(panel, 'bill');
    bindCustomerOrderPane(panel, 'overview');
    bindOrderSkipList(panel, 'bill');
    bindOrderSkipList(panel, 'overview');
    bindLastFivePane(panel);
    bindDefaultExcludedPane(panel);
    bindSidebarPane(panel);

    return panel;
}

// ============================================================================
// 全部設定匯出 / 匯入（卡片標題列右側按鈕）
// ============================================================================

function bindGlobalIO(panel: HTMLElement): void {
    const exportBtn = panel.querySelector<HTMLButtonElement>('[data-role="settings-export-all"]')!;
    const importBtn = panel.querySelector<HTMLButtonElement>('[data-role="settings-import-all"]')!;
    const fileInput = panel.querySelector<HTMLInputElement>('[data-role="settings-import-all-file"]')!;

    panel.querySelector<HTMLButtonElement>('[data-role="settings-full-backup"]')!
        .addEventListener('click', openFullBackupDialog);

    exportBtn.addEventListener('click', () => {
        try {
            const payload = exportAllSettings();
            const json = JSON.stringify(payload, null, 2);
            const blob = new Blob([json], {type: 'application/json;charset=utf-8'});
            saveAs(blob, `bii-settings-${todayStamp()}.json`);
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯出失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', async () => {
        const file = fileInput.files?.[0];
        if (!file) return;
        try {
            const text = stripBom(await file.text());
            const payload = parseSettingsExportPayload(JSON.parse(text));
            openSettingsImportConfirmDialog(file.name, payload);
        } catch (err) {
            console.error(err);
            const message =
                err instanceof SettingsImportError
                    ? err.message
                    : err instanceof SyntaxError
                        ? '檔案不是合法的 JSON 格式'
                        : err instanceof Error
                            ? err.message
                            : String(err);
            showToast({variant: 'error', title: '匯入失敗', message});
        } finally {
            fileInput.value = '';
        }
    });
}

function openSettingsImportConfirmDialog(filename: string, payload: SettingsExportPayload): void {
    const summary = summarizeImportPayload(payload);

    const backdrop = document.createElement('div');
    backdrop.className = 'app-modal-backdrop';
    backdrop.setAttribute('role', 'presentation');

    const dialog = document.createElement('div');
    dialog.className = 'app-modal';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-labelledby', 'settings-import-confirm-title');

    const summaryHtml = summary
        .map((item) => {
            const valueHtml =
                item.rowCount === null
                    ? '<span class="settings-import-row-empty">—（不覆寫，保留現況）</span>'
                    : `<span class="settings-import-row-count">共 ${item.rowCount} 筆</span>`;
            return `
              <li class="settings-import-row">
                <span class="settings-import-row-label">${escapeHtml(item.label)}</span>
                ${valueHtml}
              </li>`;
        })
        .join('');

    dialog.innerHTML = `
      <header class="app-modal-header">
        <h2 id="settings-import-confirm-title" class="app-modal-title">匯入全部設定</h2>
        <button type="button" class="app-modal-close" aria-label="關閉" data-role="close">${icon('close', 16)}</button>
      </header>
      <div class="app-modal-body">
        <div class="settings-import-meta">
          <div><span class="settings-import-meta-label">檔案</span>${escapeHtml(filename)}</div>
          <div><span class="settings-import-meta-label">匯出時間</span>${escapeHtml(formatExportedAt(payload.exportedAt))}</div>
        </div>
        <p class="settings-import-warning">
          匯入後將以此檔案內容<strong>整包覆寫</strong>目前的所有設定，操作不可復原。<br>
          標示為「不覆寫」的項目會清除現有覆寫並回到內建預設值。
        </p>
        <ul class="settings-import-list">
          ${summaryHtml}
        </ul>
        <p class="settings-import-hint">確認後將自動重新整理頁面以套用設定。</p>
      </div>
      <footer class="app-modal-footer">
        <button type="button" class="btn btn-secondary" data-role="cancel">取消</button>
        <button type="button" class="btn btn-primary" data-role="confirm">確認匯入並重整</button>
      </footer>
    `;

    backdrop.appendChild(dialog);
    document.body.appendChild(backdrop);

    const closeBtn = dialog.querySelector<HTMLButtonElement>('[data-role="close"]')!;
    const cancelBtn = dialog.querySelector<HTMLButtonElement>('[data-role="cancel"]')!;
    const confirmBtn = dialog.querySelector<HTMLButtonElement>('[data-role="confirm"]')!;
    const previouslyFocused = document.activeElement as HTMLElement | null;

    const close = () => {
        backdrop.remove();
        document.removeEventListener('keydown', onKey);
        previouslyFocused?.focus?.();
    };

    const onKey = (e: KeyboardEvent) => {
        if (e.key === 'Escape') {
            e.preventDefault();
            close();
        }
    };
    document.addEventListener('keydown', onKey);

    backdrop.addEventListener('click', (e) => {
        if (e.target === backdrop) close();
    });
    closeBtn.addEventListener('click', close);
    cancelBtn.addEventListener('click', close);

    confirmBtn.addEventListener('click', () => {
        try {
            confirmBtn.disabled = true;
            cancelBtn.disabled = true;
            importAllSettings(payload);
            window.location.reload();
        } catch (err) {
            console.error('[settings] import failed', err);
            confirmBtn.disabled = false;
            cancelBtn.disabled = false;
            showToast({
                variant: 'error',
                title: '匯入失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    queueMicrotask(() => confirmBtn.focus());
}

function todayStamp(): string {
    const now = new Date();
    const yyyy = now.getFullYear();
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const dd = String(now.getDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
}

function formatExportedAt(iso: string): string {
    if (!iso) return '（未提供）';
    const date = new Date(iso);
    if (Number.isNaN(date.getTime())) return iso;
    const yyyy = date.getFullYear();
    const mm = String(date.getMonth() + 1).padStart(2, '0');
    const dd = String(date.getDate()).padStart(2, '0');
    const hh = String(date.getHours()).padStart(2, '0');
    const mi = String(date.getMinutes()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd} ${hh}:${mi}`;
}

function escapeHtml(value: string): string {
    return value
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('"', '&quot;')
        .replaceAll("'", '&#39;');
}

// ============================================================================
// Sub-tab switching
// ============================================================================

function bindSubnav(panel: HTMLElement): void {
    const items = panel.querySelectorAll<HTMLButtonElement>('.settings-subnav-item');
    items.forEach((btn) => {
        btn.addEventListener('click', () => {
            const target = btn.dataset.subtab!;
            items.forEach((b) => {
                const active = b.dataset.subtab === target;
                b.classList.toggle('is-active', active);
                b.setAttribute('aria-selected', active ? 'true' : 'false');
            });
            panel.querySelectorAll<HTMLElement>('.settings-pane').forEach((pane) => {
                const active = pane.dataset.pane === target;
                pane.classList.toggle('is-active', active);
                pane.hidden = !active;
            });
        });
    });
}

// ============================================================================
// 左側選單顯示（勾選＝顯示，取消＝隱藏；存在 tabs.ts 的 bii.sidebar.hidden）
// ============================================================================

function bindSidebarPane(panel: HTMLElement): void {
    const list = panel.querySelector<HTMLUListElement>('[data-role="sidebar-list"]');
    if (!list) return;

    const render = () => {
        list.innerHTML = listConfigurableTabs()
            .map((tab) => {
                const locked = isTabLockedVisible(tab.id);
                const checked = locked || !isTabUserHidden(tab.id);
                return `
          <li class="settings-import-row settings-sidebar-row">
            <label class="settings-sidebar-label${locked ? ' is-locked' : ''}">
              <input type="checkbox" data-sidebar-tab="${escapeHtml(tab.id)}"
                     ${checked ? 'checked' : ''} ${locked ? 'disabled' : ''} />
              <span class="settings-sidebar-icon">${icon(tab.icon, 16)}</span>
              <span class="settings-import-row-label">${escapeHtml(tab.label)}</span>
            </label>
            ${locked ? '<span class="settings-import-row-empty">固定顯示</span>' : ''}
          </li>`;
            })
            .join('');
    };

    list.addEventListener('change', (e) => {
        const input = e.target as HTMLInputElement;
        const tabId = input.dataset.sidebarTab;
        if (!tabId) return;
        setTabUserHidden(tabId, !input.checked);
    });

    render();
    // 隱藏功能解鎖／收起時，清單要跟著增減
    onSidebarChange(render);
}

// ============================================================================
// 帳單排序 (cargo_sort)
// ============================================================================

function bindCargoPane(panel: HTMLElement): void {
    const tableWrap = panel.querySelector<HTMLElement>('[data-role="cargo-table-wrap"]')!;
    const status = panel.querySelector<HTMLElement>('[data-role="cargo-status"]')!;
    const importBtn = panel.querySelector<HTMLButtonElement>('[data-role="cargo-import"]')!;
    const exportCsvBtn = panel.querySelector<HTMLButtonElement>('[data-role="cargo-export-csv"]')!;
    const exportXlsxBtn = panel.querySelector<HTMLButtonElement>('[data-role="cargo-export-xlsx"]')!;
    const addBtn = panel.querySelector<HTMLButtonElement>('[data-role="cargo-add"]')!;
    const fileInput = panel.querySelector<HTMLInputElement>('[data-role="cargo-file"]')!;

    let rows: CargoRow[] = [];
    const finder = createTableFinder<CargoRow>(panel, 'cargo', tableWrap, (r) => [r.id, r.name]);

    const refreshStatus = () => {
        const overridden = localSettings.hasCargoSort();
        const tag = overridden
            ? '<span class="settings-badge settings-badge-overridden">本地覆寫</span>'
            : '<span class="settings-badge settings-badge-default">內建預設</span>';
        status.innerHTML = `${tag}<span class="settings-status-text">共 ${rows.length} 筆</span>`;
    };

    const persist = async () => {
        const csv = serializeCargoCsv(rows);
        localSettings.setCargoSort(csv);
        invalidateSortingList();
        invalidateCostMap();
        try {
            await loadSortingList();
        } catch (err) {
            console.error(err);
        }
        refreshStatus();
    };

    const renderTable = () => {
        const showCost = isCostColumnRevealed();
        const headers = showCost ? CARGO_HEADER_FULL : CARGO_HEADER_BASE;
        mountEditableTable(
            tableWrap,
            buildEditableTable(finder.spec(rows, {
                headers,
                rowToCells: (row) =>
                    showCost ? [row.id, row.name, row.fee, row.cost] : [row.id, row.name, row.fee],
                onCellChange: (rowIdx, colIdx, value) => {
                    const r = rows[rowIdx];
                    if (!r) return;
                    if (colIdx === 0) r.id = value;
                    else if (colIdx === 1) r.name = value;
                    else if (colIdx === 2) r.fee = value;
                    else if (colIdx === 3) r.cost = value;
                    void persist();
                },
                onDeleteRow: (rowIdx) => {
                    rows.splice(rowIdx, 1);
                    renderTable();
                    void persist();
                },
                onMoveRow: (from, to) => {
                    moveItem(rows, from, to);
                    renderTable();
                    void persist();
                },
                onInsertAbove: (rowIdx) => {
                    rows.splice(rowIdx, 0, {id: '', name: '', fee: '0', cost: ''});
                    renderTable();
                    void persist();
                },
                onInsertBelow: (rowIdx) => {
                    rows.splice(rowIdx + 1, 0, {id: '', name: '', fee: '0', cost: ''});
                    renderTable();
                    void persist();
                },
            }))
        );
        refreshStatus();
    };

    // 初始載入
    void (async () => {
        rows = await loadCargoRows();
        renderTable();
    })();

    // 連點 brand icon 解鎖「成本」欄位後即時重繪
    onCostColumnRevealed(() => {
        renderTable();
    });

    addBtn.addEventListener('click', () => {
        const row: CargoRow = {id: '', name: '', fee: '0', cost: ''};
        rows.unshift(row);
        renderTable();
        focusFirstRow(tableWrap);
        void persist();
    });

    exportCsvBtn.addEventListener('click', () => {
        const csv = serializeCargoCsv(rows, isCostColumnRevealed());
        const blob = new Blob([addBom(csv)], {type: 'text/csv;charset=utf-8'});
        saveAs(blob, 'cargo_sort.csv');
    });

    exportXlsxBtn.addEventListener('click', async () => {
        try {
            const blob = await buildCargoXlsxBlob(rows, isCostColumnRevealed());
            saveAs(blob, 'cargo_sort.xlsx');
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯出失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', async () => {
        const file = fileInput.files?.[0];
        if (!file) return;
        try {
            const isXlsx = /\.xlsx?$/i.test(file.name);
            let next: CargoRow[];
            if (isXlsx) {
                next = parseCargoFromXlsxRows(await readXlsxAsRows(file));
            } else {
                const text = stripBom(await file.text());
                next = parseCargoCsv(text);
            }
            rows = next;
            finder.reset(true);
            localSettings.setCargoSort(serializeCargoCsv(rows));
            invalidateSortingList();
            invalidateCostMap();
            await loadSortingList();
            resetEditableTableScroll(tableWrap);
            renderTable();
            showToast({
                variant: 'success',
                title: '帳單排序已匯入',
                message: `${file.name}（${rows.length} 筆）`,
            });
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯入失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        } finally {
            fileInput.value = '';
        }
    });
}

async function loadCargoRows(): Promise<CargoRow[]> {
    const overridden = localSettings.getCargoSort();
    if (overridden !== null) return parseCargoCsv(overridden);

    const res = await fetch(CARGO_ASSET_URL);
    if (!res.ok) throw new Error(`無法讀取 cargo_sort.csv（HTTP ${res.status}）`);
    return parseCargoCsv(await res.text());
}

function parseCargoCsv(text: string): CargoRow[] {
    const parsed = Papa.parse<string[]>(text, {header: false, skipEmptyLines: true});
    const out: CargoRow[] = [];
    for (let i = 1; i < parsed.data.length; i++) {
        const row = parsed.data[i];
        if (!row || row.length === 0) continue;
        out.push({
            id: String(row[0] ?? '').trim(),
            name: String(row[1] ?? '').trim(),
            fee: String(row[2] ?? '').trim(),
            cost: String(row[3] ?? '').trim(),
        });
    }
    return out;
}

/**
 * 序列化 cargo_sort.csv：
 * `includeCost` 預設為 true，內部持久化（localStorage）時保留完整 cost 欄；
 * 使用者匯出 CSV 時若成本欄處於鎖定狀態，傳入 false 以隱藏 cost 欄位。
 */
function serializeCargoCsv(rows: CargoRow[], includeCost = true): string {
    const header = includeCost ? CARGO_HEADER_FULL.slice() : CARGO_HEADER_BASE.slice();
    const data = [
        header,
        ...rows.map((r) => (includeCost ? [r.id, r.name, r.fee, r.cost] : [r.id, r.name, r.fee])),
    ];
    return Papa.unparse(data, {newline: '\n'});
}

function parseCargoFromXlsxRows(xlsxRows: string[][]): CargoRow[] {
    const out: CargoRow[] = [];
    // 跳過第一列 header（與 CSV 一致）
    for (let i = 1; i < xlsxRows.length; i++) {
        const row = xlsxRows[i];
        if (!row || row.length === 0) continue;
        out.push({
            id: (row[0] ?? '').trim(),
            name: (row[1] ?? '').trim(),
            fee: (row[2] ?? '').trim(),
            cost: (row[3] ?? '').trim(),
        });
    }
    return out;
}

async function buildCargoXlsxBlob(rows: CargoRow[], includeCost = true): Promise<Blob> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('cargo_sort');
    ws.addRow(includeCost ? CARGO_HEADER_FULL : CARGO_HEADER_BASE);
    for (const r of rows) {
        const feeNum = Number(r.fee);
        const feeCell = Number.isFinite(feeNum) ? feeNum : r.fee;
        if (includeCost) {
            const costNum = Number(r.cost);
            const costCell = r.cost !== '' && Number.isFinite(costNum) ? costNum : r.cost;
            ws.addRow([r.id, r.name, feeCell, costCell]);
        } else {
            ws.addRow([r.id, r.name, feeCell]);
        }
    }
    ws.getColumn(1).width = 12;
    ws.getColumn(2).width = 24;
    ws.getColumn(3).width = 10;
    if (includeCost) ws.getColumn(4).width = 10;
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
}

// ============================================================================
// 單日數量 (daily_report_list)
// ============================================================================

function bindDailyPane(panel: HTMLElement): void {
    const tableWrap = panel.querySelector<HTMLElement>('[data-role="daily-table-wrap"]')!;
    const status = panel.querySelector<HTMLElement>('[data-role="daily-status"]')!;
    const importBtn = panel.querySelector<HTMLButtonElement>('[data-role="daily-import"]')!;
    const exportCsvBtn = panel.querySelector<HTMLButtonElement>('[data-role="daily-export-csv"]')!;
    const exportXlsxBtn = panel.querySelector<HTMLButtonElement>('[data-role="daily-export-xlsx"]')!;
    const addBtn = panel.querySelector<HTMLButtonElement>('[data-role="daily-add"]')!;
    const fileInput = panel.querySelector<HTMLInputElement>('[data-role="daily-file"]')!;

    let rows: DailyRow[] = [];
    const finder = createTableFinder<DailyRow>(
        panel, 'daily', tableWrap, (r) => [r.group, r.code, r.name]
    );

    const refreshStatus = () => {
        const overridden = localSettings.hasDailyReportList();
        const tag = overridden
            ? '<span class="settings-badge settings-badge-overridden">本地覆寫</span>'
            : '<span class="settings-badge settings-badge-default">內建預設</span>';
        const groupCount = new Set(rows.map((r) => r.group).filter((g) => g.length > 0)).size;
        status.innerHTML = `${tag}<span class="settings-status-text">共 ${rows.length} 筆 / ${groupCount} 個分類</span>`;
    };

    const persist = () => {
        const csv = serializeDailyCsv(rows);
        localSettings.setDailyReportList(csv);
        invalidateDailyReportTemplate();
        refreshStatus();
    };

    const renderTable = () => {
        // 成本欄已搬移到「帳單排序」，單日數量不再顯示成本（舊資料仍封存於序列化結果中）
        mountEditableTable(
            tableWrap,
            buildEditableTable(finder.spec(rows, {
                headers: DAILY_HEADER_BASE,
                rowToCells: (row) => [row.group, row.code, row.name],
                onCellChange: (rowIdx, colIdx, value) => {
                    const r = rows[rowIdx];
                    if (!r) return;
                    if (colIdx === 0) r.group = value;
                    else if (colIdx === 1) r.code = value;
                    else if (colIdx === 2) r.name = value;
                    persist();
                },
                onDeleteRow: (rowIdx) => {
                    rows.splice(rowIdx, 1);
                    renderTable();
                    persist();
                },
                onMoveRow: (from, to) => {
                    moveItem(rows, from, to);
                    renderTable();
                    persist();
                },
                onInsertAbove: (rowIdx) => {
                    // 沿用相鄰列的分類（往上插入時繼承被插入位置那列的 group）
                    const inheritGroup = rows[rowIdx]?.group ?? '';
                    rows.splice(rowIdx, 0, {group: inheritGroup, code: '', name: '', cost: ''});
                    renderTable();
                    persist();
                },
                onInsertBelow: (rowIdx) => {
                    const inheritGroup = rows[rowIdx]?.group ?? '';
                    rows.splice(rowIdx + 1, 0, {group: inheritGroup, code: '', name: '', cost: ''});
                    renderTable();
                    persist();
                },
            }))
        );
        refreshStatus();
    };

    void (async () => {
        rows = await loadDailyRows();
        renderTable();
    })();

    // 訂閱外部變更（例：數據分析頁加入未分類商品）→ 重新讀取並重繪表格
    onDailyReportChanged(() => {
        void (async () => {
            try {
                rows = await loadDailyRows();
                finder.reset(false);
                renderTable();
            } catch (err) {
                console.error('[settings] daily 重新載入失敗', err);
            }
        })();
    });

    addBtn.addEventListener('click', () => {
        const firstGroup = rows.length > 0 ? rows[0].group : '';
        const row: DailyRow = {group: firstGroup, code: '', name: '', cost: ''};
        rows.unshift(row);
        renderTable();
        focusFirstRow(tableWrap);
        persist();
    });

    exportCsvBtn.addEventListener('click', () => {
        // 成本欄已搬移到帳單排序，單日數量匯出不再含成本
        const csv = serializeDailyCsv(rows, false);
        const blob = new Blob([addBom(csv)], {type: 'text/csv;charset=utf-8'});
        saveAs(blob, 'daily_report_list.csv');
    });

    exportXlsxBtn.addEventListener('click', async () => {
        try {
            const blob = await buildDailyXlsxBlob(rows, false);
            saveAs(blob, 'daily_report_list.xlsx');
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯出失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', async () => {
        const file = fileInput.files?.[0];
        if (!file) return;
        try {
            const isXlsx = /\.xlsx?$/i.test(file.name);
            if (isXlsx) {
                rows = parseDailyFromXlsxRows(await readXlsxAsRows(file));
            } else {
                const text = stripBom(await file.text());
                rows = parseDailyCsv(text);
            }
            finder.reset(true);
            localSettings.setDailyReportList(serializeDailyCsv(rows));
            invalidateDailyReportTemplate();
            resetEditableTableScroll(tableWrap);
            renderTable();
            showToast({
                variant: 'success',
                title: '單日數量已匯入',
                message: `${file.name}（${rows.length} 筆）`,
            });
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯入失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        } finally {
            fileInput.value = '';
        }
    });
}

async function loadDailyRows(): Promise<DailyRow[]> {
    const overridden = localSettings.getDailyReportList();
    if (overridden !== null) return parseDailyCsv(overridden);

    const res = await fetch(DAILY_ASSET_URL);
    if (!res.ok) throw new Error(`無法讀取 daily_report_list.csv（HTTP ${res.status}）`);
    return parseDailyCsv(await res.text());
}

/**
 * 解析 daily_report_list.csv：
 * 來源 CSV 為稀疏格式（分類欄只有每組第一列填寫），UI 為了方便編輯改成「每列都顯示分類」，
 * 這裡解析時把空白分類自動繼承上一列的值。
 */
function parseDailyCsv(text: string): DailyRow[] {
    const parsed = Papa.parse<string[]>(text, {header: false, skipEmptyLines: 'greedy'});
    const out: DailyRow[] = [];
    let currentGroup = '';
    for (let i = 1; i < parsed.data.length; i++) {
        const row = parsed.data[i];
        if (!row || row.length === 0) continue;
        const groupRaw = String(row[0] ?? '').trim();
        const code = String(row[1] ?? '').trim();
        const name = String(row[2] ?? '').trim();
        const cost = String(row[3] ?? '').trim();
        if (groupRaw.length > 0) currentGroup = groupRaw;
        out.push({group: currentGroup, code, name, cost});
    }
    return out;
}

/**
 * 序列化 daily_report_list.csv：
 * UI 上每列都填了分類，輸出時還原為稀疏格式（連續同分類僅首列保留分類，其餘留空），
 * 與內建 daily_report_list.csv 格式一致。
 *
 * `includeCost` 預設為 true，內部持久化（localStorage）時保留完整 cost 欄；
 * 使用者匯出 CSV 時若成本欄處於鎖定狀態，傳入 false 以隱藏 cost 欄位。
 */
function serializeDailyCsv(rows: DailyRow[], includeCost = true): string {
    const out = sparsifyDailyRows(rows, includeCost);
    const header = includeCost ? DAILY_HEADER_FULL.slice() : DAILY_HEADER_BASE.slice();
    return Papa.unparse([header, ...out], {newline: '\n'});
}

function sparsifyDailyRows(rows: DailyRow[], includeCost = true): string[][] {
    const out: string[][] = [];
    let prevGroup = '';
    for (const r of rows) {
        const groupCol = r.group !== prevGroup ? r.group : '';
        const base = [groupCol, r.code, r.name];
        out.push(includeCost ? [...base, r.cost] : base);
        prevGroup = r.group;
    }
    return out;
}

/**
 * 從 xlsx 讀回的二維字串展開稀疏分類（與 parseDailyCsv 對齊）。
 */
function parseDailyFromXlsxRows(xlsxRows: string[][]): DailyRow[] {
    const out: DailyRow[] = [];
    let currentGroup = '';
    for (let i = 1; i < xlsxRows.length; i++) {
        const row = xlsxRows[i];
        if (!row || row.length === 0) continue;
        const groupRaw = (row[0] ?? '').trim();
        const code = (row[1] ?? '').trim();
        const name = (row[2] ?? '').trim();
        const cost = (row[3] ?? '').trim();
        if (groupRaw.length > 0) currentGroup = groupRaw;
        out.push({group: currentGroup, code, name, cost});
    }
    return out;
}

async function buildDailyXlsxBlob(rows: DailyRow[], includeCost = true): Promise<Blob> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('daily_report_list');
    ws.addRow(includeCost ? DAILY_HEADER_FULL : DAILY_HEADER_BASE);
    for (const r of sparsifyDailyRows(rows, includeCost)) {
        if (includeCost) {
            const [groupCol, code, name, costRaw] = r;
            const costNum = Number(costRaw);
            const costCell = costRaw !== '' && Number.isFinite(costNum) ? costNum : costRaw;
            ws.addRow([groupCol, code, name, costCell]);
        } else {
            const [groupCol, code, name] = r;
            ws.addRow([groupCol, code, name]);
        }
    }
    ws.getColumn(1).width = 14;
    ws.getColumn(2).width = 12;
    ws.getColumn(3).width = 24;
    if (includeCost) ws.getColumn(4).width = 10;
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
}

// ============================================================================
// 客戶排序 (customerOrder) — 帳單 / 明細分頁各自一份，互不影響
// ============================================================================

type CustomerVariant = 'bill' | 'overview';

interface CustomerVariantBindings {
    paneId: 'bill-customer' | 'overview-customer';
    filenameBase: string;
    sheetName: string;
    toastTitle: string;

    has(): boolean;

    get(): string | null;

    set(csv: string): void;

    invalidate(): void;
}

const CUSTOMER_VARIANTS: Record<CustomerVariant, CustomerVariantBindings> = {
    bill: {
        paneId: 'bill-customer',
        filenameBase: '帳單客戶排序',
        sheetName: '帳單客戶排序',
        toastTitle: '帳單客戶排序已匯入',
        has: () => localSettings.hasCustomerOrderBill(),
        get: () => localSettings.getCustomerOrderBill(),
        set: (csv) => localSettings.setCustomerOrderBill(csv),
        invalidate: () => invalidateCustomerOrderBill(),
    },
    overview: {
        paneId: 'overview-customer',
        filenameBase: '明細客戶排序',
        sheetName: '明細客戶排序',
        toastTitle: '明細客戶排序已匯入',
        has: () => localSettings.hasCustomerOrderOverview(),
        get: () => localSettings.getCustomerOrderOverview(),
        set: (csv) => localSettings.setCustomerOrderOverview(csv),
        invalidate: () => invalidateCustomerOrderOverview(),
    },
};

function customerPaneHtml(paneId: string, _label: string, extraHtml = ''): string {
    return `
      <section class="settings-pane" data-pane="${paneId}" role="tabpanel" hidden>
        ${extraHtml}
        <div class="settings-toolbar">
          <div class="settings-toolbar-info" data-role="${paneId}-status">載入中…</div>
          <div class="settings-toolbar-actions">
            <button type="button" class="btn btn-secondary" data-role="${paneId}-import">
              <span class="btn-icon">${icon('upload', 16)}</span>匯入（CSV / XLSX）
            </button>
            <button type="button" class="btn btn-secondary" data-role="${paneId}-export-csv">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 CSV
            </button>
            <button type="button" class="btn btn-secondary" data-role="${paneId}-export-xlsx">
              <span class="btn-icon">${icon('download', 16)}</span>匯出 XLSX
            </button>
            <button type="button" class="btn btn-secondary" data-role="${paneId}-add">
              <span class="btn-icon">${icon('plus', 16)}</span>新增一列
            </button>
          </div>
          <input type="file" accept=".csv,.xlsx,.xls,text/csv" data-role="${paneId}-file" hidden />
        </div>
        ${searchBarHtml(paneId, '搜尋客戶代碼／客戶名稱...', true)}
        <div class="settings-table-wrap" data-role="${paneId}-table-wrap"></div>
      </section>`;
}

// ============================================================================
// 讀到新店家時選了「不加入順序」的客戶（帳單客戶、明細客戶各一份，放在各自分頁上方）
// ============================================================================

const ORDER_SKIP_TEXT: Record<CustomerVariant, {page: string; order: string}> = {
    bill: {page: '帳單', order: '帳單客戶排序'},
    overview: {page: '明細', order: '明細客戶排序'},
};

function orderSkipHtml(variant: CustomerVariant): string {
    const t = ORDER_SKIP_TEXT[variant];
    return `
        <div class="settings-pane-hint" data-role="order-skip-${variant}">
          <strong>不加入順序的店家</strong>（<span data-role="order-skip-${variant}-count">0</span> 家）：
          ${t.page}分頁讀到${t.order}裡沒有的新店家時，沒勾選就按「加進順序」的會記在這裡，以後讀到不再列出（輸出時排在最後）。
          按「恢復」就移出名單，下次讀到帳單又會列出來讓你勾選。
          <ul class="settings-import-list" data-role="order-skip-${variant}-list" style="margin-top:var(--space-2);max-height:14em;overflow:auto"></ul>
        </div>`;
}

function bindOrderSkipList(panel: HTMLElement, variant: CustomerVariant): void {
    const list = panel.querySelector<HTMLElement>(`[data-role="order-skip-${variant}-list"]`)!;
    const count = panel.querySelector<HTMLElement>(`[data-role="order-skip-${variant}-count"]`)!;
    const render = () => {
        const entries = getOrderSkip(variant);
        count.textContent = String(entries.length);
        list.innerHTML = entries.length
            ? entries.map((e) => `
              <li class="settings-import-row" data-code="${escapeHtml(e.code)}">
                <span class="settings-import-row-label">${escapeHtml(`${e.code} ${e.name}`)}</span>
                <button type="button" class="btn btn-secondary btn-sm" data-role="order-skip-restore"
                  aria-label="${escapeHtml(`恢復 ${e.code} ${e.name}`)}">恢復</button>
              </li>`).join('')
            : '<li class="settings-import-row"><span class="settings-import-row-count">目前沒有</span></li>';
    };
    list.addEventListener('click', (e) => {
        const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-role="order-skip-restore"]');
        const code = btn?.closest<HTMLElement>('li[data-code]')?.dataset.code;
        if (!code) return;
        removeOrderSkip(variant, [code]);
        showToast({variant: 'success', title: '已恢復',
            message: `${code} 下次在${ORDER_SKIP_TEXT[variant].page}分頁讀到帳單時，會再列出來讓你勾選要不要加進順序`});
    });
    window.addEventListener(ORDER_SKIP_CHANGED_EVENT, (e) => {
        if ((e as CustomEvent<{variant: CustomerVariant}>).detail?.variant === variant) render();
    });
    render();
}

function bindCustomerOrderPane(panel: HTMLElement, variant: CustomerVariant): void {
    const cfg = CUSTOMER_VARIANTS[variant];
    const role = (suffix: string) => `[data-role="${cfg.paneId}-${suffix}"]`;

    const tableWrap = panel.querySelector<HTMLElement>(role('table-wrap'))!;
    const status = panel.querySelector<HTMLElement>(role('status'))!;
    const importBtn = panel.querySelector<HTMLButtonElement>(role('import'))!;
    const exportCsvBtn = panel.querySelector<HTMLButtonElement>(role('export-csv'))!;
    const exportXlsxBtn = panel.querySelector<HTMLButtonElement>(role('export-xlsx'))!;
    const addBtn = panel.querySelector<HTMLButtonElement>(role('add'))!;
    const fileInput = panel.querySelector<HTMLInputElement>(role('file'))!;

    let entries: CustomerOrderEntry[] = loadCustomerEntries(cfg);
    const finder = createTableFinder<CustomerOrderEntry>(
        panel, cfg.paneId, tableWrap, (r) => [r.code, r.name]
    );

    const refreshStatus = () => {
        const overridden = cfg.has();
        const tag = overridden
            ? '<span class="settings-badge settings-badge-overridden">已建立</span>'
            : '<span class="settings-badge settings-badge-default">尚未建立</span>';
        status.innerHTML = `${tag}<span class="settings-status-text">共 ${entries.length} 筆</span>`;
    };

    const persist = () => {
        const csv = serializeCustomerOrderCsv(entries);
        cfg.set(csv);
        cfg.invalidate();
        refreshStatus();
    };

    const renderTable = () => {
        mountEditableTable(
            tableWrap,
            buildEditableTable(finder.spec(entries, {
                headers: CUSTOMER_HEADER,
                rowToCells: (row) => [row.code, row.name],
                onCellChange: (rowIdx, colIdx, value) => {
                    const r = entries[rowIdx];
                    if (!r) return;
                    if (colIdx === 0) r.code = value;
                    else if (colIdx === 1) r.name = value;
                    persist();
                },
                onDeleteRow: (rowIdx) => {
                    entries.splice(rowIdx, 1);
                    renderTable();
                    persist();
                },
                onMoveRow: (from, to) => {
                    moveItem(entries, from, to);
                    renderTable();
                    persist();
                },
                onInsertAbove: (rowIdx) => {
                    entries.splice(rowIdx, 0, {code: '', name: ''});
                    renderTable();
                    persist();
                },
                onInsertBelow: (rowIdx) => {
                    entries.splice(rowIdx + 1, 0, {code: '', name: ''});
                    renderTable();
                    persist();
                },
            }))
        );
        refreshStatus();
    };

    renderTable();

    // 別的分頁改了這份排序（例如帳單／明細分頁勾選新店家按「加進順序」）：重讀，免得之後在這裡編輯把它蓋掉
    window.addEventListener(CUSTOMER_ORDER_CHANGED_EVENT, (e) => {
        if ((e as CustomEvent<{variant: CustomerVariant}>).detail?.variant !== variant) return;
        entries = loadCustomerEntries(cfg);
        renderTable();
    });

    addBtn.addEventListener('click', () => {
        const entry = {code: '', name: ''};
        entries.unshift(entry);
        renderTable();
        focusFirstRow(tableWrap);
        persist();
    });

    exportCsvBtn.addEventListener('click', () => {
        const csv = serializeCustomerOrderCsv(entries);
        const blob = new Blob([addBom(csv)], {type: 'text/csv;charset=utf-8'});
        saveAs(blob, `${cfg.filenameBase}.csv`);
    });

    exportXlsxBtn.addEventListener('click', async () => {
        try {
            const blob = await buildCustomerOrderXlsxBlob(entries, cfg.sheetName);
            saveAs(blob, `${cfg.filenameBase}.xlsx`);
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯出失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', async () => {
        const file = fileInput.files?.[0];
        if (!file) return;
        try {
            const isXlsx = /\.xlsx?$/i.test(file.name);
            let next: CustomerOrderEntry[];
            if (isXlsx) {
                next = collectCustomerEntries(await readXlsxAsRows(file));
            } else {
                const text = stripBom(await file.text());
                next = parseCustomerOrderCsv(text);
            }
            entries = next;
            finder.reset(true);
            cfg.set(serializeCustomerOrderCsv(entries));
            cfg.invalidate();
            resetEditableTableScroll(tableWrap);
            renderTable();
            showToast({
                variant: 'success',
                title: cfg.toastTitle,
                message: `${file.name}（${entries.length} 筆）`,
            });
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯入失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        } finally {
            fileInput.value = '';
        }
    });
}

function loadCustomerEntries(cfg: CustomerVariantBindings): CustomerOrderEntry[] {
    const overridden = cfg.get();
    return overridden === null ? [] : parseCustomerOrderCsv(overridden);
}

async function buildCustomerOrderXlsxBlob(
    entries: CustomerOrderEntry[],
    sheetName: string
): Promise<Blob> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(sheetName);
    ws.addRow(CUSTOMER_HEADER);
    for (const e of entries) ws.addRow([e.code, e.name]);
    ws.getColumn(1).width = 14;
    ws.getColumn(2).width = 22;
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
}

// ============================================================================
// 末五碼 (lastFiveDigit) — 對帳分頁的末五碼對照表
// ============================================================================

function bindLastFivePane(panel: HTMLElement): void {
    const tableWrap = panel.querySelector<HTMLElement>('[data-role="lastfive-table-wrap"]')!;
    const status = panel.querySelector<HTMLElement>('[data-role="lastfive-status"]')!;
    const importBtn = panel.querySelector<HTMLButtonElement>('[data-role="lastfive-import"]')!;
    const exportCsvBtn = panel.querySelector<HTMLButtonElement>('[data-role="lastfive-export-csv"]')!;
    const exportXlsxBtn = panel.querySelector<HTMLButtonElement>('[data-role="lastfive-export-xlsx"]')!;
    const addBtn = panel.querySelector<HTMLButtonElement>('[data-role="lastfive-add"]')!;
    const fileInput = panel.querySelector<HTMLInputElement>('[data-role="lastfive-file"]')!;

    let rows: LastFiveRow[] = [];
    const search = bindTableSearch(panel, 'lastfive', tableWrap, () => renderTable());
    let sort: {col: number; dir: 'asc' | 'desc'} | null = null;
    let matched = 0;
    /** 剛按「新增一列」的列：搜尋/排序中也先固定顯示在最上面，離開這列後才依搜尋、排序歸位 */
    let pinned: LastFiveRow | null = null;

    const refreshStatus = () => {
        const overridden = localSettings.hasLastFiveDigit();
        const tag = overridden
            ? '<span class="settings-badge settings-badge-overridden">已建立</span>'
            : '<span class="settings-badge settings-badge-default">尚未建立</span>';
        const countText = searchCountText(search.query().length > 0, matched, rows.length);
        status.innerHTML = `${tag}<span class="settings-status-text">${countText}</span>`;
    };

    const persist = () => {
        const csv = serializeLastFiveCsv(rows);
        localSettings.setLastFiveDigit(csv);
        invalidateBankInfos();
        refreshStatus();
    };

    /** 目前顯示的列在 rows 裡的索引；沒搜尋時就是原順序 */
    const visibleIndices = (): number[] =>
        filterRowIndices(rows, search.query(), (r) => LAST_FIVE_FIELDS.map((f) => r[f]), pinned);

    const renderTable = () => {
        const view = visibleIndices();
        const filtering = search.query().length > 0;
        matched = view.length;
        mountEditableTable(
            tableWrap,
            buildEditableTable({
                headers: LAST_FIVE_HEADER,
                rows: view.map((i) => rows[i]),
                rowToCells: (row) => [row.customerName, row.storeCode, row.customerLine, row.lastFiveDigit],
                rowTag: (row) => {
                    const a = autoLastFiveOf(row, autos);
                    return a ? `對帳自動加入 ${a.at}` : null;
                },
                sort,
                onSortHeader: (colIdx) => sortRows(colIdx),
                // 搜尋中畫面只有部分列，搬移的目標位置無從對應，先關掉
                reorderable: !filtering,
                emptyText: filtering && rows.length > 0 ? '沒有符合搜尋條件的資料。' : undefined,
                onCellChange: (dispIdx, colIdx, value) => {
                    const r = rows[view[dispIdx]];
                    if (!r) return;
                    if (colIdx === 0) r.customerName = value;
                    else if (colIdx === 1) r.storeCode = value;
                    else if (colIdx === 2) r.customerLine = value;
                    else if (colIdx === 3) r.lastFiveDigit = value;
                    // 改了內容後順序可能已不符排序（這裡刻意不重繪以保住游標，
                    // 表頭箭頭留到下次重繪才更新，但點擊方向要立刻回到升冪）
                    sort = null;
                    persist();
                },
                onDeleteRow: (dispIdx) => {
                    rows.splice(view[dispIdx], 1);
                    renderTable();
                    persist();
                },
                // 以下三個只在未搜尋時可觸發，此時 view 等同原順序，索引可直接使用；
                // 手動搬動／插入後順序已不符任何排序，清掉 sort 免得表頭指示與實際不符
                onMoveRow: (from, to) => {
                    moveItem(rows, from, to);
                    sort = null;
                    renderTable();
                    persist();
                },
                onInsertAbove: (rowIdx) => {
                    rows.splice(rowIdx, 0, emptyLastFiveRow());
                    sort = null;
                    renderTable();
                    persist();
                },
                onInsertBelow: (rowIdx) => {
                    rows.splice(rowIdx + 1, 0, emptyLastFiveRow());
                    sort = null;
                    renderTable();
                    persist();
                },
            })
        );
        refreshStatus();
    };

    /** 點表頭排序：升冪 ↔ 降冪，並把新順序一併存檔（匯出的順序也跟著變） */
    const sortRows = (colIdx: number) => {
        // 空表點表頭不做任何事：否則會寫入一份只有標題列的設定，狀態從「尚未建立」變成「已建立」
        if (rows.length === 0) return;
        const dir: 'asc' | 'desc' = sort?.col === colIdx && sort.dir === 'asc' ? 'desc' : 'asc';
        sort = {col: colIdx, dir};
        const field = LAST_FIVE_FIELDS[colIdx];
        const sign = dir === 'asc' ? 1 : -1;
        pinned = null;
        rows.sort((a, b) => sign * a[field].localeCompare(b[field], 'zh-Hant', {numeric: true}));
        resetEditableTableScroll(tableWrap);
        renderTable();
        persist();
    };

    /** 離開剛新增的那列：依原本的排序歸位（沒排序就留在最上面），搜尋中不符條件的就收起來 */
    const unpin = (next: EventTarget | null) => {
        if (!pinned) return;
        const keepSort = pinnedSort;
        pinned = null;
        pinnedSort = null;
        if (!keepSort && !search.query()) return;
        // 重繪前記下使用者點去的格子，重繪後把游標放回去
        const cell = next instanceof HTMLInputElement ? next.closest('td') : null;
        const tr = cell?.closest<HTMLElement>('tbody tr');
        const view = visibleIndices();
        const target = tr ? rows[view[Number(tr.dataset.rowIdx)]] : undefined;
        const col = cell && tr ? [...tr.querySelectorAll('td')].indexOf(cell) : -1;
        if (keepSort) {
            const field = LAST_FIVE_FIELDS[keepSort.col];
            const sign = keepSort.dir === 'asc' ? 1 : -1;
            rows.sort((a, b) => sign * a[field].localeCompare(b[field], 'zh-Hant', {numeric: true}));
            sort = keepSort;
            persist();
        }
        renderTable();
        if (target && col >= 0) {
            const di = visibleIndices().indexOf(rows.indexOf(target));
            const input = tableWrap.querySelectorAll<HTMLElement>('tbody tr')[di]?.querySelectorAll('td')[col]?.querySelector('input');
            input?.focus();
        }
    };
    let pinnedSort: {col: number; dir: 'asc' | 'desc'} | null = null;
    tableWrap.addEventListener('focusout', (ev) => {
        if (!pinned) return;
        const pinTr = tableWrap.querySelector<HTMLElement>('tbody tr:first-child');
        const next = (ev as FocusEvent).relatedTarget as Node | null;
        if (pinTr && next && pinTr.contains(next)) return;
        unpin(next);
    });

    // 初始載入：localStorage 沒值就空陣列起步（與其他兩個不同，無內建 fallback）
    rows = loadLastFiveRows();
    // 對帳 2.0 自動加入的列（只用來顯示標籤）；已被刪掉的紀錄順手清掉
    let autos = loadAutoLastFive().filter((a) => rows.some((r) => autoLastFiveOf(r, [a])));
    saveAutoLastFive(autos);
    renderTable();
    window.addEventListener(LASTFIVE_CHANGED_EVENT, () => {
        rows = loadLastFiveRows();
        autos = loadAutoLastFive();
        pinned = null;
        pinnedSort = null;
        sort = null;
        renderTable();
    });

    addBtn.addEventListener('click', () => {
        // 搜尋、排序中也先把新列固定在最上面，離開這列後才歸位
        const row = emptyLastFiveRow();
        rows.unshift(row);
        pinned = row;
        pinnedSort = sort;
        sort = null;
        renderTable();
        focusFirstRow(tableWrap);
        persist();
    });

    exportCsvBtn.addEventListener('click', () => {
        const csv = serializeLastFiveCsv(rows);
        const blob = new Blob([addBom(csv)], {type: 'text/csv;charset=utf-8'});
        saveAs(blob, '末五碼對照表.csv');
    });

    exportXlsxBtn.addEventListener('click', async () => {
        try {
            const blob = await buildLastFiveXlsxBlob(rows);
            saveAs(blob, '末五碼對照表.xlsx');
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯出失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', async () => {
        const file = fileInput.files?.[0];
        if (!file) return;
        try {
            const isXlsx = /\.xlsx?$/i.test(file.name);
            let next: LastFiveRow[];
            if (isXlsx) {
                const infos = await parseBankInfoXlsx(file);
                next = infos.map(bankInfoToRow);
            } else {
                const text = stripBom(await file.text());
                next = bankInfosToRows(parseBankInfoCsv(text));
            }
            rows = next;
            localSettings.setLastFiveDigit(serializeLastFiveCsv(rows));
            invalidateBankInfos();
            search.clear();
            sort = null;
            resetEditableTableScroll(tableWrap);
            renderTable();
            showToast({
                variant: 'success',
                title: '末五碼資料已匯入',
                message: `${file.name}（${rows.length} 筆）`,
            });
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯入失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        } finally {
            fileInput.value = '';
        }
    });
}

function loadLastFiveRows(): LastFiveRow[] {
    const overridden = localSettings.getLastFiveDigit();
    if (overridden === null) return [];
    return bankInfosToRows(parseBankInfoCsv(overridden));
}

function emptyLastFiveRow(): LastFiveRow {
    return {customerName: '', storeCode: '', customerLine: '', lastFiveDigit: ''};
}

function bankInfoToRow(info: BankInfo): LastFiveRow {
    return {
        customerName: info.customerName,
        storeCode: info.storeCode,
        customerLine: info.customerLine,
        lastFiveDigit: info.lastFiveDigit,
    };
}

function bankInfosToRows(infos: BankInfo[]): LastFiveRow[] {
    // 去重（與 BankInfoReader 對齊；storeCode 不參與比對）
    const out: LastFiveRow[] = [];
    for (const info of infos) {
        if (info.lastFiveDigit.length === 0) continue;
        const dup = out.some(
            (r) =>
                r.customerName === info.customerName &&
                r.customerLine === info.customerLine &&
                r.lastFiveDigit === info.lastFiveDigit
        );
        if (!dup) out.push(bankInfoToRow(info));
    }
    return out;
}

function serializeLastFiveCsv(rows: LastFiveRow[]): string {
    const infos: BankInfo[] = rows.map((r) => ({
        customerName: r.customerName,
        storeCode: r.storeCode,
        customerLine: r.customerLine,
        lastFiveDigit: r.lastFiveDigit,
    }));
    // 序列化時不過濾空白，讓使用者編輯中的列也能保留；讀取端 (bank-info-loader) 會略過空末五碼
    return serializeBankInfoCsv(dedupBankInfos(infos));
}

function dedupBankInfos(infos: BankInfo[]): BankInfo[] {
    const out: BankInfo[] = [];
    for (const info of infos) {
        if (!out.some((existing) => equalsBankInfo(existing, info))) out.push(info);
    }
    return out;
}

async function buildLastFiveXlsxBlob(rows: LastFiveRow[]): Promise<Blob> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('末五碼對照表');
    ws.addRow(LAST_FIVE_HEADER);
    for (const r of rows) {
        ws.addRow([r.customerName, r.storeCode, r.customerLine, r.lastFiveDigit]);
    }
    ws.getColumn(1).width = 18;
    ws.getColumn(2).width = 12;
    ws.getColumn(3).width = 12;
    ws.getColumn(4).width = 14;
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
}

// ============================================================================
// 預設排除店家 (defaultExcludedCustomers) — 數據分析開啟時自動勾入「排除客戶」
// ============================================================================

function bindDefaultExcludedPane(panel: HTMLElement): void {
    const role = (suffix: string) => `[data-role="default-excluded-${suffix}"]`;
    const tableWrap = panel.querySelector<HTMLElement>(role('table-wrap'))!;
    const status = panel.querySelector<HTMLElement>(role('status'))!;
    const importBtn = panel.querySelector<HTMLButtonElement>(role('import'))!;
    const exportCsvBtn = panel.querySelector<HTMLButtonElement>(role('export-csv'))!;
    const exportXlsxBtn = panel.querySelector<HTMLButtonElement>(role('export-xlsx'))!;
    const addBtn = panel.querySelector<HTMLButtonElement>(role('add'))!;
    const fileInput = panel.querySelector<HTMLInputElement>(role('file'))!;

    let entries: DefaultExcludedCustomerEntry[] = loadInitialEntries();
    const finder = createTableFinder<DefaultExcludedCustomerEntry>(
        panel, 'default-excluded', tableWrap, (r) => [r.code, r.name]
    );

    function loadInitialEntries(): DefaultExcludedCustomerEntry[] {
        const csv = localSettings.getDefaultExcludedCustomers();
        return csv === null ? [] : parseDefaultExcludedCustomersCsv(csv);
    }

    const refreshStatus = () => {
        const overridden = localSettings.hasDefaultExcludedCustomers();
        const tag = overridden
            ? '<span class="settings-badge settings-badge-overridden">已建立</span>'
            : '<span class="settings-badge settings-badge-default">尚未建立</span>';
        status.innerHTML = `${tag}<span class="settings-status-text">共 ${entries.length} 筆</span>`;
    };

    const persist = () => {
        const csv = serializeDefaultExcludedCustomersCsv(entries);
        localSettings.setDefaultExcludedCustomers(csv);
        invalidateDefaultExcludedCustomers();
        refreshStatus();
    };

    const renderTable = () => {
        mountEditableTable(
            tableWrap,
            buildEditableTable(finder.spec(entries, {
                headers: DEFAULT_EXCLUDED_HEADER,
                rowToCells: (row) => [row.code, row.name],
                onCellChange: (rowIdx, colIdx, value) => {
                    const r = entries[rowIdx];
                    if (!r) return;
                    if (colIdx === 0) r.code = value;
                    else if (colIdx === 1) r.name = value;
                    persist();
                },
                onDeleteRow: (rowIdx) => {
                    entries.splice(rowIdx, 1);
                    renderTable();
                    persist();
                },
                onMoveRow: (from, to) => {
                    moveItem(entries, from, to);
                    renderTable();
                    persist();
                },
                onInsertAbove: (rowIdx) => {
                    entries.splice(rowIdx, 0, {code: '', name: ''});
                    renderTable();
                    persist();
                },
                onInsertBelow: (rowIdx) => {
                    entries.splice(rowIdx + 1, 0, {code: '', name: ''});
                    renderTable();
                    persist();
                },
            }))
        );
        refreshStatus();
    };

    renderTable();

    addBtn.addEventListener('click', () => {
        const entry = {code: '', name: ''};
        entries.unshift(entry);
        renderTable();
        focusFirstRow(tableWrap);
        persist();
    });

    exportCsvBtn.addEventListener('click', () => {
        const csv = serializeDefaultExcludedCustomersCsv(entries);
        const blob = new Blob([addBom(csv)], {type: 'text/csv;charset=utf-8'});
        saveAs(blob, '預設排除店家.csv');
    });

    exportXlsxBtn.addEventListener('click', async () => {
        try {
            const blob = await buildDefaultExcludedXlsxBlob(entries);
            saveAs(blob, '預設排除店家.xlsx');
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯出失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        }
    });

    importBtn.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', async () => {
        const file = fileInput.files?.[0];
        if (!file) return;
        try {
            const isXlsx = /\.xlsx?$/i.test(file.name);
            let next: DefaultExcludedCustomerEntry[];
            if (isXlsx) {
                next = collectDefaultExcludedEntries(await readXlsxAsRows(file));
            } else {
                const text = stripBom(await file.text());
                next = parseDefaultExcludedCustomersCsv(text);
            }
            entries = next;
            finder.reset(true);
            localSettings.setDefaultExcludedCustomers(serializeDefaultExcludedCustomersCsv(entries));
            invalidateDefaultExcludedCustomers();
            resetEditableTableScroll(tableWrap);
            renderTable();
            showToast({
                variant: 'success',
                title: '預設排除店家已匯入',
                message: `${file.name}（${entries.length} 筆）`,
            });
        } catch (err) {
            console.error(err);
            showToast({
                variant: 'error',
                title: '匯入失敗',
                message: err instanceof Error ? err.message : String(err),
            });
        } finally {
            fileInput.value = '';
        }
    });
}

async function buildDefaultExcludedXlsxBlob(
    entries: DefaultExcludedCustomerEntry[]
): Promise<Blob> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('預設排除店家');
    ws.addRow(DEFAULT_EXCLUDED_HEADER);
    for (const e of entries) ws.addRow([e.code, e.name]);
    ws.getColumn(1).width = 14;
    ws.getColumn(2).width = 22;
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
}

// ============================================================================
// 共用：可編輯表格
// ============================================================================

interface EditableTableSpec<T> {
    headers: string[];
    rows: T[];
    rowToCells: (row: T) => string[];
    onCellChange: (rowIdx: number, colIdx: number, value: string) => void;
    onDeleteRow: (rowIdx: number) => void;
    onMoveRow: (from: number, to: number) => void;
    onInsertAbove: (rowIdx: number) => void;
    onInsertBelow: (rowIdx: number) => void;
    /** 傳入 onSortHeader 時表頭可點擊排序；sort 為目前排序狀態（null = 未排序） */
    sort?: {col: number; dir: 'asc' | 'desc'} | null;
    onSortHeader?: (colIdx: number) => void;
    /** false 時隱藏拖曳／上下移／插入：畫面被篩選過，搬移會搬到錯的位置 */
    reorderable?: boolean;
    /** 沒有資料時顯示的文字 */
    emptyText?: string;
    /** 列尾小標籤（例：對帳自動加入 M/D）；回傳 null 不顯示 */
    rowTag?: (row: T) => string | null;
    /** 列的額外 class（例：搜尋找位置的標亮）；回傳 null 不加 */
    rowClass?: (row: T, rowIdx: number) => string | null;
}

function buildEditableTable<T>(spec: EditableTableSpec<T>): HTMLElement {
    const reorderable = spec.reorderable !== false;
    const table = document.createElement('table');
    table.className = 'settings-table';

    const thead = document.createElement('thead');
    const headerRow = document.createElement('tr');
    if (reorderable) {
        const thGrip = document.createElement('th');
        thGrip.className = 'settings-table-grip-col';
        thGrip.setAttribute('aria-label', '拖曳排序');
        headerRow.appendChild(thGrip);
    }
    spec.headers.forEach((h, colIdx) => {
        const th = document.createElement('th');
        th.textContent = h;
        const onSortHeader = spec.onSortHeader;
        if (onSortHeader) {
            const active = spec.sort?.col === colIdx ? spec.sort : null;
            th.className = 'is-sortable';
            th.tabIndex = 0;
            // 不加 role="button"：那會蓋掉 columnheader，讓 aria-sort 對螢幕閱讀器失效
            th.setAttribute('aria-sort', active ? (active.dir === 'asc' ? 'ascending' : 'descending') : 'none');
            th.title = `點擊依「${h}」排序`;
            const mark = document.createElement('span');
            mark.className = active ? 'sort-indicator is-active' : 'sort-indicator';
            mark.textContent = active ? (active.dir === 'asc' ? '↑' : '↓') : '⇅';
            th.appendChild(mark);
            th.addEventListener('click', () => onSortHeader(colIdx));
            th.addEventListener('keydown', (ev) => {
                if (ev.key === 'Enter' || ev.key === ' ') {
                    ev.preventDefault();
                    onSortHeader(colIdx);
                }
            });
        }
        headerRow.appendChild(th);
    });
    const thAction = document.createElement('th');
    thAction.className = 'settings-table-action-col';
    thAction.textContent = '';
    headerRow.appendChild(thAction);
    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');

    if (spec.rows.length === 0) {
        const tr = document.createElement('tr');
        const td = document.createElement('td');
        td.colSpan = spec.headers.length + (reorderable ? 2 : 1);
        td.className = 'settings-table-empty';
        td.textContent = spec.emptyText ?? '尚無資料，點選「新增一列」或「匯入 CSV」開始。';
        tr.appendChild(td);
        tbody.appendChild(tr);
    } else {
        spec.rows.forEach((row, rowIdx) => {
            const tr = document.createElement('tr');
            tr.dataset.rowIdx = String(rowIdx);
            const extraClass = spec.rowClass?.(row, rowIdx);
            if (extraClass) tr.className = extraClass;

            // grip column —— 拖曳手柄
            if (reorderable) {
                const gripTd = document.createElement('td');
                gripTd.className = 'settings-table-grip-col';
                const gripBtn = document.createElement('button');
                gripBtn.type = 'button';
                gripBtn.className = 'settings-table-grip';
                gripBtn.title = '拖曳調整排序';
                gripBtn.setAttribute('aria-label', '拖曳調整排序');
                gripBtn.innerHTML = icon('grip', 16);
                // 預設整列 draggable=false，僅當在 grip 上 mousedown 才暫時打開，避免影響輸入框文字選取
                gripBtn.addEventListener('mousedown', () => {
                    tr.setAttribute('draggable', 'true');
                });
                gripBtn.addEventListener('mouseup', () => {
                    tr.setAttribute('draggable', 'false');
                });
                gripTd.appendChild(gripBtn);
                tr.appendChild(gripTd);
            }

            // 資料欄位
            const cells = spec.rowToCells(row);
            cells.forEach((value, colIdx) => {
                const td = document.createElement('td');
                const input = document.createElement('input');
                input.type = 'text';
                input.value = value;
                input.className = 'settings-table-input';
                input.addEventListener('input', () => {
                    spec.onCellChange(rowIdx, colIdx, input.value);
                });
                td.appendChild(input);
                tr.appendChild(td);
            });

            // 操作欄：往上插入 / 上移 / 下移 / 往下插入 / 刪除
            const actionTd = document.createElement('td');
            actionTd.className = 'settings-table-action-col';
            const actions = document.createElement('div');
            actions.className = 'settings-table-actions';
            const tag = spec.rowTag?.(row);
            if (tag) {
                const badge = document.createElement('span');
                badge.className = 'settings-badge settings-badge-overridden settings-row-tag';
                badge.textContent = tag;
                actions.appendChild(badge);
            }

            if (reorderable) {
                const insertAboveBtn = document.createElement('button');
                insertAboveBtn.type = 'button';
                insertAboveBtn.className = 'settings-table-row-btn';
                insertAboveBtn.title = '往上插入一筆';
                insertAboveBtn.setAttribute('aria-label', '在此列上方插入一筆');
                insertAboveBtn.innerHTML = icon('row-insert-above', 16);
                insertAboveBtn.addEventListener('click', () => spec.onInsertAbove(rowIdx));
                actions.appendChild(insertAboveBtn);

                const upBtn = document.createElement('button');
                upBtn.type = 'button';
                upBtn.className = 'settings-table-row-btn';
                upBtn.title = '上移';
                upBtn.setAttribute('aria-label', '上移此列');
                upBtn.innerHTML = icon('chevron-up', 16);
                upBtn.disabled = rowIdx === 0;
                upBtn.addEventListener('click', () => spec.onMoveRow(rowIdx, rowIdx - 1));
                actions.appendChild(upBtn);

                const downBtn = document.createElement('button');
                downBtn.type = 'button';
                downBtn.className = 'settings-table-row-btn';
                downBtn.title = '下移';
                downBtn.setAttribute('aria-label', '下移此列');
                downBtn.innerHTML = icon('chevron-down', 16);
                downBtn.disabled = rowIdx === spec.rows.length - 1;
                downBtn.addEventListener('click', () => spec.onMoveRow(rowIdx, rowIdx + 1));
                actions.appendChild(downBtn);

                const insertBelowBtn = document.createElement('button');
                insertBelowBtn.type = 'button';
                insertBelowBtn.className = 'settings-table-row-btn';
                insertBelowBtn.title = '往下插入一筆';
                insertBelowBtn.setAttribute('aria-label', '在此列下方插入一筆');
                insertBelowBtn.innerHTML = icon('row-insert-below', 16);
                insertBelowBtn.addEventListener('click', () => spec.onInsertBelow(rowIdx));
                actions.appendChild(insertBelowBtn);
            }

            const delBtn = document.createElement('button');
            delBtn.type = 'button';
            delBtn.className = 'settings-table-row-btn settings-table-row-btn-danger';
            delBtn.title = '刪除此列';
            delBtn.setAttribute('aria-label', '刪除此列');
            delBtn.innerHTML = icon('trash', 16);
            delBtn.addEventListener('click', () => spec.onDeleteRow(rowIdx));
            actions.appendChild(delBtn);

            actionTd.appendChild(actions);
            tr.appendChild(actionTd);

            tbody.appendChild(tr);
        });
    }

    if (reorderable) attachDragHandlers(tbody, spec.onMoveRow);

    table.appendChild(tbody);

    const wrap = document.createElement('div');
    wrap.className = 'settings-table-scroll';
    wrap.appendChild(table);
    return wrap;
}

// ============================================================================
// 表格搜尋（各子分頁共用）
// ============================================================================

/**
 * 搜尋框 HTML：放在工具列與表格之間，data-role 為 `${prefix}-search` / `${prefix}-search-clear`。
 * withNav 為 true 時是「找位置」模式：旁邊多 ↑ ↓ 與「第 n / 共 m 筆」（data-role `${prefix}-search-prev/next/pos`）。
 */
function searchBarHtml(prefix: string, placeholder: string, withNav = false): string {
    const bar = `
        <div class="settings-search-bar">
          <input type="search" class="settings-search-input" data-role="${prefix}-search"
                 placeholder="${placeholder}" autocomplete="off">
          <button type="button" class="settings-search-clear" data-role="${prefix}-search-clear" aria-label="清除搜尋" hidden>✕</button>
        </div>`;
    if (!withNav) return bar;
    return `
        <div class="settings-search-row">
          ${bar}
          <div class="settings-search-nav" data-role="${prefix}-search-nav" hidden>
            <button type="button" class="settings-table-row-btn" data-role="${prefix}-search-prev"
                    title="上一筆（Shift+Enter）" aria-label="上一筆符合的資料">${icon('chevron-up', 16)}</button>
            <button type="button" class="settings-table-row-btn" data-role="${prefix}-search-next"
                    title="下一筆（Enter）" aria-label="下一筆符合的資料">${icon('chevron-down', 16)}</button>
            <span class="settings-search-pos" data-role="${prefix}-search-pos" aria-live="polite"></span>
          </div>
        </div>`;
}

interface TableSearch {
    /** 目前的搜尋字（去頭尾空白、轉小寫）；空字串＝沒在搜尋 */
    query(): string;
    /** 清空搜尋框（不重繪，由呼叫端自己決定何時重繪） */
    clear(): void;
}

/** 綁定搜尋框：輸入即時篩選（中文組字中不篩），✕ 清空恢復全部；有變動就呼叫 onChange 重繪 */
function bindTableSearch(
    panel: HTMLElement,
    prefix: string,
    tableWrap: HTMLElement,
    onChange: () => void
): TableSearch {
    const input = panel.querySelector<HTMLInputElement>(`[data-role="${prefix}-search"]`)!;
    const clearBtn = panel.querySelector<HTMLButtonElement>(`[data-role="${prefix}-search-clear"]`)!;
    let query = '';

    const clear = () => {
        input.value = '';
        query = '';
        clearBtn.hidden = true;
    };

    const apply = () => {
        query = input.value;
        clearBtn.hidden = query.length === 0;
        resetEditableTableScroll(tableWrap);
        onChange();
    };

    input.addEventListener('input', (ev) => {
        clearBtn.hidden = input.value.length === 0;
        // 中文輸入法組字途中也會發 input，這時拿到的是拼音片段（ㄨㄤ…），
        // 直接篩選會讓列表在打字中途變成「沒有符合的資料」，等組字完成再篩
        if ((ev as InputEvent).isComposing) return;
        apply();
    });
    input.addEventListener('compositionend', apply);

    clearBtn.addEventListener('click', () => {
        clear();
        resetEditableTableScroll(tableWrap);
        onChange();
        input.focus();
    });

    return {query: () => query.trim().toLowerCase(), clear};
}

/** 符合搜尋字的列在 rows 裡的索引（保持原順序）；pinned 列不論是否符合都固定排第一 */
function filterRowIndices<T>(
    rows: T[],
    q: string,
    fieldsOf: (row: T) => string[],
    pinned: T | null = null
): number[] {
    const all = rows.map((_, i) => i);
    if (q.length === 0) return all;
    const pin = pinned ? rows.indexOf(pinned) : -1;
    return [
        ...(pin >= 0 ? [pin] : []),
        ...all.filter((i) => i !== pin && fieldsOf(rows[i]).some((v) => v.toLowerCase().includes(q))),
    ];
}

function searchCountText(searching: boolean, matched: number, total: number): string {
    return searching ? `符合 ${matched} 筆 / 共 ${total} 筆` : `共 ${total} 筆`;
}

type RowCallbacks<T> = Omit<EditableTableSpec<T>, 'rows' | 'reorderable' | 'emptyText' | 'rowClass'>;

interface TableFinder<T> {
    /** 組出表格 spec：全部列照常顯示、可拖曳／上下移／插入／刪除；符合搜尋的列加上標亮 class */
    spec(rows: T[], callbacks: RowCallbacks<T>): EditableTableSpec<T>;
    /** 資料整份被換掉時呼叫：放掉目前所在那筆；clearQuery 為 true 時一併清空搜尋（例：匯入檔案） */
    reset(clearQuery: boolean): void;
}

/**
 * 「找位置」搜尋（帳單排序、單日數量、客戶排序、預設排除店家共用）。
 * 不篩選：整張表照常顯示，只把符合的列淡色標示、目前所在那筆明顯標亮並捲過去，
 * 找到後可以直接拖曳調整位置。Enter／↓ 下一筆、Shift+Enter／↑ 上一筆，循環。
 */
function createTableFinder<T>(
    panel: HTMLElement,
    prefix: string,
    tableWrap: HTMLElement,
    fieldsOf: (row: T) => string[]
): TableFinder<T> {
    const el = <E extends HTMLElement>(name: string) =>
        panel.querySelector<E>(`[data-role="${prefix}-search${name}"]`)!;
    const input = el<HTMLInputElement>('');
    const clearBtn = el<HTMLButtonElement>('-clear');
    const nav = el<HTMLElement>('-nav');
    const prevBtn = el<HTMLButtonElement>('-prev');
    const nextBtn = el<HTMLButtonElement>('-next');
    const pos = el<HTMLElement>('-pos');

    let query = '';
    let rows: T[] = [];
    /** 符合的列在 rows 裡的索引（原順序） */
    let matches: number[] = [];
    let matchSet = new Set<number>();
    /** 目前所在那筆在 matches 裡的順位；-1 = 沒有 */
    let cur = -1;
    /** 目前所在那筆的資料列：重繪（拖曳、刪除…）後用它找回同一列 */
    let curRow: T | null = null;

    const normalized = () => query.trim().toLowerCase();

    /** 依目前搜尋字重算符合的列；目前所在那筆優先維持在同一個資料列，找不到就維持同一個順位 */
    const recompute = () => {
        const q = normalized();
        matches = [];
        if (q) {
            rows.forEach((r, i) => {
                if (fieldsOf(r).some((v) => v.toLowerCase().includes(q))) matches.push(i);
            });
        }
        matchSet = new Set(matches);
        if (matches.length === 0) {
            cur = -1;
            curRow = null;
            return;
        }
        const keep = curRow ? matches.indexOf(rows.indexOf(curRow)) : -1;
        cur = keep >= 0 ? keep : Math.min(Math.max(cur, 0), matches.length - 1);
        curRow = rows[matches[cur]];
    };

    const classOf = (rowIdx: number): string | null => {
        if (cur >= 0 && rowIdx === matches[cur]) return 'is-search-current';
        return matchSet.has(rowIdx) ? 'is-search-match' : null;
    };

    const paintNav = () => {
        clearBtn.hidden = input.value.length === 0;
        nav.hidden = normalized().length === 0;
        pos.textContent = matches.length > 0 ? `第 ${cur + 1} / 共 ${matches.length} 筆` : '沒有符合的資料';
        prevBtn.disabled = matches.length === 0;
        nextBtn.disabled = matches.length === 0;
    };

    /** 不重繪表格，直接更新現有列的標亮（打字搜尋、跳筆、編輯格子時用，游標不會跑掉） */
    const paintRows = () => {
        tableWrap.querySelectorAll<HTMLElement>('tbody tr[data-row-idx]').forEach((tr) => {
            const c = classOf(Number(tr.dataset.rowIdx));
            tr.classList.toggle('is-search-current', c === 'is-search-current');
            tr.classList.toggle('is-search-match', c === 'is-search-match');
        });
    };

    /** 把目前所在那筆捲到表格可視區中間 */
    const scrollToCurrent = () => {
        if (cur < 0) return;
        const scroll = tableWrap.querySelector<HTMLElement>('.settings-table-scroll');
        const tr = tableWrap.querySelector<HTMLElement>(`tbody tr[data-row-idx="${matches[cur]}"]`);
        if (!scroll || !tr) return;
        const delta = tr.getBoundingClientRect().top - scroll.getBoundingClientRect().top;
        const theadH = scroll.querySelector('thead')?.getBoundingClientRect().height ?? 0;
        scroll.scrollTop += delta - theadH - (scroll.clientHeight - theadH - tr.offsetHeight) / 2;
        // 表格本身在視窗外時，把那列也拉進視窗
        const r = tr.getBoundingClientRect();
        if (r.top < 0 || r.bottom > window.innerHeight) tr.scrollIntoView({block: 'nearest'});
    };

    const refresh = (scroll: boolean) => {
        paintNav();
        paintRows();
        if (scroll) scrollToCurrent();
    };

    const apply = () => {
        query = input.value;
        // 新的搜尋字：從第一筆符合的列開始
        cur = 0;
        curRow = null;
        recompute();
        refresh(true);
    };

    const step = (delta: number) => {
        if (matches.length === 0) return;
        cur = (cur + delta + matches.length) % matches.length;
        curRow = rows[matches[cur]];
        refresh(true);
    };

    input.addEventListener('input', (ev) => {
        clearBtn.hidden = input.value.length === 0;
        // 中文輸入法組字途中拿到的是拼音片段，等組字完成再找
        if ((ev as InputEvent).isComposing) return;
        apply();
    });
    input.addEventListener('compositionend', apply);
    input.addEventListener('keydown', (ev) => {
        if (ev.key !== 'Enter' || ev.isComposing || ev.keyCode === 229) return;
        ev.preventDefault();
        step(ev.shiftKey ? -1 : 1);
    });
    prevBtn.addEventListener('click', () => step(-1));
    nextBtn.addEventListener('click', () => step(1));
    clearBtn.addEventListener('click', () => {
        input.value = '';
        query = '';
        recompute();
        refresh(false);
        input.focus();
    });

    return {
        spec(next, cb) {
            rows = next;
            recompute();
            paintNav();
            return {
                ...cb,
                rows: next,
                reorderable: true,
                rowClass: (_row, i) => classOf(i),
                onCellChange: (rowIdx, colIdx, value) => {
                    cb.onCellChange(rowIdx, colIdx, value);
                    // 改了內容可能變成符合／不符合：只更新標亮，不重繪（不打斷輸入）
                    recompute();
                    refresh(false);
                },
            };
        },
        reset(clearQuery) {
            curRow = null;
            cur = 0;
            if (clearQuery) {
                input.value = '';
                query = '';
            }
        },
    };
}

/**
 * 把新表格換進 host，並沿用原本的捲動位置。
 * 每次 renderTable 都會重建整個 .settings-table-scroll 容器（拖曳排序、上下移、插入、刪除都會觸發），
 * 若不還原捲動位置，列表就會跳回置頂。
 */
function mountEditableTable(host: HTMLElement, next: HTMLElement): void {
    const prev = host.querySelector<HTMLElement>('.settings-table-scroll');
    const prevScrollTop = prev?.scrollTop ?? 0;
    const prevScrollLeft = prev?.scrollLeft ?? 0;
    host.innerHTML = '';
    host.appendChild(next);
    next.scrollTop = prevScrollTop;
    next.scrollLeft = prevScrollLeft;
}

/** 「新增一列」後：新列放在最上面，捲到看得到它並把游標放在第一格，可以直接打字。 */
function focusFirstRow(host: HTMLElement): void {
    const scroll = host.querySelector<HTMLElement>('.settings-table-scroll');
    if (scroll) scroll.scrollTop = 0;
    const input = host.querySelector<HTMLInputElement>('tbody tr:first-child .settings-table-input');
    if (!input) return;
    input.scrollIntoView({block: 'center'});
    input.focus({preventScroll: true});
}

/** 整份資料被替換（匯入檔案）時先呼叫，讓接下來的重繪回到列表頂端而非沿用舊位置。 */
function resetEditableTableScroll(host: HTMLElement): void {
    const el = host.querySelector<HTMLElement>('.settings-table-scroll');
    if (el) {
        el.scrollTop = 0;
        el.scrollLeft = 0;
    }
}

function attachDragHandlers(
    tbody: HTMLElement,
    onMoveRow: (from: number, to: number) => void
): void {
    let sourceIdx: number | null = null;

    const clearDropMarks = () => {
        tbody.querySelectorAll<HTMLElement>('tr').forEach((tr) => {
            tr.classList.remove('is-drop-above', 'is-drop-below');
        });
    };

    tbody.addEventListener('dragstart', (e) => {
        const tr = (e.target as HTMLElement).closest('tr');
        if (!tr || tr.dataset.rowIdx === undefined) return;
        sourceIdx = Number(tr.dataset.rowIdx);
        tr.classList.add('is-dragging');
        e.dataTransfer?.setData('text/plain', String(sourceIdx));
        if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
    });

    tbody.addEventListener('dragover', (e) => {
        if (sourceIdx === null) return;
        const tr = (e.target as HTMLElement).closest('tr');
        if (!tr || tr.dataset.rowIdx === undefined) return;
        e.preventDefault();
        if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';

        const rect = tr.getBoundingClientRect();
        const isAbove = e.clientY < rect.top + rect.height / 2;
        clearDropMarks();
        tr.classList.add(isAbove ? 'is-drop-above' : 'is-drop-below');
    });

    tbody.addEventListener('drop', (e) => {
        if (sourceIdx === null) return;
        const tr = (e.target as HTMLElement).closest('tr');
        if (!tr || tr.dataset.rowIdx === undefined) return;
        e.preventDefault();

        const targetRowIdx = Number(tr.dataset.rowIdx);
        const rect = tr.getBoundingClientRect();
        const isAbove = e.clientY < rect.top + rect.height / 2;
        const insertBefore = isAbove ? targetRowIdx : targetRowIdx + 1;

        clearDropMarks();
        const from = sourceIdx;
        sourceIdx = null;
        if (from === insertBefore || from + 1 === insertBefore) return;
        // insertBefore 為「插入到此位置」(0..length) 語意；換算成 onMoveRow 期望的「最終目標索引」
        const finalIdx = from < insertBefore ? insertBefore - 1 : insertBefore;
        onMoveRow(from, finalIdx);
    });

    tbody.addEventListener('dragend', () => {
        sourceIdx = null;
        clearDropMarks();
        tbody.querySelectorAll<HTMLElement>('tr.is-dragging').forEach((tr) => {
            tr.classList.remove('is-dragging');
            tr.setAttribute('draggable', 'false');
        });
    });
}

/**
 * 將陣列中的元素從 `from` 移到「最終目標索引 `to`」（0..length-1），
 * 上/下箭頭與 drag-and-drop 都先換算成此語意再呼叫。
 */
function moveItem<T>(arr: T[], from: number, to: number): void {
    if (from === to) return;
    if (from < 0 || from >= arr.length) return;
    const clamped = Math.max(0, Math.min(arr.length - 1, to));
    const [item] = arr.splice(from, 1);
    arr.splice(clamped, 0, item);
}

// ============================================================================
// CSV 工具
// ============================================================================

function addBom(text: string): string {
    return '﻿' + text;
}

function stripBom(text: string): string {
    return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}
