/**
 * 「完整備份」：把這台電腦瀏覽器裡的帳單工具資料原封不動裝進一個 JSON 檔，供搬到新網站用。
 *
 * - 只讀不寫：匯出前後 localStorage 完全不變（電腦名稱也只寫進檔案，不記在瀏覽器）
 * - 收所有 `bii.` 開頭的鍵與零售客戶標記，值是原始字串、不解析也不轉換；以後新增的 `bii.` 鍵會自動包含
 * - 版本欄位叫 `formatVersion`，不能叫 `version`：設定頁「匯入全部設定」只看 `version === 1`，
 *   同名會讓人誤把備份檔當設定檔匯入，反而清掉現有設定
 */

import Papa from 'papaparse';

export const FULL_BACKUP_TYPE = 'bii.full-backup';
export const FULL_BACKUP_FORMAT_VERSION = 1;

const KEY_PREFIX = 'bii.';
const RETAIL_KEY = 'cross-month-retail-codes';
const HANDFILL_BOOK_PREFIX = 'bii.handfill.book.';

export interface FullBackupPayload {
    type: typeof FULL_BACKUP_TYPE;
    formatVersion: typeof FULL_BACKUP_FORMAT_VERSION;
    exportedAt: string;
    appVersion: string;
    computerName: string;
    /** 儲存鍵 → 瀏覽器裡的原始字串 */
    data: Record<string, string>;
}

export interface BackupSummaryRow {
    label: string;
    count: number;
    unit: string;
    /** 有資料但格式讀不懂、算不出筆數；內容仍會原樣備份 */
    unreadable: boolean;
}

export type ReadableStorage = Pick<Storage, 'length' | 'key' | 'getItem'>;

/** 讀出所有要備份的鍵（依鍵名排序）。瀏覽器擋住存取時直接丟錯，不能產生看起來正常的空備份。 */
export function collectBackupData(storage: ReadableStorage = localStorage): Record<string, string> {
    const keys: string[] = [];
    for (let i = 0; i < storage.length; i++) {
        const key = storage.key(i);
        if (key !== null && (key.startsWith(KEY_PREFIX) || key === RETAIL_KEY)) keys.push(key);
    }
    const entries: Array<[string, string]> = [];
    for (const key of keys.sort()) {
        const value = storage.getItem(key);
        if (value !== null) entries.push([key, value]);
    }
    return Object.fromEntries(entries);
}

export function buildFullBackup(
    data: Record<string, string>,
    meta: {computerName: string; appVersion: string; now?: Date},
): FullBackupPayload {
    return {
        type: FULL_BACKUP_TYPE,
        formatVersion: FULL_BACKUP_FORMAT_VERSION,
        exportedAt: (meta.now ?? new Date()).toISOString(),
        appVersion: meta.appVersion,
        computerName: meta.computerName.trim(),
        data,
    };
}

/** 檔名帶電腦名稱與時間，多台電腦的檔案放一起才分得出來。 */
export function fullBackupFilename(computerName: string, now = new Date()): string {
    const p = (n: number) => String(n).padStart(2, '0');
    const stamp = `${now.getFullYear()}-${p(now.getMonth() + 1)}-${p(now.getDate())}-${p(now.getHours())}${p(now.getMinutes())}`;
    const safe = computerName.trim().replace(/[\\/:*?"<>|\s\u0000-\u001f]+/g, '_');
    return `bii-full-backup-${safe}-${stamp}.json`;
}

// ---------- 各類筆數（只供畫面顯示，算不出來也不影響備份內容） ----------

type Counter = (raw: string) => number;

const isObject = (v: unknown): v is Record<string, unknown> => !!v && typeof v === 'object' && !Array.isArray(v);

const objectOf = (v: unknown): Record<string, unknown> => {
    if (!isObject(v)) throw new Error('not an object');
    return v;
};

const listLength = (v: unknown): number => {
    if (!Array.isArray(v)) throw new Error('not an array');
    return v.length;
};

const items: Counter = (raw) => listLength(JSON.parse(raw));
const entries: Counter = (raw) => Object.keys(objectOf(JSON.parse(raw))).length;
const one: Counter = () => 1;
const csvRows: Counter = (raw) =>
    Papa.parse<string[]>(raw, {skipEmptyLines: 'greedy'}).data.slice(1).length;
const cashStores: Counter = (raw) =>
    Papa.parse<string[]>(raw, {skipEmptyLines: true}).data.slice(1).filter((r) => r[2] === '1').length;
const collectMonths: Counter = (raw) => Object.keys(objectOf(objectOf(JSON.parse(raw)).months)).length;
const collectMarks: Counter = (raw) => {
    const m = objectOf(JSON.parse(raw));
    return listLength(m.settled ?? []) + listLength(m.manual_debts ?? [])
        + Object.keys(objectOf(m.monthly ?? {})).length + Object.keys(objectOf(m.edits ?? {})).length;
};

const KINDS: ReadonlyArray<{label: string; unit: string; key: string; count: Counter}> = [
    {label: '催款：各月明細', unit: '個月', key: 'bii.auto-collect.history', count: collectMonths},
    {label: '催款：結清、手動欠款、月結、改過的訊息', unit: '筆', key: 'bii.auto-collect.marks', count: collectMarks},
    {label: '催款：訊息範本', unit: '份', key: 'bii.auto-collect.templates', count: one},
    {label: '催款：結清原因按鈕', unit: '個', key: 'bii.auto-collect.reason-chips', count: items},
    {label: '對帳：帳號對客戶的記憶', unit: '筆', key: 'bii.reconcileV2.memory', count: entries},
    {label: '對帳：漏付已處理', unit: '筆', key: 'bii.reconcileV2.missedIgnored', count: items},
    {label: '對帳：多店組合', unit: '筆', key: 'bii.reconcileV2.multiPick', count: entries},
    {label: '對帳：改選期別', unit: '筆', key: 'bii.reconcileV2.periodPick', count: entries},
    {label: '對帳：不是這家', unit: '筆', key: 'bii.reconcileV2.notThis', count: items},
    {label: '對帳：自動記下的末五碼', unit: '筆', key: 'bii.reconcileV2.autoLastFive', count: items},
    {label: '支出：每月支出', unit: '個月', key: 'bii.expense.months.v1', count: entries},
    {label: '支出：店務標記', unit: '筆', key: 'bii.expense.shop.v1', count: items},
    {label: '支出：營收快照', unit: '份', key: 'bii.expense.revenue.v1', count: entries},
    {label: '現金店家名單', unit: '家', key: 'bii.settings.cashStores.csv', count: cashStores},
    {label: '末五碼對照表', unit: '筆', key: 'bii.settings.lastFiveDigit.csv', count: csvRows},
    {label: '帳單排序、代送費、成本', unit: '筆', key: 'bii.settings.cargoSort.csv', count: csvRows},
    {label: '單日數量分類', unit: '筆', key: 'bii.settings.dailyReportList.csv', count: csvRows},
    {label: '帳單客戶排序', unit: '筆', key: 'bii.settings.customerOrder.bill.csv', count: csvRows},
    {label: '明細客戶排序', unit: '筆', key: 'bii.settings.customerOrder.overview.csv', count: csvRows},
    {label: '帳單客戶不加入順序', unit: '筆', key: 'bii.settings.customerOrderSkip.bill.csv', count: csvRows},
    {label: '明細客戶不加入順序', unit: '筆', key: 'bii.settings.customerOrderSkip.overview.csv', count: csvRows},
    {label: '預設排除店家', unit: '筆', key: 'bii.settings.defaultExcludedCustomers.csv', count: csvRows},
    {label: '順豐寄件設定', unit: '份', key: 'bii.sfShipping.settings.json', count: one},
    {label: '順豐常用收件人', unit: '筆', key: 'bii.sfShipping.favoriteReceivers.json', count: items},
    {label: '二聯發票設定', unit: '份', key: 'bii.invoice.v1', count: one},
    {label: '零售客戶標記', unit: '筆', key: RETAIL_KEY, count: items},
];

/** 各類資料筆數；沒有資料的類別也會列出，數量為 0。 */
export function summarizeBackup(data: Record<string, string>): BackupSummaryRow[] {
    const known = new Set(KINDS.map((k) => k.key));
    const books = Object.keys(data).filter((k) => k.startsWith(HANDFILL_BOOK_PREFIX)).length;
    const others = Object.keys(data).filter((k) => !known.has(k) && !k.startsWith(HANDFILL_BOOK_PREFIX)).length;
    return [
        {label: '手填本', count: books, unit: '本', unreadable: false},
        ...KINDS.map(({label, unit, key, count}): BackupSummaryRow => {
            const raw = data[key];
            if (raw === undefined) return {label, unit, count: 0, unreadable: false};
            try {
                return {label, unit, count: count(raw), unreadable: false};
            } catch {
                return {label, unit, count: 0, unreadable: true};
            }
        }),
        {label: '其他（畫面狀態、舊版資料）', count: others, unit: '項', unreadable: false},
    ];
}
