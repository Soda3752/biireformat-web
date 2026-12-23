/**
 * 客戶代碼排序的載入器：來源為 localStorage 中的 CSV 文字（雙欄，由設定頁管理）。
 *
 * 兩欄：客戶代碼 / 客戶名稱
 * - 排序語意只看「客戶代碼」(對應桌面版 OrderReader.kt)，「客戶名稱」僅作編輯時辨識用
 * - 帳單分頁與明細分頁各有一份排序，互不影響
 */

import Papa from 'papaparse';

import {insertIntoOrder} from '@/domain/customer-order-position';
import {LEGACY_CUSTOMER_ORDER_KEY, localSettings} from '@/infra/local-settings-store';

export interface CustomerOrderEntry {
    code: string;
    name: string;
}

export const CUSTOMER_ORDER_HEADER = ['客戶代碼', '客戶名稱'] as const;

export type CustomerOrderVariant = 'bill' | 'overview';

let cacheBill: CustomerOrderEntry[] | null = null;
let cacheOverview: CustomerOrderEntry[] | null = null;

migrateLegacyKeyOnce();

// ============================================================================
// 帳單客戶排序
// ============================================================================

export function loadCustomerOrderBill(): CustomerOrderEntry[] {
    if (cacheBill) return cacheBill;
    const csv = localSettings.getCustomerOrderBill();
    cacheBill = csv === null ? [] : parseCustomerOrderCsv(csv);
    return cacheBill;
}

export function getCustomerOrderBill(): CustomerOrderEntry[] {
    return loadCustomerOrderBill();
}

export function invalidateCustomerOrderBill(): void {
    cacheBill = null;
}

// ============================================================================
// 明細客戶排序
// ============================================================================

export function loadCustomerOrderOverview(): CustomerOrderEntry[] {
    if (cacheOverview) return cacheOverview;
    const csv = localSettings.getCustomerOrderOverview();
    cacheOverview = csv === null ? [] : parseCustomerOrderCsv(csv);
    return cacheOverview;
}

export function getCustomerOrderOverview(): CustomerOrderEntry[] {
    return loadCustomerOrderOverview();
}

export function invalidateCustomerOrderOverview(): void {
    cacheOverview = null;
}

/** 客戶排序在設定頁以外被改了（帳單／明細分頁勾選新店家按「加進順序」）；設定頁收到後重讀。detail.variant 標明哪一份。 */
export const CUSTOMER_ORDER_CHANGED_EVENT = 'bii:customer-order-changed';

/** 存一份新的帳單客戶排序，並通知設定頁重讀。 */
export function saveCustomerOrderBill(entries: CustomerOrderEntry[]): void {
    localSettings.setCustomerOrderBill(serializeCustomerOrderCsv(entries));
    invalidateCustomerOrderBill();
    window.dispatchEvent(new CustomEvent(CUSTOMER_ORDER_CHANGED_EVENT, {detail: {variant: 'bill'}}));
}

/** 存一份新的明細客戶排序，並通知設定頁重讀。 */
export function saveCustomerOrderOverview(entries: CustomerOrderEntry[]): void {
    localSettings.setCustomerOrderOverview(serializeCustomerOrderCsv(entries));
    invalidateCustomerOrderOverview();
    window.dispatchEvent(new CustomEvent(CUSTOMER_ORDER_CHANGED_EVENT, {detail: {variant: 'overview'}}));
}

// ============================================================================
// 讀到帳單時列出排序裡沒有的新店家，使用者勾選要加的；沒勾的記進「不加入順序」名單，下次不再列出
// ============================================================================

/** 「不加入順序」名單在別處被改了（帳單／明細分頁按「加進順序」或設定頁按「恢復」）；detail.variant 標明哪一份。 */
export const ORDER_SKIP_CHANGED_EVENT = 'bii:customer-order-skip-changed';

/** 某一份排序的「不加入順序」名單（依客戶代碼記；名稱只供辨識）。 */
export function getOrderSkip(variant: CustomerOrderVariant): CustomerOrderEntry[] {
    const csv = variant === 'bill' ? localSettings.getOrderSkipBill() : localSettings.getOrderSkipOverview();
    return csv === null ? [] : parseCustomerOrderCsv(csv);
}

export function saveOrderSkip(variant: CustomerOrderVariant, entries: CustomerOrderEntry[]): void {
    const csv = serializeCustomerOrderCsv(entries);
    if (variant === 'bill') localSettings.setOrderSkipBill(csv);
    else localSettings.setOrderSkipOverview(csv);
    window.dispatchEvent(new CustomEvent(ORDER_SKIP_CHANGED_EVENT, {detail: {variant}}));
}

/** 加進「不加入順序」名單（已在名單裡就不動）。 */
export function addOrderSkip(variant: CustomerOrderVariant, items: ReadonlyArray<CustomerOrderEntry>): void {
    const list = getOrderSkip(variant);
    const has = new Set(list.map((e) => e.code));
    for (const x of items) {
        const code = String(x.code ?? '').trim();
        if (!code || has.has(code)) continue;
        has.add(code);
        list.push({code, name: String(x.name ?? '').trim()});
    }
    saveOrderSkip(variant, list);
}

/** 從「不加入順序」名單移除（恢復：下次讀到又會列出來）。 */
export function removeOrderSkip(variant: CustomerOrderVariant, codes: ReadonlyArray<string>): void {
    const drop = new Set(codes);
    saveOrderSkip(variant, getOrderSkip(variant).filter((e) => !drop.has(e.code)));
}

/**
 * 把排序裡沒有的客戶加到後面（比對方式跟輸出排序一樣只看客戶代碼）：
 *  帳單客戶排序（bill）、明細客戶排序（overview）一樣：after＝排在這個代號後面；沒給就加在該線（代號第一碼）
 *  最後（該線還沒有人就放在下一線第一位之前）。
 *  同一次加多家時照傳入順序逐一插入，同線的新店家彼此照傳入順序（勾選列表照代碼排）。
 * 空代碼略過、同一家只加一次；既有列的順序與內容不動。回傳新排序與這次加了哪些（不改原陣列）。
 */
export function appendNewCustomers(
    _variant: CustomerOrderVariant, // 兩份排序規則已相同，保留參數讓呼叫端不用改
    entries: ReadonlyArray<CustomerOrderEntry>,
    customers: ReadonlyArray<{code: string; name: string; after?: string | null}>,
): {entries: CustomerOrderEntry[]; added: CustomerOrderEntry[]} {
    let out = [...entries];
    const known = new Set(out.map((e) => e.code));
    const added: CustomerOrderEntry[] = [];
    for (const c of customers) {
        const code = String(c.code ?? '').trim();
        if (!code || known.has(code)) continue;
        known.add(code);
        const entry = {code, name: String(c.name ?? '').trim()};
        added.push(entry);
        out = insertIntoOrder(out, entry, c.after || null);
    }
    return {entries: out, added};
}

/**
 * 這次讀到的帳單客戶裡，要列給使用者勾選的新店家：排序裡沒有、也不在「不加入順序」名單裡的
 * （空代碼略過、同一家只列一次、照代碼排）。排序尚未建立或是空的就不列（維持頁面上的提示）。
 */
export function findNewCustomers(
    variant: CustomerOrderVariant,
    customers: ReadonlyArray<{code: string; name: string}>,
): CustomerOrderEntry[] {
    const current = variant === 'bill' ? getCustomerOrderBill() : getCustomerOrderOverview();
    if (current.length === 0) return [];
    const known = new Set([...current, ...getOrderSkip(variant)].map((e) => e.code));
    const out: CustomerOrderEntry[] = [];
    for (const c of customers) {
        const code = String(c.code ?? '').trim();
        if (!code || known.has(code)) continue;
        known.add(code);
        out.push({code, name: String(c.name ?? '').trim()});
    }
    return out.sort((a, b) => a.code.localeCompare(b.code));
}

/**
 * 按「加進順序」：picked 加進該份排序（存檔、設定頁即時重讀），rejected 記進「不加入順序」名單。
 * 回傳實際加進排序的（已在排序裡的不重複加）。
 */
export function applyNewCustomers(
    variant: CustomerOrderVariant,
    picked: ReadonlyArray<{code: string; name: string; after?: string | null}>,
    rejected: ReadonlyArray<CustomerOrderEntry>,
): CustomerOrderEntry[] {
    const current = variant === 'bill' ? getCustomerOrderBill() : getCustomerOrderOverview();
    const {entries, added} = appendNewCustomers(variant, current, picked);
    if (added.length > 0) {
        if (variant === 'bill') saveCustomerOrderBill(entries);
        else saveCustomerOrderOverview(entries);
    }
    if (rejected.length > 0) addOrderSkip(variant, rejected);
    return added;
}

/**
 * 帳單頁按「加進順序」：勾選的同時加進帳單和明細兩份排序；沒勾的只記在帳單的「不加入順序」，不動明細。
 *  - 明細的位置跟帳單選的一樣（排在同一家後面）；明細沒有那一家就放該線最後，明細已有的不重複加、不移動。
 *  - 勾選的若在明細的「不加入順序」名單裡，一併移除。
 *  - 明細排序尚未建立或是空的就不碰（免得變成只有幾家的排序），overview 回傳 null。
 */
export function applyNewCustomersFromBill(
    picked: ReadonlyArray<{code: string; name: string; after?: string | null}>,
    rejected: ReadonlyArray<CustomerOrderEntry>,
): {bill: CustomerOrderEntry[]; overview: CustomerOrderEntry[] | null} {
    const bill = applyNewCustomers('bill', picked, rejected);
    if (getCustomerOrderOverview().length === 0) return {bill, overview: null};
    const overview = applyNewCustomers('overview', picked, []);
    const codes = new Set(picked.map((c) => c.code.trim()));
    if (getOrderSkip('overview').some((e) => codes.has(e.code))) removeOrderSkip('overview', [...codes]);
    return {bill, overview};
}

/** 通知用的白話：「8068 B70C、4092 月所」，太多就截斷。 */
export function describeAddedCustomers(added: ReadonlyArray<CustomerOrderEntry>, max = 10): string {
    const shown = added.slice(0, max).map((e) => `${e.code} ${e.name}`.trim()).join('、');
    return added.length > max ? `${shown} 等 ${added.length} 家` : shown;
}

// ============================================================================
// 共用 helper
// ============================================================================

export function parseCustomerOrderCsv(text: string): CustomerOrderEntry[] {
    const parsed = Papa.parse<string[]>(text, {header: false, skipEmptyLines: true});
    return collectCustomerEntries(parsed.data as string[][]);
}

/**
 * 解析雙欄客戶排序資料：
 * - 第一列若是 header（值等於「客戶代碼」）則跳過，否則保留為實際資料
 *   → 同時相容自家匯出的雙欄 header、舊版單欄 header、以及桌面版無 header 的 .xlsx
 * - 以「客戶代碼」為 key 去重；空白代碼略過
 * - 缺第二欄時 name 為空字串
 */
export function collectCustomerEntries(rows: string[][]): CustomerOrderEntry[] {
    const out: CustomerOrderEntry[] = [];
    const seen = new Set<string>();
    const startIdx =
        rows.length > 0 && (rows[0][0] ?? '').trim() === CUSTOMER_ORDER_HEADER[0] ? 1 : 0;
    for (let i = startIdx; i < rows.length; i++) {
        const row = rows[i];
        if (!row || row.length === 0) continue;
        const code = String(row[0] ?? '').trim();
        if (code.length === 0) continue;
        if (seen.has(code)) continue;
        seen.add(code);
        const name = String(row[1] ?? '').trim();
        out.push({code, name});
    }
    return out;
}

export function serializeCustomerOrderCsv(entries: CustomerOrderEntry[]): string {
    const data: string[][] = [
        Array.from(CUSTOMER_ORDER_HEADER),
        ...entries.map((e) => [e.code, e.name]),
    ];
    return Papa.unparse(data, {newline: '\n'});
}

/**
 * 一次性把舊的單一 customerOrder key 遷移到 bill / overview 兩份。
 * 遷移後刪除舊 key；之後啟動就直接走新 key。
 *
 * 規則：只有當新 key 都尚未設定時才複製（避免覆蓋使用者已分別調整過的內容）。
 */
function migrateLegacyKeyOnce(): void {
    let legacy: string | null = null;
    try {
        legacy = localStorage.getItem(LEGACY_CUSTOMER_ORDER_KEY);
    } catch {
        return;
    }
    if (legacy === null) return;

    if (!localSettings.hasCustomerOrderBill()) localSettings.setCustomerOrderBill(legacy);
    if (!localSettings.hasCustomerOrderOverview()) localSettings.setCustomerOrderOverview(legacy);
    try {
        localStorage.removeItem(LEGACY_CUSTOMER_ORDER_KEY);
    } catch {
        // ignore
    }
}
