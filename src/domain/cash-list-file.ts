/**
 * 現金店家名單的匯出檔與匯入比較，用來把名單搬到另一台電腦。純邏輯，不碰 DOM 與 localStorage。
 *
 * 用 JSON 而不用 CSV：CSV 被 Excel 打開再存檔，代號開頭的 0 會不見。
 */

import {CASH_ASKS, type CashStore, onlyCash} from '@/domain/cash-store-list';

const FILE_TYPE = 'bii-cash-stores';
const FILE_VERSION = 1;

export interface CashListFile {
    stores: CashStore[];
    /** ISO 時間；讀不到時為空字串 */
    exportedAt: string;
}

/** 匯入會造成的改變：前三項只看現金店家；records 是其他有不同的店（店名、選過的紀錄、待確認）。 */
export interface CashListDiff {
    added: CashStore[];
    removed: CashStore[];
    /** 內容是匯入後的樣子 */
    taxChanged: CashStore[];
    records: number;
}

/** 訊息直接給使用者看。 */
export class CashListFileError extends Error {}

export function buildCashListFile(stores: ReadonlyArray<CashStore>, now = new Date()): {filename: string; text: string} {
    const day = [now.getFullYear(), now.getMonth() + 1, now.getDate()].map((n) => String(n).padStart(2, '0')).join('');
    return {
        filename: `現金店家名單_${day}.json`,
        text: JSON.stringify({type: FILE_TYPE, version: FILE_VERSION, exportedAt: now.toISOString(), stores}, null, 2),
    };
}

/** 任何一筆看不懂就整份不收，避免只匯入一半。 */
export function parseCashListFile(content: string): CashListFile {
    const text = content.replace(/^\uFEFF/, '').trim();
    if (text === '') throw new CashListFileError('這個檔案是空的，請回原本那台電腦重新匯出一次');
    // Excel 檔的開頭：.xlsx 是 PK，舊的 .xls 不是文字
    if (text.startsWith('PK') || text.includes('\0')) {
        throw new CashListFileError('這是 Excel 檔（例如出貨單或對帳單），不是名單檔。請選「匯出名單」下載的檔案，檔名是「現金店家名單_日期」');
    }

    let raw: unknown;
    try {
        raw = JSON.parse(text);
    } catch {
        throw new CashListFileError(text.startsWith('{')
            ? '這個檔案壞掉或不完整，請回原本那台電腦重新匯出一次'
            : '這不是名單檔。請選「匯出名單」下載的檔案，檔名是「現金店家名單_日期」');
    }
    const obj = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>;
    if (obj.type !== FILE_TYPE) {
        throw new CashListFileError('cargoSort' in obj
            ? '這是設定頁「匯出全部設定」的檔案，不是名單檔。請在原本那台電腦的這一頁按「匯出名單」'
            : '這不是名單檔。請選「匯出名單」下載的檔案，檔名是「現金店家名單_日期」');
    }
    if (obj.version !== FILE_VERSION) {
        throw new CashListFileError('這個檔案和現在的網站版本不合，請把兩台電腦的網頁都重新整理，再匯出一次');
    }

    const stores = Array.isArray(obj.stores) ? obj.stores.map(toStore) : [null];
    const valid = stores.filter((s) => s !== null);
    if (valid.length < stores.length || new Set(valid.map((s) => s.code)).size < valid.length) {
        throw new CashListFileError('這個檔案的內容壞掉了，請回原本那台電腦重新匯出一次');
    }
    if (onlyCash(valid).length === 0) throw new CashListFileError('這個檔案裡沒有任何現金店家');
    return {stores: valid, exportedAt: typeof obj.exportedAt === 'string' ? obj.exportedAt : ''};
}

function toStore(raw: unknown): CashStore | null {
    const {code, name, isCash, needTax, cashManual, taxManual, ask, askTax} = (raw ?? {}) as Record<string, unknown>;
    // 代號是數字代表被別的程式改過，開頭的 0 可能已經不見
    if (typeof code !== 'string' || code === '' || code !== code.trim() || typeof name !== 'string') return null;
    if (typeof isCash !== 'boolean' || typeof needTax !== 'boolean' || typeof cashManual !== 'boolean') return null;
    if (typeof taxManual !== 'boolean' || typeof askTax !== 'boolean') return null;
    const knownAsk = ask === '' ? '' : CASH_ASKS.find((x) => x === ask);
    if (knownAsk === undefined) return null;
    return {code, name, isCash, needTax, cashManual, taxManual, ask: knownAsk, askTax};
}

export function diffCashStores(current: ReadonlyArray<CashStore>, incoming: ReadonlyArray<CashStore>): CashListDiff {
    const before = new Map(current.map((s) => [s.code, s]));
    const after = new Map(incoming.map((s) => [s.code, s]));
    const added = onlyCash(incoming).filter((s) => !before.get(s.code)?.isCash);
    const removed = onlyCash(current).filter((s) => !after.get(s.code)?.isCash);
    const taxChanged = onlyCash(incoming).filter((s) => {
        const old = before.get(s.code);
        return old?.isCash && old.needTax !== s.needTax;
    });
    const listed = new Set([...added, ...removed, ...taxChanged].map((s) => s.code));
    const records = [...new Set([...before.keys(), ...after.keys()])]
        .filter((code) => !listed.has(code) && !sameStore(before.get(code), after.get(code))).length;
    return {added, removed, taxChanged, records};
}

const sameStore = (a: CashStore | undefined, b: CashStore | undefined): boolean =>
    a !== undefined && b !== undefined && (Object.keys(a) as Array<keyof CashStore>).every((k) => a[k] === b[k]);
