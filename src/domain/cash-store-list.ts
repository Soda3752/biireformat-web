/**
 * 現金店家名單（存在這台電腦，隨「設定匯出／匯入」一起帶走）。
 *
 * 看過的店都記一筆（含不是現金的）；「新店家」＝這裡完全沒有紀錄的客戶代號。
 * 記住的現金店家不會自動移出、加稅也不會自動改，與新對帳單不同時只問一次（ask／askTax）。
 * 待確認狀態跟名單存在一起，重新整理後還在。
 */

import Papa from 'papaparse';

import {localSettings} from '@/infra/local-settings-store';

/**
 * 待確認的原因（空字串＝不用問）：
 * - new-bill：對帳單上的新店家，寫「現」，先算進現金
 * - new-delivery：出貨單上的新店家，先不算
 * - cash-on：原本記為非現金（不是使用者選的），新對帳單寫「現」，先算進現金
 * - cash-off：記住的現金店家，新對帳單沒寫「現」，先照樣算
 */
export const CASH_ASKS = ['new-bill', 'new-delivery', 'cash-on', 'cash-off'] as const;
export type CashAsk = (typeof CASH_ASKS)[number] | '';

export interface CashStore {
    code: string;
    name: string;
    isCash: boolean;
    needTax: boolean;
    /** 是不是現金由使用者決定過（手動增減或回答過），之後不跟著對帳單、也不再問 */
    cashManual: boolean;
    /** 要不要加稅由使用者決定過，之後不跟著對帳單、也不再問 */
    taxManual: boolean;
    ask: CashAsk;
    /** 對帳單寫的加稅與記住的相反，等使用者決定 */
    askTax: boolean;
}

/** 對帳單上讀到的一家店。 */
export interface BillStore {
    code: string;
    name: string;
    isCash: boolean;
    needTax: boolean;
}

export interface CashMergeResult {
    stores: CashStore[];
    /** 第一次從對帳單建立名單：全部直接記住，不逐家問 */
    firstBuild: boolean;
    /** 和對帳單寫的不同，但使用者決定過，所以不動也不問的 */
    kept: CashStore[];
}

const HEADER = ['客戶代碼', '客戶名稱', '現金', '加稅', '現金手動', '加稅手動', '待確認', '加稅待確認'];

const byCode = (a: {code: string}, b: {code: string}): number => a.code.localeCompare(b.code);

export const onlyCash = (stores: ReadonlyArray<CashStore>): CashStore[] => stores.filter((s) => s.isCash);

export const isPending = (s: CashStore): boolean => s.ask !== '' || s.askTax;

/** 使用者決定過「不收現金」的店（可以加回）。 */
export const manuallyRemoved = (stores: ReadonlyArray<CashStore>): CashStore[] =>
    stores.filter((s) => !s.isCash && s.cashManual);

/** 用店名或代號找，不分大小寫與全形半形；空白＝全部。 */
export function searchStores(stores: ReadonlyArray<CashStore>, query: string): CashStore[] {
    const norm = (x: string): string => x.normalize('NFKC').toLowerCase().replace(/\s/g, '');
    const q = norm(query);
    return stores.filter((s) => norm(s.code).includes(q) || norm(s.name).includes(q));
}

/** 把對帳單讀到的店併進名單；這份對帳單沒有的店維持原樣。 */
export function mergeBillStores(current: ReadonlyArray<CashStore>, bill: ReadonlyArray<BillStore>): CashMergeResult {
    // 只有手動加入或出貨單問過的店，代表還沒用對帳單建立過
    const firstBuild = onlyCash(current).length === 0 || current.every((s) => s.cashManual || s.ask === 'new-delivery');
    const map = new Map(current.map((s) => [s.code, s]));
    const kept: CashStore[] = [];
    for (const b of bill) {
        const old = map.get(b.code);
        const next = mergeOne(old, b, firstBuild);
        map.set(b.code, next);
        const taxDiffers = next.isCash && next.taxManual && next.needTax !== b.needTax;
        if (next.cashManual && next.isCash !== b.isCash || taxDiffers) kept.push(next);
    }
    return {stores: [...map.values()].sort(byCode), firstBuild, kept: kept.sort(byCode)};
}

function mergeOne(old: CashStore | undefined, b: BillStore, firstBuild: boolean): CashStore {
    const cashManual = old?.cashManual ?? false;
    const taxManual = old?.taxManual ?? false;
    const base = {code: b.code, name: b.name || old?.name || '', cashManual, taxManual};
    const defaultTax = old && taxManual ? old.needTax : b.needTax;

    if (!old?.isCash) {
        if (old && cashManual) return {...base, isCash: false, needTax: defaultTax, ask: '', askTax: false};
        const isNew = !old || old.ask === 'new-delivery';
        const ask = !b.isCash || firstBuild ? '' : isNew ? 'new-bill' : 'cash-on';
        return {...base, isCash: b.isCash, needTax: defaultTax, ask, askTax: false};
    }
    // 還沒回答的繼續等，預設值以最新的對帳單為準
    if (b.isCash && (old.ask === 'new-bill' || old.ask === 'cash-on')) {
        return {...base, isCash: true, needTax: defaultTax, ask: old.ask, askTax: false};
    }
    return {
        ...base,
        isCash: true,
        needTax: old.needTax,
        ask: !b.isCash && !cashManual ? 'cash-off' : '',
        askTax: b.needTax !== old.needTax && !taxManual,
    };
}

/** 出貨單上從沒記過的店，記成「待確認、先不算」。名單還沒建立時不問（每一家都會是新的）。 */
export function addDeliveryStores(
    stores: CashStore[],
    seen: ReadonlyArray<{code: string; name: string}>,
): CashStore[] {
    if (onlyCash(stores).length === 0) return stores;
    const known = new Set(stores.map((s) => s.code));
    const added: CashStore[] = [];
    for (const {code, name} of seen) {
        if (known.has(code)) continue;
        known.add(code);
        added.push({
            code, name, isCash: false, needTax: false, cashManual: false, taxManual: false, ask: 'new-delivery', askTax: false,
        });
    }
    return added.length === 0 ? stores : [...stores, ...added].sort(byCode);
}

/** 回答「是不是收現金」。 */
export function answerCash(stores: ReadonlyArray<CashStore>, codes: ReadonlyArray<string>, isCash: boolean): CashStore[] {
    const targets = new Set(codes);
    return stores.map((s) => {
        if (!targets.has(s.code) || s.ask === '') return s;
        // 與對帳單寫的一樣就只是記住；日後對帳單拿掉「現」時才會再問一次
        const agreesWithBill = isCash && (s.ask === 'new-bill' || s.ask === 'cash-on');
        return {...s, isCash, cashManual: !agreesWithBill, ask: '', askTax: isCash && s.askTax};
    });
}

/** 手動加入或移除。沒看過的店也可以加，預設不加稅。 */
export function setCash(
    stores: ReadonlyArray<CashStore>,
    target: {code: string; name: string},
    isCash: boolean,
): CashStore[] {
    const old = stores.find((s) => s.code === target.code);
    const next: CashStore = {
        code: target.code,
        name: target.name || old?.name || '',
        isCash,
        needTax: old?.needTax ?? false,
        cashManual: true,
        taxManual: old?.taxManual ?? false,
        ask: '',
        askTax: false,
    };
    return [...stores.filter((s) => s.code !== target.code), next].sort(byCode);
}

/** 改加稅，也用來回答「加稅要不要改」。 */
export const setNeedTax = (stores: ReadonlyArray<CashStore>, code: string, needTax: boolean): CashStore[] =>
    stores.map((s) => (s.code === code ? {...s, needTax, taxManual: true, askTax: false} : s));

export function serializeCashStores(stores: ReadonlyArray<CashStore>): string {
    const flag = (b: boolean): string => (b ? '1' : '0');
    return Papa.unparse({
        fields: HEADER,
        data: stores.map((s) => [s.code, s.name, flag(s.isCash), flag(s.needTax), flag(s.cashManual), flag(s.taxManual), s.ask, flag(s.askTax)]),
    });
}

export function parseCashStores(csv: string): CashStore[] {
    const {data} = Papa.parse<string[]>(csv, {skipEmptyLines: true});
    return data
        .slice(1)
        .filter((r) => (r[0] ?? '').trim() !== '')
        .map((r) => ({
            code: r[0].trim(),
            name: r[1] ?? '',
            isCash: r[2] === '1',
            needTax: r[3] === '1',
            cashManual: r[4] === '1',
            taxManual: r[5] === '1',
            // 上一版只有前 6 欄，視為都已記住
            ask: CASH_ASKS.find((x) => x === r[6]) ?? '',
            askTax: r[7] === '1',
        }));
}

export const loadCashStores = (): CashStore[] => parseCashStores(localSettings.getCashStores() ?? '');

/** 一家都沒有時清掉紀錄，回到從沒建立過的樣子；否則「匯出全部設定」會帶著空名單去蓋掉別台的。 */
export function saveCashStores(stores: ReadonlyArray<CashStore>): void {
    if (stores.length === 0) localSettings.clearCashStores();
    else localSettings.setCashStores(serializeCashStores(stores));
}
