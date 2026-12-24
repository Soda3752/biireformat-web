/**
 * 「現金店家統計」的計算：出貨單明細 → 某一天每家現金店家要收多少。純邏輯，不碰 DOM 與 localStorage。
 *
 * - 「每天」＝銷貨日期，不同日期不混加
 * - 同一張銷貨單只算一次：重複上傳時以最後上傳的檔案為準
 * - 金額與請款單（CustomerModel）同一套：未稅合計先四捨五入，稅＝該數 × 5% 再四捨五入
 * - 小計與總金額用四捨五入後的數字相加
 */

import type {CashStore} from '@/domain/cash-store-list';

export interface DeliveryRow {
    /** YYYY-MM-DD */
    date: string;
    orderNo: string;
    code: string;
    name: string;
    /** 未稅金額 */
    amount: number;
}

export interface DeliveryFile {
    id: number;
    fileName: string;
    rows: ReadonlyArray<DeliveryRow>;
}

export interface CashAmount {
    untaxed: number;
    tax: number;
    total: number;
}

export interface CashStoreTotal extends CashAmount {
    code: string;
    name: string;
    needTax: boolean;
}

export interface CashLineGroup {
    line: string;
    stores: CashStoreTotal[];
    subtotal: CashAmount;
}

export interface CashDayReport {
    date: string;
    lines: CashLineGroup[];
    storeCount: number;
    total: CashAmount;
    /** 當天有出貨、但不在現金店家名單的店。 */
    others: Array<{code: string; name: string}>;
}

const TAX_RATE = 0.05;

/** 線別＝客戶代號第一碼，與帳單頁的分組（Bill.groupedCustomerByLine）相同。 */
export const cashLineName = (code: string): string => `第${code.substring(0, 1)}線`;

/** 先去掉小數相加的極小誤差（例 0.1＋0.2），剛好 .5 時才不會少進一元。 */
export const roundAmount = (n: number): number => Math.round(Math.round(n * 1e6) / 1e6) + 0;

export function calcCashAmount(sum: number, needTax: boolean): CashAmount {
    const untaxed = roundAmount(sum);
    const tax = needTax ? Math.round(untaxed * TAX_RATE) + 0 : 0;
    return {untaxed, tax, total: untaxed + tax};
}

/** 加進一份出貨單。同檔名而且有相同銷貨單的舊檔視為「重新上傳」，直接換掉。 */
export function addDeliveryFile(
    files: ReadonlyArray<DeliveryFile>,
    next: DeliveryFile,
): {files: DeliveryFile[]; replaced: boolean; repeatedOrders: number} {
    const orders = new Set(next.rows.map((r) => r.orderNo));
    const overlaps = (f: DeliveryFile): boolean => f.rows.some((r) => orders.has(r.orderNo));
    const kept = files.filter((f) => f.fileName !== next.fileName || !overlaps(f));
    const old = new Set(kept.flatMap((f) => f.rows.map((r) => r.orderNo)));
    return {
        files: [...kept, next],
        replaced: kept.length < files.length,
        repeatedOrders: [...orders].filter((o) => old.has(o)).length,
    };
}

/** 全部檔案合起來要算的明細：同一張銷貨單出現在好幾份檔時，只取最後上傳的那份。 */
export function effectiveRows(files: ReadonlyArray<DeliveryFile>): DeliveryRow[] {
    const owner = new Map<string, number>();
    files.forEach((f, i) => f.rows.forEach((r) => owner.set(r.orderNo, i)));
    return files.flatMap((f, i) => f.rows.filter((r) => owner.get(r.orderNo) === i));
}

export const datesOf = (rows: ReadonlyArray<DeliveryRow>): string[] => [...new Set(rows.map((r) => r.date))].sort();

const sumAmounts = (list: ReadonlyArray<CashAmount>): CashAmount =>
    list.reduce<CashAmount>(
        (s, x) => ({untaxed: s.untaxed + x.untaxed, tax: s.tax + x.tax, total: s.total + x.total}),
        {untaxed: 0, tax: 0, total: 0},
    );

export function buildCashDayReport(
    rows: ReadonlyArray<DeliveryRow>,
    date: string,
    cashStores: ReadonlyArray<Pick<CashStore, 'code' | 'needTax'>>,
): CashDayReport {
    const list = new Map(cashStores.map((s) => [s.code, s]));
    const sums = new Map<string, {name: string; sum: number}>();
    for (const r of rows) {
        if (r.date !== date) continue;
        const cur = sums.get(r.code);
        if (cur) cur.sum += r.amount;
        else sums.set(r.code, {name: r.name, sum: r.amount});
    }

    const groups = new Map<string, CashStoreTotal[]>();
    const others: CashDayReport['others'] = [];
    for (const [code, {name, sum}] of [...sums].sort(([a], [b]) => a.localeCompare(b))) {
        const store = list.get(code);
        if (!store) {
            others.push({code, name});
            continue;
        }
        const line = cashLineName(code);
        const item = {code, name, needTax: store.needTax, ...calcCashAmount(sum, store.needTax)};
        groups.set(line, [...(groups.get(line) ?? []), item]);
    }

    const lines = [...groups]
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([line, stores]) => ({line, stores, subtotal: sumAmounts(stores)}));
    return {
        date,
        lines,
        storeCount: lines.reduce((n, l) => n + l.stores.length, 0),
        total: sumAmounts(lines.map((l) => l.subtotal)),
        others,
    };
}
