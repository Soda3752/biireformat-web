/**
 * 結帳日前提早付當期：bun test tests/reconcile-early-pay.test.ts
 * 偶爾早起 11/23 跨行轉 7,156＝10下 3,032＋11上 2,966＋11下 1,158（11下 結帳日 11/30 還沒到）：
 * 已知客戶、金額完全相等就對上並回填，備註註明提前付款。
 * 差手續費 15、算到下個月期別、依金額推測（未知客戶）都不放寬。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {cellVal, reconcile, readStmt, writeBack} from '../src/domain/auto-reconcile-engine';
import type {BankEntry, BankInfo, ReconcileInput} from '../src/domain/auto-reconcile-engine';

type Row = [string, string, number];

function makeStmt(upper: Row[], lower: Row[]): ExcelJS.Workbook {
    const wb = new ExcelJS.Workbook();
    for (const [title, rows] of [['上期', upper], ['下期', lower]] as const) {
        const ws = wb.addWorksheet(title);
        ws.addRow(['青坊食品行 月結明細']);
        ws.addRow(['代號', '客戶名稱', '金額', '實收金額', '收款日', '備註']);
        for (const r of rows) ws.addRow([...r, null, null, null]);
    }
    return wb;
}

const KEY = '000125297**2518*';
const entry = (amt: number, key = KEY, date = '2026/11/23'): BankEntry => ({date, kind: '跨行轉', bank: '玉山銀', key, amt});
const infos: BankInfo[] = [{customerName: '偶爾早起', storeCode: '5014', customerLine: '5', lastFiveDigit: '2518'}];

const W10 = () => makeStmt([['5014', '偶爾早起', 2784], ['5099', '別家', 4000]], [['5014', '偶爾早起', 3032], ['5099', '別家', 4100]]);
const W11 = () => makeStmt([['5014', '偶爾早起', 2966], ['5099', '別家', 4200]], [['5014', '偶爾早起', 1158], ['5099', '別家', 4321]]);
const W12 = () => makeStmt([['5014', '偶爾早起', 2000], ['5099', '別家', 4400]], [['5014', '偶爾早起', 2100], ['5099', '別家', 4500]]);

const run = (bank: BankEntry[], months: number[] = [10, 11], extra: Partial<ReconcileInput> = {}) => {
    const all: Record<number, () => ExcelJS.Workbook> = {10: W10, 11: W11, 12: W12};
    const wbs: Record<number, ExcelJS.Workbook> = Object.fromEntries(months.map((m) => [m, all[m]()]));
    const res = reconcile({
        bank,
        stmts: months.map((m) => ({month: m, data: readStmt(wbs[m], m)})),
        acct: [],
        bankInfos: infos,
        ...extra,
    });
    return {wbs, res};
};

const rowOf = (wb: ExcelJS.Workbook, sheet: string, code: string) => {
    const ws = wb.getWorksheet(sheet)!;
    return ws.getRows(1, ws.rowCount)!.find((x) => cellVal(x.getCell(1)) === code)!;
};

describe('結帳日前提早付當期', () => {
    test('偶爾早起 11/23 付 7,156 → 10下~11下 對上，回填三期，備註註明提前付款', () => {
        const {wbs, res} = run([entry(7156)]);
        const r = res.results[0];
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['5014', ['10下', '11上', '11下']]]);
        expect(r.fee).toBe(0);
        expect(r.note).toContain('提前付款（11下 結帳日前付）');

        writeBack(wbs, 11, res);
        expect(cellVal(rowOf(wbs[10], '下期', '5014').getCell(4))).toBe(3032);
        expect(cellVal(rowOf(wbs[11], '上期', '5014').getCell(4))).toBe(2966);
        expect(cellVal(rowOf(wbs[11], '下期', '5014').getCell(4))).toBe(1158);
    });

    test('結帳日已到的組合照原本規則（不標提前付款）', () => {
        const r = run([entry(2966 + 3032, KEY, '2026/11/23')]).res.results[0];
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['5014', ['10下', '11上']]]);
        expect(r.note).not.toContain('提前付款');
    });

    test('金額差手續費 15 不放寬：7,141 維持金額不符', () => {
        const r = run([entry(7156 - 15)]).res.results[0];
        expect(r.status).toBe('金額不符');
        expect(r.note).not.toContain('提前付款');
    });

    test('不能算到下個月的期別：11/23 付 11下＋12上 維持金額不符', () => {
        const r = run([entry(1158 + 2000)], [10, 11, 12]).res.results[0];
        expect(r.status).toBe('金額不符');
        expect(r.alloc).toEqual([['5014', []]]);
    });

    test('依金額推測（未知客戶）不放寬：只對得上結帳日還沒到的 11下', () => {
        const r = run([entry(4321, '不認識的人')]).res.results[0];
        expect(r.status).toBe('找不到');
        expect(r.alloc).toEqual([]);
    });
});
