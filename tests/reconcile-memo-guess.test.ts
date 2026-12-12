/**
 * 備註名稱配到的店金額都對不上時，也要依金額推測：bun test tests/reconcile-memo-guess.test.ts
 * 案例：入帳 4,778 註記只有「吐司貨款」，「吐司」配到一堆名字含吐司的店，金額都對不上；
 * 正解是明細裡尚未收款、金額 4,778 的南屯莫尼 11下。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {readStmt, reconcile} from '../src/domain/auto-reconcile-engine';
import type {AcctRow, BankEntry} from '../src/domain/auto-reconcile-engine';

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

const TOAST: Row[] = [
    ['3001', '吐司先生', 1830], ['3002', '鹿港大口吐司', 2560], ['3003', '肉蛋吐司', 990],
    ['3004', '東興他給吐司', 3120], ['3005', '櫻花他給吐司', 1475],
];
const LOWER: Row[] = [...TOAST.map(([c, n, a]): Row => [c, n, a + 100]), ['4022', '南屯莫尼', 4778]];

const run = (bank: BankEntry[]) => reconcile({
    bank,
    stmts: [{month: 11, data: readStmt(makeStmt(TOAST, LOWER), 11)}],
    acct: [] as AcctRow[],
    bankInfos: [],
});

const entry = (amt: number, key = '吐司貨款', date = '2026/12/07'): BankEntry => ({date, kind: '轉帳存', bank: '', key, amt});

const TOAST_NAMES = TOAST.map(([, n]) => n);

describe('備註名稱配到的店金額都對不上 → 依金額推測', () => {
    test('吐司貨款 4,778：推測到南屯莫尼 11下，列需確認，保留備註名稱候選', () => {
        const r = run([entry(4778)]).results[0];
        expect(r.status).toBe('需確認');
        expect(r.src).toBe('金額推測');
        expect(r.alloc).toEqual([['4022', ['11下']]]);
        expect(r.guesses?.map((g) => g.code)).toEqual(['4022']);
        expect(r.who).toContain('南屯莫尼');
        expect(r.memoCand?.sort()).toEqual([...TOAST_NAMES].sort());
        expect(r.note).toContain('備註名稱配到的店金額都對不上');
        expect(r.confirmed).toBe(false);
    });

    test('備註名稱的店金額對得上時照舊（不推測）', () => {
        const r = run([entry(3120)]).results[0];
        expect(r.src).toBe('備註名稱');
        expect(r.alloc).toEqual([['3004', ['11上']]]);
        expect(r.guesses).toBeUndefined();
        expect(r.memoCand).toBeUndefined();
    });

    test('不搶已明確對到的期別：同一期已被其他入帳對到，就不推測給這筆', () => {
        const res = run([entry(4778), entry(4778, '南屯莫尼', '2026/12/08')]);
        expect(res.results[1].alloc).toEqual([['4022', ['11下']]]);
        expect(res.results[1].src).toBe('備註名稱');
        const r = res.results[0];
        expect(r.guesses).toBeUndefined();
        expect(r.src).toBe('備註名稱');
        expect(r.status).toBe('需確認');
        expect(r.note).toContain('金額皆對不上');
    });

    test('金額推測不到任何期別時維持原本的需確認與可能客戶', () => {
        const r = run([entry(7)]).results[0];
        expect(r.status).toBe('需確認');
        expect(r.src).toBe('備註名稱');
        expect(r.guesses).toBeUndefined();
        expect(r.alloc).toEqual([]);
        expect(r.note).toContain('可能客戶：');
    });
});
