/**
 * 銀行對帳「已確認（新客戶）」測試：bun test tests/reconcile-new-customer.test.ts
 * 帳號記成新客戶（當時清單沒有）後，明細出現「名稱完全相同」的客戶就照明細回填；
 * 明細沒有仍列「不在明細」；名稱只是相似不自動對上（新客戶不做模糊比對）。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {NEW_CUSTOMER_FLAG, cellVal, reconcile, readStmt, writeBack} from '../src/domain/auto-reconcile-engine';
import type {AcctRow, BankEntry, MemoryEntry, ReconcileInput} from '../src/domain/auto-reconcile-engine';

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

const ACCT = '000028854**9869*';
const ACCT2 = '002888102**4950*';
const entry = (date: string, amt: number, key = ACCT): BankEntry => ({date, kind: '跨行轉', bank: '台灣銀行', key, amt});

const run = (stmt: [Row[], Row[]], bank: BankEntry[], name = '沐籽', extra: Partial<ReconcileInput> = {}) => {
    const wb = makeStmt(...stmt);
    const memory: Record<string, MemoryEntry> = {
        [ACCT]: {name, flag: NEW_CUSTOMER_FLAG},
        [ACCT2]: {name, flag: NEW_CUSTOMER_FLAG},
    };
    const res = reconcile({
        bank,
        stmts: [{month: 11, data: readStmt(wb, 11)}],
        acct: [] as AcctRow[],
        bankInfos: [],
        memory,
        ...extra,
    });
    return {wb, res};
};

const WITH_MUZI: [Row[], Row[]] = [
    [['201', '早安哩厚', 1200], ['202', '沐籽', 980]],
    [['201', '早安哩厚', 1500], ['202', '沐籽', 1470]],
];

describe('已確認（新客戶）', () => {
    test('明細有同名客戶：照明細對上並回填 11 下', () => {
        const {wb, res} = run(WITH_MUZI, [entry('2026/12/11', 1470)]);
        const r = res.results[0];
        expect(r.status).toBe('OK');
        expect(r.src).toBe('已確認');
        expect(r.confirmed).toBe(true);
        expect(r.alloc).toEqual([['202', ['11下']]]);
        expect(r.note).toContain('新客戶已出現在明細');

        writeBack({11: wb}, 11, res);
        const ws = wb.getWorksheet('下期')!;
        const row = ws.getRows(1, ws.rowCount)!.find((x) => cellVal(x.getCell(2)) === '沐籽')!;
        expect(Number(cellVal(row.getCell(4)))).toBe(1470);
    });

    test('同客戶另一個帳號也是新客戶：一樣對得上', () => {
        const {res} = run(WITH_MUZI, [entry('2026/12/11', 980, ACCT2)]);
        const r = res.results[0];
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['202', ['11上']]]);
    });

    test('明細沒有這家：仍是不在明細', () => {
        const stmt: [Row[], Row[]] = [[['201', '早安哩厚', 1200]], [['201', '早安哩厚', 1500]]];
        const {res} = run(stmt, [entry('2026/12/11', 1470)]);
        const r = res.results[0];
        expect(r.status).toBe('不在明細');
        expect(r.alloc).toEqual([]);
        expect(r.note).toBe(`沐籽：${NEW_CUSTOMER_FLAG}`);
        expect(r.nameHint).toBe('沐籽');
    });

    test('名稱只是相似：不自動對上', () => {
        const stmt: [Row[], Row[]] = [
            [['201', '早安哩厚', 1200], ['202', '沐籽咖啡', 980]],
            [['201', '早安哩厚', 1500], ['202', '沐籽咖啡', 1470]],
        ];
        const {res} = run(stmt, [entry('2026/12/11', 1470)]);
        const r = res.results[0];
        expect(r.status).toBe('不在明細');
        expect(r.alloc).toEqual([]);
        expect(r.cand).toEqual([]);
    });
});
