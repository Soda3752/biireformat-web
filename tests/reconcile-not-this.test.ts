/**
 * 銀行對帳「不是這家」測試：bun test tests/reconcile-not-this.test.ts
 * 依末五碼自動配到客戶的入帳，標「不是這家」後只取消這一筆（改列找不到、不推測、不回填），
 * 同帳號其他入帳照樣配給原本客戶；寫回 Excel 時不回填到原客戶。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {cellVal, reconcile, readStmt, writeBack} from '../src/domain/auto-reconcile-engine';
import type {AcctRow, BankEntry, ReconcileInput} from '../src/domain/auto-reconcile-engine';
import type {BankInfo} from '../src/domain/models/bank-info';

type Row = [string, string, number];

/** 11 月明細：上期／下期各一張表，欄位 代號／客戶名稱／金額／實收金額／收款日／備註。 */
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

const STMT: [Row[], Row[]] = [
    [['101', '早安哩厚', 1200], ['102', '麵包坊', 980]],
    [['101', '早安哩厚', 1500], ['102', '麵包坊', 760]],
];
/** 設定頁末五碼：早安哩厚的帳號（隱碼末四碼 5696）。 */
const INFOS: BankInfo[] = [{customerName: '早安哩厚', storeCode: '101', customerLine: '1', lastFiveDigit: '5696'}];
const ACCT = '000011102**5696*';

const run = (bank: BankEntry[], extra: Partial<ReconcileInput> = {}) => {
    const wb = makeStmt(...STMT);
    const res = reconcile({
        bank,
        stmts: [{month: 11, data: readStmt(wb, 11)}],
        acct: [] as AcctRow[],
        bankInfos: INFOS,
        ...extra,
    });
    return {wb, res};
};

const entry = (date: string, amt: number, key = ACCT): BankEntry => ({date, kind: '跨行轉', bank: '台灣銀行', key, amt});

describe('不是這家', () => {
    test('沒標時依末五碼配到早安哩厚、金額不符', () => {
        const {res} = run([entry('2026/11/23', 852)]);
        const r = res.results[0];
        expect(r.status).toBe('金額不符');
        expect(r.src).toBe('末五碼');
        expect(r.custNames).toEqual(['早安哩厚']);
        expect(r.notThis).toBeUndefined();
    });

    test('標「不是這家」後這筆改列找不到，記下原本配到的客戶與依據', () => {
        const {res} = run([entry('2026/11/23', 852)], {rowNotThis: {0: true}});
        const r = res.results[0];
        expect(r.status).toBe('找不到');
        expect(r.alloc).toEqual([]);
        expect(r.cand).toEqual([]);
        expect(r.custNames).toEqual([]);
        expect(r.confirmed).toBe(false);
        expect(r.notThis).toEqual({names: ['早安哩厚'], src: '末五碼'});
        expect(r.note).toContain('不是這家');
        // 不再依金額推測（推測會把狀態改成需確認）
        expect(r.guesses).toBeUndefined();
    });

    test('只影響這一筆：同帳號其他入帳照樣配給早安哩厚', () => {
        const {res} = run([entry('2026/11/23', 852), entry('2026/11/24', 1200)], {rowNotThis: {0: true}});
        expect(res.results[0].status).toBe('找不到');
        const other = res.results[1];
        expect(other.status).toBe('OK');
        expect(other.src).toBe('末五碼');
        expect(other.alloc).toEqual([['101', ['11上']]]);
    });

    test('金額對得上（OK）的也能標，標了就不回填、也不搶那期', () => {
        expect(run([entry('2026/11/23', 1200)]).res.results[0].status).toBe('OK');
        const {res} = run([entry('2026/11/23', 1200)], {rowNotThis: {0: true}});
        const r = res.results[0];
        expect(r.status).toBe('找不到');
        expect(r.alloc).toEqual([]);
    });

    test('這一筆另外用「改成」逐筆確認時，照確認的客戶', () => {
        const {res} = run([entry('2026/11/23', 980)], {
            rowNotThis: {0: true},
            rowMemory: {0: {name: '麵包坊', flag: '已確認'}},
        });
        const r = res.results[0];
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['102', ['11上']]]);
        expect(r.notThis).toBeUndefined();
    });

    test('這一筆另外記成現金存款時，照現金存款', () => {
        const {res} = run([entry('2026/11/23', 852)], {
            rowNotThis: {0: true},
            rowMemory: {0: {name: '現金存款', flag: '現金存款'}},
        });
        expect(res.results[0].special).toBe('現金存款');
        expect(res.results[0].status).toBe('OK');
    });

    test('沒有自動配到客戶的入帳，標記不影響', () => {
        const {res} = run([entry('2026/11/23', 852, '其他人')], {rowNotThis: {0: true}});
        expect(res.results[0].notThis).toBeUndefined();
    });

    test('寫回 Excel：標「不是這家」的入帳不回填到原客戶，沒標的照常回填', () => {
        const paidOf = (extra: Partial<ReconcileInput>) => {
            const {wb, res} = run([entry('2026/11/23', 1200)], extra);
            writeBack({11: wb}, 11, res);
            // 早安哩厚 11上 在上期第 3 列，實收金額在第 4 欄
            return cellVal(wb.getWorksheet('上期')!.getCell(3, 4));
        };
        expect(paidOf({})).toBe(1200);
        expect(paidOf({rowNotThis: {0: true}})).toBeNull();
    });
});
