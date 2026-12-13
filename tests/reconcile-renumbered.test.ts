/**
 * 同一家換了店家編號：bun test tests/reconcile-renumbered.test.ts
 * 9 月明細 1028 曾先生、10/11 月改成 3064 曾先生：兩個代號併成同一家，期別、金額推測、
 * 金額不符的明細金額與期別按鈕都看得到兩個代號的期別，回填寫到正確那一列。
 * 同一期兩個代號都有的同名店（真的是不同家）不併，維持原本行為。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {cellVal, reconcile, readStmt, writeBack} from '../src/domain/auto-reconcile-engine';
import type {AcctRow, BankEntry, BankInfo, MemoryEntry, ReconcileInput} from '../src/domain/auto-reconcile-engine';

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

const KEY = '１１月下麵包錢';
const entry = (amt: number, key = KEY, date = '2026/12/07'): BankEntry => ({date, kind: '轉帳存', bank: '', key, amt});
const memo: Record<string, MemoryEntry> = {[KEY]: {name: '曾先生', flag: '已確認'}};

const W9 = () => makeStmt([['1028', '曾先生', 6555], ['1001', '辭修弘爺', 3000]], [['1028', '曾先生', 5792], ['1001', '辭修弘爺', 3100]]);
const W10 = () => makeStmt([['3064', '曾先生', 6100], ['1001', '辭修弘爺', 3200]], [['3064', '曾先生', 6200], ['1001', '辭修弘爺', 3300]]);
const W11 = () => makeStmt([['3064', '曾先生', 6300], ['1001', '辭修弘爺', 3400]], [['3064', '曾先生', 6561], ['1001', '辭修弘爺', 3500]]);

const run = (bank: BankEntry[], extra: Partial<ReconcileInput> = {}) => {
    const wbs = {9: W9(), 10: W10(), 11: W11()};
    const res = reconcile({
        bank,
        stmts: ([9, 10, 11] as const).map((m) => ({month: m, data: readStmt(wbs[m], m)})),
        acct: [] as AcctRow[],
        bankInfos: [],
        memory: memo,
        ...extra,
    });
    return {wbs, res};
};

const paidOf = (wb: ExcelJS.Workbook, sheet: string, code: string): unknown => {
    const ws = wb.getWorksheet(sheet)!;
    const row = ws.getRows(1, ws.rowCount)!.find((x) => cellVal(x.getCell(1)) === code)!;
    return cellVal(row.getCell(4));
};

describe('同一家換了店家編號', () => {
    test('已確認曾先生、入帳 6,561 → 3064 11下，回填 11 月 3064 那一列', () => {
        const {wbs, res} = run([entry(6561)]);
        const r = res.results[0];
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['3064', ['11下']]]);
        expect(r.who).toBe('曾先生 11下');
        expect(res.cust['1028']).toBeUndefined();

        writeBack(wbs, 11, res);
        expect(paidOf(wbs[11], '下期', '3064')).toBe(6561);
        expect(paidOf(wbs[9], '下期', '1028')).toBeNull();
    });

    test('舊代號那幾期也對得上：入帳 5,792 → 9下，回填 9 月 1028 那一列', () => {
        const {wbs, res} = run([entry(5792, '９月下麵包錢', '2026/10/07')], {memory: {'９月下麵包錢': {name: '曾先生', flag: '已確認'}}});
        const r = res.results[0];
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['3064', ['9下']]]);
        writeBack(wbs, 11, res);
        expect(paidOf(wbs[9], '下期', '1028')).toBe(5792);
    });

    test('金額不符：明細金額與回填期別按鈕包含兩個代號的期別，不當成多家店合併', () => {
        const {res} = run([entry(1234)]);
        const r = res.results[0];
        expect(r.status).toBe('金額不符');
        expect(r.note).toContain('9上 6,555');
        expect(r.note).toContain('11下 6,561');
        expect(r.periodOptions).toEqual(['9上', '9下', '10上', '10下', '11上', '11下']);
        expect(r.multiOptions).toBeUndefined();
        expect(r.note).not.toContain('多家店');
    });

    test('沒有記憶時依金額推測，也找得到新代號的期別', () => {
        const {res} = run([entry(6561, '麵包錢')], {memory: {}});
        const r = res.results[0];
        expect(r.alloc).toEqual([['3064', ['11下']]]);
    });

    test('設定頁末五碼存舊代號：一樣對到併入後的同一家', () => {
        const key = '0000111**11111*';
        const info: BankInfo = {storeCode: '1028', customerName: '曾先生', customerLine: '1', lastFiveDigit: '11111'};
        const {res} = run([{...entry(6561, key), kind: '跨行轉', bank: '台灣銀行'}], {memory: {}, bankInfos: [info]});
        const r = res.results[0];
        expect(r.src).toContain('末五碼');
        expect(r.status).toBe('OK');
        expect(r.alloc).toEqual([['3064', ['11下']]]);
    });
});

describe('同名但不同家（同一期兩個代號都有）', () => {
    test('不併：兩家各自保留，期別不互相混用', () => {
        const wb = makeStmt(
            [['3101', '莫尼', 1000], ['5101', '莫尼', 2000]],
            [['3101', '莫尼', 1100], ['5101', '莫尼', 2100]],
        );
        const res = reconcile({
            bank: [entry(2100, '莫尼', '2026/12/07')],
            stmts: [{month: 11, data: readStmt(wb, 11)}],
            acct: [],
            bankInfos: [],
            memory: {莫尼: {name: '莫尼', flag: '已確認'}},
        });
        expect(res.cust['3101']).toBeDefined();
        expect(res.cust['5101']).toBeDefined();
        expect(Object.keys(res.cust['3101'].p)).toEqual(['11上', '11下']);
        expect(Object.keys(res.cust['5101'].p)).toEqual(['11上', '11下']);
    });
});
