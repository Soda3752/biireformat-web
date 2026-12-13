/**
 * 銀行對帳「已紀錄」測試：bun test tests/reconcile-recorded.test.ts
 * 重新上傳已回填過的明細時，入帳對到的期別都已收過、收款日＝入帳日、實收合計＝入帳金額，
 * 就是上次回填過的同一筆：標「已紀錄」，不用確認、不重複回填、不寫「待確認」紅字，結果表排最後並記下來（接續模式可略過）。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {cellVal, doneKey, readDone, readStmt, reconcile, RESULT_SHEET, writeBack} from '../src/domain/auto-reconcile-engine';
import type {AcctRow, BankEntry, ReconcileInput} from '../src/domain/auto-reconcile-engine';
import type {BankInfo} from '../src/domain/models/bank-info';

/** 代號、客戶名稱、金額、實收金額、收款日 */
type Row = [string, string, number, number | null, string | null];

/** 10 月明細：上期／下期各一張表，欄位 代號／客戶名稱／金額／實收金額／收款日／備註。 */
function makeStmt(upper: Row[], lower: Row[]): ExcelJS.Workbook {
    const wb = new ExcelJS.Workbook();
    for (const [title, rows] of [['上期', upper], ['下期', lower]] as const) {
        const ws = wb.addWorksheet(title);
        ws.addRow(['青坊食品行 月結明細']);
        ws.addRow(['代號', '客戶名稱', '金額', '實收金額', '收款日', '備註']);
        for (const r of rows) ws.addRow([...r, null]);
    }
    return wb;
}

/** 寶米早餐、東方美、大聖的 10 上／10 下（使用者回報的三筆已回填過）；小王 10上 未收。 */
const UPPER: Row[] = [
    ['201', '寶米早餐', 7599, 7599, '12/5'],
    ['202', '東方美', 10693, 10693, '12/8'],
    ['203', '大聖', 9000, 9000, '11/20'],
    ['204', '小王', 5000, null, null],
];
const LOWER: Row[] = [
    ['201', '寶米早餐', 6830, 6830, '12/5'],
    ['202', '東方美', 12251, 12251, '12/8'],
    ['203', '大聖', 12944, 12944, '12/9'],
    ['204', '小王', 5000, null, null],
];
const INFOS: BankInfo[] = [
    {customerName: '寶米早餐', storeCode: '201', customerLine: '1', lastFiveDigit: '11111'},
    {customerName: '東方美', storeCode: '202', customerLine: '1', lastFiveDigit: '22222'},
    {customerName: '大聖', storeCode: '203', customerLine: '1', lastFiveDigit: '33333'},
];
const KEY = {寶米: '0000111**11111*', 東方美: '0000111**22222*', 大聖: '0000111**33333*'};

const entry = (date: string, amt: number, key: string): BankEntry => ({date, kind: '跨行轉', bank: '台灣銀行', key, amt});

const run = (bank: BankEntry[], extra: Partial<ReconcileInput> = {}, rows: [Row[], Row[]] = [UPPER, LOWER]) => {
    const wb = makeStmt(...rows);
    const res = reconcile({
        bank,
        stmts: [{month: 10, data: readStmt(wb, 10)}],
        acct: [] as AcctRow[],
        bankInfos: INFOS,
        ...extra,
    });
    return {wb, res};
};

describe('已紀錄', () => {
    test('寶米早餐 12/5 14,429（10上+10下，已確認）：已紀錄', () => {
        const {res} = run([entry('2026/12/05', 14429, KEY.寶米)], {rowMemory: {0: {name: '寶米早餐', flag: '已確認'}}});
        const r = res.results[0];
        expect(r.status).toBe('已紀錄');
        expect(r.src).toBe('已確認');
        expect(r.alloc).toEqual([['201', ['10上', '10下']]]);
        expect(r.paidDup).toBeUndefined();
        expect(r.note).toBe('明細已回填過（10上 實收 7,599、10下 實收 6,830，收款日 12/5）');
        expect(r.who).toBe('寶米早餐 10上+10下');
    });

    test('東方美 12/8 22,944（10上+10下，末五碼）：已紀錄', () => {
        const r = run([entry('2026/12/08', 22944, KEY.東方美)]).res.results[0];
        expect(r.status).toBe('已紀錄');
        expect(['末五碼', '末五碼(戶名)']).toContain(r.src);
        expect(r.alloc).toEqual([['202', ['10上', '10下']]]);
        expect(r.note).toContain('收款日 12/8');
    });

    test('大聖 12/9 12,944（10下）：已紀錄', () => {
        const r = run([entry('2026/12/09', 12944, KEY.大聖)]).res.results[0];
        expect(r.status).toBe('已紀錄');
        expect(r.alloc).toEqual([['203', ['10下']]]);
        expect(r.note).toBe('明細已回填過（10下 實收 12,944，收款日 12/9）');
    });

    test('反例：日期不同（大聖 12/10 12,944）維持「可能是付別期」', () => {
        const r = run([entry('2026/12/10', 12944, KEY.大聖)]).res.results[0];
        expect(r.status).toBe('需確認');
        expect(r.paidDup?.map((d) => d.per)).toEqual(['10下']);
        expect(r.note).toContain('可能是付別期');
    });

    test('反例：金額不等（寶米早餐 12/5 7,600）不算已紀錄', () => {
        const r = run([entry('2026/12/05', 7600, KEY.寶米)]).res.results[0];
        expect(r.status).not.toBe('已紀錄');
    });

    test('同日同額兩筆：明細上同一期只認領一次，另一筆維持可能付別期', () => {
        const {res} = run([entry('2026/12/09', 12944, KEY.大聖), entry('2026/12/09', 12944, KEY.大聖)]);
        expect(res.results.map((r) => r.status)).toEqual(['已紀錄', '需確認']);
        expect(res.results[1].paidDup?.map((d) => d.per)).toEqual(['10下']);
        expect(res.results[1].note).toContain('可能是付別期');
    });

    test('同日拆兩筆回填（寶米 7,599 與 6,830 各一筆）：各自認領一期', () => {
        const {res} = run([entry('2026/12/05', 7599, KEY.寶米), entry('2026/12/05', 6830, KEY.寶米)]);
        expect(res.results.map((r) => r.status)).toEqual(['已紀錄', '已紀錄']);
        expect(res.results[0].alloc).toEqual([['201', ['10上']]]);
        expect(res.results[1].alloc).toEqual([['201', ['10下']]]);
    });

    test('寫回 Excel：已紀錄不重複回填、不寫待確認，結果表排最後且下次接續模式會略過', () => {
        const bank = [entry('2026/12/09', 12944, KEY.大聖), entry('2026/12/05', 14429, KEY.寶米), entry('2026/12/10', 5000, KEY.東方美)];
        const {wb, res} = run(bank);
        writeBack({10: wb}, 10, res);
        const lower = wb.getWorksheet('下期')!;
        // 大聖 10下 在下期第 5 列：實收金額（第 4 欄）不疊加、收款日不變
        expect(cellVal(lower.getCell(5, 4))).toBe(12944);
        expect(String(cellVal(lower.getCell(5, 5)))).toBe('12/9');
        const memos: string[] = [];
        for (const name of ['上期', '下期']) {
            wb.getWorksheet(name)!.eachRow((row) => row.eachCell((c) => memos.push(String(cellVal(c) ?? ''))));
        }
        expect(memos.some((t) => t.includes('待確認') && (t.includes('12,944') || t.includes('14,429')))).toBe(false);

        const ws = wb.getWorksheet(RESULT_SHEET)!;
        const statuses: string[] = [];
        ws.eachRow((row, i) => {
            if (i > 1) statuses.push(String(cellVal(row.getCell(7))));
        });
        expect(statuses.slice(-2)).toEqual(['已紀錄', '已紀錄']);
        const done = readDone(wb);
        for (const b of bank.slice(0, 2)) expect(done.has(doneKey(b))).toBe(true);

        // 接續模式：下次這兩筆被略過
        const again = reconcile({bank, stmts: [{month: 10, data: readStmt(wb, 10)}], acct: [], bankInfos: INFOS, done});
        expect(again.skipped).toBe(3);
    });
});
