/**
 * 金額不符但差額說得通：bun test tests/reconcile-adjust.test.ts
 * A. 多付 30 元以內（晨宅 12/16 收 9,246＝11上 4,411＋11下 4,805＋30）
 * B. 前面期別多付、這期抵扣（成功林 11下 多付 688，12上 817 只付 129）
 * 兩種都先列「需確認」，確認後才算 OK；另測「金額不符」按「✓ 回填」與按鈕文字。
 */
import {describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {compute, emptyHistory, importFiles} from '../src/domain/auto-collect/ledger';
import {registerCustomers} from '../src/domain/auto-collect/payment-register';
import {emptyMarks} from '../src/domain/auto-collect/ledger';
import {cellVal, readDone, readStmt, reconcile, writeBack} from '../src/domain/auto-reconcile-engine';
import type {BankEntry, MemoryEntry, ReconcileInput} from '../src/domain/auto-reconcile-engine';
import type {BankInfo} from '../src/domain/models/bank-info';
import {creditMemo, parseCredit} from '../src/domain/overpay-memo';
import {confirmedTag, fillLabel, okLabel} from '../src/domain/reconcile-labels';

/** 代號、店名、金額、實收、收款日、備註 */
type Row = [string, string, number, number?, string?, string?];

function makeStmt(upper: Row[], lower: Row[]): ExcelJS.Workbook {
    const wb = new ExcelJS.Workbook();
    for (const [title, rows] of [['上期', upper], ['下期', lower]] as const) {
        const ws = wb.addWorksheet(title);
        ws.addRow(['青坊食品行 月結明細']);
        ws.addRow(['代號', '客戶名稱', '金額', '實收金額', '收款日', '備註']);
        for (const r of rows) ws.addRow([r[0], r[1], r[2], r[3] ?? null, r[4] ?? null, r[5] ?? null]);
    }
    return wb;
}

const CK = '000020450**6976*';
const LK = '000021030**1795*';
const infos: BankInfo[] = [
    {customerName: '晨宅早餐店', storeCode: '4079', customerLine: '4', lastFiveDigit: '6976'},
    {customerName: '成功林先生', storeCode: '4055', customerLine: '4', lastFiveDigit: '1795'},
];
const MEM: Record<string, MemoryEntry> = {
    [CK]: {name: '晨宅早餐店', flag: '已確認'},
    [LK]: {name: '成功林先生', flag: '已確認'},
};
const entry = (date: string, amt: number, key: string, kind = '跨行轉'): BankEntry => ({date, kind, bank: '國泰世', key, amt});
const A = (amt = 9246, kind?: string) => entry('2026/12/16', amt, CK, kind);
const B = (amt = 129, date = '2026/12/17') => entry(date, amt, LK);

const W11 = (lin: Partial<{paid: number; date: string; memo: string}> = {}) => makeStmt(
    [['4079', '晨宅早餐店', 4411], ['4055', '成功林先生', 731, 731, '11/19']],
    [['4079', '晨宅早餐店', 4805], ['4055', '成功林先生', 688, lin.paid ?? 1376, lin.date ?? '12/4', lin.memo ?? '2筆']]);
const W12 = (lin?: Row) => makeStmt([['4079', '晨宅早餐店', 4673], lin ?? ['4055', '成功林先生', 817]], [['4079', '晨宅早餐店', 5000], ['4055', '成功林先生', 700]]);

type Wbs = Record<number, ExcelJS.Workbook>;
const go = (bank: BankEntry[], extra: Partial<ReconcileInput> = {}, wbs: Wbs = {11: W11(), 12: W12()}) => {
    const months = Object.keys(wbs).map(Number);
    const res = reconcile({bank, stmts: months.map((m) => ({month: m, data: readStmt(wbs[m], m)})), acct: [], bankInfos: infos, ...extra});
    return {wbs, res, r: res.results[0]};
};
const row = (wb: ExcelJS.Workbook, sheet: string, code: string) => {
    const ws = wb.getWorksheet(sheet)!;
    const x = ws.getRows(1, ws.rowCount)!.find((q) => cellVal(q.getCell(1)) === code)!;
    return [4, 5, 6].map((c) => cellVal(x.getCell(c)) ?? null);
};
const okA = {0: {kind: 'over' as const, code: '4079', run: ['11上', '11下']}};
const okB = {0: {kind: 'credit' as const, code: '4055', run: ['12上']}};

describe('A. 多付 30 元以內', () => {
    test('晨宅：列需確認、說明寫多付 30 元；帳號早已確認也一樣要按', () => {
        for (const memory of [{}, MEM]) {
            const {r} = go([A()], {memory});
            expect(r.status).toBe('需確認');
            expect(r.confirmed).toBe(false);
            expect(r.alloc).toEqual([['4079', ['11上', '11下']]]);
            expect(r.noteShares).toEqual([4411, 4835]);
            expect(r.note).toContain('多付 30 元');
            expect(r.note).toContain('11下 4,835');
        }
    });

    test('確認後 OK：11上 4,411、11下 4,835，備註「多付30」，不列少付漏付', () => {
        const {r, res, wbs} = go([A()], {memory: MEM, rowAdjust: okA});
        expect(r.status).toBe('OK');
        expect(r.confirmed).toBe(true);
        expect(res.shortfalls).toEqual([]);
        expect(res.missed.filter((m) => m.code === '4079')).toEqual([]);
        writeBack(wbs, 12, res);
        expect(row(wbs[11], '上期', '4079')).toEqual([4411, '12/16', '月']);
        expect(row(wbs[11], '下期', '4079')).toEqual([4835, '12/16', '月；多付30']);
        expect(row(wbs[12], '上期', '4079')).toEqual([null, null, null]);
    });

    test('還沒確認就下載：照現有需確認的做法，黃底、備註加「待確認」', () => {
        const {res, wbs} = go([A()]);
        writeBack(wbs, 12, res);
        expect(row(wbs[11], '下期', '4079')).toEqual([4835, '12/16', '月；待確認；多付30']);
    });

    test('多 1 元算、多 31 元不算、支票不算', () => {
        expect(go([A(9217)]).r.status).toBe('需確認');
        expect(go([A(9247)]).r.status).toBe('金額不符');
        expect(go([A(9246, '代收票據')]).r.status).toBe('金額不符');
    });

    test('多種期別都說得通：不先填，列出來挑；挑了照挑的填', () => {
        const wbs = () => ({11: makeStmt([['4079', '晨宅早餐店', 1000]], [['4079', '晨宅早餐店', 1010]])});
        const {r, res, wbs: w} = go([A(1020)], {}, wbs());
        expect(r.status).toBe('需確認');
        expect(r.adjust).toBeUndefined();
        expect(r.adjusts!.map((o) => [o.run.join(), o.amount]).sort()).toEqual([['11上', 20], ['11下', 10]]);
        expect(r.note).toContain('2 種可能');
        expect(res.missed).toEqual([]);
        writeBack(w, 11, res);
        expect(row(w[11], '上期', '4079')[0]).toBeNull();
        const p = go([A(1020)], {rowAdjust: {0: {kind: 'over', code: '4079', run: ['11上']}}}, wbs()).r;
        expect(p.status).toBe('OK');
        expect(p.noteShares).toEqual([1020]);
    });

    test('依金額推測（不認識的帳號）不套用', () => {
        expect(go([entry('2026/12/16', 9246, '不認識')]).r.status).toBe('找不到');
    });
});

describe('B. 前面期別多付抵扣', () => {
    test('成功林：列需確認；確認後 12上 實收 129、12/17、備註「11下多付688抵扣」', () => {
        const pend = go([B()], {memory: MEM}).r;
        expect(pend.status).toBe('需確認');
        expect(pend.note).toContain('11下多付 688 抵扣');
        const {r, res, wbs} = go([B()], {memory: MEM, rowAdjust: okB});
        expect(r.status).toBe('OK');
        expect(res.shortfalls).toEqual([]);
        writeBack(wbs, 12, res);
        expect(row(wbs[12], '上期', '4055')).toEqual([129, '12/17', '11下多付688抵扣']);
        expect(row(wbs[12], '下期', '4055')).toEqual([null, null, null]);
    });

    test('差 1 元就不算（完全相等）', () => {
        expect(go([B(128)]).r.status).toBe('金額不符');
        expect(go([B(130)]).r.status).toBe('金額不符');
    });

    test('多付已被抵用（有備註，或手動填少的沒寫備註）：不可再抵', () => {
        for (const memo of ['11下多付688抵扣', undefined]) {
            const {r} = go([B(12, '2026/12/31')], {}, {11: W11(), 12: W12(['4055', '成功林先生', 817, 129, '12/17', memo])});
            expect(r.status).toBe('金額不符'); // 12下 700 − 688 ＝ 12
        }
    });

    test('同一批兩筆：第一筆用掉（未確認也先保留）後，第二筆不能再抵', () => {
        const {res} = go([B(), B(12, '2026/12/31')]);
        expect(res.results.map((x) => x.status)).toEqual(['需確認', '金額不符']);
    });

    test('多付是本次確認疊加出來的，也能抵', () => {
        const wbs = {11: W11({paid: 688, date: '12/1', memo: ''}), 12: W12()};
        const {res} = go([entry('2026/12/4', 688, LK), B()], {rowPaidChoice: {0: 'stack'}}, wbs);
        expect(res.results[1].note).toContain('11下多付 688 抵扣');
    });

    test('已抵扣的期別視為付清：不配補付尾款 688、不列少付漏付；重新上傳標已紀錄', () => {
        const wbs = () => ({11: W11(), 12: W12(['4055', '成功林先生', 817, 129, '12/17', '11下多付688抵扣'])});
        const tail = go([B(688, '2026/12/20')], {}, wbs());
        expect(tail.r.note).not.toContain('補付尾款');
        expect(tail.r.alloc.some(([, run]) => run.includes('12上'))).toBe(false);
        expect(tail.res.shortfalls).toEqual([]);
        expect(go([B()], {}, wbs()).r.status).toBe('已紀錄');
        // 對照：沒有備註就是一般部分付款，688 會配成補付尾款
        const plain = go([B(688, '2026/12/20')], {}, {11: W11({paid: 688}), 12: W12(['4055', '成功林先生', 817, 129, '12/17'])});
        expect(plain.r.note).toContain('補付尾款');
    });

    test('回填後存檔再讀：備註讀得懂，結果表記得這筆', async () => {
        const {res, wbs} = go([B()], {rowAdjust: okB});
        writeBack(wbs, 12, res);
        const again = new ExcelJS.Workbook();
        await again.xlsx.load(await wbs[12].xlsx.writeBuffer() as ArrayBuffer);
        expect(readStmt(again, 12)['4055'].p['12上'].credit).toBe(688);
        expect(readDone(again).size).toBe(1);
    });

    test('備註格式', () => {
        expect(parseCredit(`月；${creditMemo(['10下', '11上'], 1688)}`)).toEqual({amount: 1688, pers: ['10下', '11上']});
        expect(parseCredit('多付30').amount).toBe(0);
        expect(parseCredit(undefined).amount).toBe(0);
    });
});

describe('原本會對上的不受影響', () => {
    test('完全相等、扣手續費 15、補付尾款、已填備註的照舊', () => {
        const exact = go([A(9216)]).r;
        expect([exact.status, exact.adjusts]).toEqual(['OK', undefined]);
        const fee = go([A(9201)]).r;
        expect([fee.status, fee.fee, fee.adjusts]).toEqual(['OK', 15, undefined]);
        const memo = go([A()], {rowNotes: {0: '多給'}, rowNotePeriods: {0: ['11上', '11下']}}).r;
        expect([memo.status, memo.userNote, memo.adjusts]).toEqual(['OK', '多給', undefined]);
    });
});

describe('自動催款', () => {
    const collect = async (memo?: string) => {
        const files = [];
        for (const [m, wb] of [[11, W11()], [12, W12(['4055', '成功林先生', 817, 129, '12/17', memo])]] as const) {
            files.push({name: `${m}月_已自動對帳.xlsx`, mtime: 1, data: new Uint8Array(await wb.xlsx.writeBuffer() as ArrayBuffer)});
        }
        const today = new Date(2026, 11, 23);
        const out = await importFiles(files, emptyHistory(), {today});
        return {
            res: compute(out.history, emptyMarks(), {}, today).customers.find((c) => c.code === '4055'),
            reg: registerCustomers(out.history, emptyMarks(), today).find((c) => c.code === '4055')!,
        };
    };
    test('抵扣過的 12上 不算還欠 688；沒備註的照舊算欠', async () => {
        const has = (c: Awaited<ReturnType<typeof collect>>) => [
            !!c.res?.items.some((i) => i.half === '上' && i.month_key.endsWith('12')),
            c.reg.lines.some((l) => l.periods.some((p) => p.half === '上' && p.month_key.endsWith('12'))),
        ];
        const credited = await collect('11下多付688抵扣');
        expect(has(credited)).toEqual([false, false]);
        const plain = await collect();
        expect(has(plain)).toEqual([true, true]);
        expect(credited.res?.info ?? []).not.toContain('11月下期 多收 688 元（未拿來抵其他期）');
    });
});

describe('金額不符「✓ 回填」', () => {
    const pers = {0: ['11上', '11下']};
    test('沒按只記住帳號：維持金額不符、不回填', () => {
        const {r, res, wbs} = go([A(9300)], {memory: MEM, rowNotePeriods: pers});
        expect([r.status, r.confirmed]).toEqual(['金額不符', true]);
        writeBack(wbs, 12, res);
        expect(row(wbs[11], '上期', '4079')[0]).toBeNull();
    });

    test('按了照勾的期別填，差額落最後一期，沒填原因自動寫差額', () => {
        for (const [amt, last, memo] of [[9266, 4855, '多付50'], [9166, 4755, '少付50']] as const) {
            const {r, res, wbs} = go([A(amt)], {rowNotePeriods: pers, rowFill: {0: true}});
            expect([r.status, r.filled]).toEqual(['OK', true]);
            writeBack(wbs, 12, res);
            expect(row(wbs[11], '上期', '4079')[0]).toBe(4411);
            expect(row(wbs[11], '下期', '4079')).toEqual([last, '12/16', `月；${memo}`]);
        }
    });

    test('有填原因就寫原因，不另寫差額', () => {
        const {res, wbs} = go([A(9266)], {rowNotePeriods: pers, rowFill: {0: true}, rowNotes: {0: '含運費'}});
        writeBack(wbs, 12, res);
        expect(row(wbs[11], '下期', '4079')).toEqual([4855, '12/16', '月；含運費']);
    });

    test('勾太多期填不了：先寫出原因，按了也不回填', () => {
        const many = {0: ['11上', '11下', '12上']};
        expect(go([A(9000)], {rowNotePeriods: many}).r.noteError).toContain('請少勾幾期');
        expect(go([A(9000)], {rowNotePeriods: many, rowFill: {0: true}}).r.status).toBe('金額不符');
    });
});

describe('按鈕與標籤文字', () => {
    test('金額不符寫明還沒填，其他照舊', () => {
        expect(okLabel({status: '金額不符'})).toBe('✓ 是這家（金額還沒填）');
        expect(okLabel({status: '需確認'})).toBe('✓ 正確');
        expect(confirmedTag({status: '金額不符'})).toEqual({text: '已確認是這家，金額還沒回填', pending: true});
        expect(confirmedTag({status: 'OK'})).toEqual({text: '✓ 已確認', pending: false});
        expect(confirmedTag({status: 'OK', cash: 'ok'}).text).toBe('現付');
        expect(fillLabel(['11上', '11下'], [])).toBe('✓ 回填 11上+11下');
        expect(fillLabel(['11下'], ['11下'])).toContain('已收過，會疊加');
    });
});
