/**
 * 代送費 Excel：數量／合計／客戶總計／總統計表都是公式，且快取結果正確。
 * bun test tests/delivery-fee-formula.test.ts
 */
import {beforeAll, describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {Bill} from '../src/domain/models/bill';
import {CustomerModel} from '../src/domain/models/customer-model';
import {Product} from '../src/domain/models/product';
import {invalidateSortingList, loadSortingList} from '../src/domain/sorting-list';
import {DeliveryFeeWriter} from '../src/writers/delivery-fee-writer';

const CSV = [
    '貨品編號,貨品名稱,代送費',
    'C11,厚片12,3',
    'H02,美式堡,1',
    'H12-1,小布里歐,0.5',
    'H01,漢堡,1',
].join('\n');

type Order = [day: number, count: number];

function cust(code: string, items: Array<[name: string, orders: Order[]]>): CustomerModel {
    const c = new CustomerModel(`客${code}`, code);
    for (const [name, orders] of items) {
        const p = new Product(name, 0);
        for (const [day, count] of orders) p.orderList.push({day, month: 12, count});
        c.productList.push(p);
    }
    return c;
}

function bill(fromDay: number, toDay: number, customers: CustomerModel[]): Bill {
    const b = new Bill();
    const dates: Date[] = [];
    for (let d = fromDay; d <= toDay; d++) dates.push(new Date(2026, 11, d));
    b.billDateInfo = {year: '115', month: '12', dateRange: dates.map((d) => d.getDate()), dates} as Bill['billDateInfo'];
    b.customerModels.push(...customers);
    return b;
}

async function writeAndLoad(b: Bill): Promise<ExcelJS.Worksheet> {
    const file = await new DeliveryFeeWriter(b).write();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.blob.arrayBuffer());
    return wb.getWorksheet('代送費')!;
}

type F = {formula: string; result: number};
const f = (ws: ExcelJS.Worksheet, addr: string) => ws.getCell(addr).value as F;

beforeAll(async () => {
    globalThis.fetch = (async () => new Response(CSV)) as unknown as typeof fetch;
    invalidateSortingList();
    await loadSortingList();
});

describe('代送費公式（上半月 1~15：日期 B~P、數量 Q、單價 R、合計 S）', () => {
    const fixture = () =>
        bill(1, 15, [
            cust('7000', [
                ['厚片12', [[11, 2], [12, 6]]],
                ['小布里歐', [[10, 1]]],
                ['美式堡', [[3, 50]]],
            ]),
            cust('7001', [['漢堡', [[1, 99]]]]), // 排除名單
            cust('7003', [['漢堡', [[1, 35], [2, 25]]]]),
        ]);

    test('商品列：數量 = SUM(日期欄)、合計 = 數量×單價，單價維持 0.5 小數', async () => {
        const ws = await writeAndLoad(fixture());
        // 第 1 列客戶資訊、第 2 列日期表頭，商品依排序表：厚片12、美式堡、小布里歐
        expect(ws.getCell('A3').value).toBe('厚片12');
        expect(f(ws, 'Q3')).toEqual({formula: 'SUM(B3:P3)', result: 8});
        expect(ws.getCell('R3').value).toBe(3);
        expect(f(ws, 'S3')).toEqual({formula: 'Q3*R3', result: 24});
        expect(ws.getCell('A5').value).toBe('小布里歐');
        expect(ws.getCell('R5').value).toBe(0.5);
        expect(f(ws, 'S5')).toEqual({formula: 'Q5*R5', result: 0.5});
    });

    test('客戶總計 = ROUND(SUM(合計欄))，四捨五入跟原本一致', async () => {
        const ws = await writeAndLoad(fixture());
        expect(ws.getCell('R6').value).toBe('總計');
        // 24 + 50 + 0.5 = 74.5 → 75
        expect(f(ws, 'S6')).toEqual({formula: 'ROUND(SUM(S3:S5),0)', result: 75});
        // 第二位客戶 7003（7001 被排除）：第 8 列資訊、9 表頭、10 漢堡、11 總計
        expect(ws.getCell('A10').value).toBe('漢堡');
        expect(f(ws, 'Q10')).toEqual({formula: 'SUM(B10:P10)', result: 60});
        expect(f(ws, 'S11')).toEqual({formula: 'ROUND(SUM(S10:S10),0)', result: 60});
    });

    test('結尾總統計表：每店家參照區塊總計、總計 = SUM(各店家)', async () => {
        const ws = await writeAndLoad(fixture());
        // 第 12 列空白分隔；13 標題、14 客7000、15 客7003、16 總計
        expect(ws.getCell('O13').value).toBe('代送費');
        expect(ws.getCell('O14').value).toBe('客7000');
        expect(f(ws, 'S14')).toEqual({formula: 'S6', result: 75});
        expect(f(ws, 'S15')).toEqual({formula: 'S11', result: 60});
        expect(ws.getCell('O16').value).toBe('總計');
        expect(f(ws, 'S16')).toEqual({formula: 'SUM(S14:S15)', result: 135});
    });

    test('外觀不變：公式格仍有框線與楷體字型、置中', async () => {
        const ws = await writeAndLoad(fixture());
        for (const addr of ['Q3', 'S3', 'S6', 'S14', 'S16']) {
            const cell = ws.getCell(addr);
            expect(cell.font?.name).toBe(ws.getCell('R3').font?.name);
            expect(cell.border?.top?.style).toBeTruthy();
            expect(cell.alignment?.horizontal).toBe('center');
        }
    });
});

describe('跨月訂單（上個月 11/30）不在日期格，但照舊算進數量', () => {
    test('數量 = SUM(日期格) + 跨月的量，合計與總計不變', async () => {
        const c = cust('8002', [['厚片12', [[1, 1], [2, 2]]], ['美式堡', []]]);
        c.productList[0]!.orderList.push({day: 30, month: 11, count: 2});
        c.productList[1]!.orderList.push({day: 30, month: 11, count: 20});
        const ws = await writeAndLoad(bill(1, 15, [c]));
        expect(f(ws, 'Q3')).toEqual({formula: 'SUM(B3:P3)+2', result: 5});
        expect(f(ws, 'S3')).toEqual({formula: 'Q3*R3', result: 15});
        expect(f(ws, 'Q4')).toEqual({formula: 'SUM(B4:P4)+20', result: 20});
        expect(f(ws, 'S5')).toEqual({formula: 'ROUND(SUM(S3:S4),0)', result: 35});
    });
});

describe('下半月 16~31：日期 B~Q、數量 R、單價 S、合計 T', () => {
    test('公式欄位跟著日期欄數移動', async () => {
        const ws = await writeAndLoad(bill(16, 31, [cust('7003', [['漢堡', [[16, 3], [31, 4]]]])]));
        expect(f(ws, 'R3')).toEqual({formula: 'SUM(B3:Q3)', result: 7});
        expect(f(ws, 'T3')).toEqual({formula: 'R3*S3', result: 7});
        expect(f(ws, 'T4')).toEqual({formula: 'ROUND(SUM(T3:T3),0)', result: 7});
        expect(f(ws, 'T7')).toEqual({formula: 'T4', result: 7});
        expect(f(ws, 'T8')).toEqual({formula: 'SUM(T7:T7)', result: 7});
    });
});
