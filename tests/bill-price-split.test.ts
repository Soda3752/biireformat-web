/**
 * 請款單：同品名換單價分列、同一天多筆加總、日期校正只對第8線；代送費仍以品名合併。
 * bun test tests/bill-price-split.test.ts
 */
import {beforeAll, describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {buildDataset} from '../src/analytics/dataset-builder';
import {Bill} from '../src/domain/models/bill';
import {CustomerModel} from '../src/domain/models/customer-model';
import {invalidateSortingList, loadSortingList} from '../src/domain/sorting-list';
import {type BillTarget, buildBillFiles} from '../src/writers/bill-output';
import type {BillFile} from '../src/writers/bill-writer';
import {DeliveryFeeWriter} from '../src/writers/delivery-fee-writer';

type Order = [date: string, name: string, count: number, price: number];

function cust(code: string, flags: string, orders: Order[]): CustomerModel {
    const c = new CustomerModel(`客${code}`, code);
    c.isMonthly = flags.includes('月');
    c.isCashUser = flags.includes('現');
    c.isNeedTex = flags.includes('稅');
    for (const [date, productName, productCount, productPrice] of orders) {
        const [month, orderDate] = date.split('/').map(Number) as [number, number];
        c.appendOrderInfo({month, orderDate, productName, productCount, productPrice});
    }
    return c;
}

function bill(from: number, to: number, customers: CustomerModel[]): Bill {
    const b = new Bill();
    const dates: Date[] = [];
    for (let d = from; d <= to; d++) dates.push(new Date(2026, 11, d));
    b.billDateInfo = {year: '115', month: '12', dateRange: dates.map((d) => d.getDate()), dates};
    b.customerModels.push(...customers);
    return b;
}

const value = (cell: ExcelJS.Cell): unknown => {
    const v = cell.value;
    return v !== null && typeof v === 'object' && 'result' in v ? v.result : v;
};

interface Block {
    /** 每段（日期表頭）底下的商品列：[品名, 有填的日期格, 數量, 單價, 合計] */
    sections: Array<Array<[name: string, days: Record<string, number>, qty: number, price: number, total: number]>>;
    total: number;
}

/** 讀出每位客戶的商品列與總計；順便用公式的意思重算，確認快取結果一致。 */
async function read(file: {blob: Blob}): Promise<Record<string, Block>> {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.blob.arrayBuffer());
    const out: Record<string, Block> = {};
    let block: Block | null = null;
    let days: string[] = [];
    wb.worksheets[0]!.eachRow((row) => {
        const cells = Array.from({length: row.cellCount}, (_, i) => value(row.getCell(i + 1)));
        const label = cells[0];
        if (label === '客戶編號') {
            block = out[String(cells[1])] = {sections: [], total: NaN};
            return;
        }
        if (!block) return;
        if (label === '訂貨日期') {
            days = cells.slice(1, -3).map(String);
            block.sections.push([]);
        } else if (cells.at(-2) === '總計') {
            block.total = cells.at(-1) as number;
            const sum = block.sections.flat().reduce((s, r) => s + r[4], 0);
            expect(block.total).toBe(Math.round(sum));
            if (block.sections.flat().length > 0) expect(row.getCell(cells.length).formula).toStartWith('ROUND(SUM(');
        } else if (label && typeof cells.at(-1) === 'number' && days.length === cells.length - 4) {
            const filled = Object.fromEntries(
                cells.slice(1, -3).flatMap((v, i) => (typeof v === 'number' ? [[days[i]!, v]] : [])));
            const [qty, price, total] = cells.slice(-3) as [number, number, number];
            expect(qty).toBe(Object.values(filled).reduce((a, b) => a + b, 0));
            expect(total).toBe(qty * price);
            block.sections.at(-1)!.push([String(label), filled, qty, price, total]);
        }
    });
    return out;
}

const build = (b: Bill, target: BillTarget = {kind: 'all'}, shift = 0) => buildBillFiles(b, [], shift, target);
const pick = (files: BillFile[], part: string) => files.find((f) => f.filename.includes(part))!;

beforeAll(async () => {
    globalThis.fetch = (async () =>
        new Response('貨品編號,貨品名稱,代送費\nA,漢堡,1\nB,厚片,3')) as unknown as typeof fetch;
    invalidateSortingList();
    await loadSortingList();
});

describe('同品名換單價', () => {
    const PRICE_CHANGE: Order[] = [
        ['12/2', '削皮', 1, 45], ['12/2', '漢堡', 3, 10], ['12/3', '吐司', 1, 50], ['12/11', '削皮', 1, 50], ['12/12', '削皮', 2, 45],
    ];
    const SPLIT = [
        ['漢堡', {2: 3}, 3, 10, 30],
        ['削皮', {2: 1, 12: 2}, 3, 45, 135],
        ['削皮', {11: 1}, 1, 50, 50],
        ['吐司', {3: 1}, 1, 50, 50],
    ];

    test('半月、現金：分成相鄰兩列、依首次出現順序，總計用各自單價', async () => {
        const files = await build(bill(1, 15, [cust('1001', '', PRICE_CHANGE), cust('5000', '現', PRICE_CHANGE)]));
        for (const [part, code] of [['第1線', '1001'], ['現金', '5000']] as const) {
            const block = (await read(pick(files, part)))[code]!;
            expect(block.sections as unknown).toEqual([SPLIT]);
            expect(block.total).toBe(265);
        }
    });

    test('月結：上下半各自只列該段有數量的單價', async () => {
        const c = cust('1050', '月', [
            ['12/3', '厚片', 2, 45], ['12/18', '厚片', 4, 45], ['12/20', '厚片', 5, 48], ['12/9', '漢堡', 1, 10],
        ]);
        const block = (await read((await build(bill(1, 31, [c])))[0]!))['1050']!;
        expect(block.sections as unknown).toEqual([
            [['漢堡', {9: 1}, 1, 10, 10], ['厚片', {3: 2}, 2, 45, 90]],
            [['厚片', {18: 4}, 4, 45, 180], ['厚片', {20: 5}, 5, 48, 240]],
        ]);
        expect(block.total).toBe(520);
    });

    test('明細總覽、分析用的金額跟請款單一致', () => {
        const b = bill(1, 15, [cust('1001', '稅', PRICE_CHANGE)]);
        expect(b.customerModels[0]!.getAfterTexSum()).toBe(265 + 13);
        const {rows} = buildDataset([{id: 'a', name: 'a', bill: b}], new Map(), new Map());
        expect(rows).toHaveLength(PRICE_CHANGE.length);
        expect(rows.reduce((s, r) => s + r.amount, 0)).toBe(265);
        expect(rows.filter((r) => r.productName === '削皮').map((r) => r.price)).toEqual([45, 50, 45]);
    });
});

describe('同一天多筆', () => {
    test('同品名同單價加總；不同單價各自一列；同日一進一退顯示 0', async () => {
        const orders: Order[] = [
            ['12/2', '漢堡', 3, 10], ['12/2', '漢堡', 4, 10], ['12/2', '漢堡', 1, 12],
            ['12/5', '厚片', 2, 40], ['12/6', '厚片', 5, 40], ['12/6', '厚片', -5, 40],
        ];
        const expected = [
            ['漢堡', {2: 7}, 7, 10, 70], ['漢堡', {2: 1}, 1, 12, 12], ['厚片', {5: 2, 6: 0}, 2, 40, 80],
        ];
        const half = (await read((await build(bill(1, 15, [cust('1001', '', orders)])))[0]!))['1001']!;
        expect(half.sections as unknown).toEqual([expected]);
        expect(half.total).toBe(162);
        const month = (await read((await build(bill(1, 31, [cust('1001', '月', orders)])))[0]!))['1001']!;
        expect(month.sections as unknown).toEqual([expected, []]);
        expect(month.total).toBe(162);
    });
});

test('代送費：換單價仍是同一列，跟沒換價時的輸出完全相同', async () => {
    const orders: Order[] = [['12/2', '漢堡', 3, 10], ['12/9', '漢堡', 4, 12], ['12/9', '厚片', 1, 40]];
    const dump = async (list: Order[]) => {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(await (await new DeliveryFeeWriter(bill(1, 15, [cust('7003', '', list)])).write()).blob.arrayBuffer());
        const rows: unknown[] = [];
        wb.worksheets[0]!.eachRow((r) => rows.push(JSON.parse(JSON.stringify(r.values))));
        return rows;
    };
    const rows = await dump(orders);
    expect(rows).toEqual(await dump(orders.map(([d, n, c]) => [d, n, c, 10])));
    expect(rows.filter((r) => (r as unknown[])[1] === '漢堡')).toHaveLength(1);
});

describe('日期校正只對第8線', () => {
    const DAYS: Order[] = [
        ['11/30', '漢堡', 1, 10], ['12/1', '漢堡', 2, 10], ['12/14', '漢堡', 3, 10], ['12/15', '漢堡', 4, 10],
        ['12/16', '漢堡', 5, 10], ['12/30', '漢堡', 6, 10], ['12/31', '漢堡', 7, 10],
    ];
    const customers = () => [
        cust('1001', '', DAYS), cust('5000', '現', DAYS), cust('1050', '月', DAYS),
        cust('8001', '', DAYS), cust('8002', '現', DAYS), cust('8003', '月', DAYS),
        // 只有 15 號（或 31 號）有單：整月檔的下半月裡，第8線與其他線要不要列剛好相反
        cust('1002', '', [['12/15', '漢堡', 9, 10]]), cust('8004', '', [['12/15', '漢堡', 9, 10]]),
        cust('1003', '', [['12/31', '漢堡', 9, 10]]), cust('8005', '', [['12/31', '漢堡', 9, 10]]),
    ];
    const daysOf = (block: Block | undefined) => block?.sections[0]?.[0]?.[1];

    test('整月檔：第8線取 15～30，其他線取 16～月底，月結不變', async () => {
        const files = await build(bill(1, 31, customers()), {kind: 'all'}, 1);
        const cash = await read(pick(files, '現金'));
        const line1 = await read(pick(files, '第1線'));
        const line8 = await read(pick(files, '第8線'));
        const shifted = {16: 4, 17: 5, 31: 6};
        const plain = {16: 5, 30: 6, 31: 7};
        expect(daysOf(line8['8001'])).toEqual(shifted);
        expect(daysOf(cash['8002'])).toEqual(shifted);
        expect(daysOf(line1['1001'])).toEqual(plain);
        expect(daysOf(cash['5000'])).toEqual(plain);
        expect(Object.keys(line1)).toEqual(['1001', '1003']);
        expect(Object.keys(line8)).toEqual(['8001', '8004']);
        const monthly = await read(pick(files, '月結'));
        expect(monthly).toEqual(await read(pick(await build(bill(1, 31, customers())), '月結')));
        expect(Object.keys(monthly)).toEqual(['1050', '8003']);
    });

    test('半月檔：第8線取上月最後一天～14，其他線不變', async () => {
        const files = await build(bill(1, 15, customers()), {kind: 'all'}, 1);
        const cash = await read(pick(files, '現金'));
        const shifted = {1: 1, 2: 2, 15: 3};
        const plain = {1: 2, 14: 3, 15: 4};
        expect(daysOf((await read(pick(files, '第8線')))['8001'])).toEqual(shifted);
        expect(daysOf(cash['8002'])).toEqual(shifted);
        expect(daysOf((await read(pick(files, '第1線')))['1001'])).toEqual(plain);
        expect(daysOf(cash['5000'])).toEqual(plain);
    });

    test('單點一線、單點現金跟全部輸出裡的一樣', async () => {
        for (const to of [15, 31]) {
            const b = bill(1, to, customers());
            const all = await build(b, {kind: 'all'}, 1);
            for (const line of ['第1線', '第8線']) {
                const files = await build(b, {kind: 'line', line}, 1);
                expect(await read(pick(files, `${line}.xlsx`))).toEqual(await read(pick(all, `${line}.xlsx`)));
            }
            const cash = await read(pick(all, '現金'));
            expect(await read((await build(b, {kind: 'cash'}, 1))[0]!)).toEqual(cash);
            const line8Cash = pick(await build(b, {kind: 'line', line: '第8線'}, 1), '第8線_現金');
            expect(await read(line8Cash)).toEqual({'8002': cash['8002']!});
        }
    });
});
