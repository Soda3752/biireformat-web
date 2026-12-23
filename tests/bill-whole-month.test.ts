/**
 * 帳單頁：整月檔拆分、單線／單一種類輸出、代送費線別與日期範圍、上個月的單不混入。
 * bun test tests/bill-whole-month.test.ts
 */
import {beforeAll, describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';

import {filterBillByLines, getHalfDates, isWholeMonthBill, shiftDates, toHalfBill} from '../src/domain/bill-range';
import {Bill} from '../src/domain/models/bill';
import {processBillFile} from '../src/domain/process-bill';
import {invalidateSortingList, loadSortingList} from '../src/domain/sorting-list';
import {type BillTarget, buildBillFiles, getBillZipName} from '../src/writers/bill-output';
import {type BillFile, BillWriter} from '../src/writers/bill-writer';
import {DeliveryFeeWriter, getDeliveryCustomers} from '../src/writers/delivery-fee-writer';

type Order = [date: string, name: string, count: number, price: number];
type Cust = {code: string; config?: string; orders: Order[]};

const CUSTOMERS: Cust[] = [
    {code: '1001', orders: [['12/02', '漢堡', 5, 10], ['12/15', '漢堡', 3, 10], ['12/16', '漢堡', 7, 12], ['12/31', '厚片', 2, 40]]},
    {code: '1002', orders: [['12/03', '漢堡', 9, 10]]}, // 下半月沒有單
    {code: '1003', config: '月結', orders: [['11/30', '漢堡', 100, 10], ['12/01', '漢堡', 1, 10], ['12/30', '漢堡', 4, 10]]},
    {code: '7001', orders: [['12/20', '漢堡', 50, 10]]},
    {code: '7003', orders: [['11/30', '厚片', 20, 40], ['12/05', '厚片', 6, 40], ['12/18', '厚片', 8, 40], ['12/18', '新品', 1, 5]]},
    {code: '7005', config: '現金', orders: [['12/10', '漢堡', 11, 10], ['12/25', '漢堡', 13, 10]]},
    {code: '9001', config: '月結', orders: [['12/08', '漢堡', 2, 10]]},
];

async function load(from: string, to: string, customers: Cust[] = CUSTOMERS): Promise<Bill> {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('工作表1');
    ws.addRow(['客戶區間：', '', '至：', '', '日期區間：', from, '至：', to]);
    for (const c of customers) {
        ws.addRow(['客戶名稱', `客${c.code}`, '客戶編號', c.code, '統一編號', '', '電話號碼', '']);
        ws.addRow(['客戶地址', '', '聯絡人員', '', '傳真電話', c.config ?? '']);
        ws.addRow(['日期', '單號', '發票號碼', '品名規格', '數量', '單位', '單價', '折扣', '金額']);
        for (const [date, name, count, price] of c.orders) {
            ws.addRow([`銷2026/${date}`, 'X', '', name, count, '顆', price, 1, count * price]);
        }
    }
    return processBillFile(new Blob([await wb.xlsx.writeBuffer()]));
}

const only = (keep: (date: string) => boolean): Cust[] =>
    CUSTOMERS.map((c) => ({...c, orders: c.orders.filter(([d]) => keep(d))})).filter((c) => c.orders.length > 0);

const wholeMonth = () => load('2026/12/01', '2026/12/31');
const build = (bill: Bill, target: BillTarget, shift = 0) => buildBillFiles(bill, [], shift, target);
const names = (files: BillFile[]) => files.map((f) => f.filename);

/** 工作表名稱＋每列內容（公式與結果都含），用來整份比對。 */
async function dump(file: {blob: Blob}): Promise<unknown> {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await file.blob.arrayBuffer());
    const ws = wb.worksheets[0]!;
    const rows: unknown[] = [];
    ws.eachRow({includeEmpty: true}, (r) => rows.push(JSON.parse(JSON.stringify(r.values))));
    return {sheet: ws.name, rows};
}
const dumpAll = async (files: BillFile[]) =>
    Promise.all(files.map(async (f) => ({name: f.filename, ...((await dump(f)) as object)})));

beforeAll(async () => {
    globalThis.fetch = (async () =>
        new Response('貨品編號,貨品名稱,代送費\nA,漢堡,1\nB,厚片,3')) as unknown as typeof fetch;
    invalidateSortingList();
    await loadSortingList();
});

describe('是不是整月檔', () => {
    const at = async (from: string, to: string) => isWholeMonthBill(await load(from, to));
    test('1 號～當月月底才算（含二月、閏年）', async () => {
        expect(await at('2026/12/01', '2026/12/31')).toBe(true);
        expect(await at('2026/02/01', '2026/02/28')).toBe(true);
        expect(await at('2028/02/01', '2028/02/29')).toBe(true);
        expect(await at('2028/02/01', '2028/02/28')).toBe(false);
        expect(await at('2026/12/01', '2026/12/15')).toBe(false);
        expect(await at('2026/12/16', '2026/12/31')).toBe(false);
        expect(await at('2026/03/31', '2026/04/14')).toBe(false);
        expect(await at('2026/11/01', '2026/12/31')).toBe(false);
    });
});

describe('整月檔', () => {
    test('一次輸出下半月各線＋月結＋現金，沒有單的客戶不出空白單', async () => {
        const files = await build(await wholeMonth(), {kind: 'all'});
        expect(names(files)).toEqual([
            '12月_下半_第1線.xlsx', '12月_下半_第7線.xlsx', '12月_下半_月結.xlsx', '12月_下半_現金.xlsx',
        ]);
        const text = JSON.stringify(await dump(files[0]!));
        expect(text).toContain('第1線_下');
        expect(text).toContain('1001');
        expect(text).not.toContain('1002');
    });

    test('下半月與現金跟「只留 16～月底的檔」完全相同（含中途漲價、表頭、總計）', async () => {
        const half = await load('2026/12/16', '2026/12/31', only((d) => d >= '12/16'));
        const files = (await build(await wholeMonth(), {kind: 'all'})).filter((f) => !f.filename.includes('月結'));
        expect(await dumpAll(files)).toEqual(await dumpAll(await new BillWriter(half, []).write(false)));
        // 1001：7×12 + 2×40，不可用上半月的舊價 10
        expect(JSON.stringify(await dump(files[0]!))).toContain('"result":164');
    });

    test('日期校正不影響沒有第8線的檔，也不影響月結', async () => {
        const bill = await wholeMonth();
        expect(await dumpAll(await build(bill, {kind: 'all'}, 1))).toEqual(await dumpAll(await build(bill, {kind: 'all'})));
        const hint = shiftDates(getHalfDates(bill), 1);
        expect([hint[0]!.getDate(), hint.at(-1)!.getDate()]).toEqual([15, 30]);
    });

    test('月結不會把 11/30 算進 12/30', async () => {
        const clean = await load('2026/12/01', '2026/12/31', only((d) => d.startsWith('12/')));
        const files = await build(await wholeMonth(), {kind: 'monthly'});
        expect(names(files)).toEqual(['12月_下半_月結.xlsx']);
        expect(await dumpAll(files)).toEqual(
            await dumpAll((await new BillWriter(clean, []).write(true)).filter((f) => f.filename.includes('月結'))));
        expect(JSON.stringify(await dump(files[0]!))).toContain('"result":50'); // (1+4)×10
    });
});

describe('只下載一線／一種', () => {
    test('整月檔的單線：半月＋月結＋現金，檔名帶線別、只含該線客戶', async () => {
        const bill = await wholeMonth();
        expect(names(await build(bill, {kind: 'line', line: '第1線'}))).toEqual([
            '12月_下半_第1線.xlsx', '12月_下半_第1線_月結.xlsx']);
        const line7 = await build(bill, {kind: 'line', line: '第7線'});
        expect(names(line7)).toEqual(['12月_下半_第7線.xlsx', '12月_下半_第7線_現金.xlsx']);
        expect(JSON.stringify(await dumpAll(line7))).not.toMatch(/客[^7]\d{3}/);
        expect(getBillZipName(bill, {kind: 'line', line: '第7線'})).toBe('帳單_12月_第7線.zip');
        expect(getBillZipName(bill, {kind: 'all'})).toBe('帳單_12月.zip');
    });

    test('單一種類與全部輸出裡的那一種相同', async () => {
        const bill = await wholeMonth();
        const all = await build(bill, {kind: 'all'});
        expect(await dumpAll(await build(bill, {kind: 'half'}))).toEqual(await dumpAll(all.slice(0, 2)));
        expect(await dumpAll(await build(bill, {kind: 'cash'}))).toEqual(await dumpAll(all.slice(3)));
    });

    test('半月檔不輸出月結；只有月結客戶的線沒有檔案', async () => {
        const bill = await load('2026/12/01', '2026/12/15');
        expect(await build(bill, {kind: 'monthly'})).toEqual([]);
        expect(await build(bill, {kind: 'line', line: '第9線'})).toEqual([]);
        expect(names(await build(bill, {kind: 'all'}))).toEqual([
            '12月_上半_第1線.xlsx', '12月_上半_第7線.xlsx', '12月_上半_現金.xlsx']);
    });

    test('半月檔與跨月區間都照原本的方式輸出', async () => {
        for (const [from, to] of [['2026/12/01', '2026/12/15'], ['2026/11/30', '2026/12/14']] as const) {
            const bill = await load(from, to);
            expect(await dumpAll(await build(bill, {kind: 'all'}, 1))).toEqual(
                await dumpAll(await new BillWriter(bill, [], 1).write(false)));
        }
    });
});

describe('代送費', () => {
    const write = (bill: Bill, lines: string[]) => new DeliveryFeeWriter(filterBillByLines(toHalfBill(bill), lines)).write();

    test('整月檔只算 16～月底、只含勾選的線、排除 7001', async () => {
        const half = await load('2026/12/16', '2026/12/31',
            only((d) => d >= '12/16').filter((c) => c.code.startsWith('7')));
        const file = await write(await wholeMonth(), ['第7線']);
        expect(file.filename).toBe('12月_下半_代送費.xlsx');
        expect(await dump(file)).toEqual(await dump(await new DeliveryFeeWriter(half).write()));
        const text = JSON.stringify(await dump(file));
        expect(text).not.toContain('客7001');
        expect(text).not.toContain('客1001');
        expect(text).not.toMatch(/\)\+\d/); // 不可補上 1～15 或 11/30 的量
    });

    test('半月檔照舊：跨月的量補在公式後面，全線勾選等於原本整份', async () => {
        const bill = await load('2026/12/01', '2026/12/15');
        expect(JSON.stringify(await dump(await write(bill, ['第7線'])))).toMatch(/\)\+\d/);
        const all = await write(bill, [...bill.groupedCustomerByLine().keys()]);
        expect(await dump(all)).toEqual(await dump(await new DeliveryFeeWriter(bill).write()));
    });

    test('只剩 7001 時視為沒有要算的客戶', async () => {
        const bill = await load('2026/12/01', '2026/12/31', CUSTOMERS.filter((c) => c.code === '7001'));
        expect(getDeliveryCustomers(toHalfBill(bill))).toEqual([]);
    });
});
