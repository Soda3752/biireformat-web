/**
 * 現金店家統計：彙總、四捨五入、稅、名單合併、多檔、多日、重複上傳、下載內容。店名與金額都是假資料。
 * bun test tests/cash-stores.test.ts
 */
import {beforeEach, describe, expect, test} from 'bun:test';

import ExcelJS from 'exceljs';
import JSZip from 'jszip';

const mem = new Map<string, string>();
globalThis.localStorage = {
    getItem: (k: string) => mem.get(k) ?? null,
    setItem: (k: string, v: string) => void mem.set(k, v),
    removeItem: (k: string) => void mem.delete(k),
} as unknown as Storage;

const {
    addDeliveryStores, answerCash, isPending, loadCashStores, manuallyRemoved, mergeBillStores, onlyCash, saveCashStores,
    searchStores, setCash, setNeedTax,
} = await import('../src/domain/cash-store-list');
const {buildCashListFile, diffCashStores, parseCashListFile} = await import('../src/domain/cash-list-file');
const {addDeliveryFile, buildCashDayReport, calcCashAmount, datesOf, effectiveRows} = await import('../src/domain/cash-stores');
const {CustomerModel} = await import('../src/domain/models/customer-model');
const {exportAllSettings, importAllSettings, parseSettingsExportPayload, summarizeImportPayload} =
    await import('../src/infra/local-settings-store');
const {parseBillStores, parseDeliveryFile} = await import('../src/readers/delivery-reader');
const {buildCashFilename, writeCashReport} = await import('../src/writers/cash-stores-writer');

type Files = Parameters<typeof addDeliveryFile>[0];
type Row = [date: string | Date, orderNo: string, code: string | number, amount: number | string];

const HEADER = ['銷貨日期', '銷貨單號', '客戶代號', '客戶名稱', '貨品編號', '品名規格', '數量', '單位', '未稅單價', '折扣', '未稅金額', '備註'];

async function toBlob(fill: (wb: ExcelJS.Workbook) => void): Promise<Blob> {
    const wb = new ExcelJS.Workbook();
    fill(wb);
    return new Blob([await wb.xlsx.writeBuffer()]);
}

const deliveryBlob = (rows: Row[], header = HEADER): Promise<Blob> =>
    toBlob((wb) => {
        const ws = wb.addWorksheet('工作表1');
        ws.addRow(header);
        for (const [date, orderNo, code, amount] of rows) {
            const data: Record<string, unknown> = {
                銷貨日期: date, 銷貨單號: orderNo, 客戶代號: code, 客戶名稱: `店${code}`, 貨品編號: 'X1',
                品名規格: '假商品', 數量: 1, 單位: '個', 未稅單價: amount, 折扣: 1, 未稅金額: amount, 備註: '',
            };
            ws.addRow(header.map((h) => data[h]));
        }
    });

const billBlob = (customers: Array<[code: string, config: string]>): Promise<Blob> =>
    toBlob((wb) => {
        const ws = wb.addWorksheet('工作表1');
        ws.addRow(['客戶區間：', '', '至：', '', '日期區間：', '2026/12/01', '至：', '2026/12/31']);
        for (const [code, config] of customers) {
            ws.addRow(['客戶名稱', `店${code}`, '客戶編號', code, '統一編號', '', '電話號碼', '']);
            ws.addRow(['客戶地址', '', '聯絡人員', '', '傳真電話', config]);
            ws.addRow(['日期', '單號', '發票號碼', '品名規格', '數量', '單位', '單價', '折扣', '金額']);
            ws.addRow(['銷2026/12/02', 'X', '', '假商品', 1, '個', 10, 1, 10]);
        }
    });

const parse = async (rows: Row[]) => parseDeliveryFile(await deliveryBlob(rows));
const bill = async (customers: Array<[string, string]>) => parseBillStores(await billBlob(customers));
const cash = (...codes: string[]) => codes.map((code) => ({code, needTax: false}));

let id = 0;
const add = async (files: Files, fileName: string, rows: Row[]) =>
    addDeliveryFile(files, {id: ++id, fileName, rows: await parse(rows)});

const D24 = '2026/12/24';
const K24 = '2026-12-24';

beforeEach(() => mem.clear());

describe('讀出貨單', () => {
    test('依表頭名稱找欄位：欄位順序不同也讀得到，代號是數字、日期是日期格都可以', async () => {
        const rows = await parseDeliveryFile(await deliveryBlob(
            [[new Date(Date.UTC(2026, 11, 24)), 'A1', 1001, '1,200.5']], [...HEADER].reverse()));
        expect(rows).toEqual([{date: K24, orderNo: 'A1', code: '1001', name: '店1001', amount: 1200.5}]);
    });

    test('格式不對用白話提示', async () => {
        const fail = async (blob: Blob | Promise<Blob>) => parseDeliveryFile(await blob).then(() => '', (e: Error) => e.message);
        expect(await fail(new Blob(['不是 Excel']))).toContain('打不開');
        expect(await fail(billBlob([['1001', '現']]))).toContain('對帳單');
        expect(await fail(deliveryBlob([], HEADER.filter((h) => h !== '未稅金額')))).toContain('少了這些欄位：未稅金額');
        expect(await fail(deliveryBlob([]))).toContain('沒有任何出貨資料');
        expect(await fail(toBlob((wb) => wb.addWorksheet('空的')))).toContain('不是出貨單');
    });

    test('有一列看不懂就整份不算，並指出是哪一列；合計列與空白列略過', async () => {
        await expect(parse([[D24, 'A1', '1001', 10], ['2026/02/30', 'A2', '1002', '']])).rejects
            .toThrow('第 3 列的銷貨日期、未稅金額');
        await expect(parse([[D24, 'A1', '', 10]])).rejects.toThrow('客戶代號');
        const blob = await toBlob((wb) => {
            const ws = wb.addWorksheet('工作表1');
            ws.addRow(HEADER);
            ws.addRow([D24, 'A1', '1001', '店', '', '', 1, '', 10, 1, 10, '']);
            ws.addRow([]);
            ws.addRow(['合計', '', '', '', '', '', '', '', '', '', 10, '']);
        });
        expect(await parseDeliveryFile(blob)).toHaveLength(1);
    });
});

describe('每天要收多少', () => {
    test('用客戶代號彙總、依線別分組、小計與總金額用四捨五入後的數字相加', async () => {
        const rows = await parse([
            [D24, 'A1', '2001', 10.5], [D24, 'A2', '1002', 7.5], [D24, 'A3', '1001', 400],
            [D24, 'A2', '1002', 3], [D24, 'A3', '1001', 7.5], [D24, 'A4', '1003', 99],
        ]);
        const r = buildCashDayReport(rows, K24, cash('1001', '1002', '2001', '3001'));
        expect(r.lines.map((l) => [l.line, l.stores.map((s) => [s.code, s.total]), l.subtotal.total])).toEqual([
            ['第1線', [['1001', 408], ['1002', 11]], 419],
            ['第2線', [['2001', 11]], 11],
        ]);
        expect(r.total.total).toBe(430); // 原始合計 428.5，跟畫面一致要是 430
        expect(r.storeCount).toBe(3);
        expect(r.others).toEqual([{code: '1003', name: '店1003'}]);
    });

    test('四捨五入：每家合計後才進位，小數誤差不會少一元', () => {
        expect(calcCashAmount(407.5, false).total).toBe(408);
        expect(calcCashAmount(407.4, false).total).toBe(407);
        expect(1.005 * 100).toBeLessThan(100.5);
        expect(calcCashAmount(1.005 * 100, false).total).toBe(101);
    });

    test('加稅：未稅先四捨五入，稅＝該數 5% 再四捨五入，與帳單算法一致', () => {
        expect(calcCashAmount(209.5, true)).toEqual({untaxed: 210, tax: 11, total: 221});
        for (let i = 1; i < 4000; i++) {
            const sum = i / 2;
            const m = new CustomerModel('店', '1001');
            m.appendOrderInfo({orderDate: 1, month: 12, productName: 'x', productCount: 1, productPrice: sum});
            const a = calcCashAmount(sum, true);
            expect([a.untaxed, a.tax, a.total]).toEqual([m.getTotalPrice(), m.getTex(), m.getAfterTexSum()]);
        }
    });

    test('多個日期分開看，不混加', async () => {
        const rows = await parse([[D24, 'A1', '1001', 100], ['2026/12/25', 'A2', '1001', 30]]);
        expect(datesOf(rows)).toEqual([K24, '2026-12-25']);
        expect(buildCashDayReport(rows, K24, cash('1001')).total.total).toBe(100);
        expect(buildCashDayReport(rows, '2026-12-25', cash('1001')).total.total).toBe(30);
    });

    test('當天沒有現金店家：總額 0，列出其他店', async () => {
        const r = buildCashDayReport(await parse([[D24, 'A1', '1001', 100]]), K24, cash('9001'));
        expect([r.storeCount, r.total.total, r.others.length]).toEqual([0, 0, 1]);
    });
});

describe('多檔與重複上傳', () => {
    const LINE1: Row[] = [[D24, 'A1', '1001', 100], [D24, 'A1', '1001', 100], [D24, 'A2', '1002', 50]];
    const total = (files: Files) =>
        buildCashDayReport(effectiveRows(files), K24, cash('1001', '1002', '2001')).total.total;

    test('不同線的檔合在一起算；同一張單裡一樣的兩列都要算', async () => {
        const a = await add([], '一線.xlsx', LINE1);
        const b = await add(a.files, '二線.xlsx', [[D24, 'B1', '2001', 30]]);
        expect(b).toMatchObject({replaced: false, repeatedOrders: 0});
        expect(total(b.files)).toBe(280);
    });

    test('同一份檔再上傳：同檔名直接換掉，改過檔名也只算一次', async () => {
        const a = await add([], '一線.xlsx', LINE1);
        const same = await add(a.files, '一線.xlsx', LINE1);
        expect(same.replaced).toBe(true);
        expect(same.files).toHaveLength(1);
        const renamed = await add(same.files, '一線 (1).xlsx', LINE1);
        expect(renamed.repeatedOrders).toBe(2);
        expect(total(renamed.files)).toBe(250);
    });

    test('內容修正過的以最後上傳為準；移除新檔後舊檔恢復計算', async () => {
        const a = await add([], '一線.xlsx', LINE1);
        const b = await add(a.files, '修正.xlsx', [[D24, 'A2', '1002', 80]]);
        expect(total(b.files)).toBe(280);
        expect(total(b.files.slice(0, 1))).toBe(250);
    });

    test('每天檔名都一樣、內容是不同天：兩份都留著', async () => {
        const a = await add([], '一線.xlsx', LINE1);
        const b = await add(a.files, '一線.xlsx', [['2026/12/25', 'C1', '1001', 9]]);
        expect(b.files).toHaveLength(2);
        expect(total(b.files)).toBe(250);
    });
});

describe('現金店家名單', () => {
    type Stores = ReturnType<typeof loadCashStores>;
    const codes = (stores: Stores) => stores.map((s) => s.code);
    const asks = (stores: Stores) => stores.filter(isPending).map((s) => [s.code, s.ask, s.askTax]);
    const get = (stores: Stores, code: string) => stores.find((s) => s.code === code)!;
    /** 存起來再讀回來，等於重新整理頁面 */
    const reload = (stores: Stores): Stores => {
        saveCashStores(stores);
        return loadCashStores();
    };
    const upload = async (stores: Stores, customers: Array<[string, string]>) =>
        reload(mergeBillStores(stores, await bill(customers)).stores);
    const FIRST: Array<[string, string]> = [['1001', '現金'], ['1002', '月結稅'], ['1003', '現 稅'], ['1004', '']];

    test('首次建立：標「現」「稅」的直接記住，一家都不用問', async () => {
        const m = mergeBillStores([], await bill(FIRST));
        expect(m.firstBuild).toBe(true);
        expect(onlyCash(m.stores).map((s) => [s.code, s.name, s.needTax])).toEqual([['1001', '店1001', false], ['1003', '店1003', true]]);
        expect(asks(m.stores)).toEqual([]);
        // 不是現金的店手動加入時，也知道店名與要加稅
        expect(get(setCash(m.stores, {code: '1002', name: ''}, true), '1002')).toMatchObject({name: '店1002', needTax: true, isCash: true});
    });

    test('先手動加過幾家才第一次上傳對帳單，也算首次建立', async () => {
        const manual = setCash([], {code: '8888', name: '手動店'}, true);
        const m = mergeBillStores(manual, await bill(FIRST));
        expect(m.firstBuild).toBe(true);
        expect(asks(m.stores)).toEqual([]);
        expect(codes(onlyCash(m.stores))).toEqual(['1001', '1003', '8888']);
    });

    test('同一份對帳單再上傳：什麼都不用問', async () => {
        const first = await upload([], FIRST);
        expect(await upload(first, FIRST)).toEqual(first);
    });

    test('第二次上傳只問寫「現」的新店，先用對帳單的現／稅計入；沒寫「現」的新店直接記為非現金', async () => {
        const stores = await upload(await upload([], FIRST), [...FIRST, ['2001', '現稅'], ['2002', '月結']]);
        expect(asks(stores)).toEqual([['2001', 'new-bill', false]]);
        expect(get(stores, '2001')).toMatchObject({isCash: true, needTax: true});
        expect(get(stores, '2002')).toMatchObject({isCash: false, ask: ''});
        // 還沒回答又上傳同一份：還是待確認，不會不見
        expect(asks(await upload(stores, [...FIRST, ['2001', '現稅']]))).toEqual([['2001', 'new-bill', false]]);
    });

    test('新店回答後不再問，選「不收現金」的也不會被對帳單加回來', async () => {
        const second: Array<[string, string]> = [...FIRST, ['2001', '現稅'], ['2002', '現']];
        let stores = await upload(await upload([], FIRST), second);
        stores = reload(answerCash(answerCash(stores, ['2001'], true), ['2002'], false));
        expect(asks(stores)).toEqual([]);
        stores = await upload(stores, second);
        expect(asks(stores)).toEqual([]);
        expect(codes(onlyCash(stores))).toEqual(['1001', '1003', '2001']);
        expect(codes(manuallyRemoved(stores))).toEqual(['2002']);
    });

    test('出貨單的新店：先不計入、要問；記過的非現金店不問；回答後不再問', async () => {
        const seen = [{code: '1004', name: '店1004'}, {code: '3001', name: '店3001'}, {code: '3002', name: '店3002'}, {code: '3001', name: '店3001'}];
        let stores = reload(addDeliveryStores(await upload([], FIRST), seen));
        expect(asks(stores)).toEqual([['3001', 'new-delivery', false], ['3002', 'new-delivery', false]]);
        expect(codes(onlyCash(stores))).toEqual(['1001', '1003']);
        stores = reload(answerCash(answerCash(stores, ['3001'], true), ['3002'], false));
        expect(codes(onlyCash(stores))).toEqual(['1001', '1003', '3001']);
        expect(addDeliveryStores(stores, seen)).toBe(stores);
        expect(asks(stores)).toEqual([]);
    });

    test('名單還沒建立時，出貨單的店不會全部跳出來問', () => {
        expect(addDeliveryStores([], [{code: '3001', name: '店3001'}])).toEqual([]);
    });

    test('出貨單的新店還沒回答就上傳對帳單：寫「現」的改用對帳單預設值問，沒寫的記為非現金', async () => {
        const waiting = addDeliveryStores(await upload([], FIRST), [{code: '3001', name: ''}, {code: '3002', name: ''}]);
        const stores = await upload(waiting, [['3001', '現稅'], ['3002', '月']]);
        expect(asks(stores)).toEqual([['3001', 'new-bill', false]]);
        expect(get(stores, '3001')).toMatchObject({isCash: true, needTax: true});
    });

    test('不自動移出：對帳單沒寫「現」先留著照算，只問一次', async () => {
        const next: Array<[string, string]> = [['1001', '月'], ['1003', '稅']];
        const asked = await upload(await upload([], FIRST), next);
        expect(codes(onlyCash(asked))).toEqual(['1001', '1003']);
        expect(asks(asked)).toEqual([['1001', 'cash-off', false], ['1003', 'cash-off', false]]);
        const stores = await upload(reload(answerCash(answerCash(asked, ['1001'], true), ['1003'], false)), next);
        expect(asks(stores)).toEqual([]);
        expect(codes(onlyCash(stores))).toEqual(['1001']);
        // 還沒回答、下一份又寫回「現」，就不用問了
        expect(asks(await upload(asked, FIRST))).toEqual([]);
    });

    test('稅不自動改：先照記住的算，只問一次', async () => {
        const next: Array<[string, string]> = [['1001', '現稅'], ['1003', '現']];
        const asked = await upload(await upload([], FIRST), next);
        expect(asks(asked)).toEqual([['1001', '', true], ['1003', '', true]]);
        expect([get(asked, '1001').needTax, get(asked, '1003').needTax]).toEqual([false, true]);
        const stores = await upload(reload(setNeedTax(setNeedTax(asked, '1001', true), '1003', true)), next);
        expect(asks(stores)).toEqual([]);
        expect([get(stores, '1001').needTax, get(stores, '1003').needTax]).toEqual([true, true]);
    });

    test('「現」「稅」同時不見：兩件事都問，選移出就不用再問稅', async () => {
        const asked = await upload(await upload([], FIRST), [['1003', '']]);
        expect(asks(asked)).toEqual([['1003', 'cash-off', true]]);
        expect(asks(answerCash(asked, ['1003'], true))).toEqual([['1003', '', true]]);
        expect(asks(answerCash(asked, ['1003'], false))).toEqual([]);
    });

    test('原本自動記為非現金、新對帳單寫了「現」：先計入並問一次，不會默默漏收', async () => {
        const next: Array<[string, string]> = [['1004', '現']];
        const asked = await upload(await upload([], FIRST), next);
        expect(asks(asked)).toEqual([['1004', 'cash-on', false]]);
        expect(get(asked, '1004').isCash).toBe(true);
        expect(asks(await upload(answerCash(asked, ['1004'], false), next))).toEqual([]);
    });

    test('手動增減與手動改的加稅，再次上傳不會被蓋掉也不會問', async () => {
        const source = await bill([['1001', '現'], ['1002', '現'], ['1003', '月'], ['1004', '現稅']]);
        let stores = mergeBillStores([], source).stores;
        stores = setCash(stores, {code: '1001', name: ''}, false);
        stores = setCash(stores, {code: '1003', name: ''}, true);
        stores = setCash(stores, {code: '8888', name: '手動店'}, true);
        stores = reload(setNeedTax(stores, '1004', false));
        const again = mergeBillStores(stores, source);
        expect(again.stores).toEqual(stores);
        expect(asks(again.stores)).toEqual([]);
        expect(codes(again.kept)).toEqual(['1001', '1003', '1004']);
        expect(codes(manuallyRemoved(again.stores))).toEqual(['1001']);
    });

    test('上一版存的名單與匯出檔：全部視為已記住，不會變成待確認', async () => {
        const old = '客戶代碼,客戶名稱,現金,加稅,現金手動,加稅手動\r\n'
            + '1001,店1001,1,0,0,0\r\n1002,店1002,0,1,0,0\r\n1003,店1003,1,1,0,1\r\n1005,店1005,0,0,1,0';
        importAllSettings(parseSettingsExportPayload({version: 1, cashStores: old}));
        const stores = loadCashStores();
        expect(stores.map((s) => [s.code, s.isCash, s.needTax, s.cashManual, s.taxManual])).toEqual([
            ['1001', true, false, false, false], ['1002', false, true, false, false],
            ['1003', true, true, false, true], ['1005', false, false, true, false],
        ]);
        expect(asks(stores)).toEqual([]);
        expect(reload(stores)).toEqual(stores);
        expect(addDeliveryStores(stores, stores)).toBe(stores);
        // 升級後第一次上傳對帳單也只問新店
        expect(asks(await upload(stores, [['1001', '現'], ['1003', '現稅'], ['2001', '現']]))).toEqual([['2001', 'new-bill', false]]);
    });

    test('待確認也跟著設定匯出匯入', async () => {
        const stores = await upload(await upload([], FIRST), [['1001', '稅'], ['2001', '現']]);
        const payload = parseSettingsExportPayload(JSON.parse(JSON.stringify(exportAllSettings())));
        mem.clear();
        importAllSettings(payload);
        expect(loadCashStores()).toEqual(stores);
        expect(asks(stores)).toEqual([['1001', 'cash-off', true], ['2001', 'new-bill', false]]);
    });

    test('用店名或代號搜尋，全形半形、大小寫都找得到', () => {
        const stores = [['1001', '甲乙店'], ['A002', '丙丁 Cafe']]
            .reduce<Stores>((list, [code, name]) => setCash(list, {code: code!, name: name!}, true), []);
        const find = (q: string) => codes(searchStores(stores, q));
        expect([find('乙'), find('００１'), find('a00'), find('丁cafe'), find('沒有'), find(' ')])
            .toEqual([['1001'], ['1001'], ['A002'], ['A002'], [], ['1001', 'A002']]);
    });

    test('不是對帳單時用白話提示', async () => {
        await expect(parseBillStores(await deliveryBlob([[D24, 'A1', '1001', 1]]))).rejects.toThrow('找不到店家資料');
        await expect(parseBillStores(new Blob(['x']))).rejects.toThrow('打不開');
    });

    test('跟著設定匯出匯入；舊的設定檔沒有這一項時不清掉名單', async () => {
        saveCashStores(mergeBillStores([], await bill([['1001', '現'], ['1002', '月']])).stores);
        const saved = loadCashStores();
        const payload = parseSettingsExportPayload(JSON.parse(JSON.stringify(exportAllSettings())));
        expect(summarizeImportPayload(payload).find((x) => x.label === '現金店家名單')?.rowCount).toBe(1);
        mem.clear();
        importAllSettings(payload);
        expect(loadCashStores()).toEqual(saved);
        importAllSettings(parseSettingsExportPayload({version: 1}));
        expect(loadCashStores()).toEqual(saved);
    });
});

describe('匯出／匯入名單', () => {
    type Store = ReturnType<typeof loadCashStores>[number];
    const store = (code: string, over: Partial<Store> = {}): Store => ({
        code, name: `店${code}`, isCash: true, needTax: false, cashManual: false, taxManual: false, ask: '', askTax: false, ...over,
    });
    const FULL = [
        store('0012', {name: '逗號,"引號" 店'}), store('012', {needTax: true, taxManual: true}),
        store('1001', {ask: 'cash-off', askTax: true}), store('1002', {isCash: false, cashManual: true}),
        store('1003', {isCash: false, needTax: true}), store('1004', {isCash: false, ask: 'new-delivery'}),
        store('1005', {ask: 'new-bill'}), store('1006', {ask: 'cash-on', name: ''}),
    ];
    const textOf = (stores: Store[]) => buildCashListFile(stores).text;

    test('匯出再匯入內容完全一樣：開頭的 0、非現金的店、手動紀錄、待確認都在；只動名單這一項', () => {
        saveCashStores(FULL);
        const {filename, text} = buildCashListFile(loadCashStores(), new Date(2026, 11, 4));
        expect(filename).toBe('現金店家名單_20261204.json');
        const original = mem.get('bii.settings.cashStores.csv')!;

        mem.clear(); // 換一台電腦
        const others = [['bii.settings.cargoSort.csv', 'a'], ['bii.settings.lastFiveDigit.csv', 'b'], ['bii.sfShipping.settings.json', '{}']] as const;
        others.forEach(([k, v]) => mem.set(k, v));
        saveCashStores(parseCashListFile(`\uFEFF${text}`).stores);
        expect(loadCashStores()).toEqual(FULL);
        expect([...mem]).toEqual([...others, ['bii.settings.cashStores.csv', original]]);
    });

    test('差異：新增／移出／改加稅只看現金店家，其他不同另外計數', () => {
        const current = [store('01'), store('1'), store('2'), store('3', {needTax: true}), store('4', {isCash: false}), store('5'), store('6', {isCash: false})];
        const incoming = [store('01'), store('2', {isCash: false, cashManual: true}), store('3'), store('4'), store('5', {name: '改名'}), store('7'), store('8', {isCash: false})];
        const diff = diffCashStores(current, incoming);
        expect(diff.added.map((s) => s.code)).toEqual(['4', '7']);
        expect(diff.removed.map((s) => s.code)).toEqual(['1', '2']);
        expect(diff.taxChanged.map((s) => [s.code, s.needTax])).toEqual([['3', false]]);
        expect(diff.records).toBe(3); // 5 改名、6 檔案沒有、8 只有檔案有
        expect(diffCashStores(FULL, parseCashListFile(textOf(FULL)).stores)).toEqual({added: [], removed: [], taxChanged: [], records: 0});
    });

    test('讀檔與比較都不會動到名單（取消就不變）；復原後和匯入前一樣', () => {
        saveCashStores(FULL);
        const before = [...mem];
        const old = loadCashStores();
        const {stores} = parseCashListFile(textOf([store('9001')]));
        diffCashStores(old, stores);
        expect([...mem]).toEqual(before);
        saveCashStores(stores);
        expect(loadCashStores()).toEqual([store('9001')]);
        saveCashStores(old);
        expect([...mem]).toEqual(before);
    });

    test('原本沒有名單，復原後也不留下空名單', () => {
        saveCashStores(FULL);
        saveCashStores([]);
        expect(mem.size).toBe(0);
    });

    test('選錯檔用白話提示，名單不受影響', async () => {
        saveCashStores(FULL);
        const before = [...mem];
        const fail = (text: string): string => {
            try {
                parseCashListFile(text);
                return '';
            } catch (e) {
                return (e as Error).message;
            }
        };
        const edit = (fn: (s: Record<string, unknown>) => void): string => {
            const obj = JSON.parse(textOf(FULL));
            fn(obj.stores[0]);
            return JSON.stringify(obj);
        };
        expect(fail(await (await deliveryBlob([[D24, 'A1', '1001', 1]])).text())).toContain('這是 Excel 檔');
        expect(fail(await (await billBlob([['1001', '現']])).text())).toContain('這是 Excel 檔');
        expect(fail(JSON.stringify(exportAllSettings()))).toContain('匯出全部設定');
        expect([fail(''), fail(' \n')].every((m) => m.includes('是空的'))).toBe(true);
        expect(fail(textOf(FULL).slice(0, -20))).toContain('壞掉或不完整');
        expect(fail('客戶代碼,客戶名稱\n1001,店')).toContain('不是名單檔');
        expect([fail('null'), fail('[]'), fail('{}')].every((m) => m.includes('不是名單檔'))).toBe(true);
        expect(fail(textOf(FULL).replace('"version": 1', '"version": 2'))).toContain('版本');
        expect(fail(textOf([]))).toContain('沒有任何現金店家');
        for (const bad of [
            edit((s) => { s.code = 12; }), edit((s) => { s.code = '1001'; }), edit((s) => { s.ask = 'x'; }),
            edit((s) => { delete s.isCash; }), textOf(FULL).replace('"stores"', '"other"'),
        ]) expect(fail(bad)).toContain('內容壞掉');
        expect([...mem]).toEqual(before);
    });
});

test('下載的 Excel：只有代號、名稱、要收金額三欄，金額＝畫面的應收，沒有「稅」字', async () => {
    const rows = await parse([[D24, 'A1', '1001', 209.5], [D24, 'A2', '1002', 1000], [D24, 'B1', '2001', 5]]);
    const r = buildCashDayReport(rows, K24, [{code: '1001', needTax: true}, ...cash('1002', '2001')]);
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(await (await writeCashReport(r)).arrayBuffer());
    const out: unknown[][] = [];
    wb.worksheets[0]!.eachRow((row) => {
        const cells = (row.values as unknown[]).slice(1);
        // 合併儲存格每格都會讀到同一個值，只留第一個
        out.push(cells.every((c) => c === cells[0]) ? [cells[0]] : cells);
    });
    expect(out).toEqual([
        ['現金店家 2026/12/24（四）'],
        ['客戶代號', '客戶名稱', '要收金額'],
        ['第1線（2 家）'],
        ['1001', '店1001', 221],
        ['1002', '店1002', 1000],
        ['第1線小計', '', 1221],
        ['第2線（1 家）'],
        ['2001', '店2001', 5],
        ['第2線小計', '', 5],
        ['總金額', '', 1226],
    ]);
    expect(wb.worksheets[0]!.columnCount).toBe(3);
    expect(out[3]![2]).toBe(r.lines[0]!.stores[0]!.total);
    expect([out[5]![2], out[8]![2], out[9]![2]]).toEqual([...r.lines.map((l) => l.subtotal.total), r.total.total]);
    expect(JSON.stringify(out)).not.toMatch(/稅|5%/);
    expect(buildCashFilename(K24)).toBe('現金店家_20261224.xlsx');
});

test('下載的 Excel 適合列印：A4 直式不縮放、欄寬跟著店名、線別標題不留在頁尾', async () => {
    const load = async (name: (i: number) => string, count: number) => {
        const rows = Array.from({length: count}, (_, i) => ({
            date: '2026-12-24', orderNo: `T${i}`, code: String(((i % 8) + 1) * 1000 + i), name: name(i), amount: 10000 + i,
        }));
        const stores = rows.map((r) => ({code: r.code, needTax: false}));
        const wb = new ExcelJS.Workbook();
        const buf = await (await writeCashReport(buildCashDayReport(rows, '2026-12-24', stores))).arrayBuffer();
        await wb.xlsx.load(buf);
        // ExcelJS 讀檔時不會帶回手動分頁，直接看檔案內容
        const xml = await (await JSZip.loadAsync(buf)).file('xl/worksheets/sheet1.xml')!.async('string');
        return {ws: wb.worksheets[0]!, breaks: [...xml.matchAll(/<brk id="(\d+)"/g)].map((m) => Number(m[1]))};
    };

    const {ws: short, breaks: noBreaks} = await load(() => '短店名', 2);
    expect(short.pageSetup).toMatchObject({paperSize: 9, orientation: 'portrait', scale: 100, printTitlesRow: '1:2'});
    expect(short.pageSetup.fitToPage).toBeFalsy();
    expect(noBreaks).toEqual([]);

    const {ws: long, breaks} = await load((i) => (i === 0 ? '很長的店名'.repeat(8) : '短店名'), 200);
    expect(long.getColumn(2).width!).toBeGreaterThan(short.getColumn(2).width!);
    expect([1, 2, 3].reduce((sum, c) => sum + long.getColumn(c).width! * 5.25, 0)).toBeLessThan(595 - 57);
    // 太長的店名換行，列高跟著變兩行
    expect(long.getCell('B4').alignment.wrapText).toBe(true);
    expect(long.getRow(4).height).toBe(long.getRow(5).height * 2);

    expect(breaks.length).toBeGreaterThan(0);
    const pages = [2, ...breaks].map((from, i) => [from + 1, breaks[i] ?? long.rowCount] as const);
    for (const [from, to] of pages) {
        let height = long.getRow(1).height + long.getRow(2).height;
        for (let r = from; r <= to; r++) height += long.getRow(r).height;
        expect(height).toBeLessThan(842 - 57);
        expect(String(long.getCell(to, 1).value)).not.toContain('家）');
        expect(String(long.getCell(from, 1).value)).not.toMatch(/小計|總金額/);
    }
});
