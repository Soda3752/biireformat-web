/**
 * 讀到帳單時列出客戶排序裡沒有的新店家，使用者勾選的才加進排序；沒勾的記進「不加入順序」名單，下次不再列出
 * （帳單客戶、明細客戶兩份各自獨立）。
 * bun test tests/customer-order-auto-add.test.ts
 */
import {beforeEach, describe, expect, test} from 'bun:test';

const store = new Map<string, string>();
const events: Array<{type: string; detail: unknown}> = [];
Object.assign(globalThis, {
    localStorage: {
        getItem: (k: string) => store.get(k) ?? null,
        setItem: (k: string, v: string) => void store.set(k, String(v)),
        removeItem: (k: string) => void store.delete(k),
    },
    window: {dispatchEvent: (e: Event & {detail?: unknown}) => events.push({type: e.type, detail: e.detail})},
    CustomEvent: class extends Event {
        detail: unknown;
        constructor(type: string, init?: {detail?: unknown}) {
            super(type);
            this.detail = init?.detail;
        }
    },
});

const {
    addOrderSkip, appendNewCustomers, applyNewCustomers, applyNewCustomersFromBill, CUSTOMER_ORDER_CHANGED_EVENT, describeAddedCustomers,
    findNewCustomers, getCustomerOrderBill, getCustomerOrderOverview, getOrderSkip, invalidateCustomerOrderBill,
    invalidateCustomerOrderOverview, ORDER_SKIP_CHANGED_EVENT, removeOrderSkip, serializeCustomerOrderCsv,
} = await import('../src/domain/customer-order-loader');
const {localSettings} = await import('../src/infra/local-settings-store');

const ORDER = [
    {code: '1003', name: '甲店'},
    {code: '1001', name: '乙店'},
    {code: '2005', name: '丙店'},
    {code: '2001', name: '丁店'},
];

function seed(): void {
    localSettings.setCustomerOrderBill(serializeCustomerOrderCsv(ORDER));
    localSettings.setCustomerOrderOverview(serializeCustomerOrderCsv(ORDER));
    invalidateCustomerOrderBill();
    invalidateCustomerOrderOverview();
}

beforeEach(() => {
    store.clear();
    events.length = 0;
    invalidateCustomerOrderBill();
    invalidateCustomerOrderOverview();
});

describe('appendNewCustomers', () => {
    test('帳單客戶：新店家加在該線（代碼第一碼）最後，不是整份最後；既有順序與內容不變', () => {
        const r = appendNewCustomers('bill', ORDER, [
            {code: '2001', name: '丁店改名'},
            {code: '1009', name: '新店A'},
            {code: '3001', name: '新店B'},
        ]);
        expect(r.added).toEqual([{code: '1009', name: '新店A'}, {code: '3001', name: '新店B'}]);
        expect(r.entries).toEqual([ORDER[0], ORDER[1], {code: '1009', name: '新店A'}, ORDER[2], ORDER[3], {code: '3001', name: '新店B'}]);
    });

    test('帳單客戶：同線最後一家在後面的線之後也照樣插在同線最後（回報情境：2 線新店不排到 8 線後面）', () => {
        const bill = [
            {code: '2049', name: '柑竹鄉村'}, {code: '2035', name: '大口吐司'},
            {code: '3001', name: '三線店'}, {code: '8012', name: '味味佳'}, {code: '8039', name: '大口牛排'},
        ];
        const r = appendNewCustomers('bill', bill, [{code: '2066', name: '兒樂有理'}, {code: '2067', name: '學子早點'}]);
        expect(r.entries.map((e) => e.code)).toEqual(['2049', '2035', '2066', '2067', '3001', '8012', '8039']);
    });

    test('帳單客戶：該線還沒有人就放在下一個較大線別之前；比誰都大就放最後', () => {
        const bill = [{code: '1001', name: 'a'}, {code: '4001', name: 'b'}, {code: '2001', name: 'c'}];
        expect(appendNewCustomers('bill', bill, [{code: '3009', name: 'x'}]).entries.map((e) => e.code))
            .toEqual(['1001', '3009', '4001', '2001']);
        expect(appendNewCustomers('bill', bill, [{code: '9009', name: 'y'}]).entries.map((e) => e.code))
            .toEqual(['1001', '4001', '2001', '9009']);
    });

    test('帳單客戶：一次加多家（不同線、同線）照代碼順序依序插入，同線新店彼此照順序', () => {
        const r = appendNewCustomers('bill', ORDER, [
            {code: '1009', name: '新A'}, {code: '1010', name: '新B'}, {code: '2009', name: '新C'}, {code: '3001', name: '新D'},
        ]);
        expect(r.entries.map((e) => e.code)).toEqual(['1003', '1001', '1009', '1010', '2005', '2001', '2009', '3001']);
    });

    test('帳單客戶：可指定排在同線某家後面', () => {
        const r = appendNewCustomers('bill', ORDER, [{code: '2009', name: '新C', after: '2005'}]);
        expect(r.entries.map((e) => e.code)).toEqual(['1003', '1001', '2005', '2009', '2001']);
    });

    test('明細客戶：新店家加在該線最後，既有列相對順序不變', () => {
        const r = appendNewCustomers('overview', ORDER, [{code: '1009', name: '新店A'}, {code: '3001', name: '新店B'}]);
        expect(r.entries.map((e) => e.code)).toEqual(['1003', '1001', '1009', '2005', '2001', '3001']);
        expect(r.entries.filter((e) => ORDER.some((o) => o.code === e.code))).toEqual(ORDER);
    });

    test('同一次同一家只加一次；空代碼略過；代碼前後空白照比對', () => {
        const r = appendNewCustomers('bill', ORDER, [
            {code: '1009', name: '新店A'},
            {code: ' 1009 ', name: '新店A'},
            {code: '', name: '沒代碼'},
            {code: ' 1001', name: '乙店'},
        ]);
        expect(r.added).toEqual([{code: '1009', name: '新店A'}]);
        expect(r.entries).toHaveLength(ORDER.length + 1);
    });

    test('不改原陣列', () => {
        const copy = ORDER.map((e) => ({...e}));
        appendNewCustomers('overview', copy, [{code: '1009', name: '新店A'}]);
        expect(copy).toEqual(ORDER);
    });
});

test('appendNewCustomers 明細客戶可指定排在誰後面', () => {
    const r = appendNewCustomers('overview', ORDER, [{code: '1009', name: '新店A', after: '1003'}]);
    expect(r.entries.map((e) => e.code)).toEqual(['1003', '1009', '1001', '2005', '2001']);
});

const NEW_A = {code: '1009', name: '新店A'};
const NEW_B = {code: '3001', name: '新店B'};
const NEW_C = {code: '2009', name: '新店C'};
const BILL_CUSTOMERS = [...ORDER, NEW_B, NEW_A, NEW_C, {code: '', name: '沒代碼'}, {code: ' 1009 ', name: '新店A'}];

describe('findNewCustomers：列出排序裡沒有、也不在不加入順序名單的', () => {
    test('只列新店家、去重、照代碼排；讀到時不改排序', () => {
        seed();
        for (const v of ['bill', 'overview'] as const) {
            expect(findNewCustomers(v, BILL_CUSTOMERS)).toEqual([NEW_A, NEW_C, NEW_B]);
        }
        expect(getCustomerOrderBill()).toEqual(ORDER);
        expect(getCustomerOrderOverview()).toEqual(ORDER);
        expect(events).toEqual([]);
    });

    test('排序尚未建立或是空的：不列出、也不建立', () => {
        expect(findNewCustomers('bill', BILL_CUSTOMERS)).toEqual([]);
        expect(localSettings.hasCustomerOrderBill()).toBe(false);
        localSettings.setCustomerOrderOverview(serializeCustomerOrderCsv([]));
        invalidateCustomerOrderOverview();
        expect(findNewCustomers('overview', BILL_CUSTOMERS)).toEqual([]);
        expect(getCustomerOrderOverview()).toEqual([]);
    });
});

describe('applyNewCustomers：勾選的才加，沒勾的記住', () => {
    for (const v of ['bill', 'overview'] as const) {
        test(`${v}：勾選的加進排序、既有順序不變；沒勾的記進名單，下次不再列出`, () => {
            seed();
            const added = applyNewCustomers(v, [NEW_A], [NEW_B, NEW_C]);
            expect(added).toEqual([NEW_A]);
            const order = v === 'bill' ? getCustomerOrderBill() : getCustomerOrderOverview();
            expect(order.map((e) => e.code)).toEqual(
                ['1003', '1001', '1009', '2005', '2001']);
            expect(order.filter((e) => ORDER.some((o) => o.code === e.code))).toEqual(ORDER);
            expect(order.some((e) => e.code === NEW_B.code || e.code === NEW_C.code)).toBe(false);
            expect(getOrderSkip(v)).toEqual([NEW_B, NEW_C]);
            expect(findNewCustomers(v, BILL_CUSTOMERS)).toEqual([]);
            expect(events).toEqual([
                {type: CUSTOMER_ORDER_CHANGED_EVENT, detail: {variant: v}},
                {type: ORDER_SKIP_CHANGED_EVENT, detail: {variant: v}},
            ]);
        });

        test(`${v}：恢復後下次又會列出來`, () => {
            seed();
            applyNewCustomers(v, [], [NEW_B, NEW_C]);
            expect(findNewCustomers(v, BILL_CUSTOMERS)).toEqual([NEW_A]);
            removeOrderSkip(v, [NEW_B.code]);
            expect(getOrderSkip(v)).toEqual([NEW_C]);
            expect(findNewCustomers(v, BILL_CUSTOMERS)).toEqual([NEW_A, NEW_B]);
        });
    }

    test('兩份名單互不影響：帳單客戶不加的，明細客戶照樣列', () => {
        seed();
        applyNewCustomers('bill', [NEW_A], [NEW_B, NEW_C]);
        expect(getCustomerOrderOverview()).toEqual(ORDER);
        expect(getOrderSkip('overview')).toEqual([]);
        expect(findNewCustomers('overview', BILL_CUSTOMERS)).toEqual([NEW_A, NEW_C, NEW_B]);
    });

    test('一家都沒勾：排序不動、不通知設定頁重讀排序，全部記進名單', () => {
        seed();
        expect(applyNewCustomers('bill', [], [NEW_A, NEW_B])).toEqual([]);
        expect(getCustomerOrderBill()).toEqual(ORDER);
        expect(events).toEqual([{type: ORDER_SKIP_CHANGED_EVENT, detail: {variant: 'bill'}}]);
    });

    test('明細客戶可指定排在誰後面', () => {
        seed();
        applyNewCustomers('overview', [{...NEW_C, after: '2005'}], []);
        expect(getCustomerOrderOverview().map((e) => e.code)).toEqual(['1003', '1001', '2005', '2009', '2001']);
    });

    test('名單已有的不重複記；空代碼略過', () => {
        seed();
        addOrderSkip('bill', [NEW_B]);
        addOrderSkip('bill', [NEW_B, {code: ' ', name: 'x'}, NEW_C]);
        expect(getOrderSkip('bill')).toEqual([NEW_B, NEW_C]);
    });
});

describe('applyNewCustomersFromBill：帳單頁勾選的，帳單和明細都加', () => {
    const codes = (list: ReadonlyArray<{code: string}>) => list.map((e) => e.code);
    const setOverview = (list: Array<{code: string; name: string}>) => {
        localSettings.setCustomerOrderOverview(serializeCustomerOrderCsv(list));
        invalidateCustomerOrderOverview();
    };

    test('兩份都加在同一家後面，並各自通知設定頁', () => {
        seed();
        const r = applyNewCustomersFromBill([{...NEW_C, after: '2005'}], []);
        expect(r).toEqual({bill: [NEW_C], overview: [NEW_C]});
        for (const list of [getCustomerOrderBill(), getCustomerOrderOverview()]) {
            expect(codes(list)).toEqual(['1003', '1001', '2005', '2009', '2001']);
        }
        expect(events).toEqual([
            {type: CUSTOMER_ORDER_CHANGED_EVENT, detail: {variant: 'bill'}},
            {type: CUSTOMER_ORDER_CHANGED_EVENT, detail: {variant: 'overview'}},
        ]);
    });

    test('明細沒有那一家：明細放該線最後，帳單照選的位置', () => {
        seed();
        setOverview(ORDER.filter((e) => e.code !== '1003'));
        applyNewCustomersFromBill([{...NEW_A, after: '1003'}], []);
        expect(codes(getCustomerOrderBill())).toEqual(['1003', '1009', '1001', '2005', '2001']);
        expect(codes(getCustomerOrderOverview())).toEqual(['1001', '1009', '2005', '2001']);
    });

    test('明細已經有的不重複加、不移動，回報只算實際加的', () => {
        seed();
        const overview = [NEW_A, ...ORDER];
        setOverview(overview);
        const r = applyNewCustomersFromBill([{...NEW_A, after: '1001'}, NEW_B], []);
        expect(r).toEqual({bill: [NEW_A, NEW_B], overview: [NEW_B]});
        expect(getCustomerOrderOverview()).toEqual([...overview, NEW_B]);
    });

    test('在明細「不加入順序」名單裡的：加進明細並從名單移除，其他人留著', () => {
        seed();
        addOrderSkip('overview', [NEW_A, NEW_B]);
        applyNewCustomersFromBill([NEW_A], []);
        expect(codes(getCustomerOrderOverview())).toContain('1009');
        expect(getOrderSkip('overview')).toEqual([NEW_B]);
        expect(events.at(-1)).toEqual({type: ORDER_SKIP_CHANGED_EVENT, detail: {variant: 'overview'}});
    });

    test('明細排序尚未建立或是空的：只加帳單，不建立明細排序、不動名單', () => {
        seed();
        store.delete('bii.settings.customerOrder.overview.csv');
        invalidateCustomerOrderOverview();
        addOrderSkip('overview', [NEW_A]);
        expect(applyNewCustomersFromBill([NEW_A], [])).toEqual({bill: [NEW_A], overview: null});
        expect(localSettings.hasCustomerOrderOverview()).toBe(false);
        expect(getOrderSkip('overview')).toEqual([NEW_A]);
        setOverview([]);
        expect(applyNewCustomersFromBill([NEW_B], []).overview).toBeNull();
        expect(getCustomerOrderOverview()).toEqual([]);
    });

    test('沒勾的只記在帳單名單，明細排序和名單都不動', () => {
        seed();
        expect(applyNewCustomersFromBill([], [NEW_A, NEW_B])).toEqual({bill: [], overview: []});
        expect(getOrderSkip('bill')).toEqual([NEW_A, NEW_B]);
        expect(getOrderSkip('overview')).toEqual([]);
        expect(getCustomerOrderOverview()).toEqual(ORDER);
        expect(events).toEqual([{type: ORDER_SKIP_CHANGED_EVENT, detail: {variant: 'bill'}}]);
    });
});

test('describeAddedCustomers 太多就截斷', () => {
    const many = Array.from({length: 12}, (_, i) => ({code: String(5000 + i), name: `店${i}`}));
    expect(describeAddedCustomers(many.slice(0, 2))).toBe('5000 店0、5001 店1');
    expect(describeAddedCustomers(many)).toEndWith('等 12 家');
});
