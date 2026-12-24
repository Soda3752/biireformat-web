/**
 * 帳單頁補填代送費：只改那個商品的代送費，其他欄位與其他商品都不變。資料全是假的。
 * bun test tests/unset-delivery-fee.test.ts
 */
import {beforeEach, expect, test} from 'bun:test';

const store = new Map<string, string>();
globalThis.localStorage = {
    getItem: (k: string) => store.get(k) ?? null,
    setItem: (k: string, v: string) => void store.set(k, v),
    removeItem: (k: string) => void store.delete(k),
} as unknown as Storage;

const {localSettings} = await import('../src/infra/local-settings-store');
const {persistFee, readCargoRows} = await import('../src/tabs/unset-delivery-fee-dialog');

const HEADER = '貨品編號,貨品名稱,代送費,成本';

beforeEach(() => {
    store.clear();
    localSettings.setCargoSort(`${HEADER}\nT1,示範甲,3,11.5\nT2,示範乙,,22\n,"示範,丙",2,`);
});

test('補填清單裡的商品：成本都不變', async () => {
    await persistFee(await readCargoRows(), '示範乙', '4');
    expect(localSettings.getCargoSort()).toBe(`${HEADER}\nT1,示範甲,3,11.5\nT2,示範乙,4,22\n,"示範,丙",2,`);
});

test('補填清單外的新商品：加在最後，其他商品的成本都不變', async () => {
    await persistFee(await readCargoRows(), '示範丁', '5');
    expect(localSettings.getCargoSort()).toBe(`${HEADER}\nT1,示範甲,3,11.5\nT2,示範乙,,22\n,"示範,丙",2,\n,示範丁,5,`);
});

test('舊資料沒有成本欄也能補填', async () => {
    localSettings.setCargoSort('貨品編號,貨品名稱,代送費\nT1,示範甲,');
    await persistFee(await readCargoRows(), '示範甲', '0');
    expect(localSettings.getCargoSort()).toBe(`${HEADER}\nT1,示範甲,0,`);
});
