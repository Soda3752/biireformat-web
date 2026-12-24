/**
 * 完整備份：每個鍵原樣進檔案、只讀不寫、沒資料時各類為 0。資料全是假的。
 * bun test tests/full-backup.test.ts
 */
import {beforeEach, describe, expect, test} from 'bun:test';
import {readdirSync, readFileSync} from 'node:fs';
import {join} from 'node:path';

import {
    buildFullBackup, collectBackupData, fullBackupFilename, type ReadableStorage, summarizeBackup,
} from '../src/infra/full-backup';
import {parseSettingsExportPayload} from '../src/infra/local-settings-store';

/** 每一類各放一份；筆數刻意都不同於 0。 */
const SAMPLE: Record<string, string> = {
    'bii.auto-collect.history': '{"version":1,"months":{"2026-10":{"periods":{}},"2026-11":{"periods":{}}}}',
    'bii.auto-collect.marks': '{"version":1,"settled":[{"id":"a"}],"manual_debts":[{"id":"b"}],"monthly":{"x":true},"edits":{"y":{"text":"t"}}}',
    'bii.auto-collect.templates': '{"one":"您好\\n測試"}',
    'bii.auto-collect.reason-chips': '["現金","其他"]',
    'bii.reconcileV2.memory': '{"0001**2345*":{"code":"9001"}}',
    'bii.reconcileV2.missedIgnored': '["9001|10上"]',
    'bii.reconcileV2.multiPick': '{"d|1|k":[["9001",["10上"]]]}',
    'bii.reconcileV2.periodPick': '{"d|1|k":{"code":"9001","per":"10上"}}',
    'bii.reconcileV2.notThis': '["d|1|k"]',
    'bii.reconcileV2.autoLastFive': '[{"customerName":"測試甲店"}]',
    'bii.expense.months.v1': '{"2026-10":{}}',
    'bii.expense.shop.v1': '["測試項目"]',
    'bii.expense.revenue.v1': '{"f__1":{}}',
    'bii.expense.household.v1': '["舊資料"]',
    'bii.expense.shop.migrated.v1': '1',
    'bii.settings.cashStores.csv': '代號,名稱,現金\r\n9001,測試甲店,1\r\n9002,測試乙店,0\r\n',
    'bii.settings.lastFiveDigit.csv': '\ufeff客戶名稱,店家編號,線別,末五碼\r\n"測試,甲店",9001,9,12345\r\n',
    'bii.settings.cargoSort.csv': '貨品編號,貨品名稱,代送費,成本\nA1,"含\n換行",1,\nA2,乙,2,3\n',
    'bii.settings.dailyReportList.csv': '分類,貨品編號,貨品名稱,成本\n甲,A1,乙,\n',
    'bii.settings.customerOrder.bill.csv': '代碼,名稱\n9001,甲\n',
    'bii.settings.customerOrder.overview.csv': '代碼,名稱\n9001,甲\n',
    'bii.settings.customerOrderSkip.bill.csv': '代碼,名稱\n9001,甲\n',
    'bii.settings.customerOrderSkip.overview.csv': '代碼,名稱\n9001,甲\n',
    'bii.settings.defaultExcludedCustomers.csv': '編號,備註\n9001,甲\n',
    'bii.settings.customerOrder.csv': '舊版單一排序',
    'bii.sfShipping.settings.json': '{"senderName":"測試"}',
    'bii.sfShipping.favoriteReceivers.json': '[{"name":"測試"}]',
    'bii.invoice.v1': '{"total":"100"}',
    'bii.handfill.book.id-1': '{"id":"id-1","customers":[]}',
    'bii.handfill.book.id-2': '{ "id" : "id-2" }',
    'bii.handfill.activeId': 'id-1',
    'bii.sidebar.hidden': '[]',
    'bii.migration.costToCargo.done': '1',
    'bii.future.unknown': 'emoji 🍞 與引號 " \\ 與單獨代理 \ud83c 結尾',
    'cross-month-retail-codes': '["9001"]',
};

const store = new Map<string, string>();
/** 沒有 setItem／removeItem：備份若嘗試寫入會直接出錯 */
const storage: ReadableStorage = {
    get length() {
        return store.size;
    },
    key: (i) => [...store.keys()][i] ?? null,
    getItem: (k) => store.get(k) ?? null,
};

beforeEach(() => store.clear());

const seed = () => {
    for (const [k, v] of Object.entries(SAMPLE)) store.set(k, v);
};
const meta = {computerName: ' 測試機 ', appVersion: '9.9.9', now: new Date('2026-12-24T01:02:03Z')};

describe('完整備份內容', () => {
    test('每個鍵寫進檔案再讀回來，和瀏覽器裡一字不差；不相干的鍵不收', () => {
        seed();
        store.set('theme', 'dark');
        store.set('cost-column-revealed', '1');
        store.set('other-site', 'x');
        const before = [...store.entries()];
        const back = JSON.parse(JSON.stringify(buildFullBackup(collectBackupData(storage), meta), null, 2));
        expect(back.data).toEqual(SAMPLE);
        expect([...store.entries()]).toEqual(before);
    });

    test('另外記錄格式版本、匯出時間、網站版本、電腦名稱', () => {
        const {data, ...rest} = buildFullBackup(collectBackupData(storage), meta);
        expect(data).toEqual({});
        expect(rest).toEqual({
            type: 'bii.full-backup', formatVersion: 1, exportedAt: '2026-12-24T01:02:03.000Z', appVersion: '9.9.9', computerName: '測試機',
        });
    });

    test('瀏覽器擋住讀取時要失敗，不能產生空備份', () => {
        const blocked: ReadableStorage = {length: 1, key: () => 'bii.x', getItem: () => { throw new Error('blocked'); }};
        expect(() => collectBackupData(blocked)).toThrow('blocked');
    });

    test('誤把備份檔拿去「匯入全部設定」會被拒絕（否則會清掉現有設定）', () => {
        expect(() => parseSettingsExportPayload(buildFullBackup({}, meta))).toThrow('不支援的設定版本');
    });
});

describe('各類筆數', () => {
    test('沒有資料的電腦：每一類都列出且為 0', () => {
        const rows = summarizeBackup(collectBackupData(storage));
        expect(rows.length).toBe(28);
        expect(rows.every((r) => r.count === 0 && !r.unreadable)).toBe(true);
    });

    test('有資料時數得出來', () => {
        seed();
        const rows = summarizeBackup(collectBackupData(storage));
        expect(rows.filter((r) => r.count === 0 || r.unreadable)).toEqual([]);
        const n = (label: string) => rows.find((r) => r.label === label)?.count;
        expect(n('手填本')).toBe(2);
        expect(n('催款：各月明細')).toBe(2);
        expect(n('催款：結清、手動欠款、月結、改過的訊息')).toBe(4);
        expect(n('現金店家名單')).toBe(1);
        expect(n('帳單排序、代送費、成本')).toBe(2);
        expect(n('其他（畫面狀態、舊版資料）')).toBe(7);
    });

    test('壞掉的資料標成讀不懂，內容照樣備份', () => {
        store.set('bii.reconcileV2.memory', '{壞掉');
        const data = collectBackupData(storage);
        expect(summarizeBackup(data).find((r) => r.label === '對帳：帳號對客戶的記憶')).toMatchObject({count: 0, unreadable: true});
        expect(data['bii.reconcileV2.memory']).toBe('{壞掉');
    });
});

test('檔名去掉不能用的字元', () => {
    expect(fullBackupFilename(' 辦公室/桌機 1 ', new Date(2026, 11, 24, 9, 5))).toBe('bii-full-backup-辦公室_桌機_1-2026-12-24-0905.json');
});

test('程式裡用到的 bii 儲存鍵，測試資料都有放到', () => {
    const src = join(import.meta.dir, '../src');
    const found = new Set<string>();
    for (const f of readdirSync(src, {recursive: true}) as string[]) {
        if (!f.endsWith('.ts') || f.endsWith('full-backup.ts')) continue;
        for (const m of readFileSync(join(src, f), 'utf8').matchAll(/KEY\w*\s*=\s*'(bii\.[^']+)'|\bSTORE\s*=\s*'(bii\.[^']+)'|^\s+\w+: '(bii\.settings\.[^']+)'/gm)) {
            found.add((m[1] ?? m[2] ?? m[3])!);
        }
    }
    expect(found.size).toBeGreaterThan(25);
    const covered = (k: string) => k in SAMPLE || (k.endsWith('.') && Object.keys(SAMPLE).some((s) => s.startsWith(k)));
    expect([...found].filter((k) => !covered(k))).toEqual([]);
});
