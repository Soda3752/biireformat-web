/**
 * 「對帳催款」分頁：一個選單項目、兩邊畫面（對帳／催款）的網址與隱藏紀錄對應。
 * 純邏輯，不碰 DOM 與 localStorage。
 */

export const BANK_COLLECT_TAB_ID = 'bank-v2';

export type BankCollectView = 'bank' | 'collect';

/** tabId＝合併前各自的分頁 id（選單隱藏紀錄仍用這兩個，格式不變）。 */
export const BANK_COLLECT_VIEWS: ReadonlyArray<{view: BankCollectView; label: string; hash: string; tabId: string}> = [
    {view: 'bank', label: '對帳', hash: '#bank-v2', tabId: 'bank-v2'},
    {view: 'collect', label: '催款', hash: '#auto-collect', tabId: 'auto-collect'},
];

/** 網址屬於哪一邊；不是這個分頁的網址回 null。 */
export const viewOfHash = (hash: string): BankCollectView | null =>
    BANK_COLLECT_VIEWS.find((v) => v.hash === hash)?.view ?? null;

export const hashOfView = (view: BankCollectView): string =>
    BANK_COLLECT_VIEWS.find((v) => v.view === view)!.hash;

/** 選單隱藏紀錄裡，這個分頁對應的 id：合併後的分頁對應兩個舊 id，其他就是自己。 */
export const hiddenRecordIds = (tabId: string): string[] =>
    tabId === BANK_COLLECT_TAB_ID ? BANK_COLLECT_VIEWS.map((v) => v.tabId) : [tabId];

/** 對應的 id 全部都被隱藏才算隱藏（只藏過其中一個舊項目時，合併後照常顯示）。 */
export const isHiddenByRecord = (tabId: string, record: ReadonlySet<string>): boolean =>
    hiddenRecordIds(tabId).every((id) => record.has(id));
