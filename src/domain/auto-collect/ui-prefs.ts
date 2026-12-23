/**
 * 自動催款分頁的畫面狀態（各組收合／展開）。只存在記憶體，不寫入 localStorage：
 * 每次載入（含重新整理、重新匯入）一律全部收起。
 * 總表與訊息區的開合各自獨立；已結清、超過 2 個月未付款（overdue）只出現在總表那一側。
 */

export type SectionKey = 'overdue' | 'four' | 'three' | 'two' | 'monthly_due' | 'one' | 'settled';
export type Side = 'table' | 'messages';

/** true = 收起 */
export type Collapsed = Record<SectionKey, boolean>;
export interface UiPrefs {
    version: 1;
    table: Collapsed;
    messages: Collapsed;
}

export const SECTION_KEYS: readonly SectionKey[] = ['overdue', 'four', 'three', 'two', 'monthly_due', 'one', 'settled'];

/** 全部收起。 */
export const defaultCollapsed = (): Collapsed => ({overdue: true, four: true, three: true, two: true, monthly_due: true, one: true, settled: true});

export const defaultUiPrefs = (): UiPrefs => ({version: 1, table: defaultCollapsed(), messages: defaultCollapsed()});

/** 全部展開的暫時版本（點「需確認」篩選時用），不改原物件。 */
export const expandAll = (p: UiPrefs): UiPrefs => ({
    ...p,
    table: Object.fromEntries(SECTION_KEYS.map((k) => [k, false])) as Collapsed,
    messages: Object.fromEntries(SECTION_KEYS.map((k) => [k, false])) as Collapsed,
});
