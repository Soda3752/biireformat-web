/**
 * 自動催款分頁的畫面狀態（各組收合／展開）。只存在記憶體，不寫入 localStorage：
 * 每次載入（含重新整理、重新匯入）一律全部收起。
 */

import type {DebtGroup} from './ledger';

/** 畫面上的分組：「超過2個月未付款」（重複列出）＋各欠款期數分組。 */
export type SectionKey = 'overdue' | DebtGroup;

/** true = 收起 */
export type Collapsed = Record<SectionKey, boolean>;

const all = (v: boolean): Collapsed => ({overdue: v, four: v, three: v, two: v, monthly_due: v, one: v});

/** 全部收起（預設）。 */
export const allCollapsed = (): Collapsed => all(true);

/** 全部展開（點「需要先確認」篩選時暫時用）。 */
export const allExpanded = (): Collapsed => all(false);
