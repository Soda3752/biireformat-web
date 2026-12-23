/** 對帳 2.0 確認欄的按鈕與標籤文字：「只記住是哪一家」和「已經填進明細」要分得清楚。 */

import type {ReconcileEntry} from '@/domain/auto-reconcile-engine';

/** 確認客戶的按鈕：金額不符的只會記住是哪一家，不會回填。 */
export const okLabel = (x: Pick<ReconcileEntry, 'status'>): string =>
    (x.status === '金額不符' ? '✓ 是這家（金額還沒填）' : '✓ 正確');

/** 確認過的標籤；pending＝只記住是哪一家、金額還沒填進明細（用警示色）。 */
export function confirmedTag(x: Pick<ReconcileEntry, 'status' | 'special' | 'cash'>): { text: string; pending: boolean } {
    if (x.special) return {text: x.special, pending: false};
    if (x.cash === 'ok' || x.cash === 'warn') return {text: '現付', pending: false};
    return x.status === '金額不符'
        ? {text: '已確認是這家，金額還沒回填', pending: true}
        : {text: '✓ 已確認', pending: false};
}

/** 金額不符「照勾的期別回填」的按鈕；勾到已收過的期別會疊加，寫在按鈕上。 */
export const fillLabel = (pers: ReadonlyArray<string>, paidPers: ReadonlyArray<string>): string =>
    `✓ 回填 ${pers.join('+')}${paidPers.length ? `（${paidPers.join('、')} 已收過，會疊加）` : ''}`;
