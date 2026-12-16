/**
 * 客戶排序的位置規則（帳單客戶排序、明細客戶排序共用）：線別＝客戶代號第一碼，新客戶預設放該線最後。
 */

/** 線別號碼＝客戶代號第一碼。 */
export const lineOf = (code: string): number => {
    const n = parseInt(code.trim().charAt(0), 10);
    return Number.isNaN(n) ? 0 : n;
};

/**
 * 把客戶加進客戶排序：after＝排在這個代號後面（排序裡要有）；沒給或找不到就放該線（代號第一碼）最後，
 * 該線還沒有人就放在下一線第一位之前。已經在排序裡的不重複加。回傳新的排序（不改原陣列）。
 */
export function insertIntoOrder<T extends {code: string; name: string}>(
    entries: ReadonlyArray<T>,
    entry: T,
    after: string | null = null,
): T[] {
    const out = [...entries];
    if (out.some((e) => e.code === entry.code)) return out;
    const anchor = after === null ? -1 : out.findIndex((e) => e.code === after);
    if (anchor >= 0) {
        out.splice(anchor + 1, 0, entry);
        return out;
    }
    const line = lineOf(entry.code);
    let last = -1;
    out.forEach((e, i) => {
        if (lineOf(e.code) === line) last = i;
    });
    const next = out.findIndex((e) => lineOf(e.code) > line);
    out.splice(last >= 0 ? last + 1 : next >= 0 ? next : out.length, 0, entry);
    return out;
}
