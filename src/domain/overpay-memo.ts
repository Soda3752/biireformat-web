/**
 * 「前面期別多付、這期抵扣」的備註格式（對帳 2.0 回填時寫、重新上傳與自動催款時讀，兩邊共用）。
 * 例：成功林先生 11下 多付 688，12上 明細 817 只付 129 → 12上 備註「11下多付688抵扣」。
 */

/** 備註文字：pers＝多付的期別（由舊到新）。 */
export const creditMemo = (pers: ReadonlyArray<string>, amount: number): string => `${pers.join('、')}多付${amount}抵扣`;

const PER = '\\d{1,2}[上下]';
const CREDIT_RE = new RegExp(`^(${PER}(?:、${PER})*)多付\\s*([\\d,]+)\\s*元?\\s*抵扣$`);

/** 讀備註裡的抵扣（以「；」分段，整段符合才算）：抵了多少、由哪幾期的多付來抵；沒有就是 0。 */
export function parseCredit(memo: string | undefined): { amount: number; pers: string[] } {
    const out = {amount: 0, pers: [] as string[]};
    for (const part of (memo ?? '').split('；')) {
        const m = CREDIT_RE.exec(part.trim());
        if (!m) continue;
        out.amount += parseInt(m[2].replace(/,/g, ''), 10);
        out.pers.push(...m[1].split('、'));
    }
    return out;
}
