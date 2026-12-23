/**
 * 帳單頁「要下載哪些檔」：全部、單一線別、或單一種類（半月結／月結／現金）。
 * 整月檔的半月結、現金只含 16～月底，月結含整月；其他檔不輸出月結。
 */

import {filterBillByLines, isWholeMonthBill, toHalfBill, toMonthlyBill} from '@/domain/bill-range';
import {type BillFile, BillWriter} from '@/writers/bill-writer';

import type {Bill} from '@/domain/models/bill';

export type BillTarget =
    | {kind: 'all'}
    | {kind: 'half'}
    | {kind: 'monthly'}
    | {kind: 'cash'}
    | {kind: 'line'; line: string};

/** 日期校正（dateShiftDays）只作用在第8線的半月結與現金；其他線與月結不受影響。 */
export async function buildBillFiles(
    bill: Bill,
    orderList: ReadonlyArray<string>,
    dateShiftDays: number,
    target: BillTarget
): Promise<BillFile[]> {
    const scoped = target.kind === 'line' ? filterBillByLines(bill, [target.line]) : bill;
    const labelPrefix = target.kind === 'line' ? `${target.line}_` : '';
    const wants = (kind: 'half' | 'monthly' | 'cash') =>
        target.kind === 'all' || target.kind === 'line' || target.kind === kind;

    const files: BillFile[] = [];
    const halfWriter = new BillWriter(toHalfBill(scoped, dateShiftDays), orderList, dateShiftDays);

    if (wants('half')) files.push(...(await halfWriter.writeHalfMonth()));
    if (wants('monthly') && isWholeMonthBill(bill)) {
        const file = await new BillWriter(toMonthlyBill(scoped), orderList).writeFullMonth(`${labelPrefix}月結`);
        if (file) files.push(file);
    }
    if (wants('cash')) {
        const file = await halfWriter.writeCash(`${labelPrefix}現金`);
        if (file) files.push(file);
    }
    return files;
}

/** 多個檔包成 ZIP 時的檔名；全部輸出沿用原本的名稱。 */
export function getBillZipName(bill: Bill, target: BillTarget): string {
    const suffix = {all: '', half: '_半月結', monthly: '_月結', cash: '_現金', line: ''}[target.kind];
    const line = target.kind === 'line' ? `_${target.line}` : '';
    return `帳單_${bill.billDateInfo.month}月${suffix}${line}.zip`;
}
