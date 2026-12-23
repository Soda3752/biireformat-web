/**
 * 從一份帳單切出要輸出的範圍（日期／線別）。
 *
 * 整月檔（1 號～月底）要拆成「下半月」與「整月」兩份來輸出。拆的時候把範圍內的單依原順序重新組一次，
 * 結果等同上傳一份只含那些單的檔案（不會沾到上半月的舊價）。
 */

import {Bill} from './models/bill';
import {CustomerModel} from './models/customer-model';

const ONE_DAY_MS = 24 * 60 * 60 * 1000;
const SECOND_HALF_START_DAY = 16;
/** 日期校正只套用在這一線（客戶編號第一碼）。 */
const DATE_SHIFT_LINE_CODE = '8';

/** 這位客戶要不要套用日期校正：只有第8線要（月結另外處理，一律不校正）。 */
export function usesDateShift(customer: CustomerModel): boolean {
    return customer.code.startsWith(DATE_SHIFT_LINE_CODE);
}

/** 日期區間是否剛好是同一個月的 1 號～月底。 */
export function isWholeMonthBill(bill: Bill): boolean {
    const dates = bill.billDateInfo?.dates ?? [];
    if (dates.length === 0) return false;
    const first = dates[0];
    const last = dates[dates.length - 1];
    const lastDay = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
    return (
        first.getDate() === 1 &&
        last.getDate() === lastDay &&
        first.getMonth() === last.getMonth() &&
        first.getFullYear() === last.getFullYear()
    );
}

/** 半月／現金／代送費要用的日期：整月檔只取 16～月底，其他檔照檔案的日期區間。 */
export function getHalfDates(bill: Bill): Date[] {
    const dates = bill.billDateInfo.dates;
    return isWholeMonthBill(bill) ? dates.filter((d) => d.getDate() >= SECOND_HALF_START_DAY) : dates;
}

/** 日期校正：表頭日期往前（正數）或往後（負數）推幾天，就是要去原資料找的日期。 */
export function shiftDates(dates: ReadonlyArray<Date>, shiftDays: number): Date[] {
    return dates.map((d) => new Date(d.getTime() - shiftDays * ONE_DAY_MS));
}

/**
 * 半月／現金／代送費用的帳單。半月檔與其他區間原封不動；
 * 整月檔只留 16～月底的單；有日期校正時，第8線改留校正後要取用的日期（例如 +1 → 15～30 號），其他線不變。
 * 表頭日期都是 16～月底。各自的期間完全沒有單的客戶不列。
 */
export function toHalfBill(bill: Bill, shiftDays = 0): Bill {
    if (!isWholeMonthBill(bill)) return bill;
    const dates = getHalfDates(bill);
    const plain = toDateKeys(dates);
    const shifted = toDateKeys(shiftDates(dates, shiftDays));
    return rebuildBill(bill, dates, (c) => (usesDateShift(c) ? shifted : plain));
}

/** 月結用的帳單：只留月、日都落在區間內的單（夾在檔案裡的上個月的單不算）。 */
export function toMonthlyBill(bill: Bill): Bill {
    const dates = bill.billDateInfo.dates;
    const keep = toDateKeys(dates);
    return rebuildBill(bill, dates, () => keep);
}

/** 只留指定線別（「第1線」…）的客戶，日期與單都不動。 */
export function filterBillByLines(bill: Bill, lines: Iterable<string>): Bill {
    const wanted = new Set(lines);
    const out = new Bill();
    out.billDateInfo = bill.billDateInfo;
    for (const [line, customers] of bill.groupedCustomerByLine()) {
        if (wanted.has(line)) out.customerModels.push(...customers);
    }
    // 分組會把同線客戶聚在一起；還原成檔案裡的順序
    const position = new Map(bill.customerModels.map((c, i) => [c, i]));
    out.customerModels.sort((a, b) => position.get(a)! - position.get(b)!);
    return out;
}

const toDateKeys = (dates: ReadonlyArray<Date>): Set<string> =>
    new Set(dates.map((d) => `${d.getMonth() + 1}/${d.getDate()}`));

/** @param datesToKeep 這位客戶要留下哪幾天（月/日）的單。 */
function rebuildBill(
    bill: Bill,
    displayDates: Date[],
    datesToKeep: (customer: CustomerModel) => ReadonlySet<string>
): Bill {
    const out = new Bill();
    out.billDateInfo = {
        ...bill.billDateInfo,
        dates: displayDates,
        dateRange: displayDates.map((d) => d.getDate()),
    };
    for (const source of bill.customerModels) {
        const keep = datesToKeep(source);
        const orders = source.orders.filter((o) => keep.has(`${o.month}/${o.orderDate}`));
        if (orders.length === 0) continue;
        const customer = new CustomerModel(source.name, source.code);
        customer.productSetting = source.productSetting;
        customer.isMonthly = source.isMonthly;
        customer.isNeedTex = source.isNeedTex;
        customer.isCashUser = source.isCashUser;
        customer.uniformNumber = source.uniformNumber;
        customer.companyTitle = source.companyTitle;
        for (const order of orders) customer.appendOrderInfo(order);
        out.customerModels.push(customer);
    }
    return out;
}
