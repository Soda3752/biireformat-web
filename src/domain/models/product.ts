/**
 * 對應桌面版 `models/Product.kt`。
 * 一個商品（品名 + 單價），底下持有多筆 (day, count) 訂單。
 *
 * 同品名中途換單價時仍是同一個 Product（代送費、數量統計都以品名合併），
 * 但每筆訂單記著自己的單價：金額一律用實際單價算，請款單用 splitByPrice 拆成一價一列。
 */

import type {OrderInfo} from './order-info';

export interface ProductOrder {
  day: number;
    /** 訂單對應的月份。跨月日期區間時用於精準配對。 */
    month: number;
  count: number;
    /** 這筆的實際單價；沒給就用商品的單價。 */
    price?: number;
}

export class Product {
  readonly name: string;
  readonly price: number;
  readonly orderList: ProductOrder[] = [];

  constructor(name: string, price: number) {
    this.name = name;
    this.price = price;
  }

  appendOrderInfo(info: OrderInfo): void {
      this.orderList.push({day: info.orderDate, month: info.month, count: info.productCount, price: info.productPrice});
  }

  /** 這筆訂單的實際單價。 */
  priceOf(order: ProductOrder): number {
    return order.price ?? this.price;
  }

  /** 依單價拆開，順序為各單價首次出現的順序；只有一種單價時就是自己。 */
  splitByPrice(): Product[] {
    const byPrice = new Map<number, Product>();
    for (const order of this.orderList) {
      const price = this.priceOf(order);
      let part = byPrice.get(price);
      if (!part) byPrice.set(price, (part = new Product(this.name, price)));
      part.orderList.push(order);
    }
    return byPrice.size > 1 ? [...byPrice.values()] : [this];
  }

  /** 某一天的數量（同一天有多筆會加總）；當天沒有訂單回傳 null。沒給 month 就只比對 day。 */
  getDayCount(day: number, month?: number): number | null {
    const orders = this.orderList.filter((o) => o.day === day && (month === undefined || o.month === month));
    return orders.length === 0 ? null : orders.reduce((sum, o) => sum + o.count, 0);
  }

  getTotalCount(): number {
    let sum = 0;
    for (const o of this.orderList) sum += o.count;
    return sum;
  }

  /**
   * 在指定日期範圍內的數量加總。
   * 為維持其他寫入器（overview/delivery-fee/daily-count）的呼叫，僅以 day 比對，不檢查 month。
   * 帳單分頁的跨月/校正情境改走 getCountForDates。
   */
  getDateRangeCount(dateRange: ReadonlyArray<number>): number {
    let sum = 0;
    for (const day of dateRange) sum += this.getDayCount(day) ?? 0;
    return sum;
  }

  /**
   * 在指定日期範圍內的金額加總（數量 × 單價）。
   * 對齊桌面版同名 helper：同單價先加總數量，再乘單價。
   */
  getDateRangePrice(dateRange: ReadonlyArray<number>): number {
    return this.sumByPrice((p) => p.getDateRangeCount(dateRange));
  }

    /** 以「(月, 日)」配對加總數量；用於跨月或日期校正情境。 */
    getCountForDates(slots: ReadonlyArray<{ month: number; day: number }>): number {
        let sum = 0;
        for (const slot of slots) sum += this.getDayCount(slot.day, slot.month) ?? 0;
        return sum;
    }

    getPriceForDates(slots: ReadonlyArray<{ month: number; day: number }>): number {
        return this.sumByPrice((p) => p.getCountForDates(slots));
    }

  getTotalPrice(): number {
    return this.sumByPrice((p) => p.getTotalCount());
  }

  private sumByPrice(countOf: (part: Product) => number): number {
    return this.splitByPrice().reduce((sum, part) => sum + countOf(part) * part.price, 0);
  }
}
