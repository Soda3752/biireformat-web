/**
 * 對應桌面版 `deliverFee/DeliveryFeeWriter.kt`。
 *
 * 結構：單一 .xlsx，單一 sheet「代送費」。
 *  1) 排除客戶 EXCLUDE_LIST = ['7001']
 *  2) 欄寬：第 1 欄寬欄、中段窄欄、最右 3 欄寬欄
 *  3) 每位客戶輸出：
 *      - createSingleLineCustInfo（單行客戶資訊）
 *      - createDateRangeRow（日期表頭）
 *      - 商品列：依 SortingList 排序，計算 deliveryFee × count
 *      - 客戶代送費總計列（紅字無，純黑框）
 *      - 空白列分隔
 *  4) 結尾總統計表：標題行（合併 4 欄）+ 每店家行（合併 4 欄）+ 總計行（合併 4 欄）
 *
 * 數量／合計／客戶總計／總統計表都寫成 Excel 公式（附快取結果），
 * 使用者改了某天的數量後會自動重算：
 *   數量 = SUM(該列日期欄)（有跨月訂單時再 + 跨月的量）、合計 = 數量 × 單價、
 *   客戶總計 = ROUND(SUM(該客戶合計欄), 0)、
 *   總統計表每店家 = 參照該客戶總計格、總計 = SUM(各店家)。
 *
 * 列印設定：A4、橫向、fitToPage、fitWidth=1
 * 檔名：`${month}月_(上半|下半)_代送費.xlsx`（dateRange 含 18 → 下半）
 */

import ExcelJS from 'exceljs';

import {
  PAPER_A4,
  buildStyle,
  createWorkbook,
  mergeRange,
  setColumnWidthPoi,
  setRowHeightPoi,
  setupPrintSetting,
  workbookToBlob,
  writeMixedRow,
  type StyledCell,
} from '@/infra/excel-service';

import {
  CENTER_LINE_WIDTH_POI,
  FIRST_LINE_WIDTH_POI,
  FONT_SIZE_POI,
  RIGHT_LINE_WIDTH_POI,
  ROW_HEIGHT_POI,
  createDateRangeRow,
  createSingleLineCustInfo,
} from './sheet-extension';

import { poiFontSize, KAI_FONT } from '@/infra/excel-service';

import type { Bill } from '@/domain/models/bill';
import type { CustomerModel } from '@/domain/models/customer-model';
import { getDeliveryFee, getItemIndex } from '@/domain/sorting-list';

const FILE_END_FIX = '.xlsx';
const EXCLUDE_LIST: ReadonlyArray<string> = ['7001'];

/** 要算代送費的客戶（排除 EXCLUDE_LIST）。 */
export function getDeliveryCustomers(bill: Bill): CustomerModel[] {
  return bill.customerModels.filter((c) => !EXCLUDE_LIST.includes(c.code));
}

export interface DeliveryFeeFile {
  filename: string;
  blob: Blob;
}

export class DeliveryFeeWriter {
  /** 對應桌面版 `halfMonthMaxRowSize`：日期欄數 + 3（數量/單價/合計） */
  private readonly halfMonthMaxRow: number;

  constructor(private readonly bill: Bill) {
    this.halfMonthMaxRow = bill.billDateInfo.dateRange.length + 3;
  }

  async write(): Promise<DeliveryFeeFile> {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('代送費');

    setupPrintSetting(ws, {
      paperSize: PAPER_A4,
      landscape: true,
      fitToPage: true,
      fitWidth: 1,
      fitHeight: 0,
    });

    this.setupColumns(ws);

    // 輸出每位客戶（排除 EXCLUDE_LIST）
    const customers = getDeliveryCustomers(this.bill);
    const totalAddrs: string[] = [];
    for (const customer of customers) {
      totalAddrs.push(this.writeCustomer(ws, customer));
      ws.addRow([]); // 客戶分隔
    }

    // 結尾總統計表
    this.writeTotalStatistics(ws, customers, totalAddrs);

    return {
      filename: this.getFilename(),
      blob: await workbookToBlob(wb),
    };
  }

  /* ------------------------------------------------------------
     欄寬：第 1 欄寬、中段窄、最右 3 欄寬
     ------------------------------------------------------------ */
  private setupColumns(ws: ExcelJS.Worksheet): void {
    const max = this.halfMonthMaxRow;
    setColumnWidthPoi(ws, 1, FIRST_LINE_WIDTH_POI);
    for (let i = 2; i < max - 1; i++) {
      setColumnWidthPoi(ws, i, CENTER_LINE_WIDTH_POI);
    }
    for (let i = max - 1; i <= max + 1; i++) {
      setColumnWidthPoi(ws, i, RIGHT_LINE_WIDTH_POI);
    }
  }

  /* ------------------------------------------------------------
     單客戶區塊
     ------------------------------------------------------------ */
  /** 回傳該客戶「總計」金額儲存格位址，供總統計表參照。 */
  private writeCustomer(ws: ExcelJS.Worksheet, customer: CustomerModel): string {
    createSingleLineCustInfo(
      ws,
      customer,
      this.bill.billDateInfo.year,
      this.bill.billDateInfo.month,
      this.halfMonthMaxRow
    );
    createDateRangeRow(ws, this.bill.billDateInfo.dateRange);
    const productRows = this.writeProductRows(ws, customer);
    return this.writeCustomerTotalRow(ws, customer, productRows);
  }

  /**
   * 商品列：依 SortingList 排序，每列輸出代送費明細。
   * 數量 = SUM(日期欄)、合計 = 數量 × 單價，皆為公式。
   * 回傳商品列的起訖列號（無商品時 null）。
   */
  private writeProductRows(
    ws: ExcelJS.Worksheet,
    customer: CustomerModel
  ): { firstRow: number; lastRow: number } | null {
    const cellStyle = buildStyle({
      font: { name: KAI_FONT, size: poiFontSize(FONT_SIZE_POI) },
      border: true,
      align: 'center',
    });

    const dateRange = this.bill.billDateInfo.dateRange;
    const sorted = [...customer.productList].sort(
      (a, b) => getItemIndex(a.name) - getItemIndex(b.name)
    );

    const qtyCol = dateRange.length + 2;
    const priceCol = qtyCol + 1;
    const totalCol = qtyCol + 2;
    let firstRow = 0;
    let lastRow = 0;

    for (const product of sorted) {
      const deliveryFee = getDeliveryFee(product.name) ?? 0;
      const totalCount = product.getTotalCount();
      const totalPrice = totalCount * deliveryFee;

      const cells: StyledCell[] = [[product.name, cellStyle]];
      for (const day of dateRange) {
        const order = product.orderList.find((o) => o.day === day);
        cells.push([order ? order.count : '', cellStyle]);
      }
      cells.push([totalCount, cellStyle], [deliveryFee, cellStyle], [totalPrice, cellStyle]);

      const row = writeMixedRow(ws, cells, cellStyle);
      setRowHeightPoi(row, ROW_HEIGHT_POI);

      const firstDay = row.getCell(2).address;
      const lastDay = row.getCell(qtyCol - 1).address;
      // 跨月訂單（如上個月 11/30 的量）不在本期任何日期格，但原本就算進數量：
      // 以常數補在公式後（=SUM(...)+20），金額不變，改日期格仍會自動重算。
      const shownSum = cells
        .slice(1, 1 + dateRange.length)
        .reduce((sum, [v]) => sum + (typeof v === 'number' ? v : 0), 0);
      const offset = totalCount - shownSum;
      const offsetText = offset === 0 ? '' : offset > 0 ? `+${offset}` : `${offset}`;
      row.getCell(qtyCol).value = {
        formula: `SUM(${firstDay}:${lastDay})${offsetText}`,
        result: totalCount,
      };
      row.getCell(totalCol).value = {
        formula: `${row.getCell(qtyCol).address}*${row.getCell(priceCol).address}`,
        result: totalPrice,
      };

      if (firstRow === 0) firstRow = row.number;
      lastRow = row.number;
    }
    return firstRow > 0 ? { firstRow, lastRow } : null;
  }

  /**
   * 客戶代送費總計列：右側兩格「總計 / 金額」，前面留 (max - 1) 個空白。
   * 對應 `createDeliveryFeeTotalRow`。
   * 金額 = ROUND(SUM(該客戶合計欄), 0)（與原本 Math.round 一致）；回傳金額格位址。
   */
  private writeCustomerTotalRow(
    ws: ExcelJS.Worksheet,
    customer: CustomerModel,
    productRows: { firstRow: number; lastRow: number } | null
  ): string {
    const borderStyle = buildStyle({
      font: { name: KAI_FONT, size: poiFontSize(FONT_SIZE_POI) },
      border: true,
      align: 'center',
    });

    const total = Math.round(
      customer.productList.reduce((sum, p) => {
        const fee = getDeliveryFee(p.name) ?? 0;
        return sum + p.getTotalCount() * fee;
      }, 0)
    );

    const cells: StyledCell[] = [];
    for (let i = 0; i < this.halfMonthMaxRow - 1; i++) {
      cells.push(['', borderStyle]);
    }
    cells.push(['總計', borderStyle], [total, borderStyle]);

    const row = writeMixedRow(ws, cells, borderStyle);
    setRowHeightPoi(row, ROW_HEIGHT_POI);

    const totalCell = row.getCell(this.halfMonthMaxRow + 1);
    if (productRows) {
      const col = totalCell.address.replace(/\d+$/, '');
      totalCell.value = {
        formula: `ROUND(SUM(${col}${productRows.firstRow}:${col}${productRows.lastRow}),0)`,
        result: total,
      };
    }
    return totalCell.address;
  }

  /* ------------------------------------------------------------
     總統計表（每店家逐列 + 總計，最右 4 欄合併儲存格）
     ------------------------------------------------------------ */
  private writeTotalStatistics(
    ws: ExcelJS.Worksheet,
    customers: ReadonlyArray<CustomerModel>,
    totalAddrs: ReadonlyArray<string>
  ): void {
    const borderStyle = buildStyle({
      font: { name: KAI_FONT, size: poiFontSize(FONT_SIZE_POI) },
      border: true,
      align: 'center',
    });
    const emptyStyle = buildStyle({
      font: { name: KAI_FONT, size: poiFontSize(FONT_SIZE_POI) },
    });

    const max = this.halfMonthMaxRow;
    // 桌面版的合併範圍：col (max - 4) .. (max - 1)（POI 0-indexed）
    // → ExcelJS 1-indexed: col (max - 3) .. max
    const mergeStartCol = max - 3;
    const mergeEndCol = max;
    // 標題、店家、總計三類列的「右側 4 欄」前面要留多少空白：
    // 桌面版：repeat(halfMonthMaxRowSize - 4) cell("", emptyStyle)
    const leftPadCount = max - 4;

    // 標題行：「代送費」
    this.writeStatisticsRow(ws, '代送費', '', leftPadCount, borderStyle, emptyStyle, true);
    {
      const rowIndex = ws.lastRow!.number;
      mergeRange(ws, rowIndex, mergeStartCol, rowIndex, mergeEndCol);
    }

    // 每店家逐列
    const customerTotals = customers.map((c) => ({
      name: c.name,
      total: Math.round(
        c.productList.reduce((sum, p) => {
          const fee = getDeliveryFee(p.name) ?? 0;
          return sum + p.getTotalCount() * fee;
        }, 0)
      ),
    }));

    const valueCol = max + 1;
    let firstStoreRow = 0;
    let lastStoreRow = 0;
    customerTotals.forEach(({ name, total }, i) => {
      this.writeStatisticsRow(ws, name, total, leftPadCount, borderStyle, emptyStyle, false);
      const rowIndex = ws.lastRow!.number;
      mergeRange(ws, rowIndex, mergeStartCol, rowIndex, mergeEndCol);
      // 參照該客戶區塊的總計格，改了區塊內數量會一路連動
      ws.getRow(rowIndex).getCell(valueCol).value = { formula: totalAddrs[i]!, result: total };
      if (firstStoreRow === 0) firstStoreRow = rowIndex;
      lastStoreRow = rowIndex;
    });

    // 總計行
    const grandTotal = customerTotals.reduce((sum, it) => sum + it.total, 0);
    this.writeStatisticsRow(ws, '總計', grandTotal, leftPadCount, borderStyle, emptyStyle, false);
    {
      const rowIndex = ws.lastRow!.number;
      mergeRange(ws, rowIndex, mergeStartCol, rowIndex, mergeEndCol);
      if (firstStoreRow > 0) {
        const cell = ws.getRow(rowIndex).getCell(valueCol);
        const col = cell.address.replace(/\d+$/, '');
        cell.value = { formula: `SUM(${col}${firstStoreRow}:${col}${lastStoreRow})`, result: grandTotal };
      }
    }
  }

  /**
   * 共用列輸出：左側 leftPadCount 個空白（emptyStyle）+
   * 標籤 cell（borderStyle）+ 3 個空白 cell（borderStyle）+
   * 數值 cell（borderStyle）。
   *
   * 標題行 `isHeader=true` 時數值欄輸出空字串（與桌面版一致）。
   */
  private writeStatisticsRow(
    ws: ExcelJS.Worksheet,
    label: string,
    value: number | string,
    leftPadCount: number,
    borderStyle: Partial<ExcelJS.Style>,
    emptyStyle: Partial<ExcelJS.Style>,
    isHeader: boolean
  ): void {
    const cells: StyledCell[] = [];
    for (let i = 0; i < leftPadCount; i++) cells.push(['', emptyStyle]);
    cells.push([label, borderStyle]);
    for (let i = 0; i < 3; i++) cells.push(['', borderStyle]);
    cells.push([isHeader ? '' : value, borderStyle]);

    const row = writeMixedRow(ws, cells);
    setRowHeightPoi(row, ROW_HEIGHT_POI);
  }

  /* ------------------------------------------------------------
     檔名
     ------------------------------------------------------------ */
  private getFilename(): string {
    const half = this.bill.billDateInfo.dateRange.includes(18) ? '下半' : '上半';
    return `${this.bill.billDateInfo.month}月_${half}_代送費${FILE_END_FIX}`;
  }
}
