/**
 * 「現金店家統計」吃的兩種檔：
 *  - 出貨單：一列一筆貨品，依表頭名稱找欄位（不寫死欄號）
 *  - 對帳單：只看每家店的代號、名稱與「傳真電話」那格的現／稅
 *
 * 金額會拿去收錢，所以出貨單有任何一列看不懂就整份擋下並說明是哪一列，不會默默略過。
 */

import ExcelJS from 'exceljs';

import type {BillStore} from '@/domain/cash-store-list';
import type {DeliveryRow} from '@/domain/cash-stores';
import {ExcelRowType} from '@/domain/excel-row-data';
import {CustomerModel} from '@/domain/models/customer-model';
import {readCellAsText} from '@/infra/excel-codec';
import {parseBillFile} from '@/readers/bill-reader';

const COLUMNS = {
    date: '銷貨日期',
    orderNo: '銷貨單號',
    code: '客戶代號',
    name: '客戶名稱',
    amount: '未稅金額',
} as const;
type ColumnKey = keyof typeof COLUMNS;
const COLUMN_KEYS = Object.keys(COLUMNS) as ColumnKey[];

/** 表頭上方可能有標題列，往下找幾列。 */
const HEADER_SEARCH_ROWS = 20;

const CANNOT_OPEN = '這個檔案打不開，請確認是 .xlsx 格式的 Excel（舊的 .xls 請先用 Excel 另存成 .xlsx）';

export async function parseDeliveryFile(source: File | Blob | ArrayBuffer): Promise<DeliveryRow[]> {
    const buf = source instanceof ArrayBuffer ? source : await source.arrayBuffer();
    const wb = new ExcelJS.Workbook();
    try {
        await wb.xlsx.load(buf);
    } catch (err) {
        console.error(err);
        throw new Error(CANNOT_OPEN);
    }

    const sheets = wb.worksheets.flatMap((ws) => {
        const header = findHeader(ws);
        return header ? [{ws, ...header}] : [];
    });
    if (sheets.length === 0) throw new Error(describeWrongFile(wb));
    if (sheets.length > 1) {
        throw new Error(`這個檔案裡有 ${sheets.length} 張出貨單工作表，請分開存成不同檔案再上傳`);
    }

    const rows = readRows(sheets[0]);
    if (rows.length === 0) throw new Error('這份出貨單只有表頭，沒有任何出貨資料');
    return rows;
}

function readRows({ws, headerRow, cols}: {ws: ExcelJS.Worksheet; headerRow: number; cols: Record<ColumnKey, number>}): DeliveryRow[] {
    const rows: DeliveryRow[] = [];
    const problems: string[] = [];
    ws.eachRow({includeEmpty: false}, (row, rowNumber) => {
        if (rowNumber <= headerRow) return;
        const text = (key: ColumnKey): string => readCellAsText(row.getCell(cols[key]).value).trim();
        const [orderNo, code, name] = [text('orderNo'), text('code'), text('name')];
        const date = parseDateKey(row.getCell(cols.date).value);
        // 沒有日期、單號、客戶的是空白列或合計列
        if (!date && !orderNo && !code && !name) return;

        const amount = parseAmount(text('amount'));
        const missing = [
            !date && COLUMNS.date,
            !orderNo && COLUMNS.orderNo,
            !code && COLUMNS.code,
            amount === null && COLUMNS.amount,
        ].filter(Boolean);
        if (!date || amount === null || missing.length > 0) {
            problems.push(`第 ${rowNumber} 列的${missing.join('、')}`);
            return;
        }
        rows.push({date, orderNo, code, name, amount});
    });
    if (problems.length > 0) {
        const more = problems.length > 3 ? `等 ${problems.length} 列` : '';
        throw new Error(`${problems.slice(0, 3).join('；')}${more}是空白或看不懂，怕算錯所以先不算。請修正後再上傳`);
    }
    return rows;
}

function findHeader(ws: ExcelJS.Worksheet): {headerRow: number; cols: Record<ColumnKey, number>} | null {
    for (let r = 1; r <= Math.min(ws.rowCount, HEADER_SEARCH_ROWS); r++) {
        const at = new Map<string, number>();
        ws.getRow(r).eachCell((cell, col) => {
            const label = readCellAsText(cell.value).replace(/\s/g, '');
            if (!at.has(label)) at.set(label, col);
        });
        if (COLUMN_KEYS.every((k) => at.has(COLUMNS[k]))) {
            const cols = Object.fromEntries(COLUMN_KEYS.map((k) => [k, at.get(COLUMNS[k])!])) as Record<ColumnKey, number>;
            return {headerRow: r, cols};
        }
    }
    return null;
}

function describeWrongFile(wb: ExcelJS.Workbook): string {
    const labels = new Set<string>();
    for (const ws of wb.worksheets) {
        for (let r = 1; r <= Math.min(ws.rowCount, HEADER_SEARCH_ROWS); r++) {
            ws.getRow(r).eachCell((cell) => labels.add(readCellAsText(cell.value).replace(/\s/g, '')));
        }
    }
    if (labels.has('傳真電話')) return '這份看起來是對帳單，不是出貨單。對帳單請放到上面的「現金店家名單」';
    const missing = COLUMN_KEYS.map((k) => COLUMNS[k]).filter((label) => !labels.has(label));
    if (missing.length === 0 || missing.length === COLUMN_KEYS.length) {
        return `這份看起來不是出貨單，表頭要有：${Object.values(COLUMNS).join('、')}`;
    }
    return `這份出貨單少了這些欄位：${missing.join('、')}`;
}

function parseDateKey(value: ExcelJS.CellValue): string | null {
    // ExcelJS 的日期格是 UTC 午夜，toISOString 不會跨日
    const text = readCellAsText(value).trim();
    const m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?!\d)/.exec(text);
    if (!m) return null;
    const [y, mo, d] = [Number(m[1]), Number(m[2]), Number(m[3])];
    const date = new Date(y, mo - 1, d);
    if (date.getMonth() !== mo - 1 || date.getDate() !== d) return null;
    return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
}

function parseAmount(text: string): number | null {
    const s = text.replace(/,/g, '');
    if (!s) return null;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
}

/** 讀對帳單上每家店的現／稅；同一家出現多次時，有一次寫到就算。 */
export async function parseBillStores(source: File | Blob | ArrayBuffer): Promise<BillStore[]> {
    const models: CustomerModel[] = [];
    try {
        await parseBillFile(source, ({type, values}) => {
            if (type === ExcelRowType.CustomerData) models.push(CustomerModel.newInstanceWithRowData(values));
            else if (type === ExcelRowType.CustomerSetting) models.at(-1)?.setUpConfig(values);
        });
    } catch (err) {
        console.error(err);
        throw new Error(CANNOT_OPEN);
    }

    const stores = new Map<string, BillStore>();
    for (const m of models) {
        const code = (m.code ?? '').trim();
        // 客戶編號空白時，讀到的會是下一格的標籤文字
        if (!/^[0-9A-Za-z]/.test(code)) continue;
        const old = stores.get(code);
        stores.set(code, {
            code,
            name: (m.name ?? '').trim(),
            isCash: m.isCashUser || (old?.isCash ?? false),
            needTax: m.isNeedTex || (old?.needTax ?? false),
        });
    }
    if (stores.size === 0) {
        throw new Error('這份檔案裡找不到店家資料，請上傳「帳單」頁用的那種對帳單');
    }
    return [...stores.values()];
}
