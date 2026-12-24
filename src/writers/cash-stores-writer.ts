import type {Row, Style} from 'exceljs';

import type {CashDayReport} from '@/domain/cash-stores';
import {
    addPageBreakAfter, buildStyle, createWorkbook, PAPER_A4, setupPrintSetting, workbookToBlob, writeStyledRow,
} from '@/infra/excel-service';

/** 下載檔只寫每家要收多少；未稅與稅的明細只在畫面上看。 */
const EXCEL_HEADER = ['客戶代號', '客戶名稱', '要收金額'] as const;

const CHINESE_WEEKDAY = ['日', '一', '二', '三', '四', '五', '六'] as const;

/** 2026-12-24 → 2026/12/24（四） */
export function formatCashDate(dateKey: string): string {
    const [y, m, d] = dateKey.split('-').map(Number);
    return `${dateKey.replaceAll('-', '/')}（${CHINESE_WEEKDAY[new Date(y, m - 1, d).getDay()]}）`;
}

export const buildCashFilename = (dateKey: string): string => `現金店家_${dateKey.replaceAll('-', '')}.xlsx`;

/*
 * 列印版面（A4 直式、不縮放）。列高與分頁都自己算：Excel 的「縮成一頁寬」會忽略手動分頁，所以不用它。
 * 長度單位除了欄寬以外都是 pt。
 */
const BODY_SIZE = 12;
/** 標題與總金額 */
const BIG_SIZE = 14;
const ROW_HEIGHT = 16.5;
const BIG_ROW_HEIGHT = 20.25;
const MARGIN_INCH = 0.4;
/** A4 高 842pt 扣掉上下邊距，再留一點空隙，避免不同電腦或印表機的誤差多擠出一頁。 */
const PAGE_HEIGHT = 842 - MARGIN_INCH * 72 * 2 - 10;

/** 欄寬 1 單位＝預設字型（Calibri 11）一個數字的寬度 */
const COLUMN_UNIT = 5.25;
const CELL_PADDING = 6;
/** A4 寬 595pt 扣掉左右邊距 */
const PAGE_WIDTH = 595 - MARGIN_INCH * 72 * 2;
/** 店名欄上限約 28 個中文字，再長就換行；下限由標題那一列要放得下來決定。 */
const NAME_MAX_WIDTH = 342;

const isWide = (ch: string): boolean => ch.charCodeAt(0) > 0xff;

/** 估計文字印出來的寬度：全形字＝字級；半形字抓寬一點，換成粗體或別的字型也放得下。 */
const textWidth = (text: string, size: number): number =>
    [...text].reduce((sum, ch) => sum + (isWide(ch) ? size : /[A-Z@%&]/.test(ch) ? size * 0.75 : size * 0.6), 0);

const cellWidth = (text: string, size = BODY_SIZE): number => textWidth(text, size) + CELL_PADDING;

/** 店名在這個寬度下要印幾行；英文單字與數字不從中間拆開。 */
function countLines(text: string, columnWidth: number): number {
    if (cellWidth(text) <= columnWidth) return 1;
    // 標點不會放在行首，換行時可能少放一個字
    const room = columnWidth - CELL_PADDING - BODY_SIZE;
    let lines = 1;
    let used = 0;
    for (const part of text.match(/[\u0021-\u00ff]+|[^\u0021-\u00ff]/g) ?? []) {
        const width = textWidth(part, BODY_SIZE);
        if (used > 0 && used + width > room) {
            lines++;
            used = 0;
        }
        used += width;
        while (used > room) {
            lines++;
            used -= room;
        }
    }
    return lines;
}

const formatAmount = (n: number): string => n.toLocaleString('en-US');

function calcColumnWidths(report: CashDayReport, title: string): [code: number, name: number, amount: number] {
    const stores = report.lines.flatMap((l) => l.stores);
    const code = Math.max(
        ...[EXCEL_HEADER[0], ...stores.map((s) => s.code), ...report.lines.map((l) => `${l.line}小計`)].map((t) => cellWidth(t)),
        cellWidth('總金額', BIG_SIZE),
    );
    const amount = Math.max(
        cellWidth(EXCEL_HEADER[2]),
        ...[...stores, ...report.lines.map((l) => l.subtotal)].map((a) => cellWidth(formatAmount(a.total))),
        cellWidth(formatAmount(report.total.total), BIG_SIZE),
    );
    const longestName = Math.max(...[EXCEL_HEADER[1], ...stores.map((s) => s.name)].map((t) => cellWidth(t)));
    const name = Math.max(Math.min(longestName, NAME_MAX_WIDTH, PAGE_WIDTH - code - amount), cellWidth(title, BIG_SIZE) - code - amount);
    return [code, name, amount];
}

/** 依線別分組、每線小計、最下面總金額；要收金額＝畫面的「應收」。 */
export async function writeCashReport(report: CashDayReport): Promise<Blob> {
    const wb = createWorkbook();
    const ws = wb.addWorksheet('現金店家');
    const columns = EXCEL_HEADER.length;
    const base = {border: true, numFmt: '#,##0', align: {vertical: 'middle'}} as const;
    const cell = buildStyle({...base, font: {size: BODY_SIZE}});
    const strong = buildStyle({...base, font: {size: BODY_SIZE, bold: true}, fill: 'FFF0F2F5'});

    const titleText = `現金店家 ${formatCashDate(report.date)}`;
    const widths = calcColumnWidths(report, titleText);
    widths.forEach((width, i) => {
        ws.getColumn(i + 1).width = Math.ceil((width / COLUMN_UNIT) * 10) / 10;
    });

    const title = writeStyledRow(ws, [titleText], buildStyle({font: {size: BIG_SIZE, bold: true}, align: {vertical: 'middle'}}));
    title.height = BIG_ROW_HEIGHT;
    ws.mergeCells(title.number, 1, title.number, columns);
    const header = writeStyledRow(ws, [...EXCEL_HEADER], strong);
    header.height = ROW_HEIGHT;

    /** 不可以拆到兩頁的一組列：線別標題跟著第一家，小計與總金額跟著前一列。 */
    const blocks: Row[][] = [];
    const add = (values: Array<string | number>, style: Partial<Style>, height: number, keepWithPrevious = false): Row => {
        const row = writeStyledRow(ws, values, style);
        row.height = height;
        if (keepWithPrevious) blocks.at(-1)?.push(row);
        else blocks.push([row]);
        return row;
    };

    for (const {line, stores, subtotal} of report.lines) {
        const head = add([`${line}（${stores.length} 家）`, '', ''], strong, ROW_HEIGHT);
        ws.mergeCells(head.number, 1, head.number, columns);
        stores.forEach((s, i) => {
            const lines = countLines(s.name, widths[1]);
            const row = add([s.code, s.name, s.total], cell, ROW_HEIGHT * lines, i === 0);
            if (lines > 1) row.getCell(2).alignment = {vertical: 'middle', wrapText: true};
        });
        add([`${line}小計`, '', subtotal.total], strong, ROW_HEIGHT, true);
    }
    const totalStyle = buildStyle({...base, font: {size: BIG_SIZE, bold: true}, fill: 'FFDBEAFE'});
    add(['總金額', '', report.total.total], totalStyle, BIG_ROW_HEIGHT, blocks.length > 0);

    // 每頁都會重複標題與表頭，所以每頁能放的高度一樣
    const room = PAGE_HEIGHT - title.height - header.height;
    let used = 0;
    for (const block of blocks) {
        const height = block.reduce((sum, row) => sum + row.height, 0);
        if (used > 0 && used + height > room) {
            addPageBreakAfter(ws, block[0].number - 1);
            used = 0;
        }
        used += height;
    }

    ws.views = [{state: 'frozen', ySplit: header.number}];
    ws.pageSetup.printTitlesRow = `${title.number}:${header.number}`;
    setupPrintSetting(ws, {
        paperSize: PAPER_A4,
        landscape: false,
        scale: 100,
        margins: {left: MARGIN_INCH, right: MARGIN_INCH, top: MARGIN_INCH, bottom: MARGIN_INCH},
    });
    return workbookToBlob(wb);
}
