/**
 * 對帳存檔成功、或在對帳放入以前對過帳的檔 → 帶進催款：挑出要帶入的檔、把匯入結果整理成提示文字。
 * 解析、同月檢查與計算都走催款原本的放檔案流程（ledger.ts 的 importFiles），這裡不另外算。
 */

import type {ImportReportRow} from './ledger';
import {detectMonth} from './statement-parser';

/** 對帳存檔成功後的通知；written＝實際寫進資料夾並確認成功的檔，逐一下載時不帶（全部算成功）。 */
export type StmtSavedHandler = (
    files: ReadonlyArray<{filename: string; data: ArrayBuffer}>,
    written?: ReadonlyMap<string, {lastModified: number}>,
) => void;

const STMT_NAME = /^\d{1,2}月_已自動對帳\.xlsx$/;

/** 只留真的存成功的「N月_已自動對帳.xlsx」，內容與檔案修改時間跟手動拖同一個檔一樣。 */
export function filesToHandOff(
    files: Parameters<StmtSavedHandler>[0],
    written?: Parameters<StmtSavedHandler>[1],
    now: number = Date.now(),
): File[] {
    return files
        .filter((f) => STMT_NAME.test(f.filename) && (!written || written.has(f.filename)))
        .map((f) => new File([f.data], f.filename, {lastModified: written?.get(f.filename)?.lastModified ?? now}));
}

/** 催款收的檔：.xlsx，不含 Excel 開啟中的暫存檔（~$ 開頭）。手動放與從對帳帶入共用。 */
export const isCollectFile = (name: string): boolean => /\.xlsx$/i.test(name) && !name.startsWith('~$');

/**
 * 對帳讀取成功的檔裡，挑出對過帳的（檔名是「N月_已自動對帳」，後面可以多「 (1)」這種重複下載的字）。
 * 副檔名與月份的認法跟催款手動放檔案共用；原本的 File 直接交過去，檔名、內容、修改時間都不變。
 */
export const reconciledFiles = (files: ReadonlyArray<File>): File[] =>
    files.filter((f) => isCollectFile(f.name) && /\d{1,2}\s*月_已自動對帳/.test(f.name) && detectMonth(f.name) !== null);

/** 從哪裡帶進來的：saved＝對帳存檔／下載，loaded＝在對帳放入以前對過帳的檔。 */
export type HandoffFrom = 'saved' | 'loaded';

/** 催款放檔案流程的結果；asked＝有跳出來問要用哪一份。 */
export type ImportOutcome =
    | {status: 'done'; report: ImportReportRow[]; asked?: boolean}
    | {status: 'cancelled'}
    | {status: 'failed'; reason: string};

export interface HandoffMessage {
    variant: 'success' | 'info' | 'warning' | 'error';
    title: string;
    message: string;
}

const months = (rows: ReadonlyArray<ImportReportRow>): string =>
    [...new Set(rows.map((r) => r.month_key!))].sort().map((k) => `${+k.slice(5)} 月`).join('、');

/** 放檔案時內容都跟記住的一樣（沒問、沒更新、沒出錯）→ 不用跳提示。 */
export const isQuiet = (outcome: ImportOutcome, from: HandoffFrom): boolean =>
    from === 'loaded' && outcome.status === 'done' && !outcome.asked && outcome.report.every((r) => r.status === 'skipped');

/** 帶入結果的提示；每一種結果都要講清楚對帳那邊（存檔，或放進去的檔）沒有受影響。 */
export function handoffMessage(outcome: ImportOutcome, from: HandoffFrom = 'saved'): HandoffMessage {
    const safe = from === 'saved' ? '對帳檔已經存好，不受影響' : '對帳這邊可以照常使用，不受影響';
    if (outcome.status === 'cancelled') {
        return {variant: 'warning', title: '沒有帶進催款', message: '你按了取消，催款維持原本的資料；' + safe + '。'};
    }
    if (outcome.status === 'failed') {
        return {variant: 'error', title: '帶進催款失敗',
            message: `${outcome.reason}。${safe}；可以到「催款」自己把檔案放進去。`};
    }
    const used = outcome.report.filter((r) => r.status === 'used');
    const usedMonths = new Set(used.map((r) => r.month_key));
    // 同一個月放了好幾份、其中一份已採用時，那個月就是有更新
    const kept = outcome.report.filter((r) => r.status === 'skipped' && !usedMonths.has(r.month_key));
    const bad = outcome.report.filter((r) => r.status === 'error');
    const parts = [
        ...(kept.length ? [`${months(kept)}沒有更新（保留原本的，或內容一樣）`] : []),
        ...bad.map((r) => `「${r.name}」沒有帶入：${r.reason}`),
        ...(bad.length ? [safe] : []),
    ];
    return {
        variant: bad.length ? 'error' : used.length ? 'success' : 'info',
        title: used.length ? `已帶進催款：${months(used)}` : bad.length ? '帶進催款失敗' : '催款不用更新',
        message: parts.join('；') || '欠款已經重新計算。',
    };
}
