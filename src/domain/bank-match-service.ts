import type {BankInfo} from '@/domain/models/bank-info';
import {isSameAccount} from '@/domain/models/bank-info';

/**
 * 銀行對帳單與末五碼對照表的比對：用 isSameAccount 找出所有匹配的 BankInfo。
 */

export interface BankRowMatch {
    rowIndex: number;
    /** CSV 檔案 1-based 絕對行號，含 header（用於 UI tooltip 對照原始檔案）。 */
    fileLineNumber: number;
    /** 來源檔案名稱；多檔合併時填入，單檔可省略。 */
    sourceFile?: string;
    raw: string[];
    trimmed: string[];
    date: string;
    summary: string;
    deposit: string;
    /** UI 顯示用：多候選以「、」串接。配對邏輯實際使用 accounts。 */
    account: string;
    /** 配對候選清單：標準銀行 CSV 只有 1 個（最末欄）；郵局合併後可能多個。 */
    accounts: string[];
    matches: BankInfo[];
}

export interface BankMatchResult {
    header: string[] | null;
    rows: BankRowMatch[];
    matchedCount: number;
    unmatchedCount: number;
}

export const findMatchesFromCandidates = (
    accounts: ReadonlyArray<string>,
    bankInfos: ReadonlyArray<BankInfo>
): BankInfo[] => {
    const seen = new Set<string>();
    const out: BankInfo[] = [];
    for (const acc of accounts) {
        const trimmed = acc.trim();
        if (trimmed.length === 0) continue;
        for (const info of bankInfos) {
            if (!isSameAccount(info, trimmed)) continue;
            const key = `${info.customerName}|${info.customerLine}|${info.lastFiveDigit}`;
            if (seen.has(key)) continue;
            seen.add(key);
            out.push(info);
        }
    }
    return out;
};
