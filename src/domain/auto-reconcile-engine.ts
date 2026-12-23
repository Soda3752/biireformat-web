/**
 * 對帳 2.0 自動對帳引擎（移植自使用者自寫的「中信入帳自動對帳」工具）
 *
 * 輸入：
 *  - 銀行入帳列（日期 / 摘要 / 存入金額 / 備註 / 註記）
 *  - 月結明細（每月一份 .xlsx，含「上期」「下期」工作表；B~D、H~J 為 代號/客戶名稱/金額，
 *    其後兩欄為 實收金額 / 收款日），可放多個月以對出付舊帳的客人
 *  - 末五碼：設定頁對照表（以「店家編號 = 明細代號」直接對）＋選用的末五碼資料 .xlsx（含「歷史 / 已確認 / 現付」標記）
 *
 * 比對：先依 已確認 → 歷史 → 末五碼 → 備註名稱 找出候選客戶，再用金額去湊期別組合
 * （連續 1~6 期、跳期 2~3 期、扣手續費 15、同客戶分筆加總；多店合併每家連續 1~4 期未收期別、扣 0/15/30）。
 * 帳號/備註都沒有紀錄的，最後再用金額在尚未收款的期別裡推測客戶（單期或連續 2~4 期，扣 0/15/30）。
 *
 * 輸出：回填各月明細的「實收金額 / 收款日」，收款日右邊插入「備註」欄寫標記與使用者備註，並在最新月份檔加上「銀行對帳結果」工作表；
 * 下次放入回填後的檔案會依該表略過已處理的入帳（接續模式）。
 */

import type ExcelJS from 'exceljs';

import type {BankInfo} from '@/domain/models/bank-info';
import {toHalfWidth} from '@/domain/models/bank-info';
import {findMatchesFromCandidates} from '@/domain/bank-match-service';
import {creditMemo, parseCredit} from '@/domain/overpay-memo';
import {POST_OFFICE_MARK} from '@/readers/trans-record-reader';

export const FEE = 15;
/** 金額不符時，入帳比未收期別合計多這個金額以內，列為「多付」請使用者確認。 */
export const OVERPAY_MAX = 30;
export const RESULT_SHEET = '銀行對帳結果';
/** 使用者確認「這是新客戶（清單沒有）」時的標記：照打的名字存，不做模糊比對。 */
export const NEW_CUSTOMER_FLAG = '已確認（新客戶）';
/** 現付店家（叫貨時直接付款，不歸任何期別）的標記。 */
export const CASH_FLAG = '現付（叫貨直接轉帳）';
export const isCashFlag = (flag: string): boolean => flag.includes('現付');
/** 不在明細的入帳：單次付款（記住帳號）、現金存款（自己存的，只算這一筆）。 */
export const ONE_OFF_FLAG = '單次付款';
export const DEPOSIT_FLAG = '現金存款';
/** 支票（銀行摘要含代收票據）：使用者確認是支票、不指定店家，算已對上、不回填明細，只算這一筆。 */
export const CHEQUE_FLAG = '支票';
export type SpecialKind = typeof ONE_OFF_FLAG | typeof DEPOSIT_FLAG | typeof CHEQUE_FLAG;
export const specialOf = (flag: string): SpecialKind | undefined =>
    flag === CHEQUE_FLAG ? CHEQUE_FLAG
        : flag.includes(ONE_OFF_FLAG) ? ONE_OFF_FLAG : flag.includes(DEPOSIT_FLAG) ? DEPOSIT_FLAG : undefined;

/** 銀行摘要為代收票據（含票據、支票字樣；去空白、全半形）＝存入的支票。 */
export const isChequeKind = (kind: string): boolean => /票據|支票/.test(kind.normalize('NFKC').replace(/\s+/g, ''));

/** 已紀錄＝明細上已回填過這筆入帳（各期收款日＝入帳日、實收合計＝入帳金額）：不確認、不重複回填。 */
export type AutoReconcileStatus = 'OK' | '需確認' | '金額不符' | '找不到' | '不在明細' | '已紀錄';

const COLORS: Record<AutoReconcileStatus, string> = {
    OK: 'FFE2EFDA',
    需確認: 'FFFFF2CC',
    金額不符: 'FFFFF2CC',
    找不到: 'FFF8CBAD',
    不在明細: 'FFDDEBF7',
    已紀錄: 'FFEDEDED',
};

export interface BankEntry {
    date: string;
    kind: string;
    bank: string;
    key: string;
    amt: number;
}

export interface PeriodCell {
    sheet: string;
    row: number;
    /** 客戶名稱欄。 */
    col: number;
    amt: number;
    /** 「金額」欄（回填的字級照它）。 */
    amtCol: number;
    /** 回填用的「實收金額」「收款日」欄。 */
    paidCol: number;
    dateCol: number;
    /** 明細上原本已填的實收金額（依金額推測時略過已收款的期別；比對時優先對未收的期別）。 */
    paid?: number;
    /** 明細上原本已填的收款日（M/D）。 */
    paidDate?: string;
    /** 明細上原本的備註欄文字（收款日右邊那格；漏付掃描用來略過已標「已補付」的期別）。 */
    memo?: string;
    /** 備註記著「X多付N抵扣」：這期有 N 元由前面期別的多付抵掉，不算欠款。 */
    credit?: number;
}

export interface StmtCustomer {
    name: string;
    p: Record<string, PeriodCell>;
}

export type StmtData = Record<string, StmtCustomer>;

export interface AcctRow {
    name: string;
    reg: number | null;
    val: string;
    flag: string;
}

export interface MemoryEntry {
    name: string;
    flag: string;
    at?: string;
    /** 多家店合併匯款的帳號：對應的各店名稱（name 為以 MULTI_SEP 串起的名稱）。 */
    names?: string[];
}

/** 記憶/末五碼資料裡一個帳號對應多家店時，店名之間的分隔字。 */
export const MULTI_SEP = '＋';

export interface ReconcileEntry extends BankEntry {
    idx: number;
    /** [客戶代號, 期別陣列]；期別空陣列表示只知道客戶、金額對不上。 */
    alloc: Array<[string, string[]]>;
    fee: number;
    status: AutoReconcileStatus;
    note: string;
    cand: string[];
    src: string;
    confirmed: boolean;
    who: string;
    custNames: string[];
    /** 使用者在本次對帳對「金額不符」填的原因備註（填了即視為已對上）。 */
    userNote?: string;
    /** 金額不符可回填的期別（該客戶在明細有的期別）。 */
    periodOptions?: string[];
    /** 金額不符要回填的期別（由舊到新）：使用者勾的，否則預設原本紅字提醒那一期。 */
    notePeriods?: string[];
    /** 多期回填時各期的實收金額（與 notePeriods 同序）；最後一期＝入帳金額減前面各期。 */
    noteShares?: number[];
    /** 勾的期別無法回填的原因（例：勾太多期，剩餘金額 ≤ 0）。 */
    noteError?: string;
    /**
     * 記為現付的帳號：ok＝當現付算已對上（不回填）；warn＝金額剛好等於某期明細，待使用者確認；
     * period＝使用者選這筆照月結回填。
     */
    cash?: 'ok' | 'warn' | 'period';
    /** 使用者確認為單次付款 / 現金存款：算已對上、不回填明細。 */
    special?: SpecialKind;
    /** 不在明細時帳號對應到的名稱（記單次付款時當客戶名稱）。 */
    nameHint?: string;
    /** 帳號/備註沒有紀錄、依金額推測出的候選（客戶期別）；只有一個時已放在 alloc。 */
    guesses?: GuessPick[];
    /** 候選太多沒列出的數量。 */
    guessMore?: number;
    /** 備註名稱配到、但金額都對不上任何期別的店名（再依金額推測時保留給使用者參考）。 */
    memoCand?: string[];
    /** 金額只對得上明細已收過款的期別（可能是付別期）：該期與原本的實收金額、收款日。 */
    paidDup?: PaidDup[];
    /** 使用者對「已收過」的處理：pick＝照勾的期別回填；stack＝照原本對到的期別疊加。 */
    paidChoice?: 'pick' | 'stack';
    /** 多店候選時可手動選的各店未收期別。 */
    multiOptions?: MultiOption[];
    /** 多店合併有多種期別組合都對得上：各組合（第一組＝採用的）。 */
    multiAlts?: MultiAlt[];
    /** 多店（或手動選期別）各期回填的實收金額（與 alloc 同形）。 */
    allocShares?: number[][];
    /** 使用者手動選各店期別確認的。 */
    manualMulti?: boolean;
    /** 引擎自動寫進回填期別備註欄的字（例：含補上期少付64）。 */
    autoMemo?: string[];
    /** autoMemo 要寫在哪一期；沒有就寫在最後一期。 */
    autoMemoPer?: string;
    /** 金額不符但差額說得通（多付 30 元內、前面期別多付抵扣）的可能：等使用者確認；只有一種時已放在 alloc。 */
    adjusts?: AdjustOption[];
    /** 沒列出來的可能數量。 */
    adjustMore?: number;
    /** 使用者確認（或只有一種、待確認）採用的那一種。 */
    adjust?: AdjustOption;
    /** 金額不符：使用者按了「回填」照勾的期別填（沒填原因備註也算）。 */
    filled?: boolean;
    /**
     * 同客戶多筆加總才對上明細：noteShares＝這一筆實際填進各期的金額（與 alloc 的期別同序，沒碰到的期別為 0）；
     * feeHere＝手續費算在這一筆（整組只算一次，落在最後一期有填到的那筆）。
     */
    sumGroup?: { feeHere: boolean };
    /** 這筆入帳回填到某期後，發現同客戶更早的期別沒付（漏付提醒）。 */
    missed?: Missed[];
    /** 單店單期回填的入帳可改選的期別（由舊到新；含目前回填的那期）；只有一個可選時不給。 */
    periodChoices?: PeriodChoice[];
    /** 系統預設回填的期別（使用者改選前）。 */
    periodDefault?: string;
    /** 使用者標「不是這家」：原本自動配到的客戶名稱與依據；這筆改列找不到、不回填。 */
    notThis?: { names: string[]; src: string };
    /** 已紀錄：明細上已回填過這筆入帳的各期（實收金額、收款日）。 */
    recorded?: PaidDup[];
}

/** 金額不符的一種合理解釋：over＝多付幾元；credit＝前面期別多付，這次扣掉才付。 */
export interface AdjustPick {
    kind: 'over' | 'credit';
    code: string;
    /** 回填的期別（由舊到新）。 */
    run: string[];
}

export interface AdjustOption extends AdjustPick {
    /** 多付／抵扣的金額。 */
    amount: number;
    /** 各期回填的實收金額（與 run 同序）。 */
    shares: number[];
    /** 差額所在的期別（備註寫在這期）。 */
    per: string;
    /** 寫進明細備註欄的字。 */
    memo: string;
    /** 說明文字（例：多付 30 元、11下多付 688 抵扣）。 */
    text: string;
    /** 挑選按鈕文字。 */
    label: string;
}

/** 自動配對的依據（可按「不是這家」取消這一筆的配對）；已確認、金額推測不算。 */
export const AUTO_MATCH_SRCS: ReadonlyArray<string> = ['末五碼', '末五碼(戶名)', '歷史紀錄', '備註名稱'];

/** 可改選的回填期別：期別、明細金額、扣的手續費。 */
export interface PeriodChoice {
    per: string;
    amt: number;
    fee: number;
}

/** 漏付：客戶 code 的 per 期（明細 amt）沒有實收，卻已付了比它晚的 paidPer 期。 */
export interface Missed {
    code: string;
    per: string;
    amt: number;
    /** 比漏付期晚、本次已付的期別（取最早那一期）。 */
    paidPer: string;
    /** 沒有對應本次入帳（是掃描全部客戶找出來的）：漏付分頁列成客戶列。 */
    orphan?: boolean;
    /** 最近一次已付的期別與收款日（客戶列顯示用）。 */
    lastPer?: string;
    lastDate?: string;
}

/** 一期少付（實收 < 明細）：要帶到下一期提醒補收。 */
export interface Shortfall {
    code: string;
    /** 少付的期別。 */
    per: string;
    /** 實際差額（明細金額 − 實收金額）。 */
    short: number;
    /** 下一期（X上→X下；X下→X+1上）；不論明細有沒有。 */
    nextPer: string;
    /** 下一期是否在本次上傳的明細。 */
    nextInStmt: boolean;
    /** 使用者備註裡寫的金額（只當參考）；與實際差額不同時才有。 */
    memoNum?: number;
    /** 造成這筆少付的入帳（idx）。 */
    idxs: number[];
}

/** 手動選多店期別時，一家店與它可選的未收期別。 */
export interface MultiOption {
    code: string;
    name: string;
    periods: Array<{ per: string; amt: number }>;
}

/** 多店合併的一組可能：各店期別、扣的手續費。 */
export interface MultiAlt {
    alloc: Array<[string, string[]]>;
    fee: number;
    label: string;
}

/** 已收過款的期別：客戶代號、期別、原本的實收金額、收款日。 */
export interface PaidDup {
    code: string;
    per: string;
    paid: number;
    date?: string;
}

/** 依金額推測的一個候選：客戶代號、期別（由舊到新）、扣的手續費。 */
export interface GuessPick {
    code: string;
    run: string[];
    fee: number;
    label?: string;
}

/** 單一客戶依金額比對的結果。 */
interface ClassHit {
    run: string[];
    fee: number;
    /** 對到但明細已收過款的期別（空＝都還沒收）。 */
    stale: string[];
    /** 有補付尾款時各期回填的金額（與 run 同序）。 */
    shares?: number[];
}

export interface AutoReconcileResult {
    results: ReconcileEntry[];
    cust: Record<string, StmtCustomer & { alias: string[] }>;
    PERIODS: string[];
    skipped: number;
    names: string[];
    /** 少付／要補：寫回明細時在下一期備註欄寫紅字提醒。 */
    shortfalls: Shortfall[];
    /** 漏付的期別（每個客戶期別一筆）；觸發的入帳另放在各列的 missed。 */
    missed: Missed[];
}

// ---------- 小工具

const s = (v: unknown): string => (v === null || v === undefined ? '' : String(v).trim());

export const cellVal = (c: ExcelJS.Cell | undefined | null): unknown => {
    let v: unknown = c?.value;
    if (v && typeof v === 'object') {
        const o = v as unknown as Record<string, unknown>;
        if ('result' in o) v = o.result;
        else if (Array.isArray(o.richText)) v = (o.richText as Array<{ text: string }>).map((t) => t.text).join('');
        else if ('text' in o) v = o.text;
    }
    return v;
};

const norm = (x: unknown): string => s(x).replace(/[\s　_\-.．、]/g, '').toLowerCase();

function sim(a0: string, b0: string): number {
    const a = norm(a0);
    const b = norm(b0);
    if (!a || !b) return 0;
    if (a === b) return 1;
    if (a.includes(b) || b.includes(a)) return 0.9;
    const [sh, lo] = a.length <= b.length ? [a, b] : [b, a];
    if (sh.length >= 2) {
        let j = 0;
        for (const ch of lo) if (ch === sh[j]) j++;
        if (j === sh.length) return 0.85;
    }
    const A = new Set(a);
    const B = new Set(b);
    let inter = 0;
    A.forEach((ch) => {
        if (B.has(ch)) inter++;
    });
    return (0.8 * inter) / new Set([...A, ...B]).size;
}

const NUM = '[0-9０-９一二三四五六七八九十]';
const mkey = (k: string): string => k.replace(new RegExp(`${NUM}+月?(?=[月上下初底份前後])|${NUM}+月`, 'g'), '#');
const stripMemo = (k: string): string => k
    .replace(new RegExp(`${NUM}+[月∕/．.]?(份|底|初|前半|後半|後)?[上下]?(半)?(貨款|貨錢|下款|上款|款|麵包錢)?`, 'g'), '')
    .replace(/(貨款|貨錢|麵包錢|款項)/g, '')
    .trim();
const acct4 = (k: string): string | null => {
    const m = /\*\*(\d{4})\*/.exec(k);
    return m ? m[1] : null;
};
/**
 * 郵局帳號（「0081*****33318」「00810720168334」）取末五碼；銀行隱碼格式或名稱回 null。
 * 設定頁末五碼填 5 碼或 4 碼都要對得到，所以比對時另用 tail5 / tail4。
 */
const postTail5 = (k: string): string | null => {
    const h = toHalfWidth(k).replace(/\s/g, '');
    const m = /^\d{4}\*+(\d{5})$/.exec(h) ?? /^\d{10,}$/.exec(h)?.[0].match(/(\d{5})$/);
    return m ? m[1] : null;
};
const toFullWidthDigits = (k: string): string => k.replace(/\d/g, (d) => '０１２３４５６７８９'[Number(d)]);
/** 郵局備註的全形／半形數字、前後空白寫法不一（「百吉園５」「7031早鳥」），兩種寫法都拿去比對設定頁末五碼。 */
const postKeyForms = (k: string): string[] => {
    const t = k.trim();
    return [...new Set([t, toHalfWidth(t), toFullWidthDigits(toHalfWidth(t))])];
};
const CN = '零一二三四五六七八九十';

function mforms(m0: number): string[] {
    const m = ((m0 - 1) % 12 + 12) % 12 + 1;
    const fw = String(m).replace(/\d/g, (d) => '０１２３４５６７８９'[Number(d)]);
    return [String(m), fw, m <= 10 ? CN[m] : '十' + CN[m - 10]];
}

const md = (d: string): string => {
    const p = d.split('/');
    return `${+p[1]}/${+p[2]}`;
};
/** 明細收款日格的內容轉成 M/D（Date 或「10/4」「10/4(2筆)」等文字）；看不出日期回空字串。 */
const mdOf = (v: unknown): string => {
    if (v instanceof Date) return `${v.getUTCMonth() + 1}/${v.getUTCDate()}`;
    const m = /^(\d{1,2})\/(\d{1,2})/.exec(s(v));
    return m ? `${+m[1]}/${+m[2]}` : '';
};
const dateKey = (d: string): number[] => d.split('/').map(Number);

function cmpArr(a: ReadonlyArray<number>, b: ReadonlyArray<number>): number {
    for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return a[i] - b[i];
    return 0;
}

function cmpDate(a: string, b: string): number {
    return cmpArr(dateKey(a), dateKey(b));
}

function combos<T>(arr: ReadonlyArray<T>, n: number, start = 0, acc: T[] = [], out: T[][] = []): T[][] {
    if (acc.length === n) {
        out.push([...acc]);
        return out;
    }
    for (let i = start; i < arr.length; i++) {
        acc.push(arr[i]);
        combos(arr, n, i + 1, acc, out);
        acc.pop();
    }
    return out;
}

export function sheetByName(wb: ExcelJS.Workbook, name: string): ExcelJS.Worksheet | undefined {
    return wb.worksheets.find((w) => w.name === name) ?? wb.worksheets.find((w) => w.name.trim() === name.trim());
}

export const isStatementWorkbook = (wb: ExcelJS.Workbook): boolean =>
    !!sheetByName(wb, '上期') && !!sheetByName(wb, '下期');

// ---------- 讀檔

/** 日期統一成 YYYY/M/D（xlsx 對帳單可能是 YYYY-MM-DD）。 */
const normalizeDate = (raw: string): string => {
    const m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})/.exec(raw.trim());
    return m ? `${m[1]}/${+m[2]}/${+m[3]}` : raw.trim();
};

/**
 * 由 trans-record-reader 產出的 string[][] 取出入帳列（只取存入金額 > 0）。
 * 標題列需含 日期 / 摘要 / 存入金額 / 備註 / 註記；缺標題時退回標準 9 欄位置。
 */
export function readBankRows(rows: ReadonlyArray<ReadonlyArray<string>>): BankEntry[] {
    const STANDARD = ['日期', '摘要', '幣別', '支出金額', '存入金額', '餘額', '備註', '轉出入帳號', '註記'];
    const headerIdx = rows.findIndex((r) => r.some((x) => s(x) === '日期') && r.some((x) => s(x) === '存入金額'));
    const h = headerIdx >= 0 ? rows[headerIdx].map((x) => s(x)) : STANDARD;
    const ix = (n: string): number => {
        const i = h.indexOf(n);
        return i >= 0 ? i : STANDARD.indexOf(n);
    };
    return rows.slice(headerIdx + 1).map((r) => ({
        date: normalizeDate(s(r[ix('日期')])),
        kind: s(r[ix('摘要')]),
        bank: s(r[ix('轉出入帳號')]) === POST_OFFICE_MARK ? POST_OFFICE_MARK : s(r[ix('備註')]),
        key: s(r[ix('註記')]),
        amt: parseInt(s(r[ix('存入金額')]).replace(/,/g, '') || '0', 10) || 0,
    })).filter((r) => r.amt > 0 && /^\d{4}\/\d{1,2}\/\d{1,2}$/.test(r.date));
}

/** 明細沒有店家編號的客戶，用此前綴加客戶名稱當內部鍵（不會與數字編號衝突）。 */
export const NAME_KEY_PREFIX = '名:';
const isNameKey = (code: string): boolean => code.startsWith(NAME_KEY_PREFIX);

interface StmtBlock {
    /** 店家編號欄（0 表示沒有）。 */
    code: number;
    /** 標題列寫明了店家編號欄。 */
    codeLabeled: boolean;
    name: number;
    amt: number;
    paid: number;
    date: number;
}

/** 舊版面：A/G=店家編號、B/H=客戶名稱、C/I=金額、D/J=實收金額、E/K=收款日。 */
const LEGACY_BLOCKS: StmtBlock[] = [2, 8].map((bc) => ({code: bc - 1, codeLabeled: false, name: bc, amt: bc + 1, paid: bc + 2, date: bc + 3}));
const STMT_JUNK_NAMES = /^(小計|總計|合計|總營收)$/;

/** 依標題列（含「客戶名稱」的那列）找出左右區塊各欄位置；找不到標題列就用舊版面固定欄號。 */
function stmtLayout(ws: ExcelJS.Worksheet): { headerRow: number; blocks: StmtBlock[] } {
    for (let r = 1; r <= 5; r++) {
        const row = ws.getRow(r);
        const h: string[] = [];
        row.eachCell({includeEmpty: false}, (c, col) => {
            h[col] = s(cellVal(c));
        });
        const nameCols = h.map((x, i) => (x === '客戶名稱' ? i : 0)).filter((i) => i > 0);
        if (!nameCols.length) continue;
        const blocks = nameCols.map((nc, bi) => {
            const endCol = nameCols[bi + 1] ?? h.length;
            const find = (label: string, def: number): number => {
                for (let c = nc + 1; c < endCol; c++) if (h[c] === label) return c;
                return def;
            };
            const amt = find('金額', nc + 1);
            const paid = find('實收金額', amt + 1);
            const date = find('收款日', paid + 1);
            return {code: nc > 1 ? nc - 1 : 0, codeLabeled: /編號|代號|代碼/.test(h[nc - 1] ?? ''), name: nc, amt, paid, date};
        });
        return {headerRow: r, blocks};
    }
    return {headerRow: 2, blocks: LEGACY_BLOCKS};
}

/**
 * 讀一個月的明細。有店家編號的區塊只收編號為數字的列（舊行為）；
 * 沒有店家編號的區塊改以 NAME_KEY_PREFIX + 客戶名稱 當鍵，由 reconcile 依名稱併到其他月份的同名客戶。
 */
export function readStmt(wb: ExcelJS.Workbook, month: number): StmtData {
    const out: StmtData = {};
    for (const [half, sname] of [['上', '上期'], ['下', '下期']] as const) {
        const ws = sheetByName(wb, sname);
        if (!ws) throw new Error(`明細表找不到「${sname}」工作表`);
        const {headerRow, blocks} = stmtLayout(ws);
        const rows: Array<[ExcelJS.Row, number]> = [];
        ws.eachRow({includeEmpty: false}, (row, r) => {
            if (r > headerRow) rows.push([row, r]);
        });
        const codeOf = (b: StmtBlock, row: ExcelJS.Row): string => (b.code ? s(cellVal(row.getCell(b.code))) : '');
        const filled = (b: StmtBlock, row: ExcelJS.Row): boolean =>
            !!s(cellVal(row.getCell(b.name))) && typeof cellVal(row.getCell(b.amt)) === 'number';
        const coded = (b: StmtBlock, row: ExcelJS.Row): boolean => /^\d+$/.test(codeOf(b, row)) && filled(b, row);
        // 標題寫了店家編號，或過半的客戶列帶數字編號，就是舊版面（有編號），行為與以前相同；
        // 沒編號的版面在編號位置可能有零星數字（頁碼標記等），不能一有數字就當成有編號
        const count = (f: (b: StmtBlock, row: ExcelJS.Row) => boolean): number =>
            blocks.reduce((t, b) => t + rows.filter(([row]) => f(b, row)).length, 0);
        const hasCode = blocks.some((b) => b.codeLabeled) || count(coded) * 2 >= count(filled);
        for (const b of blocks) {
            for (const [row, r] of rows) {
                const name = s(cellVal(row.getCell(b.name)));
                const amtCell = row.getCell(b.amt);
                const amt = cellVal(amtCell);
                if (!name || typeof amt !== 'number') continue;
                let key: string;
                if (hasCode) {
                    if (!coded(b, row)) continue;
                    key = codeOf(b, row);
                } else {
                    // 沒編號的版面：略過小計/總計列與公式加總列（各區域合計）
                    if (STMT_JUNK_NAMES.test(name) || /^\d+$/.test(name) || amtCell.formula) continue;
                    key = NAME_KEY_PREFIX + name;
                }
                out[key] = out[key] || {name, p: {}};
                const paid = cellVal(row.getCell(b.paid));
                const paidDate = mdOf(cellVal(row.getCell(b.date)));
                const memoV = cellVal(row.getCell(b.date + 1));
                const memo = typeof memoV === 'string' ? memoV.trim() : '';
                const credit = parseCredit(memo).amount;
                out[key].p[`${month}${half}`] = {
                    sheet: ws.name, row: r, col: b.name, amt: Math.round(amt), amtCol: b.amt, paidCol: b.paid, dateCol: b.date,
                    ...(typeof paid === 'number' && paid > 0 ? {paid: Math.round(paid), ...(paidDate ? {paidDate} : {})} : {}),
                    ...(memo ? {memo} : {}),
                    ...(credit ? {credit} : {}),
                };
            }
        }
    }
    return out;
}

/** 兩份明細的下期中，兩邊都有的客戶金額相同的比例達此值，就判定新的那份下期還沒結帳（是複製上個月的佔位）。 */
export const UNSETTLED_SAME_RATIO = 0.9;
/** 兩邊都有的客戶少於此數時樣本太少，不自動判斷。 */
export const UNSETTLED_MIN_COMMON = 3;

/**
 * 判斷 cur 這份明細的「下期」是否還沒結帳：與上一個月份檔 prev 的下期幾乎一樣
 * （兩邊都有的客戶中，金額相同的比例 ≥ UNSETTLED_SAME_RATIO）。
 */
export function isLowerUnsettled(prev: StmtData, prevMonth: number, cur: StmtData, curMonth: number): boolean {
    let common = 0;
    let same = 0;
    for (const [key, v] of Object.entries(cur)) {
        const a = v.p[`${curMonth}下`];
        const b = prev[key]?.p[`${prevMonth}下`];
        if (!a || !b) continue;
        common++;
        if (a.amt === b.amt) same++;
    }
    return common >= UNSETTLED_MIN_COMMON && same >= common * UNSETTLED_SAME_RATIO;
}

/** 略過某月下期：拿掉該期的明細格（不產生期別、不比對、不回填）。 */
export function dropLowerHalf(data: StmtData, month: number): StmtData {
    const per = `${month}下`;
    const out: StmtData = {};
    for (const [key, v] of Object.entries(data)) {
        const p = {...v.p};
        delete p[per];
        if (Object.keys(p).length) out[key] = {...v, p};
    }
    return out;
}

export function readAcct(wb: ExcelJS.Workbook): AcctRow[] {
    const ws = wb.worksheets[0];
    const rows: AcctRow[] = [];
    if (!ws) return rows;
    ws.eachRow({includeEmpty: false}, (row) => {
        const nm = s(cellVal(row.getCell(1)));
        const reg = cellVal(row.getCell(2));
        const v = s(cellVal(row.getCell(3)));
        const flag = s(cellVal(row.getCell(4)));
        if (!nm || !v || nm === '店名') return;
        rows.push({
            name: nm,
            reg: typeof reg === 'number' ? reg : (/^\d$/.test(s(reg)) ? +s(reg) : null),
            val: v,
            flag,
        });
    });
    return rows;
}

export const doneKey = (b: Pick<BankEntry, 'date' | 'amt' | 'key'>): string => `${b.date}|${b.amt}|${b.key}`;

export function readDone(wb: ExcelJS.Workbook): Set<string> {
    const ws = sheetByName(wb, RESULT_SHEET);
    const done = new Set<string>();
    if (!ws) return done;
    ws.eachRow((row, r) => {
        if (r === 1) return;
        const d = s(cellVal(row.getCell(1)));
        const a = cellVal(row.getCell(3));
        const k = s(cellVal(row.getCell(5)));
        if (d && typeof a === 'number') done.add(`${d}|${a}|${k}`);
    });
    return done;
}

// ---------- 對帳

export interface ReconcileInput {
    bank: ReadonlyArray<BankEntry>;
    /** 由舊到新排序；skipLower＝該月下期還沒結帳，整個略過。 */
    stmts: ReadonlyArray<{ month: number; data: StmtData; skipLower?: boolean }>;
    acct: ReadonlyArray<AcctRow>;
    bankInfos: ReadonlyArray<BankInfo>;
    memory?: Record<string, MemoryEntry>;
    rowMemory?: Record<number, MemoryEntry>;
    /** 本次對帳的金額不符備註（以 idx 為鍵）；有備註的金額不符改算 OK。 */
    rowNotes?: Record<number, string>;
    /** 本次對帳金額不符的回填期別（以 idx 為鍵，可多期）；沒選用預設期別。 */
    rowNotePeriods?: Record<number, string[]>;
    /** 本次對帳記為現付、但金額等於某期明細的入帳：cash＝確認當現付；period＝這筆照月結回填。 */
    rowCashMode?: Record<number, 'cash' | 'period'>;
    /** 本次對帳使用者確認的金額推測（以 idx 為鍵）：照選的客戶期別回填。 */
    rowPick?: Record<number, GuessPick>;
    /** 本次對帳「已收過」的處理（以 idx 為鍵）：pick＝照 rowNotePeriods 勾的期別回填；stack＝照原期別疊加。 */
    rowPaidChoice?: Record<number, 'pick' | 'stack'>;
    /** 本次對帳使用者手動選的各店期別（以 idx 為鍵）：差額 0/-15/-30 或填了備註就照選的回填。 */
    rowMulti?: Record<number, Array<[string, string[]]>>;
    /** 使用者改選的回填期別（以 idx 為鍵；客戶代號要與系統對到的相同才套用）。 */
    rowPeriod?: Record<number, { code: string; per: string }>;
    /**
     * 使用者標「不是這家」的入帳（以 idx 為鍵）：自動配到的客戶（末五碼、歷史、備註名稱）不算，改列找不到、不依金額推測；
     * 只影響這一筆，末五碼對照不變。這筆另有本次逐筆確認（rowMemory）或帳號已確認時照確認的。
     */
    rowNotThis?: Record<number, true>;
    /** 使用者確認的「多付／抵扣」（以 idx 為鍵）：這次仍算得出同一種才套用。 */
    rowAdjust?: Record<number, AdjustPick>;
    /** 金額不符按了「回填」（以 idx 為鍵）：照 rowNotePeriods（或預設期別）回填，不必填原因備註。 */
    rowFill?: Record<number, true>;
    done?: Set<string>;
}

const add = (o: Record<string, Set<string>>, k: string, v: string) => {
    (o[k] = o[k] || new Set()).add(v);
};

/** 回填到某期的一筆入帳：share＝這筆填進該期的金額；fee＝扣在這期的手續費（已含在 share 內）。 */
interface FillItem {
    r: ReconcileEntry;
    share: number;
    multi: boolean;
    fee: number;
}

/** 各期（客戶代號|期別）會被回填的入帳與金額（寫回 Excel 與算少付共用）。 */
function collectFills(results: ReadonlyArray<ReconcileEntry>, cust: Record<string, StmtCustomer>): Map<string, FillItem[]> {
    const fills = new Map<string, FillItem[]>();
    for (const r of results) {
        if (!(r.status === 'OK' || r.status === '需確認') || !r.alloc.length || !r.alloc[0][1].length) continue;
        // 已收過、還沒確認要回填哪期：不疊加，只在該期備註提醒
        if (r.paidDup && !r.paidChoice) continue;
        r.alloc.forEach(([code, run], ai) => run.forEach((per, i) => {
            if (r.sumGroup && !r.noteShares![i]) return;
            let share = cust[code].p[per].amt;
            const lastOfLast = i === run.length - 1 && ai === r.alloc.length - 1;
            if (r.fee && lastOfLast) share -= r.fee;
            if (r.alloc.length === 1 && run.length === 1) share = r.amt;
            if (r.noteShares) share = r.noteShares[i];
            if (r.allocShares) share = r.allocShares[ai][i];
            const k = code + '|' + per;
            if (!fills.has(k)) fills.set(k, []);
            fills.get(k)!.push({r, share, multi: run.length > 1 || r.alloc.length > 1, fee: lastOfLast && (!r.sumGroup || r.sumGroup.feeHere) ? r.fee : 0});
        }));
    }
    return fills;
}

/** 下一期：X上→X下；X下→X+1上（12 月下接 1 月上）。 */
export const nextPeriod = (per: string): string => {
    const m = parseInt(per, 10);
    return per.endsWith('上') ? `${m}下` : `${m % 12 + 1}上`;
};

/** 使用者原因備註寫了少付／要補的字樣。 */
const SHORT_WORDS = /少付|少給|少匯|要補|補\s*\d+\s*元?|下次補|下期補|下個月補/;

/** 備註裡寫的金額（少付／補 後面的數字，或「N元」）。 */
const memoAmount = (note: string): number | undefined => {
    const m = /(?:少付|少給|少匯|要補|補)\s*(\d+)|(\d+)\s*元/.exec(note);
    const n = m ? parseInt(m[1] ?? m[2], 10) : NaN;
    return Number.isFinite(n) ? n : undefined;
};

/**
 * 算少付：每期回填後「實收 < 明細」且差額 > 手續費 15，或使用者備註有少付／要補字樣（差額 > 0）。
 * 以實際差額為準；備註只寫手續費（差額在 30 內）不算。這次入帳都已補足的期別不算（已補收）。
 */
function calcShortfalls(results: ReadonlyArray<ReconcileEntry>, cust: Record<string, StmtCustomer>): Shortfall[] {
    const out: Shortfall[] = [];
    for (const [k, lst] of collectFills(results, cust)) {
        if (lst.some((x) => x.r.status !== 'OK')) continue;
        const cut = k.lastIndexOf('|');
        const code = k.slice(0, cut);
        const per = k.slice(cut + 1);
        const p = cust[code].p[per];
        const actual = (p.paid ?? 0) + lst.reduce((t, x) => t + x.share, 0);
        const fee = lst.reduce((t, x) => t + x.fee, 0);
        // 前面期別多付抵掉的部分視為已付
        const credit = (p.credit ?? 0) + lst.reduce((t, x) => t + (x.r.adjust?.kind === 'credit' && x.r.adjust.per === per ? x.r.adjust.amount : 0), 0);
        const diff = p.amt - actual - fee - credit;
        if (diff <= 0) continue;
        const notes = lst.map((x) => x.r.userNote).filter((x): x is string => !!x);
        const word = notes.some((n) => SHORT_WORDS.test(n));
        const feeOnly = !word && notes.some((n) => n.includes('手續費')) && diff <= FEE * 2;
        if (feeOnly || !(diff > FEE || word)) continue;
        const ref = notes.map(memoAmount).find((n): n is number => n !== undefined);
        const next = nextPeriod(per);
        out.push({
            code, per, short: diff, nextPer: next, nextInStmt: !!cust[code].p[next],
            ...(word && ref !== undefined && ref !== diff ? {memoNum: ref} : {}),
            idxs: lst.map((x) => x.r.idx),
        });
    }
    return out;
}

/** 備註已說明處理過（已補付／已處理）的期別，不算漏付。 */
const HANDLED_MEMO = /已補付|已處理/;

/**
 * 算漏付：同客戶某期 P 有實收（明細原本有、或本次確認回填），比 P 早的某期明細 > 0、
 * 沒有實收（明細原本沒有、本次也沒被任何入帳填到）就是漏付。
 * 觸發 P 有本次入帳的，漏付掛在那些入帳列；只有明細原本就有實收的，標 orphan 列成客戶列。
 * 排除：現付、單次付款、現金存款、支票未指定店家（不回填期別）；被略過的下期（不在 cust）；
 * 已知少付帶到的下一期（另有紅字提醒）；還在等使用者處理的金額不符預設回填期別；
 * 備註已標已補付／使用者原因備註說明已處理的期別。
 */
function calcMissed(
    results: ReadonlyArray<ReconcileEntry>, cust: Record<string, StmtCustomer>,
    periods: ReadonlyArray<string>, shortfalls: ReadonlyArray<Shortfall>,
): Missed[] {
    const fills = collectFills(results, cust);
    const order = (per: string): number => periods.indexOf(per);
    /** 客戶 → 本次確認回填到的期別與入帳。 */
    const paidBy = new Map<string, Map<string, ReconcileEntry[]>>();
    for (const [k, lst] of fills) {
        const cut = k.lastIndexOf('|');
        const code = k.slice(0, cut);
        const per = k.slice(cut + 1);
        const rs = lst.map((x) => x.r).filter((r) => r.status === 'OK' && !r.special && r.cash !== 'ok');
        if (!rs.length || order(per) < 0) continue;
        if (!paidBy.has(code)) paidBy.set(code, new Map());
        paidBy.get(code)!.set(per, rs);
    }
    const handledNote = new Set<string>();
    for (const r of results) if (r.userNote && HANDLED_MEMO.test(r.userNote)) for (const [code, run] of r.alloc) for (const per of run) handledNote.add(code + '|' + per);
    const out: Missed[] = [];
    for (const [code, c] of Object.entries(cust)) {
        const byPer = paidBy.get(code) ?? new Map<string, ReconcileEntry[]>();
        /** 有實收的期別（由舊到新）：本次回填的，加上明細原本就有的。 */
        const paidPers = periods.filter((per) => byPer.has(per) || !!c.p[per]?.paid);
        if (!paidPers.length) continue;
        const pending = results.filter((r) => r.status === '金額不符' && r.alloc[0]?.[0] === code);
        for (const q of periods) {
            const info = c.p[q];
            if (!info || info.amt <= 0 || info.paid || fills.has(code + '|' + q)) continue;
            if (info.memo && HANDLED_MEMO.test(info.memo)) continue;
            if (handledNote.has(code + '|' + q)) continue;
            if (shortfalls.some((sf) => sf.code === code && sf.nextPer === q)) continue;
            if (pending.some((r) => r.notePeriods?.includes(q))) continue;
            // 還在等使用者挑是哪一種多付／抵扣的期別
            if (results.some((r) => !r.adjust && r.adjusts?.some((a) => a.code === code && a.run.includes(q)))) continue;
            const later = paidPers.filter((per) => order(per) > order(q));
            if (!later.length) continue;
            const m: Missed = {code, per: q, amt: info.amt, paidPer: later[0]};
            const viaEntries = later.filter((per) => byPer.has(per));
            if (viaEntries.length) {
                for (const per of viaEntries) for (const r of byPer.get(per)!) {
                    r.missed = r.missed ?? [];
                    if (!r.missed.some((x) => x.code === code && x.per === q)) r.missed.push(m);
                }
            } else {
                const last = later[later.length - 1];
                m.orphan = true;
                m.lastPer = last;
                if (c.p[last].paidDate) m.lastDate = c.p[last].paidDate;
            }
            out.push(m);
        }
    }
    return out;
}

/** 入帳列要顯示的漏付說明（紅字用；同一筆跨多家店才加店名）。 */
export function missedLines(r: Pick<ReconcileEntry, 'missed'>, cust: Record<string, StmtCustomer>): string[] {
    const ms = r.missed ?? [];
    const multi = new Set(ms.map((m) => m.code)).size > 1;
    return ms.map((m) => `${multi ? cust[m.code].name + ' ' : ''}${m.per} 還沒付（明細 ${m.amt.toLocaleString()}）`);
}

export function reconcile(input: ReconcileInput): AutoReconcileResult {
    const {bank, acct, bankInfos} = input;
    const memory = input.memory ?? {};
    const rowMemory = input.rowMemory ?? {};
    const rowNotes = input.rowNotes ?? {};
    const rowNotePeriods = input.rowNotePeriods ?? {};
    const rowCashMode = input.rowCashMode ?? {};
    const rowPick = input.rowPick ?? {};
    const rowPaidChoice = input.rowPaidChoice ?? {};
    const rowMulti = input.rowMulti ?? {};
    const rowPeriod = input.rowPeriod ?? {};
    const rowNotThis = input.rowNotThis ?? {};
    const rowAdjust = input.rowAdjust ?? {};
    const rowFill = input.rowFill ?? {};
    const done = input.done ?? new Set<string>();
    if (input.stmts.length === 0) throw new Error('沒有月結明細');

    const stmts = input.stmts.map((x) => (x.skipLower ? {...x, data: dropLowerHalf(x.data, x.month)} : x));
    const MC = stmts[stmts.length - 1].month;
    const cust: Record<string, StmtCustomer & { alias: string[] }> = {};
    /** 各代號最新出現的期別順位（月份檔順序×2，下期+1），挑換號後的新代號用。 */
    const lastRank: Record<string, number> = {};
    stmts.forEach(({data}, si) => {
        for (const [code, v] of Object.entries(data)) {
            if (isNameKey(code)) continue;
            cust[code] = cust[code] || {name: v.name, p: {}, alias: []};
            Object.assign(cust[code].p, v.p);
            cust[code].name = v.name;
            cust[code].alias = [...new Set([...cust[code].alias, v.name])];
            for (const per of Object.keys(v.p)) lastRank[code] = Math.max(lastRank[code] ?? -1, si * 2 + (per.endsWith('下') ? 1 : 0));
        }
    });
    // 同一家換了店家編號（例：9 月 1028 曾先生、10 月起 3064 曾先生）：名稱相同、期別完全不重疊的代號併成同一家，
    // 以最新的代號為準；各期仍記著自己那一列的位置，回填照原列寫。同一期兩個代號都有的（同名不同店）不併。
    /** 被併掉的舊代號 → 併入的代號。 */
    const mergedInto: Record<string, string> = {};
    {
        const byAlias: Record<string, Set<string>> = {};
        for (const [c, v] of Object.entries(cust)) for (const a of v.alias) add(byAlias, norm(a), c);
        const seen = new Set<string>();
        for (const start of Object.keys(cust)) {
            if (seen.has(start)) continue;
            // 名稱（任一個月的名稱）相同的代號連成一群
            const group: string[] = [];
            const stack = [start];
            seen.add(start);
            while (stack.length) {
                const c = stack.pop()!;
                group.push(c);
                for (const a of cust[c].alias) for (const o of byAlias[norm(a)] ?? []) if (!seen.has(o)) { seen.add(o); stack.push(o); }
            }
            if (group.length < 2) continue;
            const pers = group.flatMap((c) => Object.keys(cust[c].p));
            if (new Set(pers).size !== pers.length) continue;
            const rep = [...group].sort((a, b) => (lastRank[b] ?? -1) - (lastRank[a] ?? -1))[0];
            for (const c of group) {
                if (c === rep) continue;
                cust[rep].p = {...cust[c].p, ...cust[rep].p};
                cust[rep].alias = [...new Set([...cust[rep].alias, ...cust[c].alias])];
                mergedInto[c] = rep;
                delete cust[c];
            }
        }
    }
    /** 舊代號（設定頁末五碼、使用者先前選的期別）換成併入後的代號。 */
    const canon = (c: string): string => mergedInto[c] ?? c;
    // 沒有店家編號的明細列：名稱只對到一個有編號的客戶就併進去，否則保留名稱鍵自成一個客戶
    const byName: Record<string, Set<string>> = {};
    for (const [c, v] of Object.entries(cust)) for (const a of v.alias) add(byName, norm(a), c);
    for (const {data} of stmts) {
        for (const [key, v] of Object.entries(data)) {
            if (!isNameKey(key)) continue;
            const hit = byName[norm(v.name)];
            const code = hit?.size === 1 ? [...hit][0] : key;
            cust[code] = cust[code] || {name: v.name, p: {}, alias: []};
            Object.assign(cust[code].p, v.p);
            cust[code].alias = [...new Set([...cust[code].alias, v.name])];
        }
    }
    const PERIODS = stmts.flatMap(({month, skipLower}) => (skipLower ? [`${month}上`] : [`${month}上`, `${month}下`]));
    const monthsTxt = stmts.map((x) => x.month).join('、');
    const name2code: Record<string, string> = {};
    for (const [c, v] of Object.entries(cust)) for (const a of v.alias) if (!(a in name2code)) name2code[a] = c;

    // 期別結帳日：上=15日，下=月底；付款日早於結帳日就不可能付那一期
    const perMonth = (per: string): number => parseInt(per, 10);
    const closeOf = (per: string, payDate: string): Date => {
        const [py, pm] = payDate.split('/').map(Number);
        const m = perMonth(per);
        let y = py;
        if (m > pm + 6) y -= 1;
        if (m < pm - 6) y += 1;
        return per.endsWith('上') ? new Date(y, m - 1, 15) : new Date(y, m, 0);
    };
    const toDate = (d: string): Date => {
        const [y, m, dd] = d.split('/').map(Number);
        return new Date(y, m - 1, dd);
    };
    const avail = (per: string, date: string): boolean => !date || closeOf(per, date) <= toDate(date);
    const isCur = (per: string): boolean => perMonth(per) === MC;
    const names = Object.keys(name2code);
    const toCodes = (n: string): string[] => {
        const sc = names.map((x) => [sim(n, x), x] as const).sort((a, b) => b[0] - a[0]);
        if (!sc.length || sc[0][0] < 0.6) return [];
        const top = sc[0][0];
        return [...new Set(sc.filter(([v]) => v >= top - 0.05 && v >= 0.6).map(([, x]) => name2code[x]))];
    };

    // 對照資料（選用的末五碼資料 .xlsx）
    const hist: Record<string, Set<string>> = {};
    const hist2: Record<string, Set<string>> = {};
    const tail: Record<string, Set<string>> = {};
    const tail4: Record<string, Set<string>> = {};
    const tail5: Record<string, Set<string>> = {};
    const namekey: Record<string, Set<string>> = {};
    const override: Record<string, MemoryEntry> = {};
    for (const r of acct) {
        if (/已確認|現付|單次付款/.test(r.flag)) override[r.val] = {name: r.name, flag: r.flag};
        if (r.flag === '歷史') {
            add(hist, r.val, r.name);
            continue;
        }
        let v = r.val;
        if (v.includes('**')) v = v.split('**')[1];
        const d = v.replace(/\D/g, '');
        if (d && d.length === v.length) {
            if (d.length === 4) {
                add(tail, d, JSON.stringify([r.name, r.reg]));
                add(tail4, d, JSON.stringify([r.name, r.reg]));
            } else if (d.length === 5) {
                add(tail, d.slice(0, 4), JSON.stringify([r.name, r.reg]));
                add(tail5, d, JSON.stringify([r.name, r.reg]));
            }
        } else if (!d) add(namekey, v, r.name);
    }
    for (const [k, v] of Object.entries(hist)) {
        if (!/^\d{6,}/.test(k) && mkey(k).includes('#')) v.forEach((n) => add(hist2, mkey(k), n));
    }
    for (const [k, v] of Object.entries(memory)) override[k] = v;

    /** 設定頁末五碼：店家編號存在於明細時直接用代號；否則退回店名比對（以線別篩選）。 */
    const codesFromInfo = (info: BankInfo): string[] => {
        const code = canon(info.storeCode.trim());
        if (code && cust[code]) return [code];
        let t = toCodes(info.customerName);
        const line = /\d/.exec(info.customerLine)?.[0];
        if (line) {
            const f = t.filter((x) => x[0] === line);
            if (f.length) t = f;
        }
        return t;
    };

    /** 名稱完全相同（明細代號或明細客戶名稱）才算，不做模糊比對。 */
    const exactCodeOf = (n: string): string | undefined => (cust[n] ? n : name2code[n]);
    const codesOfName = (n: string): string[] => {
        const exact = exactCodeOf(n);
        return exact ? [exact] : toCodes(n);
    };

    function candidates(key: string, idx: number, post = false, ignoreOv = false): { c: string[]; missing: string[]; src: string } {
        const ov = ignoreOv ? undefined : rowMemory[idx] || override[key];
        if (ov) {
            // 現付帳號走到這裡表示使用者選了這筆照月結回填，照客戶名稱找期別
            // 多店帳號：名稱以 MULTI_SEP 串起（店名本身含此字的照整個名稱找）
            const nms = ov.names?.length ? ov.names
                : (name2code[ov.name] || !ov.name.includes(MULTI_SEP)) ? [ov.name]
                    : ov.name.split(MULTI_SEP).map((x) => x.trim()).filter(Boolean);
            // 新客戶：記下時清單沒有這家，之後明細出現「名稱完全相同」的客戶就照明細回填；不做模糊比對
            const t = ov.flag.includes('新客戶')
                ? [...new Set(nms.map((n) => exactCodeOf(n.trim())).filter((x): x is string => !!x))]
                : [...new Set(nms.flatMap(codesOfName))];
            return {c: t, missing: t.length ? [] : [ov.name], src: '已確認'};
        }
        let c: string[] = [];
        const missing: string[] = [];
        let src = '';
        for (const h of (hist[key] || hist2[mkey(key)] || [])) {
            const t = toCodes(h);
            c.push(...t);
            if (!t.length) missing.push(h);
        }
        if (c.length || missing.length) src = '歷史紀錄';
        if (!c.length && !missing.length) {
            const a = acct4(key);
            const p5 = post ? postTail5(key) : null;
            const infos = key ? findMatchesFromCandidates(post ? postKeyForms(key) : [key], bankInfos) : [];
            for (const info of infos) {
                const t = codesFromInfo(info);
                c.push(...t);
                if (!t.length) missing.push(info.customerName);
                src = a || p5 ? '末五碼' : '末五碼(戶名)';
            }
            const tailHits = a ? tail[a] : p5 ? new Set([...(tail5[p5] || []), ...(tail4[p5.slice(1)] || [])]) : undefined;
            if (tailHits?.size) {
                for (const j of tailHits) {
                    const [nm, reg] = JSON.parse(j) as [string, number | null];
                    let t = toCodes(nm);
                    if (reg) {
                        const f = t.filter((x) => x[0] === String(reg));
                        if (f.length) t = f;
                    }
                    c.push(...t);
                    if (!t.length) missing.push(nm);
                }
                src = '末五碼';
            }
            for (const nm of (post ? postKeyForms(key).flatMap((f) => [...(namekey[f] || [])]) : [...(namekey[key] || [])])) {
                c.push(...toCodes(nm));
                src = '末五碼(戶名)';
            }
            // 有命中代號的就不再列「不在明細」的同名資料
            if (c.length) missing.length = 0;
        }
        if (!c.length && !missing.length && !acct4(key) && !(post && postTail5(key))) {
            const k2 = stripMemo(key);
            if (k2) {
                c = toCodes(k2);
                src = '備註名稱';
            }
        }
        return {c: [...new Set(c)], missing: [...new Set(missing)], src};
    }

    const RUNS: string[][] = [];
    for (let L = 1; L <= Math.min(6, PERIODS.length); L++) {
        for (let i = 0; i + L <= PERIODS.length; i++) RUNS.push(PERIODS.slice(i, i + L));
    }
    // 跳期付款（例：8上+9上，中間那期之前已付）：最多 3 期的非連續組合
    const contiguous = (r: ReadonlyArray<string>): boolean =>
        r.every((p, i) => i === 0 || PERIODS.indexOf(p) === PERIODS.indexOf(r[i - 1]) + 1);
    for (const n of [2, 3]) for (const cs of combos(PERIODS, n)) if (!contiguous(cs)) RUNS.push(cs);
    const prefKey = (r: ReadonlyArray<string>): number[] => [
        contiguous(r) ? 0 : 1,
        (r.length > 1 && !r.every(isCur)) ? 1 : 0,
        -PERIODS.indexOf(r[r.length - 1]),
        r.length,
    ];
    const PREF = new Map([...RUNS].sort((a, b) => cmpArr(prefKey(a), prefKey(b))).map((r, i) => [r.join(), i]));
    const pref = (run: ReadonlyArray<string>): number => PREF.get(run.join()) ?? 0;

    /**
     * 一期可對的金額：未收＝明細金額；已收過（實收金額 > 0）＝明細金額但標為已收過；
     * 部分付款（實收 < 明細）另可對差額＝補付尾款，不算已收過；差額已由前面期別多付抵掉的視為付清。
     */
    const amtsOf = (c: PeriodCell): Array<{ v: number; stale: boolean }> => {
        if (!c.paid) return [{v: c.amt, stale: false}];
        const due = c.amt - c.paid - (c.credit ?? 0);
        return [...(due > 0 ? [{v: due, stale: false}] : []), {v: c.amt, stale: true}];
    };

    /**
     * 單一客戶依金額找期別：優先所有期別都還沒收款、也還沒被本次其他入帳對到的組合；
     * 只有含已收過期別的組合對得上時，stale 列出已收過的期別。shares＝有補付尾款時各期回填金額。
     */
    function classify(amt: number, code: string, date: string, busy?: ReadonlySet<string>, fees: ReadonlyArray<number> = [0, FEE]): ClassHit | null {
        const p = cust[code].p;
        let best: { k: number[]; hit: ClassHit } | null = null;
        for (const run of RUNS) {
            if (!run.every((x) => p[x])) continue;
            if (!avail(run[run.length - 1], date)) continue;
            const isBusy = run.some((x) => busy?.has(code + '|' + x)) ? 1 : 0;
            const walk = (i: number, vals: number[], stale: string[]): void => {
                if (i < run.length) {
                    for (const a of amtsOf(p[run[i]])) walk(i + 1, [...vals, a.v], a.stale ? [...stale, run[i]] : stale);
                    return;
                }
                const tot = vals.reduce((t, v) => t + v, 0);
                const tail = vals.some((v, j) => v !== p[run[j]].amt);
                for (const fee of fees) {
                    if (tot - fee !== amt) continue;
                    const k = [stale.length ? 1 : 0, isBusy, pref(run), fee];
                    if (best && cmpArr(k, best.k) >= 0) continue;
                    best = {k, hit: {run, fee, stale, ...(tail ? {shares: vals.map((v, j) => (j === vals.length - 1 ? v - fee : v))} : {})}};
                }
            };
            walk(0, [], []);
        }
        return best ? (best as { hit: ClassHit }).hit : null;
    }

    /** 期別所在月份不晚於入帳月份（例：11/23 可算 11下，不能算 12上）。 */
    const inPayMonth = (per: string, date: string): boolean => {
        const c = closeOf(per, date);
        const d = toDate(date);
        return c.getFullYear() * 12 + c.getMonth() <= d.getFullYear() * 12 + d.getMonth();
    };
    /**
     * 提前付款：結帳日前先付當期（例：11/23 付 10下+11上+11下）。只在原本規則湊不出來時用：
     * 組合裡至少一期結帳日還沒到、但都在入帳月份（含）以前；各期都未收、明細有金額；
     * 加總與入帳金額完全相等（不扣手續費、不補尾款）。early＝結帳日還沒到的期別。
     */
    function classifyEarly(amt: number, code: string, date: string, busy?: ReadonlySet<string>): (ClassHit & { early: string[] }) | null {
        if (!date) return null;
        const p = cust[code].p;
        let best: { k: number[]; hit: ClassHit & { early: string[] } } | null = null;
        for (const run of RUNS) {
            if (!run.every((x) => p[x] && p[x].amt > 0 && !p[x].paid)) continue;
            const last = run[run.length - 1];
            if (avail(last, date) || !inPayMonth(last, date)) continue;
            if (run.reduce((t, x) => t + p[x].amt, 0) !== amt) continue;
            const k = [run.some((x) => busy?.has(code + '|' + x)) ? 1 : 0, pref(run)];
            if (best && cmpArr(k, best.k) >= 0) continue;
            best = {k, hit: {run, fee: 0, stale: [], early: run.filter((x) => !avail(x, date))}};
        }
        return best ? best.hit : null;
    }

    /** 某店可回填的未收期別（已收過的不算；付款日早於結帳日的期別也不算）。 */
    const openPers = (code: string, date: string): string[] =>
        PERIODS.filter((k) => cust[code].p[k] && !cust[code].p[k].paid && avail(k, date));

    // 多家店合併匯款：每家連續 1~4 期未收期別，容許扣手續費 0 / 15 / 30
    const COMBO_RUNS = RUNS.filter((r) => r.length <= 4 && contiguous(r));
    const COMBO_FEES = [0, FEE, FEE * 2];
    /** 解太多就不再找（都會列為需確認）。 */
    const COMBO_CAP = 20;
    type ComboHit = { alloc: Array<[string, string[]]>; fee: number; k: number[] };
    /**
     * 2~3 家店的期別組合湊入帳金額；回傳依偏好（沒被本次其他入帳對到、店數少、期別舊、手續費少）排序的所有解。
     * 最後一家用「金額 → 期別」索引直接查，3 家 × 每家數十種連續段也只要幾千次運算。
     */
    function combo(amt: number, codes: ReadonlyArray<string>, date: string, comboFees: ReadonlyArray<number> = COMBO_FEES, busy?: ReadonlySet<string>): ComboHit[] {
        const open = new Map(codes.map((c) => [c, new Set(openPers(c, date))]));
        const opts = new Map(codes.map((c) => [c, COMBO_RUNS
            .filter((r) => r.every((x) => open.get(c)!.has(x)))
            .map((run) => ({run, sum: run.reduce((t, x) => t + cust[c].p[x].amt, 0)}))]));
        const out: ComboHit[] = [];
        for (const n of [2, 3]) {
            for (const cs of combos(codes, n)) {
                const last = cs[n - 1];
                const bySum = new Map<number, string[][]>();
                for (const o of opts.get(last)!) bySum.set(o.sum, [...(bySum.get(o.sum) ?? []), o.run]);
                const rec = (i: number, pick: string[][], tot: number): void => {
                    if (out.length >= COMBO_CAP) return;
                    if (i === n - 1) {
                        for (const fee of comboFees) {
                            for (const run of bySum.get(amt + fee - tot) ?? []) {
                                const alloc: Array<[string, string[]]> = cs.map((c, j) => [c, j < n - 1 ? pick[j] : run]);
                                const old = alloc.reduce((t, [, r]) => t + PERIODS.indexOf(r[r.length - 1]), 0);
                                // 本次前面的入帳已對到的期別排在後面
                                const taken = alloc.some(([c, r]) => r.some((x) => busy?.has(c + '|' + x))) ? 1 : 0;
                                out.push({alloc, fee, k: [taken, n, old, fee]});
                            }
                        }
                        return;
                    }
                    for (const o of opts.get(cs[i])!) rec(i + 1, [...pick, o.run], tot + o.sum);
                };
                rec(0, [], 0);
            }
        }
        out.sort((a, b) => cmpArr(a.k, b.k));
        // 有沒被本次其他入帳對到的組合，就不再列已被對走的期別
        return out[0]?.k[0] === 0 ? out.filter((x) => x.k[0] === 0) : out;
    }
    /** 手動選期別的候選：每家店與它的未收期別。 */
    const multiOptionsOf = (codes: ReadonlyArray<string>, date: string): MultiOption[] => codes.map((code) => ({
        code, name: cust[code].name, periods: openPers(code, date).map((per) => ({per, amt: cust[code].p[per].amt})),
    }));
    /**
     * 前面期別多付、還沒被抵用的金額（只算 before 那期以前的多付），由舊到新。
     * 實收含本次已確認的回填；少付（超過手續費）與備註記著的抵扣都先從最舊的多付扣掉，避免重複抵。
     */
    function openCredits(code: string, before: string): Array<{ per: string; left: number }> {
        const p = cust[code].p;
        const now = new Map<string, { paid: number; credit: number; fee: number }>();
        for (const [k, lst] of collectFills(results, cust)) {
            const cut = k.lastIndexOf('|');
            if (k.slice(0, cut) !== code) continue;
            const per = k.slice(cut + 1);
            // 還沒確認的回填：多付不能拿來抵，但它用掉的抵扣要先保留
            const ok = lst.filter((x) => x.r.status === 'OK');
            now.set(per, {
                paid: ok.reduce((t, x) => t + x.share, 0),
                credit: lst.reduce((t, x) => t + (x.r.adjust?.kind === 'credit' && x.r.adjust.per === per ? x.r.adjust.amount : 0), 0),
                fee: ok.reduce((t, x) => t + x.fee, 0),
            });
        }
        const over: Array<{ per: string; left: number }> = [];
        let used = 0;
        for (const per of PERIODS) {
            const c = p[per];
            if (!c || c.amt <= 0) continue;
            const n = now.get(per);
            const paid = (c.paid ?? 0) + (n?.paid ?? 0);
            const credit = (c.credit ?? 0) + (n?.credit ?? 0);
            const diff = paid ? paid + (n?.fee ?? 0) - c.amt : 0;
            if (diff > 0 && PERIODS.indexOf(per) < PERIODS.indexOf(before)) over.push({per, left: diff});
            const short = diff < -FEE && !c.memo?.includes('手續費') ? -diff : 0;
            used += Math.max(short, credit);
        }
        for (const o of over) {
            const take = Math.min(o.left, used);
            o.left -= take;
            used -= take;
        }
        return over.filter((o) => o.left > 0);
    }

    /** 金額不符的入帳：列出「多付 1～30 元」與「前面期別多付抵扣（完全相等）」的可能，依偏好排序。 */
    function adjustOptions(r: ReconcileEntry, code: string): AdjustOption[] {
        const p = cust[code].p;
        const taken = new Set(results.filter((x) => x !== r && (x.status === 'OK' || x.status === '需確認'))
            .flatMap((x) => x.alloc.flatMap(([cd, run]) => (cd === code ? run : []))));
        const open = new Set(openPers(code, r.date).filter((k) => p[k].amt > 0 && !taken.has(k)));
        const out: Array<{ k: number[]; o: AdjustOption }> = [];
        const lab = (run: string[], text: string): string => `${fmtAlloc([[code, run]])}（${text}）`;
        for (const run of RUNS) {
            if (!run.every((x) => open.has(x))) continue;
            const amts = run.map((x) => p[x].amt);
            const diff = r.amt - amts.reduce((t, v) => t + v, 0);
            if (diff > 0 && diff <= OVERPAY_MAX) {
                const text = `多付 ${diff} 元`;
                out.push({k: [pref(run), 0], o: {
                    kind: 'over', code, run, amount: diff, per: run[run.length - 1], memo: `多付${diff}`, text, label: lab(run, text),
                    shares: amts.map((v, i) => (i === amts.length - 1 ? v + diff : v)),
                }});
            } else if (diff < 0) {
                const src = openCredits(code, run[0]);
                if (src.reduce((t, x) => t + x.left, 0) !== -diff) continue;
                // 抵在最後面、金額夠抵的那一期（抵完要還有實收，才記得到收款日）
                const at = amts.map((v) => v > -diff).lastIndexOf(true);
                if (at < 0) continue;
                const pers = src.map((x) => x.per);
                const text = `${pers.join('、')}多付 ${(-diff).toLocaleString()} 抵扣`;
                out.push({k: [pref(run), 1], o: {
                    kind: 'credit', code, run, amount: -diff, per: run[at], memo: creditMemo(pers, -diff), text, label: lab(run, text),
                    shares: amts.map((v, i) => (i === at ? v + diff : v)),
                }});
            }
        }
        return out.sort((a, b) => cmpArr(a.k, b.k)).map((x) => x.o);
    }

    /** 已收過期別的說明資料。 */
    const dupOf = (code: string, pers: ReadonlyArray<string>): PaidDup[] => pers.map((per) => {
        const c = cust[code].p[per];
        return {code, per, paid: c.paid ?? 0, ...(c.paidDate ? {date: c.paidDate} : {})};
    });

    // 依金額推測：單期或連續 2~4 期，容許扣手續費 15 / 30
    const GUESS_RUNS = RUNS.filter((r) => r.length <= 4 && contiguous(r));
    const GUESS_FEES = [0, FEE, FEE * 2];
    const GUESS_LIMIT = 8;
    function guess(amt: number, date: string, used: ReadonlySet<string>, fees: ReadonlyArray<number> = GUESS_FEES): GuessPick[] {
        const out: Array<GuessPick & { k: number[] }> = [];
        for (const [code, v] of Object.entries(cust)) {
            for (const run of GUESS_RUNS) {
                if (!run.every((x) => v.p[x] && !v.p[x].paid && !used.has(code + '|' + x))) continue;
                if (!avail(run[run.length - 1], date)) continue;
                const tot = run.reduce((t, x) => t + v.p[x].amt, 0);
                const fee = fees.find((f) => tot - f === amt);
                if (fee !== undefined) out.push({code, run, fee, k: [fee, run.length, pref(run)]});
            }
        }
        return out.sort((a, b) => cmpArr(a.k, b.k)).map(({code, run, fee}) => ({code, run, fee}));
    }

    const OLD = new RegExp('(' + [MC - 1, MC - 2]
        .flatMap((m) => mforms(m))
        .flatMap((f) => ['月', '上', '下'].map((x) => f + x))
        .join('|') + ')');
    const fmtAlloc = (alloc: Array<[string, string[]]>): string => alloc
        .map(([c, run]) => `${cust[c].name} ${run.length < 3 || !contiguous(run)
            ? run.join('+')
            : run[0] + '~' + run[run.length - 1]}`)
        .join(' + ');

    /** 已被本次「已紀錄」入帳認領的明細期別（客戶代號|期別）：同一期只能認領一次。 */
    const recordedPers = new Set<string>();
    /** 子集合最多列舉的期別數（同一天收款的期別通常只有幾期）。 */
    const RECORDED_MAX = 12;
    /**
     * 已紀錄：候選店明細上「已收過、收款日＝入帳日、還沒被本次其他入帳認領」的期別，
     * 有一組實收金額加總剛好＝入帳金額（不考慮手續費），就是上次已回填過的同一筆。
     * 多組時取店數少、期數少、期別舊的。
     */
    function recordedHit(b: BankEntry, codes: ReadonlyArray<string>): PaidDup[] | null {
        const dt = md(b.date);
        const items = codes.flatMap((code) => PERIODS
            .filter((k) => { const c = cust[code].p[k]; return !!c?.paid && c.paidDate === dt && !recordedPers.has(code + '|' + k); })
            .map((per) => ({code, per, paid: cust[code].p[per].paid!, i: PERIODS.indexOf(per)})));
        if (!items.length || items.length > RECORDED_MAX) return null;
        let best: { k: number[]; pick: typeof items } | null = null;
        for (let mask = 1; mask < 1 << items.length; mask++) {
            const pick = items.filter((_, j) => mask & (1 << j));
            if (pick.reduce((t, x) => t + x.paid, 0) !== b.amt) continue;
            const k = [new Set(pick.map((x) => x.code)).size, pick.length, pick.reduce((t, x) => t + x.i, 0)];
            if (!best || cmpArr(k, best.k) < 0) best = {k, pick};
        }
        return best ? best.pick.map(({code, per, paid}) => ({code, per, paid, date: dt})) : null;
    }

    let skipped = 0;
    const results: ReconcileEntry[] = [];
    /** 現付列對不到明細客戶時，顯示記住的名稱 */
    const cashNames: Record<number, string> = {};
    const toGuess: ReconcileEntry[] = [];
    bank.forEach((b, idx) => {
        if (done.has(doneKey(b))) {
            skipped++;
            return;
        }
        // 支票：只認金額完全相等（不扣手續費）；備註的號碼是郵局代收流水號，不拿來對應店家
        const chq = isChequeKind(b.kind);
        const fees = chq ? [0] : [0, FEE];
        const spOv = rowMemory[idx] || override[b.key];
        const special = spOv && specialOf(spOv.flag);
        if (special) {
            const memo = rowNotes[idx]?.trim();
            results.push({
                ...b, idx, alloc: [], fee: 0, status: 'OK', cand: [], src: `已確認（${special}）`,
                confirmed: true, custNames: [], special,
                who: special === ONE_OFF_FLAG ? `${spOv.name}（單次付款）` : special === CHEQUE_FLAG ? '支票（未指定店家）' : DEPOSIT_FLAG,
                note: (memo ? `備註：${memo}；` : '') + (special === CHEQUE_FLAG ? '支票（未指定店家）' : special),
                ...(memo ? {userNote: memo} : {}),
            });
            return;
        }
        const cashOv = spOv;
        if (cashOv && isCashFlag(cashOv.flag) && rowCashMode[idx] !== 'period') {
            // 現付：不歸期別，直接算已對上；但金額剛好等於某期（或可組合期別）明細時，可能改月結了，先請使用者確認
            const codes = codesOfName(cashOv.name);
            const res: ReconcileEntry = {
                ...b, idx, alloc: [], fee: 0, status: 'OK', note: '', cand: codes, src: '已確認（現付）',
                confirmed: true, who: '', custNames: [],
            };
            const hit = rowCashMode[idx] === 'cash' ? undefined
                : codes.map((x) => ({x, r: classify(b.amt, x, b.date)}))
                    .find((h): h is { x: string; r: ClassHit } => h.r !== null);
            if (hit) {
                Object.assign(res, {
                    alloc: [[hit.x, hit.r.run]], fee: hit.r.fee, status: '需確認', cash: 'warn',
                    note: `此帳號記為現付，但金額剛好等於 ${hit.r.run.join('+')} 明細，可能改月結了`,
                });
            } else {
                const memo = rowNotes[idx]?.trim();
                Object.assign(res, {
                    alloc: codes.length ? [[codes[0], []]] : [], cash: 'ok',
                    note: (memo ? `備註：${memo}；` : '') + CASH_FLAG,
                    ...(memo ? {userNote: memo} : {}),
                });
                cashNames[idx] = cashOv.name;
            }
            results.push(res);
            return;
        }
        const pick0 = rowPick[idx];
        const pick = pick0 && {...pick0, code: canon(pick0.code)};
        if (pick && cust[pick.code] && pick.run.length && pick.run.every((x) => cust[pick.code].p[x])) {
            results.push({
                ...b, idx, alloc: [[pick.code, pick.run]], fee: pick.fee, status: 'OK', cand: [pick.code],
                src: '已確認', note: '依金額推測，已確認', confirmed: true, who: '', custNames: [],
            });
            return;
        }
        const mp = rowMulti[idx]?.map(([cd, run]): [string, string[]] => [canon(cd), run]);
        if (mp?.length && mp.every(([cd, run]) => cust[cd] && run.length && run.every((x) => cust[cd].p[x]))) {
            // 手動選各店期別：每期填明細金額，差額落在最後一期；差額 0/-15/-30 當手續費，其他差額要有備註
            const shares = mp.map(([cd, run]) => run.map((x) => cust[cd].p[x].amt));
            const diff = b.amt - shares.flat().reduce((t, v) => t + v, 0);
            const fee = COMBO_FEES.includes(-diff) ? -diff : 0;
            const memo = rowNotes[idx]?.trim();
            const lastShares = shares[shares.length - 1];
            lastShares[lastShares.length - 1] += diff;
            if ((fee || !diff || memo) && lastShares[lastShares.length - 1] > 0) {
                const codes = [...new Set([...candidates(b.key, idx, b.bank === POST_OFFICE_MARK).c, ...mp.map(([cd]) => cd)])];
                results.push({
                    ...b, idx, alloc: mp, fee, status: 'OK', cand: codes, src: '已確認', confirmed: true, who: '', custNames: [],
                    allocShares: shares, manualMulti: true, multiOptions: multiOptionsOf(codes, b.date),
                    note: (memo ? `備註：${memo}；` : '') + '手動選各店期別' + (diff && !fee ? `，差額 ${diff.toLocaleString()} 落在 ${cust[mp[mp.length - 1][0]].name} ${mp[mp.length - 1][1].slice(-1)[0]}` : ''),
                    ...(memo ? {userNote: memo} : {}),
                });
                return;
            }
        }
        const {c, missing, src} = candidates(b.key, idx, b.bank === POST_OFFICE_MARK);
        if (rowNotThis[idx] && c.length && AUTO_MATCH_SRCS.includes(src)) {
            // 不是這家：只取消這一筆的配對（cand 清空，後面補少付、漏付都不會再拿這幾家來對）
            const nms = c.map((x) => cust[x].name);
            results.push({
                ...b, idx, alloc: [], fee: 0, status: '找不到', cand: [], src: '', confirmed: false, who: '', custNames: [],
                notThis: {names: nms, src},
                note: `已標「不是這家」（原本依${src}配到 ${nms.join('、')}）`,
            });
            return;
        }
        // 多家店合併匯款的候選店：記憶只記了其中一家時，也把末五碼設定裡同帳號的其他店算進來（記憶的那家要在設定裡）
        let mc = c;
        if (c.length === 1 && src === '已確認') {
            const set = candidates(b.key, idx, b.bank === POST_OFFICE_MARK, true).c;
            if (set.length > 1 && set.includes(c[0])) mc = set;
        }
        // 已紀錄：明細上已回填過這筆（重新上傳回填過的明細時），不用確認、不重複回填
        const rec = mc.length ? recordedHit(b, mc) : null;
        if (rec) {
            rec.forEach((d) => recordedPers.add(d.code + '|' + d.per));
            const alloc: Array<[string, string[]]> = [];
            for (const d of [...rec].sort((x, y) => PERIODS.indexOf(x.per) - PERIODS.indexOf(y.per))) {
                const a = alloc.find(([cd]) => cd === d.code);
                if (a) a[1].push(d.per);
                else alloc.push([d.code, [d.per]]);
            }
            const multiStore = alloc.length > 1;
            const ordered = alloc.flatMap(([cd, run]) => run.map((per) => rec.find((d) => d.code === cd && d.per === per)!));
            results.push({
                ...b, idx, alloc, fee: 0, status: '已紀錄', cand: mc, src, confirmed: src === '已確認', who: '', custNames: [],
                recorded: ordered,
                note: `明細已回填過（${ordered.map((d) => `${multiStore ? cust[d.code].name + ' ' : ''}${d.per} 實收 ${d.paid.toLocaleString()}`).join('、')}，收款日 ${md(b.date)}）`,
            });
            return;
        }
        const res: ReconcileEntry = {
            ...b, idx, alloc: [], fee: 0, status: '找不到', note: '', cand: c, src,
            confirmed: false, who: '', custNames: [],
        };
        // 本次前面的入帳已對到的期別（比對時排在未被對到的期別後面）
        const busy = new Set(results.flatMap((r) => (r.status === 'OK' || r.status === '需確認')
            ? r.alloc.flatMap(([cd, run]) => run.map((per) => cd + '|' + per)) : []));
        const hits = c.map((x) => ({x, r: classify(b.amt, x, b.date, busy, fees)}))
            .filter((h): h is { x: string; r: ClassHit } => h.r !== null);
        // 單店只對得上「已收過」的期別時，先看看多家店合併有沒有乾淨（都還沒收）的組合，有就採用
        const early = mc.length > 1 && hits.every((h) => h.r.stale.length) ? combo(b.amt, mc, b.date, chq ? [0] : COMBO_FEES, busy) : [];
        if (hits.length && !early.length) {
            const hk = (h: { r: ClassHit }): number[] => [h.r.stale.length ? 1 : 0, pref(h.r.run), h.r.fee];
            hits.sort((a, b2) => cmpArr(hk(a), hk(b2)));
            const h = hits[0];
            res.alloc = [[h.x, h.r.run]];
            res.fee = h.r.fee;
            res.status = ((hits.length === 1 && src !== '末五碼') || c.length === 1) ? 'OK' : '需確認';
            if (hits.length > 1 && c.length > 1) res.note = '其他可能：' + hits.slice(1).map((h2) => cust[h2.x].name).join('、');
            if (src === '末五碼' && c.length > 1 && hits.length === 1) res.status = 'OK';
            if (h.r.shares) {
                res.noteShares = h.r.shares;
                res.note = [`補付尾款（${h.r.run.filter((x) => cust[h.x].p[x].paid).join('、')}）`, res.note].filter(Boolean).join('；');
            }
            // 只對得上已收過款的期別：可能是付別期，請使用者確認
            if (h.r.stale.length) {
                res.paidDup = dupOf(h.x, h.r.stale);
                res.status = '需確認';
            }
        } else {
            const cms = early.length ? early : mc.length > 1 ? combo(b.amt, mc, b.date, chq ? [0] : COMBO_FEES, busy) : [];
            // 原本規則湊不出來：已知客戶結帳日前提早付當期、金額完全相等的，照一般對上回填
            const pre = cms.length ? [] : c.map((x) => ({x, r: classifyEarly(b.amt, x, b.date, busy)}))
                .filter((h): h is { x: string; r: ClassHit & { early: string[] } } => h.r !== null)
                .sort((a, b2) => pref(a.r.run) - pref(b2.r.run));
            if (pre.length) {
                const h = pre[0];
                res.alloc = [[h.x, h.r.run]];
                res.fee = 0;
                res.status = (pre.length === 1 || c.length === 1) ? 'OK' : '需確認';
                res.note = `提前付款（${h.r.early.join('、')} 結帳日前付）`;
                if (pre.length > 1) res.note += '；其他可能：' + pre.slice(1).map((h2) => cust[h2.x].name).join('、');
            } else if (cms.length) {
                Object.assign(res, {alloc: cms[0].alloc, fee: cms[0].fee, status: 'OK', note: '多家店合併匯款', cand: mc});
                if (cms.length > 1) {
                    // 不同期別組合都對得上：列為需確認，讓使用者挑
                    const lab = (h: ComboHit): string => fmtAlloc(h.alloc) + (h.fee ? `（扣手續費${h.fee}）` : '');
                    res.multiAlts = cms.slice(0, GUESS_LIMIT).map((h) => ({alloc: h.alloc, fee: h.fee, label: lab(h)}));
                    res.status = '需確認';
                    res.note = `多家店合併匯款，有 ${cms.length >= COMBO_CAP ? `${COMBO_CAP} 種以上` : `${cms.length} 種`}期別組合對得上；採用 ${lab(cms[0])}；其他可能：`
                        + res.multiAlts.slice(1).map((x) => x.label).join('、');
                }
            } else if (c.length === 1) {
                Object.assign(res, {alloc: [[c[0], []]], status: '金額不符'});
            } else if (c.length) {
                Object.assign(res, {status: '需確認', note: '可能客戶：' + c.map((x) => cust[x].name).join('、') + '，金額皆對不上'});
                // 備註名稱只是名字片段（例：「吐司」配到一堆吐司店），金額都湊不上時也依金額推測（推測不到就維持原樣）
                if (src === '備註名稱') {
                    res.memoCand = c.map((x) => cust[x].name);
                    toGuess.push(res);
                }
            } else if (missing.length && src === '已確認') {
                const ov = rowMemory[idx] || override[b.key];
                Object.assign(res, {status: '不在明細', note: `${missing[0]}：${ov?.flag ?? ''}`, nameHint: missing[0]});
            } else if (missing.length) {
                Object.assign(res, {status: '不在明細', nameHint: missing[0], note: `帳號對應到「${missing.join('、')}」，但不在${monthsTxt}月明細表`});
            } else if (b.kind === '現金' && b.bank === '存款機') {
                Object.assign(res, {status: '不在明細', note: '存款機現金存入（可能是自己存現金/收現）'});
            } else {
                // 等其他入帳都比對完，再用金額在尚未收款的期別裡推測（避免搶走已明確對到的期別）
                Object.assign(res, {status: '找不到', note: '帳號/備註沒有紀錄'});
                toGuess.push(res);
            }
        }
        if (src === '已確認' && res.status === '需確認' && res.alloc.length && !res.paidDup && !res.multiAlts) res.status = 'OK';
        if (mc.length > 1 && !(cashOv && isCashFlag(cashOv.flag))) res.multiOptions = multiOptionsOf(mc, b.date);
        res.confirmed = src === '已確認';
        // 記成新客戶的帳號，明細已出現同名客戶：照明細回填，註明原因
        const newOv = src === '已確認' && c.length ? (rowMemory[idx] || override[b.key]) : undefined;
        if (newOv?.flag.includes('新客戶')) res.note = '新客戶已出現在明細，照明細回填' + (res.note ? '；' + res.note : '');
        if (cashOv && isCashFlag(cashOv.flag)) {
            res.cash = 'period';
            res.note = '此帳號記為現付，這筆照月結比對' + (res.note ? '；' + res.note : '');
        }
        results.push(res);
    });

    // 同客戶多筆加總
    const byC: Record<string, ReconcileEntry[]> = {};
    for (const r of results) if (r.status === '金額不符') (byC[r.alloc[0][0]] = byC[r.alloc[0][0]] || []).push(r);
    for (const [code, lst] of Object.entries(byC)) {
        if (lst.length < 2) continue;
        const tot = lst.reduce((t, r) => t + r.amt, 0);
        const r = classify(tot, code, lst[lst.length - 1].date, undefined, lst.every((x) => isChequeKind(x.kind)) ? [0] : [0, FEE]);
        if (r && !r.stale.length) {
            // 各期應收（有補付尾款的照 shares，手續費扣在最後一期）依序由各筆入帳接力填滿，每筆只填自己實際的金額
            const need = r.run.map((per, j) => (r.shares ? r.shares[j] : cust[code].p[per].amt - (j === r.run.length - 1 ? r.fee : 0)));
            let j = 0;
            let left = need[0];
            const shares = lst.map((x) => {
                const sh = r.run.map(() => 0);
                let rest = x.amt;
                while (rest > 0 && j < need.length) {
                    const take = Math.min(rest, left);
                    sh[j] += take;
                    rest -= take;
                    left -= take;
                    if (!left && ++j < need.length) left = need[j];
                }
                return sh;
            });
            const feeAt = shares.map((sh) => sh[sh.length - 1] > 0).lastIndexOf(true);
            lst.forEach((x, n) => Object.assign(x, {
                alloc: [[code, r.run]], fee: r.fee, status: 'OK', noteShares: shares[n],
                sumGroup: {feeHere: n === feeAt},
                note: `分${lst.length}筆匯款，合計${tot.toLocaleString()}`,
            }));
        }
    }
    // 找不到的入帳：依金額推測
    const taken = new Set<string>();
    for (const r of results) {
        if (r.status !== 'OK' && r.status !== '需確認') continue;
        r.alloc.forEach(([c, run]) => run.forEach((per) => taken.add(c + '|' + per)));
    }
    for (const r of toGuess) {
        const gs = guess(r.amt, r.date, taken, isChequeKind(r.kind) ? [0] : GUESS_FEES);
        if (!gs.length) continue;
        gs.forEach((g) => {
            g.label = fmtAlloc([[g.code, g.run]]) + (g.fee ? `（扣手續費${g.fee}）` : '');
        });
        const why = r.memoCand ? '備註名稱配到的店金額都對不上' : '帳號/備註沒有紀錄';
        r.status = '需確認';
        r.src = '金額推測';
        r.guesses = gs.slice(0, GUESS_LIMIT);
        if (gs.length > GUESS_LIMIT) r.guessMore = gs.length - GUESS_LIMIT;
        if (gs.length === 1) {
            r.alloc = [[gs[0].code, gs[0].run]];
            r.fee = gs[0].fee;
            r.note = `${why}，依金額推測`;
            gs[0].run.forEach((per) => taken.add(gs[0].code + '|' + per));
        } else {
            r.note = `${why}，依金額推測有 ${gs.length} 個可能：`
                + r.guesses.map((g) => g.label).join('、')
                + (r.guessMore ? `…等（其他請用「改成」自己輸入）` : '');
        }
    }
    for (const r of results) {
        if (r.special) continue;
        if (r.status === '金額不符') {
            const p = cust[r.alloc[0][0]].p;
            r.note = (OLD.test(r.key) ? '備註寫舊月份；' : '') + '明細金額：'
                + PERIODS.filter((k) => p[k]).map((k) => `${k} ${p[k].amt.toLocaleString()}`).join('、');
        }
        if (r.fee) r.note = (`扣手續費${r.fee}；` + r.note).replace(/；$/, '');
        r.who = (r.alloc.length && r.alloc[0][1].length)
            ? fmtAlloc(r.alloc)
            : r.alloc.map(([c]) => cust[c].name).join('、');
        r.custNames = r.alloc.map(([c]) => cust[c].name);
        if (r.cash === 'ok') r.who = (r.who || cashNames[r.idx]) + '（現付）';
    }

    // 單店單期回填的入帳：列出金額也對得上的其他未收期別讓使用者改選（預設不變，改選的照選的回填）
    const fillsOf = (r: ReconcileEntry): string[] => ((r.status === 'OK' || r.status === '需確認')
        ? r.alloc.flatMap(([cd, run]) => run.map((per) => cd + '|' + per)) : []);
    for (const r of results) {
        if (!(r.status === 'OK' || r.status === '需確認') || r.alloc.length !== 1 || r.alloc[0][1].length !== 1) continue;
        if (r.special || r.cash === 'ok' || r.cash === 'warn' || r.paidDup || r.sumGroup || r.noteShares || r.allocShares
            || r.manualMulti || r.multiAlts || r.autoMemo || r.userNote) continue;
        const [code, [cur]] = r.alloc[0];
        const p = cust[code].p;
        const others = new Set(results.filter((x) => x !== r).flatMap(fillsOf));
        const fees = isChequeKind(r.kind) ? [0] : [0, FEE, FEE * 2];
        const choices = PERIODS.flatMap((per): PeriodChoice[] => {
            const c = p[per];
            if (!c) return [];
            if (per === cur) return [{per, amt: c.amt, fee: r.fee}];
            if (c.paid || others.has(code + '|' + per) || !avail(per, r.date)) return [];
            const fee = fees.find((f) => c.amt - f === r.amt);
            return fee === undefined ? [] : [{per, amt: c.amt, fee}];
        });
        if (choices.length < 2) continue;
        r.periodChoices = choices;
        r.periodDefault = cur;
        const want = rowPeriod[r.idx];
        const ch = want && canon(want.code) === code && want.per !== cur ? choices.find((x) => x.per === want.per) : undefined;
        if (!ch) continue;
        const oldFee = r.fee;
        r.alloc = [[code, [ch.per]]];
        r.fee = ch.fee;
        r.who = fmtAlloc(r.alloc);
        const body = oldFee ? r.note.replace(`扣手續費${oldFee}；`, '').replace(`扣手續費${oldFee}`, '') : r.note;
        r.note = [ch.fee ? `扣手續費${ch.fee}` : '', `已改選 ${ch.per}（原本 ${cur}）`, body].filter(Boolean).join('；');
    }

    // 金額不符：決定回填期別（預設＝原本紅字提醒那一期），填了備註就照一般 OK 回填
    const used = new Set<string>();
    for (const r of results) {
        if (r.status !== 'OK' && r.status !== '需確認') continue;
        r.alloc.forEach(([c, run]) => run.forEach((per) => used.add(c + '|' + per)));
    }
    // 已收過：預設回填該客戶最舊的未收期別；使用者選了期別（或填了備註）照選的回填，選疊加就照原本對到的期別
    for (const r of results) {
        if (!r.paidDup) continue;
        const single = r.alloc.length === 1;
        const dupTxt = r.paidDup.map((d) => `${single ? '' : cust[d.code].name + ' '}${d.per} 已收過（實收 ${d.paid.toLocaleString()}`
            + `${d.date ? `，收款日 ${d.date}` : ''}）`).join('、');
        const memo = rowNotes[r.idx]?.trim();
        const choice = rowPaidChoice[r.idx] ?? (memo && single ? 'pick' : undefined);
        let code = '';
        if (single) {
            code = r.alloc[0][0];
            const p = cust[code].p;
            const opts = PERIODS.filter((k) => p[k]);
            const def = opts.find((k) => !p[k].paid && !used.has(code + '|' + k) && avail(k, r.date))
                ?? opts.find((k) => !p[k].paid && avail(k, r.date)) ?? r.alloc[0][1][0];
            const want = opts.filter((k) => rowNotePeriods[r.idx]?.includes(k));
            r.periodOptions = opts;
            r.notePeriods = want.length ? want : [def];
        }
        if (!choice || (choice === 'pick' && !single)) {
            r.note = `${dupTxt}，可能是付別期` + (r.note ? '；' + r.note : '');
            continue;
        }
        if (memo) r.userNote = memo;
        const memoTxt = memo ? `備註：${memo}；` : '';
        if (choice === 'stack') {
            r.status = 'OK';
            r.paidChoice = 'stack';
            r.note = `${memoTxt}${dupTxt}，已確認是補付同一期（疊加）` + (r.note ? '；' + r.note : '');
            continue;
        }
        const pers = r.notePeriods!;
        const p = cust[code].p;
        const before = pers.slice(0, -1).reduce((t, k) => t + p[k].amt, 0);
        const last = r.amt - before;
        if (last <= 0) {
            r.noteError = `勾了 ${pers.join('、')} 共${pers.length}期，前${pers.length - 1}期明細合計 ${before.toLocaleString()} 已超過入帳 ${r.amt.toLocaleString()}，請少勾幾期`;
            r.note = `${memoTxt}${dupTxt}，可能是付別期`;
            continue;
        }
        r.status = 'OK';
        r.paidChoice = 'pick';
        r.fee = 0;
        r.noteShares = [...pers.slice(0, -1).map((k) => p[k].amt), last];
        r.alloc = [[code, pers]];
        r.who = fmtAlloc(r.alloc);
        r.custNames = [cust[code].name];
        const fillTxt = '回填 ' + (pers.length > 1 ? pers.map((k, i) => `${k} ${r.noteShares![i].toLocaleString()}`).join('、') : pers[0]);
        r.note = `${memoTxt}${fillTxt}；原本對到的 ${dupTxt}`;
        pers.forEach((k) => used.add(code + '|' + k));
    }
    // 已按「回填」的期別先保留，其他金額不符的預設期別不要又指到同一期
    for (const r of results) {
        if (r.status === '金額不符' && rowFill[r.idx]) rowNotePeriods[r.idx]?.forEach((k) => used.add(r.alloc[0][0] + '|' + k));
    }
    for (const r of results) {
        if (r.status !== '金額不符') continue;
        const code = r.alloc[0][0];
        const opts = PERIODS.filter((k) => cust[code].p[k]);
        if (!opts.length) continue;
        const def = [...opts].reverse().find((k) => !used.has(code + '|' + k)) ?? opts[opts.length - 1];
        const want = opts.filter((k) => rowNotePeriods[r.idx]?.includes(k));
        r.periodOptions = opts;
        r.notePeriods = want.length ? want : [def];
        const memo = rowNotes[r.idx]?.trim();
        const pers = r.notePeriods;
        // 多期：前面各期填明細金額，差額落在最後一期
        const before = pers.slice(0, -1).reduce((t, k) => t + cust[code].p[k].amt, 0);
        const last = r.amt - before;
        if (last <= 0) r.noteError = `勾了 ${pers.join('、')} 共${pers.length}期，前${pers.length - 1}期明細合計 ${before.toLocaleString()} 已超過入帳 ${r.amt.toLocaleString()}，請少勾幾期`;
        // 填了原因備註，或按了「回填」才填進明細
        if (!memo && !rowFill[r.idx]) continue;
        if (memo) r.userNote = memo;
        const memoTxt = memo ? `備註：${memo}；` : '';
        if (last <= 0) {
            r.note = memoTxt + r.note;
            continue;
        }
        if (rowFill[r.idx]) r.filled = true;
        // 沒填原因：備註自動寫最後一期的實際差額
        const lastCell = cust[code].p[pers[pers.length - 1]];
        const sameFill = (collectFills(results, cust).get(code + '|' + pers[pers.length - 1]) ?? []).reduce((t, x) => t + x.share, 0);
        const gap = (lastCell.paid ?? 0) + (lastCell.credit ?? 0) + sameFill + last - lastCell.amt;
        const gapTxt = gap ? `${gap > 0 ? '多付' : '少付'}${Math.abs(gap)}` : '';
        if (!memo && gapTxt) r.autoMemo = [gapTxt];
        r.noteShares = [...pers.slice(0, -1).map((k) => cust[code].p[k].amt), last];
        r.status = 'OK';
        r.alloc = [[code, pers]];
        r.who = fmtAlloc(r.alloc);
        const fillTxt = pers.length > 1
            ? '回填 ' + pers.map((k, i) => `${k} ${r.noteShares![i].toLocaleString()}`).join('、')
            : `回填 ${pers[0]}`;
        r.note = `${memoTxt}${fillTxt}${!memo && gapTxt ? `（${gapTxt}）` : ''}；${r.note}`;
    }

    // ---------- 少付／要補：自動帶到下一期
    // 1) 這次入帳剛好等於「下一期明細＋少付金額」的，算已對上並回填（上期補足差額、下期照明細）
    const sf0 = calcShortfalls(results, cust);
    /** 少付已被這次入帳補上的原入帳 idx：回填後實收＝明細，不再提醒。 */
    const toppedUp = new Map<number, string>();
    const tk = new Set(results.flatMap((r) => (r.status === 'OK' || r.status === '需確認')
        ? r.alloc.flatMap(([cd, run]) => run.map((per) => cd + '|' + per)) : []));
    for (const sf of sf0) {
        const nc = cust[sf.code].p[sf.nextPer];
        if (!nc || nc.paid || tk.has(sf.code + '|' + sf.nextPer)) continue;
        for (const r of results) {
            if (r.special || r.cash || r.status === 'OK' || r.status === '不在明細' || sf.idxs.includes(r.idx)) continue;
            if (r.alloc.some(([, run]) => run.length)) continue;
            const codes = r.alloc.length ? r.alloc.map(([c]) => c) : r.cand;
            if (!codes.includes(sf.code) || !avail(sf.nextPer, r.date)) continue;
            const fee = (isChequeKind(r.kind) ? [0] : [0, FEE]).find((f) => r.amt === nc.amt + sf.short - f);
            if (fee === undefined) continue;
            r.alloc = [[sf.code, [sf.per, sf.nextPer]]];
            r.fee = fee;
            r.status = 'OK';
            r.noteShares = [sf.short, nc.amt - fee];
            r.autoMemo = [`含補上期少付${sf.short}`];
            r.note = [fee ? `扣手續費${fee}` : '', `含補上期少付${sf.short.toLocaleString()}（${sf.per} 補 ${sf.short.toLocaleString()}、${sf.nextPer} 照明細）`].filter(Boolean).join('；');
            r.who = fmtAlloc(r.alloc);
            r.custNames = [cust[sf.code].name];
            delete r.periodOptions;
            delete r.notePeriods;
            delete r.noteError;
            tk.add(sf.code + '|' + sf.per);
            tk.add(sf.code + '|' + sf.nextPer);
            sf.idxs.forEach((i) => toppedUp.set(i, `${sf.per}少付 ${sf.short.toLocaleString()}，已由 ${md(r.date)} 入帳補上`));
            break;
        }
    }
    // ---------- 金額不符但差額說得通：多付 30 元內、前面期別多付抵扣
    // 放在所有既有規則之後，只看到這裡仍是「金額不符」的；一律先列「需確認」，使用者確認了才算 OK
    for (const r of results) {
        // 支票只認完全相等；記為現付的帳號由使用者自己選期別
        if (r.status !== '金額不符' || r.userNote || rowFill[r.idx] || r.cash || isChequeKind(r.kind)) continue;
        const code = r.alloc[0][0];
        const opts = adjustOptions(r, code);
        if (!opts.length) continue;
        const want = rowAdjust[r.idx];
        const picked = want && canon(want.code) === code
            ? opts.find((o) => o.kind === want.kind && o.run.join() === want.run.join()) : undefined;
        const use = picked ?? (opts.length === 1 ? opts[0] : undefined);
        delete r.periodOptions;
        delete r.notePeriods;
        delete r.noteError;
        r.status = picked ? 'OK' : '需確認';
        // 帳號早就確認過的也要再按一次：確認的是這筆的期別與金額
        r.confirmed = !!picked;
        r.adjusts = opts.slice(0, GUESS_LIMIT);
        if (opts.length > GUESS_LIMIT) r.adjustMore = opts.length - GUESS_LIMIT;
        if (!use) {
            r.note = `金額跟明細不同，有 ${opts.length} 種可能，請挑一種：${r.adjusts.map((o) => o.label).join('、')}${r.adjustMore ? '…等' : ''}`;
            continue;
        }
        r.adjust = use;
        r.alloc = [[code, use.run]];
        r.noteShares = use.shares;
        r.autoMemo = [use.memo];
        r.autoMemoPer = use.per;
        r.who = fmtAlloc(r.alloc);
        const others = opts.filter((o) => o !== use);
        r.note = `${use.text}；回填 ${use.run.map((k, i) => `${k} ${use.shares[i].toLocaleString()}`).join('、')}`
            + (others.length ? `；其他可能：${others.slice(0, GUESS_LIMIT).map((o) => o.label).join('、')}` : '');
    }

    // 2) 重算（補足的不再提醒），在對應入帳列寫說明
    const shortfalls = calcShortfalls(results, cust);
    const byIdx = new Map(results.map((r) => [r.idx, r]));
    const addNote = (r: ReconcileEntry, txt: string): void => {
        r.note = r.note ? `${r.note}；${txt}` : txt;
    };
    for (const sf of shortfalls) {
        const n = sf.short.toLocaleString();
        const memoTxt = sf.memoNum !== undefined ? `（備註寫 ${sf.memoNum.toLocaleString()}，以實際差額為準）` : '';
        for (const i of sf.idxs) {
            const r = byIdx.get(i);
            if (!r) continue;
            addNote(r, sf.nextInStmt
                ? `${sf.per}少付 ${n}${memoTxt}，已在 ${sf.nextPer} 備註寫紅字提醒`
                : `${sf.per}少付 ${n}${memoTxt}；下一期 ${sf.nextPer} 不在本次明細，請記得補收 ${n}`);
        }
        // 下一期這位客戶這次也有入帳：提醒這期應收＝明細＋少付
        for (const r of results) {
            if (r.special || r.cash || sf.idxs.includes(r.idx) || r.autoMemo || r.status === '已紀錄') continue;
            const hit = r.alloc.some(([c, run]) => c === sf.code && (run.includes(sf.nextPer) || (!run.length && r.status === '金額不符')));
            if (hit) addNote(r, `上期少付 ${n}，這期應收＝明細＋${n}`);
        }
    }
    // 備註寫了要補、但實收＝明細（算不出少付）：提醒沒帶到下一期
    const flagged = new Set(shortfalls.flatMap((x) => x.idxs));
    for (const r of results) {
        if (toppedUp.has(r.idx)) addNote(r, toppedUp.get(r.idx)!);
        if (r.status !== 'OK' || !r.userNote || !SHORT_WORDS.test(r.userNote) || flagged.has(r.idx) || toppedUp.has(r.idx)) continue;
        addNote(r, '備註寫了要補，但實收金額不少於明細，未帶到下一期');
    }
    const missed = calcMissed(results, cust, PERIODS, shortfalls);
    return {results, cust, PERIODS, skipped, names: names.sort(), shortfalls, missed};
}

/** 依相似度列出最接近的客戶名稱（「改成」找不到完全一致的名字時給使用者挑）。 */
export function suggestNames(n: string, names: ReadonlyArray<string>, limit = 6): string[] {
    return names.map((x) => [sim(n, x), x] as const)
        .filter(([v]) => v >= 0.25)
        .sort((a, b) => b[0] - a[0])
        .slice(0, limit)
        .map(([, x]) => x);
}

// ---------- 寫回 Excel

const fill = (argb: string): ExcelJS.Fill => ({type: 'pattern', pattern: 'solid', fgColor: {argb}});

/** 收款日「一次付多期或多店合併」改用底色標示（與綠/黃底區分）。 */
const MULTI_DATE_FILL = 'FFDDEBF7';
const RED = 'FFC00000';
const MEMO_HEADER = '備註';
const MEMO_WIDTH = 24;

// ---------- 明細插入「備註」欄（各區塊收款日右邊）

const MAX_COL = 16384;
const colNum = (l: string): number => [...l].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colLetter = (n: number): string => {
    let out = '';
    for (; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
    return out;
};

/** 純參照字串（A1、A1:K9、合併範圍、列印範圍）：欄號 ≥ at 的右移一欄；跨過插入點的範圍因此變寬（同 Excel 插入欄）。 */
const shiftRefs = (ref: string, at: number): string =>
    ref.replace(/(\$?)([A-Z]{1,3})(\$?\d+)/g, (m, d: string, c: string, r: string) =>
        (colNum(c) >= at ? `${d}${colLetter(colNum(c) + 1)}${r}` : m));

const unquote = (n: string): string => (n.startsWith("'") ? n.slice(1, -1).replace(/''/g, "'") : n);

/** 公式內指向 target 工作表的參照右移（略過字串常值與外部活頁簿參照 [1]工作表!A1）。 */
function shiftFormula(f: string, own: string, target: string, at: number): string {
    const re = /("(?:[^"]|"")*")|(?<![\w.$\u0080-￿])((\[\d+\])?('(?:[^']|'')+'|[A-Za-z_\u0080-￿][\w.\u0080-￿]*)!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(])/g;
    return f.replace(re, (m, str: string | undefined, prefix: string | undefined, ext: string | undefined, sheet: string | undefined, ref: string) => {
        if (str || ext) return m;
        const to = prefix ? unquote(sheet!) : own;
        return to === target ? (prefix ?? '') + shiftRefs(ref, at) : m;
    });
}

/** 在 ws 第 at 欄插入空白欄：搬移儲存格、合併、欄寬，並調整整本活頁簿指向此工作表的公式。 */
function insertCol(ws: ExcelJS.Worksheet, at: number): void {
    const name = ws.name;
    // 其他工作表只需改公式
    for (const other of ws.workbook.worksheets) {
        if (other === ws) continue;
        other.eachRow((row) => row.eachCell((c) => {
            // 合併格的從屬格會讀到主格的公式，只改主格；共用公式的從屬格跟著主格走
            if (c.isMerged && c.master.address !== c.address) return;
            const v = c.value as {formula?: string; sharedFormula?: string} | null;
            if (!v || typeof v !== 'object' || typeof v.formula !== 'string' || v.sharedFormula) return;
            const f = shiftFormula(v.formula, other.name, name, at);
            if (f !== v.formula) c.value = {...v, formula: f} as ExcelJS.CellValue;
        }));
    }
    const m = ws.model as ExcelJS.WorksheetModel & {
        rows: Array<{cells: Array<Record<string, unknown> & {address: string}>}>;
        cols?: Array<{min: number; max: number}>;
        merges: string[];
        mergeCells?: string[];
    };
    const merges = [...m.merges];
    for (const r of merges) ws.unMergeCells(r);
    for (const row of m.rows) {
        for (const c of row.cells) {
            c.address = shiftRefs(c.address, at);
            if (typeof c.formula === 'string') c.formula = shiftFormula(c.formula, name, name, at);
            if (typeof c.sharedFormula === 'string') c.sharedFormula = shiftRefs(c.sharedFormula, at);
            if (typeof c.ref === 'string') c.ref = shiftRefs(c.ref, at);
        }
    }
    m.mergeCells = merges.map((r) => shiftRefs(r, at));
    m.cols = (m.cols ?? [])
        .map((c) => ({...c, min: c.min >= at ? c.min + 1 : c.min, max: Math.min(MAX_COL, c.max >= at ? c.max + 1 : c.max)}))
        .filter((c) => c.min <= MAX_COL);
    // 原本跨過插入點的欄設定要拆開，新欄自己一段
    m.cols = m.cols.flatMap((c) => (c.min < at && c.max >= at
        ? [{...c, max: at - 1}, ...(c.max > at ? [{...c, min: at + 1}] : [])]
        : [c]));
    if (m.pageSetup?.printArea) m.pageSetup.printArea = shiftRefs(m.pageSetup.printArea, at);
    ws.model = m;
    ws.getColumn(at).width = MEMO_WIDTH;
}

const noteText = (note: ExcelJS.Cell['note']): string => {
    if (!note) return '';
    if (typeof note === 'string') return note;
    return (note.texts ?? []).map((t) => t.text).join('');
};

/** 舊版回填加的註解（每行都是「2026/10/17 匯入 …」）；使用者自己加的註解不動。 */
const OLD_FILL_NOTE = /^\d{4}\/\d{1,2}\/\d{1,2} 匯入 /;

/** 清掉舊版回填加在實收金額格的紅色註解（改成備註欄後不再需要）。 */
function clearOldFillNotes(ws: ExcelJS.Worksheet): void {
    ws.eachRow((row) => row.eachCell((c) => {
        const lines = noteText(c.note).split('\n').filter((x) => x.trim());
        if (!lines.length || !lines.every((x) => OLD_FILL_NOTE.test(x))) return;
        // ExcelJS 沒有移除註解的 API：清內部欄位，連同 model 快取裡的 comment（寫檔時讀的是它）
        const raw = c as unknown as {_comment?: unknown; _value?: {model?: {comment?: unknown}}};
        raw._comment = undefined;
        if (raw._value?.model) delete raw._value.model.comment;
    }));
}

/**
 * 明細各區塊收款日右邊插入「備註」欄（已有就沿用，接續對帳上傳回填檔時不會重複插）。
 * 回傳本次插入位置（原欄號），供換算對帳時讀到的欄號；找不到標題列的舊版面不插欄（回傳 null）。
 */
function addMemoCols(ws: ExcelJS.Worksheet): number[] | null {
    const {headerRow, blocks} = stmtLayout(ws);
    if (blocks === LEGACY_BLOCKS) return null;
    const at = blocks.map((b) => b.date + 1)
        .filter((c) => s(cellVal(ws.getCell(headerRow, c))) !== MEMO_HEADER)
        .sort((a, b) => b - a);
    for (const c of at) {
        insertCol(ws, c);
        // 列印範圍剛好到收款日的，把新的備註欄也包進去
        const pa = /^(.*:\$?)([A-Z]{1,3})(\$?\d+)$/.exec(ws.pageSetup.printArea ?? '');
        if (pa && colNum(pa[2]) === c - 1) ws.pageSetup.printArea = pa[1] + colLetter(c) + pa[3];
        ws.getCell(headerRow, c).value = MEMO_HEADER;
    }
    // 已有備註欄（含 2.12.8 版下載、框線缺漏的檔）也重新套一次，修好舊檔
    for (const b of stmtLayout(ws).blocks) styleMemoCol(ws, headerRow, b.date + 1);
    return at;
}

/** 回填時加上的底色；備註欄沿用收款日格樣式時不跟著帶過去。 */
const FILL_MARKS = new Set([...Object.values(COLORS), MULTI_DATE_FILL]);

/**
 * 備註欄每一格的框線、字型、底色都照左邊收款日格（含沒有儲存格、靠欄樣式畫框的空白列與合計區），
 * 欄樣式也照抄，表格框線跟插欄前同一個形狀，只是多一欄。
 */
function styleMemoCol(ws: ExcelJS.Worksheet, headerRow: number, c: number): void {
    const memoStyle = (src: Partial<ExcelJS.Style>, isHeader: boolean): Partial<ExcelJS.Style> => {
        const st = JSON.parse(JSON.stringify(src ?? {})) as Partial<ExcelJS.Style>;
        const fg = (st.fill as ExcelJS.FillPattern | undefined)?.fgColor?.argb;
        if (fg && FILL_MARKS.has(fg)) delete st.fill;
        st.alignment = {...st.alignment, horizontal: isHeader ? 'center' : 'left', vertical: 'middle', shrinkToFit: false};
        return st;
    };
    const col = ws.getColumn(c);
    col.style = memoStyle(ws.getColumn(c - 1).style, false);
    for (let r = 1; r <= ws.rowCount; r++) {
        const cell = ws.getCell(r, c);
        const src = ws.getCell(r, c - 1);
        // 下方每段表格重複的標題列也補上「備註」
        const isHeader = r === headerRow || s(cellVal(src)) === '收款日';
        const font = cell.font;
        const keepFont = !isHeader && !!s(cellVal(cell));
        cell.style = memoStyle(src.style, isHeader);
        if (isHeader && !s(cellVal(cell))) cell.value = MEMO_HEADER;
        // 已寫好的備註保留自己的字型（convertOldDateTags 會另外把小字改回來）
        if (keepFont && font) cell.font = font;
    }
}

type MemoPart = {text: string; red?: boolean};

/** 備註欄寫入：標記黑字、使用者備註紅字，以「；」接在原有內容後面（front 時放前面；同樣的字不重複寫）。 */
function writeMemo(c: ExcelJS.Cell, parts: ReadonlyArray<MemoPart>, front = false): void {
    const prev = s(cellVal(c));
    const have = new Set(prev.split('；'));
    const add = parts.filter((p) => p.text && !have.has(p.text));
    if (!add.length) return;
    const font = c.font ?? {};
    const old: ExcelJS.RichText[] = [];
    if (prev) {
        const v = c.value as {richText?: ExcelJS.RichText[]} | null;
        old.push(...(v && typeof v === 'object' && v.richText ? v.richText : [{text: prev, font}]));
    }
    const rich: ExcelJS.RichText[] = front ? [] : [...old];
    add.forEach((p, i) => {
        if ((!front && prev) || i) rich.push({text: '；', font});
        rich.push({text: p.text, font: p.red ? {...font, color: {argb: RED}} : font});
    });
    if (front && old.length) rich.push({text: '；', font}, ...old);
    c.value = {richText: rich};
    c.alignment = {...c.alignment, horizontal: 'left', vertical: 'middle', shrinkToFit: false};
}

/** 備註欄裡舊的漏付紅字（「漏付，10上已付」）。 */
const MISSED_RE = /漏付，[^；]*已付/;

/** 這期補付了：把備註裡「漏付，X已付」那段紅字改成一般黑字「已補付 M/D」，其他內容不動（文字可能是 richText）。 */
function markMadeUp(c: ExcelJS.Cell, date: string): void {
    const prev = s(cellVal(c));
    const m = MISSED_RE.exec(prev);
    if (!m) return;
    const font = c.font ?? {};
    const {color: _red, ...black} = font;
    const v = c.value as {richText?: ExcelJS.RichText[]} | null;
    const runs: ExcelJS.RichText[] = v && typeof v === 'object' && v.richText ? v.richText : [{text: prev, font}];
    const start = m.index;
    const end = start + m[0].length;
    const out: ExcelJS.RichText[] = [];
    let pos = 0;
    let put = false;
    for (const run of runs) {
        const a = pos;
        pos += run.text.length;
        const left = run.text.slice(0, Math.max(0, start - a));
        const right = run.text.slice(Math.max(0, end - a));
        if (left) out.push({...run, text: left});
        if (!put && a <= start && start < pos) {
            out.push({text: `已補付 ${date}`, font: black});
            put = true;
        }
        if (right) out.push({...run, text: right});
    }
    c.value = {richText: out};
}

/** 舊版回填的收款日文字：日期後接 (-15)/(月)/(2筆) 與結尾 ?，例如「10/12(-15)(月)」「10/5(2筆)?」。 */
const OLD_DATE_TAGS = /^(\d{1,2}\/\d{1,2})((?:\((?:-\d+|月|\d+筆)\))*)(\?)?$/;

/** 格子的字級（沒設定就回空物件，不覆蓋原字型）。 */
const sizeOf = (c: ExcelJS.Cell): Partial<ExcelJS.Font> => (c.font?.size ? {size: c.font.size} : {});

/** 格子的水平、垂直對齊（給回填格跟同列金額格對齊用）。 */
const alignOf = (c: ExcelJS.Cell): Partial<ExcelJS.Alignment> => ({horizontal: c.alignment?.horizontal, vertical: c.alignment?.vertical});

/** 舊版小字收款日轉成新格式：收款日只留日期、取消縮字並放大到金額欄字級，(月) 改淺藍底，標記移到備註欄。 */
function convertOldDateTags(ws: ExcelJS.Worksheet): void {
    const {headerRow, blocks} = stmtLayout(ws);
    ws.eachRow((row, r) => {
        if (r <= headerRow) return;
        for (const b of blocks) {
            const ec = row.getCell(b.date);
            const v = cellVal(ec);
            const m = typeof v === 'string' ? OLD_DATE_TAGS.exec(v.trim()) : null;
            if (!m || (!m[2] && !m[3])) continue;
            const tags = m[2].slice(1, -1).split(')(').filter(Boolean);
            const fee = tags.find((x) => x.startsWith('-'));
            const cnt = tags.find((x) => x.endsWith('筆'));
            const multi = tags.includes('月');
            const parts: MemoPart[] = [
                ...(multi ? [{text: '月'}] : []),
                ...(fee ? [{text: `扣手續費${fee.slice(1)}`}] : []),
                ...(cnt ? [{text: cnt}] : []),
                ...(m[3] ? [{text: '待確認'}] : []),
            ];
            ec.value = m[1];
            const memoFont = {...ec.font, ...sizeOf(row.getCell(b.paid))};
            ec.style = {
                ...ec.style,
                font: {...ec.font, ...sizeOf(row.getCell(b.amt))},
                alignment: {...ec.alignment, ...alignOf(row.getCell(b.amt)), shrinkToFit: false},
                ...(multi ? {fill: fill(MULTI_DATE_FILL)} : {}),
            };
            // 備註格插欄時沿用了收款日的小字，改回實收金額欄原本的字級
            const mc = row.getCell(b.date + 1);
            mc.style = {...mc.style, font: memoFont};
            writeMemo(mc, parts, true);
        }
    });
}

/** 舊版已回填的實收金額、收款日（帶回填底色、內容是數字或單一日期）放大到同列金額格的字級，對齊也跟金額格一致。 */
function enlargeOldFills(ws: ExcelJS.Worksheet): void {
    const {headerRow, blocks} = stmtLayout(ws);
    ws.eachRow((row, r) => {
        if (r <= headerRow) return;
        for (const b of blocks) {
            const size = sizeOf(row.getCell(b.amt));
            if (!size.size) continue;
            const align = alignOf(row.getCell(b.amt));
            for (const c of [row.getCell(b.paid), row.getCell(b.date)]) {
                const fg = (c.fill as ExcelJS.FillPattern | undefined)?.fgColor?.argb;
                const v = cellVal(c);
                if (!fg || !FILL_MARKS.has(fg) || !(typeof v === 'number' || /^\d{1,2}\/\d{1,2}$/.test(s(v)))) continue;
                c.style = {...c.style, font: {...c.font, ...size}, alignment: {...c.alignment, ...align, shrinkToFit: false}};
            }
        }
    });
}

/** 收款日欄寬：16 號字的「12/31」與標題「收款日」不被切。 */
const DATE_WIDTH = 10;

/** 收款日欄加寬；各段標題列的「收款日」取消縮字、字級放大到同列實收金額標題（沒設定就看金額標題）。 */
function widenDateCols(ws: ExcelJS.Worksheet): void {
    const {headerRow, blocks} = stmtLayout(ws);
    for (const b of blocks) {
        const col = ws.getColumn(b.date);
        if ((col.width ?? 0) < DATE_WIDTH) col.width = DATE_WIDTH;
        ws.eachRow((row, r) => {
            const c = row.getCell(b.date);
            if (r < headerRow || s(cellVal(c)) !== '收款日') return;
            const paid = sizeOf(row.getCell(b.paid));
            const size = paid.size ? paid : sizeOf(row.getCell(b.amt));
            c.style = {...c.style, font: {...c.font, ...size}, alignment: {...c.alignment, shrinkToFit: false}};
        });
    }
}

/**
 * 把對帳結果回填到各月明細 workbook（就地修改），並在最新月份 workbook 加上「銀行對帳結果」工作表。
 * @param wbs 月份 → workbook
 * @param latestMonth 最新月份（放結果表）
 */
export function writeBack(wbs: Record<number, ExcelJS.Workbook>, latestMonth: number, rec: AutoReconcileResult): void {
    const {results, cust} = rec;
    const wbC = wbs[latestMonth];
    const wbOf = (per: string): ExcelJS.Workbook | undefined => wbs[parseInt(per, 10)];

    // 先插好備註欄，再把對帳時讀到的欄號換算成插欄後的位置
    const inserted = new Map<ExcelJS.Worksheet, number[] | null>();
    for (const wb of Object.values(wbs)) {
        for (const n of ['上期', '下期']) {
            const ws = sheetByName(wb, n);
            if (!ws) continue;
            clearOldFillNotes(ws);
            const at = addMemoCols(ws);
            inserted.set(ws, at);
            if (at) convertOldDateTags(ws);
            enlargeOldFills(ws);
            widenDateCols(ws);
        }
    }
    const colOf = (ws: ExcelJS.Worksheet, c: number): number => c + (inserted.get(ws) ?? []).filter((p) => p <= c).length;
    /** 備註格：收款日右邊；沒插欄的舊版面只在該格空白時寫。 */
    const memoCell = (ws: ExcelJS.Worksheet, info: PeriodCell): ExcelJS.Cell | undefined => {
        const c = ws.getCell(info.row, colOf(ws, info.dateCol) + 1);
        return inserted.get(ws) || !s(cellVal(c)) ? c : undefined;
    };

    const fills = collectFills(results, cust);
    for (const [k, lst0] of fills) {
        const cut = k.lastIndexOf('|');
        const code = k.slice(0, cut);
        const per = k.slice(cut + 1);
        const info = cust[code].p[per];
        const wb = wbOf(per);
        if (!wb) continue;
        const ws = sheetByName(wb, info.sheet);
        if (!ws) continue;
        const dc = ws.getCell(info.row, colOf(ws, info.paidCol));
        const ec = ws.getCell(info.row, colOf(ws, info.dateCol));
        // 實收金額、收款日字級、對齊與同列金額格一致
        const amtCell = ws.getCell(info.row, colOf(ws, info.amtCol));
        const size = sizeOf(amtCell);
        const align = alignOf(amtCell);
        const big = (c: ExcelJS.Cell): Partial<ExcelJS.Style> => (size.size ? {font: {...c.font, ...size}} : {});
        const ok = lst0.every((x) => x.r.status === 'OK');
        const prevVal = cellVal(dc);
        const prev = typeof prevVal === 'number' ? prevVal : 0;
        dc.value = prev + lst0.reduce((t, x) => t + x.share, 0);
        const n = lst0.length + (prev ? 1 : 0);
        const multi = lst0.some((x) => x.multi);
        const feeOf = lst0.find((x) => x.r.fee)?.r.fee;
        const parts: MemoPart[] = [
            ...(multi ? [{text: '月'}] : []),
            ...(feeOf ? [{text: `扣手續費${feeOf}`}] : []),
            ...(n > 1 ? [{text: `${n}筆`}] : []),
            ...(ok ? [] : [{text: '待確認'}]),
            ...[...new Set(lst0.map((x) => x.r.userNote).filter((x): x is string => !!x))].map((text) => ({text, red: true})),
            // 含補上期少付、多付、抵扣：寫在差額所在的那期（預設最後一期）
            ...lst0.filter((x) => x.r.autoMemo && (x.r.autoMemoPer ?? x.r.alloc[x.r.alloc.length - 1][1].slice(-1)[0]) === per)
                .flatMap((x) => x.r.autoMemo!).map((text) => ({text})),
        ];
        ec.value = md(lst0[lst0.length - 1].r.date);
        const color = ok ? COLORS.OK : COLORS.需確認;
        dc.style = {...dc.style, ...big(dc), fill: fill(color), alignment: {...dc.alignment, ...align}};
        ec.style = {...ec.style, ...big(ec), fill: fill(multi ? MULTI_DATE_FILL : color), alignment: {...ec.alignment, ...align, shrinkToFit: false}};
        const mc = memoCell(ws, info);
        if (mc) markMadeUp(mc, md(lst0[lst0.length - 1].r.date));
        if (mc && parts.length) writeMemo(mc, parts);
    }

    // 漏付：客戶沒付的那一期，備註欄寫紅字（已有漏付字樣不重複寫）
    for (const m of rec.missed) {
        const info = cust[m.code].p[m.per];
        const wb = wbOf(m.per);
        const ws = wb && sheetByName(wb, info.sheet);
        const mc = ws && memoCell(ws, info);
        if (mc && !s(cellVal(mc)).includes('漏付，')) writeMemo(mc, [{text: `漏付，${m.paidPer}已付`, red: true}]);
    }

    // 少付／要補：下一期在明細裡，就在它的備註欄寫紅字提醒（不在明細的只寫在網頁與結果表）
    for (const sf of rec.shortfalls) {
        if (!sf.nextInStmt) continue;
        const info = cust[sf.code].p[sf.nextPer];
        const wb = wbOf(sf.nextPer);
        const ws = wb && sheetByName(wb, info.sheet);
        const mc = ws && memoCell(ws, info);
        if (mc) writeMemo(mc, [{text: `${sf.per}少付${sf.short}，這期要補`, red: true}]);
    }

    // 金額不符：收款日標黃底，備註欄寫紅字提醒
    const mm: Record<string, ReconcileEntry[]> = {};
    for (const r of results) if (r.status === '金額不符') (mm[r.alloc[0][0]] = mm[r.alloc[0][0]] || []).push(r);
    for (const [code, lst] of Object.entries(mm)) {
        const p = cust[code].p;
        const per = [...rec.PERIODS].reverse().find((x) => p[x] && !fills.has(code + '|' + x));
        if (!per) continue;
        const wb = wbOf(per);
        if (!wb) continue;
        const info = p[per];
        const ws = sheetByName(wb, info.sheet);
        if (!ws) continue;
        const ec = ws.getCell(info.row, colOf(ws, info.dateCol));
        ec.style = {...ec.style, fill: fill(COLORS.金額不符), alignment: {...ec.alignment, shrinkToFit: false}};
        const mc = memoCell(ws, info);
        if (mc) writeMemo(mc, lst.map((r) => ({text: `${md(r.date)}收${r.amt.toLocaleString()}，金額對不上`, red: true})));
    }

    // 已收過、還沒確認：在已收過那期的備註欄寫紅字提醒
    for (const r of results) {
        if (!r.paidDup || r.paidChoice) continue;
        for (const d of r.paidDup) {
            const info = cust[d.code].p[d.per];
            const wb = wbOf(d.per);
            const ws = wb && sheetByName(wb, info.sheet);
            const mc = ws && memoCell(ws, info);
            if (mc) writeMemo(mc, [{text: `${md(r.date)}收${r.amt.toLocaleString()}，${d.per}已收過，待確認`, red: true}]);
        }
    }

    // 結果工作表
    let ws = sheetByName(wbC, RESULT_SHEET);
    // 沒有新入帳（例如剛存完又按一次存檔）：不再加一段空白的「新增」
    if (ws && results.length === 0) return;
    const header =['日期', '摘要', '存入金額', '銀行', '帳號/備註', '對應客戶與期別', '狀態', '依據', '說明', '確認'];
    if (ws) {
        ws.addRow([]);
        const r = ws.addRow([`—— 新增：${results.length ? results[0].date : ''} 起的入帳 ——`]);
        r.getCell(1).font = {bold: true, color: {argb: 'FF1F4E79'}};
    } else {
        ws = wbC.addWorksheet(RESULT_SHEET);
        (ws as unknown as { orderNo: number }).orderNo = -1;
        ws.addRow(header).font = {bold: true};
        const widths = [11, 8, 10, 8, 20, 30, 9, 10, 46, 7];
        widths.forEach((w, i) => {
            ws!.getColumn(i + 1).width = w;
        });
        ws.views = [{state: 'frozen', ySplit: 1}];
    }
    const order: Record<AutoReconcileStatus, number> = {找不到: 0, 需確認: 1, 金額不符: 2, 不在明細: 3, OK: 4, 已紀錄: 5};
    const sorted = [...results].sort((a, b) => (order[a.status] - order[b.status]) || cmpDate(a.date, b.date));
    for (const r of sorted) {
        const row = ws.addRow([r.date, r.kind, r.amt, r.bank, r.key, r.who, r.special ?? r.status, r.src, [r.note, ...missedLines(r, cust).map((x) => `漏付：${x}`)].filter(Boolean).join('；'), r.confirmed ? '✓' : '']);
        row.eachCell({includeEmpty: true}, (c) => {
            c.fill = fill(COLORS[r.status]);
        });
    }
}

// ---------- 手動收款登記（自動催款分頁）

/** 一筆手動登記的收款：寫到某月明細某位客人某一期。 */
export interface PaymentEntry {
    /** 明細裡的客人鍵：代號，或 NAME_KEY_PREFIX + 客戶名稱（沒代號的版面）。 */
    key: string;
    half: '上' | '下';
    /** 這次收到的金額（會加到原本的實收金額上）。 */
    amount: number;
    /** 收款日 M/D（與對帳 2.0 回填的格式一致）。 */
    date: string;
    /** 網站記住的帳單金額；Excel 對不上就不寫（檔案可能改過）。 */
    expectAmt: number;
    /** 網站記住的原本實收金額（沒有為 0）。 */
    expectPaid: number;
}

export interface PaymentProblem {
    key: string;
    half: '上' | '下';
    reason: string;
}

/**
 * 把手動登記的收款寫進一個月的明細 workbook（就地修改）：實收金額＝原本實收＋這次金額、收款日 M/D，
 * 字級、對齊、綠底照對帳 2.0 回填；有備註欄時，原本的漏付紅字改成「已補付 M/D」、分兩次收的加「2筆」。
 * 先全部檢查，任何一筆對不上（找不到客人、帳單金額或原本實收跟網站記住的不同）就一筆都不寫，回傳問題清單。
 */
export function registerPayments(wb: ExcelJS.Workbook, month: number, entries: ReadonlyArray<PaymentEntry>): PaymentProblem[] {
    let data: StmtData;
    try {
        data = readStmt(wb, month);
    } catch (err) {
        return entries.map((e) => ({key: e.key, half: e.half, reason: err instanceof Error ? err.message : String(err)}));
    }
    const problems: PaymentProblem[] = [];
    const targets: Array<[PaymentEntry, PeriodCell]> = [];
    for (const e of entries) {
        const info = data[e.key]?.p[`${month}${e.half}`];
        if (!info) {
            problems.push({key: e.key, half: e.half, reason: `Excel 的${e.half}期找不到這位客人`});
            continue;
        }
        if (info.amt !== Math.round(e.expectAmt)) {
            problems.push({key: e.key, half: e.half,
                reason: `Excel 上的帳單金額是 ${info.amt.toLocaleString()}，網站記住的是 ${Math.round(e.expectAmt).toLocaleString()}（檔案可能改過，請重新放入這個月的檔案）`});
            continue;
        }
        if ((info.paid ?? 0) !== Math.round(e.expectPaid)) {
            problems.push({key: e.key, half: e.half,
                reason: `Excel 上這期已經填了實收 ${(info.paid ?? 0).toLocaleString()}，網站記住的是 ${Math.round(e.expectPaid).toLocaleString()}（可能已經登記過，請重新放入這個月的檔案）`});
            continue;
        }
        targets.push([e, info]);
    }
    if (problems.length) return problems;

    for (const [e, info] of targets) {
        const ws = sheetByName(wb, info.sheet)!;
        const {headerRow} = stmtLayout(ws);
        const dc = ws.getCell(info.row, info.paidCol);
        const ec = ws.getCell(info.row, info.dateCol);
        const amtCell = ws.getCell(info.row, info.amtCol);
        const size = sizeOf(amtCell);
        const align = alignOf(amtCell);
        const big = (c: ExcelJS.Cell): Partial<ExcelJS.Style> => (size.size ? {font: {...c.font, ...size}} : {});
        const prevVal = cellVal(dc);
        const prev = typeof prevVal === 'number' ? prevVal : 0;
        dc.value = prev + Math.round(e.amount);
        ec.value = e.date;
        dc.style = {...dc.style, ...big(dc), fill: fill(COLORS.OK), alignment: {...dc.alignment, ...align}};
        ec.style = {...ec.style, ...big(ec), fill: fill(COLORS.OK), alignment: {...ec.alignment, ...align, shrinkToFit: false}};
        // 有「備註」欄才寫備註（不在這裡插欄，免得改動版面）
        if (s(cellVal(ws.getCell(headerRow, info.dateCol + 1))) === MEMO_HEADER) {
            const mc = ws.getCell(info.row, info.dateCol + 1);
            // 讀檔時同樣式的格子共用同一個樣式物件；先給這格自己一份，寫備註調對齊時才不會改到別格
            mc.style = {...mc.style};
            markMadeUp(mc, e.date);
            if (prev) writeMemo(mc, [{text: '2筆'}]);
        }
    }
    return [];
}
